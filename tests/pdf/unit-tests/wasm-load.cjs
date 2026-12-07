'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const { source, method } = require('../../slide/unit-tests/source-harness.cjs');

const viewerSource = source('pdf/src/viewer.js');
const errorCodesSource = source('common/errorCodes.js');
const apiBaseSource = source('common/apiBase.js').replace(/([\w.]+)[ \t]+=/g, '$1 =');
const wordApiSource = source('word/api.js').replace(/([\w.]+)[ \t]+=/g, '$1 =');

function extractFunctionBlock(text, startMarker, endFunctionName) {
	const start = text.indexOf(startMarker);
	assert.ok(start >= 0, 'Missing marker: ' + startMarker);
	const fnStart = text.indexOf('function ' + endFunctionName + '(', start);
	assert.ok(fnStart >= 0, 'Missing function: ' + endFunctionName);
	const open = text.indexOf('{', fnStart);
	let depth = 0;
	let quote = '';
	let comment = '';
	for (let i = open; i < text.length; i++) {
		const c = text[i];
		const n = text[i + 1];
		if (comment === '//') {
			if (c === '\n') comment = '';
			continue;
		}
		if (comment === '/*') {
			if (c === '*' && n === '/') {
				comment = '';
				i++;
			}
			continue;
		}
		if (quote) {
			if (c === '\\') i++;
			else if (c === quote) quote = '';
			continue;
		}
		if (c === '/' && (n === '/' || n === '*')) {
			comment = c + n;
			i++;
			continue;
		}
		if (c === '"' || c === "'") {
			quote = c;
			continue;
		}
		if (c === '{') depth++;
		if (c === '}' && --depth === 0) {
			return text.slice(start, i + 1);
		}
	}
	throw new Error('Unclosed function block: ' + endFunctionName);
}

const loaderBlock = extractFunctionBlock(viewerSource, 'var ModuleState =', 'loadPdfWasm');

function createErrorCodes() {
	const win = {};
	vm.runInNewContext(errorCodesSource, { window: win });
	return win.Asc;
}

function createFakeTimers() {
	let nextId = 1;
	const scheduled = new Map();
	const delays = [];

	function setTimeoutFn(fn, delay) {
		const id = nextId++;
		delays.push(delay);
		scheduled.set(id, { fn, delay });
		return id;
	}

	function clearTimeoutFn(id) {
		scheduled.delete(id);
	}

	function runNext() {
		const first = scheduled.entries().next();
		assert.ok(!first.done, 'Expected a scheduled timer');
		const [id, entry] = first.value;
		scheduled.delete(id);
		entry.fn();
		return entry.delay;
	}

	return {
		setTimeout: setTimeoutFn,
		clearTimeout: clearTimeoutFn,
		delays,
		pendingCount: () => scheduled.size,
		runNext
	};
}

function flushMicrotasks(turns = 12) {
	let p = Promise.resolve();
	for (let i = 0; i < turns; i++) {
		p = p.then(() => {});
	}
	return p;
}

function createLoaderHarness(options = {}) {
	const timers = options.timers || createFakeTimers();
	const wasmApi = Object.prototype.hasOwnProperty.call(options, 'WebAssembly')
		? options.WebAssembly
		: {
			compileStreaming: async () => ({ tag: 'streamed-module' }),
			compile: async bytes => ({ tag: 'compiled-module', bytes }),
			instantiate: async (modOrBytes, imports) => {
				if (modOrBytes && (modOrBytes.tag === 'streamed-module' || modOrBytes.tag === 'compiled-module')) {
					return { exports: { imports, fromModule: modOrBytes.tag } };
				}
				return {
					instance: { exports: { imports, fromBytes: true } },
					module: { tag: 'instantiated-bytes-module' }
				};
			}
		};

	const win = {
		fetch: options.fetch,
		WebAssembly: wasmApi
	};

	const context = vm.createContext({
		window: win,
		WebAssembly: wasmApi,
		setTimeout: timers.setTimeout,
		clearTimeout: timers.clearTimeout,
		Promise,
		Error,
		TypeError,
		console: { error: () => {} }
	});

	const exported = vm.runInContext(
		loaderBlock + '\n({ ModuleState, loadPdfWasm });',
		context
	);

	return {
		window: win,
		timers,
		ModuleState: exported.ModuleState,
		loadPdfWasm: exported.loadPdfWasm
	};
}

function makeFakeResponse({
	status = 200,
	contentType = 'application/wasm',
	headers = undefined,
	body = undefined,
	bodyUsed = false,
	arrayBuffer = undefined
} = {}) {
	let cancelCalls = 0;
	const defaultBody = body === undefined
		? {
			locked: false,
			cancel() {
				cancelCalls++;
				return Promise.resolve();
			}
		}
		: body;

	const resHeaders = headers !== undefined
		? headers
		: {
			get(name) {
				return name.toLowerCase() === 'content-type' ? contentType : null;
			}
		};

	let arrayBufferCalls = 0;
	const response = {
		status,
		headers: resHeaders,
		body: defaultBody,
		bodyUsed,
		getCancelCalls: () => cancelCalls,
		getArrayBufferCalls: () => arrayBufferCalls
	};

	if (arrayBuffer !== null) {
		response.arrayBuffer = function() {
			arrayBufferCalls++;
			if (typeof arrayBuffer === 'function') {
				return arrayBuffer.call(this);
			}
			return Promise.resolve(new Uint8Array([0, 97, 115, 109]).buffer);
		};
	}

	return response;
}

function createViewerHarness(options = {}) {
	const timers = options.timers || createFakeTimers();
	const appendedScripts = [];
	const removedScripts = [];
	const initFontCalls = [];
	const errors = [];

	const head = {
		appendChild(scriptElem) {
			scriptElem.parentNode = head;
			appendedScripts.push(scriptElem);
			if (options.onAppendScript) {
				options.onAppendScript(scriptElem);
			}
		},
		removeChild(scriptElem) {
			if (scriptElem.parentNode === head) {
				scriptElem.parentNode = null;
			}
			removedScripts.push(scriptElem);
		}
	};

	const documentMock = {
		getElementById() {
			return {};
		},
		createElement(tag) {
			assert.equal(tag, 'script');
			return {
				attrs: {},
				parentNode: null,
				setAttribute(k, v) {
					this.attrs[k] = v;
					if (k === 'src') this.src = v;
				}
			};
		},
		getElementsByTagName(tag) {
			assert.equal(tag, 'head');
			return [head];
		}
	};
	if (!options.noCurrentScript) {
		documentMock.currentScript = null;
	}

	const wasmApi = Object.prototype.hasOwnProperty.call(options, 'WebAssembly')
		? options.WebAssembly
		: {
			Memory: function() {},
			instantiateStreaming: function() {},
			compileStreaming: async () => ({ tag: 'streamed-module' }),
			compile: async bytes => ({ tag: 'compiled-module', bytes }),
			instantiate: async (mod, imports) => ({ exports: { imports, mod } })
		};

	const apiEvents = [];
	const api = options.api || {
		isSeparateModule: Boolean(options.isSeparateModule),
		isEmbedVersion: Boolean(options.isEmbedVersion),
		baseFontsPath: '/fonts/',
		documentLoadGeneration: 1,
		isDocumentLoadComplete: false,
		isRefreshInProgress: false,
		WordControl: { m_oDrawingDocument: {} },
		checkLastWork() {},
		finishPluginCalls: [],
		_finishPluginQueuePause(canResume) {
			this.finishPluginCalls.push(canResume);
		},
		_finishPdfEngineLoadFailure(isCurrent, code) {
			if (isCurrent()) {
				this.sendEvent('asc_onError', code, sandbox.Asc.c_oAscError.Level.Critical);
			}
		},
		asc_setCurrentPassword(pwd) {
			this.currentPassword = pwd;
		},
		sendEvent(name, ...args) {
			apiEvents.push([name, ...args]);
			if (name === 'asc_onError') {
				errors.push(args);
			}
		}
	};

	const sandbox = {
		document: documentMock,
		fetch: options.fetch || (() => Promise.reject(new TypeError('network down'))),
		WebAssembly: wasmApi,
		AscViewer: {
			baseEngineUrl: 'https://example.test/sdkjs/pdf/src/engine/',
			InitializeFonts(basePath) {
				initFontCalls.push(basePath);
				if (options.onInitializeFonts) {
					options.onInitializeFonts(basePath);
				}
			},
			createFile(data) {
				if (options.createFile) {
					return options.createFile(data);
				}
				return {
					data,
					password: undefined,
					SearchResults: {},
					isValid: () => true,
					isNeedPassword: () => false,
					close() {}
				};
			},
			setFilePassword(file, password) {
				file.password = password;
			}
		},
		AscCommon: {
			History: {},
			AscBrowser: { userAgent: '' }
		},
		AscPDF: { CPDFDoc: function() { this.BlurActiveObject = function() {}; }, CGraphicObjects: function() {} },
		AscFormat: { InitClass() {} },
		AscDFH: {},
		setTimeout: timers.setTimeout,
		clearTimeout: timers.clearTimeout,
		clearInterval: () => {},
		Promise,
		Error,
		TypeError,
		URL,
		console: {
			error() {}
		}
	};
	sandbox.window = sandbox.self = sandbox;

	if (options.disableAbortController) {
		sandbox.AbortController = undefined;
	} else {
		sandbox.AbortController = AbortController;
	}

	const context = vm.createContext(sandbox);
	vm.runInContext(errorCodesSource, context);
	sandbox.Asc.editor = api;
	vm.runInContext(viewerSource, context);
	sandbox.AscCommon.CViewer.prototype.createComponents = function() {};

	const viewer = new sandbox.AscCommon.CViewer('viewer', api);
	api.DocumentRenderer = viewer;
	viewer.afterOpenCalls = [];
	viewer.afterOpen = function() {
		this.afterOpenCalls.push({ file: this.file, password: this.file && this.file.password });
	};

	const ModuleState = { None: 0, Loading: 1, Loaded: 2 };

	return {
		viewer,
		api,
		window: sandbox,
		Asc: sandbox.Asc,
		ModuleState,
		timers,
		appendedScripts,
		removedScripts,
		initFontCalls,
		errors,
		apiEvents
	};
}

function attachRealApiBaseRefresh(api, viewer, Asc, options = {}) {
	const noop = () => {};
	const c_oAscAsyncActionType = { Empty: -1, Information: 0, BlockInteraction: 1 };
	const c_oAscAsyncAction = { Open: 0, RefreshFile: 1, Disconnect: 10 };
	const c_oAscRestrictionType = { None: 0, View: 1, OnlySignatures: 8 };
	const c_oCloseCode = { quiet: 1 };
	const fullAsc = {
		...Asc,
		c_oAscAsyncActionType,
		c_oAscAsyncAction,
		c_oAscRestrictionType
	};
	const AscCommon = {
		c_oEditorId: { Spreadsheet: 'spreadsheet' },
		c_oCloseCode,
		History: { Clear: noop },
		g_oTableId: { Clear: noop },
		g_oIdCounter: { Clear: noop },
		CollaborativeEditing: { Clear: noop, Set_GlobalLock: noop },
		CDocsCoApi: function() {
			this.disconnect = noop;
		}
	};
	const globals = {
		Asc: fullAsc,
		AscCommon,
		c_oEditorId: AscCommon.c_oEditorId,
		c_oAscAsyncActionType,
		c_oAscAsyncAction,
		c_oAscError: Asc.c_oAscError,
		c_oCloseCode,
		clearTimeout: () => {},
		_callbacks: {},
		window: {}
	};

	const names = [
		'_runAbortScope',
		'_abortPendingDocumentLoad',
		'_pausePluginQueueForRefresh',
		'_finishPluginQueuePause',
		'_finishPdfEngineLoadFailure',
		'isPluginQueueSuspended',
		'endOpenAction',
		'endDisconnectAction',
		'clearWaitNotIdle',
		'endServerIdWaitAction',
		'endFontLoadAction',
		'endImageLoadAction',
		'endApplyChangesAction',
		'endOpenSilentMode',
		'sync_StartAction',
		'sync_EndAction',
		'isActionWithRestriction',
		'isLongActionBase',
		'incrementCounterLongAction',
		'decrementCounterLongAction',
		'incrementCounterActionRestriction',
		'decrementCounterActionRestriction',
		'asc_refreshFile',
		'reopenFileWithReconnection'
	];

	for (const name of names) {
		api[name] = vm.runInNewContext('(' + method(apiBaseSource, name, 'baseEditorsApi.prototype.') + ')', globals);
	}
	for (const name of ['asc_registerCallback', '_getPdfLoadEventCallbacks']) {
		api[name] = vm.runInNewContext('(' + method(wordApiSource, name, 'asc_docs_api.prototype.') + ')', globals);
	}

	api.DocumentRenderer = viewer;
	api.documentIsWopi = false;
	api.DocInfo = { get_Id: () => 'doc-1' };
	api.internalEvents = {};
	api.IsLongActionCurrent = 0;
	api.LongActionCallbacks = [];
	api.LongActionCallbacksParams = [];
	api.IsActionRestrictionCurrent = 0;
	api.IsActionRestrictionPrev = null;
	api.restrictions = 0;
	api.ServerIdWaitAction = null;
	api.isDisconnectActionActive = false;
	api.isOpenActionActive = false;
	api.isRefreshInProgress = false;
	api.CoAuthoringApi = { disconnect: noop };
	api._coAuthoringInit = noop;
	api.asc_setDocInfo = info => { api.DocInfo = info; };
	api.asc_setRestriction = noop;
	api.macroRecorder = { stop: noop };
	api.onUpdateRestrictions = noop;
	api.checkInputMode = noop;
	api.getRestrictionSettings = () => null;
	if (options.onError) {
		api.asc_registerCallback('asc_onError', options.onError);
	}
	return { globals, c_oAscAsyncActionType, c_oAscAsyncAction, c_oAscRestrictionType };
}

test('opens the native module with one request', async () => {
	const Asc = createErrorCodes();
	assert.equal(Asc.c_oAscError.ID.PdfWasmLoadError, -1204);
	assert.equal(Asc.c_oAscError.ID.PdfWasmInitError, -1205);

	const cases = ['application/wasm', '  Application/WASM  '];
	for (const mime of cases) {
		const fetchCalls = [];
		const streamCalls = [];
		const instantiateCalls = [];
		const response = makeFakeResponse({ status: 200, contentType: mime });
		const moduleObj = { tag: 'compiled-stream-' + mime };
		const instanceObj = { exports: { ok: true } };

		const harness = createLoaderHarness({
			fetch(url, init) {
				assert.equal(this, harness.window, 'window.fetch must stay bound to window');
				fetchCalls.push({ url, init });
				return Promise.resolve(response);
			},
			WebAssembly: {
				compileStreaming(res) {
					streamCalls.push(res);
					return Promise.resolve(moduleObj);
				},
				compile() {
					assert.fail('WebAssembly.compile must not be called on streaming path');
				},
				instantiate(mod, imports) {
					instantiateCalls.push({ mod, imports });
					return Promise.resolve(instanceObj);
				}
			}
		});

		const controller = new AbortController();
		const imports = { a: { env: 1 } };
		const result = await harness.loadPdfWasm('https://example.test/drawingfile.wasm', imports, controller.signal, () => true);

		assert.equal(fetchCalls.length, 1);
		assert.equal(fetchCalls[0].url, 'https://example.test/drawingfile.wasm');
		assert.equal(fetchCalls[0].init.credentials, 'same-origin');
		assert.equal(fetchCalls[0].init.cache, undefined);
		assert.equal(fetchCalls[0].init.signal, controller.signal);
		assert.equal(streamCalls.length, 1);
		assert.equal(streamCalls[0], response);
		assert.equal(response.getArrayBufferCalls(), 0);
		assert.equal(instantiateCalls.length, 1);
		assert.equal(instantiateCalls[0].mod, moduleObj);
		assert.equal(instantiateCalls[0].imports, imports);
		assert.equal(result.instance, instanceObj);
		assert.equal(result.module, moduleObj);
	}
});

test('uses the same response when streaming is unavailable', async () => {
	const scenarios = [
		{ name: 'octet-stream', contentType: 'application/octet-stream', hasCompileStreaming: true, hasCompile: true, body: undefined },
		{ name: 'mime-with-charset', contentType: 'application/wasm; charset=utf-8', hasCompileStreaming: true, hasCompile: true, body: undefined },
		{ name: 'no-compileStreaming', contentType: 'application/wasm', hasCompileStreaming: false, hasCompile: true, body: undefined },
		{ name: 'null-body', contentType: 'application/wasm', hasCompileStreaming: true, hasCompile: true, body: null },
		{ name: 'no-compile-fallback-instantiate-bytes', contentType: 'application/octet-stream', hasCompileStreaming: false, hasCompile: false, body: undefined }
	];

	for (const sc of scenarios) {
		const fetchCalls = [];
		const bytes = new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0]).buffer;
		const response = makeFakeResponse({
			status: 200,
			contentType: sc.contentType,
			body: sc.body,
			arrayBuffer: () => Promise.resolve(bytes)
		});

		let compileCalls = 0;
		let instantiateCalls = 0;
		const moduleObj = { tag: sc.name };
		const instanceObj = { exports: { scenario: sc.name } };

		const wasmApi = {
			instantiate(arg, imports) {
				instantiateCalls++;
				if (sc.hasCompile) {
					assert.equal(arg, moduleObj);
					return Promise.resolve(instanceObj);
				}
				assert.equal(arg, bytes);
				return Promise.resolve({ instance: instanceObj, module: moduleObj });
			}
		};
		if (sc.hasCompileStreaming) {
			wasmApi.compileStreaming = () => {
				assert.fail('compileStreaming must not be used for ' + sc.name);
			};
		}
		if (sc.hasCompile) {
			wasmApi.compile = buf => {
				compileCalls++;
				assert.equal(buf, bytes);
				return Promise.resolve(moduleObj);
			};
		}

		const harness = createLoaderHarness({
			fetch(url, init) {
				fetchCalls.push({ url, init });
				return Promise.resolve(response);
			},
			WebAssembly: wasmApi
		});

		const result = await harness.loadPdfWasm('https://example.test/drawingfile.wasm', { a: {} }, null, () => true);
		assert.equal(fetchCalls.length, 1, sc.name);
		assert.equal(response.getArrayBufferCalls(), 1, sc.name);
		assert.equal(compileCalls, sc.hasCompile ? 1 : 0, sc.name);
		assert.equal(instantiateCalls, 1, sc.name);
		assert.equal(result.instance, instanceObj, sc.name);
		assert.equal(result.module, moduleObj, sc.name);
	}
});

test('retries temporary WASM failures within the request limit', async () => {
	// 1. Retries 503 -> 502 -> 200 with exact 500/2000 ms delays and cache: "reload" only on retries.
	// Also checks that an unresolved or rejected body.cancel() does not block scheduling.
	const timers = createFakeTimers();
	const fetchCalls = [];
	let cancel1Calls = 0;
	let cancel2Calls = 0;
	const responses = [
		makeFakeResponse({
			status: 503,
			body: {
				locked: false,
				cancel() {
					cancel1Calls++;
					return new Promise(() => {}); // Never settles.
				}
			}
		}),
		makeFakeResponse({
			status: 502,
			body: {
				locked: false,
				cancel() {
					cancel2Calls++;
					return Promise.reject(new Error('cancel failed'));
				}
			}
		}),
		makeFakeResponse({ status: 200, contentType: 'application/wasm' })
	];

	const harness = createLoaderHarness({
		timers,
		fetch(url, init) {
			assert.equal(this, harness.window);
			fetchCalls.push({ url, init });
			return Promise.resolve(responses[fetchCalls.length - 1]);
		}
	});

	const promise = harness.loadPdfWasm('https://example.test/drawingfile.wasm', { a: {} }, null, () => true);
	await flushMicrotasks();
	assert.equal(fetchCalls.length, 1);
	assert.equal(fetchCalls[0].init.cache, undefined);
	assert.equal(cancel1Calls, 1);
	assert.equal(timers.pendingCount(), 1);
	assert.equal(timers.runNext(), 500);

	await flushMicrotasks();
	assert.equal(fetchCalls.length, 2);
	assert.equal(fetchCalls[1].init.cache, 'reload');
	assert.equal(cancel2Calls, 1);
	assert.equal(timers.pendingCount(), 1);
	assert.equal(timers.runNext(), 2000);

	const result = await promise;
	assert.equal(fetchCalls.length, 3);
	assert.equal(fetchCalls[2].init.cache, 'reload');
	assert.ok(result.instance && result.module);

	// 2. All retryable statuses 408/500/502/503/504 retry and exhaust at 3 fetches, calling body.cancel() on the 3rd too.
	for (const status of [408, 500, 502, 503, 504]) {
		const t = createFakeTimers();
		const resList = [
			makeFakeResponse({ status }),
			makeFakeResponse({ status }),
			makeFakeResponse({ status })
		];
		let count = 0;
		const h = createLoaderHarness({
			timers: t,
			fetch() {
				return Promise.resolve(resList[count++]);
			}
		});
		const p = h.loadPdfWasm('https://example.test/drawingfile.wasm', {}, null, () => true);
		p.catch(() => {});
		await flushMicrotasks();
		assert.equal(t.runNext(), 500);
		await flushMicrotasks();
		assert.equal(t.runNext(), 2000);
		await assert.rejects(p, err => err && err.kind === 'load');
		assert.equal(count, 3);
		assert.equal(resList[0].getCancelCalls(), 1);
		assert.equal(resList[1].getCancelCalls(), 1);
		assert.equal(resList[2].getCancelCalls(), 1);
	}

	// 3. Terminal statuses call body.cancel() once without retrying.
	for (const status of [206, 403, 404, 429]) {
		const res = makeFakeResponse({ status });
		let count = 0;
		const h = createLoaderHarness({
			fetch() {
				count++;
				return Promise.resolve(res);
			}
		});
		await assert.rejects(
			h.loadPdfWasm('https://example.test/drawingfile.wasm', {}, null, () => true),
			err => err && err.kind === 'load'
		);
		assert.equal(count, 1);
		assert.equal(res.getCancelCalls(), 1);
	}

	// 4. Cancellation immediately after response headers calls body.cancel() and stops without retry.
	{
		let resolveFetch;
		const controller = new AbortController();
		const res = makeFakeResponse({ status: 200 });
		const h = createLoaderHarness({
			fetch() {
				return new Promise(resolve => { resolveFetch = resolve; });
			}
		});
		const p = h.loadPdfWasm('https://example.test/drawingfile.wasm', {}, controller.signal, () => true);
		controller.abort();
		resolveFetch(res);
		await assert.rejects(p, err => err && err.kind === 'abort');
		assert.equal(res.getCancelCalls(), 1);
	}

	// 5. Cancelling during retry delay clears setTimeout immediately both with AbortController and without it (onTimer).
	{
		const t = createFakeTimers();
		const controller = new AbortController();
		const h = createLoaderHarness({
			timers: t,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 503 }))
		});
		const p = h.loadPdfWasm('https://example.test/drawingfile.wasm', {}, controller.signal, () => true);
		p.catch(() => {});
		await flushMicrotasks();
		assert.equal(t.pendingCount(), 1);
		controller.abort();
		assert.equal(t.pendingCount(), 0);
		await assert.rejects(p, err => err && err.kind === 'abort');
	}
	{
		const t = createFakeTimers();
		let cancelTimerFn = null;
		const h = createLoaderHarness({
			timers: t,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 503 }))
		});
		const p = h.loadPdfWasm('https://example.test/drawingfile.wasm', {}, null, () => true, fn => { cancelTimerFn = fn; });
		p.catch(() => {});
		await flushMicrotasks();
		assert.equal(t.pendingCount(), 1);
		assert.equal(typeof cancelTimerFn, 'function');
		cancelTimerFn();
		assert.equal(t.pendingCount(), 0);
		await assert.rejects(p, err => err && err.kind === 'abort');
	}
});

test('distinguishes transfer failures from WASM initialization failures', async () => {
	// 1. Terminal HTTP statuses, sync fetch throw, async non-network fetch rejection, malformed Response -> load immediately.
	for (const status of [206, 403, 404, 429]) {
		let calls = 0;
		const h = createLoaderHarness({
			fetch() {
				calls++;
				return Promise.resolve(makeFakeResponse({ status }));
			}
		});
		await assert.rejects(h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true), err => err.kind === 'load');
		assert.equal(calls, 1);
	}

	{
		let calls = 0;
		const h = createLoaderHarness({
			fetch() {
				calls++;
				throw new TypeError('sync fetch failure');
			}
		});
		await assert.rejects(h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true), err => err.kind === 'load');
		assert.equal(calls, 1);
	}

	{
		let calls = 0;
		const h = createLoaderHarness({
			fetch() {
				calls++;
				return Promise.reject(new Error('non-network rejection'));
			}
		});
		await assert.rejects(h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true), err => err.kind === 'load');
		assert.equal(calls, 1);
	}

	{
		// Response missing headers.get and arrayBuffer on buffer path -> load immediately without retry.
		let calls = 0;
		const h = createLoaderHarness({
			fetch() {
				calls++;
				return Promise.resolve(makeFakeResponse({ status: 200, headers: {}, arrayBuffer: null }));
			}
		});
		await assert.rejects(h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true), err => err.kind === 'load');
		assert.equal(calls, 1);
	}

	// 2. Cross-context TypeError (by name === "TypeError") and arrayBuffer() DOMException retry and exhaust as load.
	{
		const t = createFakeTimers();
		let calls = 0;
		const h = createLoaderHarness({
			timers: t,
			fetch() {
				calls++;
				const foreignTypeError = vm.runInNewContext('new TypeError("failed to fetch")');
				return Promise.reject(foreignTypeError);
			}
		});
		const p = h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true);
		p.catch(() => {});
		await flushMicrotasks();
		t.runNext();
		await flushMicrotasks();
		t.runNext();
		await assert.rejects(p, err => err.kind === 'load');
		assert.equal(calls, 3);
	}

	{
		const t = createFakeTimers();
		let calls = 0;
		const h = createLoaderHarness({
			timers: t,
			fetch() {
				calls++;
				return Promise.resolve(makeFakeResponse({
					status: 200,
					contentType: 'application/octet-stream',
					arrayBuffer() {
						const err = new Error('body read interrupted');
						err.name = 'AbortError';
						return Promise.reject(err);
					}
				}));
			}
		});
		const p = h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true);
		p.catch(() => {});
		await flushMicrotasks();
		t.runNext();
		await flushMicrotasks();
		t.runNext();
		await assert.rejects(p, err => err.kind === 'load');
		assert.equal(calls, 3);
	}

	// 3. CompileError, LinkError, and sync throw from compile/instantiate -> init immediately (1 fetch).
	for (const errFactory of [
		() => new WebAssembly.CompileError('corrupt wasm'),
		() => new WebAssembly.LinkError('missing import')
	]) {
		let calls = 0;
		const isLink = errFactory() instanceof WebAssembly.LinkError;
		const h = createLoaderHarness({
			fetch() {
				calls++;
				return Promise.resolve(makeFakeResponse({ status: 200, contentType: 'application/octet-stream' }));
			},
			WebAssembly: {
				compile() {
					return isLink ? Promise.resolve({ tag: 'mod' }) : Promise.reject(errFactory());
				},
				instantiate() {
					return Promise.reject(errFactory());
				}
			}
		});
		await assert.rejects(h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true), err => err.kind === 'init');
		assert.equal(calls, 1);
	}

	for (const syncStage of ['compile', 'instantiate']) {
		let calls = 0;
		const h = createLoaderHarness({
			fetch() {
				calls++;
				return Promise.resolve(makeFakeResponse({ status: 200, contentType: 'application/octet-stream' }));
			},
			WebAssembly: {
				compile() {
					if (syncStage === 'compile') throw new Error('sync compile throw');
					return Promise.resolve({ tag: 'mod' });
				},
				instantiate() {
					if (syncStage === 'instantiate') throw new Error('sync instantiate throw');
					return Promise.resolve({ exports: {} });
				}
			}
		});
		await assert.rejects(h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true), err => err.kind === 'init');
		assert.equal(calls, 1);
	}

	// 4. signal.aborted or !isCurrent() (with signal === null) during fetch, compileStreaming, arrayBuffer, compile, instantiate -> abort.
	for (const cancelMode of ['signal', 'isCurrent']) {
		for (const stage of ['fetch', 'compileStreaming', 'arrayBuffer', 'compile', 'instantiate']) {
			const controller = cancelMode === 'signal' ? new AbortController() : null;
			let current = true;
			let triggerReject;
			const h = createLoaderHarness({
				fetch() {
					if (stage === 'fetch') {
						return new Promise((_, reject) => { triggerReject = reject; });
					}
					const ct = stage === 'compileStreaming' ? 'application/wasm' : 'application/octet-stream';
					return Promise.resolve(makeFakeResponse({
						status: 200,
						contentType: ct,
						arrayBuffer: stage === 'arrayBuffer'
							? () => new Promise((_, reject) => { triggerReject = reject; })
							: undefined
					}));
				},
				WebAssembly: {
					compileStreaming() {
						if (stage === 'compileStreaming') {
							return new Promise((_, reject) => { triggerReject = reject; });
						}
						return Promise.resolve({ tag: 'm' });
					},
					compile() {
						if (stage === 'compile') {
							return new Promise((_, reject) => { triggerReject = reject; });
						}
						return Promise.resolve({ tag: 'm' });
					},
					instantiate() {
						if (stage === 'instantiate') {
							return new Promise((_, reject) => { triggerReject = reject; });
						}
						return Promise.resolve({ exports: {} });
					}
				}
			});

			const p = h.loadPdfWasm('https://example.test/a.wasm', {}, controller ? controller.signal : null, () => current);
			await flushMicrotasks();
			if (controller) controller.abort();
			else current = false;
			triggerReject(new TypeError('aborted at ' + stage));
			await assert.rejects(p, err => err && err.kind === 'abort', 'abort via ' + cancelMode + ' at stage ' + stage);
		}
	}
});

test('classifies streaming and response failures', async () => {
	// 1. Streaming read errors (TypeError, NetworkError, AbortError) retry on a fresh response.
	for (const errName of ['TypeError', 'NetworkError', 'AbortError']) {
		const t = createFakeTimers();
		let calls = 0;
		let firstRes = null;
		const h = createLoaderHarness({
			timers: t,
			fetch() {
				calls++;
				const res = makeFakeResponse({ status: 200, contentType: 'application/wasm' });
				if (calls === 1) firstRes = res;
				return Promise.resolve(res);
			},
			WebAssembly: {
				compileStreaming(res) {
					if (calls === 1) {
						if (errName === 'NetworkError') res.body.locked = true;
						const err = new Error('stream read failed');
						err.name = errName;
						return Promise.reject(err);
					}
					return Promise.resolve({ tag: 'ok-mod' });
				},
				instantiate(mod) {
					return Promise.resolve({ exports: { mod } });
				}
			}
		});

		const p = h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true);
		await flushMicrotasks();
		assert.equal(calls, 1);
		assert.equal(firstRes.getCancelCalls(), errName === 'NetworkError' ? 0 : 1);
		assert.equal(t.runNext(), 500);
		const result = await p;
		assert.equal(calls, 2);
		assert.ok(result.instance);
	}

	// 2. Used or locked response fails immediately with load (-1204) without retry and without body.cancel()
	// on BOTH streaming and arrayBuffer paths.
	for (const contentType of ['application/wasm', 'application/octet-stream']) {
		for (const mode of ['bodyUsed', 'bodyLocked']) {
			let calls = 0;
			const res = makeFakeResponse({
				status: 200,
				contentType,
				bodyUsed: mode === 'bodyUsed',
				body: {
					locked: mode === 'bodyLocked',
					cancel() {
						assert.fail('body.cancel must not be called on used/locked response');
					}
				}
			});
			const h = createLoaderHarness({
				fetch() {
					calls++;
					return Promise.resolve(res);
				}
			});
			await assert.rejects(
				h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true),
				err => err && err.kind === 'load',
				contentType + ' / ' + mode
			);
			assert.equal(calls, 1, contentType + ' / ' + mode);
			assert.equal(res.getArrayBufferCalls(), 0, contentType + ' / ' + mode);
		}
	}

	// 3. TypeError from separate WebAssembly.instantiate(module, imports) fails immediately as init (-1205).
	{
		let calls = 0;
		const h = createLoaderHarness({
			fetch() {
				calls++;
				return Promise.resolve(makeFakeResponse({ status: 200, contentType: 'application/wasm' }));
			},
			WebAssembly: {
				compileStreaming() {
					return Promise.resolve({ tag: 'compiled' });
				},
				instantiate() {
					return Promise.reject(new TypeError('invalid import object'));
				}
			}
		});
		await assert.rejects(
			h.loadPdfWasm('https://example.test/a.wasm', {}, null, () => true),
			err => err && err.kind === 'init'
		);
		assert.equal(calls, 1);
	}
});

test('opens only the latest pending PDF', () => {
	// 1. Direct CViewer.open replaces pending data/password; checkModule() without args keeps pending data; missing password resets to undefined.
	const h = createViewerHarness({
		createFile(data) {
			return {
				data,
				password: undefined,
				SearchResults: {},
				isValid: () => true,
				isNeedPassword: () => false,
				close() {}
			};
		}
	});

	const data1 = new Uint8Array([1]);
	const data2 = new Uint8Array([2]);
	const data3 = new Uint8Array([3]);

	h.viewer.open(data1, 'secret-1');
	assert.equal(h.appendedScripts.length, 1);
	assert.equal(h.viewer.moduleState, h.ModuleState.Loading);
	assert.equal(h.viewer._fileData, data1);
	assert.equal(h.viewer._filePassword, 'secret-1');

	// Direct checkModule() with no args preserves pending data/password.
	assert.equal(h.viewer.checkModule(), false);
	assert.equal(h.viewer._fileData, data1);
	assert.equal(h.viewer._filePassword, 'secret-1');

	h.viewer.open(data2, 'secret-2');
	assert.equal(h.appendedScripts.length, 1);
	assert.equal(h.viewer._fileData, data2);
	assert.equal(h.viewer._filePassword, 'secret-2');

	h.viewer.open(data3);
	assert.equal(h.appendedScripts.length, 1);
	assert.equal(h.viewer._fileData, data3);
	assert.equal(h.viewer._filePassword, undefined);

	h.appendedScripts[0].ascPdfWasmOwner.ready();
	assert.equal(h.viewer.afterOpenCalls.length, 1);
	assert.equal(h.viewer.file.data, data3);
	assert.equal(h.api.currentPassword, undefined);

	// 2. Synchronous readiness inside head.appendChild opens the PDF exactly once.
	const syncHarness = createViewerHarness({
		onAppendScript(scriptElem) {
			scriptElem.ascPdfWasmOwner.ready();
		}
	});
	const dataSync = new Uint8Array([9]);
	syncHarness.viewer.open(dataSync, 'sync-pass');
	assert.equal(syncHarness.viewer.moduleState, syncHarness.ModuleState.Loaded);
	assert.equal(syncHarness.viewer.afterOpenCalls.length, 1);
	assert.equal(syncHarness.viewer.file.data, dataSync);
	assert.equal(syncHarness.api.currentPassword, 'sync-pass');
});

function makeAbortablePendingFetch(onSignal) {
	return function(url, init) {
		const signal = init && init.signal;
		if (onSignal) {
			onSignal(signal);
		}
		return new Promise((_, reject) => {
			if (!signal) return;
			const onAbort = () => reject(new TypeError('Aborted'));
			if (signal.aborted) {
				onAbort();
			} else {
				signal.addEventListener('abort', onAbort, { once: true });
			}
		});
	};
}

test('cancels a pending fetch and a scheduled retry on close', async () => {
	// 1. Cancel active fetch on close() when this.file is null.
	{
		let capturedSignal = null;
		const h = createViewerHarness({
			fetch: makeAbortablePendingFetch(signal => { capturedSignal = signal; })
		});
		h.viewer.open(new Uint8Array([1]));
		const script = h.appendedScripts[0];
		script.ascPdfWasmOwner.start('https://example.test/drawingfile.wasm', {}, () => {});
		assert.ok(capturedSignal && !capturedSignal.aborted);
		assert.equal(h.window.AscViewer.onLoadModule, undefined, 'managed mode does not touch global onLoadModule');

		h.viewer.close();
		await flushMicrotasks();
		assert.equal(capturedSignal.aborted, true);
		assert.equal(h.viewer.moduleState, h.ModuleState.None);
		assert.equal(h.viewer._fileData, null);
		assert.equal(h.viewer._filePassword, undefined);
		assert.equal(h.window.AscViewer.onLoadModule, undefined);
		assert.equal(h.removedScripts.length, 1);
		assert.ok(script.ascPdfWasmOwner);
		assert.equal(script.ascPdfWasmOwner.isCurrent(), false);
		assert.equal(h.timers.pendingCount(), 0);
		assert.equal(h.errors.length, 0);
	}

	// 2. Cancel scheduled retry timer on close() even without global AbortController and with detached scriptElem.
	{
		const timers = createFakeTimers();
		const h = createViewerHarness({
			timers,
			disableAbortController: true,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 503 }))
		});
		h.viewer.open(new Uint8Array([2]));
		const script = h.appendedScripts[0];
		script.parentNode = null; // Detached before cancel (e.g. intercepted appendChild).
		script.ascPdfWasmOwner.start('https://example.test/drawingfile.wasm', {}, () => {});
		await flushMicrotasks();
		assert.equal(timers.pendingCount(), 1);

		h.viewer.close();
		await flushMicrotasks();
		assert.equal(timers.pendingCount(), 0);
		assert.equal(h.viewer.moduleState, h.ModuleState.None);
		assert.equal(h.errors.length, 0);
	}
});

test('keeps a loaded WASM module across close and reopen', async () => {
	const h = createViewerHarness();
	const dataA = new Uint8Array([1]);
	const dataB = new Uint8Array([2]);

	h.viewer.open(dataA);
	assert.equal(h.appendedScripts.length, 1);
	assert.equal(h.window.AscViewer.onLoadModule, undefined, 'managed mode leaves global onLoadModule untouched');

	h.appendedScripts[0].ascPdfWasmOwner.ready();
	assert.equal(h.viewer.moduleState, h.ModuleState.Loaded);
	assert.equal(h.window.AscViewer.onLoadModule, undefined);
	assert.equal(h.initFontCalls.length, 1);

	// Repeated standalone onLoadModule is idempotent.
	h.viewer.onLoadModule();
	assert.equal(h.initFontCalls.length, 1);

	h.viewer.close();
	h.viewer.cancelPendingLoad();
	assert.equal(h.viewer.moduleState, h.ModuleState.Loaded);

	h.viewer.open(dataB);
	assert.equal(h.appendedScripts.length, 1, 'must not reload drawingfile.js after Loaded');
	assert.equal(h.viewer.afterOpenCalls.length, 2);
	assert.equal(h.viewer.file.data, dataB);

	// Compatibility mode (!managed) sets global onLoadModule and clears it only by reference match.
	{
		const compat = createViewerHarness({ noCurrentScript: true });
		compat.viewer.open(dataA);
		assert.equal(compat.appendedScripts[0].ascPdfWasmOwner, undefined);
		assert.equal(typeof compat.window.AscViewer.onLoadModule, 'function');
		const registered = compat.window.AscViewer.onLoadModule;
		registered();
		assert.equal(compat.viewer.moduleState, compat.ModuleState.Loaded);
		assert.equal(compat.window.AscViewer.onLoadModule, undefined);
		assert.equal(compat.viewer.afterOpenCalls.length, 1);
	}
	{
		const compatOther = createViewerHarness({ noCurrentScript: true });
		compatOther.viewer.open(dataA);
		const foreignCallback = () => {};
		compatOther.window.AscViewer.onLoadModule = foreignCallback;
		compatOther.appendedScripts[0].onerror();
		assert.equal(compatOther.viewer.moduleState, compatOther.ModuleState.None);
		assert.equal(compatOther.window.AscViewer.onLoadModule, foreignCallback, 'must not delete a foreign callback');
	}

	// Direct onLoadModule() during an active WASM fetch aborts the fetch, clears _moduleLoad, and settles to Loaded.
	{
		let capturedSignal = null;
		const directFetch = createViewerHarness({
			fetch: makeAbortablePendingFetch(signal => { capturedSignal = signal; })
		});
		directFetch.viewer.open(dataA);
		const owner = directFetch.appendedScripts[0].ascPdfWasmOwner;
		owner.start('https://example.test/drawingfile.wasm', {}, () => {});
		assert.ok(capturedSignal && !capturedSignal.aborted);

		directFetch.viewer.onLoadModule();
		await flushMicrotasks();
		assert.equal(capturedSignal.aborted, true, 'direct onLoadModule must abort in-flight WASM fetch');
		assert.equal(directFetch.viewer.moduleState, directFetch.ModuleState.Loaded);
		assert.equal(owner.isCurrent(), false);
		assert.equal(directFetch.viewer.afterOpenCalls.length, 1);
		owner.failInitialization();
		assert.equal(directFetch.viewer.moduleState, directFetch.ModuleState.Loaded);
		assert.equal(directFetch.timers.pendingCount(), 0);
		assert.equal(directFetch.errors.length, 0);
	}

	// Direct onLoadModule() during a pending WASM retry timer cancels the timer immediately and settles to Loaded.
	{
		const timers = createFakeTimers();
		const directTimer = createViewerHarness({
			timers,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 503 }))
		});
		directTimer.viewer.open(dataA);
		const owner = directTimer.appendedScripts[0].ascPdfWasmOwner;
		owner.start('https://example.test/drawingfile.wasm', {}, () => {});
		await flushMicrotasks();
		assert.equal(timers.pendingCount(), 1);

		directTimer.viewer.onLoadModule();
		await flushMicrotasks();
		assert.equal(timers.pendingCount(), 0, 'direct onLoadModule must cancel pending WASM retry timer');
		assert.equal(directTimer.viewer.moduleState, directTimer.ModuleState.Loaded);
		assert.equal(owner.isCurrent(), false);
		assert.equal(directTimer.viewer.afterOpenCalls.length, 1);
		assert.equal(directTimer.errors.length, 0);
	}
});

test('ignores a late engine result after reopening', async () => {
	let resolveFetchA;
	let fetchCount = 0;
	const h = createViewerHarness({
		fetch() {
			fetchCount++;
			if (fetchCount === 1) {
				return new Promise(resolve => { resolveFetchA = resolve; });
			}
			return Promise.resolve(makeFakeResponse({ status: 200, contentType: 'application/wasm' }));
		}
	});

	const dataA = new Uint8Array([10]);
	const dataB = new Uint8Array([20]);

	h.viewer.open(dataA);
	const ownerA = h.appendedScripts[0].ascPdfWasmOwner;
	let receiveACalls = 0;
	ownerA.start('https://example.test/drawingfile.wasm', {}, () => { receiveACalls++; });

	h.viewer.close();
	h.viewer.open(dataB);
	const ownerB = h.appendedScripts[1].ascPdfWasmOwner;

	// Resolve stale fetch A and also invoke stale ownerA.ready() directly.
	resolveFetchA(makeFakeResponse({ status: 200, contentType: 'application/wasm' }));
	await flushMicrotasks();
	ownerA.ready();
	assert.equal(receiveACalls, 0);
	assert.equal(h.viewer.afterOpenCalls.length, 0);
	assert.equal(h.timers.pendingCount(), 0);
	assert.equal(h.errors.length, 0);

	// Now complete B normally.
	let receiveBCalls = 0;
	ownerB.start('https://example.test/drawingfile.wasm', {}, () => {
		receiveBCalls++;
		ownerB.ready();
	});
	await flushMicrotasks();
	assert.equal(receiveBCalls, 1);
	assert.equal(h.viewer.afterOpenCalls.length, 1);
	assert.equal(h.viewer.file.data, dataB);
	assert.equal(h.timers.pendingCount(), 0);
	assert.equal(h.errors.length, 0);
});

test('cancels the old WASM load when refresh is accepted', async () => {
	let capturedSignal = null;
	const receivedErrors = [];
	const h = createViewerHarness({
		fetch: makeAbortablePendingFetch(signal => { capturedSignal = signal; })
	});
	attachRealApiBaseRefresh(h.api, h.viewer, h.Asc, {
		onError: (...args) => receivedErrors.push(args)
	});

	h.viewer.open(new Uint8Array([1]));
	const ownerA = h.appendedScripts[0].ascPdfWasmOwner;
	ownerA.start('https://example.test/drawingfile.wasm', {}, () => {});
	assert.equal(capturedSignal.aborted, false);

	h.api.asc_refreshFile({ get_Id: () => 'doc-2', asc_getOptions: () => ({}) });
	await flushMicrotasks();
	assert.equal(capturedSignal.aborted, true);
	assert.equal(ownerA.isCurrent(), false);
	assert.equal(h.viewer.moduleState, h.ModuleState.None);
	assert.equal(h.timers.pendingCount(), 0);
	assert.deepEqual(receivedErrors, []);
	assert.equal(h.errors.length, 0);
});

test('cancels the old WASM load when refresh is rejected as an infinity loop', async () => {
	let capturedSignal = null;
	const receivedErrors = [];
	const h = createViewerHarness({
		fetch: makeAbortablePendingFetch(signal => { capturedSignal = signal; })
	});
	attachRealApiBaseRefresh(h.api, h.viewer, h.Asc, {
		onError: (...args) => receivedErrors.push(args)
	});

	h.viewer.open(new Uint8Array([1]));
	const ownerA = h.appendedScripts[0].ascPdfWasmOwner;
	ownerA.start('https://example.test/drawingfile.wasm', {}, () => {});
	assert.equal(capturedSignal.aborted, false);

	h.api.asc_refreshFile({ get_Id: () => 'doc-1' });
	await flushMicrotasks();
	assert.equal(capturedSignal.aborted, true);
	assert.equal(ownerA.isCurrent(), false);
	assert.equal(h.viewer.moduleState, h.ModuleState.None);
	assert.equal(h.timers.pendingCount(), 0);
	assert.deepEqual(receivedErrors, []);
	assert.equal(h.errors.length, 0);
	assert.ok(h.apiEvents.some(e => e[0] === 'asc_onDocumentUpdateVersion'));

	// Late ready() from the cancelled owner does nothing.
	ownerA.ready();
	assert.equal(h.viewer.afterOpenCalls.length, 0);
	assert.equal(h.timers.pendingCount(), 0);
	assert.deepEqual(receivedErrors, []);
	assert.equal(h.errors.length, 0);
});

test('routes terminal WASM load and init errors through _finishPdfEngineLoadFailure', async () => {
	for (const scenario of [
		{
			name: 'load-404',
			code: -1204,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 404 }))
		},
		{
			name: 'init-compile',
			code: -1205,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 200, contentType: 'application/wasm' })),
			WebAssembly: {
				Memory: function() {},
				instantiateStreaming: function() {},
				compileStreaming: () => Promise.reject(new WebAssembly.CompileError('corrupt wasm')),
				instantiate: async () => ({ exports: {} })
			}
		}
	]) {
		const timers = createFakeTimers();
		const received = [];
		const h = createViewerHarness({
			timers,
			fetch: scenario.fetch,
			...(scenario.WebAssembly ? { WebAssembly: scenario.WebAssembly } : {})
		});
		const { c_oAscAsyncActionType, c_oAscAsyncAction } = attachRealApiBaseRefresh(h.api, h.viewer, h.Asc, {
			onError: (code, level) => received.push([code, level])
		});
		const ended = [];
		h.api.asc_registerCallback('asc_onEndAction', (type, id) => ended.push([type, id]));
		h.api.isOpenActionActive = true;
		h.api.isRefreshInProgress = true;
		h.api.IsLongActionCurrent = 1;
		h.api.ServerIdWaitAction = [c_oAscAsyncActionType.Information, c_oAscAsyncAction.RefreshFile];

		h.viewer.open(new Uint8Array([1]));
		const owner = h.appendedScripts[0].ascPdfWasmOwner;
		owner.start('https://example.test/drawingfile.wasm', {}, () => {});
		await flushMicrotasks();

		assert.equal(h.viewer.moduleState, h.ModuleState.None);
		assert.equal(h.viewer._fileData, null);
		assert.equal(h.viewer._filePassword, undefined);
		assert.deepEqual(received, [], 'error delivery is deferred to tick(0) for ' + scenario.name);
		assert.equal(timers.pendingCount(), 1);

		// Repeated failure signal from the settled owner schedules nothing.
		owner.failInitialization();
		assert.equal(timers.pendingCount(), 1);

		assert.equal(timers.runNext(), 0);
		assert.equal(h.api.isOpenActionActive, false);
		assert.equal(h.api.isRefreshInProgress, false);
		assert.equal(h.api.ServerIdWaitAction, null);
		assert.equal(h.api.IsLongActionCurrent, 0);
		assert.deepEqual(ended, [
			[c_oAscAsyncActionType.BlockInteraction, c_oAscAsyncAction.Open],
			[c_oAscAsyncActionType.Information, c_oAscAsyncAction.RefreshFile]
		]);
		assert.deepEqual(received, [[scenario.code, -1]]);
	}

	// Closing or reopening before the deferred 0ms dispatch suppresses _finishPdfEngineLoadFailure.
	for (const action of ['close', 'reopen']) {
		const timers = createFakeTimers();
		const received = [];
		const h = createViewerHarness({
			timers,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 404 }))
		});
		attachRealApiBaseRefresh(h.api, h.viewer, h.Asc, {
			onError: (code, level) => received.push([code, level])
		});

		h.viewer.open(new Uint8Array([1]));
		h.appendedScripts[0].ascPdfWasmOwner.start('https://example.test/drawingfile.wasm', {}, () => {});
		await flushMicrotasks();
		assert.equal(timers.pendingCount(), 1);

		if (action === 'close') {
			h.viewer.close();
		} else {
			h.viewer.open(new Uint8Array([2]), 'pass-2');
		}
		assert.equal(timers.runNext(), 0);
		assert.deepEqual(received, [], 'stale WASM error must be suppressed after ' + action);
	}

	// Embedded viewer maps terminal -1204 and -1205 to -82 while leaving PdfEngineLoadError (-1202) intact.
	for (const scenario of [
		{
			name: 'embed-load-404',
			expected: -82,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 404 })),
			trigger: h => h.appendedScripts[0].ascPdfWasmOwner.start('https://example.test/drawingfile.wasm', {}, () => {})
		},
		{
			name: 'embed-init-compile',
			expected: -82,
			fetch: () => Promise.resolve(makeFakeResponse({ status: 200, contentType: 'application/wasm' })),
			WebAssembly: {
				Memory: function() {},
				instantiateStreaming: function() {},
				compileStreaming: () => Promise.reject(new WebAssembly.CompileError('corrupt wasm')),
				instantiate: async () => ({ exports: {} })
			},
			trigger: h => h.appendedScripts[0].ascPdfWasmOwner.start('https://example.test/drawingfile.wasm', {}, () => {})
		},
		{
			name: 'embed-script-load-error',
			expected: -1202,
			onAppendScript() {
				throw new Error('appendChild failed');
			}
		}
	]) {
		const timers = createFakeTimers();
		const received = [];
		const h = createViewerHarness({
			timers,
			isEmbedVersion: true,
			fetch: scenario.fetch,
			onAppendScript: scenario.onAppendScript,
			...(scenario.WebAssembly ? { WebAssembly: scenario.WebAssembly } : {})
		});
		attachRealApiBaseRefresh(h.api, h.viewer, h.Asc, {
			onError: (code, level) => received.push([code, level])
		});

		h.viewer.open(new Uint8Array([1]));
		if (scenario.trigger) {
			scenario.trigger(h);
			await flushMicrotasks();
		}
		assert.equal(h.viewer.moduleState, h.ModuleState.None, scenario.name);
		assert.equal(timers.pendingCount(), 1, scenario.name);
		assert.equal(timers.runNext(), 0, scenario.name);
		assert.deepEqual(received, [[scenario.expected, -1]], scenario.name);
	}

	// failInitialization emits -1205 only for explicit "init" under WASM; unmanaged/default calls emit -82.
	for (const scenario of [
		{ name: 'wasm-explicit-init', useWasm: true, args: ['init'], expected: -1205 },
		{ name: 'wasm-default-unmanaged', useWasm: true, args: [], expected: -82 },
		{ name: 'non-wasm-explicit-init', useWasm: false, args: ['init'], expected: -82 }
	]) {
		const timers = createFakeTimers();
		const received = [];
		const h = createViewerHarness({
			timers,
			...(scenario.useWasm ? {} : { WebAssembly: undefined })
		});
		attachRealApiBaseRefresh(h.api, h.viewer, h.Asc, {
			onError: (code, level) => received.push([code, level])
		});

		h.viewer.open(new Uint8Array([1]));
		h.appendedScripts[0].ascPdfWasmOwner.failInitialization(...scenario.args);
		assert.equal(h.viewer.moduleState, h.ModuleState.None, scenario.name);
		assert.equal(timers.pendingCount(), 1, scenario.name);
		assert.equal(timers.runNext(), 0, scenario.name);
		assert.deepEqual(received, [[scenario.expected, -1]], scenario.name);
	}
});

test('keeps the ordinary error for an unreadable PDF', () => {
	const h = createViewerHarness({
		createFile: () => null
	});
	h.viewer.open(new Uint8Array([0, 1, 2]));
	h.appendedScripts[0].ascPdfWasmOwner.ready();

	assert.equal(h.viewer.moduleState, h.ModuleState.Loaded);
	assert.deepEqual(h.errors, [[-82, -1]]);
	assert.deepEqual(h.api.finishPluginCalls, [false]);
});
