'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const http = require('node:http');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const { source } = require('../../slide/unit-tests/source-harness.cjs');

const sdkRoot = path.resolve(__dirname, '../../..');
const engineDir = process.env.PDF_WASM_ENGINE_DIR
	? path.resolve(process.env.PDF_WASM_ENGINE_DIR)
	: path.join(sdkRoot, 'pdf/src/engine');

function readEngineAsset(filename) {
	const fullPath = path.join(engineDir, filename);
	if (!fs.existsSync(fullPath)) {
		throw new Error('Missing engine artifact: ' + fullPath);
	}
	return fs.readFileSync(fullPath);
}

const drawingfileJsSource = readEngineAsset('drawingfile.js').toString('utf8');
const drawingfileIeJsSource = readEngineAsset('drawingfile_ie.js').toString('utf8');
const drawingfileWasmBytes = readEngineAsset('drawingfile.wasm');
const viewerSource = source('pdf/src/viewer.js');
const errorCodesSource = source('common/errorCodes.js');

function waitFor(predicate, timeoutMs = 10000) {
	return new Promise((resolve, reject) => {
		const started = Date.now();
		function poll() {
			if (predicate()) {
				resolve();
				return;
			}
			if (Date.now() - started > timeoutMs) {
				reject(new Error('Timed out waiting for condition'));
				return;
			}
			setTimeout(poll, 10);
		}
		poll();
	});
}

function createBridgeEnvironment(options = {}) {
	const appendedScripts = [];
	const errors = [];
	const openedDocs = [];
	const fastTimers = options.fastTimers !== false;
	const realSetTimeout = setTimeout;
	const realClearTimeout = clearTimeout;
	const activeTimers = new Set();

	const wrappedSetTimeout = (fn, delay) => {
		const effective = fastTimers ? Math.min(delay || 0, 5) : delay;
		const id = realSetTimeout(() => {
			activeTimers.delete(id);
			fn();
		}, effective);
		activeTimers.add(id);
		return id;
	};

	const wrappedClearTimeout = id => {
		activeTimers.delete(id);
		realClearTimeout(id);
	};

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
		}
	};

	const documentMock = {
		getElementById() {
			return {};
		},
		createElement(tag) {
			assert.equal(tag, 'script');
			return {
				src: '',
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

	const locationObj = options.location || {
		href: 'https://example.test/web-apps/apps/pdfeditor/main/index.html',
		protocol: 'https:'
	};
	const navigatorObj = options.navigator || {
		userAgent: 'Mozilla/5.0 Chrome/130.0.0.0'
	};

	const api = {
		baseFontsPath: '/fonts/',
		documentLoadGeneration: 1,
		isDocumentLoadComplete: false,
		isRefreshInProgress: false,
		WordControl: { m_oDrawingDocument: {} },
		checkLastWork() {},
		_finishPluginQueuePause() {},
		_finishPdfEngineLoadFailure(isCurrent, code) {
			if (isCurrent()) {
				this.sendEvent('asc_onError', code, sandbox.Asc.c_oAscError.Level.Critical);
			}
		},
		asc_setCurrentPassword() {},
		sendEvent(name, ...args) {
			if (name === 'asc_onError') {
				errors.push(args);
			}
		}
	};

	const sandbox = {
		document: documentMock,
		location: locationObj,
		navigator: navigatorObj,
		fetch: options.fetch || globalThis.fetch,
		WebAssembly: Object.prototype.hasOwnProperty.call(options, 'WebAssembly') ? options.WebAssembly : WebAssembly,
		Response,
		Headers,
		Request,
		AbortController: Object.prototype.hasOwnProperty.call(options, 'AbortController')
			? options.AbortController
			: AbortController,
		URL,
		TextDecoder,
		TextEncoder,
		Uint8Array,
		Uint16Array,
		Uint32Array,
		Int8Array,
		Int16Array,
		Int32Array,
		Float32Array,
		Float64Array,
		ArrayBuffer,
		DataView,
		Promise,
		Error,
		TypeError,
		atob,
		btoa,
		Math,
		Date,
		performance,
		setTimeout: wrappedSetTimeout,
		clearTimeout: wrappedClearTimeout,
		setInterval,
		clearInterval,
		XMLHttpRequest: options.XMLHttpRequest || function() {
			throw new Error('Unexpected XMLHttpRequest');
		},
		console: {
			log() {},
			warn() {},
			error() {}
		},
		AscViewer: {
			baseEngineUrl: options.baseEngineUrl !== undefined ? options.baseEngineUrl : 'https://example.test/sdkjs/pdf/src/engine/'
		},
		AscCommon: {
			History: {},
			AscBrowser: { userAgent: '' }
		},
		AscPDF: {
			CPDFDoc: function() { this.BlurActiveObject = function() {}; },
			CGraphicObjects: function() {}
		},
		AscFormat: { InitClass() {} },
		AscDFH: {}
	};
	sandbox.window = sandbox;
	sandbox.self = sandbox;

	const context = vm.createContext(sandbox);
	vm.runInContext(errorCodesSource, context);
	const Asc = sandbox.Asc;
	sandbox.Asc.editor = api;
	vm.runInContext(viewerSource, context);
	sandbox.AscCommon.CViewer.prototype.createComponents = function() {};

	const viewer = new sandbox.AscCommon.CViewer('viewer', api);
	api.DocumentRenderer = viewer;
	viewer.afterOpen = function() {
		openedDocs.push(this.file);
	};

	const ModuleState = { None: 0, Loading: 1, Loaded: 2 };

	sandbox.AscViewer.createFile = function(data) {
		if (options.onCreateFile) {
			return options.onCreateFile(data);
		}
		assert.equal(typeof sandbox.AscViewer.CDrawingFile, 'function', 'CDrawingFile must be registered');
		const native = new sandbox.AscViewer.CDrawingFile();
		return {
			native,
			data,
			SearchResults: {},
			isValid: () => true,
			isNeedPassword: () => false,
			close() {}
		};
	};

	function executeEngineScript(scriptElem, sourceCode, setCurrentScript = true) {
		if (options.noCurrentScript) {
			vm.runInContext(sourceCode, context);
			return;
		}
		const prev = documentMock.currentScript;
		documentMock.currentScript = setCurrentScript ? scriptElem : null;
		try {
			vm.runInContext(sourceCode, context);
		} finally {
			documentMock.currentScript = prev;
		}
	}

	function cleanup() {
		viewer.cancelPendingLoad();
		for (const id of activeTimers) {
			realClearTimeout(id);
		}
		activeTimers.clear();
	}

	return {
		sandbox,
		context,
		viewer,
		api,
		Asc,
		ModuleState,
		appendedScripts,
		errors,
		openedDocs,
		executeEngineScript,
		cleanup
	};
}

function startHttpServer(handler) {
	return new Promise((resolve, reject) => {
		const server = http.createServer(handler);
		server.on('error', reject);
		server.listen(0, '127.0.0.1', () => {
			const addr = server.address();
			resolve({
				server,
				baseUrl: 'http://127.0.0.1:' + addr.port + '/',
				close: () => new Promise(res => {
					server.closeAllConnections?.();
					server.close(() => res());
				})
			});
		});
	});
}

test('recovers the native engine after the first WASM request fails', async () => {
	// 1. Absolute URL: first fetch fails with network TypeError, retry returns real drawingfile.wasm.
	{
		const fetchCalls = [];
		const env = createBridgeEnvironment({
			fetch(url, init) {
				fetchCalls.push({ url, init });
				if (fetchCalls.length === 1) {
					return Promise.reject(new TypeError('Failed to fetch'));
				}
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});

		env.viewer.open(new Uint8Array([37, 80, 68, 70]));
		assert.equal(env.appendedScripts.length, 1);
		env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);

		await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
		assert.equal(fetchCalls.length, 2);
		assert.equal(fetchCalls[0].url, 'https://example.test/sdkjs/pdf/src/engine/drawingfile.wasm');
		assert.equal(fetchCalls[0].init.cache, undefined);
		assert.equal(fetchCalls[1].init.cache, 'reload');
		assert.equal(env.openedDocs.length, 1);
		assert.deepEqual(env.errors, []);
	}

	// 2. Relative HTTP(S) wasmBinaryFile (resolved against window.location.href via wrapper fetch).
	{
		const fetchCalls = [];
		const env = createBridgeEnvironment({
			baseEngineUrl: './../../../../sdkjs/pdf/src/engine/',
			fetch(url, init) {
				fetchCalls.push({ url, init });
				if (fetchCalls.length === 1) {
					return Promise.reject(new TypeError('Failed to fetch'));
				}
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});

		env.viewer.open(new Uint8Array([37, 80, 68, 70]));
		env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);

		await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
		assert.equal(fetchCalls.length, 2);
		assert.equal(fetchCalls[0].url, './../../../../sdkjs/pdf/src/engine/drawingfile.wasm');
		assert.equal(env.openedDocs.length, 1);
		assert.deepEqual(env.errors, []);
	}
});

test('recovers from mid-body disconnect over HTTP 200', async () => {
	const prefix = drawingfileWasmBytes.subarray(0, 4096);

	// 1. Streaming (application/wasm) and buffered (application/octet-stream) recovery after mid-body TCP reset.
	for (const contentType of ['application/wasm', 'application/octet-stream']) {
		let requestCount = 0;
		const srv = await startHttpServer((req, res) => {
			requestCount++;
			if (requestCount === 1) {
				res.writeHead(200, {
					'Content-Type': contentType,
					'Content-Length': String(drawingfileWasmBytes.length)
				});
				res.write(prefix, () => {
					res.socket?.destroy();
				});
				return;
			}
			res.writeHead(200, {
				'Content-Type': contentType,
				'Content-Length': String(drawingfileWasmBytes.length)
			});
			res.end(drawingfileWasmBytes);
		});

		const env = createBridgeEnvironment({
			baseEngineUrl: srv.baseUrl,
			location: { href: srv.baseUrl + 'index.html', protocol: 'http:' },
			fetch: globalThis.fetch
		});
		try {
			env.viewer.open(new Uint8Array([37, 80, 68, 70]));
			env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);

			await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
			assert.equal(requestCount, 2, 'must recover on retry for ' + contentType);
			assert.equal(env.openedDocs.length, 1);
			assert.deepEqual(env.errors, []);
		} finally {
			env.cleanup();
			await srv.close();
		}
	}

	// 2. Control: cleanly terminated truncated HTTP 200 yields -1205 immediately with 1 request.
	{
		let requestCount = 0;
		const srv = await startHttpServer((req, res) => {
			requestCount++;
			res.writeHead(200, {
				'Content-Type': 'application/wasm',
				'Content-Length': String(prefix.length)
			});
			res.end(prefix);
		});

		const env = createBridgeEnvironment({
			baseEngineUrl: srv.baseUrl,
			location: { href: srv.baseUrl + 'index.html', protocol: 'http:' },
			fetch: globalThis.fetch
		});
		try {
			env.viewer.open(new Uint8Array([37, 80, 68, 70]));
			env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);

			await waitFor(() => env.errors.length === 1);
			assert.equal(requestCount, 1);
			assert.deepEqual(env.errors, [[-1205, -1]]);
			assert.equal(env.openedDocs.length, 0);
		} finally {
			env.cleanup();
			await srv.close();
		}
	}
});

test('stops the native engine after the retry limit', async () => {
	let fetchCount = 0;
	let unhandled = 0;
	const onUnhandled = () => { unhandled++; };
	process.on('unhandledRejection', onUnhandled);

	try {
		const env = createBridgeEnvironment({
			fetch() {
				fetchCount++;
				return Promise.reject(new TypeError('Failed to fetch'));
			}
		});
		env.viewer.open(new Uint8Array([37, 80, 68, 70]));
		env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);

		await waitFor(() => env.errors.length === 1);
		await new Promise(r => setTimeout(r, 30));

		assert.equal(fetchCount, 3);
		assert.deepEqual(env.errors, [[-1204, -1]]);
		assert.equal(env.viewer.moduleState, env.ModuleState.None);
		assert.equal(unhandled, 0);
	} finally {
		process.off('unhandledRejection', onUnhandled);
	}
});

test('rejects a stale managed script before publishing runtime state', async () => {
	// 1. Stale drawingfile.js exits before mutating AscViewer or starting fetch.
	{
		let fetchCalls = 0;
		const env = createBridgeEnvironment({
			fetch() {
				fetchCalls++;
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});
		env.viewer.open(new Uint8Array([1]));
		const scriptA = env.appendedScripts[0];
		env.viewer.close();
		env.viewer.open(new Uint8Array([2]));
		const scriptB = env.appendedScripts[1];

		const sentinel = () => {};
		env.sandbox.AscViewer.CDrawingFile = sentinel;

		// Execute stale tag A first: must exit early without touching AscViewer or calling fetch.
		env.executeEngineScript(scriptA, drawingfileJsSource);
		assert.equal(env.sandbox.AscViewer.CDrawingFile, sentinel);
		assert.equal(fetchCalls, 0);
		assert.equal(env.openedDocs.length, 0);

		// Repeated owner.start() on active tag B is ignored (only 1 fetch).
		let originalStart = scriptB.ascPdfWasmOwner.start;
		let startInvocations = 0;
		scriptB.ascPdfWasmOwner.start = function(...args) {
			startInvocations++;
			return originalStart.apply(this, args);
		};
		env.executeEngineScript(scriptB, drawingfileJsSource);
		scriptB.ascPdfWasmOwner.start('https://example.test/other.wasm', {}, () => {});

		await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
		assert.equal(startInvocations, 2);
		assert.equal(fetchCalls, 1);
		assert.equal(env.openedDocs.length, 1);
		assert.deepEqual(env.openedDocs[0].data, new Uint8Array([2]));

		// Stale ready() call after completion does nothing.
		scriptA.ascPdfWasmOwner.ready();
		assert.equal(env.openedDocs.length, 1);
		assert.deepEqual(env.errors, []);
	}

	// 2. Stale drawingfile_ie.js exits before mutating AscViewer or calling ready().
	{
		const env = createBridgeEnvironment({
			WebAssembly: undefined
		});
		env.viewer.open(new Uint8Array([1]));
		const scriptA = env.appendedScripts[0];
		assert.ok(scriptA.src.endsWith('drawingfile_ie.js'));
		env.viewer.close();
		env.viewer.open(new Uint8Array([2]));
		const scriptB = env.appendedScripts[1];

		const sentinel = () => {};
		env.sandbox.AscViewer.CDrawingFile = sentinel;
		env.executeEngineScript(scriptA, drawingfileIeJsSource);
		assert.equal(env.sandbox.AscViewer.CDrawingFile, sentinel);
		assert.equal(env.openedDocs.length, 0);

		env.executeEngineScript(scriptB, drawingfileIeJsSource);
		await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
		assert.equal(env.openedDocs.length, 1);
		assert.deepEqual(env.openedDocs[0].data, new Uint8Array([2]));
		assert.deepEqual(env.errors, []);
	}

	// 3. Owner becoming stale right before createWasm() neither falls through to instantiateAsync nor overwrites self.AscViewer.
	{
		let fetchCalls = 0;
		const env = createBridgeEnvironment({
			fetch() {
				fetchCalls++;
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});
		env.viewer.open(new Uint8Array([1]));
		const scriptA = env.appendedScripts[0];
		const ownerA = scriptA.ascPdfWasmOwner;
		let checks = 0;
		ownerA.isCurrent = function() {
			checks++;
			// IIFE entry calls ownerA.begin(); the first isCurrent() check happens inside createWasm().
			return false;
		};

		const sentinel = () => {};
		env.sandbox.AscViewer.CDrawingFile = sentinel;
		env.executeEngineScript(scriptA, drawingfileJsSource);
		await new Promise(r => setTimeout(r, 20));
		assert.ok(checks >= 2, 'ownerA.isCurrent must be checked in createWasm and export guard');
		assert.equal(fetchCalls, 0, 'stale owner in createWasm must not fall back to instantiateAsync');
		assert.equal(env.sandbox.AscViewer.CDrawingFile, sentinel, 'stale owner must not overwrite self.AscViewer');
		assert.deepEqual(env.errors, []);
	}
});

test('keeps the direct engine start without a managed script', async () => {
	let readyCalls = 0;
	const fetchCalls = [];
	const sandbox = {
		document: {
			currentScript: { src: 'https://example.test/sdkjs/pdf/src/engine/drawingfile.js' }
		},
		location: { href: 'https://example.test/index.html', protocol: 'https:' },
		navigator: { userAgent: 'Mozilla/5.0 Chrome/130.0.0.0' },
		fetch(url, init) {
			fetchCalls.push({ url, init });
			return Promise.resolve(new Response(drawingfileWasmBytes, {
				status: 200,
				headers: { 'Content-Type': 'application/wasm' }
			}));
		},
		WebAssembly,
		Response,
		Headers,
		URL,
		TextDecoder,
		Uint8Array,
		Uint16Array,
		Uint32Array,
		Int8Array,
		Int16Array,
		Int32Array,
		Float32Array,
		Float64Array,
		ArrayBuffer,
		Promise,
		Error,
		TypeError,
		Math,
		Date,
		performance,
		setTimeout,
		clearTimeout,
		setInterval,
		clearInterval,
		console: { log() {}, warn() {}, error() {} },
		AscViewer: {
			onLoadModule() {
				readyCalls++;
			}
		}
	};
	sandbox.window = sandbox;
	sandbox.self = sandbox;

	vm.runInNewContext(drawingfileJsSource, sandbox);
	await waitFor(() => readyCalls === 1);
	assert.equal(fetchCalls.length, 1);
	assert.equal(typeof sandbox.AscViewer.CDrawingFile, 'function');
});

test('chooses the existing non-WASM and local engine paths', async () => {
	// 1. Non-WASM environment selects drawingfile_ie.js without HTTP fetch when document.currentScript is unavailable;
	// closing and reopening before the script finishes reuses the single script tag and opens the replacement PDF.
	{
		let fetchCalls = 0;
		const env = createBridgeEnvironment({
			WebAssembly: undefined,
			noCurrentScript: true,
			fetch() {
				fetchCalls++;
				return Promise.reject(new Error('must not fetch wasm'));
			}
		});
		env.viewer.open(new Uint8Array([5]));
		assert.equal(env.appendedScripts.length, 1);
		assert.ok(env.appendedScripts[0].src.endsWith('drawingfile_ie.js'));
		assert.equal(env.appendedScripts[0].ascPdfWasmOwner, undefined);

		env.viewer.close();
		env.viewer.open(new Uint8Array([8]));
		assert.equal(env.appendedScripts.length, 1, 'must reuse in-flight legacy script without document.currentScript');

		env.executeEngineScript(env.appendedScripts[0], drawingfileIeJsSource, false);
		await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
		assert.equal(fetchCalls, 0);
		assert.equal(env.openedDocs.length, 1);
		assert.deepEqual(env.openedDocs[0].data, new Uint8Array([8]));
		assert.deepEqual(env.errors, []);

		const exportsSnapshot = {
			CDrawingFile: env.sandbox.AscViewer.CDrawingFile,
			InitializeFonts: env.sandbox.AscViewer.InitializeFonts,
			Free: env.sandbox.AscViewer.Free,
			CheckStreamId: env.sandbox.AscViewer.CheckStreamId
		};
		env.viewer.close();
		env.viewer.open(new Uint8Array([9]));
		assert.equal(env.appendedScripts.length, 1);
		assert.equal(env.openedDocs.length, 2);
		assert.deepEqual(env.openedDocs[1].data, new Uint8Array([9]));
		assert.equal(env.sandbox.AscViewer.CDrawingFile, exportsSnapshot.CDrawingFile);
		assert.equal(env.sandbox.AscViewer.InitializeFonts, exportsSnapshot.InitializeFonts);
		assert.equal(env.sandbox.AscViewer.Free, exportsSnapshot.Free);
		assert.equal(env.sandbox.AscViewer.CheckStreamId, exportsSnapshot.CheckStreamId);
	}

	// 2. Local desktop protocol: internal_isLocal() (ascdesktopeditor + file:///) uses XHR to ascdesktop://fonts/... without owner.start,
	// and reports readiness through owner.ready().
	{
		const xhrUrls = [];
		let startCalls = 0;
		function FakeXHR() {}
		FakeXHR.prototype.open = function(methodName, url) {
			this.methodName = methodName;
			this.url = url;
			xhrUrls.push(url);
		};
		FakeXHR.prototype.overrideMimeType = function() {};
		FakeXHR.prototype.setRequestHeader = function() {};
		FakeXHR.prototype.send = function() {
			this.status = 200;
			this.response = drawingfileWasmBytes.buffer.slice(
				drawingfileWasmBytes.byteOffset,
				drawingfileWasmBytes.byteOffset + drawingfileWasmBytes.byteLength
			);
			setTimeout(() => this.onload(), 0);
		};

		const env = createBridgeEnvironment({
			baseEngineUrl: 'file:///app/sdkjs/pdf/src/engine/',
			location: { href: 'file:///app/web-apps/index.html', protocol: 'file:' },
			navigator: { userAgent: 'Mozilla/5.0 AscDesktopEditor' },
			XMLHttpRequest: FakeXHR,
			fetch() {
				assert.fail('managed fetch must not run under internal_isLocal');
			}
		});

		env.viewer.open(new Uint8Array([6]));
		const script = env.appendedScripts[0];
		const origStart = script.ascPdfWasmOwner.start;
		script.ascPdfWasmOwner.start = function(...args) {
			startCalls++;
			return origStart.apply(this, args);
		};
		env.executeEngineScript(script, drawingfileJsSource);

		await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
		assert.equal(startCalls, 0);
		assert.equal(xhrUrls.length, 1);
		assert.equal(xhrUrls[0], 'ascdesktop://fonts/app/sdkjs/pdf/src/engine/drawingfile.wasm');
		assert.equal(env.openedDocs.length, 1);
		assert.deepEqual(env.errors, []);
	}

	// 3. Non-HTTP(S) schemes (ascdesktop:, data:, blob:, file:), relative path under about:blank/empty href,
	// and pre-supplied wasmBinary bypass owner.start and reach the upstream instantiateAsync path without -1205.
	for (const testCase of [
		{ name: 'ascdesktop-scheme', baseEngineUrl: 'ascdesktop://fonts/pdf/', loc: 'https://example.test/', expectFetch: true, expectPath: 'streaming' },
		{ name: 'blob-scheme', baseEngineUrl: 'blob:https://example.test/123/', loc: 'https://example.test/', expectFetch: true, expectPath: 'streaming' },
		{ name: 'file-scheme', baseEngineUrl: 'file:///tmp/engine/', loc: 'https://example.test/', expectFetch: true, expectPath: 'streaming' },
		{ name: 'data-scheme', baseEngineUrl: 'data:application/octet-stream;base64,', loc: 'https://example.test/', expectFetch: true, expectPath: 'instantiate' },
		{ name: 'relative-about-blank', baseEngineUrl: './engine/', loc: 'about:blank', expectFetch: true, expectPath: 'streaming' },
		{ name: 'relative-empty-href', baseEngineUrl: './engine/', loc: '', expectFetch: true, expectPath: 'streaming' },
		{ name: 'preset-wasmBinary', baseEngineUrl: 'https://example.test/sdkjs/pdf/src/engine/', loc: 'https://example.test/', expectFetch: false, expectPath: 'instantiate' }
	]) {
		let startCalls = 0;
		let upstreamFetchCalls = 0;
		let upstreamStreamingCalls = 0;
		let upstreamInstantiateCalls = 0;
		const wrappedWebAssembly = Object.assign(Object.create(WebAssembly), {
			instantiateStreaming() {
				upstreamStreamingCalls++;
				return new Promise(() => {});
			},
			instantiate() {
				upstreamInstantiateCalls++;
				return new Promise(() => {});
			}
		});
		const env = createBridgeEnvironment({
			baseEngineUrl: testCase.baseEngineUrl,
			location: { href: testCase.loc, protocol: testCase.loc ? testCase.loc.split(':')[0] + ':' : '' },
			WebAssembly: wrappedWebAssembly,
			fetch() {
				upstreamFetchCalls++;
				return Promise.resolve(new Response(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0]), {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});
		env.viewer.open(new Uint8Array([7]));
		const script = env.appendedScripts[0];
		script.ascPdfWasmOwner.start = function() {
			startCalls++;
		};
		let modifiedSource = drawingfileJsSource;
		if (testCase.name === 'data-scheme') {
			modifiedSource = drawingfileJsSource.replace('wasmBinaryFile="drawingfile.wasm";', 'wasmBinaryFile="data:application/octet-stream;base64,AA==";');
		} else if (testCase.name === 'blob-scheme') {
			modifiedSource = drawingfileJsSource.replace('if(!isDataURI(wasmBinaryFile))wasmBinaryFile=locateFile(wasmBinaryFile);', 'wasmBinaryFile="blob:https://example.test/wasm-blob-id";');
		} else if (testCase.name === 'preset-wasmBinary') {
			modifiedSource = drawingfileJsSource.replace('if(Module["wasmBinary"])wasmBinary=Module["wasmBinary"];', 'wasmBinary=new Uint8Array([0,97,115,109,1,0,0,0]);');
		}
		assert.ok(
			testCase.name !== 'data-scheme' && testCase.name !== 'blob-scheme' && testCase.name !== 'preset-wasmBinary'
				|| modifiedSource !== drawingfileJsSource,
			'source patch must match for ' + testCase.name
		);
		try {
			env.executeEngineScript(script, modifiedSource);
			await waitFor(() => (testCase.expectPath === 'streaming' ? upstreamStreamingCalls : upstreamInstantiateCalls) === 1);
			assert.equal(startCalls, 0, 'owner.start must be bypassed for ' + testCase.name);
			assert.deepEqual(env.errors, [], 'must not fail with -1205 before createWasm for ' + testCase.name);
			assert.equal(upstreamFetchCalls, testCase.expectFetch ? 1 : 0, 'unexpected upstream fetch count for ' + testCase.name);
			assert.equal(upstreamStreamingCalls, testCase.expectPath === 'streaming' ? 1 : 0, 'unexpected instantiateStreaming count for ' + testCase.name);
			assert.equal(upstreamInstantiateCalls, testCase.expectPath === 'instantiate' ? 1 : 0, 'unexpected instantiate count for ' + testCase.name);
		} finally {
			env.cleanup();
		}
	}

	// 4. Managed owner without start() (mixed-version cache) falls back to upstream instantiateAsync instead of throwing.
	{
		let upstreamFetchCalls = 0;
		const env = createBridgeEnvironment({
			fetch() {
				upstreamFetchCalls++;
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});
		try {
			env.viewer.open(new Uint8Array([1]));
			const script = env.appendedScripts[0];
			delete script.ascPdfWasmOwner.start;
			env.executeEngineScript(script, drawingfileJsSource);
			await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);
			assert.equal(upstreamFetchCalls, 1);
			assert.equal(env.openedDocs.length, 1);
			assert.deepEqual(env.errors, []);
		} finally {
			env.cleanup();
		}
	}

	// 5. Unmanaged file:// fetch rejection keeps ConvertationOpenError (-82) instead of -1205.
	{
		let fetchCalls = 0;
		const env = createBridgeEnvironment({
			baseEngineUrl: 'file:///tmp/engine/',
			fetch() {
				fetchCalls++;
				return Promise.reject(new TypeError('Failed to fetch'));
			}
		});
		try {
			env.viewer.open(new Uint8Array([1]));
			env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);
			await waitFor(() => env.errors.length === 1);
			assert.equal(fetchCalls, 1);
			assert.deepEqual(env.errors, [[-82, -1]]);
			assert.equal(env.viewer.moduleState, env.ModuleState.None);
			assert.equal(env.openedDocs.length, 0);
		} finally {
			env.cleanup();
		}
	}
});

test('classifies startup faults before document open', async () => {
	// 1. Synchronous fault before createWasm() -> -1205, 0 fetch calls.
	{
		let fetchCalls = 0;
		const env = createBridgeEnvironment({
			fetch() {
				fetchCalls++;
				return new Promise(() => {});
			}
		});
		const brokenBefore = drawingfileJsSource.replace(
			'var baseFontsPath="../../../../fonts/";',
			'var baseFontsPath="../../../../fonts/";throw new Error("sync before createWasm");'
		);
		assert.notEqual(brokenBefore, drawingfileJsSource, 'brokenBefore patch must match');
		env.viewer.open(new Uint8Array([1]));
		env.executeEngineScript(env.appendedScripts[0], brokenBefore);
		await waitFor(() => env.errors.length === 1);
		assert.equal(fetchCalls, 0);
		assert.deepEqual(env.errors, [[-1205, -1]]);
	}

	// 2. Synchronous fault after createWasm() -> -1205 AND aborts the already-started AbortController.
	{
		let capturedSignal = null;
		const env = createBridgeEnvironment({
			fetch(url, init) {
				capturedSignal = init.signal;
				return new Promise(() => {});
			}
		});
		const brokenAfter = drawingfileJsSource.replace(
			'var wasmExports=createWasm();',
			'var wasmExports=createWasm();throw new Error("sync after createWasm");'
		);
		assert.notEqual(brokenAfter, drawingfileJsSource, 'brokenAfter patch must match');
		env.viewer.open(new Uint8Array([1]));
		env.executeEngineScript(env.appendedScripts[0], brokenAfter);
		await waitFor(() => env.errors.length === 1);
		assert.ok(capturedSignal && capturedSignal.aborted, 'AbortController must be aborted on sync fault after createWasm');
		assert.deepEqual(env.errors, [[-1205, -1]]);
		assert.equal(env.viewer.moduleState, env.ModuleState.None);
	}

	// 3. Fault inside receiveInstance -> -1205.
	{
		const env = createBridgeEnvironment({
			fetch() {
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});
		const brokenReceive = drawingfileJsSource.replace(
			'wasmExports=instance.exports;',
			'throw new Error("receiveInstance exploded");'
		);
		assert.notEqual(brokenReceive, drawingfileJsSource, 'brokenReceive patch must match');
		env.viewer.open(new Uint8Array([1]));
		env.executeEngineScript(env.appendedScripts[0], brokenReceive);
		await waitFor(() => env.errors.length === 1);
		assert.deepEqual(env.errors, [[-1205, -1]]);
	}

	// 4. Silent return from receiveInstance without calling owner.ready() (e.g. ABORT=true) -> -1205, not stuck in Loading.
	{
		const env = createBridgeEnvironment({
			fetch() {
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});
		const silentReceive = drawingfileJsSource.replace(
			'removeRunDependency("wasm-instantiate");',
			'ABORT=true;removeRunDependency("wasm-instantiate");'
		);
		assert.notEqual(silentReceive, drawingfileJsSource, 'silentReceive patch must match');
		env.viewer.open(new Uint8Array([1]));
		env.executeEngineScript(env.appendedScripts[0], silentReceive);
		await waitFor(() => env.errors.length === 1);
		assert.deepEqual(env.errors, [[-1205, -1]]);
		assert.equal(env.viewer.moduleState, env.ModuleState.None);
	}

	// 5. InitializeFonts fault (both managed HTTP and unmanaged local ascdesktop:// XHR) -> -1205.
	{
		const env = createBridgeEnvironment({
			fetch() {
				return Promise.resolve(new Response(drawingfileWasmBytes, {
					status: 200,
					headers: { 'Content-Type': 'application/wasm' }
				}));
			}
		});
		env.viewer.open(new Uint8Array([1]));
		env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);
		env.sandbox.AscViewer.InitializeFonts = function() {
			throw new Error('font init failed');
		};
		await waitFor(() => env.errors.length === 1);
		assert.deepEqual(env.errors, [[-1205, -1]]);
		assert.equal(env.viewer.moduleState, env.ModuleState.None);
	}

	{
		function FakeXHR() {}
		FakeXHR.prototype.open = function() {};
		FakeXHR.prototype.overrideMimeType = function() {};
		FakeXHR.prototype.setRequestHeader = function() {};
		FakeXHR.prototype.send = function() {
			this.status = 200;
			this.response = drawingfileWasmBytes.buffer.slice(
				drawingfileWasmBytes.byteOffset,
				drawingfileWasmBytes.byteOffset + drawingfileWasmBytes.byteLength
			);
			setTimeout(() => this.onload(), 0);
		};

		const env = createBridgeEnvironment({
			baseEngineUrl: 'file:///app/sdkjs/pdf/src/engine/',
			location: { href: 'file:///app/web-apps/index.html', protocol: 'file:' },
			navigator: { userAgent: 'Mozilla/5.0 AscDesktopEditor' },
			XMLHttpRequest: FakeXHR
		});
		env.viewer.open(new Uint8Array([1]));
		env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);
		env.sandbox.AscViewer.InitializeFonts = function() {
			throw new Error('local font init failed');
		};
		await waitFor(() => env.errors.length === 1);
		assert.deepEqual(env.errors, [[-1205, -1]]);
		assert.equal(env.viewer.moduleState, env.ModuleState.None);
	}

	// 6. Exception thrown during PDF open AFTER Loaded stays Loaded, reports -82 without unhandledRejection.
	{
		const unhandledReasons = [];
		const onUnhandled = reason => { unhandledReasons.push(reason); };
		process.on('unhandledRejection', onUnhandled);
		try {
			const env = createBridgeEnvironment({
				fetch() {
					return Promise.resolve(new Response(drawingfileWasmBytes, {
						status: 200,
						headers: { 'Content-Type': 'application/wasm' }
					}));
				},
				onCreateFile() {
					throw new Error('pdf open failed after Loaded');
				}
			});
			env.viewer.open(new Uint8Array([1]));
			env.executeEngineScript(env.appendedScripts[0], drawingfileJsSource);
			await waitFor(() => env.errors.length === 1);
			await new Promise(r => setImmediate(r));

			assert.equal(env.viewer.moduleState, env.ModuleState.Loaded);
			assert.deepEqual(unhandledReasons, []);
			assert.deepEqual(env.errors, [[-82, -1]]);
		} finally {
			process.off('unhandledRejection', onUnhandled);
		}
	}
});

test('recovers across both engine script and WASM retries without aborting on success', async () => {
	let createdCount = 0;
	let abortCalls = 0;
	const createdSignals = [];
	class TrackedAbortController extends AbortController {
		constructor() {
			super();
			createdCount++;
			createdSignals.push(this.signal);
		}
		abort() {
			abortCalls++;
			return super.abort();
		}
	}
	let fetchCalls = 0;
	const env = createBridgeEnvironment({
		AbortController: TrackedAbortController,
		fetch(url, init) {
			fetchCalls++;
			if (fetchCalls === 1) {
				return Promise.reject(new TypeError('Failed to fetch'));
			}
			return Promise.resolve(new Response(drawingfileWasmBytes, {
				status: 200,
				headers: { 'Content-Type': 'application/wasm' }
			}));
		}
	});

	const pdfBytes = new Uint8Array([37, 80, 68, 70]);
	env.viewer.open(pdfBytes);
	assert.equal(env.appendedScripts.length, 1);

	// First drawingfile.js script tag fails and triggers a script retry.
	env.appendedScripts[0].onerror();
	await waitFor(() => env.appendedScripts.length === 2);

	// Second drawingfile.js loads, then WASM fetch fails once and succeeds on retry.
	env.executeEngineScript(env.appendedScripts[1], drawingfileJsSource);
	await waitFor(() => env.viewer.moduleState === env.ModuleState.Loaded);

	assert.equal(env.appendedScripts.length, 2);
	assert.equal(fetchCalls, 2);
	assert.equal(createdCount, 1);
	assert.equal(abortCalls, 0, 'successful load must not abort its AbortController');
	assert.equal(createdSignals[0].aborted, false);
	assert.equal(env.openedDocs.length, 1);
	assert.deepEqual(env.openedDocs[0].data, pdfBytes);
	assert.deepEqual(env.errors, []);
});
