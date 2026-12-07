'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const fs = require('node:fs');
const { source, method } = require('../../slide/unit-tests/source-harness.cjs');

const viewerSource = source('pdf/src/viewer.js');
const engines = {
	'drawingfile.js': source('pdf/src/engine/drawingfile.js'),
	'drawingfile_ie.js': source('pdf/src/engine/drawingfile_ie.js')
};
const wasm = fs.readFileSync(new URL('../../../pdf/src/engine/drawingfile.wasm', require('node:url').pathToFileURL(__filename)));

function harness(options = {}) {
	const scripts = [];
	const timers = new Map();
	const errors = [];
	const events = [];
	const opened = [];
	const head = {
		appendChild(tag) {
			tag.parentNode = this;
			scripts.push(tag);
			options.append?.(tag, env);
		},
		removeChild(tag) { tag.parentNode = null; }
	};
	const api = {
		documentLoadGeneration: 1,
		isSeparateModule: options.separate,
		baseFontsPath: '/fonts/',
		internalEvents: {},
		LongActionCallbacks: [],
		LongActionCallbacksParams: [],
		IsLongActionCurrent: 0,
		IsActionRestrictionCurrent: 0,
		IsActionRestrictionPrev: null,
		restrictions: 0,
		macroRecorder: { stop() {} },
		onUpdateRestrictions() {},
		getRestrictionSettings() {},
		checkInputMode() {},
		clearWaitNotIdle() {},
		turnOffSpecialModes() {},
		WordControl: { m_oDrawingDocument: {} },
		_finishPluginQueuePause() {},
		_finishPdfEngineLoadFailure(isCurrent, code) {
			if (isCurrent()) this.sendEvent('asc_onError', code, sandbox.Asc.c_oAscError.Level.Critical);
		},
		sendEvent(name, ...args) {
			events.push([name, ...args]);
			if (name === 'asc_onError') errors.push(args);
		},
		asc_setCurrentPassword(password) { this.password = password; },
		asc_setDocInfo(info) { this.DocInfo = info; }
	};
	const document = {
		getElementById() { return {}; },
		createElement() { return { setAttribute(key, value) { this[key] = value; } }; },
		getElementsByTagName() { return options.noHead ? [] : [head]; }
	};
	if (!options.noCurrentScript) document.currentScript = null;
	const sandbox = {
		document,
		location: { href: 'https://example.test/index.html', protocol: 'https:' },
		navigator: { userAgent: 'Chromium' },
		WebAssembly: options.ie ? undefined : (options.WebAssembly || WebAssembly),
		fetch: options.fetch || (async () => new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } })),
		AscViewer: { baseEngineUrl: 'https://example.test/engine/' },
		AscCommon: {
			History: { Clear() {} },
			g_oIdCounter: { Clear() {} },
			g_oTableId: { Clear() {} },
			CollaborativeEditing: { Clear() {}, Set_GlobalLock() {} },
			c_oCloseCode: { quiet: 1 },
			CDocsCoApi: function() { this.disconnect = () => {}; },
			pptx_content_loader: {},
			AscBrowser: { userAgent: '' }
		},
		c_oEditorId: { Spreadsheet: 1 },
		c_oAscAsyncActionType: { Empty: -1, Information: 0, BlockInteraction: 1 },
		c_oAscAsyncAction: { Open: 0, RefreshFile: 1 },
		c_oAscError: { Level: { Critical: -1 } },
		AscPDF: { CPDFDoc: function() {}, CGraphicObjects: function() {} },
		AscFormat: { InitClass() {} },
		AscDFH: {},
		AscFonts: { getSymbolRanges: () => [] },
		URL,
		AbortController,
		atob, console,
		setImmediate,
		setTimeout(fn, delay = 0) {
			const id = Symbol();
			timers.set(id, { fn, delay });
			return id;
		},
		clearTimeout(id) { timers.delete(id); }
	};
	sandbox.window = sandbox.self = sandbox;
	const context = vm.createContext(sandbox);
	vm.runInContext(source('common/errorCodes.js'), context);
	sandbox.Asc.c_oAscAsyncActionType = sandbox.c_oAscAsyncActionType;
	sandbox.Asc.c_oAscAsyncAction = sandbox.c_oAscAsyncAction;
	sandbox.Asc.c_oAscRestrictionType = { View: 1, OnlySignatures: 8 };
	sandbox.Asc.editor = api;
	vm.runInContext(viewerSource, context);
	sandbox.AscCommon.CViewer.prototype.createComponents = function() {};
	const viewer = new sandbox.AscCommon.CViewer('viewer', api);
	api.DocumentRenderer = viewer;
	viewer.afterOpen = function() { opened.push(this.file.data); };
	sandbox.AscViewer.createFile = data => {
		assert.equal(typeof sandbox.AscViewer.CDrawingFile, 'function');
		let unlocked = false;
		return {
			data, SearchResults: {},
			isNeedPassword: () => options.password === data && !unlocked && !api.password,
			unlock: () => { unlocked = true; },
			isValid: () => false,
			close() {}
		};
	};
	sandbox.AscViewer.setFilePassword = (file, password) => {
		if (password === options.password) file.unlock();
	};

	function execute(tag, filename = tag.src.split('/').pop()) {
		const previous = document.currentScript;
		if (!options.noCurrentScript) document.currentScript = tag;
		try {
			vm.runInContext(engines[filename], context, { filename });
		} finally {
			if (!options.noCurrentScript) document.currentScript = previous;
		}
	}
	function tick(delay) {
		const entry = [...timers].find(([, timer]) => timer.delay === delay);
		assert.ok(entry, 'Missing timer with delay ' + delay);
		timers.delete(entry[0]);
		entry[1].fn();
	}
	function reject() { scripts.at(-1).onerror(); }
	function install(target, file, name, prefix) {
		const code = source(file).replace(/([\w.]+)[ \t]+=/g, '$1 =');
		target[name] = vm.runInContext('(' + method(code, name, prefix) + ')', context);
	}
	function installApiLifecycle() {
		for (const name of [
			'asc_refreshFile', 'reopenFileWithReconnection', '_closeDocumentLoad', '_abortPendingDocumentLoad',
			'_runAbortScope', '_pausePluginQueueForRefresh', '_finishPluginQueuePause', 'endOpenAction',
			'endDisconnectAction', 'endServerIdWaitAction', 'endFontLoadAction', 'endImageLoadAction',
			'endOpenSilentMode', 'endApplyChangesAction', 'isPluginQueueSuspended', 'isLongActionBase',
			'incrementCounterLongAction', 'decrementCounterLongAction', 'sync_StartAction', 'sync_EndAction',
			'asc_setRestriction', 'incrementCounterActionRestriction', 'decrementCounterActionRestriction',
			'clearWaitNotIdle'
		])
			install(api, 'common/apiBase.js', name, 'baseEditorsApi.prototype.');
		install(api, 'pdf/api.js', 'asc_CloseFile', 'PDFEditorApi.prototype.');
	}

	const env = { api, viewer, sandbox, scripts, timers, errors, events, opened, execute, tick, reject, install, installApiLifecycle };
	return env;
}

async function settle(predicate) {
	for (let tries = 0; tries < 100 && !predicate(); ++tries)
		await new Promise(resolve => setTimeout(resolve, 10));
	assert.ok(predicate(), 'Engine did not settle');
}

function assertCritical(env, code) {
	assert.deepEqual(env.errors, [[code, env.sandbox.Asc.c_oAscError.Level.Critical]]);
}

test('opens on the first retry for either engine script', async () => {
	for (const ie of [false, true]) {
		const env = harness({ ie });
		env.viewer.open('A');
		env.reject();
		env.tick(500);
		assert.equal(env.scripts.length, 2);
		assert.equal(env.scripts[0].src, env.scripts[1].src);
		assert.match(env.scripts[1].src, ie ? /drawingfile_ie\.js$/ : /drawingfile\.js$/);
		env.execute(env.scripts[1]);
		await settle(() => env.opened.length === 1);
		assert.deepEqual(env.opened, ['A']);
		assert.deepEqual(env.errors, []);
		assert.equal(env.scripts[1].parentNode, null);
	}
});

test('opens on the final retry', async () => {
	for (const ie of [false, true]) {
		const env = harness({ ie, append: (tag, state) => {
			if (state.scripts.length < 3) tag.onerror();
			else state.execute(tag);
		} });
		env.viewer.open('A');
		env.tick(500);
		env.tick(2000);
		await settle(() => env.opened.length === 1);
		assert.equal(env.scripts.length, 3);
		assert.match(env.scripts[2].src, ie ? /drawingfile_ie\.js$/ : /drawingfile\.js$/);
		assert.deepEqual(env.opened, ['A']);
		assert.deepEqual(env.errors, []);
	}
});

test('waits for runtime readiness and exports after the script loads', async () => {
	let supplyWasm;
	const env = harness({ fetch: () => new Promise(resolve => { supplyWasm = resolve; }) });
	env.viewer.open('A');
	env.execute(env.scripts[0]);
	assert.equal(typeof env.sandbox.AscViewer.CDrawingFile, 'function');
	assert.deepEqual(env.opened, []);
	assert.equal(env.scripts.length, 1);
	assert.equal(env.timers.size, 0);
	env.sandbox.AscViewer['onLoadModule']?.();
	assert.deepEqual(env.opened, []);
	supplyWasm(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }));
	await settle(() => env.opened.length === 1);
	assert.equal(env.viewer._fileData, null);
});

test('reports exhaustion only once and allows a fresh open', async () => {
	for (const ie of [false, true]) {
		const env = harness({ ie });
		env.viewer.open('A');
		env.reject();
		env.tick(500);
		env.reject();
		env.tick(2000);
		const lateError = env.scripts[2].onerror;
		lateError();
		lateError();
		assert.deepEqual(env.errors, []);
		env.tick(0);
		assertCritical(env, -1202);
		env.viewer.open('B');
		env.execute(env.scripts[3]);
		await settle(() => env.opened.length === 1);
		assert.deepEqual(env.opened, ['B']);
	}
});

test('settles synchronous script insertion outcomes once', async () => {
	for (const options of [
		{ noHead: true },
		{ append(tag) { tag.onerror(); throw new Error('append failed'); } }
	]) {
		const env = harness(options);
		env.viewer.open('A');
		assert.deepEqual(env.errors, []);
		env.tick(0);
		assertCritical(env, -1202);
		assert.equal(env.timers.size, 0);
	}
	const retry = harness({ append(tag, env) {
		tag.onerror();
		if (env.scripts.length === 2) throw new Error('second append failed');
	} });
	retry.viewer.open('A');
	retry.tick(500);
	retry.tick(0);
	assertCritical(retry, -1202);
	assert.equal(retry.timers.size, 0);

	const ready = harness({ ie: true, append(tag, env) {
		const lateError = tag.onerror;
		const owner = tag['ascPdfWasmOwner'];
		assert.equal(owner['begin'](), true);
		env.sandbox.AscViewer.CDrawingFile = function() {};
		env.sandbox.AscViewer.InitializeFonts = function() {};
		owner['ready']();
		assert.deepEqual(env.opened, ['A']);
		lateError();
		throw new Error('append failed after readiness');
	} });
	ready.viewer.open('A');
	assert.deepEqual(ready.opened, ['A']);
	assert.deepEqual(ready.errors, []);
	assert.equal(ready.timers.size, 0);
});

test('cancels delayed retry on close', () => {
	const env = harness();
	env.viewer.open('A');
	env.reject();
	const lateTimer = [...env.timers.values()][0].fn;
	env.viewer.close();
	lateTimer();
	assert.equal(env.timers.size, 0);
	assert.equal(env.scripts.length, 1);
	env.viewer.open('B');
	env.reject();
	env.tick(500);
	assert.equal(env.scripts.length, 3);
});

test('cancels pending engine retry through the PDF close API', () => {
	const env = harness();
	env.installApiLifecycle();
	env.viewer.open('A');
	env.reject();
	assert.equal(env.timers.size, 1);
	env.api.asc_CloseFile();
	assert.equal(env.timers.size, 0);
	assert.equal(env.viewer._fileData, null);
	assert.equal(env.viewer._filePassword, undefined);
	assert.equal(env.api.documentLoadGeneration, 2);
	env.viewer.open('B');
	env.reject();
	env.tick(500);
	env.reject();
	env.tick(2000);
	assert.equal(env.scripts.length, 4);
	assert.deepEqual(env.errors, []);
});

test('keeps the current attempt for a direct new open', async () => {
	const env = harness();
	env.viewer.open('A');
	env.reject();
	env.viewer.open('B', 'secret');
	env.viewer.checkModule();
	assert.equal(env.scripts.length, 1);
	env.tick(500);
	env.execute(env.scripts[1]);
	await settle(() => env.opened.length === 1);
	assert.deepEqual(env.opened, ['B']);
	assert.equal(env.api.password, 'secret');
	assert.equal(env.viewer._filePassword, undefined);
});

test('rejects obsolete script execution and runtime callbacks', async () => {
	// Case 1: unstarted obsolete script tag arrives after close and replacement.
	let unstartedFetches = 0;
	const unstarted = harness({ fetch: () => {
		++unstartedFetches;
		return Promise.resolve(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }));
	} });
	unstarted.viewer.open('A');
	const obsoleteUnstarted = unstarted.scripts[0];
	const staleOnError = obsoleteUnstarted.onerror;
	unstarted.viewer.close();
	unstarted.viewer.open('B');
	assert.equal(obsoleteUnstarted['ascPdfWasmOwner']['isCurrent'](), false);
	unstarted.execute(obsoleteUnstarted);
	unstarted.execute(obsoleteUnstarted, 'drawingfile_ie.js');
	staleOnError();
	assert.equal(unstartedFetches, 0);
	assert.equal(unstarted.sandbox.AscViewer.CDrawingFile, undefined);
	assert.equal(unstarted.timers.size, 0);
	assert.deepEqual(unstarted.opened, []);
	assert.deepEqual(unstarted.errors, []);

	// Case 2: already-started script whose WASM fetch resolves after close and replacement.
	let resolveOld;
	let requests = 0;
	let compileCalls = 0;
	let instantiateCalls = 0;
	const trackedWebAssembly = {
		Memory: WebAssembly.Memory,
		RuntimeError: WebAssembly.RuntimeError,
		compileStreaming(...args) {
			++compileCalls;
			return WebAssembly.compileStreaming(...args);
		},
		instantiate(...args) {
			++instantiateCalls;
			return WebAssembly.instantiate(...args);
		}
	};
	const env = harness({
		WebAssembly: trackedWebAssembly,
		fetch: () => {
			++requests;
			if (requests === 1)
				return new Promise(resolve => { resolveOld = resolve; });
			return Promise.resolve(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }));
		}
	});
	env.viewer.open('A');
	env.execute(env.scripts[0]);
	assert.equal(requests, 1);
	env.viewer.close();
	env.viewer.open('B');
	const oldExports = env.sandbox.AscViewer.CDrawingFile;
	env.execute(env.scripts[0]);
	env.execute(env.scripts[0], 'drawingfile_ie.js');
	assert.equal(env.sandbox.AscViewer.CDrawingFile, oldExports);
	assert.equal(requests, 1);
	env.sandbox.AscViewer['onLoadModule']?.();
	resolveOld(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }));
	await new Promise(resolve => setTimeout(resolve, 30));
	assert.equal(compileCalls, 0);
	assert.equal(instantiateCalls, 0);
	assert.deepEqual(env.opened, []);
	assert.deepEqual(env.errors, []);

	env.execute(env.scripts[1]);
	await settle(() => env.opened.length === 1);
	assert.equal(requests, 2);
	assert.equal(compileCalls, 1);
	assert.equal(instantiateCalls, 1);
	assert.deepEqual(env.opened, ['B']);
	assert.deepEqual(env.errors, []);
});

test('scopes terminal cleanup to the failing document', () => {
	for (const replace of [
		env => env.viewer.close(),
		env => env.viewer.open('B'),
		env => { env.api.DocumentRenderer = {}; },
		env => { env.api.documentLoadGeneration++; },
		env => { env.api.isDocumentLoadComplete = true; }
	]) {
		const env = harness({ noHead: true });
		env.viewer.open('A');
		const finish = [...env.timers.values()][0].fn;
		replace(env);
		finish();
		assert.deepEqual(env.errors, []);
	}
});

test('resets a failed background module check without an open document', () => {
	const env = harness();
	env.viewer.checkModule();
	env.reject();
	assert.equal(env.timers.size, 0);
	env.viewer.open('A');
	assert.equal(env.scripts.length, 2);
	assert.deepEqual(env.errors, []);
});

test('keeps font selection until the current engine is ready', async () => {
	for (const ie of [false, true]) {
		// Case 1: close and throw inside InitializeFonts preserves g_fonts_selection_bin.
		const env = harness({ ie });
		const selection = { toUtf8: () => Uint8Array.of(0) };
		env.sandbox.g_fonts_selection_bin = selection;
		let throwRan = false;
		const onRanges = env.sandbox.AscFonts.getSymbolRanges;
		env.sandbox.AscFonts.getSymbolRanges = () => {
			throwRan = true;
			assert.equal(env.sandbox.g_fonts_selection_bin, selection);
			env.viewer.close();
			env.sandbox.AscFonts.getSymbolRanges = onRanges;
			throw new Error('Deferred font setup canceled');
		};
		env.viewer.open('A');
		env.execute(env.scripts[0]);
		await settle(() => throwRan && env.timers.size === 0 && env.viewer._fileData === null);
		assert.equal(env.sandbox.g_fonts_selection_bin, selection);
		env.viewer.open('B');
		env.execute(env.scripts[1]);
		await settle(() => env.opened.length === 1);
		assert.deepEqual(env.opened, ['B']);
		assert.equal(env.sandbox.g_fonts_selection_bin, undefined);
		assert.deepEqual(env.errors, []);

		// Case 2: non-throwing close inside InitializeFonts stops before Loaded and keeps selection.
		const closedQuietly = harness({ ie });
		const quietSelection = { toUtf8: () => Uint8Array.of(0) };
		closedQuietly.sandbox.g_fonts_selection_bin = quietSelection;
		let quietRan = false;
		const quietRanges = closedQuietly.sandbox.AscFonts.getSymbolRanges;
		closedQuietly.sandbox.AscFonts.getSymbolRanges = () => {
			quietRan = true;
			closedQuietly.viewer.close();
			closedQuietly.sandbox.AscFonts.getSymbolRanges = quietRanges;
			return [];
		};
		closedQuietly.viewer.open('A');
		closedQuietly.execute(closedQuietly.scripts[0]);
		await settle(() => quietRan);
		await new Promise(resolve => setImmediate(resolve));
		assert.equal(closedQuietly.sandbox.g_fonts_selection_bin, quietSelection);
		assert.deepEqual(closedQuietly.opened, []);
		assert.deepEqual(closedQuietly.errors, []);
		closedQuietly.viewer.open('B');
		assert.equal(closedQuietly.scripts.length, 2);
		closedQuietly.execute(closedQuietly.scripts[1]);
		await settle(() => closedQuietly.opened.length === 1);
		assert.deepEqual(closedQuietly.opened, ['B']);
		assert.equal(closedQuietly.sandbox.g_fonts_selection_bin, undefined);

		// Case 3: replacing g_fonts_selection_bin during InitializeFonts preserves the replacement.
		const replaced = harness({ ie });
		const initialSelection = { toUtf8: () => Uint8Array.of(0) };
		const nextSelection = { toUtf8: () => Uint8Array.of(1) };
		replaced.sandbox.g_fonts_selection_bin = initialSelection;
		replaced.sandbox.AscFonts.getSymbolRanges = () => {
			replaced.sandbox.g_fonts_selection_bin = nextSelection;
			return [];
		};
		replaced.viewer.open('A');
		replaced.execute(replaced.scripts[0]);
		await settle(() => replaced.opened.length === 1);
		assert.equal(replaced.sandbox.g_fonts_selection_bin, nextSelection);
		assert.deepEqual(replaced.errors, []);
	}
});

test('keeps managed initialization errors with their owner', async () => {
	const unhandled = [];
	const onUnhandled = reason => unhandled.push(reason);
	process.on('unhandledRejection', onUnhandled);
	try {
		for (const ie of [false, true]) {
			const env = harness({ ie });
			env.sandbox.g_fonts_selection_bin = { toUtf8() { throw new Error('broken fonts'); } };
			env.viewer.open('A');
			env.execute(env.scripts[0]);
			await settle(() => env.timers.size > 0);
			env.tick(0);
			assertCritical(env, ie ? -82 : -1205);
			assert.equal(env.scripts.length, 1);

			const openError = harness({ ie });
			openError.sandbox.AscViewer.createFile = () => { throw new Error('broken PDF'); };
			openError.viewer.open('B');
			openError.execute(openError.scripts[0]);
			await settle(() => openError.timers.size > 0);
			assert.deepEqual(openError.errors, []);
			openError.tick(0);
			assertCritical(openError, -82);
			assert.equal(openError.viewer.checkModule(), true);
		}

		// Managed HTTP WASM load failures report -1204 (retrying HTTP 500) and reset the cycle.
		for (const scenario of [
			{
				failFetch: () => Promise.reject(new Error('wasm unexpected fetch error')),
				retryDelays: []
			},
			{
				failFetch: () => Promise.resolve(new Response('missing', { status: 500 })),
				retryDelays: [500, 2000]
			}
		]) {
			let failWasm = true;
			const wasmFail = harness({ fetch: () => (failWasm
				? scenario.failFetch()
				: Promise.resolve(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }))) });
			wasmFail.viewer.open('A');
			wasmFail.execute(wasmFail.scripts[0]);
			for (const delay of scenario.retryDelays) {
				await settle(() => [...wasmFail.timers.values()].some(t => t.delay === delay));
				assert.deepEqual(wasmFail.errors, []);
				wasmFail.tick(delay);
			}
			await settle(() => [...wasmFail.timers.values()].some(t => t.delay === 0));
			assert.deepEqual(wasmFail.errors, []);
			wasmFail.tick(0);
			assertCritical(wasmFail, -1204);
			failWasm = false;
			wasmFail.viewer.open('B');
			wasmFail.execute(wasmFail.scripts[1]);
			await settle(() => wasmFail.opened.length === 1);
			assert.deepEqual(wasmFail.opened, ['B']);
		}

		// Cancelled attempt's async WASM rejection must not fail the replacement document.
		let rejectOldWasm;
		let fetchCount = 0;
		const isolated = harness({ fetch: () => {
			++fetchCount;
			if (fetchCount === 1)
				return new Promise((_, reject) => { rejectOldWasm = reject; });
			return Promise.resolve(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }));
		} });
		isolated.viewer.open('A');
		isolated.execute(isolated.scripts[0]);
		isolated.viewer.close();
		isolated.viewer.open('B');
		rejectOldWasm(new Error('stale wasm failed'));
		isolated.execute(isolated.scripts[1]);
		await settle(() => isolated.opened.length === 1);
		assert.deepEqual(isolated.opened, ['B']);
		assert.deepEqual(isolated.errors, []);
		assert.equal(isolated.timers.size, 0);

		// Top-level IIFE throw in drawingfile_ie.js reports -82 only for its current attempt.
		const ieThrow = harness({ ie: true });
		Object.defineProperty(ieThrow.sandbox.AscViewer, 'CDrawingFile', {
			configurable: true,
			set() { throw new Error('export failed'); }
		});
		ieThrow.viewer.open('A');
		ieThrow.execute(ieThrow.scripts[0]);
		assert.deepEqual(ieThrow.errors, []);
		ieThrow.tick(0);
		assertCritical(ieThrow, -82);

		await new Promise(resolve => setImmediate(resolve));
		assert.deepEqual(unhandled, []);
	} finally {
		process.off('unhandledRejection', onUnhandled);
	}
});

test('retains the existing error for an unreadable PDF and password flow', async () => {
	const invalid = harness();
	invalid.sandbox.AscViewer.createFile = () => null;
	invalid.viewer.open('unreadable');
	invalid.execute(invalid.scripts[0]);
	await settle(() => invalid.errors.length === 1);
	assertCritical(invalid, -82);
	assert.equal(invalid.scripts.length, 1);

	const encrypted = harness({ password: 'P' });
	let prompts = 0;
	encrypted.viewer.registerEvent('onNeedPassword', () => prompts++);
	encrypted.viewer.open('P');
	encrypted.execute(encrypted.scripts[0]);
	await settle(() => encrypted.timers.size > 0);
	encrypted.tick(100);
	assert.equal(prompts, 1);
	assert.equal(encrypted.scripts.length, 1);
	assert.deepEqual(encrypted.errors, []);

	encrypted.viewer.open(null, 'P');
	assert.deepEqual(encrypted.opened, ['P']);
	assert.equal(encrypted.api.password, 'P');
	assert.equal(encrypted.scripts.length, 1);
	assert.deepEqual(encrypted.errors, []);
});

test('cancels the old PDF on refresh and keeps a loaded module on close', async () => {
	// Accepted refresh via real asc_refreshFile -> reopenFileWithReconnection -> _abortPendingDocumentLoad.
	const env = harness();
	env.installApiLifecycle();
	let disconnects = 0;
	env.api.DocInfo = { get_Id: () => 'A' };
	env.api.CoAuthoringApi = { disconnect() { disconnects++; } };
	env.api._coAuthoringInit = function() { this.DocumentRenderer.open('B'); };
	env.viewer.open('A');
	env.api.asc_refreshFile({ get_Id: () => 'B' });
	assert.equal(disconnects, 1);
	assert.equal(env.api.DocInfo.get_Id(), 'B');
	env.execute(env.scripts[0]);
	env.execute(env.scripts[1]);
	await settle(() => env.opened.length === 1);
	env.viewer.close();
	env.viewer.file = null;
	env.viewer.open('C');
	assert.equal(env.scripts.length, 2);
	assert.deepEqual(env.opened, ['B', 'C']);

	// Rejected matching-ID asc_refreshFile cancels both an in-flight script and a delayed retry.
	for (const withRetryTimer of [false, true]) {
		const rejected = harness();
		rejected.installApiLifecycle();
		let rejectedDisconnects = 0;
		rejected.api.DocInfo = { get_Id: () => 'A' };
		rejected.api.CoAuthoringApi = { disconnect() { rejectedDisconnects++; } };
		rejected.api._coAuthoringInit = () => { throw new Error('must not reconnect on matching ID'); };
		rejected.viewer.open('A');
		const staleScript = rejected.scripts[0];
		const staleOnError = staleScript.onerror;
		let lateTimer = null;
		if (withRetryTimer) {
			rejected.reject();
			assert.equal(rejected.timers.size, 1);
			lateTimer = [...rejected.timers.values()][0].fn;
		}
		rejected.api.asc_refreshFile({ get_Id: () => 'A' });
		assert.equal(rejectedDisconnects, 1);
		assert.equal(rejected.timers.size, 0);
		assert.equal(rejected.viewer._fileData, null);
		assert.ok(rejected.events.some(event => event[0] === 'asc_onDocumentUpdateVersion'));
		if (lateTimer) lateTimer();
		staleOnError();
		rejected.execute(staleScript);
		await new Promise(resolve => setImmediate(resolve));
		assert.deepEqual(rejected.opened, []);
		assert.deepEqual(rejected.errors, []);

		// Fresh open after rejected refresh gets a complete retry cycle.
		rejected.viewer.open('C');
		rejected.reject();
		rejected.tick(500);
		rejected.reject();
		rejected.tick(2000);
		rejected.execute(rejected.scripts.at(-1));
		await settle(() => rejected.opened.length === 1);
		assert.deepEqual(rejected.opened, ['C']);
		assert.deepEqual(rejected.errors, []);
	}
});

test('preserves the legacy engine path without a tag owner', async () => {
	const env = harness({ noCurrentScript: true });
	env.viewer.open('A');
	assert.equal(env.scripts[0]['ascPdfWasmOwner'], undefined);
	env.execute(env.scripts[0]);
	await settle(() => env.opened.length === 1);
	assert.deepEqual(env.opened, ['A']);
});

test('suppresses a deferred open exception after another PDF starts with the loaded engine', async () => {
	const env = harness();
	const createFile = env.sandbox.AscViewer.createFile;
	env.sandbox.AscViewer.createFile = function(data) {
		if (data === 'A') throw new Error('broken PDF');
		return createFile(data);
	};
	env.viewer.open('A');
	env.execute(env.scripts[0]);
	await settle(() => env.timers.size > 0);
	env.viewer.open('B');
	env.tick(0);
	assert.deepEqual(env.opened, ['B']);
	assert.deepEqual(env.errors, []);
});

test('does not repeat the file error if its subscriber throws', async () => {
	const env = harness();
	env.sandbox.AscViewer.createFile = () => null;
	const sendEvent = env.api.sendEvent;
	env.api.sendEvent = function(name, ...args) {
		sendEvent.call(this, name, ...args);
		if (name === 'asc_onError') throw new Error('subscriber failed');
	};
	env.viewer.open('A');
	env.execute(env.scripts[0]);
	await settle(() => env.errors.length > 0);
	assertCritical(env, -82);
	assert.equal(env.timers.size, 0);
});

test('reuses the outstanding engine request when replacing an autonomous PDF', async () => {
	let supplyWasm;
	const env = harness({ separate: true, fetch: () => new Promise(resolve => { supplyWasm = resolve; }) });
	env.viewer.open('A');
	env.execute(env.scripts[0]);
	env.viewer.close();
	env.viewer.open('B');
	assert.equal(env.scripts.length, 1);
	assert.equal(env.scripts[0]['ascPdfWasmOwner'], undefined);
	supplyWasm(new Response(wasm, { headers: { 'Content-Type': 'application/wasm' } }));
	await settle(() => env.opened.length > 0);
	assert.deepEqual(env.opened, ['B']);
	assert.deepEqual(env.errors, []);
});

test('stops queued readiness when opening throws after the engine is ready', async () => {
	const env = harness();
	let readyEvents = 0;
	let isLoad = false;
	env.sandbox.AscCommon.g_oIdCounter.IsLoad = () => isLoad;
	env.sandbox.AscCommon.g_oIdCounter.Set_Load = value => { isLoad = value; };
	env.sandbox.AscFonts.initEmbeddedFonts = () => {};
	env.sandbox.g_fontApplication = {};
	env.viewer.doc.GetDrawingDocument = () => ({});
	env.viewer.doc.fontLoader = { isWorking: () => false };
	env.viewer.isStarted = true;
	env.viewer.pageDetector = {};
	env.viewer.initPaintDone = true;
	env.viewer.IsOpenFormsInProgress = false;
	env.viewer.id_main = { style: {} };
	env.viewer.checkLoadCMap = function() { this.checkReady(); };
	env.viewer.openForms = () => {};
	env.viewer.openAnnots = () => { throw new Error('failed to open annotations'); };
	env.viewer.registerEvent('onFileOpened', () => {
		readyEvents++;
		env.viewer.isDocumentContentReady = true;
	});
	env.install(env.viewer, 'pdf/src/viewer.js', 'afterOpen', 'this.');
	const createFile = env.sandbox.AscViewer.createFile;
	env.sandbox.AscViewer.createFile = function(data) {
		const file = createFile(data);
		file.isValid = () => true;
		file.pages = [];
		file.nativeFile = {
			getInteractiveFormsStandardFonts: () => [],
			getInteractiveFormsEmbeddedFonts: () => [],
			getStartID: () => 1
		};
		return file;
	};
	env.viewer.open('A');
	env.execute(env.scripts[0]);
	await settle(() => env.timers.size > 0);
	env.tick(0);
	if (env.timers.size) env.tick(0);
	assertCritical(env, -82);
	assert.equal(readyEvents, 0);
	assert.equal(isLoad, false);
	assert.equal(env.viewer.checkModule(), true);
});
