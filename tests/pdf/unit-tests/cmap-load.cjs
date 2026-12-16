'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const codeWindow = {};
vm.runInNewContext(source('common/errorCodes.js'), {window: codeWindow});
const Asc = codeWindow.Asc;
const OPEN_ERROR = Asc.c_oAscError.ID.ConvertationOpenError;
const viewerSource = source('pdf/src/viewer.js').replace(/([\w.]+)[ \t]+=/g, '$1 =');

function loadViewerMethod(name, globals) {
	return vm.runInNewContext('(' + method(viewerSource, name, 'this.') + ')', globals);
}

function createTimers() {
	const queue = [];
	return {
		setTimeout(fn) {
			queue.push(fn);
			return queue.length;
		},
		flush() {
			const pending = queue.splice(0);
			for (const fn of pending)
				fn();
		},
		get pending() { return queue.length; }
	};
}

function createFile(options = {}, applied = [], closed = []) {
	let open = options.valid !== false;
	return {
		name: options.name || 'doc.pdf',
		pages: open ? [{}] : [],
		isValid: () => open,
		isNeedCMap: () => options.needCMap !== false,
		setCMap(bytes) { applied.push(bytes); },
		close() {
			open = false;
			closed.push(this.name);
		}
	};
}

function createViewer(options = {}) {
	const requests = [];
	const ready = [];
	const applied = [];
	const closed = [];
	const finishes = [];
	const clearedTimers = [];
	const timers = createTimers();
	const location = options.location || {protocol: 'https:', href: 'https://example.test/editor'};
	const globals = {
		XMLHttpRequest: function() {
			requests.push(this);
			this.status = 200;
			this.response = Uint8Array.from(options.bytes || [1, 2, 3]).buffer;
			this.open = (methodName, url, async) => {
				this.method = methodName;
				this.url = url;
				this.async = async;
				if (options.openThrow)
					throw new Error('xhr open failed');
			};
			this.send = () => { this.sent = true; };
			this.abort = () => {
				this.abortCount = (this.abortCount || 0) + 1;
				this.aborted = true;
			};
			this.overrideMimeType = () => {};
			this.setRequestHeader = () => {};
		},
		location,
		Asc,
		window: options.window || {}
	};
	const api = {
		documentLoadGeneration: 1,
		isDocumentLoadComplete: options.documentLoadComplete === true,
		isSeparateModule: options.separate === true,
		DocumentRenderer: null,
		_finishPdfEngineLoadFailure(isCurrent, code) {
			finishes.push({code, current: isCurrent()});
		}
	};
	const file = options.file || createFile(options, applied, closed);
	const viewer = {
		Api: api,
		file,
		openSessionId: 0,
		_moduleOpenId: 1,
		isCMapLoading: false,
		isDocumentReady: false,
		isDocumentContentReady: false,
		isRepaint: options.isRepaint === true,
		initPaintDone: options.initPaintDone === true,
		scheduledRepaintTimer: options.scheduledRepaintTimer ?? null,
		onAfterPaintCallback: options.onAfterPaintCallback || [],
		onDocumentReady() { ready.push(this.file); },
		getPDFDoc() { return null; },
		onUpdateOverlay() {}
	};
	api.DocumentRenderer = viewer;
	const cleanupGlobals = {
		clearTimeout(id) { clearedTimers.push(id); },
		clearInterval() {},
		CDocumentPagesInfo: function() { this.pages = []; }
	};
	viewer._scheduleModuleOpenError = loadViewerMethod('_scheduleModuleOpenError', {setTimeout: timers.setTimeout});
	viewer._failCMapOpen = loadViewerMethod('_failCMapOpen', globals);
	viewer.checkLoadCMap = loadViewerMethod('checkLoadCMap', globals);
	viewer._cancelPendingPaintCallbacks = loadViewerMethod('_cancelPendingPaintCallbacks', {});
	viewer.cancelPendingLoad = loadViewerMethod('cancelPendingLoad', cleanupGlobals);
	viewer.close = loadViewerMethod('close', cleanupGlobals);
	viewer._paint = loadViewerMethod('_paint', {
		Asc: {editor: {checkLastWork() { throw new Error('unexpected paint'); }}},
		AscCommon: {CollaborativeEditing: {waitingImagesForLoad: false}}
	});
	return {viewer, api, requests, ready, applied, closed, finishes, clearedTimers, timers, file};
}

function respond(xhr, status, bytes) {
	xhr.status = status;
	if (bytes)
		xhr.response = Uint8Array.from(bytes).buffer;
	xhr.onload();
}

function openFailure(env) {
	env.timers.flush();
	return env.finishes;
}

test('the open error code is ConvertationOpenError', () => {
	assert.equal(OPEN_ERROR, -82);
});

test('applies a 200 CMap and continues opening', () => {
	const env = createViewer({bytes: [9, 8, 7]});
	env.viewer.checkLoadCMap(true);
	assert.equal(env.requests.length, 1);
	assert.equal(env.requests[0].method, 'GET');
	assert.equal(env.requests[0].url, '../../../../sdkjs/pdf/src/engine/cmap.bin');
	assert.equal(env.requests[0].async, true);
	assert.equal(env.requests[0].responseType, 'arraybuffer');
	assert.equal(env.requests[0].sent, true);
	respond(env.requests[0], 200);
	assert.equal(env.applied.length, 1);
	assert.deepEqual([...new Uint8Array(env.applied[0])], [9, 8, 7]);
	assert.deepEqual(env.ready, [env.file]);
	assert.equal(env.viewer.isCMapLoading, false);
	assert.deepEqual(openFailure(env), []);
});

test('opens without a request when the PDF has no external CMap', () => {
	const env = createViewer({needCMap: false});
	env.viewer.checkLoadCMap(true);
	assert.equal(env.requests.length, 0);
	assert.deepEqual(env.ready, [env.file]);
	assert.deepEqual(openFailure(env), []);
});

test('finishes the open and closes the file on the first non-200 CMap response', () => {
	for (const status of [404, 500, 403]) {
		const env = createViewer({isRepaint: true, initPaintDone: true, scheduledRepaintTimer: 7});
		env.viewer.checkLoadCMap(true);
		respond(env.requests[0], status);
		assert.equal(env.requests.length, 1, 'status ' + status);
		assert.equal(env.ready.length, 0, 'status ' + status);
		assert.equal(env.applied.length, 0, 'status ' + status);
		assert.equal(env.viewer.isCMapLoading, false, 'status ' + status);
		assert.equal(env.viewer.file, null, 'status ' + status);
		assert.deepEqual(env.closed, ['doc.pdf'], 'status ' + status);
		assert.equal(env.viewer.isRepaint, false, 'status ' + status);
		assert.equal(env.viewer.initPaintDone, false, 'status ' + status);
		assert.equal(env.viewer.scheduledRepaintTimer, null, 'status ' + status);
		assert.equal(env.viewer._paint(), false, 'status ' + status);
		assert.equal(env.timers.pending, 1, 'status ' + status);
		assert.deepEqual(openFailure(env), [{code: OPEN_ERROR, current: true}], 'status ' + status);
	}
});

test('opens in the same viewer after a network error and then a 200', () => {
	const env = createViewer();
	env.viewer.checkLoadCMap(true);
	env.requests[0].response = Uint8Array.from([1]).buffer;
	env.requests[0].onerror();
	assert.equal(env.requests.length, 2);
	assert.equal(env.ready.length, 0);
	env.requests[1].response = Uint8Array.from([4, 5]).buffer;
	respond(env.requests[1], 200);
	assert.deepEqual([...new Uint8Array(env.applied[0])], [4, 5]);
	assert.deepEqual(env.ready, [env.file]);
	assert.equal(env.viewer.isCMapLoading, false);
	assert.deepEqual(openFailure(env), []);
});

test('finishes the open and closes the file after three network errors', () => {
	const env = createViewer({isRepaint: true});
	env.viewer.checkLoadCMap(true);
	env.requests[0].onerror();
	env.requests[1].onerror();
	env.requests[2].onerror();
	assert.equal(env.requests.length, 3);
	assert.equal(env.ready.length, 0);
	assert.equal(env.applied.length, 0);
	assert.equal(env.viewer.isCMapLoading, false);
	assert.equal(env.viewer.file, null);
	assert.deepEqual(env.closed, ['doc.pdf']);
	assert.equal(env.viewer.isRepaint, false);
	assert.equal(env.viewer._paint(), false);
	assert.deepEqual(openFailure(env), [{code: OPEN_ERROR, current: true}]);
});

test('leaves an unanswered CMap request to the host deadline', () => {
	const env = createViewer();
	env.viewer.checkLoadCMap(true);
	assert.equal(env.requests.length, 1);
	assert.equal(env.requests[0].sent, true);
	assert.equal(env.ready.length, 0);
	assert.equal(env.viewer.isCMapLoading, true);
	assert.equal(env.timers.pending, 0);
	assert.deepEqual(openFailure(env), []);
});

test('cancelPendingLoad aborts the opening request and ignores late responses during the next open', () => {
	for (const [keepFile, valid] of [[true, true], [false, true], [false, false]]) {
		const env = createViewer({valid});
		env.viewer.checkLoadCMap(true);
		const oldXhr = env.requests[0];
		const lateLoad = oldXhr.onload;
		const lateError = oldXhr.onerror;
		env.viewer.cancelPendingLoad(keepFile);
		assert.equal(oldXhr.aborted, true);
		assert.equal(oldXhr.abortCount, 1);
		assert.equal(oldXhr.onload, null);
		assert.equal(oldXhr.onerror, null);
		if (!keepFile) {
			assert.equal(env.viewer.file, null);
			assert.deepEqual(env.closed, ['doc.pdf']);
		}

		const next = createFile({name: 'next.pdf'}, env.applied, env.closed);
		env.viewer.file = next;
		env.api.DocumentRenderer = env.viewer;
		env.viewer.checkLoadCMap(true);

		oldXhr.status = 404;
		lateLoad.call(oldXhr);
		oldXhr.status = 200;
		lateLoad.call(oldXhr);
		lateError.call(oldXhr);
		assert.equal(env.viewer.isCMapLoading, true);
		assert.equal(env.viewer.file, next);
		assert.equal(env.ready.length, 0);
		assert.equal(env.applied.length, 0);
		assert.equal(env.timers.pending, 0);

		respond(env.requests[1], 200, [6]);
		assert.deepEqual(env.ready, [next]);
		assert.deepEqual([...new Uint8Array(env.applied[0])], [6]);
		assert.deepEqual(openFailure(env), []);
	}
});

test('merge and history calls keep the previous CMap policy', () => {
	const httpError = createViewer({separate: true, window: {AscViewer: {baseEngineUrl: 'https://example.test/engine/'}}});
	httpError.viewer.checkLoadCMap();
	assert.equal(httpError.requests[0].url, 'https://example.test/engine/cmap.bin');
	respond(httpError.requests[0], 404);
	assert.equal(httpError.ready.length, 0);
	assert.equal(httpError.viewer.isCMapLoading, true);
	assert.equal(httpError.timers.pending, 0);

	const network = createViewer();
	network.viewer.checkLoadCMap();
	network.requests[0].onerror();
	network.requests[1].onerror();
	network.requests[2].onerror();
	assert.equal(network.requests.length, 3);
	assert.deepEqual(network.ready, [network.file]);
	assert.equal(network.applied.length, 0);
	assert.deepEqual(openFailure(network), []);

	const local = createViewer({location: {protocol: 'file:', href: 'file:///local.pdf'}});
	local.viewer.checkLoadCMap();
	respond(local.requests[0], 404, [3]);
	assert.deepEqual([...new Uint8Array(local.applied[0])], [3]);
	assert.deepEqual(local.ready, [local.file]);
	assert.deepEqual(openFailure(local), []);
});

test('afterOpen requests open failure only for a browser HTTP open', () => {
	function flag(options = {}) {
		const calls = [];
		const globals = {
			window: options.window || {},
			location: options.location || {protocol: 'https:', href: 'https://example.test/editor'},
			AscFonts: {initEmbeddedFonts() {}},
			AscCommon: {g_oIdCounter: {IsLoad: () => false, Set_Load() {}}},
			g_fontApplication: {}
		};
		const afterOpen = loadViewerMethod('afterOpen', globals);
		const viewer = {
			Api: {
				isSeparateModule: options.separate === true,
				WordControl: {},
				_finishPdfEngineLoadFailure: options.finish === false ? undefined : function() {}
			},
			overlay: {},
			pagesInfo: {setCount() {}},
			getPDFDoc: () => ({GetDrawingDocument: () => ({}), UpdateCurMaxApIdx() {}}),
			DrawingObjects: {mergeDrawings() {}},
			file: {
				pages: [],
				nativeFile: {
					getInteractiveFormsStandardFonts: () => [],
					getInteractiveFormsEmbeddedFonts: () => [],
					getStartID: () => 0
				},
				isNeedPassword: () => true
			},
			checkLoadCMap(value) { calls.push(value); },
			openForms() {},
			openAnnots() {}
		};
		afterOpen.call(viewer);
		return calls;
	}

	assert.deepEqual(flag(), [true]);
	assert.deepEqual(flag({location: {protocol: 'http:', href: 'http://example.test/editor'}}), [true]);
	assert.deepEqual(flag({separate: true}), [false]);
	assert.deepEqual(flag({window: {AscDesktopEditor: {}}}), [false]);
	assert.deepEqual(flag({window: {NATIVE_EDITOR_ENJINE: true}}), [false]);
	assert.deepEqual(flag({location: {protocol: 'file:', href: 'file:///local.pdf'}}), [false]);
	assert.deepEqual(flag({finish: false}), [false]);
});

test('finishes the open and stops afterOpen when the CMap request cannot start', () => {
	const env = createViewer({openThrow: true});
	const steps = [];
	const globals = {
		window: {},
		location: {protocol: 'https:', href: 'https://example.test/editor'},
		AscFonts: {initEmbeddedFonts() {}},
		AscCommon: {g_oIdCounter: {IsLoad: () => false, Set_Load() { steps.push('setLoad'); }}},
		g_fontApplication: {}
	};
	env.viewer.afterOpen = loadViewerMethod('afterOpen', globals);
	env.viewer.Api.WordControl = {};
	env.viewer.overlay = {};
	env.viewer.pagesInfo = {setCount() {}};
	env.viewer.getPDFDoc = () => ({
		GetDrawingDocument: () => ({}),
		BlurActiveObject() {},
		UpdateCurMaxApIdx() { steps.push('updateMaxIdx'); }
	});
	env.viewer.DrawingObjects = {mergeDrawings() {}};
	env.viewer.openForms = () => { steps.push('openForms'); };
	env.viewer.openAnnots = () => { steps.push('openAnnots'); };
	env.file.nativeFile = {
		getInteractiveFormsStandardFonts: () => [],
		getInteractiveFormsEmbeddedFonts: () => [],
		getStartID: () => { steps.push('getStartID'); return 0; }
	};

	assert.doesNotThrow(() => env.viewer.afterOpen());
	assert.equal(env.ready.length, 0);
	assert.equal(env.viewer.isCMapLoading, false);
	assert.equal(env.viewer.file, null);
	assert.deepEqual(env.closed, ['doc.pdf']);
	assert.deepEqual(steps, []);
	assert.deepEqual(openFailure(env), [{code: OPEN_ERROR, current: true}]);
});

test('still delivers ConvertationOpenError if file cleanup throws during CMap failure', () => {
	const env = createViewer();
	env.file.close = () => { throw new Error('close failed'); };
	env.viewer.checkLoadCMap(true);
	assert.doesNotThrow(() => respond(env.requests[0], 404));
	assert.equal(env.viewer.isCMapLoading, false);
	assert.equal(env.viewer.file, null);
	assert.deepEqual(openFailure(env), [{code: OPEN_ERROR, current: true}]);
});

test('preserves a replacement open triggered inside a paint cancel callback', () => {
	const next = createFile({name: 'next.pdf'});
	const env = createViewer({
		onAfterPaintCallback: [{
			onCancel() {
				env.viewer._moduleOpenId += 1;
				env.viewer.file = next;
			}
		}]
	});
	env.viewer.checkLoadCMap(true);
	respond(env.requests[0], 404);
	assert.equal(env.viewer.file, next);
	assert.equal(env.timers.pending, 0);
	assert.deepEqual(openFailure(env), []);
});

test('reports ConvertationOpenError on reopen even when isDocumentLoadComplete stayed true', () => {
	const env = createViewer({documentLoadComplete: true});
	env.viewer.checkLoadCMap(true);
	respond(env.requests[0], 404);
	assert.equal(env.viewer.file, null);
	assert.deepEqual(openFailure(env), [{code: OPEN_ERROR, current: true}]);
});

test('drops a CMap open error when the document is no longer current', () => {
	function stale(change) {
		const env = createViewer();
		env.viewer.checkLoadCMap(true);
		respond(env.requests[0], 404);
		assert.equal(env.timers.pending, 1);
		change(env);
		assert.deepEqual(openFailure(env), []);
		return env;
	}

	stale(env => { env.api.documentLoadGeneration += 1; });
	stale(env => { env.api.DocumentRenderer = {}; });
	stale(env => { env.viewer.file = createFile({name: 'other.pdf'}); });
	stale(env => { env.viewer.openSessionId += 1; });
	stale(env => { env.viewer._moduleOpenId += 1; });
	stale(env => { env.viewer.isDocumentContentReady = true; });
});
