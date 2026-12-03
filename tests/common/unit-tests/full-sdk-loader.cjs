'use strict';

const assert = require('node:assert/strict');
const {execFileSync} = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const noop = () => {};
const incomplete = 'sdk-execution-incomplete';
const critical = -1;
const openError = ['asc_onError', -82, critical];

function fixture() {
	const scripts = [];
	const timers = [];
	const log = [];
	const disconnects = [];
	const spyCalls = [];
	const fontCallbacks = {};
	let refreshCallback;
	let fileCallback;
	const Asc = {
		c_oAscError: {
			ID: {LoadingScriptError: -24, LoadingFontError: -26, ConvertationOpenError: -82},
			Level: {Critical: critical, NoCritical: 0}
		},
		c_oAscRestrictionType: {None: 0},
		c_oAscFileType: {UNKNOWN: 0},
		c_oAscMathInputType: {Unicode: 0},
		c_oAscAsyncAction: {},
		c_oAscAsyncActionType: {}
	};
	const Empty = function() {};
	const AscCommon = {
		AscBrowser: {},
		c_oAscAdvancedOptionsAction: {None: 0, Open: 1},
		translateManager: {init: noop},
		InitOnMessage: noop,
		c_oCloseCode: {quiet: 4000},
		EncryptionWorker: {
			isNeedCrypt: () => false,
			asc_setAdvancedOptions: (...args) => {
				spyCalls.push(['EncryptionWorker.asc_setAdvancedOptions', ...args]);
				return false;
			}
		},
		g_oDocumentUrls: {init: noop},
		c_oSerFormat: {Signature: 'test'},
		getClientInfoString: (...args) => {
			spyCalls.push(['getClientInfoString', ...args]);
			return 'info';
		},
		OpenFileResult: function() {
			spyCalls.push(['OpenFileResult']);
		},
		openFileCommand: (id, url, changes, token, signature, callback) => { fileCallback = callback; },
		CDocsCoApi: function() {
			this.init = (...args) => spyCalls.push(['CoApi.init', ...args]);
			this.set_url = (...args) => spyCalls.push(['CoApi.set_url', ...args]);
			this.sendCommand = (...args) => spyCalls.push(['CoApi.sendCommand', ...args]);
			this.callPRC = (command, timeout, callback) => {
				assert.equal(command.type, 'wopi_RefreshFile');
				refreshCallback = callback;
				return true;
			};
			this.disconnect = code => {
				disconnects.push(code);
				this.onDisconnect?.('test', 4001);
			};
			this.sendClientLog = (level, message) => log.push([level, message]);
		},
		COpenProgress: Empty, MacroRecorder: Empty, CSpellCheckApi: Empty, CShortcuts: Empty,
		CFormatPainter: Empty, CEyedropper: Empty, CInkDrawer: Empty, CMainEditorFrameManager: Empty
	};
	const context = vm.createContext({
		Asc, AscCommon,
		AscFonts: {load: (api, success, error) => Object.assign(fontCallbacks, {success, error})},
		document: {
			createElement: tag => ({tag}),
			getElementById: () => null,
			head: {appendChild: script => scripts.push(script)}
		},
		location: {protocol: 'https:', host: 'editor.example', pathname: '/'},
		console: {error: message => log.push(message)},
		setTimeout: callback => timers.push(callback),
		performance: {now: () => 0},
		scriptDirectory: '/preferred/'
	});
	context.window = context;
	const text = source('common/editorscommon.js');
	const extract = (start, end) => {
		const first = text.indexOf(start);
		const last = text.indexOf(end, first + start.length);
		assert.ok(first >= 0 && last > first, start);
		return text.slice(first, last);
	};
	vm.runInContext(
		extract('\tfunction loadScript(', '\tfunction getAltGr(') +
		extract('\tvar g_oBackoffDefaults =', '\tfunction backoffOnError(') +
		extract('\tfunction sendClientLog(', '\tfunction getNativePrintRanges(') +
		'Object.assign(AscCommon, {loadScript, loadSdk, loadChartStyles, Backoff, g_oBackoffDefaults, sendClientLog});',
		context, {filename: 'common/editorscommon.js'}
	);
	vm.runInContext(source('common/apiBase.js'), context, {filename: 'common/apiBase.js'});
	const events = [];
	const steps = [];
	const api = new AscCommon.baseEditorsApi({}, 1);
	Object.assign(api, {
		_editorNameById: () => 'cell',
		initBroadcastChannel: noop,
		asc_registerCallback: noop,
		_onEndLoadSdk: () => steps.push(['SDK', api.isLoadFullApi]),
		onEndLoadDocInfo: () => steps.push(['document info']),
		sendEvent: (...args) => events.push(args),
		initCollaborativeEditing: () => spyCalls.push(['initCollaborativeEditing']),
		User: {asc_getId: () => 'user'},
		_getOpenCmd: () => spyCalls.push(['_getOpenCmd']),
		sync_StartAction: (...args) => steps.push(['start', ...args]),
		sync_EndAction: (...args) => steps.push(['end', ...args])
	});
	return {
		context, scripts, timers, steps, events, log, disconnects, spyCalls, fontCallbacks, api,
		expireRefresh: () => refreshCallback(true),
		finishFile: () => fileCallback(-4, null)
	};
}

test('genuine bundle completion enables the full editor API before document info is applied', () => {
	const {api, scripts, steps, events} = fixture();
	api._init();
	assert.equal(api.isLoadFullApi, false);
	scripts[0].ascSdkExecutionComplete = true;
	const load = scripts[0].onload;
	load();
	load();
	assert.equal(api.isLoadFullApi, true);
	assert.equal(api._isFullSdkLoadFailed, false);
	assert.deepEqual(steps, [['SDK', true], ['document info']]);
	assert.deepEqual(events, []);
});

for (const marker of [undefined, 'true']) {
	test('incomplete execution is terminal after locale initialization (' + marker + ')', () => {
		const {api, context, scripts, timers, steps, events, log} = fixture();
		api._init();
		context.AscCommon.g_oDefaultCultureInfo = {LCID: 1033};
		const [script] = scripts;
		if (marker !== undefined) script.ascSdkExecutionComplete = marker;
		const {onload, onerror} = script;
		onload.call(script);
		onload.call(script);
		onerror.call(script);
		assert.equal(script.onload, null);
		assert.equal(script.onerror, null);
		assert.equal(api.isLoadFullApi, false);
		assert.equal(api._isFullSdkLoadFailed, true);
		assert.deepEqual(steps, []);
		assert.deepEqual(timers, []);
		assert.deepEqual(events, [openError]);
		assert.deepEqual(log, [incomplete, ['error', incomplete]]);
	});
}

test('terminal SDK failure ignores current connection load events without prior refresh', () => {
	const {api, scripts, events, steps} = fixture();
	const old = api.CoAuthoringApi;
	api._coAuthoringInit();
	api._init();
	assert.notEqual(api._ignoreCurrentConnectionLoadEvents, true);
	scripts[0].onload();
	assert.equal(api._ignoreCurrentConnectionLoadEvents, true);
	steps.length = 0;
	for (const status of ['ok', 'err', 'needpassword', 'updateversion']) {
		old.onDocumentOpen({data: {type: 'open', status}});
	}
	assert.deepEqual(steps, []);
	assert.deepEqual(events, [openError]);
});

test('terminal SDK failure ends active actions and invalidates connection and file callbacks', () => {
	const {api, context, scripts, events, steps, timers, spyCalls, fontCallbacks, expireRefresh, finishFile} = fixture();
	const old = api.CoAuthoringApi;
	api._coAuthoringInit();
	api.documentIsWopi = true;
	api.onRefreshFile();
	api._onOpenCommand('/Editor.bin');
	const wopiRequest = api.wopiRefreshRequestId;
	const generation = api.documentLoadGeneration;
	const order = [];
	api.isOpenActionActive = true;
	api.isDisconnectActionActive = true;
	api.openResult = {};
	api.openFileCryptBinary = {};
	api.endOpenAction = () => { order.push('open'); throw Error('subscriber failure'); };
	api.endDisconnectAction = () => order.push('disconnect action');
	api.endServerIdWaitAction = () => order.push('server wait');
	api._finishPluginQueuePause = resume => order.push(['plugins', resume]);
	context.AscCommon.sendClientLog = (level, reason, owner) => {
		assert.equal(owner.CoAuthoringApi, old);
		order.push([level, reason]);
		throw Error('logger failure');
	};
	old.disconnect = code => {
		order.push(['disconnect', code, api.CoAuthoringApi !== old]);
		old.onDisconnect('late', 4001);
	};
	api._init();
	scripts[0].onload();
	assert.equal(api.documentLoadGeneration, generation + 1);
	assert.equal(api.wopiRefreshRequestId, wopiRequest + 1);
	assert.equal(api.isRefreshInProgress, false);
	assert.equal(api._ignoreCurrentConnectionLoadEvents, true);
	assert.deepEqual(order, [
		'open', 'disconnect action', 'server wait', ['plugins', false], ['error', incomplete], ['disconnect', 4000, true]
	]);

	// Spy every guarded side effect after terminal SDK failure to confirm early returns execute.
	const initialDocInfo = api.DocInfo;
	const postFailLogCalls = [];
	context.AscCommon.sendClientLog = (...args) => postFailLogCalls.push(args);
	api._pausePluginQueueForRefresh = () => spyCalls.push(['_pausePluginQueueForRefresh']);
	api._flushPdfEndActions = () => spyCalls.push(['_flushPdfEndActions']);
	steps.length = 0;
	spyCalls.length = 0;

	for (const name of [
		'asc_setDocInfo', 'asc_getEditorPermissions', '_coAuthoringInit', 'asc_LoadDocument',
		'asc_openDocumentFromBytes', 'openFileCryptCallback', 'asc_refreshFile', 'onEndLoadFile',
		'onRefreshFile', 'reopenFileWithReconnection', '_onErrorLoadModule'
	]) api[name]({id: 'late-doc'});
	for (const status of ['ok', 'err', 'needpassword', 'updateversion']) {
		old.onDocumentOpen({data: {type: 'open', status}});
	}
	old.onFirstConnect();
	old.onDisconnect('late', 4001);
	old.onLicense({});
	expireRefresh();
	fontCallbacks.error();
	fontCallbacks.success();
	finishFile();
	for (let attempt = 1; attempt <= 3; attempt++) {
		scripts[attempt].onerror();
		timers.shift()?.();
	}
	assert.equal(api.DocInfo, initialDocInfo);
	assert.equal(api.advancedOptionsAction, context.AscCommon.c_oAscAdvancedOptionsAction.None);
	assert.equal(api.openResult, null);
	assert.equal(api.openFileCryptBinary, null);
	assert.deepEqual(postFailLogCalls, []);
	assert.deepEqual(spyCalls, []);
	assert.deepEqual(steps, []);
	assert.deepEqual(events, [openError]);
});

test('late loadSdk callbacks and failing teardown hooks remain isolated after terminal SDK failure', () => {
	// Late onSuccess / onError callbacks after _isFullSdkLoadFailed must be ignored.
	const late = fixture();
	let capturedSuccess, capturedError;
	late.context.AscCommon.loadSdk = (name, onSuccess, onError) => {
		capturedSuccess = onSuccess;
		capturedError = onError;
	};
	late.api._init();
	capturedError(incomplete);
	assert.equal(late.api._isFullSdkLoadFailed, true);
	assert.deepEqual(late.events, [openError]);
	capturedSuccess();
	capturedError(incomplete);
	capturedError('network-error');
	assert.equal(late.api.isLoadFullApi, false);
	assert.deepEqual(late.steps, []);
	assert.deepEqual(late.events, [openError]);

	// Completed document load skips _finishPluginQueuePause.
	const completed = fixture();
	const pauseCalls = [];
	completed.api.isDocumentLoadComplete = true;
	completed.api._finishPluginQueuePause = resume => pauseCalls.push(resume);
	completed.api._init();
	completed.scripts[0].onload();
	assert.deepEqual(pauseCalls, []);
	assert.deepEqual(completed.events, [openError]);

	// Throwing _finishPluginQueuePause and throwing prevCoApi.disconnect still deliver asc_onError.
	const throwing = fixture();
	const prevCoApi = throwing.api.CoAuthoringApi;
	const teardownCalls = [];
	throwing.api.isDocumentLoadComplete = false;
	throwing.api._finishPluginQueuePause = resume => {
		teardownCalls.push(['pause', resume]);
		throw new Error('plugin queue failure');
	};
	prevCoApi.disconnect = code => {
		teardownCalls.push(['disconnect', code]);
		throw new Error('disconnect failure');
	};
	throwing.api._init();
	throwing.scripts[0].onload();
	assert.notEqual(throwing.api.CoAuthoringApi, prevCoApi);
	assert.deepEqual(teardownCalls, [['pause', false], ['disconnect', 4000]]);
	assert.deepEqual(throwing.events, [openError]);
});

test('each attempt owns its completion marker even for concurrent loads of the same URL', () => {
	const {context, scripts} = fixture();
	const results = [];
	for (const index of [0, 1, 2]) {
		context.AscCommon.loadSdk('cell', () => results.push(index), reason => results.push([index, reason]));
	}
	assert.deepEqual(scripts.map(script => script.src), Array(3).fill('/preferred/sdk-all.js'));
	scripts[0].ascSdkExecutionComplete = scripts[2].ascSdkExecutionComplete = true;
	scripts[0].onload();
	scripts[1].onload();
	scripts[2].onload();
	assert.deepEqual(results, [0, [1, incomplete], 2]);
});

for (const outcome of ['success', 'incomplete', 'network']) {
	test('network failures retry only failed transfers (' + outcome + ')', () => {
		const {api, scripts, timers, events} = fixture();
		api._init();
		const onerror = scripts[0].onerror;
		onerror();
		onerror();
		assert.equal(timers.length, 1);
		timers.shift()();
		const next = scripts[2];
		if (outcome === 'network') {
			next.onerror();
			timers.shift()();
			scripts[3].onerror();
			assert.deepEqual(events, [['asc_onError', -24, critical]]);
			assert.equal(scripts.length, 4);
		} else {
			if (outcome === 'success') next.ascSdkExecutionComplete = true;
			next.onload();
			assert.deepEqual(events, outcome === 'success' ? [] : [openError]);
			assert.equal(scripts.length, 3);
		}
		assert.equal(api.isLoadFullApi, outcome === 'success');
		assert.deepEqual(timers, []);
	});
}

test('font failure is deferred and chart failure stays noncritical after full SDK load', () => {
	const {api, scripts, timers, fontCallbacks, events} = fixture();
	const diagnostic = {resource: 'fonts.js', stage: 'script', reason: 'script-load'};
	api._hasFontErrorCallback = () => true;
	api._init();
	scripts[0].ascSdkExecutionComplete = true;
	scripts[0].onload();
	fontCallbacks.error(diagnostic);
	assert.deepEqual(events, []);
	timers.shift()();
	assert.equal(events.length, 1);
	assert.deepEqual(events[0].slice(0, 3), ['asc_onError', -26, critical]);
	assert.deepEqual({...events[0][3]}, diagnostic);

	scripts[1].onerror();
	timers.shift()();
	scripts[2].onerror();
	timers.shift()();
	scripts[3].onerror();
	assert.deepEqual(events.slice(1), [['asc_onError', -24, 0]]);
});

test('generic script loads preserve the element receiver and event with an optional callback', () => {
	const {context, scripts, timers} = fixture();
	const {loadScript, loadSdk} = context.AscCommon;
	const event = {type: 'load'};
	let receiver;
	loadScript('/unmanaged', function(actual) {
		assert.equal(actual, event);
		receiver = this;
	}, undefined, 'true');
	scripts[0].onload(event);
	assert.equal(receiver, scripts[0]);
	loadScript('/optional');
	scripts[1].onload?.();
	loadScript('/optional-error');
	for (let index = 2; index < 5; index++) {
		scripts[index].onerror();
		timers.shift()?.();
	}
	// Incomplete SDK load with omitted onError callback must not throw or call onSuccess.
	let loaded = 0;
	loadSdk('word', () => loaded++);
	scripts[scripts.length - 1].onload();
	assert.equal(loaded, 0);
});

for (const [flag, value] of [['AscNotLoadAllScript', true], ['native', {}], ['NATIVE_EDITOR_ENJINE', true]]) {
	test(flag + ' completes without a browser script tag', () => {
		const {context, scripts} = fixture();
		context[flag] = value;
		let loaded = 0;
		context.AscCommon.loadSdk('word', () => loaded++);
		context.AscCommon.loadSdk('word');
		assert.equal(loaded, 1);
		assert.deepEqual(scripts, []);
	});
}

for (const mode of [0, 1, 2, 'no registration']) {
	test('desktop bridge preserves loading and registration order (' + mode + ')', () => {
		const {context, scripts, timers} = fixture();
		const calls = [];
		let pending;
		context.scriptDirectory = '';
		context.AscDesktopEditor = {LoadJS: url => { calls.push(['bridge', url]); return mode; }};
		if (mode !== 'no registration') {
			context.local_load_add = (registration, name, url) => {
				pending = registration;
				calls.push(['add', name, url]);
			};
			context.local_load_remove = url => calls.push(['remove', url]);
		}
		let loaded = 0;
		const url = './../../../../sdkjs/word/sdk-all.js';
		context.AscCommon.loadSdk('word', () => loaded++);
		const expected = mode === 'no registration' ? [] : [['add', 'sdk-all-from-min', url], ['bridge', url]];
		if (mode === 0 || mode === 1) expected.push(['remove', url]);
		assert.deepEqual(calls, expected);
		assert.equal(loaded, 0);
		if (mode === 0 || mode === 'no registration') {
			assert.equal(scripts[0].src, url);
			scripts[0].ascSdkExecutionComplete = true;
			scripts[0].onload();
		} else if (mode === 1) {
			timers.shift()();
		} else {
			pending.completeLoad();
		}
		assert.equal(loaded, 1);

		// Modes 1 and 2 must tolerate an omitted onSuccess callback cleanly.
		if (mode === 1 || mode === 2) {
			const timersBefore = timers.length;
			context.AscCommon.loadSdk('word');
			if (mode === 1) {
				assert.equal(timers.length, timersBefore);
			} else {
				assert.doesNotThrow(() => pending.completeLoad());
			}
		}
	});
}

for (const [file, prefix, format] of [
	['cell/api.js', 'spreadsheet_api.prototype.', 'CSV'],
	['word/api.js', 'asc_docs_api.prototype.', 'TXT']
]) {
	test(format + ' drops encoding download callbacks after terminal SDK failure', () => {
		const {context, api, scripts, events} = fixture();
		let completePreview;
		api.asc_checkNeedCallback = () => true;
		api.handlers = {hasTrigger: () => true, trigger: api.sendEvent};
		Object.assign(context, {
			Blob: function() {},
			FileReader: function() {},
			c_oAscAdvancedOptionsID: {[format]: format},
			c_oAscError: {ID: {Unknown: -1}, Level: {Critical: critical}}
		});
		Object.assign(context.AscCommon, {
			c_oAscCodePageNone: 0,
			c_oAscCsvDelimiter: {Comma: 1},
			getEncodingParams: () => [],
			getEncodingByBOM: () => ({encoding: 0}),
			asc_CAdvancedOptions: function(options) { this.options = options; },
			loadFileContent: (url, callback) => { completePreview = callback; }
		});
		const text = source(file).replace(/([\w.]+)[ \t]+=/g, '$1 =');
		api._onNeedParams = vm.runInContext('(' + method(text, '_onNeedParams', prefix) + ')', context);
		api._coAuthoringInit();
		api._init();
		const data = {data: {type: 'open', status: 'needparams', data: '/preview'}};
		api.CoAuthoringApi.onDocumentOpen(data);
		completePreview({response: new ArrayBuffer(16)});
		assert.equal(events.shift()[0], 'asc_onAdvancedOptions');

		api.CoAuthoringApi.onDocumentOpen(data);
		scripts[0].onload();
		completePreview({response: new ArrayBuffer(16)});
		completePreview(null);
		assert.deepEqual(events, [openError]);
	});
}

test('terminal SDK failure invalidates pending document options', () => {
	const {api, context, scripts, spyCalls} = fixture();
	const options = context.AscCommon.c_oAscAdvancedOptionsAction;
	const ids = {CSV: 1, TXT: 2, DRM: 3};
	api._init();
	api.advancedOptionsAction = options.Open;
	scripts[0].onload();
	assert.equal(api.advancedOptionsAction, options.None);

	context.c_oAscAdvancedOptionsAction = options;
	context.c_oAscAdvancedOptionsID = ids;
	context.sendCommand = (...args) => spyCalls.push(['sendCommand', ...args]);
	api.asc_getLocaleLCID = () => 1033;
	api.asc_DownloadAs = (...args) => spyCalls.push(['asc_DownloadAs', ...args]);
	api.DocumentRenderer = {
		file: {},
		open: (...args) => spyCalls.push(['DocumentRenderer.open', ...args])
	};
	api._pdfOpenLoadGeneration = api.documentLoadGeneration;
	const optionArg = {
		asc_getPassword: () => 'secret',
		asc_getDelimiter: () => [1],
		asc_getDelimiterChar: () => ',',
		asc_getCodePageOrDefault: () => 65001
	};
	spyCalls.length = 0;

	for (const [file, prefix, optionIds] of [
		['cell/api.js', 'spreadsheet_api.prototype.', [ids.CSV, ids.DRM]],
		['word/api.js', 'asc_docs_api.prototype.', [ids.TXT, ids.DRM]],
		['pdf/api.js', 'PDFEditorApi.prototype.', [ids.DRM]],
		['slide/api.js', 'asc_docs_api.prototype.', [ids.DRM]]
	]) {
		const text = source(file).replace(/([\w.]+)[ \t]+=/g, '$1 =');
		const apply = vm.runInContext('(' + method(text, 'asc_setAdvancedOptions', prefix) + ')', context);
		for (const idOption of optionIds) {
			apply.call(api, idOption, optionArg);
		}
	}
	assert.deepEqual(spyCalls, []);
	assert.equal(api.currentPassword, '');
});

test('terminal SDK teardown releases counters and locks when an end-action listener throws', () => {
	const {api, context, scripts, events} = fixture();
	const {Asc, AscCommon} = context;
	const open = 10, disconnect = 11, wait = 12;
	const block = 1, info = 2, view = 1;
	Object.assign(Asc.c_oAscAsyncActionType, {BlockInteraction: block, Information: info});
	Object.assign(Asc.c_oAscAsyncAction, {Open: open, Disconnect: disconnect});
	Asc.c_oAscRestrictionType.View = view;
	let locks = 0;
	AscCommon.CollaborativeEditing = {Set_GlobalLock: lock => { locks += lock ? 1 : -1; }};
	api.asc_setRestriction = value => { api.restrictions = value; };
	const attempts = [];
	api.sendEvent = (name, ...args) => {
		if (name === 'asc_onEndAction') {
			attempts.push(args[1]);
			throw Error('end-action listener failure');
		}
		if (name === 'asc_onError') events.push([name, ...args]);
	};

	delete api.sync_StartAction;
	delete api.sync_EndAction;
	api._init();
	api.isOpenActionActive = true;
	api.sync_StartAction(block, open);
	api.isDisconnectActionActive = true;
	api.sync_StartAction(info, disconnect, view);
	api.ServerIdWaitAction = [info, wait, view];
	api.sync_StartAction(info, wait, view);
	assert.equal(api.IsLongActionCurrent, 1);
	assert.equal(locks, 2);

	scripts[0].onload();
	assert.deepEqual(attempts, [open, disconnect, wait]);
	assert.deepEqual(events, [openError]);
	assert.equal(api.IsLongActionCurrent, 0);
	assert.equal(api.IsActionRestrictionCurrent, 0);
	assert.equal(api.restrictions, Asc.c_oAscRestrictionType.None);
	assert.equal(locks, 0);
});

test('build.py appends the SDK execution marker only to sdk-all.js and sets it only on completion', () => {
	const buildDir = path.resolve(__dirname, '../../../build');
	const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'sdkjs-build-marker-'));
	try {
		const py = `
import json, os, sys, types
sys.path.insert(0, sys.argv[1])
tmp = sys.argv[2]
import build
ok_src = os.path.join(tmp, 'ok.js')
bad_src = os.path.join(tmp, 'bad.js')
open(ok_src, 'w').write('window.loaded = true;')
open(bad_src, 'w').write('throw new Error("boom");')
build.concat_files([ok_src], os.path.join(tmp, 'marked.js'), '// hdr', iife=True, mark_sdk_execution=True)
build.concat_files([bad_src], os.path.join(tmp, 'throws.js'), '// hdr', iife=True, mark_sdk_execution=True)
build.concat_files([ok_src], os.path.join(tmp, 'unmarked.js'), '// hdr', iife=True, mark_sdk_execution=False)
calls = []
build.get_files = lambda sdk, mobile=False, desktop=False: ([ok_src], [ok_src])
build.concat_files = lambda files, dest, header, defines=None, iife=False, mark_sdk_execution=False: calls.append([os.path.basename(dest), iife, mark_sdk_execution])
build.build_sdk('word', {}, '// hdr', {}, types.SimpleNamespace(mobile=False, desktop=False))
print(json.dumps(calls))
`;
		const out = execFileSync('python3', ['-B', '-c', py, buildDir, tmpDir], {encoding: 'utf8'});
		const calls = JSON.parse(out.trim().split('\n').pop());
		assert.deepEqual(calls, [
			['sdk-all-min.js', false, false],
			['sdk-all.js', true, true]
		]);

		const runBundle = file => {
			const currentScript = {};
			const ctx = vm.createContext({window: {}, document: {currentScript}});
			vm.runInContext(fs.readFileSync(path.join(tmpDir, file), 'utf8'), ctx);
			return currentScript;
		};
		assert.equal(runBundle('marked.js').ascSdkExecutionComplete, true);
		assert.equal(runBundle('unmarked.js').ascSdkExecutionComplete, undefined);
		const failingScript = {};
		assert.throws(
			() => vm.runInContext(fs.readFileSync(path.join(tmpDir, 'throws.js'), 'utf8'), vm.createContext({window: {}, document: {currentScript: failingScript}})),
			/boom/
		);
		assert.equal(failingScript.ascSdkExecutionComplete, undefined);
	} finally {
		fs.rmSync(tmpDir, {recursive: true, force: true});
	}
});
