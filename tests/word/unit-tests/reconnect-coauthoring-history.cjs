/* Run: node tests/word/unit-tests/reconnect-coauthoring-history.cjs
 * Drives the real auth, collaboration, history, and save handlers.
 * History removal uses the real GetDeleteIndex and RemovePointsByDeleteIndex methods.
 */
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');

const root = path.resolve(__dirname, '../../..');
const transportSource = fs.readFileSync(path.join(root, 'common/docscoapi.js'), 'utf8');
const apiBaseSource = fs.readFileSync(path.join(root, 'common/apiBase.js'), 'utf8');
const collabBaseSource = fs.readFileSync(path.join(root, 'common/CollaborativeEditingBase.js'), 'utf8');
const wordSource = fs.readFileSync(path.join(root, 'word/api.js'), 'utf8');
const wordCollabSource = fs.readFileSync(path.join(root, 'word/Editor/CollaborativeEditing.js'), 'utf8');
const wordDocSource = fs.readFileSync(path.join(root, 'word/Editor/Document.js'), 'utf8');
const historySource = fs.readFileSync(path.join(root, 'word/Editor/History.js'), 'utf8');

function extractFunction(source, signature) {
	const start = source.indexOf(signature);
	assert.ok(start >= 0, 'found ' + signature);
	const fn = source.indexOf('function', start);
	const open = source.indexOf('{', fn);
	let depth = 0;
	for (let i = open; i < source.length; i++) {
		const ch = source[i];
		if (ch === '{') depth++;
		else if (ch === '}') {
			depth--;
			if (depth === 0)
				return source.slice(fn, i + 1);
		}
	}
	assert.fail('unclosed ' + signature);
}

function compile(source, sandbox) {
	return vm.runInContext('(' + source + ')', sandbox);
}

let nextTimerId = 1;
const activeTimers = new Map();
function fakeSetTimeout(fn, delay) {
	const id = nextTimerId++;
	activeTimers.set(id, {fn: fn, delay: delay});
	return id;
}
function fakeClearTimeout(id) {
	activeTimers.delete(id);
}

const transportWindow = {
	AscCommon: {getUserColorById() { return 0; }},
	setTimeout: fakeSetTimeout,
	clearTimeout: fakeClearTimeout
};
const transport = vm.createContext({
	window: transportWindow,
	setTimeout: fakeSetTimeout,
	clearTimeout: fakeClearTimeout
});
vm.runInContext(fs.readFileSync(path.join(root, 'common/docscoapicommon.js'), 'utf8'), transport);
vm.runInContext(transportSource, transport);
const AscCommon = transport.window.AscCommon;

function user(id, view) {
	return {id: id, idOriginal: id, username: id, indexUser: 1, view: !!view};
}

function editors() {
	return [user('A'), user('B')];
}

function loadInner() {
	const wrapper = new AscCommon.CDocsCoApi();
	const inner = wrapper._CoAuthoringApi;
	inner._url = 'http://localhost/doc';
	inner.init = function() {};
	wrapper.onFirstConnect = function() {};
	wrapper.onLicense = function() {};
	wrapper.init({}, 'doc', '', '', 0, 0, {}, '', '', '', null, null);
	return {wrapper: wrapper, inner: inner};
}

function stubAuth(inner) {
	inner._onRefreshToken = function() {};
	inner._onServerVersion = function() {};
	inner._onLicenseChanged = function() {};
	inner._onMessages = function() {};
	inner._onGetLock = function() {};
	inner._applyPrebuffered = function() {};
	inner._onSpellCheckInit = function() {};
	inner._onSetIndexUser = function() {};
	inner._updateAuthChanges = function() {};
	inner._sendPrebuffered = function() {};
	inner.askSaveChanges = function(callback) { callback({saveLock: false}); };
	inner._reSaveChanges = function() {};
	inner._user = {asc_getId() { return 'A'; }};
	inner.socketio = {io: {
		reconnectionAttempts() {}, reconnectionDelay() {}, reconnectionDelayMax() {}
	}};
}

function signalsFrom(wrapper) {
	const signals = [];
	wrapper.onReconnectHistory = function(entered) { signals.push(entered); };
	return signals;
}

function point(count, prefix) {
	const items = [];
	const label = prefix || 'op';
	for (let i = 0; i < count; i++) {
		items.push({index: i, Class: null, Data: label + '-' + i, Binary: null});
	}
	return {Items: items};
}

const getDeleteIndex = extractFunction(historySource, 'CHistory.prototype.GetDeleteIndex = function()');
const removePoints = extractFunction(historySource, 'CHistory.prototype.RemovePointsByDeleteIndex = function()');
const clearHistory = extractFunction(historySource, 'Clear : function()');
const clearRedo = extractFunction(historySource, 'Clear_Redo : function()');

function makeHistory(withFreshPoint) {
	const savedA = point(3, 'savedA');
	const savedB = point(3, 'savedB');
	const fresh = withFreshPoint ? point(1, 'fresh') : null;
	const history = {
		Points: fresh ? [savedA, savedB, fresh] : [savedA, savedB],
		SavedIndex: 1,
		Index: fresh ? 2 : 1,
		RecIndex: fresh ? 2 : 1,
		ForceSave: false,
		CanNotAddChanges: false,
		TurnOffHistory: 0,
		UserSavedIndex: null,
		private_ClearRecalcData() {},
		Update_PointInfoItem() {},
		Reset_SavedIndex() {},
		SaveRedoPoints() {},
		PopRedoPoints() {}
	};
	const histCtx = vm.createContext({});
	history.GetDeleteIndex = compile(getDeleteIndex, histCtx);
	history.RemovePointsByDeleteIndex = compile(removePoints, histCtx);
	history.Clear = compile(clearHistory, histCtx);
	history.Clear_Redo = compile(clearRedo, histCtx);
	history.savedA = savedA;
	history.savedB = savedB;
	history.fresh = fresh;
	return history;
}

const displayModes = {Edit: 0, Simple: 1, Final: 2, Original: 3};

function wordSandbox(history) {
	const ascCommon = {
		getUserColorById() { return 0; },
		History: history,
		CollaborativeEditing: {
			Is_Fast() { return true; },
			m_nUseType: 1,
			End_CollaborationEditing() {},
			Clear() {}
		},
		CCollaborativeChanges: function() {
			this.m_pData = null;
			this.Set_FromUndoRedo = function(cls, data) {
				this.m_pData = String(data);
			};
		},
		c_oAscLockTypes: {kLockTypeNone: 0},
		pptx_content_loader: {ImageMapChecker: {}}
	};
	const sandbox = vm.createContext({
		window: {AscCommon: ascCommon},
		Asc: {c_oAscDisplayModeInReview: displayModes},
		AscCommon: ascCommon,
		c_oAscCollaborativeMarksShowType: {None: -1, All: 0, LastChanges: 1},
		g_oIdCounter: {Clear() {}},
		g_oTableId: {Clear() {}},
		editor: null,
		t: null
	});
	return sandbox;
}

const rememberSig = 'asc_docs_api.prototype._rememberReconnectHistory = function(entered)';
const applySig = 'asc_docs_api.prototype._applyReconnectHistory = function(changes, userId, firstLoad)';
const onReconnectSig = 'this.CoAuthoringApi.onReconnectHistory = function(entered)';
const onSaveSig = 'this.CoAuthoringApi.onSaveChanges            = function(e, userId, bFirstLoad)';
const startCollabSig = 'asc_docs_api.prototype.startCollaborationEditing = function()';
const endCollabSig = 'asc_docs_api.prototype.endCollaborationEditing = function()';
const canSyncSig = 'asc_docs_api.prototype._canSyncCollaborativeChanges = function(isFirstLoad)';
const syncCollabSig = 'asc_docs_api.prototype.sync_CollaborativeChanges = function()';
const setFastSig = 'asc_docs_api.prototype.asc_SetFastCollaborative = function(isOn)';
const closeFileSig = 'asc_docs_api.prototype.asc_CloseFile            = function(keepServerWaitAction)';
const baseOnStartSig = 'this.CoAuthoringApi.onStartCoAuthoring = function (isStartEvent, isWaitAuth)';
const baseOnEndSig = 'this.CoAuthoringApi.onEndCoAuthoring = function (isStartEvent)';
const sendChangesSig = 'CWordCollaborativeEditing.prototype.Send_Changes = function(IsUserSave, AdditionalInfo, IsUpdateInterface, isAfterAskSave)';

function readyApi(sandbox) {
	const api = {
		isViewMode: false,
		canSave: true,
		isDocumentLoadComplete: true,
		asc_isCrypto() { return false; },
		DocInfo: null,
		CoAuthoringApi: {},
		documentLoadGeneration: 4,
		User: {asc_getId() { return 'A'; }},
		CollaborativeMarksShowType: 0,
		_coAuthoringSetChange() {},
		_canSyncCollaborativeChanges() { return false; },
		sync_CollaborativeChanges() {},
		asc_setDrawCollaborationMarks() {},
		_closeDocumentLoad() {},
		turnOffSpecialModes() {},
		sendEvent() {},
		WordControl: {
			m_oLogicDocument: {
				StopRecalculate() {},
				StopSpellCheck() {}
			},
			m_oDrawingDocument: {
				CloseFile() {}
			}
		}
	};
	sandbox.t = api;
	sandbox.editor = api;
	api._rememberReconnectHistory = compile(extractFunction(wordSource, rememberSig), sandbox);
	api._applyReconnectHistory = compile(extractFunction(wordSource, applySig), sandbox);
	api.onSaveChanges = compile(extractFunction(wordSource, onSaveSig), sandbox);
	api.endCollaborationEditing = compile(extractFunction(wordSource, endCollabSig), sandbox);
	api.asc_CloseFile = compile(extractFunction(wordSource, closeFileSig), sandbox);
	return api;
}

function arm(api) {
	api._rememberReconnectHistory(true);
	return api._reconnectHistory;
}

function pend(api, history) {
	api._reconnectHistory = {
		owner: api.CoAuthoringApi,
		history: history,
		savedIndex: history.SavedIndex,
		point: history.SavedIndex === null ? null : history.Points[history.SavedIndex],
		generation: api.documentLoadGeneration
	};
	return api._reconnectHistory;
}

function createWiredSession(options) {
	const opts = options || {};
	const history = makeHistory(!!opts.withFreshPoint);
	const sandbox = wordSandbox(history);
	const loaded = loadInner();
	stubAuth(loaded.inner);
	loaded.inner._isAuth = true;
	loaded.inner.isCloseCoAuthoring = false;
	loaded.inner.isCoAuthoring = false;
	loaded.inner.binaryChanges = false;
	loaded.inner._userId = 'A1';
	loaded.inner.changesIndex = 12;
	loaded.inner._serverChangesSize = 0;
	loaded.inner._saveChangesChunks = [];

	const sent = [];
	loaded.inner._send = function(msg) { sent.push(msg); };

	const coHistoryCalls = [];
	const queuedChanges = [];
	const events = [];
	const reviewPoints = [];

	const coEditing = {
		m_nUseType: 1,
		m_bFast: opts.fast !== false,
		m_bGlobalLock: 0,
		m_aNeedUnlock: [],
		m_aNeedUnlock2: [],
		CoHistory: {
			AddOwnChanges(changes, deleteIndex) {
				coHistoryCalls.push({changes: Array.from(changes), deleteIndex: deleteIndex});
			}
		},
		GetEditorApi() { return api; },
		Refresh_DCChanges() {},
		Release_Locks() {},
		Remove_AllForeignCursors() {},
		RemoveMyCursorFromOthers() {},
		Set_GlobalLock(flag) { this.m_bGlobalLock = flag ? 1 : 0; },
		Clear() { this.m_nUseType = 1; }
	};
	coEditing.Start_CollaborationEditing = compile(extractFunction(collabBaseSource,
		'CCollaborativeEditingBase.prototype.Start_CollaborationEditing = function()'), sandbox);
	coEditing.End_CollaborationEditing = compile(extractFunction(collabBaseSource,
		'CCollaborativeEditingBase.prototype.End_CollaborationEditing = function()'), sandbox);
	coEditing.Set_Fast = compile(extractFunction(collabBaseSource,
		'CCollaborativeEditingBase.prototype.Set_Fast = function(bFast)'), sandbox);
	coEditing.Is_Fast = compile(extractFunction(collabBaseSource,
		'CCollaborativeEditingBase.prototype.Is_Fast = function()'), sandbox);
	coEditing.Is_SingleUser = compile(extractFunction(collabBaseSource,
		'CCollaborativeEditingBase.prototype.Is_SingleUser = function()'), sandbox);
	coEditing.canSendChanges = compile(extractFunction(collabBaseSource,
		'CCollaborativeEditingBase.prototype.canSendChanges = function()'), sandbox);
	coEditing.getCollaborativeEditing = compile(extractFunction(collabBaseSource,
		'CCollaborativeEditingBase.prototype.getCollaborativeEditing = function()'), sandbox);
	coEditing.Send_Changes = compile(extractFunction(wordCollabSource, sendChangesSig), sandbox);
	sandbox.AscCommon.CollaborativeEditing = coEditing;

	function pushReviewPoint() {
		const viewPoint = point(2, 'view');
		viewPoint.Temporary = true;
		history.Points[++history.Index] = viewPoint;
		history.Points.length = history.Index + 1;
		history.RecIndex = history.Index;
		reviewPoints.push(viewPoint);
		return viewPoint;
	}

	const doc = {
		ViewModeInReview: {mode: displayModes.Edit, isFastCollaboration: false},
		CollaborativeEditing: coEditing,
		History: history,
		Api: {macroRecorder: {stop() {}}},
		DrawingDocument: {
			Start_CollaborationEditing() {},
			ClearCachePages() {},
			FirePaint() {}
		},
		sendEvent(name, value) { events.push({name: name, value: value}); },
		UpdateInterface() {},
		Document_UpdateUndoRedoState() {},
		getCompositeInput() { return {checkState() {}}; },
		AcceptAllRevisionChanges() { return pushReviewPoint(); },
		RejectAllRevisionChanges() { return pushReviewPoint(); },
		Document_Undo() {
			if (history.Index >= 0) history.Index--;
		},
		StopRecalculate() {},
		StopSpellCheck() {}
	};
	doc.BeginViewModeInReview = compile(extractFunction(wordDocSource,
		'CDocument.prototype.BeginViewModeInReview = function(nMode)'), sandbox);
	doc.EndViewModeInReview = compile(extractFunction(wordDocSource,
		'CDocument.prototype.EndViewModeInReview = function(nMode)'), sandbox);
	doc.IsViewModeInReview = compile(extractFunction(wordDocSource,
		'CDocument.prototype.IsViewModeInReview = function()'), sandbox);
	doc.IsFastCollaborationBeforeViewModeInReview = compile(extractFunction(wordDocSource,
		'CDocument.prototype.IsFastCollaborationBeforeViewModeInReview = function()'), sandbox);
	doc.SetDisplayModeInReview = compile(extractFunction(wordDocSource,
		'CDocument.prototype.SetDisplayModeInReview = function(nMode, isSendEvent)'), sandbox);
	doc.StartCollaborationEditing = compile(extractFunction(wordDocSource,
		'CDocument.prototype.StartCollaborationEditing = function()'), sandbox);

	const api = readyApi(sandbox);
	api.CoAuthoringApi = loaded.wrapper;
	api.bInit_word_control = true;
	api.canUnlockDocument2 = false;
	api.canSendChanges = function() { return true; };
	api.WordControl = {
		m_oLogicDocument: doc,
		m_oDrawingDocument: {CloseFile() {}}
	};
	api.sendEvent = function(name, value) { events.push({name: name, value: value}); };
	api._coAuthoringSetChange = function(changes, color) {
		queuedChanges.push({changes: changes, color: color});
	};
	api._canSyncCollaborativeChanges = compile(extractFunction(wordSource, canSyncSig), sandbox);
	api.sync_CollaborativeChanges = compile(extractFunction(wordSource, syncCollabSig), sandbox);
	api.startCollaborationEditing = compile(extractFunction(wordSource, startCollabSig), sandbox);
	api.asc_SetFastCollaborative = compile(extractFunction(wordSource, setFastSig), sandbox);

	loaded.wrapper.onStartCoAuthoring = compile(extractFunction(apiBaseSource, baseOnStartSig), sandbox);
	loaded.wrapper.onEndCoAuthoring = compile(extractFunction(apiBaseSource, baseOnEndSig), sandbox);
	loaded.wrapper.onReconnectHistory = compile(extractFunction(wordSource, onReconnectSig), sandbox);
	loaded.wrapper.onSaveChanges = compile(extractFunction(wordSource, onSaveSig), sandbox);

	function sendColleagueChunks(tag) {
		const prefix = tag || 'b';
		loaded.inner._onSaveChanges({
			endSaveChanges: false,
			changes: [{change: JSON.stringify([prefix + '1']), user: 'B1', useridoriginal: 'B', time: 1}]
		});
		return function finish() {
			loaded.inner._onSaveChanges({
				endSaveChanges: true,
				changesIndex: 12,
				syncChangesIndex: 12,
				changes: [{change: JSON.stringify([prefix + '2']), user: 'B1', useridoriginal: 'B', time: 2}]
			});
		};
	}

	return {
		api: api,
		doc: doc,
		history: history,
		coEditing: coEditing,
		wrapper: loaded.wrapper,
		inner: loaded.inner,
		sent: sent,
		coHistoryCalls: coHistoryCalls,
		queuedChanges: queuedChanges,
		events: events,
		reviewPoints: reviewPoints,
		sendColleagueChunks: sendColleagueChunks
	};
}

const tests = [];
function test(name, fn) { tests.push({name: name, fn: fn}); }

test('repeated auth with two editors signals entry into coauthoring', function() {
	const loaded = loadInner();
	const signals = signalsFrom(loaded.wrapper);
	stubAuth(loaded.inner);
	loaded.inner._isAuth = true;
	loaded.inner.isCloseCoAuthoring = false;
	loaded.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.deepEqual(signals, [true]);
});

test('first auth does not signal reconnect', function() {
	const loaded = loadInner();
	const signals = signalsFrom(loaded.wrapper);
	stubAuth(loaded.inner);
	loaded.inner._isAuth = false;
	loaded.inner._onAuth({
		result: 1, participants: editors(), sessionId: 's', indexUser: 0, sessionTimeConnect: 1
	});
	assert.deepEqual(signals, []);
});

test('resave after auth does not signal entry', function() {
	const loaded = loadInner();
	const signals = signalsFrom(loaded.wrapper);
	stubAuth(loaded.inner);
	const resaved = [];
	loaded.inner._reSaveChanges = function(type) { resaved.push(type); };
	loaded.inner._isAuth = true;
	loaded.inner.isCloseCoAuthoring = false;
	loaded.inner.isCoAuthoring = false;
	loaded.inner._isReSaveAfterAuth = true;
	loaded.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.deepEqual(signals, [false]);
	assert.equal(loaded.inner._isReSaveAfterAuth, false);
	assert.deepEqual(resaved, [2]);
});

test('already coauthoring does not signal entry', function() {
	const loaded = loadInner();
	const signals = signalsFrom(loaded.wrapper);
	loaded.inner.isCoAuthoring = true;
	loaded.inner._onAuthParticipantsChanged(editors(), true);
	assert.deepEqual(signals, [false]);
});

test('one editor does not signal entry', function() {
	const loaded = loadInner();
	const signals = signalsFrom(loaded.wrapper);
	loaded.inner._onAuthParticipantsChanged([user('A')], true);
	assert.deepEqual(signals, [false]);
});

test('live connection change does not signal reconnect', function() {
	const loaded = loadInner();
	const signals = signalsFrom(loaded.wrapper);
	let started = 0;
	loaded.inner._state = AscCommon.ConnectionState.Authorized;
	loaded.inner.onConnectionStateChanged = function() {};
	loaded.inner.onParticipantsChanged = function() {};
	loaded.inner.onStartCoAuthoring = function() { started++; };
	loaded.inner._participants = {};
	loaded.inner._onConnectionStateChanged({
		participants: editors(), participantsTimestamp: 1, waitAuth: false
	});
	assert.equal(started, 1);
	assert.deepEqual(signals, []);
});

test('partial save frame does not deliver changes', function() {
	const loaded = loadInner();
	const delivered = [];
	loaded.inner._state = AscCommon.ConnectionState.Authorized;
	loaded.inner.binaryChanges = false;
	loaded.inner._userId = 'A1';
	loaded.inner._serverChangesSize = 0;
	loaded.inner._saveChangesChunks = [];
	loaded.inner.onSaveChanges = function(changes) { delivered.push(changes); };
	loaded.inner.onChangesIndex = function() {};
	loaded.inner.onRecalcLocks = function() {};
	loaded.inner._onSaveChanges({
		endSaveChanges: false,
		changes: [{change: '[1]', user: 'B1', useridoriginal: 'B', time: 1}]
	});
	assert.deepEqual(delivered, []);
});

test('final colleague frame removes the saved prefix and leaves the new point', function() {
	const history = makeHistory(true);
	const sandbox = wordSandbox(history);
	const api = readyApi(sandbox);
	pend(api, history);
	const order = [];
	api._coAuthoringSetChange = function() { order.push('set'); };
	const realApply = api._applyReconnectHistory;
	api._applyReconnectHistory = function(changes, userId, firstLoad) {
		order.push('apply');
		return realApply.call(api, changes, userId, firstLoad);
	};
	api.onSaveChanges([9], 'B', false);
	assert.deepEqual(order, ['apply', 'set']);
	assert.equal(history.Points.length, 1);
	assert.equal(history.Points[0].Items.length, 1);
	assert.equal(history.SavedIndex, null);
	assert.equal(history.GetDeleteIndex(), null);
	assert.equal(api._reconnectHistory, null);
});

test('final frame without a newer point leaves a null delete index', function() {
	const history = makeHistory(false);
	const api = readyApi(wordSandbox(history));
	pend(api, history);
	api.onSaveChanges([9], 'B', false);
	assert.equal(history.Points.length, 0);
	assert.equal(history.SavedIndex, null);
	assert.equal(history.GetDeleteIndex(), null);
	assert.equal(api._reconnectHistory, null);
});

test('second colleague frame does not remove the remaining point', function() {
	const history = makeHistory(true);
	const api = readyApi(wordSandbox(history));
	pend(api, history);
	api.onSaveChanges([9], 'B', false);
	api.onSaveChanges([8], 'B', false);
	assert.equal(history.Points.length, 1);
	assert.equal(history.SavedIndex, null);
});

test('leaving coauthoring drops the pending cleanup', function() {
	const history = makeHistory(true);
	const sandbox = wordSandbox(history);
	const api = readyApi(sandbox);
	let ended = 0;
	sandbox.AscCommon.CollaborativeEditing.End_CollaborationEditing = function() { ended++; };
	const pending = arm(api);
	assert.ok(pending);
	api.endCollaborationEditing();
	assert.equal(api._reconnectHistory, null);
	assert.equal(ended, 1);
	api.onSaveChanges([9], 'B', false);
	assert.equal(history.Points.length, 3);
	assert.equal(history.SavedIndex, 1);
});

test('coauthoring init forwards reconnect to the saved point', function() {
	assert.ok(wordSource.includes(onReconnectSig), 'init forwards reconnect');
	const history = makeHistory(true);
	const sandbox = wordSandbox(history);
	const api = readyApi(sandbox);
	const owner = {};
	api.CoAuthoringApi = owner;
	const forward = compile(extractFunction(wordSource, onReconnectSig), sandbox);
	forward.call({}, true);
	assert.equal(api._reconnectHistory || null, null);
	forward.call(owner, true);
	const armed = api._reconnectHistory;
	assert.ok(armed);
	assert.equal(armed.owner, owner);
	assert.equal(armed.savedIndex, 1);
	assert.equal(armed.point, history.savedB);
	forward.call({}, false);
	forward.call({}, true);
	assert.equal(api._reconnectHistory, armed);
});

test('a ready browser document arms the saved point', function() {
	const history = makeHistory(true);
	const api = readyApi(wordSandbox(history));
	const pending = arm(api);
	assert.ok(pending, 'saved point is armed');
	assert.equal(pending.savedIndex, 1);
	assert.equal(pending.point, history.savedB);
	assert.equal(pending.generation, 4);
	assert.equal(pending.history, history);
	assert.equal(pending.owner, api.CoAuthoringApi);
});

test('non-entry reconnect clears a previously armed wait', function() {
	const history = makeHistory(true);
	const api = readyApi(wordSandbox(history));
	assert.ok(arm(api));
	api._rememberReconnectHistory(false);
	assert.equal(api._reconnectHistory, null);
});

test('null saved index does not arm', function() {
	const history = makeHistory(true);
	history.SavedIndex = null;
	const api = readyApi(wordSandbox(history));
	api._rememberReconnectHistory(true);
	assert.equal(api._reconnectHistory, null);
});

function refusesToArm(prepare) {
	const history = makeHistory(true);
	const sandbox = wordSandbox(history);
	const api = readyApi(sandbox);
	prepare(api, sandbox);
	api._rememberReconnectHistory(true);
	assert.equal(api._reconnectHistory || null, null);
}

test('view mode does not arm', function() {
	refusesToArm(function(api) { api.isViewMode = true; });
});

test('save in flight does not arm', function() {
	refusesToArm(function(api) { api.canSave = false; });
});

test('document still loading does not arm', function() {
	refusesToArm(function(api) { api.isDocumentLoadComplete = false; });
});

test('encryption does not arm', function() {
	refusesToArm(function(api) { api.asc_isCrypto = function() { return true; }; });
});

test('strict mode does not arm', function() {
	refusesToArm(function(api, sandbox) {
		sandbox.AscCommon.CollaborativeEditing.Is_Fast = function() { return false; };
	});
});

test('desktop editor does not arm', function() {
	refusesToArm(function(api, sandbox) { sandbox.window.AscDesktopEditor = {}; });
});

test('offline editor does not arm', function() {
	refusesToArm(function(api) {
		api.DocInfo = {get_OfflineApp() { return true; }};
	});
});

test('pdf editor does not arm', function() {
	refusesToArm(function(api) {
		api.isPdfEditor = function() { return true; };
	});
});

function keepsPrefix(prepare) {
	const history = makeHistory(true);
	const sandbox = wordSandbox(history);
	const api = readyApi(sandbox);
	pend(api, history);
	prepare(api, history, sandbox);
	api.onSaveChanges([9], 'B', false);
	assert.equal(history.Points.length, 3);
	assert.equal(history.SavedIndex, 1);
	assert.equal(api._reconnectHistory, null);
}

test('empty changes do not spend the wait', function() {
	const history = makeHistory(true);
	const api = readyApi(wordSandbox(history));
	pend(api, history);
	api.onSaveChanges([], 'B', false);
	assert.ok(api._reconnectHistory);
	api.onSaveChanges([9], 'B', false);
	assert.equal(history.Points.length, 1);
	assert.equal(history.SavedIndex, null);
	assert.equal(api._reconnectHistory, null);
});

test('first load does not spend the wait', function() {
	const history = makeHistory(true);
	const api = readyApi(wordSandbox(history));
	pend(api, history);
	api.onSaveChanges([9], 'B', true);
	assert.ok(api._reconnectHistory);
	assert.equal(history.Points.length, 3);
	api.onSaveChanges([9], 'B', false);
	assert.equal(history.Points.length, 1);
	assert.equal(history.SavedIndex, null);
	assert.equal(api._reconnectHistory, null);
});

test('own change does not spend the wait', function() {
	const history = makeHistory(true);
	const api = readyApi(wordSandbox(history));
	pend(api, history);
	api.onSaveChanges([9], 'A', false);
	assert.ok(api._reconnectHistory);
	assert.equal(history.Points.length, 3);
	api.onSaveChanges([8], 'B', false);
	assert.equal(history.Points.length, 1);
	assert.equal(api._reconnectHistory, null);
});

test('null saved index does not remove points', function() {
	const history = makeHistory(true);
	const api = readyApi(wordSandbox(history));
	history.SavedIndex = null;
	pend(api, history);
	api.onSaveChanges([9], 'B', false);
	assert.equal(history.Points.length, 3);
	assert.equal(history.SavedIndex, null);
	assert.equal(api._reconnectHistory, null);
});

test('replaced saved point does not remove points', function() {
	keepsPrefix(function(api, history) {
		history.Points[1] = point(3);
	});
});

test('index below the saved point does not remove points', function() {
	keepsPrefix(function(api, history) { history.Index = 0; });
});

test('forcesave does not remove points', function() {
	keepsPrefix(function(api, history) { history.ForceSave = true; });
});

test('load generation change does not remove points', function() {
	keepsPrefix(function(api) { api.documentLoadGeneration = 5; });
});

test('owner change does not remove points', function() {
	keepsPrefix(function(api) { api.CoAuthoringApi = {}; });
});

test('replaced history does not remove points', function() {
	const oldHistory = makeHistory(true);
	const sandbox = wordSandbox(oldHistory);
	const api = readyApi(sandbox);
	pend(api, oldHistory);
	const newHistory = makeHistory(true);
	sandbox.AscCommon.History = newHistory;
	api.onSaveChanges([9], 'B', false);
	assert.equal(oldHistory.Points.length, 3);
	assert.equal(oldHistory.SavedIndex, 1);
	assert.equal(newHistory.Points.length, 3);
	assert.equal(newHistory.SavedIndex, 1);
	assert.equal(api._reconnectHistory, null);
});

test('closing file clears pending reconnect history', function() {
	const history = makeHistory(true);
	const sandbox = wordSandbox(history);
	const api = readyApi(sandbox);
	api._runAbortScope = function(fn) { fn.call(this); };
	assert.ok(arm(api));
	api.asc_CloseFile();
	assert.equal(api._reconnectHistory, null);
});

test('wired fast mode with fresh point sends deleteIndex null after final chunk', function() {
	const session = createWiredSession({withFreshPoint: true, fast: true});
	session.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.equal(session.coEditing.m_nUseType, -1);
	assert.ok(session.api._reconnectHistory);

	const finish = session.sendColleagueChunks('b');
	assert.equal(session.history.Points.length, 3);
	assert.equal(session.history.SavedIndex, 1);
	assert.ok(session.api._reconnectHistory);
	assert.equal(session.queuedChanges.length, 0);

	finish();
	assert.equal(session.history.Points.length, 1);
	assert.equal(session.history.Points[0], session.history.fresh);
	assert.equal(session.history.SavedIndex, null);
	assert.equal(session.api._reconnectHistory, null);
	assert.deepEqual(session.queuedChanges.map(function(entry) { return Array.from(entry.changes); }), [['b1'], ['b2']]);

	assert.equal(session.inner.changesIndex, 12);
	session.coEditing.Send_Changes(false, null, true, false);
	assert.equal(session.sent.length, 1);
	assert.equal(session.sent[0].type, 'saveChanges');
	assert.equal(session.sent[0].deleteIndex, null);
	assert.equal(session.sent[0].isCoAuthoring, true);
	assert.deepEqual(JSON.parse(session.sent[0].changes), ['fresh-0']);
	assert.equal(session.coHistoryCalls.length, 1);
	assert.equal(session.coHistoryCalls[0].deleteIndex, null);
	assert.deepEqual(session.coHistoryCalls[0].changes, ['fresh-0']);
});

test('wired fast mode without fresh point unlocks document instead of saving', function() {
	const session = createWiredSession({withFreshPoint: false, fast: true});
	session.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.equal(session.coEditing.m_nUseType, -1);
	assert.ok(session.api._reconnectHistory);

	const finish = session.sendColleagueChunks('b');
	assert.equal(session.history.Points.length, 2);
	finish();
	assert.equal(session.history.Points.length, 0);
	assert.equal(session.history.SavedIndex, null);
	assert.equal(session.api._reconnectHistory, null);

	session.coEditing.Send_Changes(false, null, true, false);
	assert.equal(session.sent.length, 1);
	assert.equal(session.sent[0].type, 'unLockDocument');
	assert.equal(session.sent[0].deleteIndex, null);
	assert.equal(session.coHistoryCalls.length, 0);
});

test('wired strict mode switch preserves saved points and consumes pending wait', function() {
	const session = createWiredSession({withFreshPoint: false, fast: true});
	session.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.ok(session.api._reconnectHistory);

	session.api.asc_SetFastCollaborative(false);
	assert.equal(session.coEditing.Is_Fast(), false);

	const finish = session.sendColleagueChunks('b');
	assert.equal(session.history.Points.length, 2);
	finish();

	assert.equal(session.history.Points.length, 2);
	assert.equal(session.history.Points[0], session.history.savedA);
	assert.equal(session.history.Points[1], session.history.savedB);
	assert.equal(session.history.SavedIndex, 1);
	assert.deepEqual(session.queuedChanges.map(function(entry) { return Array.from(entry.changes); }), [['b1'], ['b2']]);
	assert.equal(session.api._reconnectHistory, null);
	assert.ok(session.events.some(function(ev) { return ev.name === 'asc_onCollaborativeChanges'; }));

	session.api.asc_SetFastCollaborative(true);
	session.sendColleagueChunks('c')();
	assert.equal(session.history.Points.length, 2);
	assert.equal(session.history.Points[0], session.history.savedA);
	assert.equal(session.history.Points[1], session.history.savedB);
	assert.equal(session.history.SavedIndex, 1);
});

test('wired fast to strict to fast before final chunk removes saved prefix', function() {
	const session = createWiredSession({withFreshPoint: true, fast: true});
	session.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.ok(session.api._reconnectHistory);

	session.api.asc_SetFastCollaborative(false);
	const finish = session.sendColleagueChunks('b');
	assert.equal(session.history.Points.length, 3);
	assert.ok(session.api._reconnectHistory);

	session.api.asc_SetFastCollaborative(true);
	finish();

	assert.equal(session.history.Points.length, 1);
	assert.equal(session.history.Points[0], session.history.fresh);
	assert.equal(session.history.SavedIndex, null);
	assert.equal(session.api._reconnectHistory, null);

	session.coEditing.Send_Changes(false, null, true, false);
	assert.equal(session.sent.length, 1);
	assert.equal(session.sent[0].type, 'saveChanges');
	assert.equal(session.sent[0].deleteIndex, null);
	assert.equal(session.coHistoryCalls.length, 1);
	assert.equal(session.coHistoryCalls[0].deleteIndex, null);
});

test('wired reconnect during review display mode restores fast mode before arming', function() {
	const session = createWiredSession({withFreshPoint: false, fast: true});
	session.doc.SetDisplayModeInReview(displayModes.Final, false);
	assert.equal(session.doc.IsViewModeInReview(), true);
	assert.equal(session.doc.IsFastCollaborationBeforeViewModeInReview(), true);
	assert.equal(session.coEditing.Is_Fast(), false);
	assert.equal(session.history.Points.length, 3);

	session.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.equal(session.doc.IsViewModeInReview(), false);
	assert.equal(session.coEditing.Is_Fast(), true);
	assert.equal(session.history.Points.length, 2);
	assert.ok(session.api._reconnectHistory);

	session.sendColleagueChunks('b')();
	assert.equal(session.history.Points.length, 0);
	assert.equal(session.history.SavedIndex, null);
	assert.equal(session.api._reconnectHistory, null);

	session.coEditing.Send_Changes(false, null, true, false);
	assert.equal(session.sent.length, 1);
	assert.equal(session.sent[0].type, 'unLockDocument');
	assert.equal(session.sent[0].deleteIndex, null);
	assert.equal(session.coHistoryCalls.length, 0);
});

test('wired entering review display mode after fast reconnect removes saved prefix and keeps view point', function() {
	const session = createWiredSession({withFreshPoint: false, fast: true});
	session.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.ok(session.api._reconnectHistory);

	session.doc.SetDisplayModeInReview(displayModes.Final, false);
	const viewPoint = session.reviewPoints[0];
	assert.ok(viewPoint);
	assert.equal(session.coEditing.Is_Fast(), false);
	assert.equal(session.doc.IsViewModeInReview(), true);
	assert.equal(session.doc.IsFastCollaborationBeforeViewModeInReview(), true);
	assert.equal(session.history.Points.length, 3);
	assert.equal(session.history.Points[session.history.Index], viewPoint);

	session.sendColleagueChunks('b')();
	assert.equal(session.history.Points.length, 1);
	assert.equal(session.history.Index, 0);
	assert.equal(session.history.Points[session.history.Index], viewPoint);
	assert.equal(session.history.SavedIndex, null);
	assert.equal(session.api._reconnectHistory, null);
});

test('wired entering review display mode after strict switch preserves saved points', function() {
	const session = createWiredSession({withFreshPoint: false, fast: true});
	session.inner._onAuth({participants: editors(), jwt: 'token'});
	assert.ok(session.api._reconnectHistory);

	session.api.asc_SetFastCollaborative(false);
	session.doc.SetDisplayModeInReview(displayModes.Original, false);
	const viewPoint = session.reviewPoints[0];
	assert.ok(viewPoint);
	assert.equal(session.coEditing.Is_Fast(), false);
	assert.equal(session.doc.IsViewModeInReview(), true);
	assert.equal(session.doc.IsFastCollaborationBeforeViewModeInReview(), false);
	assert.equal(session.history.Points.length, 3);

	session.sendColleagueChunks('b')();
	assert.equal(session.history.Points.length, 3);
	assert.equal(session.history.Points[0], session.history.savedA);
	assert.equal(session.history.Points[1], session.history.savedB);
	assert.equal(session.history.Points[2], viewPoint);
	assert.equal(session.history.SavedIndex, 1);
	assert.equal(session.api._reconnectHistory, null);
});

let failed = 0;
for (const item of tests) {
	try {
		item.fn();
		console.log('ok ' + item.name);
	} catch (error) {
		failed++;
		console.error('not ok ' + item.name);
		console.error(error && error.stack ? error.stack : error);
	}
}
if (failed) {
	console.error(failed + ' failed');
	process.exit(1);
}
console.log(tests.length + ' passed');
