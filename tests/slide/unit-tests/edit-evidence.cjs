'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method, connection} = require('./source-harness.cjs');

const editor = {id: 'test1', idOriginal: 'test', indexUser: 1, username: 'Test', view: false, isLiveViewer: false};
const other = {id: 'test2', idOriginal: 'test', indexUser: 2, username: 'Test', view: false, isLiveViewer: false};
const viewer = {...other, view: true};
const accepted = 1796712300000;
const known = {editorKey: 'test-document', state: 'known', acceptedAtMs: accepted};
const unknown = {editorKey: 'test-document', state: 'unknown'};
const sessionToken = key => 'header.' + Buffer.from(JSON.stringify({document: {key}})).toString('base64url') + '.signature';

function openRoom({history = 0, key = 'test-document', participants = [editor], jwt = sessionToken(key)} = {}) {
    const {wrapper, init, messages, timers} = connection();
    const received = [];
    let unSaveLocks = 0;
    wrapper.onEditEvidence = evidence => received.push({...evidence});
    wrapper.onUnSaveLock = () => { unSaveLocks++; };
    wrapper.set_url(null);
    init(null, 'open', 2, wrapper, key, 'edit');
    return {...authorizeRoom(wrapper, key, participants, jwt, history), received, messages, timers, unlockCount: () => unSaveLocks};
}

function authorizeRoom(wrapper, key, participants = [editor], jwt = sessionToken(key), history = 0) {
    const api = wrapper._CoAuthoringApi;
    const socket = api.socketio;
    function receive(data) { socket.receive('message', data); }
    function auth(list = [editor], token) {
        receive({type: 'auth', result: 1, sessionId: 'session', indexUser: 1, participants: list, jwt: token});
    }
    socket.receive('connect');
    if (history) receive({type: 'authChanges', changes: Array.from({length: history}, () => ({
        user: other.id, useridoriginal: other.idOriginal, change: JSON.stringify('history'), time: accepted - 1000
    }))});
    auth(participants, jwt);
    function save(changes = ['change'], deleteIndex = -1) {
        wrapper.saveChanges(changes, deleteIndex, null, false, false);
    }
    function ack(syncChangesIndex, time = accepted, index = -1) {
        receive({type: 'unSaveLock', index, time, syncChangesIndex});
    }
    function connectState(list, timestamp) {
        receive({type: 'connectState', participants: list, participantsTimestamp: timestamp});
    }
    return {api, wrapper, socket, auth, save, ack, receive, connectState};
}

const eventName = 'asc_onB24EditEvidence';
const noop = () => {};
const baseSource = source('common/apiBase.js').replace(/([\w.]+)[ \t]+=/g, '$1 =');
const wordSource = source('word/api.js').replace(/([\w.]+)[ \t]+=/g, '$1 =');

function docInfo(key) {
    return {
        get_Id: () => key,
        get_Url: () => 'https://example.test/document',
        get_UserId: () => 'test',
        get_UserName: () => 'Test',
        get_FirstName: () => 'Test',
        get_LastName: () => '',
        get_Title: () => 'Document',
        get_Format: () => 'docx',
        get_CallbackUrl: () => null,
        get_Shardkey: () => null,
        get_Wopi: () => null,
        get_Mode: () => 'edit',
        get_Permissions: () => ({edit: true}),
        get_Lang: () => 'en',
        get_Token: () => null,
        get_Encrypted: () => false,
        get_EncryptedInfo: () => null,
        get_IsWebOpening: () => false,
        get_IsAnonymousUser: () => false,
        get_OfflineApp: () => false,
        asc_getCoEditingMode: () => undefined,
        asc_getOptions: () => null,
        asc_getPermissions: () => ({edit: true})
    };
}

function openEditorRoom(onEvidence = noop) {
    const {wrapper, globals, messages, timers} = connection();
    const received = [];
    Object.assign(globals.Asc, {
        c_oAscAsyncAction: {RefreshFile: 1},
        c_oAscAsyncActionType: {Information: 1},
        c_oAscRestrictionType: {View: 1}
    });
    globals.c_oCloseCode = globals.AscCommon.c_oCloseCode;
    globals.AscCommon.g_oIdCounter = {Set_UserId: noop};
    globals.AscCommon.asc_CAscEditorPermissions = class { setLicenseType() {} };
    const api = {
        CoAuthoringApi: wrapper,
        editorId: 2,
        isDocumentLoadComplete: true,
        frameManager: {isFrameEditor: () => false},
        onEndLoadDocInfo: noop,
        initCollaborativeEditing: noop,
        _coAuthoringInitEnd: noop,
        _getOpenCmd: noop,
        _onEndPermissions: noop,
        _coSpellCheckInit: noop,
        isActionWithRestriction: () => true,
        asyncServerIdEndLoaded: noop,
        _pausePluginQueueForRefresh: noop,
        endDisconnectAction: noop,
        endOpenAction: noop,
        _abortPendingDocumentLoad: noop,
        sync_StartAction: noop,
        _runAbortScope(action) { action.call(this); },
        asc_CloseFile() { this.isDocumentLoadComplete = false; },
        sendInternalEvent: noop,
        sendEvent: vm.runInNewContext('(' + method(wordSource, 'sendEvent') + ')', {
            _callbacks: {[eventName]: [evidence => { received.push({...evidence}); onEvidence(evidence); }]}
        })
    };
    for (const name of ['asc_setDocInfo', '_coAuthoringInit', 'asc_refreshFile', 'reopenFileWithReconnection']) {
        api[name] = vm.runInNewContext('(' + method(baseSource, name, 'baseEditorsApi.prototype.') + ')', globals);
    }
    api.asc_setDocInfo(docInfo('test-document'));
    api._coAuthoringInit();
    return {api, received, messages, timers, ConnectionState: globals.AscCommon.ConnectionState,
        room: authorizeRoom(wrapper, 'test-document')};
}

test('a nonempty matched append publishes the DS timestamp and keeps the native unlock callback', () => {
    const h = openRoom({history: 2, participants: [editor, viewer]});
    h.save(['first', 'second'], 0);
    assert.equal(h.messages.at(-1).deleteIndex, 2);
    assert.deepEqual(h.received, []);
    h.ack(4);
    h.ack(4, accepted + 1000);
    assert.deepEqual(h.received, [known]);
    assert.equal(h.unlockCount(), 2);
    assert.equal(h.api.changesIndex, 2);
    assert.equal(h.api.syncChangesIndex, 4);
});

test('only a contiguous multipart send can publish the final portion timestamp', () => {
    const h = openRoom({history: 2});
    h.api.websocketMaxPayloadSize = 1;
    h.save(['first', 'second']);
    assert.equal(h.messages.at(-1).endSaveChanges, false);
    h.receive({type: 'savePartChanges', changesIndex: 2, syncChangesIndex: 3});
    assert.equal(h.messages.at(-1).endSaveChanges, true);
    assert.deepEqual(h.received, []);
    h.ack(4);
    assert.deepEqual(h.received, [known]);
    const wrong = openRoom({history: 2});
    wrong.api.websocketMaxPayloadSize = 1;
    wrong.save(['first', 'second']);
    wrong.receive({type: 'savePartChanges', changesIndex: 2, syncChangesIndex: 4});
    wrong.ack(5);
    assert.equal(wrong.received.some(evidence => evidence.state === 'known'), false);
});

test('a missing, stale or malformed ACK cannot stamp a later transaction', () => {
    for (const [label, end, time] of [
        ['old cursor', 1, accepted], ['missing cursor', undefined, accepted],
        ['empty unlock', -1, -1], ['missing time', 2, undefined], ['string time', 2, String(accepted)],
        ['zero time', 2, 0], ['fractional time', 2, 1.5], ['negative time', 2, -1]
    ]) {
        const h = openRoom();
        h.save();
        h.ack(1);
        h.save();
        h.receive({type: 'unSaveLock', index: 2, syncChangesIndex: end, time});
        h.ack(2, accepted + 1000);
        assert.deepEqual(h.received, [known, unknown], label);
    }
});

test('empty saves and unsolicited unlocks never produce positive evidence', () => {
    const h = openRoom();
    h.ack(0);
    h.save([]);
    h.ack(0);
    assert.deepEqual(h.received, []);
    h.save();
    h.ack(1);
    h.save([]);
    h.ack(1, accepted + 1000);
    h.ack(-1, -1);
    assert.deepEqual(h.received, [known]);
});

test('a retransmission and its late ACK cannot create evidence', () => {
    const h = openRoom();
    h.save();
    h.ack(1);
    h.save();
    h.timers.get(h.api.saveCallbackErrorTimeOutId)();
    assert.equal(h.messages.at(-1).reSave, 1);
    h.ack(2, accepted + 1000);
    assert.deepEqual(h.received, [known, unknown]);
});

test('crossing the confirmed boundary resets before save or unlock can mutate the journal', () => {
    for (const command of ['saveChanges', 'unLockDocument']) {
        const h = openRoom({history: 3});
        h.save();
        h.ack(4, accepted, 3);
        h.wrapper.unLockDocument(false, false, 1, false); // At the exclusive boundary.
        assert.deepEqual(h.received, [known]);
        const send = h.api.socketio.emit;
        h.api.socketio.emit = function(name, data) {
            if (data.type === command) assert.deepEqual(h.received, [known, unknown]);
            send.call(this, name, data);
        };
        if (command === 'saveChanges') h.save(['replacement'], 0);
        else h.wrapper.unLockDocument(false, false, 0, false);
        assert.equal(h.messages.at(-1).deleteIndex, 3);
        h.ack(command === 'saveChanges' ? 4 : -1, accepted + 1000);
        assert.deepEqual(h.received, [known, unknown], command);
    }
});

test('truncating save uses the retained prefix as the start when the new end is unambiguous', () => {
    const h = openRoom({history: 3});
    h.save();
    h.ack(4, accepted, 3);
    h.save(['replacement', 'additional'], 0);
    h.ack(5, accepted + 1000);
    assert.deepEqual(h.received, [known, unknown, {...known, acceptedAtMs: accepted + 1000}]);
});

test('a truncating command also invalidates evidence frozen by transport loss', () => {
    for (const command of ['saveChanges', 'unLockDocument']) {
        const h = openRoom({history: 3});
        h.save();
        h.ack(4, accepted, 3);
        h.socket.receive('disconnect', 'transport close');
        assert.deepEqual(h.received, [known]);
        if (command === 'saveChanges') h.save(['replacement'], 0);
        else h.wrapper.unLockDocument(false, false, 0, false);
        assert.deepEqual(h.received, [known, unknown], command);
    }
});

test('transport loss keeps confirmed evidence and removes pending evidence before an actual reauthorization', () => {
    const h = openRoom();
    h.save();
    h.ack(1);
    h.save();
    h.socket.receive('disconnect', 'transport close');
    h.socket.receive('connect');
    assert.deepEqual(h.received, [known]);
    h.wrapper.onLicenseChanged = () => assert.deepEqual(h.received, [known, unknown]);
    h.auth();
    h.ack(2, accepted + 1000);
    assert.deepEqual(h.received, [known, unknown]);
});

test('another editor, a remote portion, or unordered participant information drops evidence', () => {
    const signals = [
        h => h.connectState([editor, other], accepted),
        h => h.connectState([editor], accepted - 1000),
        h => h.receive({type: 'saveChanges', endSaveChanges: false, changesIndex: 2, syncChangesIndex: 2,
            changes: [{change: JSON.stringify('remote'), user: other.id, useridoriginal: other.idOriginal, time: accepted}]})
    ];
    for (const signal of signals) {
        const h = openRoom();
        h.connectState([editor], accepted);
        h.save();
        h.ack(1);
        h.save();
        signal(h);
        h.ack(2, accepted + 1000);
        assert.deepEqual(h.received, [known, unknown]);
    }
});

test('a writer joining and waiting for authorization invalidates evidence before the native callbacks', () => {
    const h = openRoom();
    h.save();
    h.ack(1);
    h.wrapper.onConnectionStateChanged = () => assert.deepEqual(h.received, [known, unknown]);
    h.receive({type: 'connectState', waitAuth: true, participants: [editor, viewer], participantsTimestamp: accepted});
    assert.deepEqual(h.received, [known, unknown]);
});

test('rolling over a room while a deferred lock is sent cannot publish the preceding save', () => {
    const h = openRoom();
    h.save();
    h.wrapper.askLock([{guid: 'deferred'}], () => {});
    const send = h.socket.emit;
    h.socket.emit = function(name, data) {
        if (data.type === 'getLock') h.connectState([editor, other], accepted);
        send.call(this, name, data);
    };
    h.ack(1);
    assert.deepEqual(h.received, []);
});

test('authorization must identify this connection as the only writer', () => {
    for (const participants of [[], [other], [editor, other], [editor, {...viewer, view: undefined}], [other, viewer]]) {
        const h = openRoom({participants});
        h.save();
        h.ack(1);
        assert.deepEqual(h.received, []);
    }
});

test('changing or losing the room key invalidates the captured key and prevents old socket evidence', () => {
    for (const nextKey of ['next-document', null, '']) {
        const h = openRoom();
        h.save();
        h.ack(1);
        h.save();
        h.wrapper.setDocId(nextKey);
        assert.deepEqual(h.received, [known, unknown]);
        h.ack(2, accepted + 1000);
        h.save();
        h.ack(3, accepted + 2000);
        assert.deepEqual(h.received, [known, unknown]);
    }
    for (const key of [null, '', 123]) {
        const h = openRoom({key});
        h.save();
        h.ack(1);
        assert.deepEqual(h.received, []);
    }
});

test('the server session key must agree with the document model before evidence can be published', () => {
    for (const jwt of [null, 'malformed', sessionToken('other-room')]) {
        const h = openRoom({jwt});
        h.save();
        h.ack(1);
        assert.deepEqual(h.received, []);
    }
    const h = openRoom();
    h.save();
    h.ack(1);
    h.receive({type: 'refreshToken', messages: sessionToken('other-room')});
    assert.deepEqual(h.received, [known, unknown]);
});

test('version change invalidates the room before the native callback', () => {
    const h = openRoom();
    h.save();
    h.ack(1);
    h.wrapper.onMiscEvent = () => assert.deepEqual(h.received, [known, unknown]);
    h.receive({type: 'updateVersion', success: true});
    assert.deepEqual(h.received, [known, unknown]);
});

test('the editor reports evidence from the current coauthoring connection with the original key', () => {
    const initialize = vm.runInNewContext('(' + method(baseSource, '_coAuthoringInit', 'baseEditorsApi.prototype.') + ')', {
        window: {}, AscCommon: {}
    });
    const previous = {init() {}, set_url() {}};
    const events = [];
    const api = {
        CoAuthoringApi: previous,
        User: {asc_getId: () => 'test'},
        documentId: 'next-document',
        initCollaborativeEditing() {},
        _coAuthoringInitEnd() {},
        _getOpenCmd() {},
        sendEvent(name, value) { events.push([name, value]); }
    };
    initialize.call(api);
    assert.equal(typeof previous.onEditEvidence, 'function');
    previous.onEditEvidence(known);
    previous.onEditEvidence(unknown);
    assert.deepEqual(events, [['asc_onB24EditEvidence', unknown]]);
    api.documentId = 'test-document';
    previous.onEditEvidence(known);
    api.CoAuthoringApi = {};
    previous.onEditEvidence(unknown);
    assert.deepEqual(events, [['asc_onB24EditEvidence', unknown], ['asc_onB24EditEvidence', known]]);
});

test('refresh to a different room keeps the previous evidence and reports the first new ACK', () => {
    const {api, room, received, ConnectionState} = openEditorRoom();
    room.save();
    room.ack(1);
    room.save();
    room.socket.receive('disconnect', 'transport close');
    assert.deepEqual(received, [known]);

    const disconnect = room.socket.disconnect;
    room.socket.disconnect = function() {
        room.receive({type: 'waitAuth'});
        disconnect.call(this);
    };
    api.asc_refreshFile(docInfo('next-document'));
    assert.notEqual(api.CoAuthoringApi, room.wrapper);
    assert.equal(room.wrapper.get_state(), ConnectionState.ClosedAll);
    assert.deepEqual(received, [known]);

    room.ack(2, accepted + 1000);
    room.receive({type: 'waitAuth'});
    assert.deepEqual(received, [known]);

    const next = authorizeRoom(api.CoAuthoringApi, 'next-document');
    next.save();
    next.ack(1, accepted + 2000);
    assert.deepEqual(received, [known, {editorKey: 'next-document', state: 'known', acceptedAtMs: accepted + 2000}]);
});

test('refresh delivers a genuine revocation before the previous connection retires', () => {
    const {api, room, received} = openEditorRoom();
    room.save();
    room.ack(1);

    api.frameManager.isFrameEditor = () => {
        assert.equal(api.documentId, 'next-document');
        assert.deepEqual(received, [known]);
        room.receive({type: 'waitAuth'});
        assert.deepEqual(received, [known, unknown]);
        return false;
    };
    api.asc_refreshFile(docInfo('next-document'));
    assert.deepEqual(received, [known, unknown]);
});

test('refresh to the same or an invalid room key revokes the previous evidence', () => {
    for (const nextKey of ['test-document', '', null, 123]) {
        const {api, room, received} = openEditorRoom();
        room.save();
        room.ack(1);
        api.asc_refreshFile(docInfo(nextKey));
        assert.deepEqual(received, [known, unknown], String(nextKey));
    }
});

test('reopen outside refresh revokes the evidence even for a different room', () => {
    const {api, room, received} = openEditorRoom();
    room.save();
    room.ack(1);
    api.reopenFileWithReconnection(docInfo('next-document'));
    assert.deepEqual(received, [known, unknown]);
});

test('a throwing evidence subscriber cannot interrupt the native save ACK', () => {
    const {room, received, timers} = openEditorRoom(() => { throw new Error('Subscriber failed'); });
    let unlocks = 0;
    room.wrapper.onUnSaveLock = () => { unlocks++; };
    room.save();
    const retry = room.api.saveCallbackErrorTimeOutId;
    assert.equal(timers.has(retry), true);

    assert.doesNotThrow(() => room.ack(1));
    assert.deepEqual(received, [known]);
    assert.equal(unlocks, 1);
    assert.equal(timers.has(retry), false);
    assert.equal(room.api.syncChangesIndex, 1);
});

for (const command of ['saveChanges', 'unLockDocument']) {
    test(`a throwing revocation subscriber cannot block a truncating ${command}`, () => {
        const {room, received, messages} = openEditorRoom(evidence => {
            if (evidence.state === 'unknown') throw new Error('Subscriber failed');
        });
        room.save();
        room.ack(1);

        assert.doesNotThrow(() => {
            if (command === 'saveChanges') room.save(['replacement'], 0);
            else room.wrapper.unLockDocument(false, false, 0, false);
        }, command);
        assert.deepEqual(received, [known, unknown]);
        assert.equal(messages.at(-1).type, command);
        assert.equal(messages.at(-1).deleteIndex, 0);
    });
}
