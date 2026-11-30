'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const types = {Empty: -1, BlockInteraction: 1, Information: 0};
const actions = {Open: 0, RefreshFile: 1};
const restrictions = {View: 1, OnlySignatures: 8};
const noop = () => {};

function setup(refresh = true) {
    const log = [];
    const api = {
        isOpenActionActive: true, isRefreshInProgress: refresh, isPluginQueuePausedForRefresh: refresh,
        ServerIdWaitAction: refresh ? [types.Information, actions.RefreshFile, restrictions.View] : null,
        IsLongActionCurrent: 1, IsActionRestrictionCurrent: Number(refresh), IsActionRestrictionPrev: refresh ? 0 : null,
        restrictions: refresh ? restrictions.View : 0, internalEvents: {}, LongActionCallbacks: [], LongActionCallbacksParams: [],
        macroRecorder: {stop: noop}, onUpdateRestrictions: noop, getRestrictionSettings: noop, checkInputMode: noop,
        DocInfo: {get_Id: () => 'A'}, clearWaitNotIdle: noop,
        documentLoadGeneration: 1,
        CoAuthoringApi: {disconnect: noop}, _coAuthoringInit() { this.connected = true; }, turnOffSpecialModes: noop,
        asc_setDocInfo(info) { this.DocInfo = info; }
    };
    const collab = {locks: Number(refresh), Set_GlobalLock(lock) { this.locks += lock ? 1 : -1; }};
    collab.Clear = noop;
    const globals = {
        window: {}, _callbacks: {}, c_oAscAsyncActionType: types, c_oAscAsyncAction: actions,
        c_oAscError: {Level: {Critical: -1}}, AscCommon: {
            CollaborativeEditing: collab, c_oCloseCode: {}, CDocsCoApi: function() {},
            History: {Clear: noop}, g_oIdCounter: {Clear: noop}, g_oTableId: {Clear: noop}, pptx_content_loader: {}
        }, c_oEditorId: {Spreadsheet: 1},
        Asc: {c_oAscAsyncAction: actions, c_oAscAsyncActionType: types, c_oAscRestrictionType: restrictions}
    };
    function add(file, prefix, names) {
        const text = source(file).replace(/([\w.]+)[ \t]+=/g, '$1 =');
        for (const name of names)
            api[name] = vm.runInNewContext('(' + method(text, name, prefix) + ')', globals);
    }
    add('common/apiBase.js', 'baseEditorsApi.prototype.', ['attachEvent', 'sendInternalEvent', 'asc_refreshFile',
        '_pausePluginQueueForRefresh', '_finishPluginQueuePause', 'endDisconnectAction', 'endServerIdWaitAction',
        'sync_StartAction', 'sync_EndAction', 'asc_setRestriction', 'incrementCounterActionRestriction',
        'decrementCounterActionRestriction', 'incrementCounterLongAction', '_finishPdfEngineLoadFailure',
        '_runAbortScope', 'isLongActionBase', 'decrementCounterLongAction', 'isPluginQueueSuspended',
        'reopenFileWithReconnection', '_abortPendingDocumentLoad', 'endOpenAction', 'endImageLoadAction',
        'endFontLoadAction', 'endOpenSilentMode', 'endApplyChangesAction', '_closeDocumentLoad']);
    add('pdf/api.js', 'PDFEditorApi.prototype.', ['asc_CloseFile']);
    add('word/api.js', 'asc_docs_api.prototype.', ['asc_registerCallback', 'sendEvent', '_getPdfLoadEventCallbacks']);
    const text = source('common/plugins.js');
    const start = text.indexOf('function CPluginData()');
    const plugins = vm.runInNewContext(text.slice(start, text.indexOf('// export', start)) + '\nCPluginsManager;', globals);
    const manager = globals.window.g_asc_plugins = new plugins(api);
    for (const [name, label] of [['asc_onStartAction', 'start'], ['asc_onError', 'error']])
        api.asc_registerCallback(name, (...args) => log.push([label, ...args]));

    function queueResult(type, callback) {
        manager.queueCommands.push({guid: manager.internalGuid, type, loadGeneration: api.documentLoadGeneration});
        manager.internalCallbacks.push(callback);
    }
    const finish = () => api._finishPdfEngineLoadFailure(() => api.documentLoadGeneration === 1, -1202);
    return {log, api, collab, manager, globals, queueResult, finish};
}

for (const refresh of [false, true]) {
    test(refresh ? 'releases terminal action state before notifying the host' : 'ends the initial open before notifying the host', () => {
        const {log, api, collab, manager, queueResult, finish} = setup(refresh);
        const observed = [];
        function fail() { throw Error('observer failed'); }
        api.attachEvent('asc_onEndAction', fail);
        api.asc_registerCallback('asc_onEndAction', fail);
        api.asc_registerCallback('asc_onEndAction', (type, id) => {
            observed.push([api.isOpenActionActive, api.isRefreshInProgress, api.ServerIdWaitAction,
                api.IsLongActionCurrent, api.IsActionRestrictionCurrent, api.IsActionRestrictionPrev, api.restrictions,
                collab.locks, api.isPluginQueuePausedForRefresh, manager.queueCommands.length]);
            log.push(['end', type, id]);
        });
        api.asc_registerCallback('asc_onChangeRestrictions', fail);
        api.asc_registerCallback('asc_onChangeRestrictions', value => log.push(['restriction', value]));
        api.LongActionCallbacks.push(fail, param => log.push(['long', param]));
        api.LongActionCallbacksParams.push(1, 2);
        queueResult(0, value => { log.push(['command', value]); fail(); });
        queueResult(1, value => log.push(['method', value]));
        finish();
        const expected = [['end', types.BlockInteraction, actions.Open]];
        if (refresh) expected.push(['end', types.Information, actions.RefreshFile]);
        assert.deepEqual(log.filter(e => e[0] === 'end'), expected);
        for (const state of observed) assert.deepEqual(state, [false, false, null, 0, 0, null, 0, 0, false, 0]);
        assert.deepEqual(log.filter(e => e[0] === 'restriction'), refresh ? [['restriction', 0]] : []);
        assert.deepEqual(log.filter(e => ['long', 'command', 'method', 'error'].includes(e[0])),
            [['long', 2], ['command', undefined], ['method', false], ['error', -1202, -1]]);
    });
}

for (const phase of ['internal end', 'public end', 'restriction', 'long', 'plugin']) {
    test('refresh from ' + phase + ' balances old actions and preserves the new opening', () => {
        const {log, api, collab, queueResult, finish} = setup();
        let replaced = false;
        function replace() {
            if (replaced) return;
            replaced = true;
            api.asc_refreshFile({get_Id: () => 'B'});
        }
        if (phase === 'internal end') api.attachEvent('asc_onEndAction', replace);
        if (phase === 'public end') api.asc_registerCallback('asc_onEndAction', replace);
        if (phase === 'restriction') api.asc_registerCallback('asc_onChangeRestrictions', replace);
        if (phase === 'long') api.LongActionCallbacks.push(replace);
        queueResult(1, phase === 'plugin' ? replace : () => log.push(['obsolete']));
        queueResult(1, () => log.push(['obsolete']));
        api.asc_registerCallback('asc_onEndAction', (type, id) =>
            log.push(['end', type, id, api.ServerIdWaitAction, api.isPluginQueuePausedForRefresh]));
        finish();
        assert.deepEqual(log, [['end', 1, 0, null, false], ['end', 0, 1, null, false], ['start', 0, 1]]);
        assert.deepEqual(Array.from(api.ServerIdWaitAction), [0, 1, 1]);
        assert.equal(api.isPluginQueuePausedForRefresh, true);
        assert.equal(api.isRefreshInProgress, true);
        assert.equal(api.connected, true);
        assert.equal(api.DocInfo.get_Id(), 'B');
        assert.equal(api.IsActionRestrictionPrev, 0);
        assert.equal(api.IsActionRestrictionCurrent, 1);
        assert.equal(api.restrictions, restrictions.View);
        assert.equal(collab.locks, 1);
    });
}

for (const phase of ['end', 'restriction', 'long', 'plugin']) {
    test('closing from ' + phase + ' discards the rest of the failed opening', () => {
        const {api, log, queueResult, finish} = setup();
        let closed = false;
        function close() {
            if (!closed) {
                closed = true;
                api.asc_CloseFile();
            }
        }
        if (phase === 'end') api.attachEvent('asc_onEndAction', close);
        if (phase === 'restriction') api.asc_registerCallback('asc_onChangeRestrictions', close);
        if (phase === 'long') api.LongActionCallbacks.push(close);
        queueResult(0, phase === 'plugin' ? close : () => log.push(['obsolete']));
        queueResult(1, () => log.push(['obsolete']));
        api.asc_registerCallback('asc_onEndAction', (type, id) => log.push(['end', type, id]));
        finish();
        assert.deepEqual(log, [['end', 1, 0], ['end', 0, 1]]);
        assert.equal(closed, true);
    });
}

test('shared counters and pending long action callbacks survive an unrelated opening failure', () => {
    const {api, collab, log, finish} = setup();
    api.IsLongActionCurrent++;
    api.IsActionRestrictionCurrent++;
    collab.locks++;
    const callback = () => log.push(['unrelated']);
    api.LongActionCallbacks.push(callback);
    finish();
    assert.equal(api.IsLongActionCurrent, 1);
    assert.equal(api.IsActionRestrictionCurrent, 1);
    assert.equal(collab.locks, 1);
    assert.equal(api.restrictions, restrictions.View);
    assert.equal(api.IsActionRestrictionPrev, 0);
    assert.deepEqual(api.LongActionCallbacks, [callback]);
    assert.deepEqual(log, [['error', -1202, -1]]);
});

test('starting a new action from an internal listener drains the public action ends first', () => {
    const {api, log, finish} = setup();
    let opened = false;
    api.attachEvent('asc_onEndAction', () => {
        if (opened) return;
        opened = true;
        api.documentLoadGeneration++;
        api.sync_StartAction(types.BlockInteraction, actions.Open);
    });
    api.asc_registerCallback('asc_onEndAction', (type, id) => log.push(['end', type, id]));
    finish();
    assert.deepEqual(log, [['end', 1, 0], ['end', 0, 1], ['start', 1, 0]]);
    assert.equal(api.IsLongActionCurrent, 1);
});

test('a running plugin command keeps its callback when the waiting commands are removed', () => {
    const {api, manager, queueResult, log, finish} = setup();
    const runningCallback = () => log.push(['running']);
    queueResult(0, runningCallback);
    queueResult(1, value => log.push(['cancelled', value]));
    manager.isCommandRunning = true;
    manager.isSyncDispatching = true;
    const running = manager.queueCommands[0];
    finish();
    assert.deepEqual(Array.from(manager.queueCommands), [running]);
    assert.deepEqual(Array.from(manager.internalCallbacks), [runningCallback]);
    assert.equal(api.isPluginQueuePausedForRefresh, false);
    assert.deepEqual(log, [['cancelled', false], ['error', -1202, -1]]);
});

for (const phase of ['end', 'restriction']) {
    test('stops dispatching an old restriction after a change from ' + phase, () => {
        const {api, log, finish} = setup();
        if (phase === 'end')
            api.asc_registerCallback('asc_onEndAction', () => api.asc_setRestriction(restrictions.View));
        else
            api.asc_registerCallback('asc_onChangeRestrictions', value => {
                if (value === 0) api.asc_setRestriction(restrictions.View);
            });
        api.asc_registerCallback('asc_onChangeRestrictions', value => log.push(['restriction', value, api.restrictions]));
        finish();
        assert.equal(api.restrictions, restrictions.View);
        const observed = log.filter(event => event[0] === 'restriction');
        assert.ok(observed.length > 0);
        assert.ok(observed.every(event => event[1] === restrictions.View && event[2] === restrictions.View));
        assert.deepEqual(log.at(-1), ['error', -1202, -1]);
    });
}

test('a new block in the same document keeps long action callbacks pending', () => {
    const {api, log, finish} = setup(false);
    api.LongActionCallbacks.push(() => log.push(['long', api.IsLongActionCurrent]));
    api.LongActionCallbacksParams.push(null);
    api.asc_registerCallback('asc_onEndAction', () => api.sync_StartAction(types.BlockInteraction, actions.Open));
    finish();
    assert.deepEqual(log, [['start', 1, 0], ['error', -1202, -1]]);
    api.decrementCounterLongAction();
    assert.deepEqual(log.at(-1), ['long', 0]);
});

test('a cleanup exception still reports the critical engine failure', () => {
    const {api, log, finish} = setup();
    api.asc_registerCallback('asc_onEndAction', (type, id) => log.push(['end', type, id]));
    api._finishPluginQueuePause = () => { throw Error('plugin cleanup failed'); };
    finish();
    assert.deepEqual(log, [['end', 1, 0], ['end', 0, 1], ['error', -1202, -1]]);
});

test('returns cancellation to a surviving plugin before the next document starts', () => {
    const {api, manager, log, finish} = setup();
    manager.runnedPluginsMap['external-plugin'] = {frameId: 'plugin-frame'};
    manager.sendMessageToFrame = (frameId, response) => {
        const data = JSON.parse(response.serialize());
        log.push(['reply', frameId, data.type, data.methodReturnData]);
    };
    manager.callMethod('external-plugin', 'GetCurrentWord', []);
    api.asc_registerCallback('asc_onEndAction', () => {
        if (api.documentLoadGeneration === 1) api.asc_refreshFile({get_Id: () => 'B'});
    });
    finish();
    assert.deepEqual(log, [['reply', 'plugin-frame', 'onMethodReturn', false], ['start', 0, 1]]);
    assert.equal(manager.queueCommands.length, 0);
    assert.equal(api.DocInfo.get_Id(), 'B');
});

test('preserves OnlySignatures restriction and delivers asc_onError after a throwing listener', () => {
    const {api, collab, log, finish} = setup();
    api.restrictions = restrictions.OnlySignatures | restrictions.View;
    let restrictionEvents = 0;
    let updateRestrictionsCalls = 0;
    api.onUpdateRestrictions = () => { updateRestrictionsCalls++; };
    api.asc_registerCallback('asc_onChangeRestrictions', () => { restrictionEvents++; });
    api.asc_registerCallback('asc_onError', () => { throw Error('first error listener failed'); });
    api.asc_registerCallback('asc_onError', (code, level) => log.push(['second-error', code, level]));
    finish();
    assert.equal(api.restrictions, restrictions.OnlySignatures | restrictions.View);
    assert.equal(api.IsActionRestrictionCurrent, 0);
    assert.equal(api.IsActionRestrictionPrev, null);
    assert.equal(collab.locks, 0);
    assert.equal(restrictionEvents, 0);
    assert.equal(updateRestrictionsCalls, 0);
    assert.deepEqual(log, [['error', -1202, -1], ['second-error', -1202, -1]]);
});

test('a blocking action started inside a long action callback keeps remaining callbacks queued', () => {
    const {api, log, finish} = setup(false);
    api.LongActionCallbacks.push(
        param => {
            log.push(['first-long', param]);
            api.sync_StartAction(types.BlockInteraction, actions.Open);
        },
        param => log.push(['second-long', param])
    );
    api.LongActionCallbacksParams.push('p1', 'p2');
    finish();
    assert.deepEqual(log, [['first-long', 'p1'], ['start', 1, 0], ['error', -1202, -1]]);
    assert.equal(api.LongActionCallbacks.length, 1);
    assert.deepEqual(api.LongActionCallbacksParams, ['p2']);
    api.decrementCounterLongAction();
    assert.deepEqual(log.at(-1), ['second-long', 'p2']);
});

test('CViewer exhaustion runs real terminal cleanup and respects live refresh or close before dispatch', () => {
    function setupIntegrated() {
        const ctx = setup(true);
        const scripts = [];
        const timers = new Map();
        const head = {
            appendChild(tag) { tag.parentNode = this; scripts.push(tag); },
            removeChild(tag) { tag.parentNode = null; }
        };
        const document = {
            currentScript: null,
            getElementById() { return {}; },
            createElement() { return { setAttribute(k, v) { this[k] = v; } }; },
            getElementsByTagName() { return [head]; }
        };
        const sandbox = Object.assign(ctx.globals, {
            document,
            WebAssembly,
            AscViewer: { baseEngineUrl: 'https://example.test/engine/' },
            AscPDF: { CPDFDoc: function() {}, CGraphicObjects: function() {} },
            AscFormat: { InitClass() {} },
            AscDFH: {},
            setTimeout(fn, delay = 0) {
                const id = Symbol();
                timers.set(id, { fn, delay });
                return id;
            },
            clearTimeout(id) { timers.delete(id); }
        });
        sandbox.AscCommon.AscBrowser = { userAgent: '' };
        sandbox.window = sandbox.self = sandbox;
        sandbox.window.g_asc_plugins = ctx.manager;
        const vmContext = vm.createContext(sandbox);
        vm.runInContext(source('common/errorCodes.js'), vmContext);
        sandbox.Asc.editor = ctx.api;
        vm.runInContext(source('pdf/src/viewer.js'), vmContext);
        sandbox.AscCommon.CViewer.prototype.createComponents = noop;
        ctx.api.WordControl = { m_oDrawingDocument: {} };
        const viewer = new sandbox.AscCommon.CViewer('viewer', ctx.api);
        ctx.api.DocumentRenderer = viewer;
        function tick(delay) {
            const entry = [...timers].find(([, t]) => t.delay === delay);
            assert.ok(entry, 'Missing timer with delay ' + delay);
            timers.delete(entry[0]);
            entry[1].fn();
        }
        return { ...ctx, viewer, scripts, timers, tick };
    }

    // Exhausted retries flow from CViewer through real _finishPdfEngineLoadFailure.
    const exhausted = setupIntegrated();
    exhausted.queueResult(1, value => exhausted.log.push(['plugin', value]));
    exhausted.api.asc_registerCallback('asc_onEndAction', (type, id) => exhausted.log.push(['end', type, id]));
    exhausted.viewer.open('A');
    exhausted.scripts.at(-1).onerror();
    exhausted.tick(500);
    exhausted.scripts.at(-1).onerror();
    exhausted.tick(2000);
    exhausted.scripts.at(-1).onerror();
    assert.deepEqual(exhausted.log, []);
    exhausted.tick(0);
    assert.deepEqual(exhausted.log, [
        ['end', 1, 0], ['end', 0, 1], ['plugin', false], ['error', -1202, -1]
    ]);
    assert.equal(exhausted.api.isOpenActionActive, false);
    assert.equal(exhausted.api.isRefreshInProgress, false);
    assert.equal(exhausted.api.ServerIdWaitAction, null);
    assert.equal(exhausted.api.IsLongActionCurrent, 0);
    assert.equal(exhausted.api.IsActionRestrictionCurrent, 0);
    assert.equal(exhausted.collab.locks, 0);
    assert.equal(exhausted.api.isPluginQueuePausedForRefresh, false);

    // Refresh or close before the deferred timer fires suppresses -1202 via real _getModuleOpenGuard.
    for (const action of ['refresh', 'close']) {
        const suppressed = setupIntegrated();
        suppressed.viewer.open('A');
        suppressed.scripts.at(-1).onerror();
        suppressed.tick(500);
        suppressed.scripts.at(-1).onerror();
        suppressed.tick(2000);
        suppressed.scripts.at(-1).onerror();
        if (action === 'refresh')
            suppressed.api.asc_refreshFile({ get_Id: () => 'B' });
        else
            suppressed.api.asc_CloseFile();
        suppressed.tick(0);
        assert.deepEqual(suppressed.log.filter(e => e[0] === 'error'), []);
    }
});
