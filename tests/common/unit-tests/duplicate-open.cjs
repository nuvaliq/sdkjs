'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const noop = () => {};
const ids = {Word: 1, Spreadsheet: 2, Presentation: 3, PDF: 4, Visio: 5};
const actions = {Open: 1, RefreshFile: 2, Disconnect: 3};
const actionTypes = {BlockInteraction: 1, Information: 2};
const errors = {No: 0, Unknown: 1, DownloadError: 2, ConvertationOpenError: 3,
    ConvertationOpenFormat: 4, DocumentAndChangeMismatch: 5};
const errorLevels = {Critical: -1, NoCritical: 0};
const optionsAction = {None: 0, Open: 1};
const optionsId = {CSV: 1, DRM: 2};
const baseSource = source('common/apiBase.js');
const editorsCommon = source('common/editorscommon.js');
const nativeOpen = method(editorsCommon.replace('function openFileCommand(', 'openFileCommand = function('),
    'openFileCommand', '');

function editorMethod(file, editorPrefix, name, globals) {
    return vm.runInNewContext('(' + method(source(file).replace(/([\w."])[ \t]+=/g, '$1 ='), name, editorPrefix) + ')', globals);
}

function docInfo(initialId) {
    let id = initialId;
    return {
        get_Id: () => id,
        get_OfflineApp: () => false,
        get_Encrypted: () => false,
        get_DirectUrl: () => undefined,
        clone: () => docInfo(id),
        put_Id: value => { id = value; },
        put_Url: noop, put_Mode: noop, put_CoEditingMode: noop, put_Token: noop
    };
}

function createEditor(editorId = ids.Spreadsheet) {
    const requests = [];
    const events = [];
    const urlMaps = [];
    const authCalls = [];
    const opens = [];
    const commands = [];
    const closeCalls = [];
    let globalLocks = 0;
    const Asc = {
        c_oAscAsyncAction: actions,
        c_oAscAsyncActionType: actionTypes,
        c_oAscError: {ID: errors, Level: errorLevels},
        c_oAscRestrictionType: {None: 0, View: 1, OnlySignatures: 2},
        c_oAscFileType: {UNKNOWN: 0},
        c_oAscMathInputType: {Unicode: 0}
    };
    const AscCommon = {
        c_oEditorId: ids,
        c_oCloseCode: {quiet: 1},
        c_oAscFrameDataType: {GetLoadedImages: 1},
        c_oAscServerError: {ConvertDownload: -81},
        FrameEditorTypes: {OleEditor: 1, ChartEditor: 2},
        c_oAscAdvancedOptionsAction: optionsAction,
        c_oSerFormat: {Signature: 'DOCY'},
        c_oAscEncodingsMap: {},
        c_oAscCodePageUtf8: 65001,
        OpenFileResult: function() {},
        checkStreamSignature: () => true,
        g_oDocumentUrls: {init: map => urlMaps.push(map)},
        translateManager: {init: noop},
        EncryptionWorker: {isNeedCrypt: () => false, asc_setAdvancedOptions: () => false},
        getEditorBySignature: data => data[0],
        checkNativeViewerSignature: data => data[0] === ids.PDF,
        checkOOXMLSignature: () => true,
        Digest: {sha256: () => 'actual hash'},
        Hex: {encode: value => value},
        sendClientLog: noop,
        getClientInfoString: noop,
        mapAscServerErrorToAscError: code => code,
        InitBrowserInputContext: noop,
        CollaborativeEditing: {
            Set_GlobalLock(value) { globalLocks += value ? 1 : -1; },
            GetAllChangesCount: () => 6,
            Clear_CollaborativeMarks: noop,
            Apply_Changes: noop
        },
        CDocsCoApi: function() {
            this.set_url = noop;
            this.init = noop;
            this.disconnect = code => closeCalls.push(code);
            this.get_isAuth = () => false;
            this.auth = (...args) => authCalls.push(args);
            this.rpcCalls = [];
            this.callPRC = (...args) => { this.rpcCalls.push(args); return true; };
        },
        openFileCommand(id, url, _changesUrl, _token, _signature, callback) {
            requests.push({id, url, callback});
        }
    };
    for (const name of ['COpenProgress', 'MacroRecorder', 'CSpellCheckApi', 'CShortcuts',
        'CFormatPainter', 'CEyedropper', 'CInkDrawer', 'CMainEditorFrameManager']) {
        AscCommon[name] = function() {};
    }
    const window = {Asc, AscCommon, location: {}, AscViewer: {}};
    const globals = {Asc, AscCommon, window, performance, document: {getElementById: () => null}};
    vm.runInNewContext(baseSource, globals);
    const Base = AscCommon.baseEditorsApi;
    class Editor extends Base {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { events.push(args); }
        asc_setRestriction(value) { this.restrictions = value; }
        asc_setDocInfo(info) { this.DocInfo = info; this.documentId = info.get_Id(); }
        asc_CloseFile(keepServerWaitAction) {
            this._closeDocumentLoad(keepServerWaitAction);
            this.isDocumentLoadComplete = false;
        }
        asc_checkNeedCallback(name) { return name === 'asc_onRequestRefreshFile' && this.hostRefresh; }
        isDocumentModified() { return Boolean(this.modified); }
        openDocument(file) { opens.push(file); }
    }
    const api = new Editor({}, editorId);
    api.User = {asc_getId: () => 'test'};
    api.asc_setDocInfo(docInfo('first'));
    api.isUseNativeViewer = editorId === ids.PDF;
    if (editorId === ids.PDF)
        api.isPdfEditor = editorMethod('pdf/api.js', 'PDFEditorApi.prototype.', 'isPdfEditor', globals);
    api.documentFormat = 'test';
    api.isLoadFullApi = true;
    api._coAuthoringInit();
    Asc.editor = api;
    const makeFile = () => ({bSerFormat: true, data: Uint8Array.of(editorId), url: '/file/'});
    function finish(index, error = errors.No, result = makeFile()) {
        requests[index].callback(error, result);
        return result;
    }
    const deliver = (options = {}) => api.CoAuthoringApi.onDocumentOpen(reply(options));
    const namedEvents = name => events.filter(event => event[0] === name);
    return {api, Asc, AscCommon, globals, window, requests, events, urlMaps, authCalls, opens, commands,
        closeCalls, finish, deliver, makeFile, namedEvents, getGlobalLocks: () => globalLocks};
}

function reply({type = 'open', status = 'ok', openedAt = 1, data = {'Editor.bin': '/file/Editor.bin'}} = {}) {
    return {data: {type, status, openedAt, data}};
}

function assertFirstMetadata(h, first) {
    assert.equal(h.api.openedAt, first.openedAt);
    assert.deepEqual(h.urlMaps, [first.data]);
}

test('Network open runs a single active download and ignores duplicates during load and after acceptance', () => {
    const h = createEditor();
    const first = reply().data;
    h.deliver(first);
    h.deliver({openedAt: 2, data: {'Editor.bin': '/other.bin'}});
    assert.equal(h.requests.length, 1, 'a duplicate during the first download must not start another request');
    assertFirstMetadata(h, first);

    h.api.isLoadFullApi = false;
    const result = h.finish(0);
    h.deliver({openedAt: 3});
    assert.equal(h.api.openResult, result);
    assert.equal(h.opens.length, 0);
    assert.equal(h.requests.length, 1, 'a parked result still owns the load cycle');
    h.api.isLoadFullApi = true;
    h.api.onEndLoadFile(null);
    assert.deepEqual(h.opens, [result]);
    assert.equal(h.api.isDocumentLoadComplete, false);
    h.deliver({openedAt: 4});
    assert.equal(h.requests.length, 1, 'the accepted phase also covers editor-specific readiness');
    h.api.isDocumentLoadComplete = true;
    h.deliver({openedAt: 5});
    assert.equal(h.requests.length, 1);
    assertFirstMetadata(h, first);
});

test('Mixed open and reopen replies share one load cycle across binary, OOXML, and native paths', () => {
    for (const [fileName, editorId, ooxml] of [
        ['Editor.bin', ids.Word, false],
        ['origin.xlsx', ids.Spreadsheet, true],
        ['origin.pdf', ids.PDF, false]
    ]) {
        for (const type of ['open', 'reopen']) {
            const h = createEditor(editorId);
            h.api.asc_isSupportFeature = feature => feature === 'ooxml' && ooxml;
            h.deliver({type, data: {[fileName]: '/first'}});
            h.deliver({type: type === 'open' ? 'reopen' : 'open', data: {[fileName]: '/second'}});
            assert.deepEqual(h.requests.map(request => request.url), ['/first']);
            h.finish(0);
            assert.equal(h.opens.length, 1);
        }
    }

    const h = createEditor(ids.PDF);
    const firstUrl = '/native.pdf';
    const nativeData = {'origin.pdf': firstUrl};
    const documentUrls = editorsCommon.slice(editorsCommon.indexOf('function DocumentUrls()'),
        editorsCommon.indexOf('var g_oDocumentUrls = new DocumentUrls()'));
    h.AscCommon.g_oDocumentUrls = vm.runInNewContext(documentUrls + '\nnew DocumentUrls();', h.globals);
    let nativeCalls = 0;
    let urlCounts = 0;
    h.window.IS_NATIVE_EDITOR = true;
    h.window.native = {
        setUrlsCount() {
            if (++urlCounts === 1)
                h.deliver({type: 'reopen', data: {'origin.pdf': '/duplicate.pdf'}});
        },
        openFileCommand(url) {
            nativeCalls++;
            assert.equal(url, firstUrl);
            assert.equal(h.AscCommon.g_oDocumentUrls.getUrl('origin.pdf'), firstUrl);
            h.deliver({type: 'reopen', data: {'origin.pdf': '/duplicate.pdf'}});
            return h.makeFile().data;
        }
    };
    h.AscCommon.openFileCommand = vm.runInNewContext('(' + nativeOpen + ')', {
        ...h.globals, OpenFileResult: function() {}, checkStreamSignature: () => false, oZipImages: null
    });
    h.deliver({data: nativeData});
    assert.equal(urlCounts, 1);
    assert.equal(nativeCalls, 1);
    assert.equal(h.opens.length, 1);

    const abortedNative = createEditor(ids.PDF);
    abortedNative.AscCommon.g_oDocumentUrls = vm.runInNewContext(documentUrls + '\nnew DocumentUrls();', abortedNative.globals);
    let abortedNativeOpens = 0;
    abortedNative.window.IS_NATIVE_EDITOR = true;
    abortedNative.window.native = {
        setUrlsCount() {
            if (abortedNative.api.documentId === 'first')
                abortedNative.api.asc_refreshFile(docInfo('second'));
        },
        openFileCommand() {
            abortedNativeOpens++;
            return abortedNative.makeFile().data;
        }
    };
    abortedNative.AscCommon.openFileCommand = vm.runInNewContext('(' + nativeOpen + ')', {
        ...abortedNative.globals, OpenFileResult: function() {}, checkStreamSignature: () => false, oZipImages: null
    });
    abortedNative.deliver({data: nativeData});
    assert.equal(abortedNative.api.documentId, 'second');
    assert.equal(abortedNativeOpens, 0, 'aborting during native URL registration must stop the old open command');
    abortedNative.deliver({data: nativeData});
    assert.equal(abortedNativeOpens, 1);
    assert.equal(abortedNative.opens.length, 1);
});

test('All five editors keep their model and view on a duplicate network open', () => {
    for (const [file, prefix, id] of [
        ['cell/api.js', 'spreadsheet_api', ids.Spreadsheet],
        ['word/api.js', 'asc_docs_api', ids.Word],
        ['slide/api.js', 'asc_docs_api', ids.Presentation],
        ['pdf/api.js', 'PDFEditorApi', ids.PDF],
        ['visio/api.js', 'VisioEditorApi', ids.Visio]
    ]) {
        const h = createEditor(id);
        const {api} = h;
        let openCount = 0;
        api.openDocument = editorMethod(file, prefix + '.prototype.', 'openDocument',
            {...h.globals, AscCommonExcel: {}});
        api.OpenDocumentFromBin = () => { api.model = {open: ++openCount}; };
        api.initDocumentRenderer = () => { api.DocumentRenderer = {open: () => { openCount++; }}; };
        api.WordControl = {initEventsMobile: noop, OnResize: noop};
        api.FontLoader = {LoadDocumentFonts: noop};
        const data = id === ids.PDF ? {'origin.pdf': '/native.pdf'} : undefined;
        h.deliver({data});
        h.deliver({data});
        h.finish(0);
        const model = api.model;
        const renderer = api.DocumentRenderer;
        assert.equal(openCount, 1, file);
        api.isDocumentLoadComplete = true;
        h.deliver({data});
        api.onEndLoadFile(h.makeFile());
        for (let index = 1; index < h.requests.length; index++) {
            h.finish(index);
        }
        assert.equal(h.requests.length, 1, file);
        assert.equal(openCount, 1, file);
        assert.equal(api.model, model, file);
        assert.equal(api.DocumentRenderer, renderer, file);
    }
});

test('Explicit reopen starts a new load cycle and ignores stale replies and downloads', () => {
    const h = createEditor();
    const {api} = h;
    h.deliver();
    const old = api.CoAuthoringApi;
    api.openResult = h.makeFile();
    api.asc_refreshFile(docInfo('second'));
    assert.equal(api.openResult, null);
    old.onDocumentOpen(reply());
    h.finish(0);
    assert.equal(h.requests.length, 1);
    assert.deepEqual(h.opens, []);
    api._ignoreCurrentConnectionLoadEvents = true;
    h.deliver();
    assert.equal(h.requests.length, 1);
    api._ignoreCurrentConnectionLoadEvents = false;
    h.deliver();
    h.finish(1);
    api.CoAuthoringApi.onFirstLoadChangesEnd(1);
    assert.equal(h.getGlobalLocks(), 0);
    api.isDocumentLoadComplete = true;
    api.asc_refreshFile(docInfo('second'));
    h.deliver();
    h.finish(2);
    assert.equal(h.requests[2].id, 'second');
    assert.equal(h.opens.length, 2);
    api.asc_refreshFile(docInfo('second'));
    h.deliver();
    assert.equal(h.requests.length, 3, 'an unfinished same-key refresh still takes the existing loop protection');
    assert.equal(h.namedEvents('asc_onDocumentUpdateVersion').length, 1);
    assert.equal(api.IsLongActionCurrent, 0);
    assert.equal(h.getGlobalLocks(), 0);

    const revision = createEditor();
    revision.deliver();
    revision.finish(0);
    revision.api.isDocumentLoadComplete = true;
    let changesApplied = 0;
    revision.api.VersionHistory = {
        docId: 'revision', currentChangeId: 1, update: () => false,
        applyChanges: () => { changesApplied++; }
    };
    const generation = revision.api.documentLoadGeneration;
    assert.equal(revision.api.asc_showRevision({docId: 'first', currentChangeId: 2}), true);
    assert.equal(changesApplied, 1);
    assert.equal(revision.api.documentLoadGeneration, generation);
    revision.api.VersionHistory.update = () => true;
    assert.equal(revision.api.asc_showRevision({docId: 'revision'}), true);
    revision.deliver();
    assert.equal(revision.requests[1].id, 'revision');

    const viewer = createEditor();
    viewer.api.isViewMode = true;
    viewer.api.isLiveViewer = () => true;
    const attachChangesIndex = editorMethod('cell/api.js', 'this.CoAuthoringApi.', 'onChangesIndex',
        {...viewer.globals, t: viewer.api});
    viewer.api.CoAuthoringApi.onChangesIndex = attachChangesIndex;
    viewer.deliver();
    viewer.finish(0);
    viewer.api.isDocumentLoadComplete = true;
    const viewerConnection = viewer.api.CoAuthoringApi;
    viewerConnection.onChangesIndex(6);
    assert.equal(viewer.api.CoAuthoringApi, viewerConnection);
    viewerConnection.onChangesIndex(5);
    assert.notEqual(viewer.api.CoAuthoringApi, viewerConnection);
    viewer.deliver();
    assert.equal(viewer.requests.length, 2);

    for (const error of [errors.No, errors.DownloadError]) {
        const logging = createEditor();
        const sendClientLog = method(editorsCommon.replace('function sendClientLog(', 'sendClientLog = function('),
            'sendClientLog', '');
        logging.AscCommon.sendClientLog = vm.runInNewContext('(' + sendClientLog + ')', logging.globals);
        logging.api.CoAuthoringApi.sendClientLog = () => {
            logging.api.asc_refreshFile(docInfo('second'));
            logging.api.CoAuthoringApi.sendClientLog = noop;
            logging.deliver();
        };
        logging.deliver();
        logging.finish(0, error);
        assert.deepEqual(logging.opens, []);
        assert.equal(logging.namedEvents('asc_onError').length, 0);
        logging.deliver();
        assert.equal(logging.requests.length, 2);
        logging.finish(1);
        assert.equal(logging.opens.length, 1);
    }
});

test('onEndLoadFile clears openResult before openDocument and guards reentrant error and ready paths', () => {
    for (const ready of [true, false]) {
        const h = createEditor();
        h.api.isDocumentLoadComplete = true;
        h.api.isLoadFullApi = ready;
        h.api.openResult = h.makeFile();
        h.api.onEndLoadFile(h.makeFile());
        assert.equal(h.api.openResult, null);
        assert.deepEqual(h.opens, []);

        const newBytes = h.makeFile().data;
        h.api.asc_openDocumentFromBytes(newBytes);
        if (!ready) {
            assert.equal(h.api.openResult?.isExplicitOpen, true);
            h.api.onEndLoadFile(h.makeFile());
            assert.equal(h.api.openResult?.data, newBytes, 'a stray result must not clear parked explicit bytes');
        }
        h.api.isLoadFullApi = true;
        h.api.onEndLoadFile(null);
        assert.equal(h.opens[0]?.data, newBytes, 'the host may explicitly supply replacement bytes');
        assert.equal(h.opens.length, 1);
        assert.equal(h.api.openResult, null);

        h.api.asc_openDocumentFromBytes(Uint8Array.of(ids.Word));
        assert.equal(h.namedEvents('asc_onError').length, 1);
        assert.equal(h.namedEvents('asc_onError')[0][1], errors.ConvertationOpenFormat);
    }

    const closed = createEditor();
    closed.deliver();
    closed.api.openResult = closed.makeFile();
    closed.api.asc_CloseFile();
    assert.equal(closed.api._networkOpenState, null);
    assert.equal(closed.api.openResult, null);
    for (const reopenFrom of ['openDocument', 'asc_onDocumentPassword']) {
        const h = createEditor();
        const newResult = h.makeFile();
        function reopen() {
            h.api.asc_refreshFile(docInfo('second'));
            h.api.isLoadFullApi = false;
            h.deliver();
            h.finish(1, errors.No, newResult);
        }
        h.api.openDocument = function() {
            assert.equal(this.openResult, null);
            this.onEndLoadFile(null);
            if (reopenFrom === 'openDocument') reopen();
        };
        h.api.sendEvent = function(name, ...args) {
            h.events.push([name, ...args]);
            if (name === reopenFrom) reopen();
        };
        h.deliver();
        h.finish(0);
        assert.equal(h.api.openResult, newResult);
        assert.equal(h.namedEvents('asc_onDocumentPassword').length, reopenFrom === 'openDocument' ? 0 : 1);
    }
    for (const [wrongFormat, expectedError] of [
        [true, errors.ConvertationOpenFormat], [false, errors.DocumentAndChangeMismatch]
    ]) {
        const h = createEditor();
        if (!wrongFormat) h.api.VersionHistory = {documentSha256: 'expected hash'};
        h.api.onEndLoadFile(wrongFormat ? {data: Uint8Array.of(ids.Word)} : h.makeFile());
        assert.equal(h.api.openResult, null);
        h.api.onEndLoadFile(null);
        assert.equal(h.namedEvents('asc_onError').length, 1);
        assert.equal(h.namedEvents('asc_onError')[0][1], expectedError);
    }
    for (const reopenFrom of ['asc_onEndAction', 'plugin']) {
        const h = createEditor();
        h.api.asc_LoadDocument(false);
        h.api.VersionHistory = {documentSha256: 'expected hash'};
        h.api.isPluginQueuePausedForRefresh = true;
        const reopen = () => { h.api.asc_refreshFile(docInfo('second')); };
        const sendEvent = h.api.sendEvent;
        h.api.sendEvent = function(name, ...args) {
            sendEvent.call(this, name, ...args);
            if (name === reopenFrom && args[1] === actions.Open) reopen();
        };
        h.window.g_asc_plugins = {cancelQueuedCommands: () => {
            if (reopenFrom === 'plugin' && h.api.documentId === 'first') reopen();
        }};
        h.api.onEndLoadFile(h.makeFile());
        assert.equal(h.api.documentId, 'second');
        assert.equal(h.api.isPluginQueuePausedForRefresh, true);
        assert.equal(h.namedEvents('asc_onError').length, 0);
    }
});

test('Parameter, password, updateversion, encryption, and reconnect flows stay intact', () => {
    for (const [format, password] of [['csv', false], ['txt', false], ['xlsx', true]]) {
        const h = createEditor();
        const {api} = h;
        const globals = {
            ...h.globals, asc: h.Asc, c_oAscAdvancedOptionsAction: optionsAction, c_oAscAdvancedOptionsID: optionsId,
            sendCommand: (_api, _callback, command) => h.commands.push(command)
        };
        h.Asc.asc_CTextOptions = function(codepage, delimiter, delimiterChar) {
            this.asc_getCodePageOrDefault = () => codepage;
            this.asc_getDelimiter = () => delimiter;
            this.asc_getDelimiterChar = () => delimiterChar;
        };
        api.handlers = {hasTrigger: () => true, trigger: (...args) => h.events.push(args)};
        api.documentFormat = format;
        api.documentOpenOptions = {delimiter: 1};
        api.asc_getLocaleLCID = () => 1033;
        for (const name of ['_onNeedParams', 'asc_setAdvancedOptions']) {
            api[name] = editorMethod('cell/api.js', 'spreadsheet_api.prototype.', name, globals);
        }
        api.asc_LoadDocument(true);
        if (password) {
            for (const value of ['wrong', 'correct']) {
                h.deliver({status: 'needpassword', type: h.commands.length === 0 ? 'open' : 'reopen'});
                api.asc_setAdvancedOptions(optionsId.DRM, {asc_getPassword: () => value});
                assert.equal(h.commands.at(-1).password, value);
            }
            assert.equal(h.namedEvents('asc_onAdvancedOptions').length, 2);
        } else {
            h.deliver({status: 'needparams'});
            assert.equal(h.commands[0].delimiter, 1);
        }
        assert.ok(h.commands.every(command => command.c === 'reopen'));
        assert.equal(h.requests.length, 0);
        h.deliver({type: 'reopen'});
        h.finish(0);
        assert.equal(h.opens.length, 1);
        assert.equal(api.documentLoadGeneration, 0);
    }

    for (const wopi of [false, true]) {
        for (const phase of ['idle', 'confirming', 'downloading', 'accepted', 'ready']) {
            const h = createEditor();
            const {api} = h;
            api.asc_LoadDocument(false);
            if (phase === 'confirming') h.deliver({status: 'updateversion'});
            if (['downloading', 'accepted', 'ready'].includes(phase)) h.deliver();
            if (['accepted', 'ready'].includes(phase)) h.finish(0);
            if (phase === 'ready') api.isDocumentLoadComplete = true;
            const metadata = api.openedAt;
            const urlMapCount = h.urlMaps.length;
            const generation = api.documentLoadGeneration;
            api.documentIsWopi = wopi;
            api.hostRefresh = !wopi;
            const sendEvent = api.sendEvent;
            api.sendEvent = function(name, ...args) {
                sendEvent.call(this, name, ...args);
                if (name === 'asc_onEndAction' && args[1] === actions.Open) {
                    if (phase !== 'ready') {
                        assert.equal(api._ignoreCurrentConnectionLoadEvents, true);
                        assert.ok(api.documentLoadGeneration > generation);
                    }
                    h.deliver({status: 'updateversion', openedAt: 3});
                    h.deliver();
                }
            };
            h.deliver({status: 'updateversion', openedAt: 2});
            h.deliver({status: 'updateversion', openedAt: 4});
            const refreshCount = wopi ? api.CoAuthoringApi.rpcCalls.length : h.namedEvents('asc_onRequestRefreshFile').length;
            assert.equal(refreshCount, 1, phase);
            assert.equal(api.openedAt, metadata);
            assert.equal(h.urlMaps.length, urlMapCount);
            assert.equal(h.requests.length, ['downloading', 'accepted', 'ready'].includes(phase) ? 1 : 0);
            if (phase === 'confirming') h.namedEvents('asc_onDocumentUpdateVersion')[0][1]();
            if (phase === 'downloading') h.finish(0);
            assert.equal(h.opens.length, ['accepted', 'ready'].includes(phase) ? 1 : 0);
        }

        const modifiedReady = createEditor();
        modifiedReady.deliver();
        modifiedReady.finish(0);
        modifiedReady.api.isDocumentLoadComplete = true;
        modifiedReady.api.documentIsWopi = wopi;
        modifiedReady.api.hostRefresh = !wopi;
        modifiedReady.api.modified = true;
        modifiedReady.deliver({status: 'updateversion', openedAt: 2});
        assert.equal(wopi ? modifiedReady.api.CoAuthoringApi.rpcCalls.length : modifiedReady.namedEvents('asc_onRequestRefreshFile').length, 0);

        const busyReady = createEditor();
        busyReady.deliver();
        busyReady.finish(0);
        busyReady.api.isDocumentLoadComplete = true;
        busyReady.api.documentIsWopi = wopi;
        busyReady.api.hostRefresh = !wopi;
        busyReady.api.isRefreshInProgress = true;
        busyReady.deliver({status: 'updateversion', openedAt: 2});
        assert.equal(wopi ? busyReady.api.CoAuthoringApi.rpcCalls.length : busyReady.namedEvents('asc_onRequestRefreshFile').length, 0);
    }

    const view = createEditor();
    view.api.isViewMode = true;
    view.api.hostRefresh = true;
    view.deliver({status: 'updateversion'});
    view.deliver({status: 'updateversion'});
    assert.equal(view.requests.length, 1);
    assert.equal(view.namedEvents('asc_onRequestRefreshFile').length, 0);
    view.finish(0);
    view.deliver({status: 'updateversion'});
    view.api.isDocumentLoadComplete = true;
    view.deliver({status: 'updateversion'});
    assert.equal(view.requests.length, 1);
    assert.equal(view.opens.length, 1);

    for (const [waitAction, incomingOpenedAt, expectedOpenedAt] of [
        [actions.Open, undefined, 3],
        [actions.RefreshFile, 7, 7]
    ]) {
        const h = createEditor();
        h.api.ServerIdWaitComplete = true;
        h.api.ServerIdWaitAction = [actionTypes.Information, waitAction];
        h.api.openedAt = 3;
        const payload = {type: 'open', status: 'updateversion', data: {'Editor.bin': '/confirmed'}};
        if (incomingOpenedAt !== undefined) payload.openedAt = incomingOpenedAt;
        h.api.CoAuthoringApi.onDocumentOpen({data: payload});
        for (const status of ['ok', 'updateversion', 'err', 'needparams', 'needpassword']) h.deliver({status});
        assert.equal(h.requests.length, 0);
        assert.equal(h.urlMaps.length, 0);
        assert.equal(h.namedEvents('asc_onDocumentUpdateVersion').length, 1);
        const confirm = h.namedEvents('asc_onDocumentUpdateVersion')[0][1];
        let reentered = false;
        const originalDisconnect = h.api.asc_coAuthoringDisconnect;
        h.api.asc_coAuthoringDisconnect = function() {
            if (!reentered) {
                reentered = true;
                confirm();
            }
            return originalDisconnect.call(this);
        };
        confirm();
        confirm();
        assert.equal(h.requests.length, 1);
        assert.equal(h.api.openedAt, expectedOpenedAt);
        assert.equal(h.closeCalls.length, 1);
        assert.equal(h.api.ServerIdWaitAction === null, waitAction === actions.RefreshFile);
        h.deliver({status: 'updateversion'});
        h.finish(0);
        h.deliver({status: 'updateversion'});
        h.api.isDocumentLoadComplete = true;
        h.deliver({status: 'updateversion'});
        assert.equal(h.namedEvents('asc_onDocumentUpdateVersion').length, 1);
    }

    for (const scenario of ['downloading', 'accepted-pending', 'accepted-ready', 'ready']) {
        const h = createEditor();
        h.deliver({openedAt: 1, data: {'Editor.bin': '/first'}});
        if (scenario !== 'downloading') h.finish(0);
        if (scenario === 'ready') h.api.isDocumentLoadComplete = true;
        h.deliver({status: 'updateversion', openedAt: 2, data: {'Editor.bin': '/updated'}});
        h.deliver({status: 'updateversion', openedAt: 3, data: {'Editor.bin': '/duplicate'}});
        assert.equal(h.namedEvents('asc_onDocumentUpdateVersion').length, 1, scenario);
        if (scenario === 'downloading') {
            h.finish(0);
            assert.equal(h.opens.length, 0, 'in-flight download must be discarded once updateversion enters confirmation');
        }
        if (scenario === 'accepted-ready') h.api.isDocumentLoadComplete = true;
        h.namedEvents('asc_onDocumentUpdateVersion')[0][1]();
        h.namedEvents('asc_onDocumentUpdateVersion')[0][1]();
        assert.equal(h.closeCalls.length, 1, scenario);
        assert.equal(h.api.ServerIdWaitComplete, true, scenario);
        if (scenario === 'downloading') {
            assert.equal(h.requests.length, 2);
            assert.equal(h.requests[1].url, '/updated');
            h.finish(1);
            assert.equal(h.opens.length, 1);
        } else {
            assert.equal(h.requests.length, 1, 'already accepted document must not redownload on updateversion');
            assert.equal(h.opens.length, 1, scenario);
        }
        h.api.hostRefresh = true;
        h.deliver({status: 'updateversion', openedAt: 4, data: {'Editor.bin': '/after'}});
        assert.equal(h.namedEvents('asc_onDocumentUpdateVersion').length, 1, scenario);
        assert.equal(h.namedEvents('asc_onRequestRefreshFile').length, 0, scenario);
    }

    const reentrantRefresh = createEditor();
    reentrantRefresh.api.hostRefresh = true;
    const origPause = reentrantRefresh.api._pausePluginQueueForRefresh;
    let reenteredRefresh = false;
    reentrantRefresh.api._pausePluginQueueForRefresh = function() {
        origPause.call(this);
        if (!reenteredRefresh) {
            reenteredRefresh = true;
            reentrantRefresh.deliver({status: 'updateversion', openedAt: 2});
        }
    };
    reentrantRefresh.deliver({status: 'updateversion', openedAt: 1});
    assert.equal(reentrantRefresh.namedEvents('asc_onRequestRefreshFile').length, 1);

    const modifiedLegacy = createEditor();
    modifiedLegacy.deliver();
    modifiedLegacy.finish(0);
    modifiedLegacy.api.isDocumentLoadComplete = true;
    modifiedLegacy.api.modified = true;
    modifiedLegacy.deliver({status: 'updateversion'});
    assert.equal(modifiedLegacy.namedEvents('asc_onDocumentUpdateVersion').length, 0);

    for (const replace of ['before confirm', 'during disconnect', 'ending refresh wait', 'ending server wait']) {
        const h = createEditor();
        h.deliver({status: 'updateversion'});
        const reopen = () => h.api.asc_refreshFile(docInfo('second'));
        if (replace === 'before confirm') reopen();
        else if (replace === 'during disconnect') {
            h.api.CoAuthoringApi.disconnect = code => {
                h.closeCalls.push(code);
                if (code === undefined) reopen();
            };
        } else if (replace === 'ending refresh wait') {
            h.api.ServerIdWaitAction = [actionTypes.Information, actions.RefreshFile];
            const sendEvent = h.api.sendEvent;
            h.api.sendEvent = function(name, ...args) {
                sendEvent.call(this, name, ...args);
                if (name === 'asc_onEndAction' && args[1] === actions.RefreshFile) reopen();
            };
        } else {
            const endLoaded = h.api.asyncServerIdEndLoaded;
            h.api.asyncServerIdEndLoaded = function(...args) {
                endLoaded.apply(this, args);
                reopen();
            };
        }
        h.namedEvents('asc_onDocumentUpdateVersion')[0][1]();
        assert.equal(h.api.documentId, 'second');
        assert.equal(h.requests.length, 0);
        assert.equal(h.urlMaps.length, 0);
        assert.equal(h.api.ServerIdWaitComplete, false);
        assert.ok(h.closeCalls.length > 0, replace);
        const expectedCalls = replace === 'during disconnect' || replace === 'ending server wait'
            ? [undefined, h.AscCommon.c_oCloseCode.quiet]
            : [h.AscCommon.c_oCloseCode.quiet];
        assert.deepEqual(h.closeCalls, expectedCalls, replace);
    }

    const crypt = createEditor();
    const seen = [];
    const encryptedReply = reply().data;
    crypt.AscCommon.EncryptionWorker.isNeedCrypt = () => true;
    crypt.api.fCurCallback = input => {
        assert.equal(crypt.api.fCurCallback, null);
        seen.push(input);
    };
    crypt.deliver(encryptedReply);
    assert.deepEqual(seen, [encryptedReply]);
    assert.equal(crypt.requests.length, 0);

    const reconnect = createEditor();
    reconnect.api.isOnLoadLicense = true;
    reconnect.deliver();
    reconnect.finish(0, errors.DownloadError);
    reconnect.api.CoAuthoringApi.onFirstConnect();
    assert.equal(reconnect.authCalls.length, 1);
    assert.equal(reconnect.authCalls[0][0], false);
    assert.equal(reconnect.authCalls[0][1].c, 'open');
    assert.equal(reconnect.authCalls[0][1].id, 'first');
    assert.equal(reconnect.api.isOpenActionActive, false);
    reconnect.deliver();
    reconnect.finish(1);
    reconnect.api.isDocumentLoadComplete = true;
    reconnect.api.CoAuthoringApi.get_isAuth = () => true;
    reconnect.api.CoAuthoringApi.onFirstConnect();
    assert.deepEqual(reconnect.authCalls[1], [false, undefined, 0]);
    reconnect.deliver();
    assert.equal(reconnect.requests.length, 2);
    assert.equal(reconnect.opens.length, 1);
});

test('Parent editors never forward open, reopen, or null payloads to an embedded frame editor', () => {
    for (const id of [ids.Spreadsheet, ids.Word, ids.Presentation]) {
        const parent = createEditor(id);
        const child = createEditor(id);
        const bridged = [];
        parent.api.isOpenedFrameEditor = true;
        parent.api.openedFrameEditorType = id === ids.Spreadsheet ?
            parent.AscCommon.FrameEditorTypes.OleEditor : parent.AscCommon.FrameEditorTypes.ChartEditor;
        const sendEvent = parent.api.sendEvent;
        parent.api.sendEvent = function(name, ...args) {
            sendEvent.call(this, name, ...args);
            if (name === 'asc_sendFromGeneralToOleEditor' || name === 'asc_sendFromGeneralToChartEditor') {
                bridged.push(args[0]);
                child.api.asc_getInformationBetweenFrameAndGeneralEditor(args[0]);
            }
        };
        const parentPayloads = [];
        const childPayloads = [];
        parent.api.fCurCallback = input => parentPayloads.push(input);
        child.api.fCurCallback = input => childPayloads.push(input);
        for (const type of ['open', 'reopen']) {
            for (const status of ['ok', 'err', 'needparams', 'needpassword']) parent.deliver({type, status});
        }
        assert.equal(bridged.length, 0, 'parent lifecycle replies must never reach the child handler');
        parent.api.CoAuthoringApi.onDocumentOpen(null);
        assert.equal(parent.requests.length, 1);
        assert.equal(child.requests.length, 0);
        assert.equal(bridged.length, 0);
        const resource = {data: {type: 'imgurls', status: 'ok'}};
        parent.api.CoAuthoringApi.onDocumentOpen(resource);
        assert.equal(bridged[0].type, parent.AscCommon.c_oAscFrameDataType.GetLoadedImages);
        assert.deepEqual(parentPayloads, [resource.data]);
        assert.deepEqual(childPayloads, [resource.data]);
        assert.equal(parent.api.fCurCallback, null);
    }
});

test('Missing URL and download failures report once, reset to idle for a later retry, and ignore duplicates in flight', () => {
    for (const data of [null, {}, {'Editor.bin': ''}, {'Editor.bin': 1}, 'not a URL map']) {
        const h = createEditor();
        h.deliver({data});
        assert.deepEqual(h.namedEvents('asc_onError'), [['asc_onError', errors.ConvertationOpenError, errorLevels.Critical]]);
        assert.equal(h.requests.length, 0);
        assert.equal(h.urlMaps.length, 0);
        assert.equal(h.api.openedAt, undefined);
        h.deliver();
        assert.equal(h.requests.length, 1);
    }
    const idleErr = createEditor();
    idleErr.deliver({status: 'err', data: '7'});
    assert.deepEqual(idleErr.namedEvents('asc_onError'), [['asc_onError', 7, errorLevels.Critical]]);
    assert.equal(idleErr.requests.length, 0);
    idleErr.deliver();
    assert.equal(idleErr.requests.length, 1);

    for (const phase of ['confirming', 'downloading', 'accepted', 'ready']) {
        const h = createEditor();
        const params = [];
        h.api._onNeedParams = (...args) => params.push(args);
        if (phase === 'ready') h.api.isDocumentLoadComplete = true;
        else h.deliver({status: phase === 'confirming' ? 'updateversion' : 'ok'});
        if (phase === 'accepted') h.finish(0);
        for (const status of ['ok', 'updateversion', 'err', 'needparams', 'needpassword']) h.deliver({status, data: {}});
        assert.equal(h.namedEvents('asc_onError').length, 0, phase);
        assert.equal(params.length, 0, phase);
    }
    for (const error of [errors.DownloadError, errors.Unknown]) {
        const h = createEditor();
        h.deliver();
        h.finish(0, error);
        assert.equal(h.api._networkOpenState, null);
        assert.deepEqual(h.namedEvents('asc_onError'), [['asc_onError', error, errorLevels.Critical]]);
        h.deliver();
        h.finish(0, error);
        h.finish(1);
        h.finish(1);
        assert.equal(h.opens.length, 1);
        assert.equal(h.namedEvents('asc_onError').length, 1);
    }

    for (const signal of ['err', 'missing URL', 'XHR', 'wrong format']) {
        for (const change of ['new generation', 'same generation']) {
            if (change === 'same generation' && signal === 'wrong format') continue;
            const h = createEditor();
            let replace = true;
            h.window.g_asc_plugins = {cancelQueuedCommands() {
                if (!replace) return;
                replace = false;
                if (change === 'new generation') h.api.asc_refreshFile(docInfo('second'));
                h.deliver();
            }};
            if (signal === 'XHR') {
                h.deliver();
                h.finish(0, errors.DownloadError);
            } else if (signal === 'wrong format') {
                h.deliver();
                h.finish(0, errors.No, {data: Uint8Array.of(ids.Word)});
            } else {
                h.deliver({status: signal === 'err' ? 'err' : 'ok', data: signal === 'err' ? '7' : {}});
            }
            assert.equal(h.namedEvents('asc_onError').length, 0, signal + ' / ' + change);
            const nextRequest = h.requests.at(-1);
            assert.ok(nextRequest);
            assert.equal(nextRequest.id, change === 'new generation' ? 'second' : 'first');
            h.finish(h.requests.length - 1);
            assert.equal(h.opens.length, 1);
        }
    }
});
