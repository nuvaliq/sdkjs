'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const ROOT = path.resolve(__dirname, '../../..');
const REAL_DRAWINGS_BIN = fs.readFileSync(path.join(ROOT, 'common/SmartArts/SmartArtDrawing/SmartArtDrawings.bin'));
const REAL_ACCENTED_DATA_BIN = fs.readFileSync(path.join(ROOT, 'common/SmartArts/SmartArtData/Accented_Picture.bin'));
const REAL_ACCENT_PROCESS_DATA_BIN = fs.readFileSync(path.join(ROOT, 'common/SmartArts/SmartArtData/Accent_Process.bin'));

const noop = () => {};

function flushMicrotasks(turns = 12) {
    let p = Promise.resolve();
    for (let i = 0; i < turns; i++) {
        p = p.then(() => {});
    }
    return p;
}

async function assertRejectsSoon(promise, message) {
    const state = await Promise.race([
        Promise.resolve(promise).then(() => 'resolved', () => 'rejected'),
        flushMicrotasks(20).then(() => 'pending')
    ]);
    assert.equal(state, 'rejected', (message ? message + ': ' : '') + 'expected Promise to reject, got ' + state);
}

async function assertResolvesSoon(promise, message) {
    const state = await Promise.race([
        Promise.resolve(promise).then(() => 'resolved', () => 'rejected'),
        flushMicrotasks(20).then(() => 'pending')
    ]);
    assert.equal(state, 'resolved', (message ? message + ': ' : '') + 'expected Promise to resolve, got ' + state);
}

function toArrayBuffer(bytes) {
    const ab = new ArrayBuffer(bytes.length);
    new Uint8Array(ab).set(bytes);
    return ab;
}

function extractSmartArtTypes() {
    const defines = source('common/commonDefines.js');
    const start = defines.indexOf('var c_oAscSmartArtTypes = {');
    const end = defines.indexOf('};', start) + 2;
    return vm.runInNewContext(defines.slice(start, end) + '\nc_oAscSmartArtTypes;', {});
}

function extractFileStreamSource() {
    const ser = source('common/SerializeCommonWordExcel.js');
    const start = ser.indexOf('function FileStream(data, size)');
    let depth = 0;
    let inFunc = false;
    let quote = '';
    let comment = '';
    for (let i = start; i < ser.length; i++) {
        const c = ser[i];
        const n = ser[i + 1];
        if (comment === '//') { if (c === '\n') comment = ''; continue; }
        if (comment === '/*') { if (c === '*' && n === '/') { comment = ''; i++; } continue; }
        if (quote) { if (c === '\\') i++; else if (c === quote) quote = ''; continue; }
        if (c === '/' && (n === '/' || n === '*')) { comment = c + n; i++; continue; }
        if (c === '"' || c === "'") { quote = c; continue; }
        if (c === '{') { depth++; inFunc = true; }
        else if (c === '}' && inFunc && --depth === 0) {
            return ser.slice(start, i + 1);
        }
    }
    throw new Error('Failed to extract FileStream');
}

function extractFunction(fileText, signature) {
    const start = fileText.indexOf(signature);
    if (start < 0) throw new Error('Missing function: ' + signature);
    const open = fileText.indexOf('{', start);
    let depth = 0;
    let quote = '';
    let comment = '';
    for (let i = open; i < fileText.length; i++) {
        const c = fileText[i];
        const n = fileText[i + 1];
        if (comment === '//') { if (c === '\n') comment = ''; continue; }
        if (comment === '/*') { if (c === '*' && n === '/') { comment = ''; i++; } continue; }
        if (quote) { if (c === '\\') i++; else if (c === quote) quote = ''; continue; }
        if (c === '/' && (n === '/' || n === '*')) { comment = c + n; i++; continue; }
        if (c === '"' || c === "'") { quote = c; continue; }
        if (c === '{') depth++;
        else if (c === '}' && --depth === 0) {
            return fileText.slice(start, i + 1);
        }
    }
    throw new Error('Unclosed function: ' + signature);
}

const SMARTART_TYPES = extractSmartArtTypes();
const FILE_STREAM_SRC = extractFileStreamSource();
const EDITORS_COMMON_SRC = source('common/editorscommon.js');
const ASC_AJAX_SRC = extractFunction(EDITORS_COMMON_SRC, 'function asc_ajax(obj)');
const LOAD_FILE_CONTENT_SRC = extractFunction(EDITORS_COMMON_SRC, 'function loadFileContent(url, callback, opt_responseType)');
const INIT_STREAM_SRC = extractFunction(EDITORS_COMMON_SRC, 'function initStreamFromResponse(httpRequest)');
const SMARTART_CACHE_SRC = source('common/SmartArts/SmartArtCache.js');
const ACTION_ON_TIMER_SRC = source('common/api/actionOnTimer.js');
const CHARTS_SRC = source('common/Charts/charts.js');
const API_BASE_SRC = source('common/apiBase.js');

function createCacheHarness(options = {}) {
    const protocol = options.protocol !== undefined ? options.protocol : 'https:';
    const href = options.href !== undefined ? options.href : (protocol === 'file:' ? 'file:///app/index.html' : protocol + '//docs.example.test/editor/');
    const requests = [];
    let sendBehavior = options.sendBehavior || null;

    class MockXMLHttpRequest {
        constructor() {
            this.readyState = 0;
            this.status = 0;
            this.statusText = '';
            this.response = null;
            this.responseType = '';
            this.onreadystatechange = null;
            this.url = '';
            this.method = '';
        }
        overrideMimeType() {}
        setRequestHeader() {}
        open(m, url) {
            this.method = m;
            this.url = url;
            this.readyState = 1;
        }
        send() {
            const req = {
                xhr: this,
                url: this.url,
                method: this.method,
                respond: (status, bytesOrNull) => {
                    this.status = status;
                    this.response = bytesOrNull === null || bytesOrNull === undefined
                        ? bytesOrNull
                        : (bytesOrNull instanceof ArrayBuffer ? bytesOrNull : toArrayBuffer(bytesOrNull));
                    this.readyState = 4;
                    if (typeof this.onreadystatechange === 'function') {
                        this.onreadystatechange();
                    }
                }
            };
            requests.push(req);
            if (sendBehavior) {
                sendBehavior(req, requests.length);
            }
        }
    }

    const locationObj = {protocol, href, host: 'docs.example.test', pathname: '/editor/'};
    const Asc = {c_oAscSmartArtTypes: Object.assign({}, SMARTART_TYPES)};
    const AscCommon = {AscBrowser: {isIE: false}};
    const windowObj = {
        Asc,
        AscCommon,
        location: locationObj,
        XMLHttpRequest: MockXMLHttpRequest,
        NATIVE_EDITOR_ENJINE: Boolean(options.nativeEngine)
    };
    const globals = {
        window: windowObj,
        location: locationObj,
        XMLHttpRequest: MockXMLHttpRequest,
        Asc,
        AscCommon,
        ArrayBuffer,
        Uint8Array,
        Int8Array,
        Uint16Array,
        Promise,
        Error,
        Date,
        Math,
        Object,
        Array,
        Number
    };
    const ctx = vm.createContext(globals);
    vm.runInContext(
        FILE_STREAM_SRC + '\n' +
        ASC_AJAX_SRC + '\n' +
        LOAD_FILE_CONTENT_SRC + '\n' +
        INIT_STREAM_SRC + '\n' +
        'AscCommon.FileStream = FileStream;\n' +
        'AscCommon.loadFileContent = loadFileContent;\n' +
        'AscCommon.initStreamFromResponse = initStreamFromResponse;\n',
        ctx
    );
    vm.runInContext(SMARTART_CACHE_SRC, ctx);
    return {
        ctx,
        window: windowObj,
        Asc,
        AscCommon,
        cache: AscCommon.g_oBinarySmartArts,
        requests,
        setSendBehavior(fn) { sendBehavior = fn; }
    };
}

function buildValidMinimalDrawingsBin(typeId = 0, payloadBytes = [1, 2, 3, 4]) {
    const recLen = payloadBytes.length;
    const block1Len = 5 + recLen;
    const block2Len = 5;
    const out = new Uint8Array(5 + block1Len + 5 + block2Len);
    const dv = new DataView(out.buffer);
    out[0] = 0;
    dv.setUint32(1, block1Len, true);
    out[5] = 0;
    dv.setUint32(6, recLen, true);
    out.set(payloadBytes, 10);
    const off2 = 5 + block1Len;
    out[off2] = 1;
    dv.setUint32(off2 + 1, block2Len, true);
    out[off2 + 5] = typeId;
    dv.setUint32(off2 + 6, 0, true);
    return out;
}

function buildValidMinimalDataBin(tags = [1, 2, 3, 4], lens = [2, 2, 2, 2]) {
    let total = 0;
    for (const l of lens) total += 5 + l;
    const out = new Uint8Array(total);
    const dv = new DataView(out.buffer);
    let pos = 0;
    for (let i = 0; i < tags.length; i++) {
        out[pos] = tags[i];
        dv.setUint32(pos + 1, lens[i], true);
        for (let j = 0; j < lens[i]; j++) out[pos + 5 + j] = i + 1;
        pos += 5 + lens[i];
    }
    return out;
}

// ============================================================================
// Part 1: SmartArtCache unit tests
// ============================================================================

test('SmartArtCache: concurrent checkLoadDrawing and checkLoadData share one GET and resolve all waiters', async () => {
    const h = createCacheHarness();
    const p1 = h.cache.checkLoadDrawing();
    const p2 = h.cache.checkLoadDrawing();
    assert.equal(p1, p2, 'concurrent checkLoadDrawing must return the same Promise');
    assert.equal(h.requests.length, 1, 'concurrent checkLoadDrawing must issue only one GET');
    assert.equal(h.requests[0].url.includes('_r='), false, 'first request must not include cache-bust parameter');

    h.requests[0].respond(200, REAL_DRAWINGS_BIN);
    await assertResolvesSoon(Promise.all([p1, p2]), 'both drawing waiters must resolve');

    const info0 = h.cache.getDrawingInfo(0);
    assert.ok(info0, 'type 0 drawing info must exist');
    assert.equal(info0.pos, 0, 'shifts[0] === 0 must be preserved');
    assert.ok(info0.bin.length > 0);
    assert.ok(h.cache.getDrawingInfo(150), 'type 150 drawing info must exist');

    await assertResolvesSoon(h.cache.checkLoadDrawing());
    assert.equal(h.requests.length, 1, 'subsequent checkLoadDrawing must serve from memory');

    const d1 = h.cache.checkLoadData(0);
    const d2 = h.cache.checkLoadData(0);
    assert.equal(d1, d2, 'concurrent checkLoadData(0) must return the same Promise');
    assert.equal(h.requests.length, 2, 'concurrent checkLoadData(0) must issue only one GET');

    h.requests[1].respond(200, REAL_ACCENTED_DATA_BIN);
    await assertResolvesSoon(Promise.all([d1, d2]), 'both data waiters must resolve');
    assert.ok(h.cache.getDataBinary(0), 'type 0 data binary must be cached');

    await assertResolvesSoon(h.cache.checkLoadData(0));
    assert.equal(h.requests.length, 2, 'subsequent checkLoadData(0) must serve from memory');
});

test('SmartArtCache: HTTP 503 recovery, per-resource cache-bust _r token uniqueness, and type independence', async () => {
    const h = createCacheHarness({protocol: 'https:'});
    const firstDrawing = h.cache.checkLoadDrawing();
    h.requests[0].respond(503, new Uint8Array(0));
    await assertRejectsSoon(firstDrawing, 'HTTP 503 drawing');
    assert.equal(h.cache.getDrawingInfo(0), undefined);

    // Type 0 data failure must not bust type 1, and drawing failure must not bust type 0.
    const firstData0 = h.cache.checkLoadData(0);
    assert.equal(h.requests[1].url.includes('_r='), false, 'drawing failure must not bust data request');
    h.requests[1].respond(503, new Uint8Array(0));
    await assertRejectsSoon(firstData0, 'HTTP 503 data 0');

    const firstData1 = h.cache.checkLoadData(1);
    assert.equal(h.requests[2].url.includes('_r='), false, 'type 0 failure must not bust type 1');
    h.requests[2].respond(200, REAL_ACCENT_PROCESS_DATA_BIN);
    await assertResolvesSoon(firstData1, 'HTTP 200 data 1');
    assert.ok(h.cache.getDataBinary(1));

    // Retry drawing twice: each retry must have a distinct _r token.
    const retryDrawing1 = h.cache.checkLoadDrawing();
    const url1 = h.requests[3].url;
    assert.match(url1, /\?_r=\d+-\d+-[a-z0-9]+$/);
    h.requests[3].respond(503, new Uint8Array(0));
    await assertRejectsSoon(retryDrawing1, 'HTTP 503 retry drawing 1');

    const retryDrawing2 = h.cache.checkLoadDrawing();
    const url2 = h.requests[4].url;
    assert.match(url2, /\?_r=\d+-\d+-[a-z0-9]+$/);
    assert.notEqual(url1, url2, 'repeated retries must produce distinct _r tokens');
    h.requests[4].respond(200, REAL_DRAWINGS_BIN);
    await assertResolvesSoon(retryDrawing2, 'HTTP 200 retry drawing 2');

    // Subsequent call after success serves from memory with no GET.
    await assertResolvesSoon(h.cache.checkLoadDrawing());
    assert.equal(h.requests.length, 5);

    // Retry data 0 recovers with _r token.
    const retryData0 = h.cache.checkLoadData(0);
    assert.match(h.requests[5].url, /\?_r=\d+-\d+-[a-z0-9]+$/);
    h.requests[5].respond(200, REAL_ACCENTED_DATA_BIN);
    await assertResolvesSoon(retryData0, 'HTTP 200 retry data 0');
    assert.ok(h.cache.getDataBinary(0));

    // Independent editor open generates a different _r token.
    const h2 = createCacheHarness({protocol: 'http:'});
    const pFail = h2.cache.checkLoadDrawing();
    h2.requests[0].respond(503, new Uint8Array(0));
    await assertRejectsSoon(pFail, 'independent instance 503');
    const pRetry = h2.cache.checkLoadDrawing();
    assert.match(h2.requests[1].url, /\?_r=\d+-\d+-[a-z0-9]+$/);
    assert.notEqual(h2.requests[1].url, url1);
    h2.requests[1].respond(200, REAL_DRAWINGS_BIN);
    await assertResolvesSoon(pRetry, 'independent instance 200');
});

test('SmartArtCache: file: protocol handles status 0 and never appends _r on retry', async () => {
    const h = createCacheHarness({protocol: 'file:', href: 'file:///app/index.html'});
    const pFail = h.cache.checkLoadDrawing();
    assert.equal(h.requests[0].url.includes('_r='), false);
    h.ctx.__respondEmpty = () => h.requests[0].respond(0, new Uint8Array(0));
    vm.runInContext('__respondEmpty()', h.ctx, {timeout: 200});
    await assertRejectsSoon(pFail, 'file: empty drawing');

    const pOk = h.cache.checkLoadDrawing();
    assert.equal(h.requests[1].url.includes('_r='), false, 'file: retry must not append _r');
    h.requests[1].respond(0, REAL_DRAWINGS_BIN);
    await assertResolvesSoon(pOk, 'file: valid drawing');
    assert.ok(h.cache.getDrawingInfo(0));

    const dFail = h.cache.checkLoadData(0);
    h.requests[2].respond(0, null);
    await assertRejectsSoon(dFail, 'file: null data');

    const dOk = h.cache.checkLoadData(0);
    assert.equal(h.requests[3].url.includes('_r='), false, 'file: data retry must not append _r');
    h.requests[3].respond(0, REAL_ACCENTED_DATA_BIN);
    await assertResolvesSoon(dOk, 'file: valid data');
    assert.ok(h.cache.getDataBinary(0));
});

test('SmartArtCache: synchronous transport throw and synchronous callbacks do not stick in-flight state', async () => {
    // 1. Synchronous throw from send()
    const hThrow = createCacheHarness();
    hThrow.setSendBehavior((_req, n) => {
        if (n === 1) throw new Error('sync transport failure');
    });
    await assertRejectsSoon(hThrow.cache.checkLoadDrawing(), 'sync throw');
    const pRetry = hThrow.cache.checkLoadDrawing();
    assert.equal(hThrow.requests.length, 2);
    assert.match(hThrow.requests[1].url, /\?_r=/, 'sync throw must still mark resource for cache-bust');
    hThrow.requests[1].respond(200, REAL_DRAWINGS_BIN);
    await assertResolvesSoon(pRetry, 'retry after sync throw');

    // 2. Synchronous error callback inside send()
    const hSyncErr = createCacheHarness();
    hSyncErr.setSendBehavior((req, n) => {
        if (n === 1) req.respond(503, new Uint8Array(0));
    });
    await assertRejectsSoon(hSyncErr.cache.checkLoadData(0), 'sync error callback');
    const dRetry = hSyncErr.cache.checkLoadData(0);
    assert.equal(hSyncErr.requests.length, 2);
    assert.match(hSyncErr.requests[1].url, /\?_r=/, 'sync error callback must mark resource for cache-bust');
    hSyncErr.requests[1].respond(200, REAL_ACCENTED_DATA_BIN);
    await assertResolvesSoon(dRetry, 'retry after sync error');

    // 3. Synchronous success callback inside send()
    const hSyncOk = createCacheHarness();
    hSyncOk.setSendBehavior((req) => {
        req.respond(200, REAL_DRAWINGS_BIN);
    });
    await assertResolvesSoon(hSyncOk.cache.checkLoadDrawing(), 'sync success');
    assert.equal(hSyncOk.requests.length, 1);
    assert.equal(hSyncOk.cache.drawingPromise, null, 'sync success must not leave drawingPromise set');
});

test('SmartArtCache: malformed, empty, truncated, and HTML 200 responses reject without hanging or poisoning cache', async () => {
    const html200 = Buffer.from('<html><body>502 Bad Gateway</body></html>', 'utf8');
    const badDrawingsCases = [
        ['null response', null],
        ['empty buffer', new Uint8Array(0)],
        ['truncated real file', REAL_DRAWINGS_BIN.subarray(0, REAL_DRAWINGS_BIN.length - 10)],
        ['html 200', html200],
        ['bad tag1', (() => { const b = buildValidMinimalDrawingsBin(); b[0] = 9; return b; })()],
        ['bad tag2', (() => { const b = buildValidMinimalDrawingsBin(); b[14] = 9; return b; })()],
        ['nEnd past size', (() => { const b = buildValidMinimalDrawingsBin(); new DataView(b.buffer).setUint32(15, 50, true); return b; })()],
        ['shift past len1', (() => { const b = buildValidMinimalDrawingsBin(); new DataView(b.buffer).setUint32(20, 8, true); return b; })()],
        ['record tag != 0', (() => { const b = buildValidMinimalDrawingsBin(); b[5] = 2; return b; })()],
        ['recLen past len1', (() => { const b = buildValidMinimalDrawingsBin(); new DataView(b.buffer).setUint32(6, 99, true); return b; })()]
    ];

    for (const [label, payload] of badDrawingsCases) {
        const h = createCacheHarness();
        const p = vm.runInContext('AscCommon.g_oBinarySmartArts.checkLoadDrawing()', h.ctx, {timeout: 200});
        // Respond inside VM timeout window to prove no infinite loop in FileStream.
        h.ctx.__payload = payload;
        h.ctx.__respond = () => h.requests[0].respond(200, h.ctx.__payload);
        vm.runInContext('__respond()', h.ctx, {timeout: 200});
        await assertRejectsSoon(p, label);
        assert.equal(h.cache.getDrawingInfo(0), undefined, label + ' must not poison drawingBin');

        const pRecovery = h.cache.checkLoadDrawing();
        h.requests[1].respond(200, REAL_DRAWINGS_BIN);
        await assertResolvesSoon(pRecovery, label + ' recovery');
        assert.ok(h.cache.getDrawingInfo(0), label + ' must recover on subsequent valid load');
    }

    const badDataCases = [
        ['null response', null],
        ['empty buffer', new Uint8Array(0)],
        ['truncated real data', REAL_ACCENTED_DATA_BIN.subarray(0, REAL_ACCENTED_DATA_BIN.length - 10)],
        ['html 200', html200],
        ['wrong block tag', buildValidMinimalDataBin([1, 2, 3, 5], [2, 2, 2, 2])],
        ['zero block length', buildValidMinimalDataBin([1, 2, 3, 4], [2, 0, 2, 2])],
        ['only 3 blocks', buildValidMinimalDataBin([1, 2, 3], [2, 2, 2])],
        ['trailing bytes', new Uint8Array([...buildValidMinimalDataBin(), 0])]
    ];

    for (const [label, payload] of badDataCases) {
        const h = createCacheHarness();
        const p = h.cache.checkLoadData(0);
        h.ctx.__payload = payload;
        h.ctx.__respond = () => h.requests[0].respond(200, h.ctx.__payload);
        vm.runInContext('__respond()', h.ctx, {timeout: 200});
        await assertRejectsSoon(p, label);
        assert.equal(h.cache.getDataBinary(0), undefined, label + ' must not poison dataBin');

        const pRecovery = h.cache.checkLoadData(0);
        h.requests[1].respond(200, REAL_ACCENTED_DATA_BIN);
        await assertResolvesSoon(pRecovery, label + ' recovery');
        assert.ok(h.cache.getDataBinary(0), label + ' must recover on subsequent valid load');
    }
});

test('SmartArtCache: Array and cross-realm single-byte views, unknown types, prototype keys, NATIVE_EDITOR_ENJINE, and oThis isolation', async () => {
    const h = createCacheHarness();
    assert.equal(h.cache.hasSmartArtType(0), true);
    assert.equal(h.cache.hasSmartArtType(150), true);
    for (const badType of [-1, 999, null, undefined, '', 'toString', 'constructor', '__proto__', {}]) {
        assert.equal(h.cache.hasSmartArtType(badType), false, 'hasSmartArtType must reject ' + String(badType));
        await assertRejectsSoon(h.cache.checkLoadData(badType), 'badType ' + String(badType));
        assert.equal(h.cache.getDataBinary(badType), undefined);
        assert.equal(h.cache.getDrawingInfo(badType), undefined);
    }
    assert.equal(h.requests.length, 0, 'unknown types must never trigger GET');

    // Cross-realm Uint8Array (host realm), Array, and sliced subarray with non-zero byteOffset.
    const hostDrawings = new Uint8Array(REAL_DRAWINGS_BIN.length);
    hostDrawings.set(REAL_DRAWINGS_BIN);
    h.cache.initDrawingFromBin(hostDrawings);
    assert.equal(h.cache.getDrawingInfo(0).pos, 0);

    const padded = new Uint8Array(REAL_ACCENTED_DATA_BIN.length + 4);
    padded.set(REAL_ACCENTED_DATA_BIN, 3);
    h.cache.initDataFromBin(0, padded.subarray(3, 3 + REAL_ACCENTED_DATA_BIN.length));
    assert.equal(h.cache.getDataBinary(0).length, REAL_ACCENTED_DATA_BIN.length);

    const hArray = createCacheHarness();
    hArray.cache.initDrawingFromBin(Array.from(buildValidMinimalDrawingsBin(0, [11, 22, 33])));
    assert.equal(hArray.cache.getDrawingInfo(0).pos, 0);
    hArray.cache.initDataFromBin(0, Array.from(buildValidMinimalDataBin()));
    assert.ok(hArray.cache.getDataBinary(0));

    // Multi-byte typed array must be rejected.
    const hWide = createCacheHarness();
    assert.throws(() => hWide.cache.initDrawingFromBin(new Uint16Array(32)));
    assert.throws(() => hWide.cache.initDataFromBin(0, new Uint16Array(32)));

    // NATIVE_EDITOR_ENJINE without preloaded bytes rejects with 0 GETs; with preloaded bytes resolves.
    const hNative = createCacheHarness({nativeEngine: true});
    await assertRejectsSoon(hNative.cache.checkLoadDrawing(), 'native drawing not preloaded');
    await assertRejectsSoon(hNative.cache.checkLoadData(0), 'native data not preloaded');
    assert.equal(hNative.requests.length, 0);
    hNative.cache.initDrawingFromBin(hostDrawings);
    hNative.cache.initDataFromBin(0, REAL_ACCENTED_DATA_BIN);
    await assertResolvesSoon(hNative.cache.checkLoadDrawing(), 'native drawing preloaded');
    await assertResolvesSoon(hNative.cache.checkLoadData(0), 'native data preloaded');
    assert.equal(hNative.requests.length, 0);

    // Standalone cache instance uses oThis rather than global AscCommon.g_oBinarySmartArts.
    const hIso = createCacheHarness();
    const standalone = new hIso.cache.constructor();
    hIso.AscCommon.g_oBinarySmartArts = null;
    const pIso = standalone.checkLoadDrawing();
    hIso.requests[0].respond(200, REAL_DRAWINGS_BIN);
    await assertResolvesSoon(pIso, 'standalone instance load');
    assert.ok(standalone.getDrawingInfo(0));
});

// ============================================================================
// Part 2: SmartArtPreviewDrawer & refreshFile / Visio integration
// ============================================================================

function createPreviewHarness(options = {}) {
    const events = [];
    const timeouts = [];
    let drawingDeferred = null;
    let createPreviewBehavior = options.createPreviewBehavior || null;
    const drawingInfoMap = options.drawingInfoMap || {0: {pos: 0, bin: new Uint8Array([1])}, 1: {pos: 0, bin: new Uint8Array([1])}, 2: {pos: 0, bin: new Uint8Array([1])}};

    const Asc = {
        c_oAscSmartArtSections: {
            1: [0, 1],
            2: [2]
        },
        c_oAscAsyncAction: {Open: 1, RefreshFile: 2, Disconnect: 3},
        c_oAscAsyncActionType: {BlockInteraction: 1, Information: 2},
        c_oAscError: {ID: {No: 0, DownloadError: 2}, Level: {Critical: -1, NoCritical: 0}},
        c_oAscRestrictionType: {None: 0, View: 1, OnlySignatures: 2},
        c_oAscFileType: {UNKNOWN: 0},
        c_oAscMathInputType: {Unicode: 0},
        c_oAscChartTypeSettings: {},
        c_oAscTickMark: {},
        c_oAscTickLabelsPos: {}
    };
    const AscFormat = {
        CreateNoFillLine: noop,
        CreateNoFillUniFill: noop,
        isRealNumber: v => typeof v === 'number' && !Number.isNaN(v),
        ExecuteNoHistory: (fn, ctx, args) => fn.apply(ctx, args)
    };
    const AscCommonWord = {g_dKoef_emu_to_mm: 1 / 36000};
    const AscCommon = {
        c_oEditorId: {Word: 1, Spreadsheet: 2, Presentation: 3, PDF: 4, Visio: 5},
        c_oCloseCode: {quiet: 1},
        c_oAscAdvancedOptionsAction: {None: 0},
        c_oSerFormat: {Signature: 'DOCY'},
        c_oAscEncodingsMap: {},
        c_oAscCodePageUtf8: 65001,
        translateManager: {init: noop},
        COpenProgress: function () {},
        MacroRecorder: function () {},
        CSpellCheckApi: function () {},
        CShortcuts: function () {},
        CFormatPainter: function () {},
        CEyedropper: function () {},
        CInkDrawer: function () {},
        CMainEditorFrameManager: function () {},
        CDocsCoApi: function () { this.set_url = noop; this.init = noop; this.disconnect = noop; },
        CStyleImage: function () {},
        g_oBinarySmartArts: options.omitSmartArtCache ? undefined : {
            checkLoadDrawing() {
                if (drawingDeferred && !drawingDeferred.settled) {
                    return drawingDeferred.promise;
                }
                let resolve, reject;
                const d = {settled: false};
                d.promise = new Promise((res, rej) => {
                    resolve = () => { d.settled = true; res(); };
                    reject = err => { d.settled = true; rej(err || new Error('fail')); };
                });
                d.resolve = resolve;
                d.reject = reject;
                drawingDeferred = d;
                return d.promise;
            },
            getDrawingInfo(type) {
                return Object.prototype.hasOwnProperty.call(drawingInfoMap, type) ? drawingInfoMap[type] : undefined;
            },
            hasSmartArtType(type) {
                return type === 0 || type === 1 || type === 2;
            }
        }
    };

    const windowObj = {
        Asc,
        AscCommon,
        AscFormat,
        AscCommonWord,
        location: {protocol: 'https:', host: 'docs.example.test', pathname: '/'},
        AscViewer: {}
    };
    const globals = {
        window: windowObj,
        Asc,
        AscCommon,
        AscFormat,
        AscCommonWord,
        performance: {now: () => 0},
        setTimeout: (fn) => { const id = timeouts.length + 1; timeouts.push({id, fn, cleared: false}); return id; },
        clearTimeout: (id) => { const t = timeouts.find(x => x.id === id); if (t) t.cleared = true; },
        document: {getElementById: () => null}
    };
    const ctx = vm.createContext(globals);
    vm.runInContext(ACTION_ON_TIMER_SRC, ctx);
    vm.runInContext(CHARTS_SRC, ctx);
    vm.runInContext(API_BASE_SRC, ctx);

    class TestApi extends AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { events.push(args); }
        getDrawingDocument() {
            if (options.drawingDocumentThrows) throw new TypeError('WordControl is null');
            return options.drawingDocument !== undefined ? options.drawingDocument : {ok: true};
        }
        getLogicDocument() {
            return options.logicDocument !== undefined ? options.logicDocument : null;
        }
        isPdfEditor() {
            return Boolean(options.isPdfEditor);
        }
    }

    const api = new TestApi({}, options.editorId || 2);
    api.isDocumentLoadComplete = options.isDocumentLoadComplete !== undefined ? options.isDocumentLoadComplete : true;
    Asc.editor = api;
    globals.editor = api;
    windowObj.editor = api;

    const drawer = new AscCommon.SmartArtPreviewDrawer();
    drawer.createSmartArtPreview = function (nType) {
        if (createPreviewBehavior) return createPreviewBehavior(nType);
        return {canvas: {toDataURL: () => 'data:image/png;base64,' + nType}};
    };

    return {
        ctx,
        Asc,
        AscCommon,
        api,
        drawer,
        events,
        timeouts,
        getDeferred: () => drawingDeferred,
        setCreatePreviewBehavior: fn => { createPreviewBehavior = fn; }
    };
}

test('SmartArtPreviewDrawer: failed load resets section without error modal and retries cleanly; same-section repeat works', async () => {
    const h = createPreviewHarness();
    h.api.smartArtPreviewManager = h.drawer;

    // 1. Fail first load
    h.api.asc_generateSmartArtPreviews(1);
    assert.equal(h.drawer.typeOfSectionLoad, 1);
    h.getDeferred().reject(new Error('503'));
    await flushMicrotasks();
    assert.equal(h.drawer.typeOfSectionLoad, null);
    assert.equal(h.events.filter(e => e[0] === 'asc_onError').length, 0);
    assert.equal(h.events.filter(e => e[0] === 'asc_onBeginSmartArtPreview').length, 0);

    // 2. Retry same section succeeds (also works for Excel where getLogicDocument() returns null)
    h.api.asc_generateSmartArtPreviews(1);
    h.getDeferred().resolve();
    await flushMicrotasks();
    assert.equal(h.events.filter(e => e[0] === 'asc_onBeginSmartArtPreview').length, 1);
    assert.equal(h.events.filter(e => e[0] === 'asc_onEndSmartArtPreview').length, 1);

    // 3. Repeating the exact same section (e.g. PowerPoint placeholder menu -> ribbon menu) still runs
    h.api.asc_generateSmartArtPreviews(1);
    h.getDeferred().resolve();
    await flushMicrotasks();
    assert.equal(h.events.filter(e => e[0] === 'asc_onBeginSmartArtPreview').length, 2);
});

test('SmartArtPreviewDrawer: replaces queue instead of concat and guards reentrant delayedSmartArt from End()', async () => {
    const h = createPreviewHarness();
    h.drawer.SetDoFirstActionOnTimer(true);
    h.api.smartArtPreviewManager = h.drawer;

    // Start section 1 -> timer running (Start === true)
    h.api.asc_generateSmartArtPreviews(1);
    h.getDeferred().resolve();
    await flushMicrotasks();
    assert.equal(h.drawer.Start, true);
    assert.equal(h.drawer.queue.length, 2);

    // Switch to section 2 while section 1 is active: queue must be replaced (length 1, not 3)
    h.api.asc_generateSmartArtPreviews(2);
    h.getDeferred().resolve();
    await flushMicrotasks();
    assert.equal(h.drawer.queue.length, 1, 'queue must be replaced rather than concatenated');
    assert.equal(h.drawer.queue[0].asc_getSectionId(), 2);

    // Reentrant delayedSmartArt triggered synchronously inside asc_onEndSmartArtPreview:
    let triggered = false;
    const origSend = h.api.sendEvent.bind(h.api);
    h.api.sendEvent = function (name, ...args) {
        origSend(name, ...args);
        if (name === 'asc_onEndSmartArtPreview' && !triggered) {
            triggered = true;
            h.api.asc_generateSmartArtPreviews(1);
        }
    };
    h.api.asc_generateSmartArtPreviews(2);
    h.getDeferred().resolve();
    await flushMicrotasks();
    // Section 1 was reentrantly requested during End(); section 2 must NOT overwrite section 1.
    assert.equal(h.drawer.typeOfSectionLoad, 1);
    assert.equal(h.drawer.Start, false, 'stale section 2 must not start after reentrant section 1');
    h.getDeferred().resolve();
    await flushMicrotasks();
    assert.equal(h.drawer.queue.length, 2);
    assert.equal(h.drawer.queue[0].asc_getSectionId(), 1);
});

test('SmartArtPreviewDrawer: readiness checks (Word/PDF null doc, Excel null logicDoc), DoAction try/finally, cancel on abort, and Visio safety', async () => {
    // 1. baseEditorsApi initializes smartArtPreviewManager to null and asc_generateSmartArtPreviews safely no-ops
    const hBase = createPreviewHarness();
    assert.equal(hBase.api.smartArtPreviewManager, null);
    assert.doesNotThrow(() => hBase.api.asc_generateSmartArtPreviews(1));

    // 2. Word/Slide/PDF throwing getDrawingDocument() does not throw and skips load
    const hThrowDoc = createPreviewHarness({drawingDocumentThrows: true});
    assert.doesNotThrow(() => hThrowDoc.drawer.Begin(1));
    assert.equal(hThrowDoc.getDeferred(), null);

    // 3. PDF with null logicDocument skips load
    const hPdfNoLogic = createPreviewHarness({isPdfEditor: true, logicDocument: null, drawingDocument: {ok: true}});
    hPdfNoLogic.drawer.Begin(1);
    assert.equal(hPdfNoLogic.getDeferred(), null);

    // 4. DoAction cleans up isSkipAddIdToBaseObject on throw, skips missing drawingInfo, and handles null editor
    const hAction = createPreviewHarness({drawingInfoMap: {0: {pos: 0, bin: new Uint8Array([1])}}});
    hAction.setCreatePreviewBehavior(() => { throw new Error('draw failure'); });
    hAction.drawer.queue = [{asc_getSmartArtId: () => 0, asc_setImage: noop}];
    assert.throws(() => hAction.drawer.DoAction(), /draw failure/);
    assert.equal('isSkipAddIdToBaseObject' in hAction.api, false, 'isSkipAddIdToBaseObject must be deleted in finally');

    // Missing drawingInfo must not call createSmartArtPreview
    let previewCalled = false;
    hAction.setCreatePreviewBehavior(() => { previewCalled = true; return {canvas: {toDataURL: () => ''}}; });
    hAction.drawer.queue = [{asc_getSmartArtId: () => 99, asc_setImage: noop}];
    hAction.drawer.DoAction();
    assert.equal(previewCalled, false);
    assert.equal(hAction.drawer.imageBuffer.length, 0);

    // Null editor in Continue/DoAction/OnEndTimer must clear queue, stop timer, and schedule no new timeout
    hAction.Asc.editor = null;
    hAction.ctx.editor = null;
    hAction.ctx.window.editor = null;
    hAction.drawer.Start = true;
    hAction.drawer.queue = [{asc_getSmartArtId: () => 0, asc_setImage: noop}, {asc_getSmartArtId: () => 1, asc_setImage: noop}];
    hAction.drawer.imageBuffer = [{dummy: true}];
    const timeoutsBeforeNull = hAction.timeouts.length;
    assert.doesNotThrow(() => hAction.drawer.Continue());
    assert.equal(hAction.drawer.queue.length, 0, 'null editor in DoAction must drain queue to stop Continue loop');
    assert.equal(hAction.drawer.imageBuffer.length, 0);
    assert.equal(hAction.drawer.Start, false, 'null editor in DoAction must stop drawer');
    assert.equal(hAction.timeouts.length, timeoutsBeforeNull, 'null editor must not reschedule setTimeout');
    assert.doesNotThrow(() => hAction.drawer.OnEndTimer());

    // 5. _abortPendingDocumentLoad cancels active drawer, increments loadRequestId, notifies OnEnd, blocks delayedSmartArt
    const hAbort = createPreviewHarness();
    hAbort.drawer.SetDoFirstActionOnTimer(true);
    hAbort.api.smartArtPreviewManager = hAbort.drawer;
    hAbort.api.asc_generateSmartArtPreviews(1);
    hAbort.getDeferred().resolve();
    await flushMicrotasks();
    assert.equal(hAbort.drawer.Start, true);
    const idBeforeAbort = hAbort.drawer.loadRequestId;

    let reentrantAttempted = false;
    const origSend = hAbort.api.sendEvent.bind(hAbort.api);
    hAbort.api.sendEvent = function (name, ...args) {
        origSend(name, ...args);
        if (name === 'asc_onEndSmartArtPreview') {
            reentrantAttempted = true;
            hAbort.api.asc_generateSmartArtPreviews(2);
        }
    };
    hAbort.api._abortPendingDocumentLoad(false);
    assert.ok(hAbort.drawer.loadRequestId > idBeforeAbort, 'cancel must increment loadRequestId, never reset');
    assert.equal(hAbort.drawer.Start, false);
    assert.equal(reentrantAttempted, true, 'abort must notify asc_onEndSmartArtPreview to clear UI generating state');
    assert.equal(hAbort.drawer.typeOfSectionLoad, null, 'synchronous delayedSmartArt during abort must be rejected');

    // Direct cancel() without pendingNotifications also suppresses synchronous re-entry
    hAbort.api.isDocumentLoadComplete = true;
    hAbort.api.asc_generateSmartArtPreviews(1);
    hAbort.getDeferred().resolve();
    await flushMicrotasks();
    assert.equal(hAbort.drawer.Start, true);
    hAbort.drawer.cancel();
    assert.equal(hAbort.drawer.Start, false);
    assert.equal(hAbort.drawer.typeOfSectionLoad, null);

    // 6. Visio scenario: SmartArtCache.js is absent (AscCommon.g_oBinarySmartArts === undefined)
    const hVisio = createPreviewHarness({omitSmartArtCache: true, editorId: 5});
    hVisio.api.smartArtPreviewManager = hVisio.drawer;
    assert.doesNotThrow(() => hVisio.api.asc_generateSmartArtPreviews(1));
    assert.doesNotThrow(() => hVisio.api.asc_createSmartArt(0));
});

// ============================================================================
// Part 3: Two-phase insert orchestration across Word, Excel, PowerPoint, PDF
// ============================================================================

function createInsertRuntime(options = {}) {
    const events = [];
    const historyPoints = [];
    const drawingCalls = [];
    const dataCalls = [];
    let drawingDeferred = null;
    const dataDeferreds = {};
    const cachedDrawings = options.preloadDrawing
        ? {0: {pos: 0, bin: new Uint8Array([1])}, 1: {pos: 0, bin: new Uint8Array([1])}, 2: {pos: 0, bin: new Uint8Array([1])}}
        : {};
    const cachedData = {};

    function makeDeferred() {
        let resolve, reject;
        const d = {settled: false};
        d.promise = new Promise((res, rej) => {
            resolve = () => { d.settled = true; res(); };
            reject = err => { d.settled = true; rej(err || new Error('503')); };
        });
        d.resolve = resolve;
        d.reject = reject;
        return d;
    }

    const Asc = {
        c_oAscAsyncAction: {Open: 1, RefreshFile: 2, Disconnect: 3},
        c_oAscAsyncActionType: {BlockInteraction: 1, Information: 2},
        c_oAscError: {ID: {No: 0, DownloadError: 2}, Level: {Critical: -1, NoCritical: 0}},
        c_oAscRestrictionType: {None: 0, View: 1, OnlySignatures: 2},
        c_oAscFileType: {UNKNOWN: 0},
        c_oAscMathInputType: {Unicode: 0},
        c_oAscSheetProtectType: {objects: 1}
    };
    const AscDFH = {historydescription_Document_AddSmartArt: 'AddSmartArt'};
    const AscCommonWord = {
        docpostype_Content: 0x00,
        docpostype_HdrFtr: 0x02,
        docpostype_DrawingObjects: 0x03,
        docpostype_Footnotes: 0x04,
        docpostype_Endnotes: 0x05
    };
    const AscFonts = {
        IsCheckSymbols: false,
        FontPickerByCharacter: {
            checkText(_text, _api, cb) { cb(); }
        }
    };
    const AscFormat = {
        SmartArt: function () {
            this.filledType = null;
            this.spPr = {xfrm: {extX: 100, extY: 50, setOffX(v) { this.offX = v; }, setOffY(v) { this.offY = v; }}};
            this.fillByPreset = t => { this.filledType = t; };
            this.fitToPageSize = noop;
            this.generateDrawingPart = noop;
            this.setDrawingObjects = noop;
            this.setParent = noop;
            this.setRecalculateInfo = noop;
            this.setWorksheet = noop;
            this.addToDrawingObjects = noop;
            this.checkDrawingBaseCoords = noop;
            this.fitForSizes = noop;
            this.select = noop;
        },
        NullState: function () {}
    };

    const g_oBinarySmartArts = options.omitSmartArtCache ? undefined : {
        hasSmartArtType(type) {
            return type === 0 || type === 1 || type === 2;
        },
        getDrawingInfo(type) {
            return Object.prototype.hasOwnProperty.call(cachedDrawings, type) ? cachedDrawings[type] : undefined;
        },
        getDataBinary(type) {
            return Object.prototype.hasOwnProperty.call(cachedData, type) ? cachedData[type] : undefined;
        },
        checkLoadDrawing() {
            drawingCalls.push(1);
            if (cachedDrawings[0]) return Promise.resolve();
            if (!drawingDeferred || drawingDeferred.settled) {
                drawingDeferred = makeDeferred();
            }
            return drawingDeferred.promise;
        },
        checkLoadData(type) {
            dataCalls.push(type);
            if (cachedData[type]) return Promise.resolve();
            if (!dataDeferreds[type] || dataDeferreds[type].settled) {
                dataDeferreds[type] = makeDeferred();
            }
            return dataDeferreds[type].promise;
        }
    };

    const AscCommon = {
        c_oEditorId: {Word: 1, Spreadsheet: 2, Presentation: 3, PDF: 4, Visio: 5},
        c_oCloseCode: {quiet: 1},
        c_oAscAdvancedOptionsAction: {None: 0},
        c_oSerFormat: {Signature: 'DOCY'},
        c_oAscEncodingsMap: {},
        c_oAscCodePageUtf8: 65001,
        c_oAscCellAnchorType: {cellanchorTwoCell: 0},
        c_oAscLockTypes: {kLockTypeNone: 0, kLockTypeOther: 1, kLockTypeMine: 2},
        changestype_Paragraph_Content: 1,
        changestype_Drawing_Props: 2,
        translateManager: {init: noop},
        COpenProgress: function () {},
        MacroRecorder: function () {},
        CSpellCheckApi: function () {},
        CShortcuts: function () {},
        CFormatPainter: function () {},
        CEyedropper: function () {},
        CInkDrawer: function () {},
        CMainEditorFrameManager: function () {},
        CDocsCoApi: function () { this.set_url = noop; this.init = noop; this.disconnect = noop; },
        History: {Create_NewPoint: desc => historyPoints.push(desc)},
        CollaborativeEditing: {
            _globalLock: false,
            Get_GlobalLock() { return this._globalLock; }
        },
        g_oTableId: {
            _map: new Map(),
            Get_ById(id) { return this._map.get(id) || null; }
        },
        g_oBinarySmartArts
    };

    const windowObj = {
        Asc,
        AscCommon,
        AscCommonWord,
        AscDFH,
        AscFonts,
        AscFormat,
        location: {protocol: 'https:', host: 'docs.example.test', pathname: '/'},
        AscViewer: {}
    };
    const globals = {
        window: windowObj,
        Asc,
        AscCommon,
        AscCommonWord,
        AscDFH,
        AscFonts,
        AscFormat,
        performance: {now: () => 0},
        document: {getElementById: () => null}
    };
    const ctx = vm.createContext(globals);
    vm.runInContext(API_BASE_SRC, ctx);

    function loadProtoMethod(file, prefix, name) {
        const src = source(file).replace(/([\w."])[ \t]+=/g, '$1 =');
        return vm.runInContext('(' + method(src, name, prefix) + ')', ctx);
    }

    function resolveDrawing() {
        cachedDrawings[0] = {pos: 0, bin: new Uint8Array([1])};
        cachedDrawings[1] = {pos: 0, bin: new Uint8Array([1])};
        cachedDrawings[2] = {pos: 0, bin: new Uint8Array([1])};
        drawingDeferred.resolve();
    }
    function rejectDrawing() {
        drawingDeferred.reject(new Error('503'));
    }
    function resolveData(type) {
        cachedData[type] = new Uint8Array([1, 2, 3]);
        dataDeferreds[type].resolve();
    }
    function rejectData(type) {
        dataDeferreds[type].reject(new Error('503'));
    }

    return {
        ctx,
        Asc,
        AscCommon,
        AscCommonWord,
        events,
        historyPoints,
        drawingCalls,
        dataCalls,
        loadProtoMethod,
        resolveDrawing,
        rejectDrawing,
        resolveData,
        rejectData
    };
}

test('Word asc_createSmartArt: two-phase check, no askLock on 503, PermRanges allowed, selection/container/drawing/action guards', async () => {
    const rt = createInsertRuntime();
    class WordApi extends rt.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt.events.push(args); }
        asc_SetSilentMode() {}
        private_GetLogicDocument() { return this.WordControl && this.WordControl.m_oLogicDocument; }
    }
    WordApi.prototype.asc_createSmartArt = rt.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');

    const inserted = [];
    const lockCalls = [];
    const canPerformCalls = [];
    const actionStarts = [];
    const paraObj = {id: 'p1'};
    const tableObj = {id: 't1'};
    let hdr1DocPosType = 0;
    const hdrContent1 = {GetDocPosType: () => hdr1DocPosType};
    const hdrContent2 = {GetDocPosType: () => 0};
    let curHdr = {Get_DocumentContent: () => hdrContent1};
    let selState = {
        docPosType: 0,
        isSelection: false,
        curPos: [{Class: paraObj, Position: 2}],
        selectionStart: [{Class: paraObj, Position: 0}],
        selectionEnd: [{Class: paraObj, Position: 1}]
    };
    let canPerformResult = true;
    let canEditResult = true;
    let actionStarted = false;
    let selectionLocked = false;
    let selInfoThrows = false;
    let selectedObjects = [];
    let majorParaDrawing = null;
    let targetDocContent = null;

    const logicDoc = {
        Content: [paraObj],
        HdrFtr: {Get_CurHdrFtr: () => curHdr},
        Footnotes: {GetCurFootnote: () => null},
        Endnotes: {GetCurEndnote: () => null},
        DrawingObjects: {
            get selectedObjects() { return selectedObjects; },
            getMajorParaDrawing: () => majorParaDrawing,
            getTargetDocContent: () => targetDocContent
        },
        GetDocPosType: () => selState.docPosType,
        CanEdit: () => canEditResult,
        CanPerformAction(isIgnore, checkType, additionalData, sendEvent) {
            canPerformCalls.push({isIgnore, checkType, additionalData, sendEvent});
            return canPerformResult;
        },
        IsActionStarted: () => actionStarted,
        getSelectionInfo() {
            if (selInfoThrows) throw new Error('broken selection');
            return {
                docPosType: selState.docPosType,
                curPos: selState.curPos,
                isSelection: selState.isSelection,
                selectionStart: selState.selectionStart,
                selectionEnd: selState.selectionEnd
            };
        },
        Document_Is_SelectionLocked(type) {
            lockCalls.push(type);
            return selectionLocked;
        },
        StartAction(desc) { actionStarts.push(desc); },
        AddInlineImage(_w, _h, _img, smartArt) { inserted.push(smartArt.filledType); },
        FinalizeAction: noop
    };

    const api = new WordApi({}, 1);
    api.isDocumentLoadComplete = true;
    api.WordControl = {m_oLogicDocument: logicDoc, m_bIsMouseLock: true};

    // 1. Invalid type returns undefined, releases mouse lock if placeholder passed, no GET, no DownloadError, no requestId bump
    const prevReqId = api._smartArtInsertRequestId;
    assert.equal(api.asc_createSmartArt(999, {id: 'ph'}), undefined);
    assert.equal(api.WordControl.m_bIsMouseLock, false);
    assert.equal(api._smartArtInsertRequestId, prevReqId, 'invalid type must not bump _smartArtInsertRequestId');
    assert.equal(rt.drawingCalls.length, 0);
    assert.equal(rt.events.length, 0);

    // 2. HTTP 503: Phase 1 runs with sendEvent=false, NO Document_Is_SelectionLocked (no askLock), emits DownloadError/NoCritical
    const ret = api.asc_createSmartArt(0);
    assert.equal(ret, undefined);
    rt.rejectDrawing();
    await flushMicrotasks();
    assert.equal(lockCalls.length, 0, '503 failure must NEVER call Document_Is_SelectionLocked');
    assert.equal(canPerformCalls.every(c => c.sendEvent === false), true, 'Phase 1 must pass sendEvent=false');
    assert.deepEqual(rt.events, [['asc_onError', 2, 0]]);
    rt.events.length = 0;

    // 3. PermRanges: CanEdit() === false, CanPerformAction(..., sendEvent=false) === true -> succeeds!
    canEditResult = false;
    canPerformResult = true;
    api.asc_createSmartArt(0);
    // Changing stale selectionStart/selectionEnd while isSelection === false must NOT cancel insert.
    selState.selectionStart = [{Class: paraObj, Position: 99}];
    rt.resolveDrawing();
    await flushMicrotasks();
    rt.resolveData(0);
    await flushMicrotasks();
    assert.deepEqual(inserted, [0]);
    assert.equal(lockCalls.length, 1, 'Phase 2 calls Document_Is_SelectionLocked once right before StartAction');
    assert.equal(actionStarts.length, 1);

    // 4. Last-selection-wins and duplicate click gives single insert
    inserted.length = 0;
    const rt2 = createInsertRuntime({preloadDrawing: true});
    class WordApi2 extends rt2.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt2.events.push(args); }
        asc_SetSilentMode() {}
        private_GetLogicDocument() { return this.WordControl && this.WordControl.m_oLogicDocument; }
    }
    WordApi2.prototype.asc_createSmartArt = rt2.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    const api2 = new WordApi2({}, 1);
    api2.isDocumentLoadComplete = true;
    api2.WordControl = {m_oLogicDocument: logicDoc};
    canEditResult = true;

    api2.asc_createSmartArt(0);
    await flushMicrotasks(2);
    api2.asc_createSmartArt(1);
    await flushMicrotasks(2);
    rt2.rejectData(0); // stale failure must not show DownloadError
    await flushMicrotasks();
    assert.equal(rt2.events.length, 0);
    rt2.resolveData(1);
    await flushMicrotasks();
    assert.deepEqual(inserted, [1]);

    // Duplicate click on type 2 produces single insert
    inserted.length = 0;
    api2.asc_createSmartArt(2);
    await flushMicrotasks(2);
    api2.asc_createSmartArt(2);
    await flushMicrotasks(2);
    rt2.resolveData(2);
    await flushMicrotasks();
    assert.deepEqual(inserted, [2]);

    // 5. Blocked by IsActionStarted(), asyncMethodCallback, table Type2 change, HdrFtr container switch, selectedObjects change, refreshFile
    const rt3 = createInsertRuntime({preloadDrawing: true});
    class WordApi3 extends rt3.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt3.events.push(args); }
        asc_SetSilentMode() {}
        private_GetLogicDocument() { return this.WordControl && this.WordControl.m_oLogicDocument; }
    }
    WordApi3.prototype.asc_createSmartArt = rt3.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    const api3 = new WordApi3({}, 1);
    api3.isDocumentLoadComplete = true;
    api3.WordControl = {m_oLogicDocument: logicDoc};

    // Active action started mid-flight
    inserted.length = 0;
    api3.asc_createSmartArt(0);
    await flushMicrotasks(2);
    actionStarted = true;
    rt3.resolveData(0);
    await flushMicrotasks();
    assert.deepEqual(inserted, []);
    actionStarted = false;

    // asyncMethodCallback set mid-flight
    api3.asc_createSmartArt(1);
    await flushMicrotasks(2);
    api3.asyncMethodCallback = noop;
    rt3.resolveData(1);
    await flushMicrotasks();
    assert.deepEqual(inserted, []);
    api3.asyncMethodCallback = undefined;

    // Table Type2 change mid-flight (isSelection = true)
    const rt4 = createInsertRuntime({preloadDrawing: true});
    class WordApi4 extends rt4.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt4.events.push(args); }
        asc_SetSilentMode() {}
        private_GetLogicDocument() { return this.WordControl && this.WordControl.m_oLogicDocument; }
    }
    WordApi4.prototype.asc_createSmartArt = rt4.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    const api4 = new WordApi4({}, 1);
    api4.isDocumentLoadComplete = true;
    api4.WordControl = {m_oLogicDocument: logicDoc};
    selState = {
        docPosType: 0,
        isSelection: true,
        curPos: [{Class: tableObj, Position: 0, Type: 1, Type2: 1}],
        selectionStart: [{Class: tableObj, Position: 0, Type: 1, Type2: 1}],
        selectionEnd: [{Class: tableObj, Position: 0, Type: 1, Type2: 1}]
    };
    api4.asc_createSmartArt(0);
    await flushMicrotasks(2);
    selState.selectionEnd = [{Class: tableObj, Position: 0, Type: 1, Type2: 2}];
    rt4.resolveData(0);
    await flushMicrotasks();
    assert.deepEqual(inserted, [], 'Type2 change on selectionEnd must cancel insert');

    // HdrFtr container switch mid-flight
    selState = {docPosType: 0x02, isSelection: false, curPos: [{Class: paraObj, Position: 0}]};
    hdr1DocPosType = 0;
    curHdr = {Get_DocumentContent: () => hdrContent1};
    api4.asc_createSmartArt(1);
    await flushMicrotasks(2);
    curHdr = {Get_DocumentContent: () => hdrContent2};
    rt4.resolveData(1);
    await flushMicrotasks();
    assert.deepEqual(inserted, [], 'header/footer switch must cancel insert');

    // containerDocPosType change mid-flight (same hdrContent1, inner DocPosType changes from text to drawing)
    const rt4b = createInsertRuntime({preloadDrawing: true});
    class WordApi4b extends rt4b.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt4b.events.push(args); }
        asc_SetSilentMode() {}
        private_GetLogicDocument() { return this.WordControl && this.WordControl.m_oLogicDocument; }
    }
    WordApi4b.prototype.asc_createSmartArt = rt4b.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    const api4b = new WordApi4b({}, 1);
    api4b.isDocumentLoadComplete = true;
    api4b.WordControl = {m_oLogicDocument: logicDoc};

    selState = {docPosType: 0x02, isSelection: false, curPos: [{Class: paraObj, Position: 0}]};
    hdr1DocPosType = 0;
    curHdr = {Get_DocumentContent: () => hdrContent1};
    api4b.asc_createSmartArt(0);
    await flushMicrotasks(2);
    hdr1DocPosType = 0x03;
    rt4b.resolveData(0);
    await flushMicrotasks();
    assert.deepEqual(inserted, [], 'containerDocPosType change mid-flight must cancel insert');
    hdr1DocPosType = 0;

    // Throwing getSelectionInfo() must fail cleanly with no request, no insert, and no DownloadError
    selState = {docPosType: 0, isSelection: false, curPos: [{Class: paraObj, Position: 0}]};
    const reqIdBeforeThrow = api4b._smartArtInsertRequestId;
    const dataCallsBeforeThrow = rt4b.dataCalls.length;
    selInfoThrows = true;
    assert.doesNotThrow(() => api4b.asc_createSmartArt(1));
    await flushMicrotasks();
    selInfoThrows = false;
    assert.equal(api4b._smartArtInsertRequestId, reqIdBeforeThrow, 'throwing getSelectionInfo must not bump requestId');
    assert.equal(rt4b.dataCalls.length, dataCallsBeforeThrow, 'throwing getSelectionInfo must not start GET');
    assert.deepEqual(inserted, []);
    assert.equal(rt4b.events.length, 0);

    // Empty Content must block insert at start (no requestId bump, no GET, no DownloadError) and mid-flight
    const reqIdBeforeEmpty = api4b._smartArtInsertRequestId;
    const dataCallsBeforeEmpty = rt4b.dataCalls.length;
    logicDoc.Content = [];
    api4b.asc_createSmartArt(1);
    await flushMicrotasks();
    logicDoc.Content = [paraObj];
    assert.equal(api4b._smartArtInsertRequestId, reqIdBeforeEmpty, 'empty Content must not bump requestId');
    assert.equal(rt4b.dataCalls.length, dataCallsBeforeEmpty, 'empty Content must not start GET');
    assert.deepEqual(inserted, []);
    assert.equal(rt4b.events.length, 0);

    api4b.asc_createSmartArt(1);
    await flushMicrotasks(2);
    logicDoc.Content = [];
    rt4b.resolveData(1);
    await flushMicrotasks();
    logicDoc.Content = [paraObj];
    assert.deepEqual(inserted, [], 'empty Content mid-flight must cancel insert');
    assert.equal(rt4b.events.length, 0);

    // DrawingObjects selectedObjects, majorParaDrawing, and targetDocContent changes mid-flight
    selState = {docPosType: 0, isSelection: false, curPos: [{Class: paraObj, Position: 0}]};
    const dObjA = {id: 'a'};
    const dObjB = {id: 'b'};
    const dObjC = {id: 'c'};
    selectedObjects = [dObjA, dObjB];
    api4.asc_createSmartArt(2);
    await flushMicrotasks(2);
    selectedObjects = [dObjA, dObjC];
    rt4.resolveData(2);
    await flushMicrotasks();
    assert.deepEqual(inserted, [], 'selectedObjects change must cancel insert');
    selectedObjects = [];

    const rt4c = createInsertRuntime({preloadDrawing: true});
    class WordApi4c extends rt4c.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt4c.events.push(args); }
        asc_SetSilentMode() {}
        private_GetLogicDocument() { return this.WordControl && this.WordControl.m_oLogicDocument; }
    }
    WordApi4c.prototype.asc_createSmartArt = rt4c.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    const api4c = new WordApi4c({}, 1);
    api4c.isDocumentLoadComplete = true;
    api4c.WordControl = {m_oLogicDocument: logicDoc};

    majorParaDrawing = {id: 'pd1'};
    api4c.asc_createSmartArt(0);
    await flushMicrotasks(2);
    majorParaDrawing = {id: 'pd2'};
    rt4c.resolveData(0);
    await flushMicrotasks();
    assert.deepEqual(inserted, [], 'majorParaDrawing change mid-flight must cancel insert');
    majorParaDrawing = null;

    targetDocContent = {id: 'tdc1'};
    api4c.asc_createSmartArt(1);
    await flushMicrotasks(2);
    targetDocContent = {id: 'tdc2'};
    rt4c.resolveData(1);
    await flushMicrotasks();
    assert.deepEqual(inserted, [], 'targetDocContent change mid-flight must cancel insert');
    targetDocContent = null;

    // refreshFile / _abortPendingDocumentLoad invalidates in-flight insert and suppresses DownloadError
    const rt5 = createInsertRuntime({preloadDrawing: true});
    class WordApi5 extends rt5.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt5.events.push(args); }
        asc_SetSilentMode() {}
        private_GetLogicDocument() { return this.WordControl && this.WordControl.m_oLogicDocument; }
    }
    WordApi5.prototype.asc_createSmartArt = rt5.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    const api5 = new WordApi5({}, 1);
    api5.isDocumentLoadComplete = true;
    api5.WordControl = {m_oLogicDocument: logicDoc};
    api5.asc_createSmartArt(0);
    await flushMicrotasks(2);
    api5._abortPendingDocumentLoad(false);
    rt5.rejectData(0);
    await flushMicrotasks();
    assert.equal(rt5.events.length, 0, 'abort/refreshFile must suppress DownloadError for stale request');
});

test('Excel asc_createSmartArt: sheet protection before History.Create_NewPoint, edit mode, global lock, and sheet switch', async () => {
    const rt = createInsertRuntime({preloadDrawing: true});
    const inserted = [];
    let editable = true;
    let globalLock = false;
    let cellEditMode = false;
    let objectsProtected = false;
    const sheet1Model = {getSheetProtection: t => t === 1 && objectsProtected};
    const sheet2Model = {getSheetProtection: () => false};
    const drawingObjects1 = {getWorksheet: () => ({model: sheet1Model, setSelectionShape: noop}), sendGraphicObjectProps: noop};
    const drawingObjects2 = {getWorksheet: () => ({model: sheet2Model, setSelectionShape: noop}), sendGraphicObjectProps: noop};
    let activeDrawingObjects = drawingObjects1;
    const drawingDocument = {id: 'wb1'};
    const controller = {
        clearTrackObjects: noop,
        clearPreTrackObjects: noop,
        updateOverlay: noop,
        changeCurrentState: noop,
        updateSelectionState: noop,
        checkChartTextSelection: noop,
        resetSelection: noop,
        startRecalculate: noop
    };

    class CellApi extends rt.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt.events.push(args); }
        canEdit() { return editable; }
        asc_getCellEditMode() { return cellEditMode; }
        getGraphicController() { return controller; }
        getDrawingObjects() { return activeDrawingObjects; }
        getDrawingDocument() { return drawingDocument; }
    }
    CellApi.prototype.asc_createSmartArt = rt.loadProtoMethod('cell/api.js', 'spreadsheet_api.prototype.', 'asc_createSmartArt');
    CellApi.prototype._createSmartArt = function (oSmartArt) { inserted.push(oSmartArt.filledType); };

    const api = new CellApi({}, 2);
    api.isDocumentLoadComplete = true;
    api.collaborativeEditing = {getGlobalLock: () => globalLock};

    // 1. Protected sheet, non-editable mode, and global lock block at start without GET or History.Create_NewPoint
    objectsProtected = true;
    api.asc_createSmartArt(0);
    await flushMicrotasks();
    assert.equal(rt.dataCalls.length, 0);
    assert.equal(rt.historyPoints.length, 0);
    assert.equal(inserted.length, 0);
    objectsProtected = false;

    editable = false;
    api.asc_createSmartArt(0);
    await flushMicrotasks();
    assert.equal(rt.dataCalls.length, 0, 'canEdit() === false must block at start without GET');
    assert.equal(rt.historyPoints.length, 0);
    assert.equal(rt.events.length, 0);
    editable = true;

    globalLock = true;
    api.asc_createSmartArt(0);
    await flushMicrotasks();
    assert.equal(rt.dataCalls.length, 0, 'collaborativeEditing.getGlobalLock() === true must block at start without GET');
    assert.equal(rt.historyPoints.length, 0);
    assert.equal(rt.events.length, 0);
    globalLock = false;

    // 2. Sheet becomes protected mid-flight -> no History.Create_NewPoint, no insert
    api.asc_createSmartArt(0);
    await flushMicrotasks(2);
    objectsProtected = true;
    rt.resolveData(0);
    await flushMicrotasks();
    assert.equal(rt.historyPoints.length, 0, 'protected sheet must block before History.Create_NewPoint');
    assert.equal(inserted.length, 0);
    objectsProtected = false;

    // 3. Sheet switch, cell edit mode, loss of edit rights, and global lock mid-flight block insert and suppress DownloadError
    api.asc_createSmartArt(1);
    await flushMicrotasks(2);
    activeDrawingObjects = drawingObjects2;
    rt.rejectData(1);
    await flushMicrotasks();
    assert.equal(rt.events.length, 0);
    activeDrawingObjects = drawingObjects1;

    api.asc_createSmartArt(2);
    await flushMicrotasks(2);
    cellEditMode = true;
    rt.resolveData(2);
    await flushMicrotasks();
    assert.equal(rt.historyPoints.length, 0);
    cellEditMode = false;

    const rtMid = createInsertRuntime({preloadDrawing: true});
    class CellApiMid extends rtMid.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rtMid.events.push(args); }
        canEdit() { return editable; }
        asc_getCellEditMode() { return cellEditMode; }
        getGraphicController() { return controller; }
        getDrawingObjects() { return activeDrawingObjects; }
        getDrawingDocument() { return drawingDocument; }
    }
    CellApiMid.prototype.asc_createSmartArt = rtMid.loadProtoMethod('cell/api.js', 'spreadsheet_api.prototype.', 'asc_createSmartArt');
    CellApiMid.prototype._createSmartArt = function (oSmartArt) { inserted.push(oSmartArt.filledType); };
    const apiMid = new CellApiMid({}, 2);
    apiMid.isDocumentLoadComplete = true;
    apiMid.collaborativeEditing = {getGlobalLock: () => globalLock};

    apiMid.asc_createSmartArt(0);
    await flushMicrotasks(2);
    editable = false;
    rtMid.resolveData(0);
    await flushMicrotasks();
    assert.equal(rtMid.historyPoints.length, 0, 'loss of edit rights mid-flight must block before History.Create_NewPoint');
    assert.equal(inserted.length, 0);
    editable = true;

    apiMid.asc_createSmartArt(1);
    await flushMicrotasks(2);
    editable = false;
    rtMid.rejectData(1);
    await flushMicrotasks();
    assert.equal(rtMid.events.length, 0, 'loss of edit rights mid-flight must suppress DownloadError');
    editable = true;

    apiMid.asc_createSmartArt(2);
    await flushMicrotasks(2);
    globalLock = true;
    rtMid.resolveData(2);
    await flushMicrotasks();
    assert.equal(rtMid.historyPoints.length, 0, 'globalLock mid-flight must block before History.Create_NewPoint');
    assert.equal(inserted.length, 0);
    globalLock = false;

    // 4. Valid insert creates history point and inserts
    const rtOk = createInsertRuntime({preloadDrawing: true});
    class CellApiOk extends rtOk.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rtOk.events.push(args); }
        canEdit() { return true; }
        asc_getCellEditMode() { return false; }
        getGraphicController() { return controller; }
        getDrawingObjects() { return drawingObjects1; }
        getDrawingDocument() { return drawingDocument; }
    }
    CellApiOk.prototype.asc_createSmartArt = rtOk.loadProtoMethod('cell/api.js', 'spreadsheet_api.prototype.', 'asc_createSmartArt');
    CellApiOk.prototype._createSmartArt = function (oSmartArt) { inserted.push(oSmartArt.filledType); };
    const apiOk = new CellApiOk({}, 2);
    apiOk.isDocumentLoadComplete = true;
    apiOk.collaborativeEditing = {getGlobalLock: () => false};
    apiOk.asc_createSmartArt(0);
    await flushMicrotasks(2);
    rtOk.resolveData(0);
    await flushMicrotasks();
    assert.equal(rtOk.historyPoints.length, 1);
    assert.deepEqual(inserted, [0]);
});

test('PowerPoint asc_createSmartArt: 0 slides safety, ribbon vs placeholder lock discipline, strict lock no fallback, and no askLock on 503', async () => {
    const rt = createInsertRuntime({preloadDrawing: true});
    const replaced = [];
    const added = [];
    const lockChecks = [];
    const controller = {
        clearTrackObjects: noop,
        clearPreTrackObjects: noop,
        updateOverlay: noop,
        changeCurrentState: noop,
        updateSelectionState: noop,
        checkChartTextSelection: noop,
        resetSelection: noop,
        startRecalculate: noop
    };

    let emptyPh = true;
    const phObj = {
        id: 'ph1',
        x: 10,
        y: 20,
        extX: 200,
        extY: 100,
        isEmptyPlaceholder: () => emptyPh
    };
    rt.AscCommon.g_oTableId._map.set('ph1', phObj);

    const slide1 = {
        deleteLock: {Lock: {Type: 0, Get_Type() { return this.Type; }}},
        cSld: {spTree: [phObj]},
        replaceSp(oldObj, newObj) { replaced.push([oldObj, newObj.filledType]); },
        addToSpTreeToPos(_pos, newObj) { added.push(newObj.filledType); },
        sendGraphicObjectProps: noop
    };

    let currentSlide = undefined; // 0 slides initially!
    let focusOnNotes = false;
    let canEdit = true;
    let phLocked = false;
    const logicDoc = {
        GetCurrentSlide: () => currentSlide,
        IsFocusOnNotes() {
            // Mirrors real CPresentation.prototype.IsFocusOnNotes() throwing when currentSlide is undefined
            if (!currentSlide) throw new TypeError('Cannot read properties of undefined (reading notes)');
            return focusOnNotes;
        },
        CanEdit: () => canEdit,
        Document_Is_SelectionLocked(type, _a, _b, objs) {
            lockChecks.push({type, objs, historyCountAtCall: rt.historyPoints.length});
            return phLocked;
        }
    };

    class SlideApi extends rt.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt.events.push(args); }
        getLogicDocument() { return logicDoc; }
        getGraphicController() { return controller; }
        getDrawingObjects() { return currentSlide; }
    }
    SlideApi.prototype.asc_createSmartArt = rt.loadProtoMethod('slide/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    SlideApi.prototype._createSmartArt = rt.loadProtoMethod('slide/api.js', 'asc_docs_api.prototype.', '_createSmartArt');

    const api = new SlideApi({}, 3);
    api.isDocumentLoadComplete = true;
    api.WordControl = {m_oLogicDocument: logicDoc, m_oDrawingDocument: {}, m_bIsMouseLock: true};

    // 1. 0 slides: must NOT throw TypeError from IsFocusOnNotes(), must NOT start GET
    assert.doesNotThrow(() => api.asc_createSmartArt(0));
    assert.equal(rt.dataCalls.length, 0);

    // 2. Placeholder HTTP 503: releases m_bIsMouseLock immediately, NEVER calls Document_Is_SelectionLocked, emits DownloadError
    currentSlide = slide1;
    api.WordControl.m_bIsMouseLock = true;
    api.asc_createSmartArt(0, {id: 'ph1'});
    assert.equal(api.WordControl.m_bIsMouseLock, false, 'm_bIsMouseLock must be released immediately');
    await flushMicrotasks(2);
    rt.rejectData(0);
    await flushMicrotasks();
    assert.equal(lockChecks.length, 0, '503 failure must NEVER call Document_Is_SelectionLocked');
    assert.deepEqual(rt.events, [['asc_onError', 2, 0]]);
    rt.events.length = 0;

    // 3. Strict lock on placeholder: Document_Is_SelectionLocked called ONCE before Create_NewPoint, NO fallback to addToSpTreeToPos
    phLocked = true;
    api.asc_createSmartArt(1, {id: 'ph1'});
    await flushMicrotasks(2);
    rt.resolveData(1);
    await flushMicrotasks();
    assert.equal(lockChecks.length, 1);
    assert.equal(lockChecks[0].historyCountAtCall, 0, 'lock check must happen before History.Create_NewPoint');
    assert.equal(rt.historyPoints.length, 0, 'locked placeholder must not create a history point');
    assert.equal(replaced.length, 0);
    assert.equal(added.length, 0, 'locked placeholder must NEVER fall back to addToSpTreeToPos');

    // 4. Unlocked placeholder: single Document_Is_SelectionLocked call strictly before Create_NewPoint + replaceSp
    phLocked = false;
    lockChecks.length = 0;
    api.asc_createSmartArt(2, {id: 'ph1'});
    await flushMicrotasks(2);
    rt.resolveData(2);
    await flushMicrotasks();
    assert.equal(lockChecks.length, 1, 'Document_Is_SelectionLocked must be called exactly once (no duplicate in _createSmartArt)');
    assert.equal(lockChecks[0].historyCountAtCall, 0);
    assert.equal(rt.historyPoints.length, 1);
    assert.deepEqual(replaced, [[phObj, 2]]);
    assert.equal(added.length, 0);

    // Placeholder becoming non-empty or removed from spTree mid-flight must cancel without Document_Is_SelectionLocked
    const rtPhStale = createInsertRuntime({preloadDrawing: true});
    const staleLockChecks = [];
    let staleEmpty = true;
    const stalePh = {id: 'ph2', x: 0, y: 0, extX: 100, extY: 100, isEmptyPlaceholder: () => staleEmpty};
    rtPhStale.AscCommon.g_oTableId._map.set('ph2', stalePh);
    const staleSlide = {
        deleteLock: {Lock: {Type: 0, Get_Type() { return this.Type; }}},
        cSld: {spTree: [stalePh]},
        replaceSp: noop,
        addToSpTreeToPos: noop,
        sendGraphicObjectProps: noop
    };
    const staleDoc = {
        GetCurrentSlide: () => staleSlide,
        IsFocusOnNotes: () => false,
        CanEdit: () => true,
        Document_Is_SelectionLocked() { staleLockChecks.push(1); return false; }
    };
    class StaleSlideApi extends rtPhStale.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rtPhStale.events.push(args); }
        getLogicDocument() { return staleDoc; }
        getGraphicController() { return controller; }
        getDrawingObjects() { return staleSlide; }
    }
    StaleSlideApi.prototype.asc_createSmartArt = rtPhStale.loadProtoMethod('slide/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    StaleSlideApi.prototype._createSmartArt = rtPhStale.loadProtoMethod('slide/api.js', 'asc_docs_api.prototype.', '_createSmartArt');
    const staleApi = new StaleSlideApi({}, 3);
    staleApi.isDocumentLoadComplete = true;
    staleApi.WordControl = {m_oLogicDocument: staleDoc, m_oDrawingDocument: {}};

    staleApi.asc_createSmartArt(0, {id: 'ph2'});
    await flushMicrotasks(2);
    staleEmpty = false;
    rtPhStale.resolveData(0);
    await flushMicrotasks();
    assert.equal(staleLockChecks.length, 0, 'non-empty placeholder must cancel in Phase 1 before Document_Is_SelectionLocked');
    staleEmpty = true;

    staleApi.asc_createSmartArt(1, {id: 'ph2'});
    await flushMicrotasks(2);
    staleSlide.cSld.spTree = [];
    rtPhStale.resolveData(1);
    await flushMicrotasks();
    assert.equal(staleLockChecks.length, 0, 'removed placeholder must cancel in Phase 1 before Document_Is_SelectionLocked');

    // 5. Ribbon path (no placeholder): inserts via addToSpTreeToPos and NEVER calls Document_Is_SelectionLocked
    const rtRibbon = createInsertRuntime({preloadDrawing: true});
    const ribbonAdded = [];
    const ribbonLockChecks = [];
    const ribbonSlide = {
        deleteLock: {Lock: {Type: 0, Get_Type() { return this.Type; }}},
        cSld: {spTree: []},
        replaceSp: noop,
        addToSpTreeToPos(_pos, newObj) { ribbonAdded.push(newObj.filledType); },
        sendGraphicObjectProps: noop
    };
    const ribbonDoc = {
        GetCurrentSlide: () => ribbonSlide,
        IsFocusOnNotes: () => false,
        CanEdit: () => true,
        Document_Is_SelectionLocked() { ribbonLockChecks.push(1); return false; }
    };
    class RibbonSlideApi extends rtRibbon.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rtRibbon.events.push(args); }
        getLogicDocument() { return ribbonDoc; }
        getGraphicController() { return controller; }
        getDrawingObjects() { return ribbonSlide; }
    }
    RibbonSlideApi.prototype.asc_createSmartArt = rtRibbon.loadProtoMethod('slide/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    RibbonSlideApi.prototype._createSmartArt = rtRibbon.loadProtoMethod('slide/api.js', 'asc_docs_api.prototype.', '_createSmartArt');
    const ribbonApi = new RibbonSlideApi({}, 3);
    ribbonApi.isDocumentLoadComplete = true;
    ribbonApi.WordControl = {m_oLogicDocument: ribbonDoc, m_oDrawingDocument: {}};

    // Slide locked for deletion by another user blocks insert
    ribbonSlide.deleteLock.Lock.Type = 1; // kLockTypeOther
    ribbonApi.asc_createSmartArt(0);
    await flushMicrotasks();
    assert.equal(rtRibbon.dataCalls.length, 0);

    // Unlocked slide allows ribbon insert without Document_Is_SelectionLocked
    ribbonSlide.deleteLock.Lock.Type = 0;
    ribbonApi.asc_createSmartArt(0);
    await flushMicrotasks(2);
    rtRibbon.resolveData(0);
    await flushMicrotasks();
    assert.equal(ribbonLockChecks.length, 0, 'ribbon path must not call Document_Is_SelectionLocked([oPh])');
    assert.deepEqual(ribbonAdded, [0]);
});

test('PDF asc_createSmartArt: viewer mode, page change, deleteLock, global lock, missing pagesInfo, and independence from Word', async () => {
    const rt = createInsertRuntime({preloadDrawing: true});
    const added = [];
    let canEdit = true;
    let deleteLock = false;
    let globalLock = false;
    const page0 = {IsDeleteLock: () => deleteLock};
    const page1 = {IsDeleteLock: () => false};
    const viewer = {
        currentPage: 0,
        pagesInfo: {pages: [page0, page1]}
    };
    const pdfDoc = {
        CanEdit: () => canEdit,
        CollaborativeEditing: {Get_GlobalLock: () => globalLock},
        GetPageInfo: idx => viewer.pagesInfo.pages[idx],
        DoAction(fn) { fn(); },
        AddSmartArt(type, ph, page) { added.push({type, ph, page}); }
    };

    // Simulate PDFEditorApi inheriting from Word's DocumentEditorApi
    class FakeWordApi extends rt.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rt.events.push(args); }
    }
    FakeWordApi.prototype.asc_createSmartArt = rt.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');

    class PdfApi extends FakeWordApi {
        getDocumentRenderer() { return this._viewer; }
        getPDFDoc() { return this._doc; }
    }
    PdfApi.prototype.asc_createSmartArt = rt.loadProtoMethod('pdf/api.js', 'PDFEditorApi.prototype.', 'asc_createSmartArt');

    const api = new PdfApi({}, 4);
    api.isDocumentLoadComplete = true;
    api.isPdfViewer = true;
    api._viewer = viewer;
    api._doc = pdfDoc;

    // 1. Viewer mode, CanEdit() === false, and globalLock block at start without GET; placeholder still releases mouse lock
    api.WordControl = {m_bIsMouseLock: true};
    api.asc_createSmartArt(0, {id: 'pdfPh'});
    await flushMicrotasks();
    assert.equal(api.WordControl.m_bIsMouseLock, false, 'PDF placeholder must release m_bIsMouseLock immediately');
    assert.equal(rt.dataCalls.length, 0);
    assert.equal(rt.events.length, 0);

    api.isPdfViewer = false;
    canEdit = false;
    api.asc_createSmartArt(0);
    await flushMicrotasks();
    assert.equal(rt.dataCalls.length, 0, 'PDF CanEdit() === false must block at start without GET');
    canEdit = true;

    globalLock = true;
    api.asc_createSmartArt(0);
    await flushMicrotasks();
    assert.equal(rt.dataCalls.length, 0, 'PDF Get_GlobalLock() === true must block at start without GET');
    globalLock = false;

    // 2. Missing pagesInfo does not throw
    viewer.pagesInfo = null;
    assert.doesNotThrow(() => api.asc_createSmartArt(0));
    assert.equal(rt.dataCalls.length, 0);
    viewer.pagesInfo = {pages: [page0, page1]};

    // 3. Page switch mid-flight cancels insert and suppresses DownloadError
    api.asc_createSmartArt(0);
    await flushMicrotasks(2);
    viewer.currentPage = 1;
    rt.rejectData(0);
    await flushMicrotasks();
    assert.equal(rt.events.length, 0);
    viewer.currentPage = 0;

    // 4. Page deleteLock, loss of CanEdit(), and globalLock mid-flight cancel insert without DownloadError
    api.asc_createSmartArt(1);
    await flushMicrotasks(2);
    deleteLock = true;
    rt.resolveData(1);
    await flushMicrotasks();
    assert.equal(added.length, 0);
    deleteLock = false;

    const rtPdfMid = createInsertRuntime({preloadDrawing: true});
    class FakeWordApiMid extends rtPdfMid.AscCommon.baseEditorsApi {
        initDefaultShortcuts() {}
        initCollaborativeEditing() {}
        sendEvent(...args) { rtPdfMid.events.push(args); }
    }
    FakeWordApiMid.prototype.asc_createSmartArt = rtPdfMid.loadProtoMethod('word/api.js', 'asc_docs_api.prototype.', 'asc_createSmartArt');
    class PdfApiMid extends FakeWordApiMid {
        getDocumentRenderer() { return this._viewer; }
        getPDFDoc() { return this._doc; }
    }
    PdfApiMid.prototype.asc_createSmartArt = rtPdfMid.loadProtoMethod('pdf/api.js', 'PDFEditorApi.prototype.', 'asc_createSmartArt');
    const apiMid = new PdfApiMid({}, 4);
    apiMid.isDocumentLoadComplete = true;
    apiMid.isPdfViewer = false;
    apiMid._viewer = viewer;
    apiMid._doc = pdfDoc;
    apiMid.WordControl = {m_bIsMouseLock: true};

    apiMid.asc_createSmartArt(0, {id: 'pdfPh2'});
    assert.equal(apiMid.WordControl.m_bIsMouseLock, false, 'PDF placeholder must release m_bIsMouseLock while GET is pending');
    await flushMicrotasks(2);
    canEdit = false;
    rtPdfMid.resolveData(0);
    await flushMicrotasks();
    assert.equal(added.length, 0, 'PDF loss of CanEdit() mid-flight must cancel insert');
    canEdit = true;

    apiMid.asc_createSmartArt(1);
    await flushMicrotasks(2);
    canEdit = false;
    rtPdfMid.rejectData(1);
    await flushMicrotasks();
    assert.equal(rtPdfMid.events.length, 0, 'PDF loss of CanEdit() mid-flight must suppress DownloadError');
    canEdit = true;

    apiMid.asc_createSmartArt(2);
    await flushMicrotasks(2);
    globalLock = true;
    rtPdfMid.resolveData(2);
    await flushMicrotasks();
    assert.equal(added.length, 0, 'PDF Get_GlobalLock() mid-flight must cancel insert');
    globalLock = false;

    // 5. Valid PDF insert works and does not touch Word's WordControl/m_oLogicDocument
    api.WordControl = null;
    api.asc_createSmartArt(2);
    await flushMicrotasks(2);
    rt.resolveData(2);
    await flushMicrotasks();
    assert.deepEqual(added, [{type: 2, ph: undefined, page: 0}]);
});
