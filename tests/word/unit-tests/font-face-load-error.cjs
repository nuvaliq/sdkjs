const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {test} = require('node:test');
const vm = require('node:vm');

function fixture() {
    const events = [];
    const logs = [];
    const fonts = {};
    const common = {AscBrowser: {}, CGrRFonts: class {}, CFontSetup: class {}};
    common.sendClientLog = (...args) => logs.push(args);
    const context = vm.createContext({
        AscFonts: fonts, AscCommon: common,
        Asc: {
            editor: {sendEvent: (...args) => events.push(args)},
            c_oAscError: {ID: {LoadingFontError: -26, ConvertationOpenError: -3}, Level: {Critical: -1}}
        }
    });
    context.window = context;
    function load(file) {
        const source = fs.readFileSync(path.resolve(__dirname, '../../..', file), 'utf8');
        vm.runInContext(source, context, {filename: file});
    }
    load('common/libfont/map.js');
    load('common/Drawings/Externals.js');
    fonts.CGlyphString = class {};
    load('common/libfont/manager.js');
    load('common/libfont/textmeasurer.js');
    context.g_fontApplication = fonts.g_fontApplication;

    const files = [];
    const faces = new Map();
    fonts.g_font_infos = [];
    common.g_font_loader = {fontFiles: files};
    for (const name of ['Document Font', 'Arial', 'OpenSymbol', 'Wingdings']) {
        const index = files.length;
        const file = new fonts.CFontFileLoader(name);
        file.SetStreamIndex(index);
        file.Status = 0;
        files.push(file);
        fonts.g_font_infos.push(new fonts.CFontInfo(name, index, index, 0, -1, -1, -1, -1, -1, -1));
        fonts.g_map_font_index[name] = index;
        fonts.g_fontApplication.FontPickerMap[name] = {m_wsFontName: name};
    }
    const measurer = common.g_oTextMeasurer;
    const manager = measurer.m_oManager;
    const attempts = [];
    manager.m_oFontsCache = {
        LockFont(stream, id) {
            attempts.push(id);
            return stream >= 0 ? faces.get(id) || null : null;
        }
    };
    manager.m_oGlyphString.ResetCTM = () => {};
    manager.SetTextMatrix = () => {};
    function allow(name) {
        const face = {
            m_pFaceInfo: {family_name: name}, GetGIDByUnicode: () => 1, SetSizeAndDpi() {}, SetNeedBold() {}, SetNeedItalic() {},
            SetStringGID() {}, SetCharSpacing() {}, CheckHintsSupport() {}
        };
        faces.set(name, face);
        return face;
    }
    return {allow, files, attempts, events, logs, measurer, fonts, common, context, load};
}

function documentShaper(f, fontName = 'Document Font') {
    f.context.AscWord = {fontslot_None: -1};
    f.fonts.HB_AppendToString = () => {};
    f.fonts.HB_DIRECTION = {HB_DIRECTION_LTR: 0};
    f.fonts.HB_SCRIPT = {HB_SCRIPT_INHERITED: -2};
    f.load('common/libfont/textshaper.js');
    const shaper = new f.fonts.CTextShaper();
    shaper.GetTextScript = () => 1;
    shaper.GetDirection = () => 0;
    shaper.GetFontSlot = () => 0;
    shaper.GetFontInfo = () => ({Name: fontName, Style: 0, Size: 12});
    return shaper;
}

test('a rejected face stops text shaping before the first code point is buffered', () => {
    const f = fixture();
    f.allow('Arial');
    const shaper = documentShaper(f);
    assert.throws(() => shaper.AppendToString(65), /Document Font/);
    assert.deepEqual(f.attempts, ['Document Font']);
    assert.equal(shaper.Buffer.length, 0);
    assert.deepEqual(f.events, [['asc_onError', -26, -1]]);
});

test('text reaches the shaper with the active face when the next face is rejected', () => {
    const f = fixture();
    const previous = f.allow('Arial');
    installEditorHandlers(f);
    f.measurer.SetFontInternal('Arial', 12, 0);
    const shaper = documentShaper(f);
    const runs = [];
    f.common.FontNameMap = {GetId: () => 1};
    f.fonts.HB_StartString = f.fonts.HB_EndString = () => {};
    shaper.GetLigaturesType = () => 0;
    f.fonts.HB_ShapeString = (run, id, style, face) => runs.push([Array.from(run.Buffer), face]);
    shaper.AppendToString(65);
    shaper.AppendToString(66);
    shaper.FlushWord();
    assert.deepEqual(runs, [[[65, 66], previous]]);
    assert.equal(f.logs.length, 1);
    assert.match(f.logs[0][1], /continued/);
    assert.deepEqual(f.events, []);
    f.context.onerror('independent failure', undefined, 0, 0, new Error('independent failure'));
    assert.deepEqual(f.events, [['asc_onError', -3, -1]]);
});

test('an available face keeps the usual missing glyph picker', () => {
    const f = fixture();
    const face = f.allow('Document Font');
    const glyphFace = f.allow('Arial');
    face.GetGIDByUnicode = () => 0;
    face.Picker = {GetFontBySymbolWithSize: () => glyphFace};
    assert.equal(f.measurer.SetFontInternal('Document Font', 12, 0), face);
    assert.equal(f.measurer.GetFontBySymbol(65).Font, glyphFace);
    assert.deepEqual(f.attempts, ['Document Font']);
});

test('a glyph picker can probe a rejected candidate without raising a document error', () => {
    const f = fixture();
    f.load('common/libfont/glyphstring.js');
    f.load('common/libfont/file.js');
    f.fonts.FontPickerByCharacter = {getFontBySymbol: () => 'Document Font'};
    const source = new f.fonts.CFontFile();
    source.m_oFontManager = f.measurer.m_oManager;
    source.m_pFaceInfo = {style_name: 'Regular'};
    assert.equal(source.Picker.GetFontBySymbol(source, 65), null);
    assert.deepEqual(f.attempts, ['Document Font']);
    assert.deepEqual(f.events, []);
    assert.deepEqual(f.logs, []);
});

test('each rejected file and face is logged once, with one critical error per opening', () => {
    const f = fixture();
    f.files[0].Id = 'collection.ttc';
    f.context.fontslot_ASCII = 0;
    f.measurer.m_oGrFonts.Ascii = {Name: 'Document Font', Index: 0};
    f.measurer.m_oTextPr = {FontSize: 12};
    const info = f.fonts.g_font_infos[0];
    info.indexB = info.indexR;
    info.faceIndexB = 2;
    const shaper = documentShaper(f, 'Arial');
    for (let i = 0; i < 3; i++) {
        f.measurer.SetFontSlot(0);
        f.measurer.SetFontInternal(info.Name, 14, 1);
        assert.throws(() => shaper.AppendToString(65), /Arial/);
    }
    assert.equal(f.attempts.length, 9);
    assert.deepEqual(f.events, [['asc_onError', -26, -1]]);
    assert.deepEqual(f.logs.map(entry => entry[1]), [
        'Cannot open font Document Font (file collection.ttc, face 0): no active font',
        'Cannot open font Document Font (file collection.ttc, face 2): no active font',
        'Cannot open font Arial (file Arial, face 0): no active font',
        'Cannot shape text with font Arial: blocked'
    ]);
});

test('reopening a document reports the same rejected face once in each generation', () => {
    const f = fixture();
    const editor = f.context.Asc.editor;
    const shaper = documentShaper(f, 'Arial');
    for (const generation of [0, 1]) {
        editor.documentLoadGeneration = generation;
        for (let attempt = 0; attempt < 2; attempt++)
            assert.throws(() => shaper.AppendToString(65), /Arial/);
        assert.equal(f.events.length, generation + 1);
        assert.deepEqual(f.events[generation], ['asc_onError', -26, -1]);
        assert.deepEqual(f.logs.at(-1), ['error', 'Cannot shape text with font Arial: blocked', editor]);
        assert.equal(f.logs.filter(entry => /blocked/.test(entry[1])).length, generation + 1);
    }
    // The measurer keeps its setup between openings, as on the base, so the file refusal is logged once.
    assert.deepEqual(f.logs[0], ['error', 'Cannot open font Arial (file Arial, face 0): no active font', editor]);
    assert.equal(f.logs.length, 3);
});

test('a thumbnail font refusal leaves the default digit width available', () => {
    const f = fixture();
    const manager = f.measurer.m_oManager;
    assert.equal(f.fonts.g_fontApplication.LoadFont('Arial', f.common.g_font_loader, manager, 12, 0, 96, 96), null);
    assert.equal(manager.MeasureChar(48), undefined);
    assert.deepEqual(f.events, []);
    assert.deepEqual(f.logs.map(entry => entry[1]), ['Cannot open font Arial (file Arial, face 0): no active font']);
});

test('repeated thumbnail font refusals are logged once per opening', () => {
    const f = fixture();
    const manager = f.measurer.m_oManager;
    for (let i = 0; i < 2; i++)
        assert.equal(f.fonts.g_fontApplication.LoadFont('Arial', f.common.g_font_loader, manager, 12, 0, 96, 96), null);
    assert.deepEqual(f.attempts, ['Arial', 'Arial']);
    assert.deepEqual(f.events, []);
    assert.deepEqual(f.logs.map(entry => entry[1]), ['Cannot open font Arial (file Arial, face 0): no active font']);
});

function installEditorHandlers(f) {
    const noop = () => {};
    Object.assign(f.common, {InitOnMessage: noop, loadSdk: noop, loadChartStyles: noop,
        AscBrowser: {}, getMemoryInfo: noop});
    f.context.document = {getElementById: () => null};
    f.context.navigator = {};
    f.context.onerror = noop;
    f.context.onunhandledrejection = noop;
    f.load('common/apiBase.js');
    const api = f.context.Asc.editor;
    Object.assign(api, {_editorNameById: noop, _loadModules: noop, initBroadcastChannel: noop,
        asc_registerCallback: noop, getEditorErrorInfo: noop, isLoadFullApi: true, documentLoadGeneration: 0});
    f.common.baseEditorsApi.prototype._init.call(api);
    return noop;
}

for (const handler of ['onerror', 'onunhandledrejection']) {
    test(handler + ' logs subsequent document errors without another dialog', () => {
        const f = fixture();
        const previous = installEditorHandlers(f);
        const api = f.context.Asc.editor;
        const shaper = documentShaper(f);
        function dispatch(error) {
            if (handler === 'onerror')
                f.context.onerror(error.message, undefined, 0, 0, error);
            else
                f.context.onunhandledrejection({reason: error});
        }
        for (let i = 0; i < 2; ++i) {
            assert.throws(() => shaper.AppendToString(65), error => {
                dispatch(error);
                return /Document Font/.test(error.message);
            });
        }
        assert.equal(f.logs.length, 2);
        dispatch(new Error('layout interrupted'));
        dispatch(new Error('another failure'));
        assert.equal(f.logs.length, 4);
        assert.match(f.logs[2][1], /layout interrupted/);
        assert.match(f.logs[3][1], /another failure/);
        assert.deepEqual(f.events, [['asc_onError', -26, -1]]);
        api.documentLoadGeneration++;
        dispatch(new Error('new document failed'));
        assert.equal(f.logs.length, 5);
        assert.deepEqual(f.events[1], ['asc_onError', -3, -1]);
        assert.equal(f.context[handler], previous);
    });
}

test('both global handlers share three follow-up log entries per document load', () => {
    const f = fixture();
    installEditorHandlers(f);
    const shaper = documentShaper(f, 'Arial');
    for (const generation of [0, 1]) {
        f.context.Asc.editor.documentLoadGeneration = generation;
        const start = f.logs.length;
        assert.throws(() => shaper.AppendToString(65), /Arial/);
        for (let i = 0; i < 6; i++) {
            const error = new Error('follow-up ' + i);
            if (i % 2)
                f.context.onunhandledrejection({reason: error});
            else
                f.context.onerror(error.message, undefined, 0, 0, error);
        }
        const fontLogs = generation === 0 ? 2 : 1;
        assert.equal(f.logs.length - start, fontLogs + 3);
        for (let i = 0; i < 3; i++)
            assert.match(f.logs[start + fontLogs + i][1], new RegExp('follow-up ' + i));
        assert.equal(f.events.length, generation + 1);
    }
});

test('a recoverable refusal does not mask a later critical one for the same face', () => {
    const f = fixture();
    f.allow('Document Font');
    f.measurer.SetFontInternal('Document Font', 12, 0);
    f.measurer.SetFontInternal('Arial', 12, 0);
    f.measurer.m_oManager.m_pFont = null;
    const shaper = documentShaper(f, 'Arial');
    for (let i = 0; i < 2; i++)
        assert.throws(() => shaper.AppendToString(65), /Arial/);
    assert.deepEqual(f.events, [['asc_onError', -26, -1]]);
    assert.equal(f.logs.length, 3);
    assert.match(f.logs[0][1], /continued/);
    assert.match(f.logs[1][1], /no active font/);
    assert.match(f.logs[2][1], /blocked/);
});

test('a caught font failure during editing does not trigger a second dialog or disconnect', () => {
    const f = fixture();
    installEditorHandlers(f);
    const api = f.context.Asc.editor;
    api.isDocumentLoadComplete = true;
    api.isCoAuthoringEnable = true;
    api.asc_coAuthoringDisconnect = () => assert.fail('unexpected disconnect');
    assert.throws(() => documentShaper(f, 'Arial').AppendToString(65), /Arial/);
    f.context.onerror('layout interrupted', undefined, 0, 0, new Error('layout interrupted'));
    assert.equal(f.logs.length, 3);
    assert.match(f.logs[2][1], /layout interrupted/);
    assert.deepEqual(f.events, [['asc_onError', -26, -1]]);
});

test('a later document keeps normal error handling after a caught font failure', () => {
    const f = fixture();
    installEditorHandlers(f);
    assert.throws(() => documentShaper(f, 'Arial').AppendToString(65), /Arial/);
    f.context.Asc.editor.documentLoadGeneration++;
    f.context.onerror('document open failed', undefined, 0, 0, new Error('document open failed'));
    assert.deepEqual(f.events, [['asc_onError', -26, -1], ['asc_onError', -3, -1]]);
    assert.equal(f.logs.length, 3);
});

function wordGraphics(f, useFonts2) {
    f.context.AscCommonExcel = {};
    f.common.CGraphicsBase = function () {};
    f.common.RendererType = {Drawer: 0};
    f.common.CPen = f.common.CBrush = f.common.CMatrix = class {};
    f.common.c_oAscLockTypes = {};
    f.common.global_MatrixTransformer = {IsIdentity2: () => false};
    f.load('word/Drawing/Graphics.js');
    const graphics = new f.common.CGraphics();
    const manager = f.measurer.m_oManager;
    manager.SetTextMatrix2 = () => {};
    Object.assign(graphics, {
        IsUseFonts2: useFonts2, m_oCurFont: {},
        m_oFontManager: useFonts2 ? null : manager, m_oFontManager2: useFonts2 ? manager : null,
        m_oLastFont: {SetUpMatrix: {}}, m_oLastFont2: {SetUpMatrix: {}},
        m_oTransform: {sx: 1, sy: 1, shx: 0, shy: 0, tx: 0, ty: 0},
        m_dDpiX: 96, m_dDpiY: 96
    });
    return graphics;
}

for (const useFonts2 of [false, true]) {
    for (const method of ['SetFont', 'SetFontInternal']) {
        test(method + ' reloads Wingdings after a rejected face with IsUseFonts2=' + useFonts2, () => {
            const f = fixture();
            const graphics = wordGraphics(f, useFonts2);
            const app = f.fonts.g_fontApplication;
            const face = f.allow('OpenSymbol');
            app.FontPickerMap.Wingdings = app.FontPickerMap.OpenSymbol;
            graphics.SetFontInternal('Wingdings', 12, 0);
            if (method === 'SetFont')
                graphics.SetFont({FontFamily: {Name: 'Arial'}, FontSize: 12});
            else
                graphics.SetFontInternal('Arial', 12, 0);
            assert.equal(f.measurer.m_oManager.m_pFont, face);

            graphics.SetFontInternal('Wingdings', 12, 0);
            assert.deepEqual(f.attempts, ['OpenSymbol', 'Arial', 'OpenSymbol']);
            assert.equal(app.GetReplaceGlyph(0x71, graphics.LastFontOriginInfo.Replace), 0x2751);
        });
    }
}

function cellGraphics(f) {
    f.load('cell/graphics/DrawingContext.js');
    const graphics = Object.create(f.context.Asc.DrawingContext.prototype);
    graphics.font = {
        setName(name) { this.name = name; },
        setSize(size) { this.size = size; },
        setBold() {},
        setItalic() {},
        getName() { return this.name; },
        getSize() { return this.size; }
    };
    f.common.AscBrowser.convertToRetinaValue = value => value;
    graphics.ppiX = graphics.ppiY = 96;
    graphics.textRotated = false;
    graphics.fmgrGraphics = [f.measurer.m_oManager, null, null, f.measurer.m_oManager];
    return graphics;
}

test('a cell restores the previous face if only the drawing manager switched', () => {
    const f = fixture();
    const graphics = cellGraphics(f);
    const previous = f.allow('Document Font');
    f.allow('Arial');
    const measurement = Object.create(f.measurer.m_oManager);
    graphics.fmgrGraphics[3] = measurement;
    measurement.m_oFontsCache = {
        LockFont(stream, id) { return id === 'Document Font' ? previous : null; }
    };
    graphics.SetFontInternal('Document Font', 12, 0);
    graphics.SetFontInternal('Arial', 12, 0);
    graphics.SetFontInternal('Document Font', 12, 0);
    assert.equal(graphics.fmgrGraphics[0].m_pFont, previous);
    assert.equal(measurement.m_pFont, previous);
    graphics.SetFontInternal('Document Font', 12, 0);
    assert.deepEqual(f.attempts, ['Document Font', 'Arial', 'Document Font']);
});

test('a cell reloads Wingdings after a rejected face', () => {
    const f = fixture();
    const graphics = cellGraphics(f);
    const app = f.fonts.g_fontApplication;
    const face = f.allow('OpenSymbol');
    app.FontPickerMap.Wingdings = app.FontPickerMap.OpenSymbol;

    graphics._setFont('Wingdings', 12, 0);
    graphics._setFont('Arial', 12, 0);
    graphics._setFont('Wingdings', 12, 0);
    assert.equal(f.measurer.m_oManager.m_pFont, face);
    assert.deepEqual(f.attempts, ['OpenSymbol', 'OpenSymbol', 'Arial', 'Arial', 'OpenSymbol', 'OpenSymbol']);
});

test('a cell reports a rejected first face when font metrics are required', () => {
    const f = fixture();
    const graphics = cellGraphics(f);
    assert.doesNotThrow(() => graphics.SetFontInternal('Arial', 12, 0));
    assert.deepEqual(f.events, []);

    assert.throws(() => graphics.getFontMetrics(0),
        error => error.fontLoadErrorReported === true && /Arial/.test(error.message));
    assert.deepEqual(f.events, [['asc_onError', -26, -1]]);
    assert.deepEqual(f.logs.map(entry => entry[1]), [
        'Cannot open font Arial (file Arial, face 0): no active font',
        'Cannot shape text with font Arial: blocked'
    ]);
});

test('switching back to the main font manager preserves its Wingdings replacement', () => {
    const f = fixture();
    const graphics = wordGraphics(f, false);
    const main = graphics.m_oFontManager;
    const secondary = new f.fonts.CFontManager();
    secondary.m_oFontsCache = main.m_oFontsCache;
    secondary.m_oGlyphString.ResetCTM = () => {};
    secondary.SetTextMatrix2 = () => {};
    f.common.g_fontManager2 = secondary;
    const openSymbol = f.allow('OpenSymbol');
    const arial = f.allow('Arial');
    const app = f.fonts.g_fontApplication;
    app.FontPickerMap.Wingdings = app.FontPickerMap.OpenSymbol;
    const symbolInfo = f.fonts.g_font_infos[f.fonts.g_map_font_index.OpenSymbol];
    symbolInfo.indexB = f.fonts.g_map_font_index['Document Font'];
    symbolInfo.faceIndexB = 0;

    graphics.SetFontInternal('Wingdings', 12, 0);
    graphics.CheckUseFonts2({});
    graphics.SetFontInternal('Arial', 12, 0);
    graphics.UncheckUseFonts2();
    graphics.SetFontInternal('Wingdings', 12, 1);
    assert.deepEqual(f.attempts, ['OpenSymbol', 'Arial', 'Document Font']);
    assert.equal(main.m_pFont, openSymbol);
    assert.equal(secondary.m_pFont, arial);

    graphics.m_oContext = {setTransform() {}};
    graphics.m_oInvertFullTransform = {TransformPointX: () => 0, TransformPointY: () => 0};
    main.m_oGlyphString.m_pGlyphsBuffer = [];
    const drawn = [];
    main.LoadString4C = code => drawn.push(code);
    graphics.FillText(0, 0, 'q');
    graphics.FillText2(0, 0, 'q', 0, 10);
    graphics.FillTextCode(0, 0, 0x71);
    assert.deepEqual(drawn, [0x2751, 0x2751, 0x2751]);
});

test('a graphics object sharing the main manager keeps the Wingdings replacement after a rejected face', () => {
    const f = fixture();
    const first = wordGraphics(f, false);
    const manager = first.m_oFontManager;
    const openSymbol = f.allow('OpenSymbol');
    const app = f.fonts.g_fontApplication;
    app.FontPickerMap.Wingdings = app.FontPickerMap.OpenSymbol;
    const symbolInfo = f.fonts.g_font_infos[f.fonts.g_map_font_index.OpenSymbol];
    symbolInfo.indexB = f.fonts.g_map_font_index['Document Font'];
    symbolInfo.faceIndexB = 0;

    first.SetFontInternal('Wingdings', 12, 0);
    const second = new f.common.CGraphics();
    Object.assign(second, {
        IsUseFonts2: false, m_oCurFont: {}, m_oFontManager: manager, m_oFontManager2: null,
        m_oLastFont: {SetUpMatrix: {}}, m_oLastFont2: {SetUpMatrix: {}},
        m_oTransform: first.m_oTransform, m_dDpiX: 96, m_dDpiY: 96
    });
    second.SetFontInternal('Wingdings', 12, 1);
    assert.deepEqual(f.attempts, ['OpenSymbol', 'Document Font']);
    assert.equal(manager.m_pFont, openSymbol);

    second.m_oContext = {setTransform() {}};
    second.m_oInvertFullTransform = {TransformPointX: () => 0, TransformPointY: () => 0};
    manager.m_oGlyphString.m_pGlyphsBuffer = [];
    const drawn = [];
    manager.LoadString4C = code => drawn.push(code);
    second.FillText(0, 0, 'q');
    assert.deepEqual(drawn, [0x2751]);
});

test('numbering measurement reports a rejected first face instead of failing on missing metrics', () => {
    const f = fixture();
    f.measurer.SetFontInternal('Arial', 12, 0);
    assert.throws(() => f.measurer.MeasureCode(0x31), /Cannot shape text with font Arial: blocked/);
    assert.throws(() => f.measurer.Measure('1'), /Arial/);
    assert.deepEqual(f.events, [['asc_onError', -26, -1]]);
});

test('numbering measurement keeps working with the active face after a rejected one', () => {
    const f = fixture();
    const face = f.allow('Document Font');
    f.measurer.SetFontInternal('Document Font', 12, 0);
    f.measurer.SetFontInternal('Arial', 12, 0);
    assert.equal(f.measurer.m_oManager.m_pFont, face);
    f.measurer.m_oManager.MeasureChar = () => ({fAdvanceX: 72, oBBox: {fMinY: 0, fMaxY: 72}});
    assert.equal(f.measurer.MeasureCode(0x31).Width, 25.4);
    assert.deepEqual(f.events, []);
});
