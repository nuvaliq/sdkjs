'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.join(__dirname, '../../..');
const viewerSource = fs.readFileSync(path.join(root, 'pdf/src/viewer.js'), 'utf8');
const fileSource = fs.readFileSync(path.join(root, 'pdf/src/file.js'), 'utf8');
const rasterPixels = 128 * 1024 * 1024;

function extractFunction(source, name) {
	const start = source.indexOf('function ' + name + '(');
	assert.ok(start >= 0, name);
	let depth = 0;
	for (let i = source.indexOf('{', start); i < source.length; i++) {
		if (source[i] === '{') depth++;
		else if (source[i] === '}' && --depth === 0) return source.slice(start, i + 1);
	}
	throw new Error('unbalanced ' + name);
}

function loadFile() {
	const env = {AscCommon: {AscBrowser: {}}, AscPDF: {}, performance: {now: () => 0}};
	env.window = env;
	vm.runInNewContext(fileSource, env);
	const guard = vm.runInNewContext('(' + extractFunction(fileSource, 'guardNativeDrawing') + ')', env);
	const crash = () => vm.runInNewContext('new WebAssembly.RuntimeError("memory access out of bounds")', env);
	return {env, guard, crash};
}

function canvas(width, height) {
	const image = {width, height};
	image.toDataURL = () => 'data:image/png;base64,';
	image.getContext = () => ({canvas: image, fillRect() {}, drawImage() {}, clearRect() {}, save() {}, restore() {},
		translate() {}, rotate() {}});
	return image;
}

// The real CFile.getPage and engine guard over an engine that runs out of memory above crashPixels.
function engineFile(crashPixels = Infinity, methods = {}) {
	const {env, guard, crash} = loadFile();
	const file = env.AscViewer.createEmptyFile();
	file.pages = [{W: 612, H: 792, originIndex: 0}];
	file.isValid = () => true;
	const engine = {pages: file.pages, calls: [], warnings: [], crashPixels,
		getPagePixmap(index, width, height) {
			engine.calls.push([width, height]);
			if (width * height > engine.crashPixels) throw crash();
			return 1;
		}, unlockPageNumForFontsLoader() {}, free() {}, ...methods};
	file.nativeFile = guard(engine, () => {}, level => engine.warnings.push(level));
	engine.images = new WeakSet();
	file._pixelsToCanvas = (pixels, width, height) => {
		const image = canvas(width, height);
		engine.images.add(image);
		return image;
	};
	return {file, engine, crash};
}

// The viewport paint path of the viewer over a real file.
function screen(file) {
	const blits = [];
	const page = {W: 800, H: 600, Y: 0};
	const noop = () => {};
	const doc = {fontLoader: {isFontLoadInProgress: () => false}, UpdatePagesTransform: noop,
		GetActiveObject: () => null, UpdateInterface: noop, UpdateInterfaceTracks: noop};
	const viewer = {
		canvas: canvas(800, 600), startVisiblePage: 0, endVisiblePage: 0, file,
		drawingPages: [page], pagesInfo: {pages: [{annots: [], drawings: []}], setPainted: noop},
		Api: {getPageBackgroundColor: () => ({R: 255, G: 255, B: 255})},
		pageDetector: {getCurrentPage: () => 0}, getPDFDoc: () => doc, getPageRotate: () => 0, checkVisiblePages: noop,
		_checkFontsOnPages: () => true, isStretchPaint: () => false,
		blitPageToCtx(ctx, image) { blits.push(image); },
		updateCurrentPage: noop, _paintAnnots: noop, _paintForms: noop, _paintFormsHighlight: noop,
		_checkTargetUpdate: noop, _drawDrawingsOnCtx: noop, _drawMarkupAnnotsOnCtx: noop
	};
	const context = vm.createContext({viewer, Asc: {editor: {checkLastWork: noop}},
		AscCommon: {AscBrowser: {retinaPixelRatio: 1, convertToRetinaValue: v => Math.round(v)}, CollaborativeEditing: {},
			GlobalSkin: {}},
		document: {createElement: () => canvas(0, 0)}});
	const top = viewerSource.indexOf('(function(){') + '(function(){'.length;
	vm.runInContext(viewerSource.slice(top, viewerSource.indexOf('function CCacheManager()')), context);
	const start = viewerSource.indexOf('this._paint = function');
	vm.runInContext('(function(){' + viewerSource.slice(start, viewerSource.indexOf('this.afterPaintCallbacks =', start)) +
		'}).call(viewer)', context);
	return {viewer, page, blits, context, paint(width, height) {
		page.W = width; page.H = height;
		assert.equal(viewer._paint(), true);
		return blits.at(-1);
	}};
}

// The markup composition and the annotation layer of the viewer, print and PNG over a file. Each annotation takes
// its appearance index and its rectangle in points from annots; the highlight is composited with the page.
function annotationView(file, annots) {
	const draws = [], sources = [];
	const view = screen(file);
	const {viewer, context} = view;
	const noop = () => {};
	function surface() {
		const image = canvas(0, 0), stack = [];
		let transform = [1, 1, 0, 0];
		const ctx = {...image.getContext(), save() { stack.push(transform.slice()); },
			restore() { transform = stack.pop(); },
			scale(x, y) { transform[0] *= x; transform[1] *= y; },
			translate(x, y) { transform[2] += x * transform[0]; transform[3] += y * transform[1]; },
			putImageData(data) { image.pixels = data.ink || true; },
			drawImage(src) {
				if (!src.pixels) return;
				draws.push([...transform, src.width, src.height]);
				sources.push(src.pixels);
			}};
		image.getContext = () => ctx;
		return image;
	}
	Object.assign(context, {window: context, editor: {getDocumentRenderer: () => viewer},
		CHtmlPage: function() {}, PDFEditorApi: function() {},
		AscCommonWord: {g_dKoef_pt_to_mm: 1, g_dKoef_mm_to_pix: 1},
		AscPDF: {PRINT_CONTENT_TYPES: {docAndMarkups: 1, docAndStamps: 2, formsOnly: 3}},
		AscFormat: {CBaseNoIdObject: function() {}, CGraphicObjectBase: function() {}},
		ImageData: function(data, width) { this.ink = view.ink && view.ink(data, width); },
		document: {createElement: surface}});
	context.AscCommon.CMatrix = function() {
		this.TransformPointX = x => x * this.sx;
		this.TransformPointY = (x, y) => y * this.sy;
	};
	context.AscCommon.CGraphics = function() { this.init = this.setEndGlobalAlphaColor = this.transform = noop; };
	for (const src of ['graphics.js', 'annotations/base.js'])
		vm.runInContext(fs.readFileSync(path.join(root, 'pdf/src', src), 'utf8'), context);
	for (const [from, to] of [['_paintAnnots', '_paintDrawings'], ['GetPrintPage', '_drawFieldsOnCtx']]) {
		const at = name => viewerSource.indexOf('CHtmlPage.prototype.' + name + ' =');
		vm.runInContext(viewerSource.slice(at(from), at(to)), context);
	}
	Object.assign(viewer, context.CHtmlPage.prototype, {canvasForms: surface(), doc: {}, _drawFieldsOnCtx: noop});
	vm.runInContext(fs.readFileSync(path.join(root, 'pdf/api_plugins.js'), 'utf8'), context);
	const api = Object.assign(new context.PDFEditorApi(), {DocumentRenderer: viewer,
		getPageBackgroundColor: () => ({R: 255, G: 255, B: 255})});
	Object.assign(viewer.getPDFDoc(), {GetPageWidthMM: () => 420, GetPageHeightMM: () => 297});
	viewer.pagesInfo.pages[0].annots = annots.map(({index, rect, highlight}) =>
		Object.assign(Object.create(context.AscPDF.CAnnotationBase.prototype), {
			_origPage: 0, _apIdx: index, _rect: rect, _originView: {}, _bDrawFromStream: true,
			IsTextMarkup: () => highlight, IsHighlight: () => highlight, IsHidden: () => false,
			IsStamp: () => false, Recalculate: noop
		}));
	return Object.assign(view, {draws, sources, surface,
		print: (w, h) => viewer.GetPrintPage(0, w, h, context.AscPDF.PRINT_CONTENT_TYPES.docAndMarkups),
		png: maxSize => api.pluginMethod_GetPageImage(0, {annotations: true, maxSize})});
}

// The engine returns all three appearances together, the first one is a highlight.
function mixedAnnotations(limit = Infinity) {
	const reads = [], live = new Set();
	let pointer = 1;
	const {file, crash} = engineFile(Infinity, {
		getAnnotationsAP(index, w, h) {
			reads.push([w, h]);
			if (w * h > limit) throw crash();
			return [0, 1, 2].map(i => {
				live.add(++pointer);
				return {i, w: Math.round(w / 8), h: Math.round(h / 10), N: {retValue: pointer}};
			});
		},
		getUint8ClampedArray(ptr) { assert.ok(live.has(ptr)); return ptr; },
		free(ptr) { if (ptr !== 1) assert.ok(live.delete(ptr)); }
	});
	const view = annotationView(file, [0, 1, 2].map(i => ({index: i, rect: [73, 127], highlight: i === 0})));
	return Object.assign(view, {file, reads, live});
}

test('the engine raster keeps the requested size under the bounds and is proportional above them', () => {
	const {file, engine} = engineFile();
	const small = file.getPage(0, 4000, 3000, true, 0xffffff);
	assert.deepEqual(engine.calls.at(-1), [4000, 3000]);
	assert.deepEqual([small.width, small.requestWidth], [4000, 4000]);

	const print = file.getPage(0, 19867, 14033, true, 0xffffff);
	const [w, h] = engine.calls.at(-1);
	assert.ok(w * h <= rasterPixels);
	assert.ok(Math.abs(w / h - 19867 / 14033) < 0.001);
	assert.deepEqual([print.requestWidth, print.requestHeight], [19867, 14033]);

	file.getPage(0, 2384, 70000, true, 0xffffff);
	assert.ok(engine.calls.at(-1)[1] <= 32767);
});

test('the mobile canvas side bounds the engine raster and keeps a failure under the phone size', () => {
	const {file, engine} = engineFile(4e6);
	file.maxCanvasSize = 4096;
	assert.equal(file.getPage(0, 8192, 4096, true, 0xffffff), null);
	assert.deepEqual(engine.calls.at(-1), [4096, 2048]);
	assert.equal(file.pageRenderFailed, true);
	assert.equal(file.nativeFile.hasDrawingFailure('getPagePixmap', 0, 4096, 2048), true);
	assert.equal(file.nativeFile.hasDrawingFailure('getPagePixmap', 0, 8192, 4096), false);
});

test('a page raster with a side that is not a positive finite number fails before the engine', () => {
	const {file, engine} = engineFile();
	for (const [width, height] of [[-1294967296, 2121320343], [-70000, -49446], [2384, -1], [Infinity, 3000]]) {
		assert.equal(file.getPage(0, width, height, true, 0xffffff), null, width + ' x ' + height);
		assert.equal(file.pageRenderFailed, true, width + ' x ' + height);
	}
	assert.deepEqual(engine.calls, []);

	assert.ok(file.getPage(0, 4000, 3000, true, 0xffffff));
	assert.deepEqual(engine.calls, [[4000, 3000]]);
	assert.equal(file.pageRenderFailed, false);
});

test('a plugin image larger than a 32-bit size gets no image and does not reach the engine', () => {
	const {file, engine} = engineFile();
	const view = annotationView(file, []);
	assert.equal(view.png(3e9), null);
	assert.deepEqual(engine.calls, []);
});

test('the screen asks the engine for the requested page image up to the common bound', () => {
	const {file, engine} = engineFile();
	const view = screen(file);
	for (let zoom = 1; zoom <= 20; zoom++) {
		const shown = view.paint(800 * zoom, 600 * zoom);
		assert.deepEqual([shown.requestWidth, shown.requestHeight], [800 * zoom, 600 * zoom]);
	}
	assert.ok(engine.calls.every(([w, h]) => w * h <= rasterPixels && Math.max(w, h) <= 32767));
	// 800z x 600z stays within the bound up to z = 16: the engine gets exactly the requested size.
	assert.deepEqual(engine.calls.slice(0, 16), Array.from({length: 16}, (_, i) => [800 * (i + 1), 600 * (i + 1)]));
	assert.equal(engine.calls.length, 20);
	assert.deepEqual(engine.warnings, []);
});

// Out of memory: a raster fails above a size and every larger one fails too. The engine is never asked for more
// than the viewer requested, so a page drawn by the viewer without bounds is drawn here as well.
for (const limit of [8e6, 20e6, 60e6]) {
	test('running out of memory above ' + limit / 1e6 + ' MP: the engine call is never larger than the request', () => {
		const {file, engine} = engineFile(limit);
		const view = screen(file);
		for (const zoom of [1, 3, 5, 6, 7, 8, 2, 1]) {
			const calls = engine.calls.length;
			const shown = view.paint(800 * zoom, 600 * zoom);
			const drawn = engine.images.has(shown);
			if (engine.calls.length > calls) {
				const [w, h] = engine.calls.at(-1);
				assert.ok(w * h <= 800 * zoom * 600 * zoom);
				assert.equal(drawn, w * h <= limit, 'zoom ' + zoom);
			}
			// After failures at two zooms the guard stops the page, as it does without bounds.
			if (800 * zoom * 600 * zoom <= limit && !engine.warnings.includes(true))
				assert.ok(drawn, 'a request the engine can draw is shown at zoom ' + zoom);
		}
	});
}

test('the page is locked only after failures at two zooms chosen by the user', () => {
	const {file, engine} = engineFile(8e6);
	const view = screen(file);
	view.paint(4000, 3000);
	view.paint(4000, 3000);
	assert.deepEqual(engine.warnings, [false]);
	assert.ok(engine.images.has(view.paint(800, 600)));
	view.paint(4800, 3600);
	assert.deepEqual(engine.warnings, [false, true]);
});

test('failures of bounded requests from 2^29 pixels, which the engine refuses without a crash, do not lock the page', () => {
	const {file, engine} = engineFile(64e6);
	assert.equal(file.getPage(0, 31786, 22452, true, 0xffffff), null);
	assert.equal(file.pageRenderFailed, true);
	assert.equal(file.getPage(0, 28611, 20205, true, 0xffffff), null);
	assert.equal(file.pageRenderFailed, true);
	assert.equal(engine.calls.length, 2);
	assert.deepEqual(engine.warnings, [false, false]);
	assert.ok(file.getPage(0, 6356, 4490, true, 0xffffff));
	assert.deepEqual(engine.calls.at(-1), [6356, 4490]);
	assert.equal(file.pageRenderFailed, false);
});

test('a plugin image whose bounded raster crashes the engine gets no image, and a smaller image is still drawn', () => {
	const {file, engine} = engineFile(64e6);
	const view = annotationView(file, []);
	const created = [];
	const createElement = view.context.document.createElement;
	view.context.document.createElement = (...args) => {
		const image = createElement(...args);
		created.push(image);
		return image;
	};
	assert.equal(view.png(70000), null);
	assert.equal(engine.calls.length, 1);
	assert.deepEqual(created, [], 'no blank canvas of the requested size');
	assert.ok(file.getPage(0, 2000, 1500, true, 0xffffff));
	assert.deepEqual(engine.calls.at(-1), [2000, 1500]);
});

test('failures of bounded requests under 2^29 pixels lock the page after two zooms, as without bounds', () => {
	const {file, engine} = engineFile(64e6);
	assert.equal(file.getPage(0, 23170, 23170, true, 0xffffff), null);
	assert.equal(file.getPage(0, 15892, 11226, true, 0xffffff), null);
	assert.deepEqual(engine.warnings, [false, true]);
	assert.equal(file.getPage(0, 6356, 4490, true, 0xffffff), null);
	assert.equal(engine.calls.length, 2);
});

test('an engine failure is not followed by an automatic smaller request; a smaller zoom reaches the engine', () => {
	const {file, engine} = engineFile(5e6);
	const view = screen(file);
	view.paint(800, 600);
	const blank = view.paint(4000, 3000);
	for (let i = 0; i < 5; i++)
		assert.equal(view.paint(4000, 3000), blank);
	assert.deepEqual(engine.calls, [[800, 600], [4000, 3000]]);
	const shown = view.paint(1600, 1200);
	assert.deepEqual([shown.width, shown.height], [1600, 1200]);
	assert.deepEqual(engine.warnings, [false]);
});

test('a markup composition over the blank page is drawn again from the page image when it is ready', () => {
	const {file, engine} = engineFile();
	const view = screen(file);
	view.viewer.pagesInfo.pages[0].annots = [{IsTextMarkup: () => true}];
	engine.crashPixels = 0;
	view.paint(800, 600);
	const blank = view.viewer.drawingPages[0].Image;
	engine.crashPixels = Infinity;
	const drawn = [];
	const composition = view.viewer.drawingPages[0].TmpImage;
	composition.getContext = () => ({canvas: composition, drawImage: image => drawn.push(image)});
	view.paint(1600, 1200);
	const image = view.viewer.drawingPages[0].Image;
	assert.notEqual(image, blank);
	assert.deepEqual(drawn, [image]);
});

// Runs the part of the thumbnail control that turns a page image and returns its drawImage calls.
function turnThumbnail(place, image, maxCanvasSize) {
	const source = fs.readFileSync(path.join(root, 'pdf/src/thumbnails.js'), 'utf8');
	const at = source.indexOf('const rotatedCanvas = document.createElement');
	const end = source.indexOf('needPage.page.image = rotatedCanvas;', at);
	const draws = [];
	const env = {document: {createElement: () => {
		const c = {width: 0, height: 0};
		c.getContext = () => ({save() {}, restore() {}, translate() {}, rotate() {}, drawImage: (...args) => draws.push(args)});
		return c;
	}}, needPage: {pageRect: place}, angle: 180, oImage: image, viewer: {file: {maxCanvasSize}}};
	vm.runInNewContext(source.slice(at, end), env);
	return draws;
}

test('a turned thumbnail stretches a bounded page image over its place', () => {
	const draws = turnThumbnail({w: 120, h: 40000}, {width: 98, height: 32767, requestWidth: 120, requestHeight: 40000});
	assert.deepEqual(draws[0].slice(1), [-60, -20000, 120, 40000]);
});

test('a turned thumbnail on a phone keeps the size of its page image, as before the bound', () => {
	const draws = turnThumbnail({w: 120, h: 6000}, {width: 82, height: 4096, requestWidth: 120, requestHeight: 6000}, 4096);
	assert.deepEqual(draws[0].slice(1), [-41, -2048, 82, 4096]);
});

test('a failure is kept under the requested size: an export of the failed zoom adds no second failure', () => {
	const {file, engine} = engineFile(100e6);
	const view = screen(file);
	assert.equal(engine.images.has(view.paint(16000, 12000)), false);
	const [w, h] = engine.calls.at(-1);
	assert.ok(w < 16000 && w * h <= rasterPixels);
	assert.equal(file.pageRenderFailed, true);
	assert.equal(file.nativeFile.hasDrawingFailure('getPagePixmap', 0, 16000, 12000), true);
	assert.equal(file.nativeFile.hasDrawingFailure('getPagePixmap', 0, w, h), false);
	const calls = engine.calls.length;
	assert.equal(file.getPage(0, 16000, 12000, true, 0xffffff), null);
	assert.equal(file.pageRenderFailed, true);
	assert.equal(engine.calls.length, calls, 'the same request is not sent again');
	assert.deepEqual(engine.warnings, [false]);
	assert.ok(engine.images.has(view.paint(8000, 6000)));
	assert.ok(file.getPage(0, 2000, 1500, true, 0xffffff));
});

test('requests that share a bounded size reach the engine separately, as without bounds', () => {
	const {file, engine} = engineFile();
	engine.crashPixels = 0;
	const view = screen(file);
	view.paint(16000, 12000);
	engine.crashPixels = Infinity;
	assert.ok(engine.images.has(view.paint(17200, 12900)));
	const [a, b] = engine.calls;
	assert.deepEqual(a, b);
});

test('zooming between two zooms above the bound reads the appearances once per frame and releases every buffer', () => {
	const view = mixedAnnotations();
	for (let i = 0; i < 8; i++) {
		if (i % 2) view.paint(17064, 12061);
		else view.paint(16167, 11427);
		assert.equal(view.live.size, 0);
		assert.equal(view.reads.length, i + 1);
	}
});

test('a highlight uses the full pixel origin and padding before scaling to the bounded canvas', () => {
	const view = mixedAnnotations();
	const w = 16167, h = 11427;
	view.paint(w, h);
	const {width, height} = view.page.TmpImage;
	assert.ok(width * height <= rasterPixels);
	const x = Math.round(73 * w / 612) - 1, y = Math.round(127 * h / 792) - 1;
	const sx = width / w, sy = height / h;
	assert.deepEqual(view.draws[0], [sx, sy, x * sx, y * sy, Math.round(w / 8), Math.round(h / 10)]);
	assert.deepEqual(view.draws[1].slice(0, 4), [1, 1, x, y]);
});

test('a failed appearance read above the bound does not block the annotations at a smaller zoom', () => {
	const view = mixedAnnotations(150e6);
	view.paint(10000, 7068);
	view.paint(16167, 11427);
	view.draws.length = 0;
	view.paint(8000, 5654);
	assert.equal(view.draws.length, 3);
	assert.deepEqual(view.reads, [[10000, 7068], [16167, 11427], [8000, 5654]]);
});

test('a zoom between two sizes above the bound refreshes a lost highlight even for identical page rasters', () => {
	const view = mixedAnnotations();
	view.paint(16167, 11427);
	const first = view.page.Image;
	for (const annot of view.viewer.pagesInfo.pages[0].annots)
		annot._originView.normal.pixels = false;
	view.draws.length = 0;
	view.paint(16439, 11619);
	assert.deepEqual([view.page.Image.width, view.page.Image.height], [first.width, first.height]);
	assert.equal(view.draws.length, 3);
});

// The real drawing engine and file.js in one context, as the viewer loads them.
const engineDir = process.env.PDF_WASM_ENGINE_DIR ? path.resolve(process.env.PDF_WASM_ENGINE_DIR) :
	path.join(root, 'pdf/src/engine');
let engineContext;
function realEngine() {
	engineContext = engineContext || new Promise(resolve => {
		const wasm = fs.readFileSync(path.join(engineDir, 'drawingfile.wasm'));
		const env = {document: {currentScript: {src: 'https://example.test/sdkjs/pdf/src/engine/drawingfile.js'}},
			location: {href: 'https://example.test/', protocol: 'https:'}, navigator: {userAgent: 'Chrome/130.0.0.0'},
			fetch: () => Promise.resolve(new Response(wasm, {status: 200, headers: {'Content-Type': 'application/wasm'}})),
			WebAssembly, Response, Headers, URL, TextDecoder, TextEncoder, performance, setTimeout, clearTimeout,
			console: {log() {}, warn() {}, error() {}}, AscCommon: {AscBrowser: {}, g_aPunctuation: {}}, AscPDF: {},
			AscViewer: {onLoadModule() {
				vm.runInContext(fileSource, env);
				resolve(env);
			}}};
		env.window = env.self = env;
		vm.createContext(env);
		vm.runInContext(fs.readFileSync(path.join(engineDir, 'drawingfile.js'), 'utf8'), env);
	});
	return engineContext;
}

function pdfBytes(objects) {
	let out = '%PDF-1.7\n';
	const offsets = [];
	objects.forEach((body, i) => {
		offsets.push(out.length);
		out += (i + 1) + ' 0 obj\n' + body + '\nendobj\n';
	});
	const xref = out.length;
	out += 'xref\n0 ' + (objects.length + 1) + '\n0000000000 65535 f \n';
	for (const offset of offsets) out += String(offset).padStart(10, '0') + ' 00000 n \n';
	out += 'trailer\n<< /Size ' + (objects.length + 1) + ' /Root 1 0 R >>\nstartxref\n' + xref + '\n%%EOF\n';
	return new Uint8Array(Buffer.from(out, 'latin1'));
}

function pdfStream(dict, data) {
	return '<< ' + dict + ' /Length ' + data.length + ' >>\nstream\n' + data + '\nendstream';
}

// An A1 sheet of 2384 x 1684 pt. A red block covers x 100-300 pt and y 100-400 pt from the bottom edge,
// a yellow highlight covers 200-600 x 1500-1560 pt, a blue square annotation covers 800-1000 x 800-1000 pt.
const sheet = {width: 2384, height: 1684, block: [100, 1284, 300, 1584],
	highlight: {rect: [200, 124, 600, 184], highlight: true}, square: {rect: [800, 684, 1000, 884], highlight: false}};
async function openSheet() {
	const env = await realEngine();
	const file = env.AscViewer.createFile(pdfBytes([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
		'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 2384 1684] /Contents 4 0 R /Annots [5 0 R 7 0 R] >>',
		pdfStream('', '1 0 0 rg 100 100 200 300 re f'),
		'<< /Type /Annot /Subtype /Highlight /Rect [200 1500 600 1560] /QuadPoints [200 1560 600 1560 200 1500 600 1500]' +
			' /C [1 1 0] /AP << /N 6 0 R >> >>',
		pdfStream('/Type /XObject /Subtype /Form /BBox [200 1500 600 1560]', '1 1 0 rg 200 1500 400 60 re f'),
		'<< /Type /Annot /Subtype /Square /Rect [800 800 1000 1000] /C [0 0 1] /AP << /N 8 0 R >> >>',
		pdfStream('/Type /XObject /Subtype /Form /BBox [800 800 1000 1000]', '0 0 1 rg 800 800 200 200 re f')
	]));
	assert.ok(file);
	const indexes = file.nativeFile.getAnnotationsInfo(0).map(info => info.AP.i);
	return {file, annots: [{...sheet.highlight, index: indexes[0]}, {...sheet.square, index: indexes[1]}]};
}

// The box of the points of one opaque color in an RGBA buffer, in points of the image.
function inkBox(data, width, rgba) {
	const points = new Uint32Array(data.buffer, data.byteOffset, data.length >> 2);
	const color = ((rgba[3] << 24) | (rgba[2] << 16) | (rgba[1] << 8) | rgba[0]) >>> 0;
	let count = 0, left = Infinity, top = Infinity, right = -1, bottom = -1;
	for (let i = 0; i < points.length; i++) {
		if (points[i] !== color) continue;
		const x = i % width, y = (i - x) / width;
		count++;
		if (x < left) left = x;
		if (x > right) right = x;
		if (y < top) top = y;
		bottom = y;
	}
	return count ? {count, box: [left, top, right + 1, bottom + 1]} : {count};
}

// The real file reads every page raster into an image that keeps the red block found in its pixels.
function inspectPages(file, image = () => ({})) {
	const images = [];
	file._pixelsToCanvas = (pixels, width, height) => {
		images.push(Object.assign(image(), {width, height, toDataURL: () => 'data:image/png;base64,',
			block: inkBox(file.getUint8ClampedArray(pixels, 4 * width * height), width, [255, 0, 0, 255])}));
		return images.at(-1);
	};
	return images;
}

function assertBlockAt(image) {
	const sx = image.width / sheet.width, sy = image.height / sheet.height;
	const expected = [sheet.block[0] * sx, sheet.block[1] * sy, sheet.block[2] * sx, sheet.block[3] * sy];
	assert.ok(image.block.count > 0, 'the drawing is in the pixels');
	image.block.box.forEach((edge, i) => assert.ok(Math.abs(edge - expected[i]) <= 1, 'edge ' + i + ': ' + edge +
		' instead of ' + expected[i]));
}

test('the real engine draws an A1 sheet at the requested size up to the bound and smaller above it', async () => {
	const {file} = await openSheet();
	inspectPages(file);
	for (const [w, h, width, height] of [[6356, 4490, 6356, 4490], [12714, 8980, 12714, 8980],
		[15892, 11226, 13784, 9737], [31786, 22452, 13784, 9736]]) {
		const image = file.getPage(0, w, h, true, 0xffffff);
		assert.deepEqual([image.width, image.height, image.requestWidth, image.requestHeight], [width, height, w, h]);
		assert.ok(width * height <= rasterPixels);
		assert.ok(Math.abs(w / h * height - width) < 1);
		assertBlockAt(image);
	}
});

test('the real engine draws a page under the side bound and under the phone side', async () => {
	const {file} = await openSheet();
	inspectPages(file);
	const tall = file.getPage(0, 2384, 70000, true, 0xffffff);
	assert.deepEqual([tall.width, tall.height], [1115, 32767]);
	assertBlockAt(tall);
	file.maxCanvasSize = 4096;
	const phone = file.getPage(0, 12714, 8980, true, 0xffffff);
	assert.deepEqual([phone.width, phone.height], [4096, 2893]);
	assertBlockAt(phone);
});

// The appearance buffers handed out by the real engine and not yet released.
function trackAppearances(file) {
	const reads = [], live = new Set();
	const read = file.nativeFile.getAnnotationsAP, free = file.free;
	file.nativeFile.getAnnotationsAP = function(index, w, h) {
		reads.push([w, h]);
		const info = read.apply(this, arguments);
		for (const item of info) live.add(item.N.retValue);
		return info;
	};
	file.free = function(ptr) {
		live.delete(ptr);
		return free.apply(this, arguments);
	};
	return {reads, live};
}

async function sheetView() {
	const {file, annots} = await openSheet();
	const {reads, live} = trackAppearances(file);
	const view = annotationView(file, annots);
	view.images = inspectPages(file, view.surface);
	view.ink = (data, width) => ({yellow: inkBox(data, width, [255, 255, 0, 255]).count,
		blue: inkBox(data, width, [0, 0, 255, 255]).count});
	return Object.assign(view, {file, reads, live});
}

test('markups over a bounded A1 sheet are drawn from one real engine read per zoom and release every buffer', async () => {
	const view = await sheetView();
	const zooms = [[15892, 11226], [19072, 13472], [15892, 11226], [19072, 13472]];
	zooms.forEach(([w, h], i) => {
		view.draws.length = view.sources.length = 0;
		view.paint(w, h);
		const {width, height} = view.page.Image;
		assert.deepEqual([width, height], [13784, i % 2 ? 9736 : 9737]);
		assert.deepEqual(view.reads, zooms.slice(0, i + 1));
		assert.equal(view.live.size, 0);
		const sx = width / w, sy = height / h;
		const at = rect => [Math.round(rect[0] * w / sheet.width) - 1, Math.round(rect[1] * h / sheet.height) - 1];
		const [hx, hy] = at(sheet.highlight.rect), [qx, qy] = at(sheet.square.rect);
		assert.deepEqual(view.draws[0].slice(0, 4), [sx, sy, hx * sx, hy * sy]);
		assert.ok(view.draws[0][4] >= 400 * w / sheet.width);
		assert.deepEqual(view.draws[1].slice(0, 4), [1, 1, qx, qy]);
		assert.ok(view.sources[0].yellow > 0 && view.sources[1].blue > 0);
	});
});

test('the print image at 600 dpi and the PNG of an A1 sheet keep the drawing and markups under the bound', async () => {
	const view = await sheetView();
	const print = view.print(19867, 14033);
	assert.deepEqual([print.width, print.height, print.requestWidth, print.requestHeight], [13784, 9736, 19867, 14033]);
	assertBlockAt(print);
	assert.deepEqual(view.reads, [[13784, 9736]]);
	assert.equal(view.live.size, 0);
	assert.equal(view.draws.length, 2);

	view.draws.length = 0;
	assert.ok(view.png(70000));
	const png = view.images.at(-1);
	assert.deepEqual([png.width, png.height, png.requestWidth, png.requestHeight], [13784, 9736, 70000, 49446]);
	assertBlockAt(png);
	assert.deepEqual(view.reads.at(-1), [13784, 9736]);
	assert.equal(view.live.size, 0);
	assert.equal(view.draws.length, 2);
});

test('a phone reads the highlight in the size of its page image, as before the bound', () => {
	const view = mixedAnnotations();
	view.file.maxCanvasSize = 4096;
	view.paint(8000, 6000);
	assert.deepEqual(view.reads[0], [4096, 3072]);
	assert.deepEqual(view.draws[0].slice(0, 2), [1, 1]);
});

test('stretching draws a changed highlight in the size of the kept page image, as before the bound', () => {
	const view = mixedAnnotations();
	view.paint(2000, 1500);
	view.viewer.isStretchPaint = () => true;
	view.viewer.pagesInfo.pages[0].needRedrawMarkups = true;
	view.reads.length = view.draws.length = 0;
	view.paint(2400, 1800);
	assert.deepEqual([view.page.TmpImage.width, view.page.TmpImage.height], [2000, 1500]);
	assert.deepEqual(view.reads, [], 'the appearances of the kept size are reused');
	assert.deepEqual(view.draws[0].slice(0, 2), [1, 1]);
});

test('stretching above the bound reuses the appearances read for the kept page image', () => {
	const view = mixedAnnotations();
	view.paint(16167, 11427);
	const image = view.page.Image;
	assert.ok(image.width < 16167);
	view.viewer.isStretchPaint = () => true;
	view.viewer.pagesInfo.pages[0].needRedrawMarkups = true;
	view.draws.length = 0;
	view.paint(17000, 12016);
	assert.equal(view.page.Image, image);
	assert.deepEqual(view.reads, [[16167, 11427]], 'the appearances of the kept page image are reused');
	assert.equal(view.live.size, 0);
	const [sx, sy] = view.draws[0];
	assert.ok(Math.abs(sx - image.width / 16167) < 1e-9 && Math.abs(sy - image.height / 11427) < 1e-9);

	view.viewer.isStretchPaint = () => false;
	view.viewer.pagesInfo.pages[0].needRedrawMarkups = true;
	view.paint(16167, 11427);
	assert.deepEqual(view.reads, [[16167, 11427]]);
	assert.equal(view.live.size, 0);
});
