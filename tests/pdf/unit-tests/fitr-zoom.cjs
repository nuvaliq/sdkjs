'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../../..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');
const kinds = {xyz: 0, fit: 1, fitH: 2, fitV: 3, fitR: 4, fitB: 5, fitBH: 6, fitBV: 7};
const wide = {left: 0, top: 0, right: 900, bottom: 24};

function method(file, owner, name, context) {
	const source = read(file);
	const start = source.indexOf(owner + '.prototype.' + name + ' = function');
	assert.ok(start >= 0, name);
	const end = source.indexOf('\n    };', start);
	return vm.runInContext('(' + source.slice(source.indexOf('function', start), end + 6) + ')', context);
}

function fixture(options = {}) {
	const viewer = {
		zoom: options.zoom ?? 1, width: 1200, parent: {offsetHeight: 800}, scrollWidth: 16,
		canvas: {width: 1200, height: 800}, scrollX: 0, scrollY: 0, betweenPages: 20, offsetTop: 0,
		file: {pages: [{W: 1000, H: 1500, Dpi: 72, Rotate: options.rotate ?? 0}],
			maxCanvasSize: 0, isValid: () => true}, drawingPages: [], disabledPaintOnScroll: false
	};
	const calls = {zoom: [], scroll: [], next: 0, final: 0};
	const doc = {Viewer: viewer, activeForm: null, History: {},
		DoAction(fn, type, self) { fn.call(self); }, FinalizeAction() { calls.final++; },
		OnEndFormsActions() {}, GetActionsQueue() { return this.queue; }};
	const editor = {getDocumentRenderer: () => viewer, getPDFDoc: () => doc};
	const pageInfo = {};
	const context = vm.createContext({AscPDF: {GOTO_TYPES: kinds}, editor, Asc: {editor},
		AscDFH: {historydescription_Pdf_ExecActions: 1},
		AscCommon: {AscBrowser: {retinaPixelRatio: options.dpr ?? 1},
			g_oTableId: {GetById: id => id === 'page' ? pageInfo : null}}});
	context.window = context;
	const matrices = read('common/Drawings/Metafile.js');
	vm.runInContext(matrices.slice(matrices.indexOf('function CMatrix()'),
		matrices.indexOf('function GradientGetAngleNoRotate')), context);
	context.AscCommon.CMatrix = context.CMatrix;
	context.AscCommon.global_MatrixTransformer = {
		Invert: vm.runInContext('(' + matrices.match(/this\.Invert = (function\(m\)[\s\S]*?\n\t\t})/)[1] + ')', context)
	};
	doc.GetPageTransform = method('pdf/src/document.js', 'CPDFDoc', 'GetPageTransform', context);
	pageInfo.GetIndex = method('pdf/src/viewer.js', 'CPageInfo', 'GetIndex', context);
	viewer.pagesInfo = {pages: [pageInfo]};
	const source = read('pdf/src/viewer.js');
	function viewerMethod(name, next) {
		const start = source.indexOf('this.' + name + ' = function');
		const end = source.indexOf('this.' + next + ' = function', start);
		vm.runInContext('(function(){' + source.slice(start, end) + '}).call(viewer)',
			Object.assign(context, {viewer}));
	}
	viewer.getPageRotate = i => viewer.file.pages[i].Rotate ?? 0;
	viewer.getDrawingPageScale = i => 96 / viewer.file.pages[i].Dpi;
	viewerMethod('recalculatePlaces', 'setCursorType');
	function recalculate() {
		viewer.recalculatePlaces();
		doc.pagesTransform = viewer.file.pages.map((p, i) => doc.GetPageTransform(i, true));
	}
	viewer.setZoom = z => { calls.zoom.push(z); viewer.zoom = z; recalculate(); };
	viewer.scrollToXY = (y, x) => { calls.scroll.push({x, y}); };
	recalculate();
	vm.runInContext(read('pdf/src/forms/formActions.js'), context);
	const documentSource = read('pdf/src/document.js');
	vm.runInContext(documentSource.slice(documentSource.indexOf('function CActionQueue('),
		documentSource.indexOf('function CreateAnnotByProps(')), context);
	doc.queue = new context.CActionQueue(doc);
	const action = (rect = wide, zoom = null, kind = kinds.fitR, id = 'page') =>
		new context.AscPDF.CActionGoTo(id, kind, zoom, rect);
	function enqueue(a, type = context.AscPDF.PDF_TRIGGERS_TYPES.MouseUp) {
		const trigger = new context.AscPDF.CPdfTrigger(type, [a]);
		trigger.SetParentField({GetDocument: () => doc});
		a.SetParent(trigger);
		doc.queue.AddActions([a, {Do() { calls.next++; doc.queue.Continue(); }}]);
		doc.queue.Start();
	}
	return {viewer, doc, context, calls, action, enqueue, recalculate};
}

function near(actual, expected) {
	assert.ok(Math.abs(actual - expected) < 1e-9, `${actual} != ${expected}`);
}

for (const [name, rect, expected] of [
	['wide', wide, 1], ['tall', {left: 0, top: 0, right: 24, bottom: 900}, 784 / 1200],
	['square', {left: 0, top: 0, right: 300, bottom: 300}, 1.96]
]) test('fits the ' + name + ' rectangle on both axes', () => near(fixture().action(rect).GetZoom(), expected));

for (const dpr of [1, 2]) for (const zoom of [.5, 1, 2]) {
	test(`uses CSS dimensions at DPR ${dpr} and zoom ${zoom}`, () => {
		const f = fixture({dpr, zoom});
		f.viewer.canvas.width *= dpr; f.viewer.canvas.height *= dpr;
		near(f.action().GetZoom(), 1);
	});
}

test('recalculates the same action after resize without changing its source', () => {
	const f = fixture();
	const a = f.action({left: 0, top: 0, right: 300, bottom: 300});
	near(a.GetZoom(), 1.96);
	f.viewer.parent.offsetHeight = 400;
	f.viewer.canvas.height = 384;
	near(a.GetZoom(), .96);
	assert.equal(a.GetZoom(true), null);
	const unspecified = new f.context.AscPDF.CActionGoTo('page', kinds.fitR, undefined,
		{left: 0, top: 0, right: 300, bottom: 300});
	assert.equal(unspecified.GetZoom(true), undefined);
	near(unspecified.GetZoom(), .96);
	assert.equal(unspecified.GetZoom(true), undefined);
});

test('keeps a valid explicit zoom even when the rectangle does not fit', () => {
	const a = fixture().action(wide, 2);
	assert.equal(a.GetZoom(), 2); assert.equal(a.GetZoom(true), 2);
});

for (const value of [0, -1, '2', NaN, Infinity]) test('rejects explicit zoom ' + value, () => {
	const a = fixture().action(wide, value);
	assert.equal(a.GetZoom(), null); assert.equal(a.GetZoom(true), value);
});

for (const [name, rect] of [
	['missing rectangle', null], ['missing right', {left: 0, top: 0, bottom: 24}],
	['zero width', {...wide, right: 0}], ['zero height', {...wide, bottom: 0}],
	['string coordinate', {...wide, left: '0'}], ['NaN', {...wide, top: NaN}],
	['infinite coordinate', {...wide, right: Infinity}],
	['overflowing difference', {...wide, left: -1e308, right: 1e308}],
	['tiny area', {left: 0, top: 0, right: 1e-9, bottom: 1e-9}]
]) test('skips ' + name + ' without changing the view', () => {
	const f = fixture(); const a = f.action(rect);
	assert.equal(a.GetZoom(), null);
	a.Do();
	assert.deepEqual(f.calls.zoom, []); assert.deepEqual(f.calls.scroll, []);
	assert.equal(f.viewer.needRedraw, undefined); assert.equal(f.calls.final, 0);
});

for (const [name, mutate] of [
	['page width', f => f.viewer.file.pages[0].W = 0],
	['DPI', f => f.viewer.file.pages[0].Dpi = NaN],
	['DPR', f => f.context.AscCommon.AscBrowser.retinaPixelRatio = 0],
	['current zoom', f => f.viewer.zoom = Infinity],
	['parent', f => f.viewer.parent = null],
	['available height', f => f.viewer.parent.offsetHeight = 16],
	['canvas', f => f.viewer.canvas.height = 0],
	['scroll width', f => f.viewer.scrollWidth = -1],
	['canvas limit', f => f.viewer.file.maxCanvasSize = NaN]
]) test('rejects invalid ' + name, () => {
	const f = fixture(); mutate(f); assert.equal(f.action().GetZoom(), null);
});

test('skips a removed target before looking up its index', () => {
	const f = fixture(); const a = f.action(wide, null, kinds.fitR, 'removed');
	assert.equal(a.GetZoom(), null); a.Do(); assert.deepEqual(f.calls.scroll, []);
});

test('normalizes reversed rectangle coordinates', () => {
	const f = fixture(); const a = f.action({left: 900, top: 24, right: 0, bottom: 0});
	near(a.GetZoom(), 1); a.Do();
	assert.deepEqual(f.calls.scroll, [{x: 2, y: 20}]);
});

for (const [rotate, x, y] of [[0, 198, 334], [90, 2824, 216],
	[180, 1634, 2842], [270, 316, 1653]]) test('positions the displayed top left at rotation ' + rotate, () => {
	const f = fixture({rotate});
	const a = f.action({left: 75, top: 120, right: 375, bottom: 420});
	a.Do();
	near(a.GetZoom(), 1.96);
	near(f.calls.scroll[0].x, x); near(f.calls.scroll[0].y, y);
	assert.equal(f.viewer.disabledPaintOnScroll, false);
});

for (const valid of [true, false]) test('continues a queued ' + (valid ? 'valid' : 'invalid') + ' action exactly once', () => {
	const f = fixture(); f.enqueue(f.action(valid ? wide : {...wide, right: 0}));
	assert.equal(f.calls.next, 1); assert.equal(f.calls.final, 1);
	assert.equal(f.calls.scroll.length, valid ? 1 : 0);
});

test('does not continue a queue for a direct action', () => {
	const f = fixture(); f.doc.queue.actions = [{Do() { f.calls.next++; }}];
	f.action().Do(); assert.equal(f.calls.next, 0); assert.equal(f.calls.final, 0);
});

test('skips inactive OnFocus and continues the queue', () => {
	const f = fixture(); f.enqueue(f.action(), f.context.AscPDF.PDF_TRIGGERS_TYPES.OnFocus);
	assert.equal(f.calls.next, 1); assert.deepEqual(f.calls.scroll, []);
});

for (const [width, height, limit, expected] of [
	[16384, 32767, 0, 1], [16384, 32768, 0, null],
	[16384, 32767, 4096, 1], [16384, 32768, 4096, null],
	[2147483648, 2, 4096, null], [1, 1, 4096, 1], [.5, 1, 0, null]
]) test(`checks a ${width} x ${height} raster with limit ${limit}`, () => {
	const f = fixture();
	f.viewer.file.pages = [{W: width, H: height, Dpi: 96, Rotate: 0}];
	f.viewer.file.maxCanvasSize = limit;
	f.recalculate();
	assert.equal(f.action({left: 0, top: 0, right: 1, bottom: 1}, 1).GetZoom(), expected);
});

test('validates the raster of a wider neighboring page', () => {
	const f = fixture(); f.viewer.file.pages.push({W: 1e9, H: 1000, Dpi: 72});
	assert.equal(f.action().GetZoom(), null);
});

for (const file of ['pdf/src/annotations/link.js', 'pdf/src/forms/base/base.js']) {
	test('preserves automatic zoom when exporting through ' + file, () => {
		const f = fixture(); const a = f.action(); a.GetZoom();
		const owner = file.includes('link.js') ? 'CAnnotationLink' : 'CBaseField';
		const exportActions = method(file, owner, 'GetActions', f.context);
		const infos = exportActions.call({GetTrigger: () => ({Actions: [a]})}, 0);
		assert.equal(infos[0].zoom, null);
		const copied = new f.context.AscPDF.CActionGoTo(infos[0].pageId, infos[0].kind, infos[0].zoom,
			{left: infos[0].left, top: infos[0].top, right: infos[0].right, bottom: infos[0].bottom});
		f.viewer.width = 600; near(copied.GetZoom(), .5);
	});
}

test('writes the same four FitR coordinates without a zoom field', () => {
	const f = fixture(); const a = f.action(); a.GetZoom();
	const bytes = [];
	a.WriteToBinary({WriteByte: v => bytes.push(v), WriteLong: v => bytes.push(v), WriteDouble: v => bytes.push(v)});
	assert.deepEqual(bytes, [1, 0, 4, 0, 0, 900, 24]);
});

for (const [kind, zoom] of [[kinds.xyz, null], [kinds.fit, .4], [kinds.fitB, .4],
	[kinds.fitH, .9], [kinds.fitBH, .9], [kinds.fitV, .4], [kinds.fitBV, .4]]) {
	test('preserves the existing calculation for kind ' + kind, () => {
		const a = fixture().action(wide, null, kind);
		assert.equal(a.GetZoom(), zoom); assert.equal(a.GetZoom(true), zoom);
	});
}

for (const [name, mutate] of [
	['viewer', f => f.context.Asc.editor.getDocumentRenderer = () => null],
	['file', f => f.viewer.file = null],
	['pages', f => f.viewer.file.pages = null],
	['drawing pages', f => f.viewer.drawingPages = null],
	['page registry', f => f.viewer.pagesInfo = null],
	['document', f => f.context.Asc.editor.getPDFDoc = () => null],
	['page transform', f => f.doc.GetPageTransform = null]
]) test('skips an uninitialized ' + name, () => {
	const f = fixture(); mutate(f); assert.equal(f.action().GetZoom(), null);
	f.action().Do(); assert.deepEqual(f.calls.scroll, []);
});

test('rejects overflow of the complete document height before changing zoom', () => {
	const f = fixture(); f.viewer.file.pages = Array.from({length: 5}, () => ({W: 1, H: 5e8, Dpi: 96}));
	f.viewer.file.maxCanvasSize = 4096; f.recalculate();
	f.action({left: 0, top: 0, right: 1, bottom: 1}, 1).Do();
	assert.deepEqual(f.calls.zoom, []); assert.deepEqual(f.calls.scroll, []);
});

test('checks the physical raster and overlay area at DPR two after CSS layout rounding', () => {
	const f = fixture({dpr: 2});
	f.viewer.file.pages = [{W: 8192, H: 16384, Dpi: 96}]; f.recalculate();
	assert.equal(f.action({left: 0, top: 0, right: 1, bottom: 1}, 1).GetZoom(), null);
	f.viewer.file.maxCanvasSize = 4096;
	assert.equal(f.action({left: 0, top: 0, right: 1, bottom: 1}, 1).GetZoom(), null);
});

test('repeats Do with new viewport dimensions and keeps the source automatic', () => {
	const f = fixture(); const a = f.action({left: 0, top: 0, right: 300, bottom: 300});
	a.Do(); f.viewer.parent.offsetHeight = 400; a.Do();
	near(f.calls.zoom[0], 1.96); near(f.calls.zoom[1], .96); assert.equal(a.GetZoom(true), null);
});

test('restores the painting flag when scrolling fails', () => {
	const f = fixture(); f.viewer.scrollToXY = () => { throw new Error('scroll failed'); };
	assert.throws(() => f.action().Do(), /scroll failed/);
	assert.equal(f.viewer.disabledPaintOnScroll, false);
});

test('accepts a viewport without a scrollbar and rejects nonfinite transformed positions', () => {
	const f = fixture(); f.viewer.scrollWidth = 0;
	near(f.action({left: 0, top: 0, right: 300, bottom: 300}).GetZoom(), 2);
	const transform = f.doc.GetPageTransform;
	f.doc.GetPageTransform = function() {
		const result = transform.apply(this, arguments);
		result.normal.tx = NaN;
		return result;
	};
	assert.equal(f.action().GetZoom(), null);
});

test('positions a small destination independently of the matrix inversion threshold', () => {
	const f = fixture(); f.viewer.file.pages = [{W: 100, H: 100, Dpi: 72}]; f.recalculate();
	const a = f.action({left: 50, top: 60, right: 55, bottom: 65});
	near(a.GetZoom(), 117.6); a.Do();
	assert.ok(Math.abs(f.calls.scroll[0].x - 7842) <= 1);
	assert.ok(Math.abs(f.calls.scroll[0].y - 9428) <= 1);
});

test('uses the page scale at a low finite DPI', () => {
	const f = fixture();
	f.viewer.file.pages = [{W: 10, H: 10, Dpi: .5}];
	f.viewer.file.maxCanvasSize = 4096; f.recalculate();
	near(f.action({left: 2, top: 3, right: 7, bottom: 8}).GetZoom(), 784 / 960);
});

test('continues after a target id resolves to an object without a page index', () => {
	const f = fixture(); f.context.AscCommon.g_oTableId.GetById = () => ({});
	f.enqueue(f.action()); assert.equal(f.calls.next, 1); assert.deepEqual(f.calls.scroll, []);
});

for (const dpr of [1, 2]) test('keeps all rendered edges visible on a rotated wide destination at DPR ' + dpr, () => {
	const f = fixture({dpr, rotate: 270});
	f.viewer.file.pages[0].W = 900; f.recalculate();
	f.action({left: 120, top: 120, right: 144, bottom: 1020}).Do();
	f.viewer.scrollX = Math.min(f.calls.scroll[0].x, f.viewer.documentWidth - f.viewer.width);
	f.viewer.scrollY = Math.min(f.calls.scroll[0].y, f.viewer.documentHeight - 784);
	f.context.AscCommon.AscBrowser.convertToRetinaValue = v => Math.floor(v * dpr + .5);
	const source = read('pdf/src/viewer.js');
	const start = source.indexOf('this.blitPageToCtx = function');
	const end = source.indexOf('\n\t\t};', start);
	const blit = vm.runInContext('(' + source.slice(source.indexOf('function', start), end + 4) + ')', f.context);
	let tx = 0, ty = 0, angle = 0;
	let painted;
	blit.call(f.viewer, {save() {}, restore() {}, translate(x, y) { tx = x; ty = y; },
		rotate(value) { angle = value; }, drawImage(image, sx, sy, sw, sh, dx, dy, w, h) {
			painted = [[120, 120], [144, 120], [120, 1020], [144, 1020]].map(([x, y]) => {
				const px = dx + x / 900 * w, py = dy + y / 1500 * h;
				return {x: tx + Math.cos(angle) * px - Math.sin(angle) * py,
					y: ty + Math.sin(angle) * px + Math.cos(angle) * py};
			});
		}}, {width: 1200 * dpr, height: 2000 * dpr}, 0);
	assert.ok(painted.every(p => p.x >= -1 && p.x <= 1200 * dpr + 1
		&& p.y >= -1 && p.y <= 784 * dpr + 1), JSON.stringify(painted));
});

for (const rotate of [0, 180]) test('aligns fractional scroll positions with the painted viewport at DPR two and rotation ' + rotate, () => {
	const f = fixture({dpr: 2, rotate});
	f.viewer.width = 1186; f.viewer.scrollWidth = 14;
	f.viewer.file.pages[0].W = 612; f.viewer.file.pages[0].H = 792;
	f.recalculate();
	f.action({left: 56, top: 100, right: 556, bottom: 320}).Do();
	f.viewer.scrollX = f.calls.scroll[0].x;
	f.viewer.scrollY = f.calls.scroll[0].y;
	f.context.AscCommon.AscBrowser.convertToRetinaValue = v => Math.floor(v * 2 + .5);
	const source = read('pdf/src/viewer.js');
	const start = source.indexOf('this.blitPageToCtx = function');
	const end = source.indexOf('\n\t\t};', start);
	const blit = vm.runInContext('(' + source.slice(source.indexOf('function', start), end + 4) + ')', f.context);
	let tx = 0, ty = 0, angle = 0, painted;
	blit.call(f.viewer, {save() {}, restore() {}, translate(x, y) { tx = x; ty = y; },
		rotate(value) { angle = value; }, drawImage(image, sx, sy, sw, sh, dx, dy, w, h) {
			painted = [[56, 100], [556, 100], [56, 320], [556, 320]].map(([x, y]) => {
				const px = dx + x / 612 * w, py = dy + y / 792 * h;
				return {x: tx + Math.cos(angle) * px - Math.sin(angle) * py,
					y: ty + Math.sin(angle) * px + Math.cos(angle) * py};
			});
		}}, {width: 1632, height: 2112}, 0);
	assert.ok(painted.every(p => p.x >= -1 && p.x <= 2373 && p.y >= -1 && p.y <= 1573), JSON.stringify(painted));
});

function withPaintLayers(f, platform) {
	const browser = f.context.AscCommon.AscBrowser;
	browser[platform] = true;
	browser.convertToRetinaValue = value => Math.floor(value * browser.retinaPixelRatio + .5);
	f.context.performance = {now: () => 0};
	const fileSource = read('pdf/src/file.js');
	vm.runInContext(fileSource.slice(fileSource.indexOf('function CFile()'),
		fileSource.indexOf('// interface')), f.context);
	const file = new f.context.CFile();
	file.pages = f.viewer.file.pages;
	file.pages[0].originIndex = 0;
	file.isValid = () => true;
	file.nativeFile = {getPagePixmap: () => 1};
	file._pixelsToCanvas = (pixels, width, height) => ({width, height});
	file.free = () => {};
	file.getPage = method('pdf/src/file.js', 'CFile', 'getPage', f.context);
	f.viewer.file = file;

	const canvases = [];
	f.context.document = {createElement(name) {
		assert.equal(name, 'canvas');
		const canvas = {getContext: () => ({clearRect() {}})};
		canvases.push(canvas);
		return canvas;
	}};
	const source = read('pdf/src/viewer.js');
	f.context.CHtmlPage = function() {};
	for (const [name, next] of [['_paintForms', '_checkFontsOnPages'], ['_paintAnnots', '_drawMarkupAnnotsOnCtx']]) {
		vm.runInContext(source.slice(source.indexOf('CHtmlPage.prototype.' + name + ' ='),
			source.indexOf('CHtmlPage.prototype.' + next + ' =')), f.context);
		f.viewer[name] = f.context.CHtmlPage.prototype[name];
	}
	Object.assign(f.viewer, {startVisiblePage: 0, endVisiblePage: 0, doc: f.doc,
		canvasForms: {width: 1200, height: 800, getContext: () => ({clearRect() {}})},
		getPDFDoc: () => f.doc, isStretchPaint: () => false,
		_drawFieldsOnCtx() {}, _drawAnnotsOnCtx() {}, blitPageToCtx() {}});
	Object.assign(f.viewer.pagesInfo.pages[0], {fields: [{}], annots: [{}]});
	return () => {
		const page = f.viewer.drawingPages[0];
		const image = file.getPage(0, browser.convertToRetinaValue(page.W), browser.convertToRetinaValue(page.H));
		f.viewer._paintForms();
		f.viewer._paintAnnots();
		return {image, canvases};
	};
}

for (const platform of ['isAppleDevices', 'isAndroid']) for (const explicit of [false, true]) {
	test(`skips a tiny Letter destination with form and annotation layers on ${platform}, explicit ${explicit}`, () => {
		const f = fixture({dpr: 2});
		f.viewer.file.pages = [{W: 612, H: 792, Dpi: 72}];
		f.recalculate();
		const paint = withPaintLayers(f, platform);
		const a = f.action({left: 0, top: 0, right: 5, bottom: 5}, explicit ? 117.6 : null);
		f.enqueue(a);
		const {image, canvases} = paint();
		assert.deepEqual(canvases.map(c => [c.width, c.height]), [[1632, 2112], [1632, 2112]]);
		assert.deepEqual([image.width, image.height], [1632, 2112]);
		assert.equal(a.GetZoom(), null);
		assert.equal(a.GetZoom(true), explicit ? 117.6 : null);
		assert.equal(f.viewer.zoom, 1);
		assert.deepEqual(f.calls.zoom, []);
		assert.deepEqual(f.calls.scroll, []);
		assert.equal(f.viewer.needRedraw, undefined);
		assert.equal(f.viewer.disabledPaintOnScroll, false);
		assert.equal(f.calls.next, 1);
		assert.equal(f.calls.final, 1);
	});
}

for (const rotate of [0, 90]) test('keeps safe form and annotation layers above the page raster limit at rotation ' + rotate, () => {
	const f = fixture({dpr: 2, rotate});
	f.viewer.file.pages = [{W: 612, H: 792, Dpi: 72, Rotate: rotate}];
	f.recalculate();
	const paint = withPaintLayers(f, 'isAppleDevices');
	f.action(wide, 3).Do();
	const {image, canvases} = paint();
	assert.deepEqual(f.calls.zoom, [3]);
	assert.deepEqual([image.width, image.height], [3165, 4096]);
	assert.deepEqual(canvases.map(c => [c.width, c.height]), [[4896, 6336], [4896, 6336]]);
});

test('rejects oversized layers on a neighboring page before its fields are loaded', () => {
	const f = fixture({dpr: 2});
	f.viewer.file.maxCanvasSize = 4096;
	f.viewer.file.pages.push({W: 8192, H: 16384, Dpi: 96});
	f.recalculate();
	f.enqueue(f.action(wide, 1));
	assert.deepEqual(f.calls.zoom, []);
	assert.deepEqual(f.calls.scroll, []);
	assert.equal(f.calls.next, 1);
});
