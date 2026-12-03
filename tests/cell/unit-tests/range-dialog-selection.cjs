/* SPDX-License-Identifier: AGPL-3.0-only */
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const {test} = require('node:test');

const root = path.resolve(__dirname, '../../..');
const files = new Map();
function source(file) {
	if (!files.has(file)) files.set(file, fs.readFileSync(path.join(root, file), 'utf8'));
	return files.get(file);
}

function method(context, file, name) {
	const text = source(file);
	const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
	const match = new RegExp('^[\\t ]*' + escaped + ' = function', 'm').exec(text);
	assert.ok(match, 'Source method exists: ' + name);
	const start = text.indexOf('function', match.index);
	for (const end of text.slice(start).matchAll(/^[\t ]*\};/gm)) {
		let script;
		try {
			script = new vm.Script('(' + text.slice(start, start + end.index + end[0].length - 1) + ')');
		} catch (error) {
			if (error instanceof SyntaxError) continue;
			throw error;
		}
		return script.runInContext(context);
	}
	assert.fail('Source method ending exists: ' + name);
}

function constructor(context, file, name, next) {
	const text = source(file);
	const start = text.indexOf('function ' + name + '(');
	const end = text.indexOf(next, start);
	assert.ok(start >= 0 && end > start, 'Source constructor exists: ' + name);
	vm.runInContext(text.slice(start, end), context);
}

function fixture() {
	const context = vm.createContext({referenceType: {R: 0}, gc_nMaxCol0: 16383, gc_nMaxRow0: 1048575,
		c_oAscSelectionType: {RangeCells: 1, RangeCol: 2, RangeRow: 3, RangeMax: 4},
		AscCommon: {FormulaTablePartInfo: {data: 0}}, window: {}});
	constructor(context, 'common/SerializeCommonWordExcel.js', 'CellBase', 'CellBase.prototype.clean');
	context.AscCommon.CellBase = context.CellBase;
	constructor(context, 'cell/utils/utils.js', 'Range', 'Range.prototype.compareCell');
	constructor(context, 'cell/utils/utils.js', 'SelectionRange', 'SelectionRange.prototype.clean');
	context.Asc = {Range: context.Range};
	context.asc_Range = context.Range;
	for (const name of ['clean', 'clone', 'isEqual']) {
		context.CellBase.prototype[name] = method(context, 'common/SerializeCommonWordExcel.js',
			'CellBase.prototype.' + name);
	}
	for (const name of ['assign', 'assign2', 'clone', 'normalize', 'contains', 'containsRange', 'getType', 'isEqual']) {
		context.Range.prototype[name] = method(context, 'cell/utils/utils.js', 'Range.prototype.' + name);
	}
	for (const name of ['clone', 'clean', 'getLast', 'assign2', 'setActiveCell', 'update', 'addRange', 'isSingleRange']) {
		context.SelectionRange.prototype[name] = method(context, 'cell/utils/utils.js', 'SelectionRange.prototype.' + name);
	}
	function Model(index) {
		this.index = index;
		this.copySelection = null;
		this.selectionRange = new context.SelectionRange(this);
		this.autoFilters = {expandRange: () => new context.Range(1, 1, 3, 4)};
	}
	for (const name of ['cloneSelection', 'getSelection']) {
		Model.prototype[name] = method(context, 'cell/model/Workbook.js', 'Worksheet.prototype.' + name);
	}
	const model = new Model(0);
	model.selectionRange.assign2(new context.Range(2, 2, 2, 2));
	const events = [];
	const workbook = {selectionDialogMode: true,
		externalSelectionController: {getExternalFormulaEditMode: () => false},
		handlers: {trigger(name, address) { if (name === 'asc_onSelectionRangeChanged') events.push(address); }}};
	const worksheet = {model, workbook, cleanSelection() {}, _drawSelection() {},
		_updateSelectionNameAndInfo() {}, isMultiSelect() { return !this.model.selectionRange.isSingleRange(); },
		getSelectionRangeValue() { return JSON.stringify(snapshot(this.model.selectionRange).ranges); }};
	for (const name of ['_selectAllByRange', '_selectColumnsByRange', '_selectRowsByRange']) {
		worksheet[name] = method(context, 'cell/view/WorksheetView.js', 'WorksheetView.prototype.' + name);
	}
	workbook.getWorksheet = () => worksheet;
	for (const name of ['_onSelectAllByRange', '_onSelectionRangeChanged', '_onCleanSelectRange']) {
		workbook[name] = method(context, 'cell/view/WorkbookView.js', 'WorkbookView.prototype.' + name);
	}
	if (source('cell/view/WorkbookView.js').includes('WorkbookView.prototype._prepareSelectionDialogRange =')) {
		workbook._prepareSelectionDialogRange = method(context, 'cell/view/WorkbookView.js',
			'WorkbookView.prototype._prepareSelectionDialogRange');
	}
	workbook.isActive = () => false;
	model.cloneSelection(true, null);
	return {context, model, workbook, worksheet, events};
}

function snapshot(selection) {
	return {ranges: Array.from(selection.ranges, r => [r.c1, r.r1, r.c2, r.r2]),
		active: [selection.activeCell.col, selection.activeCell.row], activeCellId: selection.activeCellId};
}

test('select all prepares an independent temporary range and restores the original selection', () => {
	const f = fixture();
	const original = snapshot(f.model.copySelection);
	f.workbook._onSelectAllByRange();
	assert.deepEqual(snapshot(f.model.selectionRange).ranges, [[1, 1, 3, 4]]);
	assert.deepEqual(snapshot(f.model.copySelection), original);
	assert.notEqual(f.model.selectionRange.activeCell, f.model.copySelection.activeCell);
	assert.notEqual(f.model.selectionRange.ranges[0], f.model.copySelection.ranges[0]);
	assert.deepEqual(f.events, ['[[1,1,3,4]]']);
	f.model.cloneSelection(false);
	assert.deepEqual(snapshot(f.model.selectionRange), original);
	assert.equal(f.model.copySelection, null);
});

test('repeated select all continues expanding the temporary selection and emits one final address', () => {
	const f = fixture();
	for (const expected of [[[1, 1, 3, 4]], [[0, 0, 16383, 1048575]], [[0, 0, 16383, 1048575]]]) {
		f.events.length = 0;
		f.workbook._onSelectAllByRange();
		assert.deepEqual(snapshot(f.model.selectionRange).ranges, expected);
		assert.deepEqual(f.events, [JSON.stringify(expected)]);
	}
	assert.deepEqual(snapshot(f.model.copySelection).ranges, [[2, 2, 2, 2]]);
});

test('select all works after the temporary selection is cleared again', () => {
	const f = fixture();
	f.workbook._onSelectAllByRange();
	f.workbook._onCleanSelectRange();
	assert.equal(f.model.selectionRange, null);
	f.events.length = 0;
	f.workbook._onSelectAllByRange();
	assert.deepEqual(snapshot(f.model.selectionRange).ranges, [[1, 1, 3, 4]]);
	assert.equal(f.events.length, 1);
});

test('normal select all does not emit a dialog range event', () => {
	const f = fixture();
	f.model.cloneSelection(false);
	f.workbook.selectionDialogMode = false;
	f.workbook._onSelectAllByRange();
	assert.deepEqual(snapshot(f.model.selectionRange).ranges, [[1, 1, 3, 4]]);
	assert.deepEqual(f.events, []);
});

test('select all in a table expands body, table and entire sheet', () => {
	const f = fixture();
	const body = new f.context.Range(1, 2, 3, 5);
	f.model.TableParts = [{Ref: new f.context.Range(1, 1, 3, 5), getTableRangeForFormula: () => body}];
	for (const expected of [[[1, 2, 3, 5]], [[1, 1, 3, 5]], [[0, 0, 16383, 1048575]]]) {
		f.workbook._onSelectAllByRange();
		assert.deepEqual(snapshot(f.model.selectionRange).ranges, expected);
	}
});

function searchFixture() {
	const f = fixture();
	const {context, model, workbook, worksheet} = f;
	context.AscCommon.isFileBuild = () => false;
	context.asc_typeof = value => typeof value;
	context.window.NATIVE_EDITOR_ENJINE = true;
	context.window.AscCommon = {g_specialPasteHelper: {SpecialPasteButton_Hide() {}}};
	context.AscCommonExcel = {c_oAscScrollType: {ScrollVertical: 1, ScrollHorizontal: 2},
		Range: {prototype: {createFromBBox: (_model, box) => ({getBBox0: () => box})}}};
	context.c_oAscSelectionDialogType = {None: 0, Chart: 1, Function: 2};
	context.Range.prototype.getName = () => 'temporary';
	const second = Object.create(Object.getPrototypeOf(model));
	second.index = 1;
	second.copySelection = null;
	second.selectionRange = new context.SelectionRange(second);
	second.selectionRange.assign2(new context.Range(4, 3, 6, 5));
	const models = [model, second];
	const views = [worksheet, Object.assign({}, worksheet, {model: second})];
	let active = 0;
	workbook.wsActive = 0;
	workbook.copyActiveSheet = 0;
	workbook.input = {};
	workbook.Api = {isEyedropperStarted: () => false};
	workbook.getWorksheet = index => views[index === undefined ? active : index];
	workbook.model = {getActive: () => active, setActive(index) { active = index; }, getWorksheet: i => models[i],
		handlers: {trigger(name, index) { if (name === 'undoRedoHideSheet') workbook.showWorksheet(index, true); }}};
	for (const [index, view] of views.entries()) {
		view.model.getName = () => index ? 'Target data' : 'Source';
		view.model.getSelection().getLast().getName = () => 'C3';
		view.objectRender = {controller: {updatePlaceholders() {}, checkChartForProps() {},
			updateSelectionState() {}, updateOverlay() {}}};
		view.draw = () => {};
		view.getRightToLeft = () => false;
		view.getSelectionMathInfo = callback => callback({});
		view.getSelectionName = () => '';
		view.getFormulaEditMode = () => true;
		for (const name of ['_fixSelectionOfMergedCells', 'updateSelectionWithSparklines', '_scrollToRange', 'endEditChart']) {
			view[name] = () => {};
		}
		for (const name of ['setSelection', 'setActiveCell', '_getSelection', 'cloneSelection']) {
			view[name] = method(context, 'cell/view/WorksheetView.js', 'WorksheetView.prototype.' + name);
		}
	}
	for (const name of ['showWorksheet', 'setSelectionDialogMode', '_setSelectionDialogType']) {
		workbook[name] = method(context, 'cell/view/WorkbookView.js', 'WorkbookView.prototype.' + name);
	}
	workbook._checkStopCellEditorInFormulas = () => true;
	for (const name of ['stopTarget', 'updateGroupData', 'checkScrollRtl', '_onScrollReinitialize',
		'toggleAutoCorrectOptions', '_onSelectionNameChanged', '_onWSSelectionChanged', '_onSelectionMathInfoChanged']) {
		workbook[name] = () => {};
	}
	const counts = [];
	context.window.Asc = {editor: {sync_setSearchCurrent: (index, count) => counts.push([index, count])}};
	const search = {wb: workbook, Elements: [{index: 0, row: 7, col: 7}, {index: 0, row: 2, col: 2},
		{index: 1, row: 4, col: 5}], ReplacedId: [], Count: 3, CurId: -1, changingSelection: false};
	for (const name of ['Select', 'SetCurrent', 'GetElementIndexById']) {
		search[name] = method(context, 'cell/view/WorkbookView.js', 'CDocumentSearchExcel.prototype.' + name);
	}
	workbook.SearchEngine = search;
	return Object.assign(f, {models, views, search, counts});
}

test('search outside the saved range prepares temporary selection and selects the result', () => {
	const f = searchFixture();
	const saved = snapshot(f.model.copySelection);
	f.search.Select(0);
	assert.deepEqual(snapshot(f.model.selectionRange).ranges, [[7, 7, 7, 7]]);
	assert.deepEqual(snapshot(f.model.copySelection), saved);
	assert.deepEqual(f.events, ['[[7,7,7,7]]']);
	assert.equal(f.search.CurId, 0);
	assert.deepEqual(f.counts, [[0, 3]]);
});

test('search inside the saved range prepares a temporary active cell', () => {
	const f = searchFixture();
	f.model.copySelection.assign2(new f.context.Range(1, 1, 3, 4));
	f.search.Select(1);
	assert.deepEqual(snapshot(f.model.selectionRange).active, [2, 2]);
	assert.deepEqual(snapshot(f.model.copySelection).active, [1, 1]);
	assert.equal(f.events.length, 1);
});

test('search chooses its branch using the temporary range rather than the backup', () => {
	const f = searchFixture();
	f.model.copySelection.assign2(new f.context.Range(1, 1, 3, 4));
	f.model.selectionRange = f.model.copySelection.clone();
	f.model.selectionRange.assign2(new f.context.Range(6, 6, 8, 8));
	f.search.Select(0);
	assert.deepEqual(snapshot(f.model.selectionRange).ranges, [[6, 6, 8, 8]]);
	assert.deepEqual(snapshot(f.model.selectionRange).active, [7, 7]);
	f.search.Select(1);
	assert.deepEqual(snapshot(f.model.selectionRange).ranges, [[2, 2, 2, 2]]);
	assert.deepEqual(snapshot(f.model.copySelection).ranges, [[1, 1, 3, 4]]);
});

test('search in the last selected area updates its active area before normalizing the active cell', () => {
	const f = searchFixture();
	f.model.selectionRange = f.model.copySelection.clone();
	f.model.selectionRange.ranges.push(new f.context.Range(6, 6, 8, 8));
	f.search.Select(0);
	assert.deepEqual(snapshot(f.model.selectionRange).active, [7, 7]);
	assert.equal(f.model.selectionRange.activeCellId, 1);
	assert.equal(f.model.selectionRange.ranges.length, 2);
});

test('search on another sheet emits only the final address and restores both sheets on exit', () => {
	const f = searchFixture();
	const initial = f.models.map(m => snapshot(m.getSelection()));
	f.search.Select(2);
	assert.equal(f.workbook.wsActive, 1);
	assert.deepEqual(snapshot(f.models[1].selectionRange).ranges, [[4, 3, 6, 5]]);
	assert.deepEqual(snapshot(f.models[1].selectionRange).active, [5, 4]);
	assert.deepEqual(f.events, ['[[4,3,6,5]]']);
	f.workbook.setSelectionDialogMode(0);
	assert.equal(f.workbook.wsActive, 0);
	assert.deepEqual(f.models.map(m => snapshot(m.selectionRange)), initial);
	assert.deepEqual(f.models.map(m => m.copySelection), [null, null]);
});

test('search carries an existing temporary range through the normal sheet switch', () => {
	const f = searchFixture();
	f.model.selectionRange = f.model.copySelection.clone();
	f.model.selectionRange.assign2(new f.context.Range(7, 7, 7, 7));
	f.model.selectionRange.getLast().getName = () => 'H8';
	f.search.Select(2);
	assert.deepEqual(snapshot(f.models[1].selectionRange).ranges, [[5, 4, 5, 4]]);
	assert.deepEqual(snapshot(f.models[1].copySelection).ranges, [[4, 3, 6, 5]]);
	assert.deepEqual(f.events, ['[[5,4,5,4]]']);
});

test('a refused sheet switch does not select an inactive sheet or report success', () => {
	const f = searchFixture();
	f.workbook.model.handlers.trigger = () => {};
	f.search.Select(2);
	assert.equal(f.search.CurId, -1);
	assert.equal(f.model.selectionRange, null);
	assert.deepEqual(snapshot(f.models[1].selectionRange).active, [4, 3]);
	assert.deepEqual(f.events, []);
});

test('unknown search IDs do not create a temporary range', () => {
	const f = searchFixture();
	f.search.Select(99);
	assert.equal(f.model.selectionRange, null);
	assert.equal(f.search.CurId, -1);
	assert.deepEqual(f.events, []);
});

for (const original of [false, true]) {
	test('search restores its changing-selection flag after a selection error from ' + original, () => {
		const f = searchFixture();
		f.search.changingSelection = original;
		const error = new Error('Selection failed');
		f.worksheet.setSelection = () => { throw error; };
		assert.throws(() => f.search.Select(0), e => e === error);
		assert.equal(f.search.changingSelection, original);
		assert.equal(f.search.CurId, -1);
		f.workbook._onSelectionRangeChanged('later');
		assert.deepEqual(f.events, ['later']);
	});
}

test('a final listener error preserves the selected result and releases event suppression', () => {
	const f = searchFixture();
	const error = new Error('Listener failed');
	f.workbook.handlers.trigger = () => { throw error; };
	assert.throws(() => f.search.Select(0), e => e === error);
	assert.equal(f.search.CurId, 0);
	assert.equal(f.search.changingSelection, false);
	assert.deepEqual(snapshot(f.model.selectionRange).active, [7, 7]);
	f.workbook.handlers.trigger = (_name, address) => f.events.push(address);
	f.search.Select(1);
	assert.equal(f.events.length, 1);
});

test('a formula receives the final cross-sheet range without the intermediate address', () => {
	const f = searchFixture();
	const formulaChanges = [];
	f.workbook.isFormulaEditMode = true;
	f.workbook.cellEditor = {changeCellText: text => formulaChanges.push(text), _showCanvas() {}, _hideCanvas() {}};
	f.search.Select(2);
	assert.deepEqual(formulaChanges, ['[[4,3,6,5]]']);
});

test('normal search retains its event behavior and restores the original changing-selection value', () => {
	const f = searchFixture();
	f.model.cloneSelection(false);
	f.workbook.selectionDialogMode = false;
	f.search.Select(0);
	assert.equal(f.search.CurId, 0);
	assert.equal(f.search.changingSelection, false);
	assert.deepEqual(f.events, []);
});

test('web find preserves the match count and callback result', () => {
	const f = searchFixture();
	f.context.window.NATIVE_EDITOR_ENJINE = false;
	f.workbook.Search = () => f.search;
	f.workbook.GetSearchElementId = () => 0;
	f.workbook.SelectSearchElement = id => f.search.Select(id);
	const find = method(f.context, 'cell/api.js', 'spreadsheet_api.prototype.asc_findText');
	const counts = [];
	assert.equal(find.call({wb: f.workbook}, {}, count => counts.push(count)), 3);
	assert.deepEqual(counts, [3]);
	f.workbook.GetSearchElementId = () => null;
	f.search.Count = 0;
	f.events.length = 0;
	assert.equal(find.call({wb: f.workbook}, {}, count => counts.push(count)), 0);
	assert.deepEqual(counts, [3, 0]);
	assert.deepEqual(f.events, []);
});

function findFixture() {
	const f = searchFixture();
	f.workbook.Search = () => f.search;
	f.workbook.GetSearchElementId = () => 2;
	f.workbook.SelectSearchElement = method(f.context, 'cell/view/WorkbookView.js',
		'WorkbookView.prototype.SelectSearchElement');
	f.workbook.model.getActiveWs = () => f.models[f.workbook.model.getActive()];
	for (const view of f.views) {
		view.getCellLeftRelative = col => col * 20;
		view.getCellTopRelative = row => row * 30;
	}
	const find = method(f.context, 'cell/api.js', 'spreadsheet_api.prototype.asc_findText');
	f.results = [];
	f.find = () => find.call({wb: f.workbook, wbModel: f.workbook.model}, {}, result => f.results.push(result));
	return f;
}

for (const id of [0, 2]) {
	test('native find returns coordinates after selecting result ' + id, () => {
		const f = findFixture();
		f.workbook.GetSearchElementId = () => id;
		assert.deepEqual(Array.from(f.find()), id === 0 ? [140, 210] : [100, 120]);
		assert.deepEqual(Array.from(f.results[0]), id === 0 ? [140, 210] : [100, 120]);
		assert.equal(f.search.CurId, id);
		assert.equal(f.workbook.wsActive, id === 0 ? 0 : 1);
	});
}

for (const prepared of [false, true]) {
	test('native find returns null when formula insertion is refused with a prepared range: ' + prepared, () => {
		const f = findFixture();
		if (prepared) {
			f.search.Select(2);
			f.events.length = 0;
		}
		const saved = f.models.map(m => snapshot(m.getSelection()));
		f.workbook.isCellEditMode = f.workbook.isFormulaEditMode = true;
		f.workbook.cellEditor = {canEnterCellRange: () => false};
		assert.equal(f.find(), null);
		assert.deepEqual(f.results, [null]);
		assert.equal(f.workbook.wsActive, prepared ? 1 : 0);
		assert.equal(f.search.CurId, prepared ? 2 : -1);
		assert.deepEqual(f.models.map(m => snapshot(m.getSelection())), saved);
		assert.deepEqual(f.events, []);
	});
}

test('native find returns null when the requested sheet cannot be activated', () => {
	const f = findFixture();
	f.workbook.model.handlers.trigger = () => {};
	assert.equal(f.find(), null);
	assert.deepEqual(f.results, [null]);
	assert.equal(f.model.selectionRange, null);
	assert.equal(f.search.CurId, -1);
	assert.equal(f.workbook.wsActive, 0);
});

for (const id of [null, 99]) {
	test('native find returns null when no selectable result exists for ID ' + id, () => {
		const f = findFixture();
		f.model.selectionRange = f.model.copySelection.clone();
		f.workbook.GetSearchElementId = () => id;
		assert.equal(f.find(), null);
		assert.deepEqual(f.results, [null]);
		assert.equal(f.search.CurId, -1);
		assert.deepEqual(snapshot(f.model.selectionRange).active, [2, 2]);
	});
}

test('web find returns the match count when formula insertion is refused', () => {
	const f = findFixture();
	f.context.window.NATIVE_EDITOR_ENJINE = false;
	f.workbook.isCellEditMode = f.workbook.isFormulaEditMode = true;
	f.workbook.cellEditor = {canEnterCellRange: () => false};
	assert.equal(f.find(), 3);
	assert.deepEqual(f.results, [3]);
	assert.equal(f.search.CurId, -1);
	assert.equal(f.model.selectionRange, null);
	assert.deepEqual(f.events, []);
});

test('search scrolls to the result inside a large temporary range while preserving that range', () => {
	const f = searchFixture();
	const ws = f.worksheet;
	f.model.selectionRange = f.model.copySelection.clone();
	f.model.selectionRange.assign2(new f.context.Range(0, 0, 8, 999));
	f.search.Elements[0] = {index: 0, row: 899, col: 7};
	ws.visibleRange = new f.context.Range(0, 0, 9, 25);
	ws.nRowsCount = 1000;
	ws.nColsCount = 20;
	ws.cellsTop = ws.cellsLeft = ws.scrollType = 0;
	ws.drawingCtx = {getHeight: () => 520, getWidth: () => 200};
	ws.getFrozenPaneOffset = () => ({offsetX: 0, offsetY: 0});
	ws._rowDiffToSmooth = (from, to) => from - to;
	ws._colDiffToSmooth = (from, to) => from - to;
	ws.getVScrollStep = ws.getHScrollStep = () => 20;
	ws.getScrollCorrect = ws.getHorizontalScrollCorrect = () => 0;
	ws._getRowHeight = ws._getColumnWidth = () => 20;
	ws._prepareCellTextMetricsCache = () => {};
	ws.setColsCount = count => ws.nColsCount = count;
	const scrolls = [];
	ws.scrollVertical = amount => {
		scrolls.push(amount);
		ws.visibleRange.r1 = Math.floor(amount);
		ws.visibleRange.r2 = ws.visibleRange.r1 + 25;
	};
	ws.scrollHorizontal = () => assert.fail('The target column is already visible');
	f.workbook.getSmoothScrolling = () => true;
	ws._scrollToRange = method(f.context, 'cell/view/WorksheetView.js', 'WorksheetView.prototype._scrollToRange');
	f.search.Select(0);
	assert.deepEqual(snapshot(f.model.selectionRange).active, [7, 899]);
	assert.deepEqual(snapshot(f.model.selectionRange).ranges, [[0, 0, 8, 999]]);
	assert.equal(scrolls.length, 1);
	assert.ok(ws.visibleRange.r1 <= 899 && ws.visibleRange.r2 > 899, 'The found cell is visible');
});
