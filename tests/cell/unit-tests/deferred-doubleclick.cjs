'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const {method} = require('../../slide/unit-tests/source-harness.cjs');
const root = path.resolve(__dirname, '../../..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');
const noop = () => {};

function runtime(options = {}) {
	const scheduled = [], timers = new Map(), opened = [], effects = [];
	const types = Object.fromEntries(['Cell', 'FillHandle', 'ColumnResize', 'RowResize', 'TraceDependents',
		'ColumnHeader', 'RowHeader', 'Corner', 'FrozenAnchorH', 'FrozenAnchorV', 'ColumnRowHeaderMove',
		'GroupRow', 'GroupCol', 'MoveResizeRange', 'MoveRange', 'FilterObject', 'TableSelectionChange']
		.map(name => [name, name]));
	const dialogs = {None: 0, Chart: 1, Function: 2};
	const context = vm.createContext({jQuery: noop, console, asc_typeof: value => typeof value,
		asc_applyFunction: (fn, ...args) => fn && fn(...args), c_oAscSelectionDialogType: dialogs,
		c_oTargetType: types, c_oAscError: {ID: {}, Level: {}},
		Asc: {c_oAscSelectionDialogType: dialogs,
			c_oAscSheetProtectType: {selectLockedCells: 'locked', selectUnlockedCells: 'unlocked'},
			editor: {checkInterfaceElementBlur: noop,
			isInkDrawerOn: () => false}, Range: function (c1, r1, c2, r2) { Object.assign(this, {c1, r1, c2, r2}); }},
		AscCommon: {AscBrowser: {}, isFileBuild: () => false, getAltGr: () => false,
			getMouseButton: event => event.button || 0, capturePointer: noop,
			global_mouseEvent: {LockMouse: noop},
			parserHelp: {parse3DRef(value) {
				const match = /^([^!]+)!(.+)$/.exec(value);
				return match ? {sheet: match[1], range: match[2]} : null;
			}}, g_specialPasteHelper: {SpecialPasteButton_Hide: noop}},
		AscCommonExcel: {applyFunction: (fn, ...args) => fn && fn(...args), c_oTargetType: types,
			c_oAscScrollType: {ScrollVertical: 1, ScrollHorizontal: 2},
			CEditorEnterOptions: function () {}, g_oRangeCache: {getAscRange: () => ({c1: 0, r1: 0, c2: 1, r2: 1})}},
		AscFormat: {ClickCounter: function () {}},
		setTimeout(fn) { scheduled.push(fn); const id = scheduled.length; timers.set(id, fn); return id; },
		clearTimeout(id) { timers.delete(id); }});
	context.window = context;
	vm.runInContext(read('cell/view/EventsController.js'), context);
	const c = new context.AscCommonExcel.asc_CEventsController();
	const load = name => vm.runInContext('(' + method(read('cell/view/WorkbookView.js'), name,
		'WorkbookView.prototype.') + ')', context);
	let active = 0, editable = true, globalLock = false, painter = false, protection, lockCallback;
	const sheets = [];
	function selection(range = {c1: 0, r1: 0, c2: 0, r2: 0}) {
		return {activeCell: {row: 0, col: 0}, ranges: [{...range, getName: () => 'A1'}],
			clone() { return selection(this.getLast()); }, getLast() { return this.ranges.at(-1); },
			assign2(value) { this.ranges = [{...value, getName: () => 'A1:B2'}]; }, update: noop};
	}
	function sheet(id) {
		const model = {getId: () => id, getName: () => id, getIndex: () => sheets.indexOf(ws), getHidden: () => false,
			selectionRange: selection(), getPivotTable: () => null, inPivotTable: () => null,
			getSheetProtection: () => false,
			isIntersectionOtherUserProtectedRanges: () => false};
		const ws = {model, cleanSelection: noop, _drawSelection: noop, draw: noop,
			getSelectedRange: () => null, getCursorTypeFromXY: () => ({target: options.target || types.Cell, col: 0, row: 0}),
			getActiveCell: () => ({c1: 0, r1: 0, c2: 0, r2: 0}),
			expandActiveCellByFormulaArray: range => range,
			checkProtectRangeOnEdit(ranges, callback) {
				protection = callback;
				if (!options.delayProtection) callback(true);
			},
			_isLockedCells(range, type, callback) {
				lockCallback = callback;
				if (!options.delayLock) callback(true);
				return true;
			},
			openCellEditor(editor, enterOptions, range) { const cell = range.activeCell; opened.push({id, cell}); },
			cloneSelection(save, range) {
				if (save) { model.copySelection = model.selectionRange.clone(); model.selectionRange = range ? selection(range) : null; }
				else { model.selectionRange = model.copySelection; model.copySelection = null; }
			},
			autoFitColumnsWidth: () => effects.push('column'), autoFitRowHeight: () => effects.push('row'),
			applyFillHandleDoubleClick: () => effects.push('fill'), getSelectionMathInfo: noop,
			getSelectionName: noop, getRightToLeft: () => false,
			objectRender: {checkCursorDrawingObject: () => false, controller: {updatePlaceholders: noop}}};
		sheets.push(ws);
		return ws;
	}
	const a = sheet('A'), b = sheet('B');
	const model = {getActive: () => active, getWorksheet: index => sheets[index]?.model,
		getWorksheetById: id => sheets.find(ws => ws.model.getId() === id)?.model,
		getWorksheetByName: name => sheets.find(ws => ws.model.getName() === name)?.model,
		getActiveWs: () => sheets[active].model, setActive: index => { active = index; }};
	const api = {isEditVisibleAreaOleEditor: false, isEyedropperStarted: () => false,
		cleanSpelling: noop, isInkDrawerOn: () => false};
	const view = {model, controller: c, wsViews: [...sheets], wsActive: 0, Api: api,
		selectionDialogMode: false, isFormulaEditMode: false, isCellEditMode: false,
		input: {disabled: false, isFocused: false}, copyActiveSheet: -1,
		cellEditor: {close: () => effects.push('close'), _scheduleAutosave: () => effects.push('autosave')},
		collaborativeEditing: {getGlobalLock: () => globalLock, onStopEditCell: noop},
		canEdit: () => editable, getWorksheet: (index = active) => view.wsViews[index],
		_setSelectionDialogType: noop, setWizardMode: noop,
		externalSelectionController: {getExternalFormulaEditMode: () => false, sendExternalSetFormulaEditMode: noop},
		hideSpecialPasteButton: noop, updateTargetForCollaboration: noop, sendCursor: noop,
		_checkStopCellEditorInFormulas: () => true, _onSelectionRangeChanged: noop,
		stopTarget: noop, updateGroupData: noop, _onSelectionNameChanged: noop, _onWSSelectionChanged: noop,
		_onScrollReinitialize: noop, checkScrollRtl: noop, toggleAutoCorrectOptions: noop,
		handlers: {trigger: noop, remove: noop}};
	api.wb = view;
	context.Asc.editor.wb = view;
	for (const name of ['_onMouseDblClick', '_onEditCell', 'setSelectionDialogMode', 'showWorksheet',
		'updateWorksheetByModel', 'setCellEditMode', 'setFormulaEditMode', 'removeHandlersList']) view[name] = load(name);
	Object.assign(c, {view, hasCursor: true, element: {}, mouseDownLastCord: {x: 1, y: 1},
		_getCoordinates: () => ({x: 1, y: 1}), _onMouseMove: noop, showCellEditorCursor: noop,
		handlers: {trigger(name, ...args) {
			if (name === 'stopCellEditing') {
				if (options.refuseStop) return false;
				view.setCellEditMode(false);
				return true;
			}
			if (name === 'isFormatPainter') return painter;
			if (name === 'mouseDblClick') return view._onMouseDblClick(...args);
			if (name === 'updateWorksheet') {
				effects.push('cursor');
				if (options.delayCursor) view.cursorCallback = args[3];
				else args[3]({target: 'updated'});
			}
		}}});
	const event = {button: 0, detail: 2, preventDefault: noop, stopPropagation: noop};
	function queue() { c.doMouseDblClick(event); return scheduled.at(-1); }
	function dialog(range = '') { view.setSelectionDialogMode(dialogs.Chart, range); }
	function leave() { view.setSelectionDialogMode(dialogs.None, ''); }
	function remove(ws) {
		const owner = sheets[active];
		sheets.splice(sheets.indexOf(ws), 1);
		active = Math.max(0, sheets.indexOf(owner));
		view.updateWorksheetByModel();
	}
	return {c, view, model, api, sheets, a, b, effects, opened, queue, dialog, leave, remove,
		loadProtection: () => vm.runInContext('(' + method(read('cell/view/WorksheetView.js'),
			'checkProtectRangeOnEdit', 'WorksheetView.prototype.') + ')', context),
		scheduled, timers, event, types, protection: () => protection, lock: () => lockCallback,
		setEditable: value => { editable = value; }, setLock: value => { globalLock = value; },
		setPainter: value => { painter = value; }};
}

test('ordinary double click starts editing once', () => {
	const r = runtime(), callback = r.queue();
	callback();
	assert.equal(r.opened.length, 1);
	assert.equal(r.opened[0].id, 'A');
});

for (const range of ['', 'A!A1:B2']) {
	test('range dialog cancels the queued double click: ' + (range || 'empty'), () => {
		const r = runtime();
		r.a.model.selectionRange.assign2({c1: 2, r1: 2, c2: 3, r2: 3});
		const callback = r.queue();
		r.dialog(range);
		const backup = r.a.model.copySelection, temporary = r.a.model.selectionRange;
		assert.deepEqual([backup.getLast().c1, backup.getLast().r1, backup.getLast().c2, backup.getLast().r2],
			[2, 2, 3, 3]);
		if (range) {
			assert.ok(temporary);
			assert.deepEqual([temporary.getLast().c1, temporary.getLast().r1,
				temporary.getLast().c2, temporary.getLast().r2], [0, 0, 1, 1]);
		} else assert.equal(temporary, null);
		callback();
		assert.equal(r.opened.length, 0);
		assert.equal(r.a.model.copySelection, backup);
		assert.equal(r.a.model.selectionRange, temporary);
	});
}

test('entering and leaving the dialog does not revive its old command', () => {
	const r = runtime(), callback = r.queue();
	r.dialog(); r.leave(); callback();
	assert.equal(r.opened.length, 0);
	r.queue()();
	assert.equal(r.opened.length, 1);
});

test('formula entry cancels a stale double click', () => {
	const r = runtime(), callback = r.queue();
	r.view.setFormulaEditMode(true);
	callback();
	assert.equal(r.opened.length, 0);
	assert.equal(r.view.isFormulaEditMode, true);
});

test('switching away and back permanently cancels a command', () => {
	const r = runtime(), callback = r.queue();
	r.view.showWorksheet(1, true); r.view.showWorksheet(0, true); callback();
	assert.equal(r.opened.length, 0);
});

test('removing the owner cancels before its timer runs', () => {
	const r = runtime(), callback = r.queue();
	r.remove(r.a); callback();
	assert.equal(r.opened.length, 0);
});

test('replacing the owner view cannot inherit its command', () => {
	const r = runtime(), callback = r.queue();
	r.view.wsViews[0] = {...r.a}; callback();
	assert.equal(r.opened.length, 0);
});

test('protection callback cannot start editing after a dialog transition', () => {
	const r = runtime({delayProtection: true});
	r.queue()();
	r.dialog(); r.leave(); r.protection()(true);
	assert.equal(r.opened.length, 0);
	assert.ok(!r.view.cellEditor._editLockPending);
});

test('a refused protection check ends the old command', () => {
	const r = runtime({delayProtection: true});
	r.queue()(); r.protection()(false);
	assert.equal(r.opened.length, 0);
	assert.equal(r.c.mouseDblClickAction, null);
});

for (const restriction of ['rights', 'resize']) {
	test('editing remains forbidden after waiting for protection: ' + restriction, () => {
		const r = runtime({delayProtection: true});
		r.queue()();
		if (restriction === 'rights') r.setEditable(false);
		else r.c.isResizeMode = true;
		r.protection()(true);
		assert.equal(r.opened.length, 0);
		assert.equal(r.c.mouseDblClickAction, null);
		assert.ok(!r.view.cellEditor._editLockPending);
	});
}

test('new editing is not replaced by an old timer', () => {
	const r = runtime(), callback = r.queue();
	r.view._onEditCell({}); callback();
	assert.equal(r.opened.length, 1);
});

for (const target of ['ColumnResize', 'RowResize', 'FillHandle']) {
	test('special double click remains available: ' + target, () => {
		const r = runtime({target}); r.queue()();
		assert.equal(r.effects.filter(x => ['column', 'row', 'fill'].includes(x)).length, 1);
	});
	test('cancelled special double click has no effects: ' + target, () => {
		const r = runtime({target}), callback = r.queue();
		r.dialog(); callback(); assert.deepEqual(r.effects, []);
	});
}

test('stale cursor callback cannot overwrite a new mode', () => {
	const r = runtime({target: 'ColumnResize', delayCursor: true});
	r.queue()(); r.dialog(); r.view.cursorCallback({target: 'stale'});
	assert.notEqual(r.c.targetInfo?.target, 'stale');
});

test('normal preparation stops the prior cell editor before accepting its command', () => {
	const r = runtime(); r.view.isCellEditMode = true;
	r.queue()(); assert.equal(r.opened.length, 1);
});

test('failed validation does not schedule another command', () => {
	const r = runtime({refuseStop: true}); r.view.isCellEditMode = true;
	r.c.doMouseDblClick(r.event); assert.equal(r.scheduled.length, 0);
});

for (const mode of ['ole', 'painter', 'global', 'rights']) {
	test('execution respects the current permission: ' + mode, () => {
		const r = runtime(), callback = r.queue();
		if (mode === 'ole') r.api.isEditVisibleAreaOleEditor = true;
		if (mode === 'painter') r.setPainter(true);
		if (mode === 'global') r.setLock(true);
		if (mode === 'rights') r.setEditable(false);
		callback(); assert.equal(r.opened.length, 0);
	});
}

test('no-op sheet changes and reindexing retain the same owner', () => {
	const r = runtime(); r.view.showWorksheet(1, true);
	const callback = r.queue(); r.view.showWorksheet(1, true); r.remove(r.a); callback();
	assert.equal(r.opened.length, 1); assert.equal(r.opened[0].id, 'B');
});

for (const success of [true, false]) {
	test('the existing edit lock callback still completes: ' + success, () => {
		const r = runtime({delayLock: true}); r.queue()();
		assert.equal(r.opened.length, 1); r.lock()(success);
		assert.equal(r.view.cellEditor._editLockPending, false);
		assert.equal(r.view.isCellEditMode, success);
	});
}

test('the browser event pair dispatches one command', () => {
	const r = runtime(); r.c._onMouseDown(r.event); r.c._onMouseDblClick(r.event);
	assert.equal(r.scheduled.length, 1); r.scheduled[0](); assert.equal(r.opened.length, 1);
});

test('the fallback browser double click is also cancelled by a dialog', () => {
	const r = runtime(); r.c._onMouseDblClick(r.event); r.dialog(); r.scheduled[0]();
	assert.equal(r.opened.length, 0);
});

test('removing workbook handlers cancels its pending input', () => {
	const r = runtime(), callback = r.queue(); r.view.removeHandlersList(); callback();
	assert.equal(r.opened.length, 0);
});

test('a timer callback is consumed once and leaves no pending timer', () => {
	const r = runtime(), callback = r.queue(); callback(); callback();
	assert.equal(r.opened.length, 1); assert.equal(r.timers.size, 0);
});

test('a newer accepted double click replaces the old pending command', () => {
	const r = runtime(), old = r.queue(), current = r.queue(); old(); current();
	assert.equal(r.opened.length, 1); assert.equal(r.timers.size, 0);
});

test('model refresh ignores temporary admission restrictions on an unchanged owner', () => {
	const r = runtime(), callback = r.queue();
	r.setLock(true); r.view.updateWorksheetByModel(); r.setLock(false); callback();
	assert.equal(r.opened.length, 1);
});

test('autofit refreshes the cursor even when its own request acquires a lock', () => {
	const r = runtime({target: 'ColumnResize'});
	r.a.autoFitColumnsWidth = () => { r.effects.push('column'); r.setLock(true); };
	r.queue()();
	assert.deepEqual(r.effects, ['column', 'cursor']);
});

test('a protection check with no confirmation or callback releases the pending action', () => {
	const r = runtime();
	r.a.model.getSheetProtection = () => true;
	r.a.checkProtectRangeOnEdit = r.loadProtection();
	r.queue()();
	assert.equal(r.opened.length, 0);
	assert.equal(r.c.mouseDblClickAction, null);
});

test('an unrelated refused edit does not discard a pending allowed resize', () => {
	const r = runtime({target: 'ColumnResize'}), callback = r.queue();
	r.a.model.isIntersectionOtherUserProtectedRanges = () => true;
	r.view._onEditCell({}); callback();
	assert.ok(r.effects.includes('column'));
});
