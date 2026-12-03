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
	const scheduled = new Map(), pending = new Map();
	const applied = [], menus = [], scrolled = [], released = [];
	let timer = 0, active = 0, locked = false;
	const context = vm.createContext({
		jQuery: noop, console, asc_typeof: value => typeof value,
		asc_applyFunction: (fn, ...args) => fn && fn(...args),
		Asc: {c_oAscContextMenuTypes: {changeSeries: 'series'}, editor: {
			checkInterfaceElementBlur: noop, isInkDrawerOn: () => false
		}},
		AscCommon: {
			AscBrowser: {}, isFileBuild: () => false, getAltGr: () => false,
			getMouseButton: event => event.button || 0,
			global_mouseEvent: {LockMouse() { locked = true; }, UnLockMouse() { locked = false; }},
			capturePointer: noop,
			g_specialPasteHelper: {SpecialPasteButton_Hide: noop}
		},
		AscFormat: {ClickCounter: function () {}},
		AscCommonExcel: {
			applyFunction: (fn, ...args) => fn && fn(...args),
			c_oTargetType: {FillHandle: 'fill'},
			c_oAscScrollType: {ScrollVertical: 1, ScrollHorizontal: 2}
		},
		setTimeout(fn) { scheduled.set(++timer, fn); pending.set(timer, fn); return timer; },
		clearTimeout(id) { pending.delete(id); }
	});
	context.window = context;
	vm.runInContext(read('cell/view/EventsController.js'), context);
	const clean = vm.runInContext('(' + method(read('cell/view/WorksheetView.js'),
		'cleanFillHandleProps', 'WorksheetView.prototype.') + ')', context);
	const sheets = [];
	function sheet(id) {
		const selection = {getName: () => 'A1', containsRange: () => false};
		const model = {getId: () => id, getIndex: () => sheets.findIndex(item => item.model === model),
			getName: () => id, selectionRange: {getLast: () => selection},
			getSelection: () => ({isSingleRange: () => true, getLast: () => selection})};
		const ws = {model, activeFillHandle: null, fillHandleDirection: -1, fillHandleArea: -1,
			resizeTableIndex: null, cleanFillHandleProps: clean, cleanSelection: noop,
			_drawSelection: noop, getSelectionName: noop, getSelectionMathInfo: noop,
			getRightToLeft: () => false, objectRender: {controller: {updatePlaceholders: noop}},
			draw() { assert.ok(sheets.includes(ws), 'Removed worksheets must not be drawn'); },
			changeSelectionFillHandle() {
				if (!this.activeFillHandle) this.activeFillHandle = {r2: 3, c2: 3};
				this.fillHandleDirection = 1;
				return {row: 1};
			},
			applyFillHandle(x, y, ctrl) {
				const end = this.activeFillHandle.r2;
				applied.push({id, end, ctrl});
				this.cleanFillHandleProps(true);
			}};
		sheets.push(ws);
		return ws;
	}
	const a = sheet('A'), b = sheet('B');
	const model = {getWorksheetById: id => sheets.find(ws => ws.model.getId() === id)?.model,
		getWorksheet: index => sheets[index]?.model, getActive: () => active,
		getActiveWs: () => sheets[active]?.model, setActive: index => { active = index; }};
	const api = {isEyedropperStarted: () => false};
	const c = new context.AscCommonExcel.asc_CEventsController();
	const view = {model, controller: c, wsViews: [...sheets], wsActive: 0, Api: api,
		handlers: {trigger: noop},
		getWorksheet(index = active) {
			assert.ok(this.wsViews[index], 'Validation must not create another worksheet view');
			return this.wsViews[index];
		},
		_checkStopCellEditorInFormulas: () => true,
		_onSelectionRangeChanged: noop, stopTarget: noop, updateGroupData: noop,
		_onSelectionNameChanged: noop, _onWSSelectionChanged: noop, _onScrollReinitialize: noop,
		checkScrollRtl: noop, toggleAutoCorrectOptions: noop};
	api.wb = view;
	context.Asc.editor.wb = view;
	for (const name of ['_onChangeFillHandle', '_onChangeFillHandleDone', 'showWorksheet',
		'updateWorksheetByModel']) {
		view[name] = vm.runInContext('(' + method(read('cell/view/WorkbookView.js'), name,
			'WorkbookView.prototype.') + ')', context);
	}
	Object.assign(c, {view, hasCursor: true,
		element: {releasePointerCapture: id => released.push(id)},
		_getCoordinates: event => ({x: event.x || 0, y: event.y || 0}),
		_onMouseMove: noop, showCellEditorCursor: noop, gotFocus: noop,
		canEdit: () => true, getCellEditMode: () => !!options.cellEdit,
		getSelectionDialogMode: () => false, getFormulaEditMode: () => false,
		scrollHorizontal: value => scrolled.push({col: value}),
		scrollVertical: value => scrolled.push({row: value}),
		targetInfo: {target: 'fill'},
		handlers: {trigger(name, ...args) {
			if (name === 'changeFillHandle') return view._onChangeFillHandle(...args);
			if (name === 'changeFillHandleDone') return view._onChangeFillHandleDone(...args);
			if (name === 'stopCellEditing') return true;
			if (name === 'isRightClickFill') return !!view.getWorksheet().activeFillHandle;
			if (name === 'onContextMenu') menus.push(args);
		}}});
	const event = {button: 0, detail: 1, pointerType: 'mouse', pointerId: 7,
		preventDefault: noop, stopPropagation: noop};
	function start(overrides = {}) {
		c.targetInfo = {target: 'fill'};
		c._onMouseDown({...event, ...overrides});
	}
	function up(windowUp = false, overrides = {}) {
		c[windowUp ? '_onWindowMouseUp' : '_onMouseUp']({...event, ...overrides});
	}
	function remove(ws) {
		const current = sheets[active];
		sheets.splice(sheets.indexOf(ws), 1);
		active = Math.max(0, sheets.indexOf(current));
		view.updateWorksheetByModel();
	}
	return {c, view, model, a, b, sheets, applied, menus, scrolled, pending, scheduled,
		released, start, up, remove, locked: () => locked};
}

for (const windowUp of [false, true]) {
	test('removed fill owner cancels before release ' + (windowUp ? 'outside' : 'inside'), () => {
		const r = runtime();
		r.start();
		r.remove(r.a);
		assert.equal(r.c.isFillHandleMode, false);
		assert.equal(r.a.activeFillHandle, null);
		assert.equal(r.a.fillHandleArea, -1);
		assert.equal(r.b.activeFillHandle, null);
		assert.equal(r.locked(), false);
		assert.deepEqual(r.released, [7]);
		r.up(windowUp);
		r.up(!windowUp);
		assert.equal(r.applied.length, 0);
	});
	test('normal release applies once ' + (windowUp ? 'outside' : 'inside'), () => {
		const r = runtime();
		r.start();
		r.up(windowUp, {ctrlKey: true});
		r.up(!windowUp);
		assert.deepEqual(r.applied, [{id: 'A', end: 3, ctrl: true}]);
		assert.equal(r.c.isFillHandleMode, false);
	});
}

test('fill also starts after stopping cell editing', () => {
	const r = runtime({cellEdit: true});
	r.start();
	r.remove(r.a);
	assert.equal(r.c.isFillHandleMode, false);
	assert.doesNotThrow(() => r.up());
	assert.equal(r.applied.length, 0);
});

test('removing another sheet preserves the owner after its index changes', () => {
	const r = runtime();
	r.view.showWorksheet(1, true);
	r.start();
	r.remove(r.a);
	assert.equal(r.c.isFillHandleMode, true);
	r.up();
	assert.deepEqual(r.applied, [{id: 'B', end: 3, ctrl: undefined}]);
});

test('switching away and back without mouse movement cancels the gesture', () => {
	const r = runtime();
	r.start();
	r.view.showWorksheet(1, true);
	r.view.showWorksheet(0, true);
	r.up();
	assert.equal(r.applied.length, 0);
	assert.equal(r.a.activeFillHandle, null);
});

test('showing the same worksheet preserves the gesture', () => {
	const r = runtime();
	r.start();
	r.view.showWorksheet(0, true);
	r.up();
	assert.equal(r.applied.length, 1);
});

for (const level of ['leave', 'immediate', 'repeat']) {
	test('stale ' + level + ' timer cannot disturb a new gesture on the same worksheet', () => {
		const r = runtime();
		r.start();
		r.c.hasCursor = false;
		r.c._onMouseLeave({x: 0, y: 0});
		let oldTimer = r.c.fillHandleModeTimerId;
		if (level !== 'leave') {
			r.scheduled.get(oldTimer)();
			oldTimer = r.c.fillHandleModeTimerId;
		}
		if (level === 'repeat') {
			r.scheduled.get(oldTimer)();
			oldTimer = r.c.fillHandleModeTimerId;
		}
		const stale = r.scheduled.get(oldTimer);
		r.view.showWorksheet(1, true);
		r.view.showWorksheet(0, true);
		r.start();
		r.c._changeFillHandle2({});
		const currentTimer = r.c.fillHandleModeTimerId;
		const range = r.a.activeFillHandle, scrolls = r.scrolled.length;
		stale();
		assert.equal(r.c.fillHandleModeTimerId, currentTimer);
		assert.ok(r.pending.has(currentTimer));
		assert.equal(r.a.activeFillHandle, range);
		assert.equal(r.scrolled.length, scrolls);
		r.up();
		assert.equal(r.applied.length, 1);
	});
}

test('restoring the removed model does not revive its gesture', () => {
	const r = runtime();
	r.start();
	r.remove(r.a);
	r.sheets.unshift(r.a);
	r.model.setActive(0);
	r.view.wsViews.unshift(r.a);
	r.view.updateWorksheetByModel();
	r.up();
	assert.equal(r.applied.length, 0);
	r.start();
	r.up();
	assert.equal(r.applied.length, 1);
});

test('missing owner is rejected before continuing on another sheet', () => {
	const r = runtime();
	r.start();
	r.sheets.shift();
	assert.doesNotThrow(() => r.c._changeFillHandle({}));
	assert.equal(r.c.isFillHandleMode, false);
	assert.equal(r.b.activeFillHandle, null);
});

test('a replaced worksheet view does not inherit the gesture', () => {
	const r = runtime();
	r.start();
	r.view.wsViews[0] = {...r.a, activeFillHandle: null};
	assert.doesNotThrow(() => r.up());
	assert.equal(r.applied.length, 0);
});

test('normal right release leaves the range for the series menu', () => {
	const r = runtime();
	r.start({button: 2});
	r.up(true, {button: 2});
	assert.equal(r.menus.length, 1);
	assert.equal(r.applied.length, 0);
	assert.ok(r.a.activeFillHandle);
	assert.equal(r.c.isFillHandleMode, false);
	assert.equal(r.c.fillHandleOwner, null);
});

test('right release after deletion does not offer a series menu on another sheet', () => {
	const r = runtime();
	r.start({button: 2});
	r.remove(r.a);
	r.up(true, {button: 2});
	assert.equal(r.menus.length, 0);
	assert.equal(r.applied.length, 0);
});

test('cancellation clears the visible preview before discarding its range', () => {
	const r = runtime();
	r.start();
	const preview = r.a.activeFillHandle;
	const cleaned = [], redrawn = [];
	r.a.cleanSelection = function () { cleaned.push(this.activeFillHandle); };
	r.a._drawSelection = function () { redrawn.push(this.activeFillHandle); };
	r.c._cancelFillHandle();
	assert.deepEqual(cleaned, [preview]);
	assert.deepEqual(redrawn, [null]);
});

test('switching worksheet in horizontal autoscroll prevents vertical autoscroll', () => {
	const r = runtime();
	r.start();
	const axes = [];
	r.a.changeSelectionFillHandle = () => ({col: 1, row: 1});
	r.c.scrollHorizontal = function () { axes.push('horizontal'); r.view.showWorksheet(1, true); };
	r.c.scrollVertical = function () { axes.push('vertical'); };
	r.c._changeFillHandle({});
	assert.deepEqual(axes, ['horizontal']);
	assert.equal(r.c.isFillHandleMode, false);
	assert.equal(r.b.activeFillHandle, null);
});
