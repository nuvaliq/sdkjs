'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const {method} = require('../../slide/unit-tests/source-harness.cjs');
const root = path.resolve(__dirname, '../../..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');

function runtime(multiple = false, synchronous = false) {
	const effects = [];
	const states = {kOff: 0, kOn: 1, kMultiple: 2};
	const context = vm.createContext({c_oAscFormatPainterState: states,
		AscCommon: {c_oAscFormatPainterState: states},
		AscCommonExcel: {
			preparePromoteFromTo: () => true,
			promoteFromTo(from, source, to, target) {
				effects.push('apply');
				assert.ok(source, 'The source worksheet must still exist');
				target.style = source.style;
			}
		}});
	const painter = read('common/editorscommon.js');
	vm.runInContext(painter.slice(painter.indexOf('function CFormatPainter('),
		painter.indexOf('function CFormattingPasteDataBase(')), context);
	const load = (file, name, prefix) => vm.runInContext('(' + method(read(file), name, prefix) + ')', context);
	const api = {retrieveFormatPainterData: () => ({range: {
		getLast: () => ({c1: 0, r1: 0, c2: 0, r2: 0})}, ws: source})};
	const source = {style: 'source'};
	api.formatPainter = new context.CFormatPainter(api);
	for (const name of ['getFormatPainterData', 'getFormatPainterState', 'checkFormatPainterData',
		'clearFormatPainterData']) {
		api[name] = load('common/apiBase.js', name, 'baseEditorsApi.prototype.');
	}
	let pending;
	const range = {clone: () => range};
	const target = {style: 'target', selectionRange: {getLast: () => range},
		isUserProtectedRangesIntersection: () => false, getSheetProtection: () => false};
	const workbook = {Api: api, controller: {}, getWorksheet: () => view,
		handlers: {trigger: () => effects.push('stopped')}};
	for (const name of ['formatPainter', 'getFormatPainterSheet', '_onStopFormatPainter']) {
		workbook[name] = load('cell/view/WorkbookView.js', name, 'WorkbookView.prototype.');
	}
	api.changeFormatPainterState = state => {
		api.formatPainter.putState(state);
		workbook.formatPainter(state);
	};
	const view = {model: target, workbook,
		cleanSelection: () => effects.push('clean'), draw: () => effects.push('draw'),
		updateSelectionWithSparklines() {},
		_updateRange: () => effects.push('update'),
		_isLockedCells(range, type, callback) {
			pending = callback;
			if (synchronous) callback(true);
		},
		handlers: {trigger(name) {
			if (name === 'onStopFormatPainter') workbook._onStopFormatPainter(true);
		}}};
	view.applyFormatPainter = load('cell/view/WorksheetView.js', 'applyFormatPainter', 'WorksheetView.prototype.');
	function start() { api.changeFormatPainterState(multiple ? states.kMultiple : states.kOn); }
	start();
	effects.length = 0;
	return {api, workbook, view, effects, target, states, start,
		pending: () => pending, cancel: () => workbook._onStopFormatPainter()};
}

for (const success of [true, false]) {
	test('cancelled format ignores late ' + (success ? 'success' : 'refusal'), () => {
		const r = runtime();
		r.view.applyFormatPainter();
		r.cancel();
		r.effects.length = 0;
		r.pending()(success);
		assert.deepEqual(r.effects, []);
		assert.equal(r.target.style, 'target');
	});
	test('late response cannot stop a restarted source with the same coordinates: ' + success, () => {
		const r = runtime();
		r.view.applyFormatPainter();
		const old = r.pending(), data = r.api.getFormatPainterData();
		r.cancel();
		r.start();
		assert.notEqual(r.api.getFormatPainterData(), data);
		r.effects.length = 0;
		old(success);
		assert.deepEqual(r.effects, []);
		assert.equal(r.api.getFormatPainterState(), r.states.kOn);
		r.view.applyFormatPainter();
		r.pending()(true);
		assert.equal(r.target.style, 'source');
	});
}

for (const multiple of [false, true]) {
	for (const synchronous of [false, true]) {
		test('normal format: multiple=' + multiple + ', synchronous=' + synchronous, () => {
			const r = runtime(multiple, synchronous);
			r.view.applyFormatPainter();
			if (!synchronous) r.pending()(true);
			assert.equal(r.target.style, 'source');
			assert.equal(r.effects.filter(effect => effect === 'apply').length, 1);
			assert.equal(r.api.getFormatPainterState(), multiple ? r.states.kMultiple : r.states.kOff);
			if (multiple) {
				r.view.applyFormatPainter();
				if (!synchronous) r.pending()(true);
				assert.equal(r.effects.filter(effect => effect === 'apply').length, 2);
			}
		});
	}
	test('active refusal preserves the expected mode: multiple=' + multiple, () => {
		const r = runtime(multiple);
		r.view.applyFormatPainter();
		r.pending()(false);
		assert.equal(r.target.style, 'target');
		assert.ok(!r.effects.includes('apply'));
		assert.equal(r.api.getFormatPainterState(), multiple ? r.states.kMultiple : r.states.kOff);
	});
}

for (const change of ['off', 'clear']) {
	test('invalid callback exits before any effects: ' + change, () => {
		const r = runtime();
		r.view.applyFormatPainter();
		if (change === 'off') r.api.formatPainter.putState(r.states.kOff);
		else r.api.clearFormatPainterData();
		r.pending()(true);
		assert.deepEqual(r.effects, []);
	});
}

test('collaborative bookkeeping finishes before an ignored application callback', () => {
	const r = runtime();
	r.view.applyFormatPainter();
	r.cancel();
	r.effects.length = 0;
	const onReply = vm.runInNewContext('(' + method(read('cell/model/CollaborativeEditing.js'),
		'onCallbackAskLock', 'CCollaborativeEditing.prototype.') + ')', {
		asc_applyFunction: (callback, success) => callback(success),
		Asc: {editor: {frameManager: {endLoadOleEditor() {}}}}
	});
	const collaboration = {m_arrCheckLocks: [], m_bGlobalLockEditCell: true, globalLock: true,
		Set_GlobalLock(value) { this.globalLock = value; }};
	onReply.call(collaboration, {lock: true}, r.pending());
	assert.equal(collaboration.globalLock, false);
	assert.equal(collaboration.m_bGlobalLockEditCell, false);
	assert.deepEqual(r.effects, []);
});
