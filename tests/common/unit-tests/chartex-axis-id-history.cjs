'use strict';

// Run: node tests/common/unit-tests/chartex-axis-id-history.cjs
// Loads the real history, change and chart model sources into a sandbox and
// checks how ChartEx series axis ids go through history, collaboration and copy.

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source} = require('../../slide/unit-tests/source-harness.cjs');

const files = [
	'common/SerializeCommonWordExcel.js',
	'common/Drawings/Metafile.js',
	'common/HistoryCommon.js',
	'common/Drawings/DrawingsChanges.js',
	'common/Drawings/Format/Format.js',
	'common/Drawings/Format/ChartFormat.js',
	'common/Drawings/Format/ChartEx.js'
];

function stub() {
	const fn = function () {};
	return new Proxy(fn, {
		construct() {
			return stub();
		},
		get(target, key) {
			if (key in target) {
				return target[key];
			}
			if (typeof key === 'symbol') {
				return undefined;
			}
			target[key] = stub();
			return target[key];
		}
	});
}

// History and object table used by the chart model; installed before the model sources
// because they capture AscCommon.History when loaded.
const environment = `
		(function () {
			window.editor = null;
			Asc.editor = null;
			const table = {};
			let nextId = 1;
			AscCommon.g_oIdCounter = {Get_NewId: function () { return 'id' + (nextId++); }};
			AscCommon.g_oTableId = {
				Add: function (object, id) { table[id] = object; },
				Get_ById: function (id) { return table[id] || null; },
				TurnOff: function () {}, TurnOn: function () {}
			};
			const history = {
				enabled: true,
				points: [],
				CanAddChanges: function () { return this.enabled; },
				Add: function (change) {
					const writer = new AscCommon.CMemory();
					writer.WriteString2(change.Class.Get_Id());
					writer.WriteLong(change.Type);
					change.WriteToBinary(writer);
					this.points.push({change: change, data: writer.GetDataUint8(0)});
				}
			};
			AscCommon.History = history;
			globalThis.History = history;
		})();
	`;

function sandbox() {
	const base = {
		console, Math, JSON, Date, Array, Object, String, Number, Boolean, Error, TypeError, RangeError,
		RegExp, Map, Set, WeakMap, Uint8Array, Int32Array, Float32Array, Float64Array, ArrayBuffer,
		DataView, TextDecoder, TextEncoder, parseInt, parseFloat, isNaN, isFinite, setTimeout, clearTimeout,
		navigator: {userAgent: 'node', platform: 'node'}, location: {href: ''}
	};
	const global = new Proxy(base, {
		has() {
			return true;
		},
		get(target, key) {
			if (key in target) {
				return target[key];
			}
			if (typeof key === 'symbol') {
				return undefined;
			}
			if (key === 'window' || key === 'self' || key === 'globalThis') {
				return global;
			}
			target[key] = stub();
			return target[key];
		}
	});
	vm.createContext(global);
	for (const file of files) {
		if (file === 'common/Drawings/Format/Format.js') {
			vm.runInContext(environment, global);
		}
		vm.runInContext(source(file), global, {filename: file});
	}
	return global;
}

function receive(env, data) {
	const reader = new env.AscCommon.FT_Stream2(data, data.length);
	const object = env.AscCommon.g_oTableId.Get_ById(reader.GetString2());
	const type = reader.GetLong();
	const change = new env.AscDFH.changesFactory[type](object);
	change.ReadFromBinary(reader);
	return change;
}

function seriesWithAxes(env, ids) {
	const series = new env.AscFormat.CSeries();
	for (const id of ids) {
		series.addAxisId(id);
	}
	return series;
}

function chartExPlotArea(env, ids) {
	const plotArea = new env.AscFormat.CPlotArea();
	const region = new env.AscFormat.CPlotAreaRegion();
	region.addSeries(seriesWithAxes(env, ids), 0);
	plotArea.setPlotAreaRegion(region);
	for (const id of ids) {
		const axis = new env.AscFormat.CAxis();
		axis.setAxId(id);
		plotArea.addAxis(axis);
	}
	return plotArea;
}

test('reading series axis ids with history on keeps the ids', () => {
	const env = sandbox();
	const series = seriesWithAxes(env, [0, 1]);
	assert.deepEqual(Array.from(series.axisId), [0, 1]);
});

test('axis id change is rebuilt by the change factory on the other side', () => {
	const env = sandbox();
	const series = seriesWithAxes(env, [0, 1]);
	const points = env.AscCommon.History.points.filter(point => point.change.Class === series);
	assert.equal(points.length, 2);

	env.AscCommon.History.enabled = false;
	const remote = new env.AscFormat.CSeries();
	const received = points.map(point => receive(env, point.data));
	for (const change of received) {
		assert.equal(change.Class, series);
		change.Class = remote;
		change.Load();
	}
	assert.deepEqual(Array.from(remote.axisId), [0, 1]);

	received[1].Undo();
	received[0].Undo();
	assert.deepEqual(Array.from(remote.axisId), []);
	received[0].Redo();
	received[1].Redo();
	assert.deepEqual(Array.from(remote.axisId), [0, 1]);
});

test('undo and redo of axis id changes restore the ids, including zero', () => {
	const env = sandbox();
	const series = seriesWithAxes(env, [0, 1]);
	const changes = env.AscCommon.History.points.filter(point => point.change.Class === series).map(point => point.change);
	env.AscCommon.History.enabled = false;

	changes[1].Undo();
	assert.deepEqual(Array.from(series.axisId), [0]);
	changes[0].Undo();
	assert.deepEqual(Array.from(series.axisId), []);
	changes[0].Redo();
	changes[1].Redo();
	assert.deepEqual(Array.from(series.axisId), [0, 1]);
});

test('series copy keeps the axis ids', () => {
	const env = sandbox();
	const copy = seriesWithAxes(env, [0, 1]).createDuplicate();
	assert.deepEqual(Array.from(copy.axisId), [0, 1]);
});

test('ChartEx plot area copy keeps series links to its own axes', () => {
	const env = sandbox();
	const copy = chartExPlotArea(env, [3, 7]).createDuplicate();
	const axisIds = Array.from(copy.axId, axis => axis.axId);
	const links = Array.from(copy.plotAreaRegion.series[0].axisId);
	assert.deepEqual(links, [3, 7]);
	assert.deepEqual(axisIds, [3, 7]);
	assert.ok(links.every(id => axisIds.includes(id)));
});

test('ChartEx plot area copy keeps large axis ids through history', () => {
	// the binary reader returns ids above 2^31 - 1 as negative numbers
	for (const ids of [[0, 4294967295 | 0], [2147483648 | 0, 5]]) {
		const env = sandbox();
		const history = env.AscCommon.History;
		const original = chartExPlotArea(env, ids);
		const start = history.points.length;
		const copy = original.createDuplicate();
		const changes = history.points.slice(start).filter(point => point.change.Type === env.AscDFH.historyitem_CatAxSetAxId);
		const received = Array.from(changes, point => receive(env, point.data).New);
		history.enabled = false;
		for (const point of [...changes].reverse()) {
			point.change.Undo();
		}
		for (const point of changes) {
			point.change.Redo();
		}
		assert.deepEqual(Array.from(copy.axId, axis => axis.axId), ids);
		assert.deepEqual(received, ids);
	}
});

test('regular plot area copy still renumbers axes and relinks its chart', () => {
	const env = sandbox();
	const plotArea = new env.AscFormat.CPlotArea();
	const chart = new env.AscFormat.CBarChart();
	const catAx = new env.AscFormat.CCatAx();
	const valAx = new env.AscFormat.CValAx();
	catAx.setAxId(5);
	valAx.setAxId(6);
	plotArea.addAxis(catAx);
	plotArea.addAxis(valAx);
	plotArea.addChart(chart, 0);
	chart.addAxId(catAx);
	chart.addAxId(valAx);

	const copy = plotArea.createDuplicate();
	const ids = Array.from(copy.axId, axis => axis.axId);
	assert.equal(ids.length, 2);
	assert.ok(!ids.includes(5) && !ids.includes(6));
	assert.deepEqual(copy.charts[0].axId, copy.axId);
});
