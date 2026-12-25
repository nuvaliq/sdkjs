'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const format = source('common/Drawings/Format/ChartFormat.js');
const space = source('common/Drawings/Format/ChartSpace.js');

const methods = {
	CSeriesBase: ['updateData'],
	CChartRefBase: ['getFormula', 'hasFormula'],
	CStrRef: ['setStrCache', 'updateCache', 'updateCacheWithHistory', 'getValues'],
	CStrCache: ['removeDPt', 'removeAllPts', 'addPt', 'setPtCount', 'update', 'updateWithHistory', 'getPtByIndex', 'getValues'],
	CCat: ['update', 'updateWithHistory', 'getFormula'],
	CTx: ['updateWithHistory']
};

function chart({ranges = {}, names = {}} = {}) {
	const context = vm.createContext({
		Asc: {c_oAscError: {ID: {No: 0, DataRangeError: 1}}},
		AscDFH: {historyitem_type_MultiLvlStrRef: 'multiLvlStrRef'},
		AscCommon: {History: {CanAddChanges: () => false}},
		AscFormat: {
			ExecuteNoHistory: (fn, self, args) => fn.apply(self, args || []),
			fParseChartFormula: formula => ranges[formula] || []
		}
	});
	vm.runInContext(`
		function CStringPoint() { this.idx = null; this.val = null; }
		CStringPoint.prototype.setIdx = function (idx) { this.idx = idx; };
		CStringPoint.prototype.setVal = function (val) { this.val = val; };
		CStringPoint.prototype.setParent = function () {};
		AscFormat.CStringPoint = CStringPoint;
		function CStrCache() { this.pts = []; this.ptCount = null; }
		CStrCache.prototype.setParentToChild = function () {};
		function CStrRef() { this.f = null; this.strCache = null; this.notifications = 0; }
		CStrRef.prototype.setParentToChild = function () {};
		CStrRef.prototype.getObjectType = function () { return 'strRef'; };
		CStrRef.prototype.onUpdateCache = function () { ++this.notifications; };
		function CCat() { this.numRef = this.numLit = this.strRef = this.strLit = this.multiLvlStrRef = this.calculatedRef = null; }
		function CTx() { this.strRef = null; }
		function CSeriesBase() { this.errBars = []; }
	`, context);
	for (const [type, list] of Object.entries(methods)) {
		for (const name of list) {
			context.method = vm.runInContext('(' + method(format, name, type + '.prototype.') + ')', context);
			vm.runInContext((type === 'CChartRefBase' ? 'CStrRef' : type) + '.prototype.' + name + ' = method;', context);
		}
	}
	// The series update may call other series methods; take them from the source as well.
	const seriesUpdate = method(format, 'updateData', 'CSeriesBase.prototype.');
	for (const [, name] of seriesUpdate.matchAll(/\bthis\.(\w+)\(/g)) {
		if (format.includes('CSeriesBase.prototype.' + name + ' =')) {
			context.method = vm.runInContext('(' + method(format, name, 'CSeriesBase.prototype.') + ')', context);
			vm.runInContext('CSeriesBase.prototype.' + name + ' = method;', context);
		}
	}
	context.names = names;
	vm.runInContext(`
		CCat.prototype.setValues = function (formula) {
			const name = names[formula.slice(1)];
			if (!name) {
				return {error: Asc.c_oAscError.ID.DataRangeError};
			}
			this.strRef = new CStrRef();
			this.strRef.f = name;
			return {error: Asc.c_oAscError.ID.No};
		};
	`, context);
	return vm.runInContext('({CStrRef, CStrCache, CStringPoint, CCat, CTx, CSeriesBase})', context);
}

function cachedRef(types, f, values) {
	const ref = new types.CStrRef();
	ref.f = f;
	if (values) {
		ref.strCache = new types.CStrCache();
		values.forEach((value, idx) => {
			const pt = new types.CStringPoint();
			pt.setIdx(idx);
			pt.setVal(value);
			ref.strCache.pts.push(pt);
		});
		ref.strCache.ptCount = values.length;
	}
	return ref;
}

function category(types, ref) {
	const cat = new types.CCat();
	cat.strRef = ref;
	return cat;
}

function sheet(values) {
	return {
		getRowHidden: () => false,
		getColHidden: () => false,
		getCell3: row => ({getValueWithFormat: () => values[row], getNumFormatStr: () => 'General'})
	};
}

const labels = ref => Array.from(ref.getValues());
const months = ['January', 'February', 'March'];
const range = values => [{worksheet: sheet(values), bbox: {r1: 0, c1: 0, r2: values.length - 1, c2: 0}}];

test('category labels without a reference survive a series data update', () => {
	const types = chart();
	const series = new types.CSeriesBase();
	series.cat = category(types, cachedRef(types, null, months));
	series.updateData();
	assert.deepEqual(labels(series.cat.strRef), months);
	assert.equal(series.cat.strRef.strCache.ptCount, 3);
	assert.equal(series.cat.calculatedRef, series.cat.strRef);
	assert.equal(series.cat.strRef.notifications, 1);
});

test('a workbook name called null does not replace category labels without a reference', () => {
	const types = chart({ranges: {'Sheet1!A1:A3': range(['North', 'South', 'West'])}, names: {null: 'Sheet1!A1:A3'}});
	const cat = category(types, cachedRef(types, null, months));
	cat.update();
	assert.equal(cat.calculatedRef, cat.strRef);
	assert.deepEqual(labels(cat.calculatedRef), months);
});

test('a series name without a reference survives a data update', () => {
	const types = chart();
	const series = new types.CSeriesBase();
	series.tx = new types.CTx();
	series.tx.strRef = cachedRef(types, null, ['Orders']);
	series.updateData();
	assert.deepEqual(labels(series.tx.strRef), ['Orders']);
	assert.equal(series.tx.strRef.notifications, 1);
});

test('labels without a reference and without values get an empty cache', () => {
	const types = chart();
	const ref = cachedRef(types, null);
	assert.deepEqual(labels(ref), []);
	assert.equal(ref.strCache.ptCount, 0);
	assert.equal(ref.notifications, 1);
});

test('labels whose reference cannot be resolved keep their values', () => {
	const types = chart();
	const ref = cachedRef(types, '#REF!$A$1:$A$3', months);
	ref.updateCache();
	assert.deepEqual(labels(ref), months);
	assert.equal(ref.notifications, 1);
});

test('labels with a reference are read from the worksheet', () => {
	const types = chart({ranges: {'Sheet1!A1:A3': range(['North', 'South', 'West'])}, names: {'Sheet1!A1:A3': 'Sheet1!A1:A3'}});
	const series = new types.CSeriesBase();
	series.cat = category(types, cachedRef(types, 'Sheet1!A1:A3', months));
	series.updateData();
	assert.notEqual(series.cat.calculatedRef, series.cat.strRef);
	assert.deepEqual(labels(series.cat.calculatedRef), ['North', 'South', 'West']);
	assert.deepEqual(labels(series.cat.strRef), ['North', 'South', 'West']);
	assert.equal(series.cat.strRef.strCache.ptCount, 3);
});

function cacheMatchesWorkbook(ref, ranges) {
	const isEqual = vm.runInNewContext('(' + method(space, 'isEqualCacheAndWorkbookData', 'CChartSpace.prototype.') + ')', {
		AscFormat: {fParseChartFormula: formula => ranges[formula] || []}
	});
	return isEqual.call({getAllSeries: () => [{cat: {strRef: ref}}]});
}

function workbookRange(values) {
	const worksheet = {_getCell: (row, col, fill) => fill({getValue: () => values[row]})};
	return [{worksheet, bbox: {r1: 0, c1: 0, r2: values.length - 1, c2: 0}}];
}

test('labels without a reference are not compared with a workbook name called null', () => {
	const types = chart();
	const ref = cachedRef(types, null, months);
	assert.equal(cacheMatchesWorkbook(ref, {null: workbookRange(['North', 'South', 'West'])}), true);
});

test('labels with a reference are still compared with the workbook', () => {
	const types = chart();
	const ranges = {'Sheet1!A1:A3': workbookRange(['North', 'South', 'West'])};
	assert.equal(cacheMatchesWorkbook(cachedRef(types, 'Sheet1!A1:A3', months), ranges), false);
	assert.equal(cacheMatchesWorkbook(cachedRef(types, 'Sheet1!A1:A3', ['North', 'South', 'West']), ranges), true);
});
