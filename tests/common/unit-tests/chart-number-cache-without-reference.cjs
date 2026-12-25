'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const format = source('common/Drawings/Format/ChartFormat.js');

const parsedRefs = new Map();
const context = vm.createContext({
	Asc: {c_oAscError: {ID: {No: 0}}, Range: class {}},
	AscCommon: {History: {CanAddChanges: () => false}, gc_nMaxRow: 1048576},
	AscFormat: {
		isRealNumber: Number.isFinite,
		ExecuteNoHistory: (fn, self, args) => fn.apply(self, args),
		fParseChartFormula: formula => parsedRefs.get(formula) || [],
		CNumericPoint: class {
			setIdx(idx) { this.idx = idx; }
			setVal(val) { this.val = val; }
			setFormatCode(code) { this.formatCode = code; }
			setParent() {}
		}
	},
	isObjectSeries: object => !!(object && object.isSeries)
});

function load(className, name) {
	return vm.runInContext('(' + method(format, name, className + '.prototype.') + ')', context);
}

class NumLit {
	constructor() {
		this.pts = [];
		this.ptCount = null;
		this.formatCode = null;
	}
	setParentToChild() {}
}
for (const name of ['setPtCount', 'setFormatCode', 'addPt', 'removeDPt', 'removeAllPts', 'getPtByIndex', 'getPtCount', 'updateWithHistory', 'hasDrawablePoints'])
	NumLit.prototype[name] = load('CNumLit', name);
context.CNumLit = NumLit;

class NumRef {
	constructor(f, cache) {
		this.f = f;
		this.numCache = cache || null;
		this.cacheUpdates = 0;
	}
	setNumCache(cache) { this.numCache = cache; }
	clearDataCache() { this.numCache = null; }
	onUpdateCache() { ++this.cacheUpdates; }
}
for (const name of ['updateCache', 'updateCacheWithHistory', 'getValuesCount', 'hasFormula'])
	NumRef.prototype[name] = load('CNumRef', name);

// The real category update first tries the formula on a throwaway category; a missing reference never parses.
context.CCat = class { setValues() { return {error: 1}; } };

const updateYVal = load('CYVal', 'updateWithHistory');
const updateCat = load('CCat', 'updateWithHistory');
const updateMinusPlus = load('CMinusPlus', 'updateWithHistory');
const updateErrBars = load('CErrBars', 'updateWithHistory');
const updateSeries = load('CSeriesBase', 'updateData');
const seriesMethods = {};
for (const name of ['hasNumberRefWithoutFormula', 'isValuesHidden'])
	seriesMethods[name] = load('CSeriesBase', name);

function cache(values, formatCode = '0.00', ptCount = values.length) {
	const lit = new NumLit();
	lit.pts = values.map((val, idx) => ({idx, val, setParent() {}}));
	lit.ptCount = ptCount;
	lit.formatCode = formatCode;
	return lit;
}

function sheet(values, hiddenRows = []) {
	return {
		hiddenManager: {
			getHiddenRowsCount: (r1, r2) => hiddenRows.filter(row => row >= r1 && row < r2).length,
			getHiddenColsCount: () => 0
		},
		isTableTotalRow: () => false,
		getRowHidden: row => hiddenRows.includes(row),
		getColHidden: () => false,
		getCell3: row => ({
			getNumberValue: () => values[row],
			getValueForEdit: () => values[row] === undefined ? '' : String(values[row]),
			getValue: () => values[row] === undefined ? '' : String(values[row]),
			getNumFormatStr: () => 'General'
		})
	};
}

function linkRange(formula, values, hiddenRows) {
	const bbox = {r1: 0, c1: 0, r2: values.length - 1, c2: 0, getWidth: () => 1, getHeight: () => values.length};
	parsedRefs.set(formula, [{worksheet: sheet(values, hiddenRows), bbox, getMinimalCellsRange: () => ({bbox})}]);
}

function series({val, yVal, valLit, cat, xVal, plus, minus}) {
	const result = {isSeries: true, isHidden: undefined, errBars: []};
	for (const [name, ref] of [['val', val], ['yVal', yVal]]) {
		if (!ref)
			continue;
		result[name] = {numRef: ref, parent: result, updateWithHistory: updateYVal};
		ref.parent = result[name];
	}
	if (valLit)
		result.val = {numLit: valLit, parent: result, updateWithHistory: updateYVal};
	for (const [name, ref] of [['cat', cat], ['xVal', xVal]]) {
		if (!ref)
			continue;
		result[name] = {numRef: ref, parent: result, updateWithHistory: updateCat, getFormula: () => '=' + ref.f};
		ref.parent = result[name];
	}
	if (plus || minus) {
		const errBars = {parent: result, updateWithHistory: updateErrBars};
		for (const [name, ref] of [['plus', plus], ['minus', minus]]) {
			if (!ref)
				continue;
			errBars[name] = {numRef: ref, parent: errBars, updateWithHistory: updateMinusPlus};
			ref.parent = errBars[name];
		}
		result.errBars.push(errBars);
	}
	for (const name of ['hasNumberRefWithoutFormula', 'isValuesHidden'])
		result[name] = seriesMethods[name];
	return result;
}

function visibleCount(list) {
	return list.filter(item => !item.isHidden).length;
}

function recalc(...list) {
	recalcAs(0, ...list);
}

function recalcAs(displayEmptyCellsAs, ...list) {
	for (const item of list)
		updateSeries.call(item, displayEmptyCellsAs, false);
}

function values(numRef) {
	return numRef.numCache.pts.map(pt => pt.val);
}

test('series values without a formula keep their cached points after a data edit', () => {
	for (const f of [undefined, null, '']) {
		const val = new NumRef(f, cache([16, 21, 49]));
		const pie = series({val});
		recalc(pie);
		assert.deepEqual(values(val), [16, 21, 49]);
		assert.equal(val.numCache.ptCount, 3);
		assert.equal(val.numCache.formatCode, '0.00');
		assert.equal(pie.isHidden, false);
		assert.equal(val.cacheUpdates, 1);
	}
});

test('numeric category labels without a formula survive an edit of the linked values', () => {
	linkRange('Sheet1!B2:B4', [10, 26, 34]);
	const val = new NumRef('Sheet1!B2:B4', cache([10, 17, 34], 'General'));
	const cat = new NumRef(undefined, cache([2023, 2024, 2025], 'General'));
	const columns = series({val, cat});
	recalc(columns);
	assert.deepEqual(values(val), [10, 26, 34]);
	assert.deepEqual(values(cat), [2023, 2024, 2025]);
	assert.equal(cat.numCache.ptCount, 3);
	assert.equal(columns.isHidden, false);
});

test('x values without a formula keep their points and leave the series visible', () => {
	linkRange('Sheet1!B2:B4', [1, 2, 3]);
	const val = new NumRef('Sheet1!B2:B4', cache([1, 2, 3], 'General'));
	const xVal = new NumRef('', cache([0.5, 1.5, 2.5]));
	const scatter = series({val, xVal});
	recalc(scatter);
	assert.deepEqual(values(xVal), [0.5, 1.5, 2.5]);
	assert.equal(xVal.numCache.ptCount, 3);
	assert.equal(scatter.isHidden, false);
});

test('error bar amounts without a formula keep their points and leave the series visible', () => {
	linkRange('Sheet1!B2:B4', [1, 2, 3]);
	const val = new NumRef('Sheet1!B2:B4', cache([1, 2, 3], 'General'));
	const plus = new NumRef(null, cache([5], 'General', 1));
	const bars = series({val, plus});
	recalc(bars);
	assert.deepEqual(values(plus), [5]);
	assert.equal(plus.numCache.ptCount, 1);
	assert.equal(bars.isHidden, false);
});

test('a linked formula still replaces the cached points with the cell values', () => {
	linkRange('Sheet1!B2:B4', [16, 26, 49]);
	const val = new NumRef('Sheet1!B2:B4', cache([16, 21, 49]));
	const pie = series({val});
	recalc(pie);
	assert.deepEqual(values(val), [16, 26, 49]);
	assert.equal(val.numCache.ptCount, 3);
	assert.equal(val.numCache.formatCode, 'General');
	assert.equal(pie.isHidden, false);
});

test('a broken reference keeps the cached points as before', () => {
	const val = new NumRef('Sheet1!#REF!', cache([16, 21, 49]));
	const pie = series({val});
	recalc(pie);
	assert.deepEqual(values(val), [16, 21, 49]);
	assert.equal(val.numCache.ptCount, 3);
	assert.equal(pie.isHidden, false);
});

test('values without a formula or a cache stay empty and hide the series', () => {
	const val = new NumRef(undefined);
	const empty = series({val});
	recalc(empty);
	assert.deepEqual(val.numCache.pts, []);
	assert.equal(val.numCache.ptCount, 0);
	assert.equal(val.numCache.formatCode, 'General');
	assert.equal(empty.isHidden, true);
});

test('an empty series without a formula stays hidden next to a linked one after repeated edits', () => {
	linkRange('Sheet1!B2:B4', [10, 26, 34]);
	const linked = series({val: new NumRef('Sheet1!B2:B4', cache([10, 17, 34], 'General'))});
	const withoutCache = series({val: new NumRef(undefined)});
	const withoutPoints = series({val: new NumRef('', cache([]))});
	recalc(linked, withoutCache, withoutPoints);
	recalc(linked, withoutCache, withoutPoints);
	assert.deepEqual([linked, withoutCache, withoutPoints].map(item => item.isHidden), [false, true, true]);
});

test('an explicit zero point count hides the series and keeps the stored points', () => {
	const val = new NumRef(undefined, cache([16, 21, 49], '0.00', 0));
	const pie = series({val});
	recalc(pie);
	assert.equal(pie.isHidden, true);
	assert.equal(val.numCache.ptCount, 0);
	assert.deepEqual(values(val), [16, 21, 49]);
});

test('a series whose source rows are hidden stays hidden', () => {
	linkRange('Sheet1!B2:B4', [10, 26, 34], [0, 1, 2]);
	const val = new NumRef('Sheet1!B2:B4', cache([10, 17, 34], 'General'));
	const cat = new NumRef(undefined, cache([2023, 2024, 2025], 'General'));
	const hidden = series({val, cat});
	recalc(hidden);
	assert.equal(hidden.isHidden, true);
	assert.deepEqual(values(cat), [2023, 2024, 2025]);
});

test('counting values of a cleared cache finds the owning series through its parents', () => {
	const val = new NumRef(undefined, cache([16, 21, 49]));
	const pie = series({val});
	val.clearDataCache();
	assert.equal(val.getValuesCount(), 0);
	assert.equal(pie.isHidden, true);

	const cat = new NumRef(undefined, cache([2023, 2024, 2025]));
	const columns = series({val: new NumRef(undefined, cache([1, 2, 3])), cat});
	recalc(columns);
	cat.clearDataCache();
	assert.equal(cat.getValuesCount(), 0);
	assert.equal(columns.isHidden, false);
});

test('a number cache asked to update from an empty formula keeps its points, count and format', () => {
	for (const f of [undefined, null, '']) {
		const lit = cache([16, 21, 49]);
		lit.updateWithHistory(f, 0, false, null);
		assert.deepEqual(lit.pts.map(pt => pt.val), [16, 21, 49]);
		assert.equal(lit.ptCount, 3);
		assert.equal(lit.formatCode, '0.00');
	}
});

test('hidden values stay hidden when visible linked sources are followed by numbers without a formula', () => {
	linkRange('Sheet1!C1:C3', [10, 26, 34]);
	linkRange('Sheet1!B4:B6', [16, 21, 49], [0, 1, 2]);
	linkRange('Sheet1!A1:A3', [2023, 2024, 2025]);
	linkRange('Sheet1!D1:D3', [1, 1, 1]);
	const regular = series({val: new NumRef('Sheet1!C1:C3')});
	const withLabels = series({
		val: new NumRef('Sheet1!B4:B6', cache([16, 21, 49])),
		cat: new NumRef('Sheet1!A1:A3', cache([2023, 2024, 2025])),
		plus: new NumRef(null, cache([5]))
	});
	const withBars = series({
		val: new NumRef('Sheet1!B4:B6', cache([16, 21, 49])),
		plus: new NumRef('Sheet1!D1:D3', cache([1, 1, 1])),
		minus: new NumRef(null, cache([5]))
	});
	for (const item of [withLabels, withBars]) {
		for (let i = 0; i < 2; ++i) {
			recalc(regular, item);
			assert.equal(item.isHidden, true);
			assert.equal(visibleCount([regular, item]), 1);
		}
	}
});

test('an empty value list stays hidden next to a linked series when its labels have no formula', () => {
	linkRange('Sheet1!C1:C3', [10, 26, 34]);
	const regular = series({val: new NumRef('Sheet1!C1:C3')});
	const years = () => new NumRef(null, cache([2023, 2024, 2025]));
	const noPoints = series({valLit: cache([], '0.00', 3), cat: years()});
	const zeroCount = series({valLit: cache([16, 21, 49], '0.00', 0), cat: years()});
	const noValues = series({cat: years()});
	const filled = series({valLit: cache([16, 21, 49]), cat: years()});
	for (let i = 0; i < 2; ++i) {
		recalc(regular, noPoints, zeroCount, noValues, filled);
		assert.deepEqual([noPoints, zeroCount, noValues, filled].map(item => item.isHidden), [true, true, true, false]);
		assert.deepEqual(values(noPoints.cat.numRef), [2023, 2024, 2025]);
	}
});

test('scatter y values without a formula keep their points and decide visibility', () => {
	linkRange('Sheet1!A1:A3', [1, 2, 3]);
	const yVal = new NumRef(undefined, cache([16, 21, 49]));
	const scatter = series({yVal, xVal: new NumRef('Sheet1!A1:A3', cache([1, 2, 3], 'General'))});
	recalc(scatter);
	assert.deepEqual(values(yVal), [16, 21, 49]);
	assert.equal(yVal.numCache.ptCount, 3);
	assert.equal(scatter.isHidden, false);

	yVal.clearDataCache();
	assert.equal(yVal.getValuesCount(), 0);
	assert.equal(scatter.isHidden, true);

	const empty = series({yVal: new NumRef(undefined, cache([])), xVal: new NumRef('Sheet1!A1:A3', cache([1, 2, 3], 'General'))});
	recalc(empty);
	assert.equal(empty.isHidden, true);
});

test('values without a stored point count stay visible next to sources that are recalculated after them', () => {
	linkRange('Sheet1!C1:C3', [10, 26, 34]);
	linkRange('Sheet1!A1:A3', [2023, 2024, 2025]);
	linkRange('Sheet1!D1:D3', [1, 1, 1]);
	const regular = series({val: new NumRef('Sheet1!C1:C3')});
	const missingCount = () => cache([16, 21, 49], '0.00', null);
	const withLinkedLabels = series({val: new NumRef(null, missingCount()), cat: new NumRef('Sheet1!A1:A3')});
	const literal = series({valLit: missingCount(), plus: new NumRef(null, cache([5])), minus: new NumRef('Sheet1!D1:D3')});
	for (const item of [withLinkedLabels, literal]) {
		for (let i = 0; i < 2; ++i) {
			recalc(regular, item);
			assert.equal(item.isHidden, false);
			assert.equal(visibleCount([regular, item]), 2);
		}
	}
	assert.deepEqual(values(withLinkedLabels.val.numRef), [16, 21, 49]);
	assert.equal(withLinkedLabels.val.numRef.numCache.ptCount, null);
	assert.equal(literal.val.numLit.ptCount, null);
});

test('linked values on empty cells stay hidden next to labels without a formula unless gaps are drawn as zeros', () => {
	linkRange('Sheet1!C1:C3', [10, 26, 34]);
	linkRange('Sheet1!G1:G3', [undefined, undefined, undefined]);
	const regular = series({val: new NumRef('Sheet1!C1:C3')});
	const gaps = series({val: new NumRef('Sheet1!G1:G3'), cat: new NumRef(null, cache([2023, 2024, 2025]))});
	for (let i = 0; i < 2; ++i) {
		recalcAs(1, regular, gaps);
		assert.equal(gaps.val.numRef.numCache.pts.length, 0);
		assert.equal(gaps.isHidden, true);
		assert.equal(visibleCount([regular, gaps]), 1);
	}
	recalcAs(2, regular, gaps);
	assert.equal(gaps.val.numRef.numCache.pts.length, 3);
	assert.equal(gaps.isHidden, false);
	assert.deepEqual(values(gaps.cat.numRef), [2023, 2024, 2025]);
});

test('a cache without points and without a formula drops its stale point count like before', () => {
	linkRange('Sheet1!C1:C3', [10, 26, 34]);
	linkRange('Sheet1!A1:A3', [2023, 2024, 2025]);
	const regular = series({val: new NumRef('Sheet1!C1:C3')});
	const ring = series({val: new NumRef(undefined, cache([], '0.00', 3)), cat: new NumRef('Sheet1!A1:A3')});
	const wide = series({val: new NumRef('', cache([], '0.00', 12))});
	for (let i = 0; i < 2; ++i) {
		recalc(regular, ring, wide);
		assert.equal(ring.val.numRef.numCache.ptCount, 0);
		assert.equal(wide.val.numRef.numCache.ptCount, 0);
		assert.deepEqual([ring.isHidden, wide.isHidden], [true, true]);
		assert.equal(regular.val.numRef.numCache.ptCount, 3);
	}
	assert.equal(ring.val.numRef.numCache.formatCode, 'General');
});

test('sparse points without a stored count are kept as they are', () => {
	const sparse = cache([16, 21, 49], '0.00', null);
	sparse.pts.forEach((pt, i) => { pt.idx = [5, 0, 2][i]; });
	const val = new NumRef(undefined, sparse);
	const pie = series({val});
	recalc(pie);
	recalc(pie);
	assert.equal(sparse.ptCount, null);
	assert.equal(sparse.formatCode, '0.00');
	assert.deepEqual(sparse.pts.map(pt => [pt.idx, pt.val]), [[5, 16], [0, 21], [2, 49]]);
	assert.equal(pie.isHidden, false);
});

test('linked values left with points but a zero count by a hidden total row stay hidden next to labels without a formula', () => {
	linkRange('Data!D6:D8', [16, 21, 37], [1, 2]);
	parsedRefs.get('Data!D6:D8')[0].worksheet.isTableTotalRow = () => true;
	linkRange('Data!A1:A3', [10, 26, 34]);
	const regular = series({val: new NumRef('Data!A1:A3')});
	const mixed = series({val: new NumRef('Data!D6:D8', cache([16, 21, 37])), cat: new NumRef(null, cache([2023, 2024, 2025]))});
	for (let i = 0; i < 2; ++i) {
		recalcAs(1, regular, mixed);
		assert.equal(mixed.val.numRef.numCache.ptCount, 0);
		assert.deepEqual(values(mixed.val.numRef), [16]);
		assert.equal(visibleCount([regular, mixed]), 1);
	}
});

test('a broken value reference with an explicit zero count stays hidden next to categories without a formula', () => {
	const mixed = series({val: new NumRef('Sheet1!#REF!', cache([16, 21, 49], 'General', 0)), cat: new NumRef(null, cache([2023, 2024, 2025]))});
	recalc(mixed);
	assert.equal(mixed.isHidden, true);
});
