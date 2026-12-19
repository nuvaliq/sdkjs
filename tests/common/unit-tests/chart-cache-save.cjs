'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const space = source('common/Drawings/Format/ChartSpace.js');
const chartEx = source('common/Drawings/Format/ChartEx.js');
const format = source('common/Drawings/Format/ChartFormat.js');
const writer = source('common/SerializeChart.js');

function saveChart(series, {extended = false, workbook} = {}) {
	const writes = [];
	const CellValueType = {Number: 0, String: 1};
	const context = vm.createContext({
		Asc: {editor: {getDrawingDocument() {}}},
		AscFormat: {ExecuteNoHistory: (fn, self) => fn.call(self), isRealNumber: Number.isFinite},
		AscCommon: {
			gc_nMaxRow: 1048576, CellValueType, checkOOXMLSignature: () => false,
			parserHelp: {
				isName3D() {}, isDefName() {},
				parse3DRef: ref => ref === 'Sheet1!A1:A3' ? {sheet: 'Sheet1', range: 'A1:A3'} : null
			}
		},
		AscCommonExcel: {
			Workbook: class {
				dependencyFormulas = {lockRecal() {}};
				CellStyles = {};
				aWorksheets = [];
			},
			InitOpenManager: class { initSchemeAndTheme() {} readDefStyles() {} },
			CCellValue: class {},
			Worksheet: class {
				cells = {};
				getRange2(range) {
					assert.equal(range, 'A1:A3');
					return {bbox: {r1: 0, c1: 0, r2: 2, c2: 0}};
				}
				_getCell(row, col, fill) {
					fill({
						setNumFormat() {},
						_setValueData: value => {
							const raw = value.type === CellValueType.String ? value.text : value.number;
							assert.equal(value.type, typeof raw === 'string' ? CellValueType.String : CellValueType.Number);
							this.cells[row] = raw;
						}
					});
				}
			},
			BinaryFileWriter: class {
				constructor(book) { this.book = book; }
				Write() { return this.book.aWorksheets.map(sheet => sheet.cells); }
			}
		},
		c_oserct_chartspaceXLSX: 1
	});
	const start = space.indexOf('function getParsedCopyRefs(');
	assert.ok(start >= 0);
	vm.runInContext(space.slice(start, space.indexOf('\n\t}', start) + 3), context);
	function load(text, prefix, name) {
		return vm.runInContext('(' + method(text, name, prefix + '.prototype.') + ')', context);
	}
	const chart = {
		XLSX: workbook,
		isWorkbookChart: () => false, isChartEx: () => extended, getAllSeries: () => series,
		getXLSXFromCache: load(space, 'CChartSpace', 'getXLSXFromCache'),
		getWorksheetsFromCache: load(space, 'CChartSpace', 'getWorksheetsFromCache')
	};
	load(writer, 'BinaryChartWriter', 'WriteCT_ChartXLSX').call({
		bs: {WriteItem(type, write) { write(); }},
		memory: {WriteBuffer: data => writes.push(data)}
	}, chart);
	return writes;
}

function cache(type, pts) {
	const globals = {AscFormat: {isRealNumber: Number.isFinite}, AscCommon: {gc_nMaxRow: 1048576}};
	return {
		pts,
		getPtCount: vm.runInNewContext('(' + method(format, 'getPtCount', type + '.prototype.') + ')', globals),
		getPtByIndex: vm.runInNewContext('(' + method(format, 'getPtByIndex', type + '.prototype.') + ')', globals)
	};
}

function numbers(f) {
	const numCache = cache('CNumLit', [{idx: 0, val: 12}, {idx: 2, val: 34}]);
	return {val: {numRef: {f, numCache}}};
}

test('saving cached data without formulas or a workbook omits the workbook', () => {
	const series = numbers();
	series.cat = {strRef: {f: null, strCache: {}}};
	assert.deepEqual(saveChart([series]), []);
	assert.equal(series.val.numRef.numCache.pts[1].val, 34);
});

test('a chart with no worksheet ranges does not write an empty workbook', () => {
	assert.deepEqual(saveChart([]), []);
});

test('a valid formula writes the original sparse values', () => {
	assert.deepEqual(saveChart([numbers('Sheet1!A1:A3')]), [[{0: 12, 2: 34}]]);
});

test('category labels stay cached without a formula and populate the worksheet once linked', () => {
	const labels = ['January', 'February', 'March'];
	const strCache = cache('CStrCache', labels.map((val, idx) => ({idx, val})));
	const series = {cat: {strRef: {f: null, strCache}}};
	assert.deepEqual(saveChart([series]), []);
	assert.deepEqual(series.cat.strRef.strCache.pts.map(pt => pt.val), labels);

	series.cat.strRef.f = 'Sheet1!A1:A3';
	assert.deepEqual(saveChart([series]), [[{0: 'January', 1: 'February', 2: 'March'}]]);
});

test('missing formulas do not suppress other series or create extra sheets', () => {
	assert.deepEqual(saveChart([numbers(), numbers('Sheet1!A1:A3'), numbers('')]), [[{0: 12, 2: 34}]]);
});

test('an existing workbook is written unchanged without reading series data', () => {
	const workbook = new Uint8Array([1, 2, 3]);
	for (const extended of [false, true]) {
		const writes = saveChart(null, {extended, workbook});
		assert.equal(writes.length, 1);
		assert.equal(writes[0], workbook);
	}
});

test('zero-length workbook data is treated as absent for both chart types', () => {
	const workbook = new Uint8Array(0);
	assert.deepEqual(saveChart([numbers()], {workbook}), []);
	const extended = [{getData: () => ({dimension: [{levelData: [numbers().val.numRef.numCache]}]})}];
	assert.deepEqual(saveChart(extended, {extended: true, workbook}), []);
	assert.deepEqual(saveChart([numbers('Sheet1!A1:A3')], {workbook}), [[{0: 12, 2: 34}]]);
});

test('ChartEx saves linked labels alongside cached values without a formula', () => {
	const labels = cache('CStrCache', [{idx: 0, val: 'Fir'}, {idx: 2, val: 'Ash'}]);
	const numbersOnly = numbers().val.numRef.numCache;
	const dimension = [
		{levelData: [numbersOnly]},
		{f: {content: 'Sheet1!A1:A3', dir: 0}, levelData: [labels]}
	];
	assert.deepEqual(saveChart([{getData: () => ({dimension})}], {extended: true}), [[{0: 'Fir', 2: 'Ash'}]]);
	assert.deepEqual(numbersOnly.pts, [{idx: 0, val: 12}, {idx: 2, val: 34}]);
});

function dimensionUpdate(fParseChartFormula) {
	return vm.runInNewContext('(' + method(chartEx, 'updateReferences', 'CDimension.prototype.') + ')',
		{AscFormat: {fParseChartFormula, FORMULA_DIRECTION_ROW: 1}});
}

test('ChartEx keeps cached data when references cannot be rebuilt', () => {
	const update = dimensionUpdate(() => []);
	for (const f of [null, {content: ''}, {content: 'Missing!A1:A3'}]) {
		const dimension = {f, levelData: [{pts: [12, 34]}], clearLevelData() { this.levelData.length = 0; }};
		update.call(dimension);
		assert.deepEqual(dimension.levelData, [{pts: [12, 34]}]);
		if (!f || !f.content)
			assert.deepEqual(saveChart([{getData: () => ({dimension: [dimension]})}], {extended: true}), []);
	}
});

test('ChartEx replaces stale points exactly once when the formula resolves', () => {
	let clears = 0;
	const cells = [[12], [34], [21]];
	const range = {bbox: {r1: 0, c1: 0, r2: 2, c2: 0}, worksheet: {getCell3: (row, col) => cells[row][col]}};
	const update = dimensionUpdate(formula => formula === 'Sheet1!A1:A' + (range.bbox.r2 + 1) ? [range] : []);
	const dimension = {
		f: {content: 'Sheet1!A1:A3', dir: 0}, levelData: [{pts: [975]}, {pts: [831]}],
		clearLevelData() { ++clears; this.levelData.length = 0; },
		createLvl() { return {pts: [], setPtCount(count) { this.ptCount = count; }}; },
		fillCellVal(value, level, idx) {
			assert.equal(idx, level.pts.length);
			level.pts.push(value);
		},
		addLevelData(level) { this.levelData.push(level); },
		onUpdateCache() {}
	};
	update.call(dimension);
	assert.deepEqual(dimension.levelData.map(level => level.pts), [[12, 34, 21]]);
	assert.equal(dimension.levelData[0].ptCount, 3);
	assert.equal(clears, 1);
	range.bbox.r2 = 1;
	dimension.f.content = 'Sheet1!A1:A2';
	update.call(dimension);
	assert.deepEqual(dimension.levelData.map(level => level.pts), [[12, 34]]);
	assert.equal(dimension.levelData[0].ptCount, 2);
	assert.equal(clears, 2);
});
