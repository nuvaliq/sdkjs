/* SPDX-License-Identifier: AGPL-3.0-only */
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {test} = require('node:test');
const vm = require('node:vm');

const recalcType = {full: 0, newLines: 1};
const sdk = {
	Asc: {round: Math.round},
	AscCommon: {
		gc_nMaxRow: 1048576,
		Cursors: {},
		g_oHtmlCursor: {register() {}},
		CActionOnTimerBase: function () {}
	},
	AscCommonExcel: {
		recalcType,
		oDefaultMetrics: {RowHeight: 14.25},
		convertPtToPx: height => height * 4 / 3
	}
};
sdk.window = sdk;
const source = path.join(__dirname, '../../../cell/view/WorksheetView.js');
vm.runInNewContext(fs.readFileSync(source, 'utf8'), sdk, {filename: source});

test('Row positions follow the grid origin without rebuilding cached rows', () => {
	const heights = [14.25, 0];
	const worksheet = Object.assign(Object.create(sdk.AscCommonExcel.WorksheetView.prototype), {
		cellsTop: 55,
		rows: [],
		nRowsCount: 0,
		defaultRowHeightPx: 19,
		getZoom: () => 1,
		workbook: {printPreviewState: {isStart: () => false}},
		model: {
			getRowsCount: () => heights.length,
			isDefaultHeightHidden: () => false,
			_getRowNoEmptyWithAll(row, callback) {
				callback({h: heights[row], getHidden: () => heights[row] === 0, getCustomHeight: () => true});
			}
		}
	});
	const tops = (...indices) => indices.map(index => worksheet._getRowTop(index));

	assert.deepEqual(tops(0, 1), [55, 74], 'Default offsets before any rows are cached');
	worksheet._calcHeightRows(recalcType.newLines);
	assert.deepEqual(tops(0, 1, 2, 3), [55, 74, 74, 93], 'A hidden row occupies no space');

	worksheet.cellsTop = 19;
	assert.deepEqual(tops(0, 1, 2, 3), [19, 38, 38, 57], 'Group panels can change independently of row heights');

	heights.push(30);
	worksheet._calcHeightRows(recalcType.newLines);
	assert.deepEqual(tops(1, 2, 3), [38, 38, 78], 'New rows start after cached rows');

	worksheet.rows[0].setHeight(38);
	worksheet._updateRowPositions();
	worksheet.cellsTop = 36;
	assert.deepEqual(tops(0, 1, 2, 3), [36, 74, 74, 114], 'Updated heights follow the grid when headings are hidden');

	worksheet._calcHeightRows(recalcType.full);
	assert.deepEqual(tops(0, 1, 2, 3), [36, 55, 55, 95], 'A full rebuild uses model heights');
});
