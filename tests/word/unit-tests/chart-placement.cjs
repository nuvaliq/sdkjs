'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source, method} = require('../../slide/unit-tests/source-harness.cjs');

const word = source('word/Editor/Serialize2.js');
const charts = source('common/SerializeChart.js');
const imageTypes = {Type: 0, Extent: 14, SimplePos: 17, WrapSquare: 19, Chart2: 25, ChartEx: 36};
const inline = 1;
const anchored = 2;

function writeDrawing(placement, extended) {
	const bytes = [];
	const records = [];
	class BinaryChartWriter {
		bs = {WriteItem(type, write) { write(); }};
		WriteCT_ChartXLSX() {}
		WriteExtensions() {}
		WriteCT_ChartData(data) { records.push(data); }
		WriteCT_ChartEx(chart) { records.push(chart); }
		WriteCT_Chart(chart) { records.push(chart); }
	}
	const globals = {
		AscCommon: {BinaryChartWriter}, drawing_Inline: inline,
		WRAPPING_TYPE_NONE: 0, WRAPPING_TYPE_SQUARE: 1,
		c_oSerImageType2: imageTypes, c_oAscWrapStyle: {Inline: 0, Flow: 1},
		c_oSerPropLenType: {Null: 0, Byte: 1, Variable: 6},
		c_oserct_chartspaceCHART: 8, c_oserct_chartExSpaceCHARTDATA: 0, c_oserct_chartExSpaceCHART: 1
	};
	for (const name of ['WriteCT_ChartSpace', 'WriteCT_ChartExSpace']) {
		const fn = method(charts, name, 'BinaryChartWriter.prototype.');
		BinaryChartWriter.prototype[name] = vm.runInNewContext('(' + fn + ')', globals);
	}
	const writeImage = vm.runInNewContext('(' + method(word, 'WriteImage', 'this.') + ')', globals);
	const chart = {id: 5};
	const chartData = {points: [{idx: 0, val: 16}, {idx: 2, val: 49}], labels: ['Cedar', '007', 'Oak']};
	const graphic = extended === undefined ? {shape: 'rect'} : {
		isChartEx: () => extended, chart, chartData: extended ? chartData : null, userShapes: [],
		spPr: null, txPr: null, clrMapOvr: null, chartStyle: null, chartColors: null
	};
	writeImage.call({
		memory: {WriteByte: byte => bytes.push(byte)},
		bs: {WriteItemWithLength(write) { write(); }},
		WriteGraphicObj(object) { records.push(object); },
		WriteExtent() {}, WriteSimplePos() {}
	}, {
		DrawingType: placement, wrappingType: 1, Distance: {}, SimplePos: {}, Extent: {},
		GraphicObj: graphic
	});
	assert.equal(bytes.includes(imageTypes.WrapSquare), placement === anchored);
	if (extended === undefined) {
		assert.deepEqual(records, [graphic]);
		return;
	}
	assert.equal(bytes.at(-2), extended ? imageTypes.ChartEx : imageTypes.Chart2);
	assert.deepEqual(records, extended ? [chartData, chart] : [chart]);
}

test('floating ChartEx writes the extended chart record and its data', () => {
	writeDrawing(anchored, true);
});

test('inline ChartEx writes the extended chart record and its data', () => {
	writeDrawing(inline, true);
});

test('standard charts use the regular chart record in both placements', () => {
	writeDrawing(inline, false);
	writeDrawing(anchored, false);
});

test('inline and floating shapes pass through to the drawing writer', () => {
	writeDrawing(inline);
	writeDrawing(anchored);
});
