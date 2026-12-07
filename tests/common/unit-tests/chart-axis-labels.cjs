'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
const vm = require('node:vm');
const {source} = require('../../slide/unit-tests/source-harness.cjs');

const chartSpace = source('common/Drawings/Format/ChartSpace.js');
const labelsCode = chartSpace.slice(chartSpace.indexOf('function CLabelsBox('), chartSpace.indexOf('function fLayoutHorLabelsBox('));
const paramsCode = chartSpace.slice(chartSpace.indexOf('function CLabelsParameters('), chartSpace.indexOf('function CChartStyleCache('));
const {CLabelsBox: LabelsBox, CLabelsParameters} = vm.runInNewContext(labelsCode + paramsCode + '\n({CLabelsBox, CLabelsParameters});', {
	AscCommon: {},
	AscDFH: {historyitem_type_DateAx: 1, historyitem_type_CatAx: 2},
	AscFormat: {isRealNumber: Number.isFinite},
	global_MatrixTransformer: {TranslateAppend(matrix, x) { matrix.tx += x; }, RotateRadAppend() {}}
});

function label(idx, text = String(idx)) {
	const content = {
		Content: [{Lines: [{Y: 4}]}],
		Reset() {}, Recalculate_Page() {}, GetSummaryHeight: () => 4,
		GetSummaryWidth: () => 8, getUnfoldedWidth: () => 8, IsEmpty: () => text.length === 0,
		SetApplyToAll() {}, SetParagraphAlign() {}, SetParagraphIndent() {}
	};
	const transform = {Reset() { this.tx = 0; }, CreateDublicate() { return {...this}; }};
	return {
		idx,
		tx: {rich: {content, getContentOneStringSizes: () => ({w: 8, h: 4})}},
		transformText: transform,
		localTransformText: transform,
		draw(output) { output.push(idx); }
	};
}

function drawnLabels(box) {
	const output = [];
	box.draw(output);
	return output;
}

test('horizontal axis draws only the categories selected by the tick interval', () => {
	for (const [interval, expected] of [[1, [0, 1, 2]], [2, [0, 2]], [4, [0]]]) {
		const box = new LabelsBox();
		box.aLabels = [label(0), label(1), label(2)];
		box.layoutHorNormal(0, 2, 0, 10, false, 10, {nLblTickSkip: interval});
		assert.deepEqual(drawnLabels(box), expected);
	}
});

test('rotated axis keeps original category indices when spacing nonempty labels', () => {
	const box = new LabelsBox();
	box.aLabels = [label(0), null, label(2), label(3)];
	box.layoutHorRotated2(box.aLabels, 0, 2, 0, 10, false, {nLblTickSkip: 2});
	assert.deepEqual(drawnLabels(box), [0, 3]);
	assert.equal(box.aLabels[3].idx, 3);
});

for (const rotated of [false, true]) {
	const layout = rotated ? 'rotated' : 'horizontal';
	for (const {position, texts, slots, drawn} of [
		{position: 'start', texts: ['', 'B', null, null, 'E'], slots: [0, 1, null, null, 4], drawn: [0, 1, 4]},
		{position: 'middle', texts: ['A', null, '', 'D', null, 'F'], slots: [0, null, 2, 3, null, 5], drawn: [0, 2, 3, 5]}
	]) {
		test(layout + ' axis: an empty or missing label does not start a new interval (' + position + ')', () => {
			const box = new LabelsBox();
			box.aLabels = texts.map((text, i) => text === null ? null : label(i, text));
			const params = new CLabelsParameters(2, 'string');
			params.isUserDefinedTickSkip = true;
			params.nLblTickSkip = 2;
			params.rot = rotated ? 45 * params.degree : 0;
			params.maxHeight = 30;
			if (rotated) {
				box.layoutHorRotated2(box.aLabels, 0, 2, 0, 10, false, params);
			} else {
				box.layoutHorNormal(0, 2, 0, 10, false, 10, params);
			}
			assert.deepEqual(Array.from(box.aLabels, item => item && item.idx), slots);
			assert.deepEqual(drawnLabels(box), drawn);
		});
	}
}

test('scaled horizontal axis leaves the last label slot empty and skips it when drawing', () => {
	const box = new LabelsBox();
	box.aLabels = [label(0), label(1), label(2)];
	box.layoutHorNormal(0, 2, 0, 10, false, 10, {nLblTickSkip: 1}, 2);
	assert.equal(box.aLabels[2], null);
	assert.deepEqual(drawnLabels(box), [0, 1]);
});

test('reversed horizontal axis keeps category indices while positioning labels right to left', () => {
	const box = new LabelsBox();
	box.aLabels = [label(0), label(1), label(2), label(3), label(4)];
	box.layoutHorNormal(0, 2, 30, -10, false, 10, {nLblTickSkip: 2});
	assert.deepEqual(Array.from(box.aLabels, item => item && item.idx), [0, null, 2, null, 4]);
	assert.deepEqual(Array.from(box.aLabels, item => item && item.localTransformText.tx), [20, null, 0, null, -20]);
	assert.deepEqual(drawnLabels(box), [0, 2, 4]);
});
