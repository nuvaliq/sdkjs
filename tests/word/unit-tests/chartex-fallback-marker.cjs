/* Run: node tests/word/unit-tests/chartex-fallback-marker.cjs
 * Executes the real run reader of the document binary format with stream/reader doubles.
 * Checks which record type reaches ReadRunContent for drawings that the converter tagged as fallback.
 * Does not parse drawings themselves; files from the converter are checked separately.
 */
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');

const filename = process.env.SERIALIZE2_SOURCE || path.resolve(__dirname, '../../../word/Editor/Serialize2.js');
const source = fs.readFileSync(filename, 'utf8').replace(/\r\n/g, '\n');

function slice(startMarker, endMarker) {
	const start = source.indexOf(startMarker);
	assert.ok(start >= 0, 'source contains ' + startMarker);
	const end = source.indexOf(endMarker, start);
	assert.ok(end > start, 'source contains the end of ' + startMarker);
	return source.slice(start, end + endMarker.length);
}

const runTypes = slice('var c_oSerRunType = {', '};');
const helperStart = source.indexOf('function getRunContentReadType(');
const helper = helperStart >= 0 ? slice('function getRunContentReadType(', '\n}\n') : '';
const readRun = slice('this.ReadRun = function (type, length, run)', '\n    };');

const context = vm.createContext({});
vm.runInContext(runTypes.replace('var c_oSerRunType', 'globalThis.c_oSerRunType') + '\n' + helper
	+ '\nglobalThis.c_oSerConstants = {ReadOk: 0, ReadUnknown: 1};'
	+ '\nglobalThis.makeReader = function(){ const reader = {}; (function(){' + readRun + '}).call(reader); return reader; };', context);
const T = context.c_oSerRunType;
const DRAWING = T.pptxDrawing, FALLBACK = T.pptxDrawingAlternative, TEXT = T.run, BREAK = T.linebreak;

function read(records, inShape = false, reader = context.makeReader(), document = {Is_DrawingShape: () => inShape}, results = {}) {
	const seen = [];
	const run = {};
	const {ReadOk, ReadUnknown} = context.c_oSerConstants;
	reader.Document = document;
	// Stops on an error result like the common binary reader does.
	reader.bcr = {
		Read1(length, callback) {
			let res = ReadOk;
			for (const [index, type] of records.entries()) {
				res = callback(type, 100 + index);
				if (ReadUnknown === res)
					res = ReadOk;
				else if (ReadOk !== res)
					return res;
			}
			return res;
		}
	};
	reader.ReadRunContent = (type, length, target) => {
		seen.push({type, length, target});
		return seen.length in results ? results[seen.length] : ReadOk;
	};
	const res = reader.ReadRun(T.Content, records.length, run);
	return {types: seen.map(s => s.type), seen, run, res};
}

const cases = [
	['a tagged drawing at the start of a run is read as a drawing', [FALLBACK], [DRAWING]],
	['a real fallback right after its drawing stays a fallback', [DRAWING, FALLBACK], [DRAWING, FALLBACK]],
	['a tagged drawing followed by its own fallback', [FALLBACK, FALLBACK], [DRAWING, FALLBACK]],
	['two drawings with their fallbacks', [DRAWING, FALLBACK, DRAWING, FALLBACK], [DRAWING, FALLBACK, DRAWING, FALLBACK]],
	['text before a tagged drawing', [TEXT, FALLBACK], [TEXT, DRAWING]],
	['text between a drawing and a tagged drawing', [DRAWING, TEXT, FALLBACK], [DRAWING, TEXT, DRAWING]],
	['a line break between a drawing and a tagged drawing', [DRAWING, BREAK, FALLBACK], [DRAWING, BREAK, DRAWING]],
	['a drawing after a tagged drawing is unchanged', [FALLBACK, DRAWING], [DRAWING, DRAWING]],
	['a fallback, text and a drawing are unchanged', [DRAWING, FALLBACK, TEXT, DRAWING], [DRAWING, FALLBACK, TEXT, DRAWING]],
];

for (const [name, records, expected] of cases) {
	assert.deepEqual(read(records).types, expected, name);
}

{
	const reader = context.makeReader();
	assert.deepEqual(read([DRAWING], false, reader).types, [DRAWING], 'first run');
	assert.deepEqual(read([FALLBACK], false, reader).types, [DRAWING], 'state does not pass from one run to the next of the same reader');
}

assert.deepEqual(read([T.object, FALLBACK]).types, [T.object, DRAWING], 'an embedded object record is not a drawing record');
assert.deepEqual(read([FALLBACK], false, context.makeReader(), {}).types, [DRAWING], 'a document without Is_DrawingShape is not a shape');
assert.deepEqual(read([FALLBACK], false, context.makeReader(), null).types, [DRAWING], 'a reader without a document is not a shape');
assert.deepEqual(read([FALLBACK], true).types, [FALLBACK], 'text of a shape keeps the previous reading');
assert.deepEqual(read([TEXT, FALLBACK], true).types, [TEXT, FALLBACK], 'text of a shape keeps the previous reading after text');

{
	const result = read([TEXT, FALLBACK]);
	assert.deepEqual(result.seen.map(s => s.length), [100, 101], 'record lengths are passed unchanged');
	assert.ok(result.seen.every(s => s.target === result.run), 'every record is read into the same run');
	assert.equal(result.res, context.c_oSerConstants.ReadOk, 'a run without errors is read');
}

{
	const result = read([FALLBACK, TEXT, DRAWING], false, context.makeReader(), undefined, {1: 5});
	assert.deepEqual(result.types, [DRAWING], 'reading stops on the first error');
	assert.equal(result.res, 5, 'the error of a record is returned');
}

{
	let calls = 0;
	const document = {Is_DrawingShape: () => (++calls, false)};
	read([TEXT, DRAWING, FALLBACK, BREAK], false, context.makeReader(), document);
	assert.equal(calls, 0, 'runs without a tagged drawing do not ask whether they are in a shape');
	read([FALLBACK, TEXT, FALLBACK], false, context.makeReader(), document);
	assert.equal(calls, 1, 'a run asks whether it is in a shape once');
}

{
	const reader = context.makeReader();
	reader.brPrr = {Read: () => 7};
	reader.Document = {Is_DrawingShape: () => false};
	assert.equal(reader.ReadRun(T.del, 0, {}), context.c_oSerConstants.ReadUnknown, 'unknown run records stay unknown');
}

console.log('chartex-fallback-marker: passed');
