// Run: node --test tests/common/unit-tests/native-console.cjs
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../../..');

function readSource(file) {
	return fs.readFileSync(path.join(root, file), 'utf8');
}

function createRuntime(withNative = true) {
	const messages = [];
	const context = vm.createContext({
		native: withNative ? { ConsoleLog: (message) => messages.push(message) } : undefined
	});
	context.window = context;
	vm.runInContext(readSource('common/Native/native.js'), context);
	return { context, messages };
}

function loadSerialization(context) {
	for (const file of [
		'common/commonDefines.js',
		'common/SerializeCommonWordExcel.js',
		'common/intervalTree.js',
		'cell/utils/utils.js',
		'cell/model/Serialize.js'
	]) {
		vm.runInContext(readSource(file), context, { filename: file });
	}
	// Load the actual diagnostic function without initializing the browser editor.
	const source = readSource('common/editorscommon.js');
	const start = source.indexOf('\tfunction sendClientLog(');
	const end = source.indexOf('\n\tfunction getNativePrintRanges(', start);
	assert.ok(start >= 0 && end > start);
	vm.runInContext(source.slice(start, end) + '\nAscCommon.sendClientLog = sendClientLog;', context);
}

test('native console.error forwards each message to the native log', () => {
	const { context, messages } = createRuntime();
	context.console.error('merge warning');
	context.console.error('next warning');
	assert.deepEqual(messages, ['[error]: merge warning', '[error]: next warning']);
});

test('native console.error accepts an omitted message', () => {
	const { context, messages } = createRuntime();
	context.console.error();
	assert.deepEqual(messages, ['[error]: undefined']);
});

test('native console.error remains a no-op without a native bridge', () => {
	const { context, messages } = createRuntime(false);
	context.console.error('merge warning');
	assert.deepEqual(messages, []);
});

for (const overlap of [true, false]) {
	test('serializes merged ranges ' + (overlap ? 'with' : 'without') + ' an intersection', () => {
		const { context, messages } = createRuntime();
		loadSerialization(context);
		const reports = [];
		const api = { CoAuthoringApi: { sendClientLog: (...args) => reports.push(args) } };
		const Range = context.Asc.Range;
		const ranges = [new Range(0, 0, 1, 1), new Range(3, 0, 4, 1)];
		if (overlap) {
			ranges.push(new Range(1, 1, 2, 2));
		}
		const sheet = { mergeManager: { getAll: () => ranges.map((bbox) => ({ bbox })) } };
		const written = [];
		context.AscCommonExcel.InitSaveManager.prototype.WriteMergeCells.call(
			{ wb: { oApi: api }, isCopyPaste: false }, sheet, (name) => written.push(name)
		);
		assert.deepEqual(written, ['A1:B2', 'D1:E2']);
		assert.deepEqual(messages, overlap
			? ['[error]: changesError: Error: intersection of merged areas'] : []);
		assert.deepEqual(reports, overlap
			? [['error', 'changesError: Error: intersection of merged areas']] : []);
	});
}
