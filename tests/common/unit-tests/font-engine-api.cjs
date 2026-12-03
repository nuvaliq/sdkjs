const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');
const { method } = require('../../slide/unit-tests/source-harness.cjs');
const root = path.resolve(__dirname, '../../..');
const read = name => fs.readFileSync(path.join(root, name), 'utf8');

function runtime(editor) {
	const queue = [], events = [], logs = [];
	const context = vm.createContext({
		Asc: { c_oAscError: { ID: { LoadingFontError: -26, LoadingScriptError: -24 } } },
		c_oAscError: { Level: { Critical: 1 } },
		AscCommon: { sendClientLog: (_level, message) => logs.push(JSON.parse(message)) },
		AscFonts: { load: (_api, success, error) => { context.fontError = error; } },
		setTimeout: fn => { queue.push(fn); return queue.length; },
		_callbacks: {}, proto: {}
	});
	const source = read('common/apiBase.js');
	for (const name of ['_loadModules', '_onErrorLoadModule', '_onErrorLoadFonts', '_flushFontLoadError']) {
		vm.runInContext('proto.' + name + ' = ' + method(source, name, 'baseEditorsApi.prototype.') + ';', context);
	}
	context.proto._onSuccessLoadModule = () => {};
	const prefix = editor === 'cell' ? 'spreadsheet_api.prototype.'
		: editor === 'visio' ? 'VisioEditorApi.prototype.' : 'asc_docs_api.prototype.';
	for (const name of ['asc_registerCallback', 'asc_unregisterCallback', '_hasFontErrorCallback']) {
		vm.runInContext('proto.' + name + ' = ' + method(read(editor + '/api.js'), name, prefix) + ';', context);
	}
	const api = Object.create(context.proto);
	context.window = context;
	context.AscCommonExcel = {};
	context.Asc.typeOf = value => Array.isArray(value) ? 'array' : typeof value;
	vm.runInContext(read('cell/view/HandlerList.js'), context);
	api.handlers = new context.AscCommonExcel.asc_CHandlersList();
	api.sendEvent = (...args) => {
		events.push(args);
		if (editor === 'cell') { api.handlers.trigger(...args); return; }
		for (const callback of [...(context._callbacks[args[0]] || [])]) {
			callback(...args.slice(1));
		}
	};
	function flush() { while (queue.length) queue.shift()(); }
	return { api, context, queue, events, logs, flush };
}

const failure = () => ({ resource: 'fonts.wasm', stage: 'fetch', reason: 'http', httpStatus: 503,
	initialFailure: { stage: 'fetch', reason: 'http', httpStatus: 503 } });

for (const editor of ['word', 'cell', 'slide', 'visio']) {
	test(editor + ': callback registration does not require font error state', () => {
		const r = runtime(editor);
		const receiver = { handlers: r.api.handlers };
		assert.doesNotThrow(() => r.api.asc_registerCallback.call(receiver, 'asc_onError', () => {}));
	});
	test(editor + ': waits for SDK and a registered consumer', () => {
		const r = runtime(editor);
		r.api._loadModules();
		r.context.fontError(failure());
		r.flush();
		assert.equal(r.events.length, 0);
		r.api.asc_registerCallback('asc_onError', () => {});
		r.flush();
		assert.equal(r.events.length, 0);
		r.api.isLoadFullApi = true;
		r.api._flushFontLoadError();
		assert.equal(r.events.length, 0);
		r.flush();
		assert.equal(r.events.length, 1);
		assert.deepEqual(r.events[0].slice(0, 3), ['asc_onError', -26, 1]);
		assert.equal(r.logs.length, 1);
		r.api.asc_registerCallback('asc_onError', () => {});
		r.context.fontError(failure());
		r.flush();
		assert.equal(r.events.length, 1);
	});
	test(editor + ': late registration delivers outside its call stack', () => {
		const r = runtime(editor);
		r.api.isLoadFullApi = true;
		r.api._onErrorLoadFonts(failure());
		let registering = true;
		r.api.asc_registerCallback('asc_onError', () => assert.equal(registering, false));
		registering = false;
		assert.equal(r.events.length, 0);
		r.flush();
		assert.equal(r.events.length, 1);
	});
	test(editor + ': removal of the last consumer retains the pending error', () => {
		const r = runtime(editor);
		r.api.isLoadFullApi = true;
		const listener = () => {}, second = () => {};
		r.api.asc_registerCallback('asc_onError', listener);
		r.api.asc_registerCallback('asc_onError', second);
		r.api._onErrorLoadFonts(failure());
		r.api.asc_unregisterCallback('asc_onError', listener);
		r.api.asc_unregisterCallback('asc_onError', second);
		r.flush();
		assert.equal(r.events.length, 0);
		r.api.asc_registerCallback('asc_onError', listener);
		r.flush();
		assert.equal(r.events.length, 1);
	});
	test(editor + ': unavailable logging cannot block delivery', () => {
		const r = runtime(editor);
		r.api.isLoadFullApi = true;
		r.api.asc_registerCallback('asc_onError', () => {});
		r.context.AscCommon.sendClientLog = () => { throw new Error('logger unavailable'); };
		r.api._onErrorLoadFonts(failure());
		assert.doesNotThrow(r.flush);
		assert.equal(r.events.length, 1);
	});
}

test('diagnostics contain only safe fields and cannot be changed after receipt', () => {
	const r = runtime('word');
	r.api.isLoadFullApi = true;
	r.api.asc_registerCallback('asc_onError', () => {});
	const error = { ...failure(), message: 'private-secret', stack: 'private-secret', url: 'private-secret' };
	r.api._onErrorLoadFonts(error);
	error.resource = 'private-secret';
	error.initialFailure.reason = 'private-secret';
	r.flush();
	assert.ok(!JSON.stringify([r.events, r.logs]).includes('private-secret'));
	assert.equal(r.events[0][3].httpStatus, 503);
});

test('errors of other modules retain their script code', () => {
	const r = runtime('word');
	r.api._onErrorLoadModule();
	assert.deepEqual(r.events[0], ['asc_onError', -24, 1]);
});

test('missing full SDK or missing subscriber does not schedule delivery loops', () => {
	const r = runtime('word');
	r.api._onErrorLoadFonts(failure());
	for (let i = 0; i < 5; i++) { r.api._flushFontLoadError(); r.flush(); }
	assert.equal(r.queue.length, 0);
	assert.equal(r.events.length, 0);
});
