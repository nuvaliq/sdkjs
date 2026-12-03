const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { spawnSync } = require('node:child_process');
const { method } = require('../../slide/unit-tests/source-harness.cjs');
const root = path.resolve(__dirname, '../../..');

function runtime(options = {}) {
	const scripts = [];
	const context = vm.createContext({
		console: { log() {}, warn() {}, error() {} }, setTimeout, clearTimeout, performance, TextDecoder,
		document: { currentScript: { src: 'http://localhost/fonts.js' },
			createElement: () => ({ getContext: () => ({}) }) },
		AscCommon: { AscBrowser: {}, loadScript: (url, success, error) => scripts.push({ url, success, error }) },
		onLoadFontsModule() {}, WebAssembly: options.legacy ? undefined : WebAssembly
	});
	context.window = context;
	if (options.native) context.IS_NATIVE_EDITOR = true;
	vm.runInContext(fs.readFileSync(path.join(root, 'common/libfont/loader.js'), 'utf8'), context);
	return { context, fonts: context.AscFonts, scripts };
}

async function engineScenario(mode) {
	const legacy = mode === 'legacy' || mode === 'legacy-init';
	const { context, fonts } = runtime({ legacy });
	const result = { success: 0, errors: [], unhandled: [], logs: [], events: [] };
	vm.runInContext(fs.readFileSync(path.join(root, 'common/errorCodes.js'), 'utf8'), context);
	context.c_oAscError = context.Asc.c_oAscError;
	context.AscCommon.sendClientLog = (_level, message) => result.logs.push(JSON.parse(message));
	context.api = { isLoadFullApi: true, _hasFontErrorCallback: () => true,
		sendEvent: (...args) => result.events.push(args) };
	const apiSource = fs.readFileSync(path.join(root, 'common/apiBase.js'), 'utf8');
	for (const name of ['_onErrorLoadFonts', '_flushFontLoadError']) {
		vm.runInContext('api.' + name + ' = ' + method(apiSource, name, 'baseEditorsApi.prototype.') + ';', context);
	}
	let finish;
	const settled = new Promise(resolve => { finish = resolve; });
	process.on('unhandledRejection', err => { result.unhandled.push(String(err)); finish(); });
	if (mode === 'init-consumer' || mode.endsWith('-init')) {
		context.onLoadFontsModule = () => { throw new Error('private-export-initialization'); };
	}
	const binary = fs.readFileSync(path.join(root, 'common/libfont/engine/fonts.wasm'));
	let requests = 0;
	context.fetch = async () => {
		requests++;
		if (mode === 'network') throw new Error('private-network-detail');
		if (mode === 'raw-status') throw { resource: 'fonts.wasm', stage: 'fetch', reason: 'http', httpStatus: 503.5 };
		if (mode === 'raw') throw Object.assign(new Error('private-error-message'),
			{ resource: 'fonts.wasm', path: 'private-error-path' });
		return new Response(mode === 'corrupt' ? new Uint8Array([0, 1]) : mode === 'incompatible'
			? new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0]) : binary, {
			status: mode === 'http' || (['http-init', 'http-recovered'].includes(mode) && requests === 1) ? 503 : 200,
			headers: { 'Content-Type': mode === 'mime' ? 'text/plain' : 'application/wasm' }
		});
	};
	if (mode === 'arraybuffer') {
		context.WebAssembly = { Memory: WebAssembly.Memory, instantiate: WebAssembly.instantiate,
			RuntimeError: WebAssembly.RuntimeError };
	}
	fonts.load({}, () => { result.success++; finish(); }, error => {
		result.errors.push(error);
		context.api._onErrorLoadFonts(error);
		finish();
		if (mode === 'init-consumer') throw new Error('consumer-callback');
	});
	const engine = path.join(root, 'common/libfont/engine', legacy ? 'fonts_ie.js' : 'fonts.js');
	vm.runInContext(fs.readFileSync(engine, 'utf8'), context);
	let timer;
	await Promise.race([settled, new Promise(resolve => { timer = setTimeout(resolve, 2000); })]);
	clearTimeout(timer);
	await new Promise(resolve => setTimeout(resolve, 20));
	result.ready = fonts.isEngineReady;
	process.stdout.write(JSON.stringify(result));
}

if (process.argv[2] === 'runtime') {
	engineScenario(process.argv[3]).catch(err => { console.error(err); process.exitCode = 1; });
} else {
	const test = require('node:test');
	test('font readiness waits for both signals and completes once', () => {
			const { fonts } = runtime();
			let success = 0;
			const api = {};
			fonts.load(api, function() { assert.equal(this, api); success++; });
			fonts.onLoadModule();
			assert.equal(success, 0);
			fonts.onLoadModule();
			fonts.onLoadModule();
			assert.equal(success, 1);
			assert.equal(fonts.isEngineReady, true);
	});
	test('script failure completes once and ignores late readiness', () => {
		const { fonts, scripts } = runtime();
		let success = 0, errors = 0;
		fonts.load({}, () => success++, function(error) {
			assert.equal(this, fonts);
			assert.equal(error.resource, 'fonts.js');
			errors++;
		});
		scripts[0].error();
		scripts[0].error();
		fonts.onLoadModule();
		fonts.onLoadModule();
		assert.equal(errors, 1);
		assert.equal(success, 0);
		assert.equal(fonts.isEngineReady, false);
		assert.equal(fonts.api, undefined);
	});
	test('script failure without an error callback does not throw', () => {
		const { fonts, scripts } = runtime();
		fonts.load({});
		assert.doesNotThrow(() => scripts[0].error());
	});
	test('legacy script failure identifies the legacy resource', () => {
		const { fonts, scripts } = runtime({ legacy: true });
		let error;
		fonts.load({}, null, value => { error = value; });
		scripts[0].error();
		assert.equal(error.resource, 'fonts_ie.js');
	});
	test('native load keeps its success path', () => {
		const { fonts, scripts } = runtime({ native: true });
		let success = 0;
		fonts.load({}, () => success++);
		assert.equal(success, 1);
		assert.equal(scripts.length, 0);
	});
	for (const failed of [false, true]) {
		test('throwing consumer is cleaned up without a second completion ' + failed, () => {
			const { fonts, scripts } = runtime();
			const error = new Error('consumer');
			let calls = 0;
			const callback = () => { calls++; throw error; };
			fonts.load({}, callback, callback);
			if (!failed) fonts.onLoadModule();
			assert.throws(() => failed ? scripts[0].error() : fonts.onLoadModule(), e => e === error);
			assert.equal(fonts.api, undefined);
			assert.doesNotThrow(() => fonts.onLoadModule());
			assert.equal(calls, 1);
		});
	}
	test('font export initialization failure does not announce readiness', () => {
		const { context, fonts } = runtime();
		context.onLoadFontsModule = () => { throw new Error('private-init-detail'); };
		let error;
		fonts.load({}, () => assert.fail('unexpected success'), value => { error = value; });
		fonts.onLoadModule();
		assert.doesNotThrow(() => fonts.onLoadModule());
		assert.equal(error.stage, 'init');
		assert.equal(fonts.isEngineReady, false);
	});
	for (const [mode, resource, initialFailure] of [
		['http-init', 'fonts.wasm', { stage: 'fetch', reason: 'http', httpStatus: 503 }],
		['legacy-init', 'fonts_ie.js', undefined]
	]) {
		test('final font initialization logs the resource and first failure: ' + mode, () => {
			const run = spawnSync(process.execPath, [__filename, 'runtime', mode], { encoding: 'utf8', timeout: 5000 });
			assert.equal(run.status, 0, run.stderr);
			const result = JSON.parse(run.stdout);
			assert.equal(result.errors.length, 1);
			assert.equal(result.success, 0);
			assert.equal(result.ready, false);
			assert.deepEqual(result.unhandled, []);
			const expected = { resource, stage: 'init', reason: 'init' };
			if (initialFailure) expected.initialFailure = initialFailure;
			assert.deepEqual(result.errors[0], expected);
			assert.equal(result.logs.length, 1);
			assert.deepEqual(result.logs[0], expected);
			assert.deepEqual(result.events, [['asc_onError', -26, -1, expected]]);
			assert.ok(!JSON.stringify(result).includes('private-'));
		});
	}
	test('an initial HTTP failure followed by successful fallback does not log an error', () => {
		const run = spawnSync(process.execPath, [__filename, 'runtime', 'http-recovered'],
			{ encoding: 'utf8', timeout: 5000 });
		assert.equal(run.status, 0, run.stderr);
		const result = JSON.parse(run.stdout);
		assert.equal(result.success, 1);
		assert.equal(result.ready, true);
		assert.deepEqual(result.errors, []);
		assert.deepEqual(result.logs, []);
		assert.deepEqual(result.events, []);
		assert.deepEqual(result.unhandled, []);
	});
	test('real engine preserves an exception from an initialization error consumer', () => {
		const run = spawnSync(process.execPath, [__filename, 'runtime', 'init-consumer'], { encoding: 'utf8', timeout: 5000 });
		assert.equal(run.status, 0, run.stderr);
		const result = JSON.parse(run.stdout);
		assert.equal(result.errors.length, 1);
		assert.equal(result.errors[0].stage, 'init');
		assert.equal(result.unhandled.length, 1);
		assert.match(result.unhandled[0], /consumer-callback/);
	});
	for (const mode of ['http', 'network', 'raw', 'raw-status', 'corrupt', 'incompatible', 'mime', 'arraybuffer', 'legacy', 'success']) {
		test('real font engine initialization: ' + mode, () => {
			const run = spawnSync(process.execPath, [__filename, 'runtime', mode], { encoding: 'utf8', timeout: 5000 });
			assert.equal(run.status, 0, run.stderr);
			const result = JSON.parse(run.stdout);
			const failed = ['http', 'network', 'raw', 'raw-status', 'corrupt', 'incompatible'].includes(mode);
			assert.equal(result.errors.length, failed ? 1 : 0, JSON.stringify(result));
			assert.equal(result.success, failed ? 0 : 1);
			assert.equal(result.ready, !failed);
			assert.deepEqual(result.unhandled, []);
			if (failed) {
				assert.equal(result.errors[0].resource, 'fonts.wasm');
				if (mode === 'http') assert.equal(result.errors[0].initialFailure.httpStatus, 503);
				if (mode === 'raw-status') assert.equal(result.errors[0].httpStatus, undefined);
				if (mode === 'network' || mode === 'raw') assert.equal(result.errors[0].reason, 'network');
				if (mode === 'corrupt') assert.equal(result.errors[0].stage, 'compile');
				if (mode === 'incompatible') {
					assert.equal(result.errors[0].stage, 'init');
					assert.equal(result.errors[0].reason, 'init');
				}
				assert.ok(!JSON.stringify(result.errors).includes('private-'));
			}
		});
	}
}
