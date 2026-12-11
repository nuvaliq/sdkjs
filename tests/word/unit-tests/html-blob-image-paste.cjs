const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');

const root = path.resolve(__dirname, '../../..');
const pasteSource = fs.readFileSync(path.join(root, 'common/wordcopypaste.js'), 'utf8');
const apiSource = fs.readFileSync(path.join(root, 'common/apiBase.js'), 'utf8');
const wordSource = fs.readFileSync(path.join(root, 'word/api.js'), 'utf8');
const clipboardSource = fs.readFileSync(path.join(root, 'common/clipboard_base.js'), 'utf8');
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAF'
	+ 'gAI/ScLbtAAAAABJRU5ErkJggg==', 'base64');
const dataUrl = 'data:image/png;base64,' + png.toString('base64');
const plain = value => JSON.parse(JSON.stringify(value));

function method(source, name) {
	const match = source.match(new RegExp('\\n(\\t+)' + name + '\\s*:\\s*(function[\\s\\S]*?)\\n\\1},'));
	return match && match[2] + '\n' + match[1] + '}';
}

function apiMethod(source, owner, name) {
	const start = source.indexOf(owner + '.prototype.' + name);
	assert.ok(start >= 0, name);
	const end = source.indexOf('\n\t};', start);
	return source.slice(source.indexOf('function', start), end + 3);
}

function runtime(urls, options = {}) {
	const sent = [], events = [], registrations = [], reads = [];
	const model = {
		Action: { Start: false },
		StartAction() { this.Action.Start = true; },
		FinalizeAction() { this.Action.Start = false; },
		IsActionStarted() { return this.Action.Start; },
		IsFormFieldEditing() { return false; },
		IsSelectionLocked() { return false; }
	};
	const context = vm.createContext({ Promise, Blob, Response });
	context.window = context;
	context.AscFonts = { IsCheckSymbols: false };
	context.PasteElementsId = { g_bIsDocumentCopyPaste: true };
	context.Asc = { c_oAscAsyncActionType: { BlockInteraction: 1 }, c_oAscAsyncAction: { LoadImage: 2 } };
	context.c_oAscError = { ID: { No: 0, Unknown: -1, CanNotPasteImage: -63 }, Level: { NoCritical: 0 } };
	context.Asc.c_oAscError = context.c_oAscError;
	context.AscDFH = { historydescription_Document_PasteHotKey: 10 };
	context.History = {};
	const api = context.api = {
		editorId: 1, documentId: 'document', documentLoadGeneration: 1,
		CoAuthoringApi: {}, WordControl: { m_oLogicDocument: model }, isDocumentLoadComplete: true,
		frameManager: { isFrameEditor: () => false },
		isPdfEditor: () => false,
		isLongAction() { return this.actions > 0 || model.IsActionStarted(); },
		actions: 0,
		sync_StartAction() { this.actions++; },
		sync_EndAction() { this.actions--; },
		sendEvent(...args) { events.push(args); },
		_finalizeAction() { this.WordControl.m_oLogicDocument.FinalizeAction(); }
	};
	const helper = {
		Api: api, specialPasteData: {}, SpecialPasteButton_Hide() {},
		SpecialPasteButton_Show() {}, Special_Paste_End() { this.specialPasteStart = false; },
		buttonInfo: { isClean: () => true }, specialPasteStart: false
	};
	const documentUrls = {
		getImageLocal: url => options.local && options.local[url],
		getMaxIndex: () => 0,
		imagePath2Local: value => value.replace(/^media\//, ''),
		addUrls(value) { registrations.push(plain(value)); }
	};
	context.g_oDocumentUrls = documentUrls;
	context.AscCommon = {
		c_oEditorId: { Word: 1, Spreadsheet: 2 },
		c_oAscClipboardDataFormat: { HtmlElement: 1 }, checkOnlyOneImage: () => false,
		searchBinaryClass: () => null,
		CollaborativeEditing: { Get_GlobalLock: () => false },
		g_oDocumentUrls: documentUrls, g_specialPasteHelper: helper,
		g_clipboardBase: { PasteFlag: true },
		mapAscServerErrorToAscError: () => 0,
		sendCommand(_api, _callback, command) {
			sent.push(plain(command.data));
			const results = command.data.map((url, index) => url.startsWith('blob:')
				? { url: 'error', path: 'error' }
				: { url: 'uploaded/' + index + '.png', path: 'media/image' + index + '.png' });
			const callback = api.fCurCallback;
			const respond = () => callback({ type: 'imgurls', status: 'ok', data: { urls: results, error: 0 } });
			if (options.delayResponse) options.delayResponse(respond);
			else respond();
		}
	};
	vm.runInContext(pasteSource.slice(pasteSource.indexOf('function sendImgUrls('),
		pasteSource.indexOf('\nfunction PasteProcessor(')) + '\nAscCommon.sendImgUrls = sendImgUrls;', context);
	for (const name of ['_addPendingPluginPasteCancel', '_removePendingPluginPasteCancel', '_cancelPendingPluginPastes']) {
		api[name] = vm.runInContext('(' + apiMethod(apiSource, 'baseEditorsApi', name) + ')', context);
	}
	for (const name of ['Paste_Process_Start', 'Paste_Process_End']) {
		helper[name] = vm.runInContext('(' + method(clipboardSource, name) + ')', context);
	}
	const pastePreflight = wordSource.slice(wordSource.indexOf('function isLegacyNoteMarkerOnlyPaste('),
		wordSource.indexOf('asc_docs_api.prototype.asc_PasteData ='));
	api.asc_PasteData = vm.runInContext(pastePreflight
		+ '(' + apiMethod(wordSource, 'asc_docs_api', 'asc_PasteData') + ')', context);
	const node = {};
	const processor = {
		api, oImages: Object.fromEntries(urls.map(url => [url, url])), bUploadImage: true,
		_Prepeare_recursive() { return ['font']; }
	};
	for (const name of ['_Prepeare', '_uploadClipboardImages']) {
		const source = method(pasteSource, name);
		if (source) processor[name] = vm.runInContext('(' + source + ')', context);
	}
	context.FileReader = class {
		readAsDataURL(blob) {
			if (options.readerThrows) throw new Error('read failed');
			if (options.readerError) { queueMicrotask(() => this.onerror()); return; }
			if (options.readerAbort) { queueMicrotask(() => this.onabort()); return; }
			blob.arrayBuffer().then(buffer => {
				this.result = 'data:' + blob.type + ';base64,' + Buffer.from(buffer).toString('base64');
				this.onload();
			});
		}
	};
	context.fetch = url => {
		reads.push(url);
		return options.fetch ? options.fetch(url) : Promise.resolve(new Response(png, {
			headers: { 'Content-Type': 'image/png' }
		}));
	};
	if (options.noReader) delete context.FileReader;
	if (options.noFetch) delete context.fetch;
	if (options.setup) options.setup({ context, api, processor, helper });
	let completions = 0;
	let resolveDone;
	const done = new Promise(resolve => { resolveDone = resolve; });
	context.AscCommon.Editor_Paste_Exec = (_api, _format, originalNode) => {
		helper.specialPasteData.data1 = originalNode;
		processor._Prepeare(originalNode, (fonts, images) => {
			completions++;
			helper.Paste_Process_End();
			resolveDone(plain({ fonts, images }));
		});
	};
	return {
		context, api, model, helper, processor, sent, events, reads, registrations, done,
		completions: () => completions,
		start() { api.asc_PasteData(1, node); context.AscCommon.g_clipboardBase.PasteFlag = false; },
		cancel() { api.documentLoadGeneration++; api._cancelPendingPluginPastes([]); }
	};
}

test('native HTML paste uploads accessible blob bytes and keeps the original image key', async () => {
	const r = runtime(['blob:source']);
	r.start();
	await r.done;
	assert.deepEqual(r.sent, [[dataUrl]]);
	assert.equal(r.processor.oImages['blob:source'], 'image0.png');
	assert.equal(r.completions(), 1);
	assert.deepEqual(r.events, []);
	assert.equal(r.api.isLongAction(), false);
	assert.equal(r.helper.pasteStart, false);
});

for (const failure of ['network', 'http', 'readerError', 'readerAbort', 'readerThrows', 'noReader', 'noFetch']) {
	test(failure + ': unreadable blob retains the existing image error path', async () => {
		const options = { [failure]: true };
		if (failure === 'network') options.fetch = () => Promise.reject(new TypeError('unavailable'));
		if (failure === 'http') options.fetch = () => Promise.resolve(new Response(null, { status: 404 }));
		const r = runtime(['blob:source'], options);
		r.start();
		await r.done;
		assert.deepEqual(r.sent, [['blob:source']]);
		assert.deepEqual(r.events, [['asc_onError', -63, 0]]);
		assert.equal(r.api.isLongAction(), false);
	});
}

test('mixed images retain input order when reads finish in reverse order', async () => {
	const pending = {};
	const r = runtime(['blob:first', 'https://example.test/image.png', 'blob:last', dataUrl], {
		fetch: url => new Promise(resolve => { pending[url] = resolve; })
	});
	r.start();
	await new Promise(resolve => setImmediate(resolve));
	pending['blob:last'](new Response('last', { headers: { 'Content-Type': 'image/png' } }));
	pending['blob:first'](new Response('first', { headers: { 'Content-Type': 'image/png' } }));
	await r.done;
	assert.deepEqual(r.sent, [[
		'data:image/png;base64,Zmlyc3Q=', 'https://example.test/image.png',
		'data:image/png;base64,bGFzdA==', dataUrl
	]]);
	assert.equal(r.processor.oImages['blob:first'], 'image0.png');
	assert.equal(r.processor.oImages['blob:last'], 'image2.png');
});

test('an HTML package without blob keeps its synchronous path', () => {
	const r = runtime(['https://example.test/image.png', dataUrl]);
	r.start();
	assert.equal(r.completions(), 1);
	assert.deepEqual(r.reads, []);
});

for (const mode of ['spreadsheet', 'pdf', 'desktop', 'native', 'crypto', 'special', 'parse', 'nested', 'programmatic']) {
	test(mode + ': existing paste route is preserved', async () => {
		const r = runtime(['blob:source'], { setup({ context, api, processor, helper }) {
			if (mode === 'spreadsheet') api.editorId = 2;
			if (mode === 'pdf') api.isPdfEditor = () => true;
			if (mode === 'desktop') context.AscDesktopEditor = {};
			if (mode === 'native') context.IS_NATIVE_EDITOR = true;
			if (mode === 'crypto') context.AscCommon.EncryptionWorker = {
				isCryptoImages: () => true, addCryproImagesFromUrls: (_images, callback) => callback([])
			};
			if (mode === 'special') helper.specialPasteStart = true;
			if (mode === 'parse') processor.doNotInsertInDoc = true;
			if (mode === 'nested') processor.bNested = true;
			if (mode === 'programmatic') context.AscCommon.g_clipboardBase.PasteFlag = false;
		} });
		r.start();
		await r.done;
		assert.deepEqual(r.reads, []);
	});
}

test('closing during a blob read releases native paste and ignores the late result', async () => {
	let completeRead;
	const r = runtime(['blob:source'], { fetch: () => new Promise(resolve => { completeRead = resolve; }) });
	r.start();
	await new Promise(resolve => setImmediate(resolve));
	assert.equal(r.api.isLongAction(), true);
	r.cancel();
	assert.equal(r.api.isLongAction(), false);
	assert.equal(r.helper.pasteStart, false);
	assert.equal(r.context.AscFonts.IsCheckSymbols, false);
	completeRead(new Response(png, { headers: { 'Content-Type': 'image/png' } }));
	await new Promise(resolve => setImmediate(resolve));
	assert.deepEqual(r.sent, []);
	assert.equal(r.completions(), 0);
	assert.deepEqual(r.events, []);
	r.context.AscCommon.g_clipboardBase.PasteFlag = true;
	r.start();
	await new Promise(resolve => setImmediate(resolve));
	completeRead(new Response(png, { headers: { 'Content-Type': 'image/png' } }));
	await r.done;
	assert.deepEqual(r.sent, [[dataUrl]]);
	assert.equal(r.api.isLongAction(), false);
});

test('late cancellation cannot finalize the action of a replacement document', async () => {
	let completeRead;
	const r = runtime(['blob:source'], { fetch: () => new Promise(resolve => { completeRead = resolve; }) });
	r.start();
	await new Promise(resolve => setImmediate(resolve));
	let newFinalizations = 0;
	r.api.WordControl.m_oLogicDocument = { FinalizeAction() { newFinalizations++; } };
	r.helper.specialPasteData.data1 = {};
	r.cancel();
	assert.equal(newFinalizations, 0);
	assert.equal(r.helper.pasteStart, true);
	completeRead(new Response(png));
	await new Promise(resolve => setImmediate(resolve));
	assert.deepEqual(r.sent, []);
});

test('refresh while imgurls is pending releases paste and a late response leaves the next upload intact', async () => {
	const responses = [];
	const r = runtime(['blob:source'], { delayResponse: respond => responses.push(respond) });
	r.start();
	await new Promise(resolve => setImmediate(resolve));
	assert.deepEqual(r.sent, [[dataUrl]]);
	assert.equal(r.api.actions, 1);
	r.cancel();
	assert.equal(r.api.actions, 0);
	assert.equal(r.helper.pasteStart, false);
	assert.equal(r.model.IsActionStarted(), false);
	assert.equal(r.api.fCurCallback, null);

	r.context.AscCommon.g_clipboardBase.PasteFlag = true;
	r.start();
	await new Promise(resolve => setImmediate(resolve));
	assert.equal(responses.length, 2);
	const current = r.api.fCurCallback;
	responses[0]();
	assert.equal(r.api.fCurCallback, current);
	assert.equal(r.api.actions, 1);
	assert.equal(r.completions(), 0);
	assert.deepEqual(r.registrations, []);
	assert.deepEqual(r.events, []);
	responses[1]();
	await r.done;
	assert.equal(r.completions(), 1);
	assert.equal(r.registrations.length, 1);
	assert.equal(r.api.isLongAction(), false);
	assert.equal(r.api.pendingPluginPasteCancels.length, 0);
});

test('refresh cancels an ordinary HTML image upload without waiting for a response', () => {
	const r = runtime([dataUrl], { delayResponse() {} });
	r.start();
	assert.deepEqual(r.sent, [[dataUrl]]);
	r.cancel();
	assert.equal(r.api.isLongAction(), false);
	assert.equal(r.helper.pasteStart, false);
	assert.equal(r.completions(), 0);
});
