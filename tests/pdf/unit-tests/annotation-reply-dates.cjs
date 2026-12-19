process.env.TZ = 'UTC';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../../..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');
const date = 'D:20261126132805Z';
const stamp = 1795699685000;

function functionSource(source, marker) {
	const start = source.indexOf(marker);
	assert.ok(start >= 0, marker);
	const fn = source.indexOf('function', start);
	const open = source.indexOf('{', fn);
	let depth = 0, quote = '', comment = '';
	for (let i = open; i < source.length; i++) {
		const c = source[i], next = source[i + 1];
		if (comment === '//') { if (c === '\n') comment = ''; continue; }
		if (comment === '/*') { if (c === '*' && next === '/') { comment = ''; i++; } continue; }
		if (quote) { if (c === '\\') i++; else if (c === quote) quote = ''; continue; }
		if (c === '/' && (next === '/' || next === '*')) { comment = c + next; i++; continue; }
		if (c === '"' || c === "'") { quote = c; continue; }
		if (c === '{') depth++;
		if (c === '}' && --depth === 0) return source.slice(fn, i + 1);
	}
	throw new Error('Unclosed function: ' + marker);
}

function createEnvironment() {
	let nextId = 0;
	const notifications = [];
	const changes = [];
	let noHistory = 0;
	const viewer = {IsOpenAnnotsInProgress: true};
	const doc = {Viewer: viewer, CheckComment() {}, AddAnnot() {}};
	const editor = {
		getPDFDoc: () => doc,
		getDocumentRenderer: () => viewer,
		sync_ChangeCommentData(id, data) { notifications.push(data); }
	};
	const AscPDF = {
		ANNOTATIONS_TYPES: {Text: 0, Popup: 16},
		TEXT_ICONS_TYPES: {comment: 0},
		Api: {Types: {display: {visible: 0, hidden: 1, noView: 3}}},
		CPdfShape: function() {}
	};
	const AscCommon = {
		History: {
			Add(change) { if (!noHistory && change instanceof context.CChangesPDFAnnotCommentData) changes.push(change); },
			CanAddChanges: () => false, UndoRedoInProgress: false,
			StartNoHistoryMode() { noHistory++; }, EndNoHistoryMode() { noHistory--; }
		},
		g_oIdCounter: {Get_NewId: () => String(++nextId)},
		CLock: function() {}, CContentChanges: function() {},
		CreateDurableId: () => ++nextId, CreateGUID: () => "guid-" + ++nextId,
		g_oTableId: {m_aPairs: {}}, UserInfoParser: {getCurrentName: () => "Copy Author"},
		CommandType: {ctAnnotField: 164},
		isEqualSortedArrays: (a, b) => JSON.stringify(a) === JSON.stringify(b)
	};
	const Asc = {editor, c_oAscMaxCellOrCommentLength: 32767};
	const context = vm.createContext({
		window: {AscPDF}, AscPDF, AscCommon, Asc, editor,
		AscFormat: {
			CBaseNoIdObject: function() {}, CGraphicObjectBase: function() {}, CGroupShape: function() {},
			InitClass(derived, base) { Object.setPrototypeOf(derived.prototype, base.prototype); }
		},
		AscDFH: {}
	});
	for (const file of ['pdf/src/annotations/base.js', 'pdf/src/annotations/text.js']) {
		const source = read(file);
		for (const name of source.matchAll(/new (CChanges\w+)\(/g)) context[name[1]] = function() {};
		vm.runInContext(source, context, {filename: file});
	}
	const wordApi = read('word/api.js');
	vm.runInContext(functionSource(wordApi, 'function asc_CCommentDataWord('), context);
	for (const match of wordApi.matchAll(/asc_CCommentDataWord\.prototype\.(\w+)\s*=\s*function/g)) {
		vm.runInContext('asc_CCommentDataWord.prototype.' + match[1] + ' = ' +
			functionSource(wordApi, match[0]), context);
	}
	Asc.asc_CCommentDataWord = context.asc_CCommentDataWord;
	const freeTextCommentData = vm.runInContext('(' + functionSource(read('pdf/src/annotations/freeText.js'),
		'CAnnotationFreeText.prototype.GetAscCommentData =') + ')', context);
	AscPDF.CAnnotationFreeText = function() {};
	AscPDF.CAnnotationFreeText.prototype.GetAscCommentData = freeTextCommentData;
	const lineCommentData = vm.runInContext('(' + functionSource(read('pdf/src/annotations/line.js'),
		'CAnnotationLine.prototype.GetAscCommentData =') + ')', context);
	AscCommon.CCommentData = vm.runInContext('(' + functionSource(read('word/Editor/Comments.js'),
		'function CCommentData()') + ')', context);
	context.CCommentData = AscCommon.CCommentData;
	const comments = read('word/Editor/Comments.js');
	AscCommon.CCommentData.prototype.SetUserData = vm.runInContext('(' + functionSource(comments,
		'CCommentData.prototype.SetUserData =') + ')', context);
	const history = read('common/HistoryCommon.js');
	const pdfHistory = read('pdf/src/history/annotsChanges.js');
	context.AscDFH.CChangesBaseObjectProperty = function(target, oldValue, newValue, color) {
		Object.assign(this, {Class: target, Old: oldValue, New: newValue, Color: color === true});
	};
	const baseHistory = context.AscDFH.CChangesBaseObjectProperty.prototype;
	for (const name of ['Undo', 'Redo']) {
		baseHistory[name] = vm.runInContext('(' + functionSource(history, 'CChangesBaseProperty.prototype.' + name + ' =') + ')', context);
	}
	for (const name of ['ReadFromBinary', 'WriteToBinary', 'ReadAdditional', 'WriteAdditional', 'private_IsCreateEmptyObject']) {
		baseHistory[name] = vm.runInContext('(' + functionSource(history,
			'CChangesBaseObjectProperty.prototype.' + name + ' =') + ')', context);
	}
	const start = pdfHistory.indexOf('function CChangesPDFAnnotCommentData(');
	vm.runInContext(pdfHistory.slice(start, pdfHistory.indexOf('function CChangesPDFAnnotReply(', start)), context);
	const documentSource = read('pdf/src/document.js');
	for (const name of ['CreateAnnotByProps', 'ReadAnnotFromJSON', 'ReadAnnotReplyJSON']) {
		AscPDF[name] = vm.runInContext('(' + functionSource(documentSource, 'function ' + name + '(') + ')', context);
	}
	doc.importAnnotations = vm.runInContext('(' + functionSource(documentSource,
		'CPDFDoc.prototype.private_AddAnnotsByInfo =') + ')', context);
	viewer.getPDFDoc = () => doc;
	doc.DoAction = action => action();
	doc.EditComment = vm.runInContext('(' + functionSource(documentSource,
		'CPDFDoc.prototype.EditComment =') + ')', context);
	editor.asc_changeComment = vm.runInContext('(' + functionSource(read('pdf/api.js'),
		'PDFEditorApi.prototype.asc_changeComment =') + ')', context);
	return {context, AscPDF, doc, editor, viewer, notifications, changes, freeTextCommentData, lineCommentData};
}

function annotation(name, extra = {}) {
	return {
		type: 0, UniqueName: name, Contents: name + ' text', User: 'Test Author', OUserID: 'author',
		page: 0, rect: {x1: 10, y1: 20, x2: 30, y2: 40}, AP: {i: 1, have: false},
		CreationDate: date, LastModified: date, ...extra
	};
}

function importReply(dates, absent = []) {
	const env = createEnvironment();
	const parent = env.AscPDF.ReadAnnotFromJSON(annotation('parent'), env.doc);
	const json = annotation('reply', {RefTo: 1, AP: {i: 2}, ...dates});
	for (const field of absent) delete json[field];
	env.AscPDF.ReadAnnotReplyJSON(parent, json);
	assert.equal(parent._replies.length, 1);
	const reply = parent._replies[0];
	assert.equal(reply.GetInReplyTo(), parent);
	assert.equal(reply.GetContents(), 'reply text');
	assert.equal(reply.GetAuthor(), 'Test Author');
	assert.equal(reply.GetUserId(), 'author');
	assert.equal(reply.GetName(), 'reply');
	assert.equal(reply.GetApIdx(), 2);
	assert.equal(env.notifications.at(-1).m_aReplies[0].m_sText, 'reply text');
	return {...env, parent, reply};
}

const invalidDates = [
	['undefined', undefined], ['null', null], ['empty', ''], ['whitespace', '   '],
	['number', 42], ['object', {}], ['unparseable', 'invalid'], ['incomplete offset', 'D:20261126132805+']
];

for (const field of ['CreationDate', 'LastModified']) {
	test('imports a reply without the ' + field + ' property', () => {
		const {reply} = importReply({}, [field]);
		assert.equal(reply.GetCreationDate(), field === 'CreationDate' ? undefined : stamp);
		assert.equal(reply.GetModDate(), field === 'LastModified' ? undefined : stamp);
	});
	for (const [label, value] of invalidDates) {
		test('imports a reply with ' + label + ' ' + field + ' and preserves its other date', () => {
			const {reply} = importReply({[field]: value});
			assert.equal(reply.GetCreationDate(), field === 'CreationDate' ? undefined : stamp);
			assert.equal(reply.GetModDate(), field === 'LastModified' ? undefined : stamp);
		});
	}
}

test('imports both missing or unparseable reply dates without inventing timestamps', () => {
	for (const value of [undefined, 'invalid']) {
		const {reply, notifications} = importReply({CreationDate: value, LastModified: value});
		assert.equal(reply.GetCreationDate(), undefined);
		assert.equal(reply.GetModDate(), undefined);
		assert.equal(notifications.at(-1).m_aReplies[0].m_sOOTime, '');
	}
});

for (const [input, expected] of [
	[date, stamp], ["D:20261126152805+02'00'", stamp], ['D:19700101000000Z', 0],
	['D:19691231235959Z', -1000]
]) {
	test('preserves the timestamp of ' + input, () => {
		const {reply} = importReply({CreationDate: input, LastModified: input});
		assert.equal(reply.GetCreationDate(), expected);
		assert.equal(reply.GetModDate(), expected);
	});
}

test('continues reading annotations after replies with missing dates and keeps their order', () => {
	const {doc, viewer, AscPDF} = createEnvironment();
	const roots = doc.importAnnotations([
		annotation('parent'),
		annotation('first', {RefTo: 1, AP: {i: 2}, CreationDate: undefined}),
		annotation('second', {RefTo: 1, AP: {i: 3}, LastModified: undefined}),
		annotation('third', {RefTo: 1, AP: {i: 4}, CreationDate: undefined, LastModified: undefined}),
		annotation('review', {RefTo: 1, StateModel: AscPDF.TEXT_ANNOT_STATE_MODEL.Review, AP: {i: 5}}),
		annotation('orphan', {RefTo: 99, AP: {i: 6}}),
		annotation('trailing', {AP: {i: 7}})
	]);
	assert.deepEqual(Array.from(roots, a => a.GetName()), ['parent', 'trailing']);
	assert.deepEqual(Array.from(roots[0]._replies, a => a.GetName()), ['first', 'second', 'third']);
	assert.equal(viewer.IsOpenAnnotsInProgress, false);
});

test('preserves ordinary annotations with and without dates', () => {
	const {AscPDF, doc} = createEnvironment();
	const valid = AscPDF.ReadAnnotFromJSON(annotation('valid'), doc);
	const absent = AscPDF.ReadAnnotFromJSON(annotation('absent', {
		CreationDate: undefined, LastModified: undefined
	}), doc);
	assert.equal(valid.GetCreationDate(), '1795699685000');
	assert.equal(valid.GetModDate(), '1795699685000');
	assert.equal(absent.GetCreationDate(), undefined);
	assert.equal(absent.GetModDate(), undefined);
});

for (const parentType of ['FreeText', 'captioned Line']) {
	for (const [input, expected] of [[undefined, ''], ['invalid', ''], ['D:19700101000000Z', '0']]) {
		test('imports the first reply of ' + parentType + ' with modified date ' + input, () => {
			const env = createEnvironment();
			const originalRead = env.AscPDF.ReadAnnotFromJSON;
			env.AscPDF.ReadAnnotFromJSON = (json, doc) => {
				const annot = originalRead(json, doc);
				if (json.UniqueName === 'parent') {
					annot.GetAscCommentData = parentType === 'FreeText' ? env.freeTextCommentData : env.lineCommentData;
					annot.IsUseContentAsComment = () => false;
				}
				return annot;
			};
			const roots = env.doc.importAnnotations([
				annotation('parent'), annotation('reply', {RefTo: 1, AP: {i: 2}, LastModified: input}),
				annotation('trailing', {AP: {i: 3}})
			]);
			assert.deepEqual(Array.from(roots, a => a.GetName()), ['parent', 'trailing']);
			assert.equal(roots[0]._replies.length, 1);
			assert.equal(roots[0]._replies[0].GetInReplyTo(), roots[0]);
			assert.equal(env.notifications.at(-1).m_sText, 'reply text');
			assert.equal(env.notifications.at(-1).m_sOOTime, expected);
			assert.equal(env.viewer.IsOpenAnnotsInProgress, false);
		});
	}
}

function recordingMemory() {
	let pos = 0;
	const entries = new Map();
	const write = (type, value, size) => { entries.set(pos, {type, value}); pos += size; };
	return {
		entries, GetCurPosition: () => pos, Skip(size) { pos += size; }, Seek(offset) { pos = offset; },
		WriteByte(value) { write('byte', value, 1); },
		WriteLong(value) { write('long', value, 4); },
		WriteDouble(value) { write('double', value, 8); },
		WriteString(value) { write('string', value, 4 + value.length * 2); }
	};
}

for (const [creation, modified] of [[false, false], [false, true], [true, false], [true, true]]) {
	test('serializes reply date presence: creation=' + creation + ', modified=' + modified, () => {
		const {reply, AscPDF} = importReply({
			CreationDate: creation ? date : undefined, LastModified: modified ? date : undefined
		});
		reply.SetOriginPage(0);
		const memory = recordingMemory();
		reply.WriteToBinary(memory);
		assert.equal(Boolean(memory.entries.get(50).value & (1 << 5)), modified);
		assert.equal(Boolean(memory.entries.get(memory.posForFlags).value & (1 << 4)), creation);
		const dates = Array.from(memory.entries.values()).filter(e => e.type === 'string' && e.value.startsWith('D:'));
		assert.equal(dates.length, Number(creation) + Number(modified));
		for (const entry of dates) {
			assert.equal(entry.value, "D:20261126132805=00'00'");
			assert.equal(AscPDF.ParsePDFDate(entry.value).getTime(), stamp);
		}
	});
}

for (const [label, modified, editedTime, expected] of [
	['missing time', undefined, undefined, undefined],
	['epoch', 'D:19700101000000Z', undefined, 0],
	['updated time', undefined, String(stamp + 1000), stamp + 1000]
]) {
	test('saves edited reply text and date fields: ' + label, () => {
		const {AscPDF, doc, editor} = createEnvironment();
		doc.annots = doc.importAnnotations([
			annotation('parent'),
			annotation('reply', {RefTo: 1, AP: {i: 2}, LastModified: modified})
		]);
		const parent = doc.annots[0];
		const thread = parent.GetAscCommentData();
		const comment = thread.asc_getReply(0);
		comment.asc_putText('edited reply');
		if (editedTime !== undefined) comment.asc_putOnlyOfficeTime(editedTime);
		editor.asc_changeComment(parent.GetId(), thread);

		const reply = parent.GetReply(0);
		reply.SetOriginPage(0);
		const memory = recordingMemory();
		reply.WriteToBinary(memory);
		const strings = Array.from(memory.entries.values()).filter(e => e.type === 'string').map(e => e.value);
		assert.ok(strings.includes('edited reply'));
		const dates = strings.filter(s => s.startsWith('D:'));
		assert.deepEqual(dates.map(s => AscPDF.ParsePDFDate(s)?.getTime()),
			expected === undefined ? [stamp] : [expected, stamp], dates.join(', '));
		assert.equal(Boolean(memory.entries.get(50).value & (1 << 5)), expected !== undefined);
		assert.equal(reply.GetModDate(), editedTime === undefined ? expected : editedTime);
	});
}

function assertSavedReply(env, reply, text, created, modified) {
	reply.SetOriginPage(0);
	const memory = recordingMemory();
	reply.WriteToBinary(memory);
	const strings = Array.from(memory.entries.values()).filter(e => e.type === 'string').map(e => e.value);
	assert.ok(strings.includes(text));
	assert.equal(Boolean(memory.entries.get(50).value & (1 << 5)), modified !== undefined);
	assert.equal(Boolean(memory.entries.get(memory.posForFlags).value & (1 << 4)), created !== undefined);
	const dates = strings.filter(s => s.startsWith('D:'));
	assert.deepEqual(dates.map(s => env.AscPDF.ParsePDFDate(s)?.getTime()),
		[modified, created].filter(time => time !== undefined), dates.join(', '));
}

for (const [label, creation, modified, expectedCreation, expectedModified] of [
	['only creation', date, undefined, stamp, undefined],
	['only modification', undefined, 'D:19700101000000Z', undefined, 0],
	['distinct dates', 'D:19700101000000Z', date, 0, stamp],
	['no dates', undefined, undefined, undefined, undefined]
]) {
	test('copy preserves reply dates: ' + label, () => {
		const env = importReply({CreationDate: creation, LastModified: modified});
		const copy = env.parent.Copy();
		assertSavedReply(env, copy.GetReply(0), 'reply text', expectedCreation, expectedModified);
	});

	test('undo and redo reply deletion preserve dates: ' + label, () => {
		const env = importReply({CreationDate: creation, LastModified: modified});
		const {parent, doc, editor, changes} = env;
		doc.annots = [parent];
		const thread = parent.GetAscCommentData();
		thread.m_aReplies.length = 0;
		editor.asc_changeComment(parent.GetId(), thread);
		assert.equal(parent.GetReplies().length, 0);
		const deletion = changes.at(-1);
		deletion.Undo();
		assertSavedReply(env, parent.GetReply(0), 'reply text', expectedCreation, expectedModified);
		deletion.Redo();
		assert.equal(parent.GetReplies().length, 0);
		deletion.Undo();
		assertSavedReply(env, parent.GetReply(0), 'reply text', expectedCreation, expectedModified);
	});
}

test('undo clears and redo restores an explicitly supplied reply modification date', () => {
	const env = importReply({LastModified: undefined});
	const {parent, doc, editor, changes} = env;
	doc.annots = [parent];
	const thread = parent.GetAscCommentData();
	thread.asc_getReply(0).asc_putText('updated text');
	thread.asc_getReply(0).asc_putOnlyOfficeTime(String(stamp + 1000));
	editor.asc_changeComment(parent.GetId(), thread);
	const edit = changes.at(-1);
	assertSavedReply(env, parent.GetReply(0), 'updated text', stamp, stamp + 1000);
	edit.Undo();
	assertSavedReply(env, parent.GetReply(0), 'reply text', stamp, undefined);
	edit.Redo();
	assertSavedReply(env, parent.GetReply(0), 'updated text', stamp, stamp + 1000);
});

for (const parentType of ['FreeText', 'captioned Line']) {
	function openThread() {
		const env = importReply({LastModified: undefined});
		env.parent.GetAscCommentData = parentType === 'FreeText' ? env.freeTextCommentData : env.lineCommentData;
		env.parent.IsUseContentAsComment = () => false;
		env.doc.annots = [env.parent];
		return env;
	}

	test('adding the first child keeps the main comment of ' + parentType, () => {
		const env = openThread();
		const thread = env.parent.GetAscCommentData();
		const child = new env.context.Asc.asc_CCommentDataWord(null);
		child.asc_putText('child text');
		child.asc_putOnlyOfficeTime(String(stamp + 1000));
		thread.asc_addReply(child);
		env.editor.asc_changeComment(env.parent.GetId(), thread);

		const updated = env.parent.GetAscCommentData();
		assert.equal(updated.asc_getText(), 'reply text');
		assert.equal(updated.asc_getRepliesCount(), 1);
		assert.equal(updated.asc_getReply(0).asc_getText(), 'child text');
		assertSavedReply(env, env.parent.GetReply(0), 'reply text', stamp, undefined);
		assertSavedReply(env, env.parent.GetReply(1), 'child text', stamp + 1000, stamp + 1000);
	});

	test('copy preserves the main comment and children of ' + parentType, () => {
		const env = openThread();
		env.AscPDF.ReadAnnotReplyJSON(env.parent, annotation('child', {RefTo: 1, AP: {i: 3}, CreationDate: undefined}));
		const copy = env.parent.Copy();
		assertSavedReply(env, copy.GetReply(0), 'reply text', stamp, undefined);
		assertSavedReply(env, copy.GetReply(1), 'child text', undefined, stamp);
	});

	test('undo restores the first child after the main comment of ' + parentType, () => {
		const env = openThread();
		env.AscPDF.ReadAnnotReplyJSON(env.parent, annotation('first', {RefTo: 1, AP: {i: 3}, CreationDate: undefined}));
		env.AscPDF.ReadAnnotReplyJSON(env.parent, annotation('second', {RefTo: 1, AP: {i: 4}}));
		const thread = env.parent.GetAscCommentData();
		thread.m_aReplies.splice(0, 1);
		env.editor.asc_changeComment(env.parent.GetId(), thread);
		const deletion = env.changes.at(-1);
		deletion.Undo();
		assertSavedReply(env, env.parent.GetReply(0), 'reply text', stamp, undefined);
		assertSavedReply(env, env.parent.GetReply(1), 'first text', undefined, stamp);
		assertSavedReply(env, env.parent.GetReply(2), 'second text', stamp, stamp);
		deletion.Redo();
		assert.equal(env.parent.GetAscCommentData().asc_getText(), 'reply text');
		assert.equal(env.parent.GetReplies().length, 2);
		assertSavedReply(env, env.parent.GetReply(1), 'second text', stamp, stamp);
	});
}

test('editing an existing timestamp with an empty UI time preserves it through redo', () => {
	const env = importReply({CreationDate: undefined});
	const {parent, doc, editor, changes} = env;
	doc.annots = [parent];
	const thread = parent.GetAscCommentData();
	thread.asc_getReply(0).asc_putText('updated text');
	thread.asc_getReply(0).asc_putOnlyOfficeTime('');
	editor.asc_changeComment(parent.GetId(), thread);
	const edit = changes.at(-1);
	assertSavedReply(env, parent.GetReply(0), 'updated text', undefined, stamp);
	edit.Undo();
	assertSavedReply(env, parent.GetReply(0), 'reply text', undefined, stamp);
	edit.Redo();
	assertSavedReply(env, parent.GetReply(0), 'updated text', undefined, stamp);
});

test('undo restores each reply with its own dates and position in a thread', () => {
	const env = createEnvironment();
	const {doc, editor, changes} = env;
	doc.annots = doc.importAnnotations([
		annotation('parent'),
		annotation('first', {RefTo: 1, AP: {i: 2}, LastModified: undefined}),
		annotation('second', {RefTo: 1, AP: {i: 3}, CreationDate: undefined})
	]);
	const parent = doc.annots[0];
	const thread = parent.GetAscCommentData();
	thread.m_aReplies.splice(0, 1);
	editor.asc_changeComment(parent.GetId(), thread);
	changes.at(-1).Undo();
	assertSavedReply(env, parent.GetReply(0), 'first text', stamp, undefined);
	assertSavedReply(env, parent.GetReply(1), 'second text', undefined, stamp);
});

test('a newly added reply uses its supplied time for both PDF dates', () => {
	const env = importReply({LastModified: undefined});
	const {parent, doc, editor, changes} = env;
	doc.annots = [parent];
	const thread = parent.GetAscCommentData();
	const newReply = new env.context.Asc.asc_CCommentDataWord(null);
	newReply.asc_putText('new reply');
	newReply.asc_putOnlyOfficeTime(String(stamp + 1000));
	thread.asc_addReply(newReply);
	editor.asc_changeComment(parent.GetId(), thread);
	const edit = changes.at(-1);
	assertSavedReply(env, parent.GetReply(1), 'new reply', stamp + 1000, stamp + 1000);
	edit.Undo();
	assert.equal(parent.GetReplies().length, 1);
	edit.Redo();
	assertSavedReply(env, parent.GetReply(0), 'reply text', stamp, undefined);
	assertSavedReply(env, parent.GetReply(1), 'new reply', stamp + 1000, stamp + 1000);
});

function historyStream(context, change, writeLegacy = false) {
	const memorySource = read('common/Drawings/Metafile.js');
	const readerSource = read('common/SerializeCommonWordExcel.js');
	const Memory = vm.runInContext('(' + functionSource(memorySource, 'function CMemory(') + ')', context);
	context.c_oSerConstants = {ReadOk: 0};
	context.AscFonts = {FT_Common: {UintToInt: value => value | 0}};
	const Reader = vm.runInContext('(() => {' + readerSource.slice(readerSource.indexOf('function FT_Stream2('),
		readerSource.indexOf('FT_Stream2.prototype.EnterFrame')) + 'return FT_Stream2;})()', context);
	const memory = new Memory(true);
	memory.Init(4096);
	if (writeLegacy) {
		context.AscDFH.CChangesBaseObjectProperty.prototype.WriteToBinary.call(change, memory);
	} else {
		change.WriteToBinary(memory);
	}
	const bytes = memory.GetDataUint8();
	return new Reader(bytes, bytes.length);
}

test('replays a serialized deletion and reads older comment history records', () => {
	const env = importReply({LastModified: undefined});
	const {parent, doc, editor, changes, context} = env;
	doc.annots = [parent];
	const thread = parent.GetAscCommentData();
	thread.m_aReplies.length = 0;
	editor.asc_changeComment(parent.GetId(), thread);
	const deletion = changes.at(-1);

	const legacy = historyStream(context, deletion, true);
	const oldRecord = new deletion.constructor(parent);
	oldRecord.ReadFromBinary(legacy);
	assert.equal(legacy.GetCurPos(), legacy.GetSize());
	assert.equal(oldRecord.Old.m_aReplies[0].m_sText, 'reply text');

	const stream = historyStream(context, deletion);
	const base = context.AscDFH.CChangesBaseObjectProperty.prototype;
	const oldReaderResult = new deletion.constructor(parent);
	base.ReadFromBinary.call(oldReaderResult, stream);
	assert.equal(oldReaderResult.Old.m_aReplies[0].m_sText, 'reply text');
	stream.Seek2(0);
	const restored = new deletion.constructor(parent);
	restored.ReadFromBinary(stream);
	assert.equal(stream.GetCurPos(), stream.GetSize());
	restored.Undo();
	assertSavedReply(env, parent.GetReply(0), 'reply text', stamp, undefined);
});

test('undo of a legacy edit restores a missing modification date', () => {
	const env = importReply({LastModified: undefined});
	const {parent, doc, editor, changes, context} = env;
	doc.annots = [parent];
	const thread = parent.GetAscCommentData();
	thread.asc_getReply(0).asc_putText('updated text');
	thread.asc_getReply(0).asc_putOnlyOfficeTime(String(stamp + 1000));
	editor.asc_changeComment(parent.GetId(), thread);
	const edit = changes.at(-1);
	const legacy = new edit.constructor(parent);
	legacy.ReadFromBinary(historyStream(context, edit, true));
	legacy.Undo();
	assertSavedReply(env, parent.GetReply(0), 'reply text', stamp, undefined);
});

function annotationWithoutContents(name, extra = {}) {
	const json = annotation(name, extra);
	delete json.Contents;
	return json;
}

for (const [label, contents] of [['absent', undefined], ['null', null]]) {
	test('opens replies to a note with ' + label + ' contents and keeps reading later annotations', () => {
		const {doc, viewer} = createEnvironment();
		const parent = annotationWithoutContents('parent');
		if (contents === null)
			parent.Contents = null;
		const roots = doc.importAnnotations([
			parent,
			annotation('first', {RefTo: 1, AP: {i: 2}}),
			annotation('second', {RefTo: 1, AP: {i: 3}}),
			annotation('trailing', {AP: {i: 4}})
		]);
		assert.deepEqual(Array.from(roots, a => a.GetName()), ['parent', 'trailing']);
		assert.deepEqual(Array.from(roots[0]._replies, a => a.GetContents()), ['first text', 'second text']);
		assert.equal(roots[0].GetAscCommentData(), undefined);
		assert.equal(viewer.IsOpenAnnotsInProgress, false);
		// Unchanged objects are saved from the source file as they are.
		assert.equal(roots[0].IsChanged(), false);
		assert.deepEqual(Array.from(roots[0]._replies, a => a.IsChanged()), [false, false]);
	});
}

test('a question added to a note without contents shows its imported replies', () => {
	const {doc, viewer} = createEnvironment();
	const [note] = doc.importAnnotations([
		annotationWithoutContents('parent'),
		annotation('first', {RefTo: 1, AP: {i: 2}})
	]);
	viewer.IsOpenAnnotsInProgress = false;
	note.SetContents('question');
	const card = note.GetAscCommentData();
	assert.equal(card.asc_getText(), 'question');
	assert.deepEqual(Array.from(card.m_aReplies, r => r.asc_getText()), ['first text']);
});

test('attaches a reply to a markup annotation without contents', () => {
	const {AscPDF, doc} = createEnvironment();
	const square = new AscPDF.CAnnotationBase('square', 4, [10, 20, 30, 40], doc);
	AscPDF.ReadAnnotReplyJSON(square, annotation('reply', {RefTo: 1, AP: {i: 2}}));
	assert.deepEqual(Array.from(square._replies, a => a.GetContents()), ['reply text']);
	assert.equal(square.GetAscCommentData(), undefined);
});

function saveDocument(env, annots) {
	const {context, AscPDF, doc} = env;
	const written = [], deleted = [];
	for (const annot of annots) {
		for (const object of [annot, ...annot.GetReplies()])
			object.WriteToBinary = () => written.push(object.GetName());
	}
	const pending = [];
	let position = 0;
	context.AscCommon.CMemory = function() {
		Object.assign(this, {
			data: new Uint8Array(0), Init() {}, GetCurPosition: () => 0, Seek(pos) { position = pos; }, Skip(n) { position += n; },
			// A deletion command is followed by its length and the annotation index.
			WriteByte(value) { pending.length = 0; pending.push(value); position++; },
			WriteLong(value) {
				if (pending[0] === context.AscCommon.CommandType.ctAnnotFieldDelete && pending.push(value) === 3)
					deleted.push(value);
				position += 4;
			},
			WriteDouble() { position += 8; }, WriteString() {}, WriteStringA() {}, WriteBuffer() {}
		});
	};
	Object.assign(context.AscCommon.CommandType, {ctAnnotFieldDelete: 1, ctPageRotate: 2, ctPageClear: 3, ctWidgetsInfo: 4});
	AscPDF.CommandType = {editPage: 0, addPage: 1, removePage: 2, movePage: 3, widgetInfo: 4, mergePages: 5, saveModeNew: 6};
	AscPDF.TEXT_ANNOT_STATE_MODEL = AscPDF.TEXT_ANNOT_STATE_MODEL || context.AscPDF.TEXT_ANNOT_STATE_MODEL;
	Object.assign(doc, {
		annots, widgets: [], mergedPagesData: [], BlurActiveObject() {}, RecalculateAll() {},
		HasAppliedRedact: () => false, GetCalculateInfo: () => ({ids: []})
	});
	const source = env.sourceAnnots;
	const page = {
		getPDFDoc: () => doc, getPageRotate: () => 0, scheduledRepaintTimer: 1,
		InitDocRenderer(memory) { memory.docRenderer = {}; return memory.docRenderer; },
		pagesInfo: {pages: [{annots, fields: [], drawings: []}]},
		file: {
			nativeFile: {getAnnotationsInfo: () => source, getInteractiveFormsInfo: () => ({})},
			pages: [{originIndex: 0, Rotate: 0, originRotate: 0, isRecognized: false}], originalPagesCount: 1
		}
	};
	const save = vm.runInContext('(' + functionSource(read('pdf/src/viewer.js'), 'CHtmlPage.prototype.Save =') + ')', context);
	save.call(page);
	return {written, deleted};
}

test('saving after an edit of another annotation keeps replies to a note without contents as in the source', () => {
	const env = createEnvironment();
	env.sourceAnnots = [
		annotationWithoutContents('parent', {AP: {i: 1, have: true}}),
		annotation('first', {RefTo: 1, AP: {i: 2, have: true}}),
		annotation('second', {RefTo: 1, AP: {i: 3, have: true}}),
		annotation('square', {type: 4, AP: {i: 4, have: true}})
	];
	const roots = env.doc.importAnnotations(env.sourceAnnots.slice(0, 3));
	const square = new env.AscPDF.CAnnotationBase('square', 4, [10, 20, 30, 40], env.doc);
	square.SetApIdx(4);
	square.SetDrawFromStream(true);
	roots.push(square);
	env.viewer.IsOpenAnnotsInProgress = false;
	const unchanged = saveDocument(env, roots);
	assert.deepEqual(unchanged.written, ['parent']);
	assert.deepEqual(unchanged.deleted, []);
	square.SetContents('edited');
	square._wasChanged = true;
	const {written, deleted} = saveDocument(env, roots);
	// Notes are always rewritten; their replies are kept from the source file.
	assert.deepEqual(written, ['parent', 'square']);
	assert.deepEqual(deleted, []);
});
