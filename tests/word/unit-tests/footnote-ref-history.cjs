const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.resolve(__dirname, '../../..');
const context = vm.createContext({});
context.window = context;
context.para_FootnoteReference = 1;
context.para_EndnoteReference = 2;
context.para_FootnoteRef = 3;
context.para_EndnoteRef = 4;
context.Asc = {c_oAscNumberingFormat: {Decimal: 0, LowerRoman: 1}};
context.Numbering_Number_To_String = String;
context.Numbering_Number_To_Roman = value => value === 3 ? 'iii' : String(value);
context.AscWord = {CRunElementBase: function () {}};
context.AscCommonWord = {};
context.CFootEndnote = class CFootEndnote {
	constructor(id) { this.id = id; this.number = 2; }
	SetRef(ref) { this.Ref = ref; }
	GetId() { return this.id; }
	GetNumber() { return this.number; }
	GetReferenceSectPr() { return {GetFootnoteNumFormat: () => 0, GetEndnoteNumFormat: () => 0}; }
};
context.AscCommonWord.CFootEndnote = context.CFootEndnote;
context.g_oTableId = {Get_ById(id) { return this.items[id] || null; }, items: {}};

for (const name of ['FootnoteReference', 'EndnoteReference', 'FootnoteRef', 'EndnoteRef']) {
	const filename = path.join(root, 'word/Editor/Paragraph/RunContent', name + '.js');
	vm.runInContext(fs.readFileSync(filename, 'utf8'), context, {filename});
}

for (const [kind, Class] of [
	['footnote', context.AscWord.CRunFootnoteRef],
	['endnote', context.AscWord.CRunEndnoteRef]
]) {
	test(kind + ' number does not serialize a document ID', () => {
		const note = new context.CFootEndnote('note-' + kind);
		const document = {GetId: () => 'document'};
		context.g_oTableId.items = {document, [note.GetId()]: note};
		const marker = new Class(note);
		marker.private_Measure = () => {};
		marker.UpdateNumber(document);
		assert.equal(marker.Footnote, null);

		const encoded = [];
		marker.Write_ToBinary({
			WriteLong: value => encoded.push(value),
			WriteString2: value => encoded.push(value),
			WriteBool: value => encoded.push(value)
		});
		assert.equal(encoded[1], '');
		const decoded = new Class(null);
		decoded.Read_FromBinary({GetString2: () => encoded[1], GetBool: () => encoded[2]});
		assert.equal(decoded.Footnote, null);
	});

	test(kind + ' number keeps its note ID in a valid container', () => {
		const note = new context.CFootEndnote('note-' + kind);
		const marker = new Class(note);
		marker.private_Measure = () => {};
		marker.UpdateNumber(note);
		assert.equal(marker.Footnote, note);
		assert.equal(marker.Number, 2);
		const encoded = [];
		marker.Write_ToBinary({
			WriteLong: value => encoded.push(value),
			WriteString2: value => encoded.push(value),
			WriteBool: value => encoded.push(value)
		});
		assert.equal(encoded[1], note.GetId());
	});

	test(kind + ' internal number does not replace the external reference', () => {
		const note = new context.CFootEndnote('note-' + kind);
		const externalRef = {kind: 'external'};
		note.SetRef(externalRef);
		context.g_oTableId.items = {[note.GetId()]: note};
		const marker = new Class(note);
		assert.equal(note.Ref, externalRef, 'construction preserves external reference');
		const copy = marker.Copy();
		assert.equal(copy.Footnote, note);
		assert.equal(note.Ref, externalRef, 'copy preserves external reference');
		const decoded = new Class(null);
		decoded.Read_FromBinary({GetString2: () => note.GetId(), GetBool: () => true});
		assert.equal(decoded.Footnote, note);
		assert.equal(note.Ref, externalRef, 'history read preserves external reference');
	});

	test(kind + ' copy retains the visible number before renumbering', () => {
		const note = new context.CFootEndnote('note-' + kind);
		const marker = new Class(note);
		marker.Number = 3;
		marker.NumFormat = context.Asc.c_oAscNumberingFormat.LowerRoman;
		const copy = marker.Copy();
		note.number = 4;
		assert.equal(copy.ClipboardText, 'iii');
	});

	test(kind + ' legacy marker without a note stays without clipboard text when copied', () => {
		const marker = new Class(null);
		const copy = marker.Copy();
		assert.equal(copy.ClipboardText, undefined);
		assert.equal(copy.Copy().ClipboardText, undefined);
	});
}
