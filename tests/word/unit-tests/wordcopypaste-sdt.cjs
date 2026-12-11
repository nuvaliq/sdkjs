const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const filename = path.resolve(__dirname, '../../../common/wordcopypaste.js');
const source = fs.readFileSync(filename, 'utf8');

function getMethod(name) {
    const match = new RegExp(`\\n(?:\\t|    )${name}\\s*:\\s*function\\s*\\(`).exec(source);
    assert.ok(match, name + ' method start');
    const start = match.index;
    const indent = source[start + 1] === '\t' ? '\t' : '    ';
    const end = source.indexOf('\n' + indent + '},', start);
    assert.ok(end > start, name + ' method terminator');
    return source.slice(start + 1, end + indent.length + 3);
}

function element(nodeName, attributes = {}, ...childNodes) {
    const node = {
        nodeName,
        attributes: Object.fromEntries(Object.entries(attributes).map(([name, value]) => [name, {value}])),
        childNodes
    };
    node.getElementsByTagName = (name) => childNodes.flatMap((child) =>
        (child.nodeName.toLowerCase() === name ? [child] : []).concat(child.getElementsByTagName(name))
    );
    return node;
}

class BlockSdt {
    IsBlockLevel() { return true; }
    IsInlineLevel() { return false; }
    SetAlias(alias) { this.alias = alias; }
    ApplyCheckBoxPr(properties) { this.checkbox = properties; }
    ApplyComboBoxPr(properties) { this.list = properties; }
    ApplyDatePickerPr(properties) { this.date = properties; }
}

class InlineSdt extends BlockSdt {
    IsBlockLevel() { return false; }
    IsInlineLevel() { return true; }
    ApplyTextFormPr(properties) { this.textForm = properties; }
    SetComplexFormPr(properties) { this.complexForm = properties; }
    ConvertFormToFixed(width, height) { return {control: this, width, height}; }
}

class TextFormPr {
    constructor() {
        this.maxCharacters = -1;
        this.multiLine = false;
    }
    SetMaxCharacters(value) { this.maxCharacters = value; }
    SetMultiLine(value) { this.multiLine = value; }
}

function createProcessor(forms) {
    const methods = ['_isBlockLevelSdtNode', '_ExecuteBlockLevelStd', '_createTextFormPr', '_createComplexFormPr'];
    const processor = vm.runInNewContext('({' + methods.map(getMethod).join('\n') + '})', {
        CBlockLevelSdt: BlockSdt,
        CInlineLevelSdt: InlineSdt,
        CTextPr: class {},
        AscCommon: {IsSupportOFormFeature: () => forms},
        AscWord: {
            CSdtTextFormPr: TextFormPr,
            CSdtComplexFormPr: class { constructor(type) { this.type = type; } },
            CSdtComboBoxPr: class { AddItem(display, value) { this.item = [display, value]; } }
        }
    }, {filename});

    return Object.assign(processor, {
        aContent: [],
        _fillSdtContent(node, control, block) { control.contentIsBlock = block; },
        _applyFormProperties(node, control) { control.form = true; },
        _createCheckBoxPr() { return {checked: true}; },
        _createDatePickerPr() { return {pr: {date: '2026-01-02'}, hasDate: true}; },
        _CommitElemToParagraph(control) { this.inline = control; },
        _AddToParagraph(drawing) { this.fixed = drawing; }
    });
}

const textForm = () => element('W:TEXTFORM', {maxcharacters: '2', multiline: 't'});
const paragraph = () => element('P');
const sdt = (attributes, ...children) => element('W:SDT', attributes, ...children);

test('is_block_level_sdt_node_distinguishes_block_inline_and_forms', () => {
    const processor = createProcessor(true);
    assert.equal(processor._isBlockLevelSdtNode(sdt({}, element('DIV', {}, paragraph()))), true);
    assert.equal(processor._isBlockLevelSdtNode(sdt({form: 'f'}, paragraph())), true);
    for (const node of [null, sdt({}), sdt({form: 't'}, paragraph()), element('DIV', {}, paragraph())]) {
        assert.equal(processor._isBlockLevelSdtNode(node), false);
    }
});

test('block_sdt_without_form_skips_text_form_pr', () => {
    for (const forms of [true, false]) {
        for (const children of [[paragraph(), paragraph()], [textForm(), paragraph(), paragraph()]]) {
            const processor = createProcessor(forms);
            processor._ExecuteBlockLevelStd(sdt({title: 'Block'}, ...children), {});
            assert.equal(processor.aContent.length, 1);
            const [control] = processor.aContent;
            assert.equal(control.IsBlockLevel(), true);
            assert.equal(control.alias, 'Block');
            assert.equal(control.contentIsBlock, true);
            assert.equal(control.textForm, undefined);
            assert.equal(processor.inline, undefined);
        }
    }
});

test('inline_sdt_without_form_skips_text_form_pr', () => {
    for (const node of [sdt({text: 't'}), sdt({}, textForm()), sdt({form: 'f'}, textForm())]) {
        const processor = createProcessor(true);
        processor._ExecuteBlockLevelStd(node, {});
        assert.equal(processor.inline.IsInlineLevel(), true);
        assert.equal(processor.inline.textForm, undefined);
        assert.equal(processor.inline.form, undefined);
    }
});

test('inline_form_applies_text_form_pr_and_inline_content_mode', () => {
    for (const [children, limit, multiLine] of [[[textForm()], 2, true], [[], -1, false], [[paragraph()], -1, false]]) {
        const processor = createProcessor(true);
        processor._ExecuteBlockLevelStd(sdt({form: 't'}, ...children), {});
        assert.equal(processor.inline.IsInlineLevel(), true);
        assert.equal(processor.inline.contentIsBlock, false);
        assert.equal(processor.inline.form, true);
        assert.equal(processor.inline.textForm.maxCharacters, limit);
        assert.equal(processor.inline.textForm.multiLine, multiLine);
        assert.equal(processor.aContent.length, 0);
    }

    const processor = createProcessor(true);
    processor._ExecuteBlockLevelStd(sdt({form: 't', fixed: 't', fixedwidth: '53', fixedheight: '11'}), {});
    assert.equal(processor.fixed.control.textForm.maxCharacters, -1);
    assert.equal(processor.fixed.width, '53');
    assert.equal(processor.fixed.height, '11');
    assert.equal(processor.inline, undefined);
});

test('complex_form_requires_form_attribute', () => {
    for (const form of ['t', 'f', undefined]) {
        const processor = createProcessor(true);
        const attributes = {complexform: 't', complexformtype: '0'};
        if (form !== undefined) {
            attributes.form = form;
        }
        processor._ExecuteBlockLevelStd(sdt(attributes), {});
        assert.equal(processor.inline.complexForm?.type, form === 't' ? 0 : undefined);
        assert.equal(processor.inline.form, form === 't' ? true : undefined);
    }
});

test('adjacent_word_sdt_types_work_without_form', () => {
    for (const forms of [true, false]) {
        const processor = createProcessor(forms);
        processor._ExecuteBlockLevelStd(sdt({checkbox: 't'}), {});
        assert.equal(processor.inline.checkbox.checked, true);
        for (const listType of ['dropdown', 'combobox']) {
            const item = element('W:LISTITEM', {listvalue: 'id', datavalue: 'Name'});
            processor._ExecuteBlockLevelStd(sdt({[listType]: 't'}, item), {});
            assert.deepEqual(processor.inline.list.item, ['Name', 'id']);
        }
        processor._ExecuteBlockLevelStd(sdt({maptodatetime: 't'}), {});
        assert.equal(processor.inline.date?.date, forms ? '2026-01-02' : undefined);
    }
});
