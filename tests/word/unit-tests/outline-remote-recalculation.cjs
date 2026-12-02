/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/* Run: node tests/word/unit-tests/outline-remote-recalculation.cjs
 * Exercise the remote load and outline queue with only page layout replaced.
 */
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const {test} = require('node:test');
const root = path.resolve(__dirname, '../../..');
const source = file => fs.readFileSync(path.join(root, file), 'utf8');
function method(file, from, to) {
    const text = source(file), start = text.indexOf(from), end = text.indexOf(to, start);
    assert.ok(start >= 0 && end > start, 'production method boundaries exist');
    return text.slice(start, end);
}
function fixture(mode) {
    const context = vm.createContext({CDocument: function () {}, CChangesRunAddItem: function () {},
        CChangesRunRemoveItem: function () {}, AscCommon: {contentchanges_Add: 1, contentchanges_Remove: 2,
            CollaborativeEditing: {Update_DocumentPositionsOnAdd() {}, Update_DocumentPositionsOnRemove() {}}}});
    vm.runInContext(source('word/Editor/DocumentOutline.js'), context);
    vm.runInContext(method('word/Editor/Document.js', 'CDocument.prototype.RecalculateByChanges =',
        'CDocument.prototype.private_RecalculateFastRunRange ='), context);
    for (const name of ['CChangesRunAddItem', 'CChangesRunRemoveItem'])
        vm.runInContext(method('word/Editor/RunChanges.js', name + '.prototype.Load =',
            name + '.prototype.IsRelated ='), context);
    const events = [];
    const document = new context.CDocument();
    const outline = new context.CDocumentOutline(document);
    Object.assign(document, {DocumentOutline: outline, RecalcId: 0,
        private_ClearSearchOnRecalculate() {}, UpdateContentIndexing() {},
        private_RecalculateFastRunRange: () => mode === 'range',
        private_RecalculateFastParagraph: () => mode === 'paragraph',
        History: {Get_RecalcData: () => ({})},
        RecalculateWithParams() { outline.Update(); },
        GetApi: () => ({sync_OnDocumentOutlineUpdateChange: index => events.push(index)})});
    outline.Use = true;
    function paragraph(id, heading = true) {
        const run = {Content: ['Heading'], RecalcInfo: {},
            m_oContentChanges: {Check: (type, position) => position},
            CollaborativeMarks: {Update_OnRemove() {}},
            private_UpdateMarksOnAdd() {}, private_UpdatePositionsOnAdd() {},
            private_UpdateCompositeInputPositionsOnAdd() {}, private_UpdateMarksOnRemove() {},
            private_UpdatePositionsOnRemove() {}, private_UpdateCompositeInputPositionsOnRemove() {},
            OnContentChange() {}, private_UpdateTrackRevisionOnChangeContent() {},
            private_UpdateDocumentOutline: () => outline.CheckParagraph(para)};
        const para = {GetId: () => id, GetText: () => run.Content.join(''),
            GetOutlineLvl: () => heading ? 0 : undefined, IsUseInDocument: () => true,
            IsNumberedNumbering: () => false};
        if (heading) outline.Elements.push({Paragraph: para, Lvl: 0});
        return {run, para};
    }
    function change(run, remove = false) {
        const item = Object.assign(new context[remove ? 'CChangesRunRemoveItem' : 'CChangesRunAddItem'](),
            {Class: run, Items: [' remote'], PosArray: [1], Color: false});
        item.Load(null);
        return item;
    }
    return {document, outline, events, paragraph, change};
}
for (const mode of ['range', 'paragraph', 'full']) {
    test(mode + ': remote insertion and deletion notify the changed heading immediately', () => {
        const f = fixture(mode), heading = f.paragraph('heading');
        f.document.RecalculateByChanges([f.change(heading.run)]);
        assert.equal(f.outline.get_Text(0), 'Heading remote');
        assert.deepEqual(f.events, [0]);
        assert.equal(Object.keys(f.outline.ParagraphsToUpdate).length, 0);
        f.document.RecalculateByChanges([f.change(heading.run, true)]);
        assert.equal(f.outline.get_Text(0), 'Heading');
        assert.deepEqual(f.events, [0, 0]);
    });
    test(mode + ': ordinary remote text does not notify unchanged headings', () => {
        const f = fixture(mode), body = f.paragraph('body', false);
        f.paragraph('heading');
        f.document.RecalculateByChanges([f.change(body.run)]);
        assert.deepEqual(f.events, []);
        assert.equal(Object.keys(f.outline.ParagraphsToUpdate).length, 0);
    });
    test(mode + ': a batch notifies each changed heading once and drains the queue', () => {
        const f = fixture(mode), first = f.paragraph('first'), second = f.paragraph('second');
        const changes = [f.change(first.run), f.change(first.run), f.change(second.run)];
        f.document.RecalculateByChanges(changes);
        assert.deepEqual(f.events, [0, 1]);
        f.document.RecalculateByChanges([]);
        assert.deepEqual(f.events, [0, 1]);
    });
}
