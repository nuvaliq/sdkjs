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


$(function ()
{
	const doc = AscTest.CreatePdfDocument();
	const api = doc.GetDocumentApi();
	const editor = AscTest.Editor;
	const queue = doc.GetActionsQueue();
	const types = AscPDF.PDF_TRIGGERS_TYPES;
	let serial = 0;
	let originalDialog;
	let originalScroll;
	let originalLog;

	if (doc.Viewer.file.pages.length === 0)
		doc.AddPage(0, {W: 612, H: 792, Dpi: 72, Rotate: 0, fonts: []});
	if (doc.Viewer.file.pages.length === 1)
		doc.AddPage();

	function field(type)
	{
		const value = doc.CreateField('actionTest' + (++serial), type || AscPDF.FIELD_TYPES.text, [20, 20, 140, 50]);
		doc.AddField(value, 0);
		return value;
	}

	function link()
	{
		const value = new AscPDF.CAnnotationLink('actionLink' + (++serial), [20, 80, 140, 110], doc);
		doc.AddAnnot(value, 0);
		return value;
	}

	function actions(owner, scripts, type)
	{
		type = type === undefined ? types.MouseUp : type;
		owner.SetActions(type, scripts.map(script => ({S: AscPDF.ACTIONS_TYPES.JavaScript, JS: script})));
		return owner.GetTrigger(type);
	}

	function idle(assert)
	{
		assert.strictEqual(queue.IsInProgress(), false, 'Queue completed');
		assert.strictEqual(queue.actions.length, 0, 'Queue emptied');
		assert.strictEqual(queue.curAction, null, 'Current action cleared');
		assert.strictEqual(queue.curActionIdx, -1, 'Current index reset');
		assert.strictEqual(editor.canSave, true, 'Saving enabled');
	}

	const main = "this.linkTestState.order.push('main'); this.linkTestState.main++; this.linkTestState.target=event.target; " +
		"this.linkTestState.context=this; this.linkTestState.name=event.name; this.linkTestState.rc=event.rc;";
	const tail = "this.linkTestState.order.push('tail'); this.linkTestState.tail++;";

	QUnit.module('PDF link JavaScript actions', {
		beforeEach: function () {
			api.linkTestState = {main: 0, tail: 0, order: []};
			doc.activeForm = null;
			originalDialog = AscCommon.ShowImageFileDialog;
			originalScroll = doc.Viewer.scrollToXY;
			originalLog = console.log;
			editor.asc_setRestriction(Asc.c_oAscRestrictionType.OnlyForms);
		},
		afterEach: function () {
			AscCommon.ShowImageFileDialog = originalDialog;
			doc.Viewer.scrollToXY = originalScroll;
			console.log = originalLog;
			AscCommon.History.UndoRedoInProgress = false;
			if (queue.IsInProgress())
				queue.Stop();
			queue.Clear();
			doc.GetCalculateInfo().ids = [];
		}
	});

	QUnit.test('GoTo and link scripts complete and can run again', function (assert) {
		const owner = link();
		doc.Viewer.scrollToXY = function () {
			api.linkTestState.order.push('goto');
			return originalScroll.apply(this, arguments);
		};
		owner.SetActions(types.MouseUp, [
			{S: AscPDF.ACTIONS_TYPES.GoTo, page: 1, kind: AscPDF.GOTO_TYPES.fit, top: 0, left: 0},
			{S: AscPDF.ACTIONS_TYPES.JavaScript, JS: main},
			{S: AscPDF.ACTIONS_TYPES.JavaScript, JS: tail}
		]);
		doc.activeForm = field();
		for (let count = 1; count <= 2; count++) {
			let error;
			try { owner.AddActionsToQueue(types.MouseUp); } catch (caught) { error = caught.message; }
			assert.strictEqual(error, undefined, 'Activation has no uncaught error');
			assert.strictEqual(api.linkTestState.main, count, 'Main script executed once per activation');
			assert.strictEqual(api.linkTestState.tail, count, 'Tail script executed once per activation');
			assert.strictEqual(api.linkTestState.target, api, 'Link targets its document');
			assert.strictEqual(api.linkTestState.context, api, 'Script uses document context');
			assert.deepEqual(api.linkTestState.order, count === 1 ? ['goto', 'main', 'tail'] :
				['goto', 'main', 'tail', 'goto', 'main', 'tail'], 'Navigation precedes both scripts');
			idle(assert);
		}
	});

	QUnit.test('Single link action retains event name and return code', function (assert) {
		const owner = link();
		actions(owner, [main]);
		owner.AddActionsToQueue(types.MouseUp);
		assert.strictEqual(api.linkTestState.name, 'Mouse Up');
		assert.strictEqual(api.linkTestState.rc, true);
		assert.strictEqual(api.linkTestState.main, 1);
		idle(assert);
	});

	QUnit.test('Script error and false return code allow the following action', function (assert) {
		const errors = [];
		console.log = function (error) { errors.push(error.message); originalLog.apply(console, arguments); };
		for (const script of ["throw new Error('fixture-script-error');", 'event.rc=false;']) {
			const owner = link();
			actions(owner, [script, tail]);
			owner.AddActionsToQueue(types.MouseUp);
			idle(assert);
		}
		assert.deepEqual(errors, ['fixture-script-error'], 'Only the expected script exception was caught');
		assert.strictEqual(api.linkTestState.tail, 2);
		const owner = link();
		actions(owner, [main]);
		owner.AddActionsToQueue(types.MouseUp);
		assert.strictEqual(api.linkTestState.main, 1, 'Subsequent activation works');
	});

	QUnit.test('Default target follows the caller for both script entry points', function (assert) {
		const form = field();
		const other = field();
		const annotation = link();
		for (const method of ['Do', 'RunScript']) {
			for (const pair of [[form, form, form.GetFormApi()], [annotation, annotation, api],
				[form, other, other.GetFormApi()], [form, annotation, api], [annotation, form, form.GetFormApi()]]) {
				const trigger = actions(pair[0], [main]);
				trigger.SetCallerField(pair[1]);
				const action = trigger.GetActions()[0];
				if (method === 'Do') {
					const following = actions(field(), [tail]).GetActions();
					const oldTail = api.linkTestState.tail;
					queue.AddActions(trigger.GetActions().concat(following));
					queue.Start();
					assert.strictEqual(api.linkTestState.tail, oldTail + 1, 'Do runs the following action once');
					idle(assert);
				} else {
					const sentinel = actions(field(), [tail]).GetActions();
					queue.AddActions(sentinel);
					const oldTail = api.linkTestState.tail;
					const event = action.RunScript();
					assert.strictEqual(queue.actions[0], sentinel[0], 'RunScript leaves the pending queue intact');
					assert.strictEqual(api.linkTestState.tail, oldTail, 'RunScript does not execute a queued action');
					queue.Clear();
					assert.strictEqual(event.target, api.linkTestState.target);
					idle(assert);
				}
				assert.strictEqual(api.linkTestState.target, pair[2]);
				assert.strictEqual(api.linkTestState.context, api);
				assert.strictEqual(api.linkTestState.name, 'Mouse Up');
				assert.strictEqual(api.linkTestState.rc, true);
			}
		}
	});

	QUnit.test('Explicit events preserve their properties for fields and links', function (assert) {
		const target = field().GetFormApi();
		const form = field(), annotation = link();
		for (const pair of [[form, form.GetFormApi()], [annotation, api]]) {
			const owner = pair[0];
			const action = actions(owner, ['this.linkTestState.event=event;']).GetActions()[0];
			const event = action.RunScript({target, name: 'Keystroke', value: 'v', change: 42,
				rc: false, willCommit: true, selStart: 1, selEnd: 2});
			assert.strictEqual(event, api.linkTestState.event);
			assert.strictEqual(event.target, target);
			assert.strictEqual(event.name, 'Keystroke');
			assert.strictEqual(event.value, 'v');
			assert.strictEqual(event.change, '42');
			assert.strictEqual(event.rc, false);
			assert.strictEqual(event.willCommit, true);
			assert.strictEqual(event.selStart, 1);
			assert.strictEqual(event.selEnd, 2);
			const empty = action.RunScript({});
			const nullTarget = action.RunScript({name: 'Keystroke', target: null});
			assert.strictEqual(empty.target, undefined);
			assert.strictEqual(empty.rc, true);
			assert.strictEqual(nullTarget.target, null);
			assert.strictEqual(nullTarget.rc, true);
			for (const value of [undefined, null]) {
				const defaultEvent = action.RunScript(value);
				assert.strictEqual(defaultEvent.target, pair[1]);
				assert.strictEqual(defaultEvent.rc, true);
			}
		}
		idle(assert);
	});

	QUnit.test('Inactive focus skips its script and continues with a mouse action', function (assert) {
		const focus = actions(field(), [main], types.OnFocus);
		const next = actions(field(), [tail]);
		queue.AddActions(focus.GetActions().concat(next.GetActions()));
		queue.Start();
		assert.strictEqual(api.linkTestState.main, 0);
		assert.strictEqual(api.linkTestState.tail, 1);
		idle(assert);
	});

	QUnit.test('Editing mode and undo prevent link activation', function (assert) {
		const owner = link();
		actions(owner, [main]);
		editor.asc_setRestriction(Asc.c_oAscRestrictionType.None);
		assert.strictEqual(editor.canEdit(), true);
		owner.onMouseUp(0, 0, {button: 0, Button: 0});
		assert.strictEqual(api.linkTestState.main, 0);
		editor.asc_setRestriction(Asc.c_oAscRestrictionType.OnlyForms);
		AscCommon.History.UndoRedoInProgress = true;
		owner.AddActionsToQueue(types.MouseUp);
		assert.strictEqual(api.linkTestState.main, 0);
		idle(assert);
		AscCommon.History.UndoRedoInProgress = false;
		owner.AddActionsToQueue(types.MouseUp);
		assert.strictEqual(api.linkTestState.main, 1);
		idle(assert);
	});

	QUnit.test('Image import waits for cancellation before running its tail', function (assert) {
		const button = field(AscPDF.FIELD_TYPES.button);
		button.SetLayout(AscPDF.Api.Types.position.iconOnly);
		let cancel;
		AscCommon.ShowImageFileDialog = function (id, user, unused, shard, wopi, session, callback) {
			cancel = callback;
		};
		actions(button, ['event.target.buttonImportIcon();', tail]);
		button.AddActionsToQueue(types.MouseUp);
		assert.strictEqual(queue.IsInProgress(), true);
		assert.strictEqual(editor.canSave, false);
		assert.strictEqual(api.linkTestState.tail, 0);
		cancel({canceled: true}, []);
		assert.strictEqual(api.linkTestState.tail, 1);
		idle(assert);
	});

	QUnit.test('Image import completes through AddImage without a premature tail', async function (assert) {
		const button = field(AscPDF.FIELD_TYPES.button);
		button.SetLayout(AscPDF.Api.Types.position.iconOnly);
		AscCommon.ShowImageFileDialog = function () {};
		actions(button, ['event.target.buttonImportIcon();', tail]);
		button.AddActionsToQueue(types.MouseUp);
		assert.strictEqual(queue.IsInProgress(), true);
		assert.strictEqual(editor.canSave, false);
		assert.strictEqual(api.linkTestState.tail, 0);
		const image = new Image();
		image.src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAJ+VGNkAAAAASUVORK5CYII=';
		await image.decode();
		button.AddImage({Image: image, src: image.src});
		assert.strictEqual(api.linkTestState.tail, 1);
		idle(assert);
	});

	QUnit.test('Calculate uses the original field target', function (assert) {
		const left = field(), right = field(), sum = field();
		left.GetFormApi().value = '2';
		right.GetFormApi().value = '3';
		sum.GetFormApi().value = '0';
		sum.SetAction(types.Calculate, 'event.value = Number(this.getField(' +
			JSON.stringify(left.GetFullName()) + ').value) + Number(this.getField(' +
			JSON.stringify(right.GetFullName()) + ').value);');
		doc.DoCalculateFields(left);
		doc.CommitFields();
		assert.strictEqual(sum.GetFormApi().value, 5);
		assert.strictEqual(sum.GetValue(), '5');
	});

	QUnit.test('Format changes the displayed value while preserving the field value', function (assert) {
		const owner = field();
		owner.GetFormApi().value = '12';
		owner.SetAction(types.Format, "event.value='fmt:'+event.value;");
		owner.Commit();
		assert.strictEqual(owner.GetFormatValue(), 'fmt:12');
		assert.strictEqual(owner.GetValue(), '12');
	});
});
