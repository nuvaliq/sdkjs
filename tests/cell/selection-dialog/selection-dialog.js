/* SPDX-License-Identifier: AGPL-3.0-only */
"use strict";

QUnit.config.autostart = false;
(function () {
	let api, book, view, sheet, events;
	const dialog = Asc.c_oAscSelectionDialogType;
	function state(model) {
		const selection = model.selectionRange;
		return {ranges: selection.ranges.map(r => [r.c1, r.r1, r.c2, r.r2]),
			active: [selection.activeCell.col, selection.activeCell.row], index: selection.activeCellId};
	}
	function select(model, c1, r1, c2, r2) {
		model.selectionRange.assign2(new Asc.Range(c1, r1, c2, r2));
	}
	function find(text, wholeBook) {
		const options = new Asc.asc_CFindOptions();
		options.asc_setFindWhat(text);
		options.asc_setScanForward(true);
		options.asc_setScanOnOnlySheet(wholeBook ? Asc.c_oAscSearchBy.Workbook : Asc.c_oAscSearchBy.Sheet);
		options.asc_setLookIn(Asc.c_oAscFindLookIn.Value);
		options.asc_setNeedRecalc(true);
		return api.asc_findText(options);
	}
	function enter(type) {
		api.asc_setSelectionDialogMode(type || dialog.Chart, '');
		events.length = 0;
	}
	function exit() { api.asc_setSelectionDialogMode(dialog.None); }
	function selectAll() { view.controller.executeShortcut(Asc.c_oAscSpreadsheetShortcutType.EditSelectAll); }

	AscTestShortcut.InitEditor(function () {
		api = Asc.editor;
		book = api.wbModel;
		view = api.wb;
		sheet = book.aWorksheets[0];
		sheet.sName = 'Source';
		book.createWorksheet(undefined, 'Target data');
		AscCommonExcel.WorksheetView.prototype.setSelection = selectionDialogMethods.setSelection;
		AscCommonExcel.WorkbookView.prototype.showWorksheet = selectionDialogMethods.showWorksheet;
		// Keep selection and sheet navigation real; isolate rendering and the status-bar calculation.
		AscCommonExcel.WorksheetView.prototype.draw = function () {};
		AscCommonExcel.WorksheetView.prototype._scrollToRange = function () {};
		AscCommonExcel.WorksheetView.prototype.getSelectionMathInfo = function (callback) { callback({}); };
		AscCommonExcel.WorkbookView.prototype._onScrollReinitialize = function () {};
		for (const model of book.aWorksheets) {
			const worksheet = view.getWorksheet(model.index);
			worksheet.handlers = view.wsViewHandlers;
			worksheet.objectRender.drawingDocument.TargetEnd = function () {};
		}
		events = [];
		api.asc_registerCallback('asc_onSelectionRangeChanged', value => events.push(value));
		QUnit.start();
	});

	QUnit.module('Range selection dialog', {
		beforeEach() {
			if (view.selectionDialogMode) exit();
			view.showWorksheet(0);
			view.isCellEditMode = false;
			view.isFormulaEditMode = false;
			for (const model of book.aWorksheets) {
				model.getRange2('A1:Z30').setValue('');
				model.selectionRange.clean();
			}
			for (let r = 1; r <= 4; ++r) {
				for (let c = 1; c <= 3; ++c) sheet.getRange3(r, c, r, c).setValue('1');
			}
			sheet.getRange2('C3').setValue('inside');
			sheet.getRange2('H8').setValue('outside');
			book.aWorksheets[1].getRange2('F5').setValue('target');
			select(sheet, 1, 1, 3, 4);
			select(book.aWorksheets[1], 4, 3, 6, 5);
			view.SearchEngine.Clear();
			events.length = 0;
		},
		afterEach() {
			if (view.getCellEditMode()) api.asc_closeCellEditor(true);
			if (view.selectionDialogMode) exit();
		}
	});

	QUnit.test('select all expands a fresh temporary selection without changing the backup', assert => {
		select(sheet, 2, 2, 2, 2);
		const original = state(sheet);
		enter();
		assert.strictEqual(sheet.selectionRange, null, 'empty dialog has no temporary range');
		for (const expected of [[[1, 1, 3, 4]], [[0, 0, 16383, 1048575]], [[0, 0, 16383, 1048575]]]) {
			events.length = 0;
			selectAll();
			assert.deepEqual(state(sheet).ranges, expected);
			assert.strictEqual(events.length, 1, 'one completed range event');
		}
		exit();
		assert.deepEqual(state(sheet), original, 'original selection restored');
		assert.strictEqual(sheet.copySelection, null);
	});

	QUnit.test('find selects an outside result and preserves an inside result range', assert => {
		const original = state(sheet);
		enter();
		assert.strictEqual(find('inside'), 1);
		assert.deepEqual(state(sheet).ranges, [[1, 1, 3, 4]]);
		assert.deepEqual(state(sheet).active, [2, 2]);
		assert.deepEqual(events, ['Source!$B$2:$D$5']);
		events.length = 0;
		assert.strictEqual(find('outside'), 1);
		assert.deepEqual(state(sheet).ranges, [[7, 7, 7, 7]]);
		assert.deepEqual(events, ['Source!$H$8']);
		exit();
		assert.deepEqual(state(sheet), original);
	});

	QUnit.test('find switches sheets and restores both original selections', assert => {
		const originals = book.aWorksheets.map(state);
		enter();
		assert.strictEqual(find('target', true), 1);
		assert.strictEqual(view.wsActive, 1);
		assert.deepEqual(state(book.aWorksheets[1]).active, [5, 4]);
		assert.deepEqual(state(book.aWorksheets[1]).ranges, [[4, 3, 6, 5]]);
		assert.deepEqual(events, ["'Target data'!$E$4:$G$6"]);
		exit();
		assert.strictEqual(view.wsActive, 0);
		assert.deepEqual(book.aWorksheets.map(state), originals);
	});

	QUnit.test('find keeps the temporary range independent from the original selection', assert => {
		enter();
		sheet.selectionRange = sheet.copySelection.clone();
		select(sheet, 6, 6, 8, 8);
		find('outside');
		assert.deepEqual(state(sheet).ranges, [[6, 6, 8, 8]]);
		assert.deepEqual(state(sheet).active, [7, 7]);
		assert.notStrictEqual(sheet.selectionRange.activeCell, sheet.copySelection.activeCell);
		find('inside');
		assert.deepEqual(state(sheet).ranges, [[2, 2, 2, 2]]);
		assert.deepEqual(sheet.copySelection.ranges.map(r => [r.c1, r.r1, r.c2, r.r2]), [[1, 1, 3, 4]]);
	});

	QUnit.test('find selects the last area even when the active area was the first', assert => {
		enter();
		sheet.selectionRange = sheet.copySelection.clone();
		sheet.selectionRange.ranges.push(new Asc.Range(6, 6, 8, 8));
		find('outside');
		assert.deepEqual(state(sheet).active, [7, 7]);
		assert.strictEqual(state(sheet).index, 1);
		assert.strictEqual(state(sheet).ranges.length, 2);
	});

	QUnit.test('a missing result leaves an empty temporary selection untouched', assert => {
		enter();
		assert.strictEqual(find('not-present'), 0);
		assert.strictEqual(sheet.selectionRange, null);
		api.asc_SelectSearchElement(999);
		assert.strictEqual(sheet.selectionRange, null);
		assert.deepEqual(events, []);
	});

	QUnit.test('selection can be cleared and selected again in repeated dialog sessions', assert => {
		const original = state(sheet);
		for (let i = 0; i < 2; ++i) {
			enter(dialog.PrintTitles);
			find('outside');
			api.asc_cleanSelectRange();
			assert.strictEqual(sheet.selectionRange, null);
			selectAll();
			assert.ok(sheet.selectionRange);
			exit();
			assert.deepEqual(state(sheet), original);
		}
	});

	QUnit.test('ordinary search does not send a range-dialog notification', assert => {
		assert.strictEqual(find('outside'), 1);
		assert.deepEqual(state(sheet).active, [7, 7]);
		assert.deepEqual(events, []);
	});

	QUnit.test('invalid or missing sheet ranges keep the dialog selection empty', assert => {
		const original = state(sheet);
		for (const address of ['', 'not-a-range', 'Missing!A1']) {
			api.asc_setSelectionDialogMode(dialog.Chart, address);
			assert.strictEqual(sheet.selectionRange, null, address);
			exit();
			assert.deepEqual(state(sheet), original);
		}
		const target = book.aWorksheets[1];
		target.setHidden(true);
		api.asc_setSelectionDialogMode(dialog.Chart, "'Target data'!F5");
		assert.strictEqual(sheet.selectionRange, null, 'hidden range does not acquire a temporary selection');
		assert.ok(target.getHidden());
		exit();
		target.setHidden(false);
	});

	QUnit.test('search retains normal merged-cell expansion', assert => {
		sheet.getRange2('J10:K11').merge();
		sheet.getRange2('J10').setValue('merged');
		enter();
		assert.strictEqual(find('merged'), 1);
		assert.deepEqual(state(sheet).ranges, [[9, 9, 10, 10]]);
		assert.deepEqual(state(sheet).active, [9, 9]);
		assert.deepEqual(events, ['Source!$J$10:$K$11']);
	});

	QUnit.test('forward and backward search continue from the chosen result', assert => {
		sheet.getRange2('E10').setValue('inside');
		const options = new Asc.asc_CFindOptions();
		options.asc_setFindWhat('inside');
		options.asc_setLookIn(Asc.c_oAscFindLookIn.Value);
		options.asc_setScanOnOnlySheet(Asc.c_oAscSearchBy.Sheet);
		options.asc_setScanForward(true);
		enter();
		assert.strictEqual(api.asc_findText(options), 2);
		assert.deepEqual(state(sheet).active, [2, 2]);
		assert.strictEqual(api.asc_findText(options), 2);
		assert.deepEqual(state(sheet).active, [4, 9]);
		options.asc_setScanForward(false);
		assert.strictEqual(api.asc_findText(options), 2);
		assert.deepEqual(state(sheet).active, [2, 2]);
	});

	QUnit.test('selection commands do not add document history or change cell values', assert => {
		enter();
		const historyLength = AscCommon.History.Points.length;
		const before = [sheet.getRange2('C3').getValue(), sheet.getRange2('H8').getValue()];
		find('outside');
		selectAll();
		assert.strictEqual(AscCommon.History.Points.length, historyLength);
		assert.deepEqual([sheet.getRange2('C3').getValue(), sheet.getRange2('H8').getValue()], before);
	});

	QUnit.test('search preserves the existing range format for sheet names with an apostrophe', assert => {
		const target = book.aWorksheets[1];
		const previous = target.sName;
		target.sName = "O'Brien";
		try {
			enter();
			find('target', true);
			assert.deepEqual(events, ["O'Brien!$E$4:$G$6"]);
		} finally {
			exit();
			target.sName = previous;
		}
	});

	QUnit.test('read-only search still chooses a temporary range without editing data', assert => {
		const previousMode = api.isViewMode;
		api.isViewMode = true;
		try {
			enter();
			assert.strictEqual(find('outside'), 1);
			assert.deepEqual(state(sheet).active, [7, 7]);
			assert.strictEqual(sheet.getRange2('H8').getValue(), 'outside');
		} finally {
			exit();
			api.isViewMode = previousMode;
		}
	});

	QUnit.test('protected sheet search preserves its existing navigation behavior', assert => {
		const previous = sheet.sheetProtection;
		const protection = new Asc.CSheetProtection(sheet);
		protection.setSheet(true);
		sheet.sheetProtection = protection;
		try {
			enter();
			assert.strictEqual(find('outside'), 1);
			assert.deepEqual(state(sheet).active, [7, 7]);
			assert.strictEqual(sheet.getRange2('H8').getValue(), 'outside');
			assert.ok(sheet.getSheetProtection());
		} finally {
			exit();
			sheet.sheetProtection = previous;
		}
	});

	QUnit.test('find inserts and replaces a reference in the live formula editor', assert => {
		select(sheet, 0, 0, 0, 0);
		const options = new AscCommonExcel.CEditorEnterOptions();
		Object.assign(options, {newText: '', quickInput: true, focus: true});
		view._onEditCell(options);
		view.cellEditor._addChars('=1+');
		assert.strictEqual(view.isFormulaEditMode, true);
		assert.strictEqual(view.cellEditor.lastRangePos, null);
		assert.strictEqual(find('outside'), 1);
		assert.strictEqual(AscCommonExcel.getFragmentsText(view.cellEditor.options.fragments), '=1+H8');
		assert.strictEqual(view.isFormulaEditMode, true);
		assert.strictEqual(find('inside'), 1);
		assert.strictEqual(AscCommonExcel.getFragmentsText(view.cellEditor.options.fragments), '=1+C3');
		assert.strictEqual(view.getCellEditMode(), true, 'search does not commit the edit');
	});

	QUnit.test('find leaves an ineligible formula insertion position unchanged', assert => {
		select(sheet, 0, 0, 0, 0);
		const options = new AscCommonExcel.CEditorEnterOptions();
		Object.assign(options, {newText: '', quickInput: true, focus: true});
		view._onEditCell(options);
		view.cellEditor._addChars('="abc"');
		view.cellEditor.cursorPos = 4;
		events.length = 0;
		assert.strictEqual(find('outside'), 1, 'match count is independent from navigation');
		assert.strictEqual(AscCommonExcel.getFragmentsText(view.cellEditor.options.fragments), '="abc"');
		assert.strictEqual(view.cellEditor.cursorPos, 4);
		assert.strictEqual(view.getCellEditMode(), true);
		assert.strictEqual(sheet.getRange2('A1').getValue(), '', 'formula is not committed');
		assert.strictEqual(view.SearchEngine.CurId, -1);
		assert.deepEqual(events, []);
	});

	for (const text of ['outside', 'target']) {
		QUnit.test('native find refuses an ineligible formula position for ' + text, assert => {
			select(sheet, 0, 0, 0, 0);
			const options = new AscCommonExcel.CEditorEnterOptions();
			Object.assign(options, {newText: '', quickInput: true, focus: true});
			view._onEditCell(options);
			view.cellEditor._addChars('="abc"');
			view.cellEditor.cursorPos = 4;
			events.length = 0;
			const native = window.NATIVE_EDITOR_ENJINE;
			window.NATIVE_EDITOR_ENJINE = true;
			try {
				assert.strictEqual(find(text, true), null, 'no coordinates without navigation');
				assert.strictEqual(view.SearchEngine.Count, 1, 'matching cell still exists');
				assert.strictEqual(view.SearchEngine.CurId, -1);
				assert.strictEqual(view.wsActive, 0, 'active sheet unchanged');
				assert.strictEqual(sheet.selectionRange, null, 'no temporary selection created');
				assert.strictEqual(AscCommonExcel.getFragmentsText(view.cellEditor.options.fragments), '="abc"');
				assert.strictEqual(view.cellEditor.cursorPos, 4);
				assert.strictEqual(view.getCellEditMode(), true);
				assert.deepEqual(events, []);
			} finally {
				window.NATIVE_EDITOR_ENJINE = native;
			}
		});
	}

	QUnit.test('select all uses the real table boundaries', assert => {
		const tableSheet = book.createWorksheet(undefined, 'Table case');
		const worksheet = view.getWorksheet(tableSheet.index);
		worksheet.handlers = view.wsViewHandlers;
		worksheet.objectRender.drawingDocument.TargetEnd = function () {};
		view.showWorksheet(tableSheet.index);
		for (let r = 1; r <= 5; ++r) {
			for (let c = 1; c <= 3; ++c) tableSheet.getRange3(r, c, r, c).setValue('1');
		}
		tableSheet.autoFilters.addAutoFilter('TableStyleLight9', new Asc.Range(1, 1, 3, 5));
		select(tableSheet, 2, 3, 2, 3);
		enter();
		for (const expected of [[[1, 2, 3, 5]], [[1, 1, 3, 5]], [[0, 0, 16383, 1048575]]]) {
			selectAll();
			assert.deepEqual(state(tableSheet).ranges, expected);
		}
		exit();
		tableSheet.getRange2('C4').setValue('table-value');
		enter(dialog.Function);
		tableSheet.selectionRange = tableSheet.copySelection.clone();
		select(tableSheet, 1, 1, 3, 5);
		view.isFormulaEditMode = true;
		view.isWizardMode = true;
		try {
			assert.strictEqual(find('table-value'), 1);
			assert.deepEqual(events, ['Table1[#All]']);
		} finally {
			view.isFormulaEditMode = false;
			view.isWizardMode = false;
		}
	});
})();
