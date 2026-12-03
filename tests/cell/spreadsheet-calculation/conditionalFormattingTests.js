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

$(function () {

	Asc.spreadsheet_api.prototype._init = function () {
		this._loadModules();
	};
	Asc.spreadsheet_api.prototype._loadFonts = function (fonts, callback) {
		callback();
	};
	Asc.spreadsheet_api.prototype.onEndLoadFile = function (fonts, callback) {
		openDocument();
	};
	AscCommonExcel.WorkbookView.prototype._calcMaxDigitWidth = function () {
	};
	AscCommonExcel.WorkbookView.prototype._init = function () {
	};
	AscCommonExcel.WorkbookView.prototype._isLockedUserProtectedRange = function (callback) {
		callback(true);
	};
	AscCommonExcel.WorkbookView.prototype._onWSSelectionChanged = function () {
	};
	AscCommonExcel.WorkbookView.prototype.showWorksheet = function () {
	};
	AscCommonExcel.WorkbookView.prototype.recalculateDrawingObjects = function () {
	};
	AscCommonExcel.WorkbookView.prototype.restoreFocus = function () {
	};
	AscCommonExcel.WorksheetView.prototype._init = function () {
	};
	AscCommonExcel.WorksheetView.prototype.updateRanges = function () {
	};
	AscCommonExcel.WorksheetView.prototype._autoFitColumnsWidth = function () {
	};
	AscCommonExcel.WorksheetView.prototype.cleanSelection = function () {
	};
	AscCommonExcel.WorksheetView.prototype._drawSelection = function () {
	};
	AscCommonExcel.WorksheetView.prototype._scrollToRange = function () {
	};
	AscCommonExcel.WorksheetView.prototype.draw = function () {
	};
	AscCommonExcel.WorksheetView.prototype._prepareDrawingObjects = function () {
	};
	AscCommonExcel.WorksheetView.prototype._initCellsArea = function () {
	};
	AscCommonExcel.WorksheetView.prototype.getZoom = function () {
	};
	AscCommonExcel.WorksheetView.prototype._prepareCellTextMetricsCache = function () {
	};
	AscCommonExcel.WorksheetView.prototype._getCellCache = function (col, row) {
		let _cell = null;
		this.model.getRange3(row, col, row, col)._foreachNoEmpty(function(cell, row, col) {
			if (cell && !cell.isEmptyTextString()) {
				_cell = {cellType: cell.getType()}
			}
		}, null, true);
		return _cell;
	};

	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = function () {
	};
	AscCommonExcel.WorksheetView.prototype._isLockedCells = function (range, subType, callback) {
		callback(true);
		return true;
	};
	AscCommonExcel.WorksheetView.prototype._isLockedAll = function (callback) {
		callback(true);
	};
	AscCommonExcel.WorksheetView.prototype._isLockedFrozenPane = function (callback) {
		callback(true);
	};
	AscCommonExcel.WorksheetView.prototype._updateVisibleColsCount = function () {
	};
	AscCommonExcel.WorksheetView.prototype._calcActiveCellOffset = function () {
	};

	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = function () {
	};
	Asc.ReadDefTableStyles = function(){};

	function openDocument(){
		AscCommon.g_oTableId.init();
		api._onEndLoadSdk();
		api.isOpenOOXInBrowser = false;
		api.OpenDocumentFromBin(null, AscCommon.getEmpty());
	}

	var api = new Asc.spreadsheet_api({
		'id-view': 'editor_sdk'
	});
	api.FontLoader = {
		LoadDocumentFonts: function() {}
	};
	window["Asc"]["editor"] = api;
	AscCommon.g_oTableId.init();
	api._onEndLoadSdk();
	api.isOpenOOXInBrowser = false;
	api.OpenDocumentFromBin(null, AscCommon.getEmpty());
	api.initCollaborativeEditing({});
	api.wb = new AscCommonExcel.WorkbookView(api.wbModel, api.controller, api.handlers, api.HtmlElement,
		api.topLineEditorElement, api, api.collaborativeEditing, api.fontRenderingMode);
	var wb = api.wbModel;
	wb.handlers.add("getSelectionState", function () {
		return null;
	});
	wb.handlers.add("getLockDefNameManagerStatus", function () {
		return true;
	});
	wb.handlers.add("asc_onConfirmAction", function (test1, callback) {
		callback(true);
	});
	api.wb.cellCommentator = new AscCommonExcel.CCellCommentator({
		model: api.wbModel.aWorksheets[0],
		collaborativeEditing: null,
		draw: function() {
		},
		handlers: {
			trigger: function() {
				return false;
			}
		}
	});

	AscCommonExcel.CCellCommentator.prototype.isLockedComment = function (oComment, callbackFunc) {
		callbackFunc(true);
	};
	AscCommonExcel.CCellCommentator.prototype.drawCommentCells = function () {
	};
	AscCommonExcel.CCellCommentator.prototype.ascCvtRatio = function () {
	};

	var wsView = api.wb.getWorksheet(0);
	wsView.handlers = api.handlers;
	wsView.objectRender = new AscFormat.DrawingObjects();
	var ws = api.wbModel.aWorksheets[0];

	var getRange = function (c1, r1, c2, r2) {
		return new window["Asc"].Range(c1, r1, c2, r2);
	};
	const clearData = function (c1, r1, c2, r2) {
		ws.autoFilters.deleteAutoFilter(getRange(0,0,0,0));
		ws.removeRows(r1, r2, false);
		ws.removeCols(c1, c2);
	};

	function checkUndoRedo(fBefore, fAfter, desc) {
		fAfter("after_" + desc);
		AscCommon.History.Undo();
		fBefore("undo_" + desc);
		AscCommon.History.Redo();
		fAfter("redo_" + desc);
		AscCommon.History.Undo();
	}

	let getRgbColor = function(clr){
		var color = (typeof(clr) == 'object') ? clr.color : clr;

		color=color.replace(/#/,'');
		if(color.length==3) color=color.replace(/(.)/g,'$1$1');
		color=parseInt(color,16);
		var c = new Asc.asc_CColor();
		c.put_type( (typeof(clr) == 'object' && clr.effectId !== undefined)? Asc.c_oAscColor.COLOR_TYPE_SCHEME : Asc.c_oAscColor.COLOR_TYPE_SRGB);
		c.put_r(color>>16);
		c.put_g((color&0xff00)>>8);
		c.put_b(color&0xff);
		c.put_a(0xff);
		if (clr.effectId !== undefined)
			c.put_value(clr.effectId);
		return c;
	};

	function compareAscColorAndRgbColor (ascColor, rgbColor) {
		if ((ascColor && !rgbColor) || (!ascColor && rgbColor)) {
			return false;
		}
		return ascColor.get_r() === rgbColor.getR() && ascColor.get_g() === rgbColor.getG() && ascColor.get_b() === rgbColor.getB();
	};

	QUnit.test('Conditional formatting: test apply to', function (assert) {

		let tableOptions = new AscCommonExcel.AddFormatTableOptions();
		tableOptions.range = "A1:B3";
		api.asc_addAutoFilter("TableStyleMedium2", tableOptions);

		let cf = new AscCommonExcel.CConditionalFormattingRule();
		cf.asc_setType(Asc.c_oAscCFType.cellIs);
		cf.asc_setLocation("A5");

		api.asc_setCF([cf]);

		wsView.setSelection(new Asc.Range(0, 4, 0, 4));
		let modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);
		let cfLocation;
		if (modelCf) {
			modelCf = modelCf[0] && modelCf[0][0];
			cfLocation = modelCf.asc_getLocation();
		}

		let ref = cfLocation && cfLocation[1];
		assert.strictEqual(ref, "=$A$5", "compare location conditional formatting in cell");


		cf = new AscCommonExcel.CConditionalFormattingRule();
		cf.asc_setType(Asc.c_oAscCFType.cellIs);
		cf.asc_setLocation("=Table1[Column1]");

		api.asc_setCF([cf]);

		wsView.setSelection(new Asc.Range(0, 1, 0, 1));
		modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);

		if (modelCf) {
			modelCf = modelCf[0] && modelCf[0][0];
			cfLocation = modelCf.asc_getLocation();
		}

		ref = cfLocation && cfLocation[1];
		assert.strictEqual(ref, "=$A$2:$A$4", "compare location conditional formatting in table");


		clearData(0, 6, 0, 6);
	});


	QUnit.test("Test: \"simple tests\"", function (assert) {
		let testData = [
			["100"]
		];

		let range = ws.getRange4(0, 0);
		range.fillData(testData);


		let newRule = new AscCommonExcel.CConditionalFormattingRule();
		newRule.asc_setType(Asc.c_oAscCFType.cellIs);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("9C0006");
		let fillColor = getRgbColor("FFC7CE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		newRule.asc_setDxf(xfs);
		newRule.asc_setOperator(AscCommonExcel.ECfOperator.Operator_greaterThan);
		newRule.asc_setValue1("99");
		newRule.asc_setLocation("$A$1");

		api.asc_setCF([newRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, AscCommon.gc_nMaxCol0, AscCommon.gc_nMaxRow0)]));

		wsView.setSelection(new Asc.Range(0, 0, 0, 0));
		let modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);

		let cfLocation;
		if (modelCf) {
			modelCf = modelCf[0] && modelCf[0][0];
			cfLocation = modelCf.asc_getLocation();
		}

		let ref = cfLocation && cfLocation[1];
		assert.strictEqual(ref, "=$A$1", "compare location conditional formatting");


		let compiledStyle = ws.getCompiledStyle(0, 0);
		let rgbColor = compiledStyle.fill.bg();
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor), true, "compare fill color _1");


		//Clearing data of sheet
		clearData(0, 0, 1, 8);
	});

	QUnit.test('Conditional formatting: contains text tests', function (assert) {
		// Preparing test data
		let testData = [
			["This is sample text"],
			["Text with sample word"],
			["No matching here"],
			["SAMPLE in uppercase"]
		];

		let range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Test 1: Check simple text condition
		let textRule = new AscCommonExcel.CConditionalFormattingRule();
		textRule.asc_setType(Asc.c_oAscCFType.containsText);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("2F75B5");
		let fillColor = getRgbColor("BDD7EE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		textRule.asc_setDxf(xfs);
		textRule.asc_setContainsText("sample");
		textRule.asc_setLocation("$A$1:$A$4");

		api.asc_setCF([textRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 3)]));

		// Check that the rule was applied
		wsView.setSelection(new Asc.Range(0, 0, 0, 0));
		let modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);
		assert.ok(modelCf && modelCf[0] && modelCf[0][0], "CF rule exists");

		// Check that the style was applied to cells with 'sample'
		let compiledStyle1 = ws.getCompiledStyle(0, 0);
		let compiledStyle2 = ws.getCompiledStyle(1, 0);
		let compiledStyle3 = ws.getCompiledStyle(2, 0);
		let compiledStyle4 = ws.getCompiledStyle(3, 0);

		let rgbColor1 = compiledStyle1.fill.bg();
		let rgbColor2 = compiledStyle2.fill.bg();
		let rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		let rgbColor4 = compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), true, "Cell A1 matches 'sample' condition");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 matches 'sample' condition");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't match 'sample' condition");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 matches 'sample' condition (case insensitive)");

		// Test 2: Check cell reference in condition
		clearData(0, 0, 0, 4);

		// New test data
		testData = [
			["apple"], // A1: search word
			["This is an apple text"], // A2: contains the word
			["Orange juice"], // A3: doesn't contain the word
			["Pineapple is good"] // A4: contains the word as part of another word
		];

		range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Create rule with cell reference
		let cellRefRule = new AscCommonExcel.CConditionalFormattingRule();
		cellRefRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("006400");
		fillColor = getRgbColor("C6EFCE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		cellRefRule.asc_setDxf(xfs);
		cellRefRule.asc_setContainsText("=A1"); // Cell reference, not text
		cellRefRule.asc_setLocation("$A$2:$A$4");

		api.asc_setCF([cellRefRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 3)]));

		// Check that the rule was applied
		wsView.setSelection(new Asc.Range(0, 1, 0, 1));
		modelCf = api.asc_getCF(Asc.c_oAscSelectionForCFType.selection, 0);
		assert.ok(modelCf && modelCf[0] && modelCf[0][0], "CF rule with cell reference exists");

		// Check that the style was applied to cells with 'apple'
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);

		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 matches value from A1");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), true, "Cell A3 doesn't match value from A1");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 matches value from A1 (as part of word)");

		// Test 3: Check begins with / ends with
		clearData(0, 0, 0, 5);

		// New test data for begins/ends with
		testData = [
			["Spreadsheet testing"],
			["Testing Spreadsheet"],
			["Microsoft Spreadsheet"],
			["spreadsheet lowercase"]
		];

		range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Rule "Begins with Spreadsheet"
		let beginsWithRule = new AscCommonExcel.CConditionalFormattingRule();
		beginsWithRule.asc_setType(Asc.c_oAscCFType.beginsWith);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		fillColor = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		beginsWithRule.asc_setDxf(xfs);
		beginsWithRule.asc_setContainsText("Spreadsheet");
		beginsWithRule.asc_setLocation("$A$1:$A$4");

		api.asc_setCF([beginsWithRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 3)]));

		// Check cell styles
		compiledStyle1 = ws.getCompiledStyle(0, 0);
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);

		rgbColor1 = compiledStyle1 && compiledStyle1.fill.bg();
		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), true, "Cell A1 begins with 'Spreadsheet'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), false, "Cell A2 doesn't begin with 'Spreadsheet'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't begin with 'Spreadsheet'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 begins with 'spreadsheet' (case insensitive)");

		// Clean up data after tests
		clearData(0, 0, 0, 5);
	});

	QUnit.test('Conditional formatting: not contains text tests', function (assert) {
		// Preparing test data
		let testData = [
			["Report 2023"],
			["Sales data"],
			["Error in data"],
			["Missing values"]
		];

		let range = ws.getRange4(0, 0, 3, 0);
		range.fillData(testData);

		// Rule "Does not contain Error"
		let notContainsRule = new AscCommonExcel.CConditionalFormattingRule();
		notContainsRule.asc_setType(Asc.c_oAscCFType.notContainsText);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("3F3F76");
		let fillColor = getRgbColor("B4C6E7");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		notContainsRule.asc_setDxf(xfs);
		notContainsRule.asc_setContainsText("Error");
		notContainsRule.asc_setLocation("$A$1:$A$4");

		api.asc_setCF([notContainsRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 3)]));

		// Check cell styles
		let compiledStyle1 = ws.getCompiledStyle(0, 0);
		let compiledStyle2 = ws.getCompiledStyle(1, 0);
		let compiledStyle3 = ws.getCompiledStyle(2, 0);
		let compiledStyle4 = ws.getCompiledStyle(3, 0);

		let rgbColor1 = compiledStyle1 && compiledStyle1.fill.bg();
		let rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		let rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		let rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor1), true, "Cell A1 doesn't contain 'Error'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 doesn't contain 'Error'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 contains 'Error'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 doesn't contain 'Error'");

		// Clean up data after tests
		clearData(0, 0, 5, 5);
	});

	QUnit.test('Conditional formatting: asc_setContainsText with formula and text', function (assert) {
		// Preparing test data
		let testData = [
			["Product"], // A1: header
			["CPU Intel"], // A2
			["Graphics card AMD"], // A3
			["Intel Motherboard"], // A4
			["AMD Processor"] // A5
		];

		let range = ws.getRange4(0, 0, 4, 0);
		range.fillData(testData);

		// Additional value for formula reference
		let referenceData = [
			["Intel"] // B1: value for reference
		];
		ws.getRange4(0, 1).fillData(referenceData);

		// Test 1: Using plain text
		let textRule = new AscCommonExcel.CConditionalFormattingRule();
		textRule.asc_setType(Asc.c_oAscCFType.containsText);
		let xfs = new Asc.asc_CellXfs();
		let fontColor = getRgbColor("2F75B5");
		let fillColor = getRgbColor("BDD7EE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		textRule.asc_setDxf(xfs);
		textRule.asc_setContainsText("Intel"); // Plain text
		textRule.asc_setLocation("$A$2:$A$5");

		api.asc_setCF([textRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 4)]));

		// Check that styles are applied correctly for text search
		let compiledStyle2 = ws.getCompiledStyle(1, 0);
		let compiledStyle3 = ws.getCompiledStyle(2, 0);
		let compiledStyle4 = ws.getCompiledStyle(3, 0);
		let compiledStyle5 = ws.getCompiledStyle(4, 0);

		let rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		let rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		let rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();
		let rgbColor5 = compiledStyle5 && compiledStyle5.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 contains 'Intel' text");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't contain 'Intel' text");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 contains 'Intel' text");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor5), false, "Cell A5 doesn't contain 'Intel' text");


		// Test 2: Using cell reference formula
		let formulaRule = new AscCommonExcel.CConditionalFormattingRule();
		formulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("006400");
		fillColor = getRgbColor("C6EFCE");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		formulaRule.asc_setDxf(xfs);
		formulaRule.asc_setContainsText("=B1"); // Formula reference
		formulaRule.asc_setLocation("$A$2:$A$5");

		api.asc_setCF([formulaRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 4)]));

		// Check that styles are applied correctly for formula reference
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);
		compiledStyle5 = ws.getCompiledStyle(4, 0);

		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();
		rgbColor5 = compiledStyle5 && compiledStyle5.fill.bg();

		//TODO!
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), true, "Cell A2 contains value from B1 (Intel)");
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), false, "Cell A3 doesn't contain value from B1");
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), true, "Cell A4 contains value from B1 (Intel)");
		// assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor5), false, "Cell A5 doesn't contain value from B1");

		// Test 3: Using more complex formula
		// Change reference data
		referenceData = [
			["AMD"] // B1: changed value
		];
		ws.getRange4(0, 1).fillData(referenceData);

		let complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		fillColor = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("=UPPER(B1)"); // Formula with function
		complexFormulaRule.asc_setLocation("$A$2:$A$5");

		api.asc_setCF([complexFormulaRule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 1, 0, 4)]));

		// Check that styles are applied correctly for complex formula
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);
		compiledStyle5 = ws.getCompiledStyle(4, 0);

		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();
		rgbColor5 = compiledStyle5 && compiledStyle5.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor2), false, "Cell A2 doesn't contain 'AMD'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor3), true, "Cell A3 contains 'AMD'");
		//TODO!
		//assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor4), false, "Cell A4 doesn't contain 'AMD'");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor, rgbColor5), true, "Cell A5 contains 'AMD'");

		clearData(0, 0, 5, 5);

		// Test 4
		testData = [
			["test"],//A1
			["test"],//A2
			["test"],//A3
			["test"],//A4
			["test"]//A5
		];

		range = ws.getRange4(0, 0, 4, 0);
		range.fillData(testData);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor1 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor1);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("=test");
		complexFormulaRule.asc_setLocation("$A$1");

		api.asc_setCF([complexFormulaRule]);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor2 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor2);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("=\"test\"");
		complexFormulaRule.asc_setLocation("$A$2");

		api.asc_setCF([complexFormulaRule]);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor3 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor3);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("test");
		complexFormulaRule.asc_setLocation("$A$3");

		api.asc_setCF([complexFormulaRule]);

		complexFormulaRule = new AscCommonExcel.CConditionalFormattingRule();
		complexFormulaRule.asc_setType(Asc.c_oAscCFType.containsText);
		xfs = new Asc.asc_CellXfs();
		fontColor = getRgbColor("9C5700");
		let fillColor4 = getRgbColor("FFEB9C");
		xfs.asc_setFontColor(fontColor);
		xfs.asc_setFillColor(fillColor4);
		complexFormulaRule.asc_setDxf(xfs);
		complexFormulaRule.asc_setContainsText("\"test\"");
		complexFormulaRule.asc_setLocation("$A$4");

		api.asc_setCF([complexFormulaRule]);

		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange([new Asc.Range(0, 0, 0, 4)]));

		// Check that styles are applied correctly for complex formula
		let compiledStyle1 = ws.getCompiledStyle(0, 0);
		compiledStyle2 = ws.getCompiledStyle(1, 0);
		compiledStyle3 = ws.getCompiledStyle(2, 0);
		compiledStyle4 = ws.getCompiledStyle(3, 0);

		let rgbColor1 = compiledStyle1 && compiledStyle1.fill.bg();
		rgbColor2 = compiledStyle2 && compiledStyle2.fill.bg();
		rgbColor3 = compiledStyle3 && compiledStyle3.fill.bg();
		rgbColor4 = compiledStyle4 && compiledStyle4.fill.bg();

		assert.strictEqual(compareAscColorAndRgbColor(fillColor1, rgbColor1), false, "formula + text without quotes");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor2, rgbColor2), true, "formula + text with quotes");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor3, rgbColor3), true, "text without quote");
		assert.strictEqual(compareAscColorAndRgbColor(fillColor4, rgbColor4), false, "text with quotes");

		// Clean up data after tests
		clearData(0, 0, 5, 5);
	});

	QUnit.test("Deleting and restoring a formula rule updates its dependencies", function (assert) {
		const history = AscCommon.History;
		const cell = ws.getRange4(1, 1);
		const source = ws.getRange4(0, 0);
		const fillColor = getRgbColor("FFC7CE");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(fillColor);

		cell.setValue("1");
		source.setValue("70");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2:$B$6");
		rule.asc_setValue1("=$A$1>50");
		rule.asc_setDxf(dxf);
		api.asc_setCF([rule]);
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange(rule.ranges));

		const isHighlighted = () => compareAscColorAndRgbColor(fillColor, ws.getCompiledStyle(1, 1)?.fill?.bg());
		assert.true(isHighlighted(), "The formula applies the fill");
		const formula = rule.aRuleElements[0].getFormula(ws);
		assert.true(formula.parent?.ws === ws, "The formula invalidates the owning worksheet");
		assert.true(formula.isInDependencies, "The formula is registered");

		history.Create_NewPoint();
		ws.deleteCFRule(rule.id, true);
		assert.false(formula.isInDependencies, "Deleting the rule unregisters the formula");
		assert.false(isHighlighted(), "Deleting the rule clears the fill");

		history.Undo();
		assert.true(isHighlighted(), "Undo restores the fill");
		assert.true(rule.aRuleElements[0].getFormula(ws) === formula, "Undo keeps the parsed formula");
		assert.true(formula.isInDependencies, "Undo restores the dependency");

		const copy = new AscCommonExcel.Worksheet(wb, 1);
		copy.copyFrom(ws, "Copy");
		assert.true(copy.getCFRuleById(rule.id) !== rule, "The copy owns a separate rule");
		copy.deleteCFRule(rule.id);
		assert.true(formula.isInDependencies, "Deleting the copy does not unregister the original formula");

		source.setValue("30");
		assert.false(isHighlighted(), "Changing A1 recalculates the restored rule in B2");

		ws.deleteCFRule(rule.id);
		clearData(0, 0, 0, 6);
	});

	QUnit.test("Deleting a resized formula rule removes its original subscription", function (assert) {
		ws.getRange4(0, 0).setValue("70");
		ws.getRange4(1, 1).setValue("1");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=A1>50");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(getRgbColor("FFC7CE"));
		rule.asc_setDxf(dxf);
		ws.addCFRule(rule);
		ws.getCompiledStyle(1, 1);

		const formula = rule.aRuleElements[0].getFormula(ws);
		const graph = wb.dependencyFormulas;
		const hasSubscription = () => Object.values(graph.sheetListeners[ws.getId()]?.cellMap || {})
			.some(entry => entry.listeners[formula.getListenerId()] === formula);
		assert.true(hasSubscription(), "A1 has the original single-cell listener");

		rule.setLocation([new Asc.Range(1, 1, 1, 5)], ws, false);
		ws.deleteCFRule(rule.id);
		assert.false(hasSubscription(), "Deleting the resized rule removes the original listener");
		clearData(0, 0, 0, 6);
	});

	QUnit.test("Copying a rule keeps the reference to a renamed worksheet", function (assert) {
		const source = wb.createWorksheet(wb.getWorksheetCount(), "Reference");
		source.getRange4(0, 0).setValue("70");
		ws.getRange4(1, 1).setValue("1");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=Reference!$A$1>50");
		const dxf = new Asc.asc_CellXfs();
		const fillColor = getRgbColor("FFC7CE");
		dxf.asc_setFillColor(fillColor);
		rule.asc_setDxf(dxf);
		ws.addCFRule(rule);
		assert.true(compareAscColorAndRgbColor(fillColor, ws.getCompiledStyle(1, 1)?.fill?.bg()));

		source.setName("Renamed");
		wb.copyWorksheet(ws.getIndex(), null, "Copy");
		const copy = wb.getWorksheet(wb.getWorksheetCount() - 1);
		const copiedRule = copy.getCFRuleById(rule.id);
		assert.strictEqual(copiedRule.aRuleElements[0].Text, "Renamed!$A$1>50");
		copy.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange(copiedRule.ranges));
		assert.true(compareAscColorAndRgbColor(fillColor, copy.getCompiledStyle(1, 1)?.fill?.bg()));
		const formula = copiedRule.aRuleElements[0].getFormula(copy);
		assert.true(formula.isInDependencies, "The copied formula is registered");

		const history = AscCommon.History;
		history.Create_NewPoint();
		wb.removeWorksheet(copy.getIndex());
		assert.false(formula.isInDependencies, "Removing the copy unregisters its formula");
		history.Undo();
		assert.true(formula.isInDependencies, "Undo restores the copied formula subscription");
		history.Redo();
		assert.false(formula.isInDependencies, "Redo unregisters the copied formula");

		ws.deleteCFRule(rule.id);
		wb.removeWorksheet(source.getIndex());
		clearData(0, 0, 0, 6);
	});

	QUnit.test("Redoing row insertion updates a formula rule reference", function (assert) {
		ws.getRange4(1, 0).setValue("70");
		ws.getRange4(1, 1).setValue("1");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2:$B$6");
		rule.asc_setValue1("=$A$2>50");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(getRgbColor("FFC7CE"));
		rule.asc_setDxf(dxf);
		ws.addCFRule(rule);
		ws.getCompiledStyle(1, 1);
		const formula = rule.aRuleElements[0].getFormula(ws);

		const history = AscCommon.History;
		history.Create_NewPoint();
		history.StartTransaction();
		ws.insertRowsBefore(1, 1);
		history.EndTransaction();
		assert.strictEqual(formula.getFormula(), "$A$3>50", "Insertion shifts the formula");
		history.Undo();
		assert.strictEqual(formula.getFormula(), "$A$2>50", "Undo shifts the formula back");
		history.Redo();
		assert.strictEqual(ws.getRange4(2, 0).getValue(), "70", "Redo inserts the row again");
		assert.strictEqual(formula.getFormula(), "$A$3>50", "Redo shifts the formula again");

		ws.deleteCFRule(rule.id);
		clearData(0, 0, 0, 6);
	});

	QUnit.test("Replacing a formula rule updates its dependencies in history", function (assert) {
		ws.getRange4(0, 0).setValue("70");
		ws.getRange4(0, 2).setValue("30");
		ws.getRange4(1, 1).setValue("1");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=$A$1>50");
		const fillColor = getRgbColor("FFC7CE");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(fillColor);
		rule.asc_setDxf(dxf);
		ws.addCFRule(rule);

		const isHighlighted = () => compareAscColorAndRgbColor(fillColor, ws.getCompiledStyle(1, 1)?.fill?.bg());
		assert.true(isHighlighted());
		const original = rule.aRuleElements[0].getFormula(ws);
		const edited = rule.clone();
		edited.asc_setValue1("=$C$1>50");

		const history = AscCommon.History;
		history.Create_NewPoint();
		ws.changeCFRule(rule, edited, true);
		assert.false(isHighlighted(), "The edited formula changes the fill");
		const replacement = rule.aRuleElements[0].getFormula(ws);
		assert.false(original.isInDependencies, "The old formula is unregistered");
		assert.true(replacement.isInDependencies, "The new formula is registered");

		history.Undo();
		assert.true(isHighlighted(), "Undo restores the original fill");
		assert.true(original.isInDependencies, "Undo restores the original formula subscription");
		assert.false(replacement.isInDependencies, "Undo unregisters the replacement");
		history.Redo();
		assert.false(isHighlighted(), "Redo restores the edited fill");
		assert.false(original.isInDependencies, "Redo unregisters the original formula");

		ws.deleteCFRule(rule.id);
		clearData(0, 2, 0, 6);
	});

	QUnit.test("Collaborative undo turns a rule deletion into a serializable addition", function (assert) {
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2:$B$6");
		rule.asc_setValue1("=$A$1>50");
		ws.addCFRule(rule);

		const history = AscCommon.History;
		history.Create_NewPoint();
		ws.deleteCFRule(rule.id, true);
		const deletion = history.Points[history.Index].Items.find(item => item.Type === AscCH.historyitem_Worksheet_CFRuleDelete);
		const reverse = history.Item_ToSerializable(deletion).CreateReverseChange();
		assert.ok(reverse, "A synchronized deletion has a reverse operation");
		if (reverse) {
			assert.strictEqual(reverse.nActionType, AscCH.historyitem_Worksheet_CFRuleAdd);
			assert.strictEqual(reverse.oData.id, rule.id);
			const restoredRule = reverse.oData.getProperty(reverse.oData.Properties.to);
			assert.notStrictEqual(restoredRule, rule, "Restoration has its own rule snapshot");
			assert.strictEqual(restoredRule.aRuleElements[0].Text, "$A$1>50");
			const worksheetHistory = AscCommonExcel.g_oUndoRedoWorksheet;
			assert.true(worksheetHistory.CommuteRelated(reverse, {
				oClass: worksheetHistory,
				nActionType: AscCH.historyitem_Worksheet_RemoveCell,
			}), "A cell value change does not invalidate restoration");
			assert.false(worksheetHistory.CommuteRelated(reverse, {
				oClass: worksheetHistory,
				nActionType: AscCH.historyitem_Worksheet_AddRows,
			}), "Restoration does not apply stale references after a structural edit");
			reverse.Redo();
			assert.strictEqual(ws.getCFRuleById(rule.id), restoredRule);
			ws.deleteCFRule(rule.id);
		}
	});

	QUnit.test("Collaborative undo does not restore a rule changed by another user after deletion", function (assert) {
		const history = AscCommon.History;
		const worksheetHistory = AscCommonExcel.g_oUndoRedoWorksheet;
		const ruleHistory = AscCommonExcel.g_oUndoRedoCF;
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2:$B$6");
		rule.asc_setValue1("=$A$1>50");
		rule.priority = 2;
		ws.addCFRule(rule);

		history.Create_NewPoint();
		ws.deleteCFRule(rule.id, true);
		const deletion = history.Points[history.Index].Items.find(item => item.Type === AscCH.historyitem_Worksheet_CFRuleDelete);
		const sheetId = ws.getId();
		const edited = rule.clone();
		edited.asc_setValue1("=$C$1>50");
		const range = new AscCommonExcel.UndoRedoData_BBox(new Asc.Range(3, 1, 3, 5));
		const scenarios = [
			[ruleHistory, AscCH.historyitem_CFRule_SetRuleElements, sheetId, rule.id, edited.aRuleElements,
				false, "A concurrent formula edit blocks restoration"],
			[ruleHistory, AscCH.historyitem_CFRule_SetRanges, sheetId, rule.id, [range],
				false, "A concurrent range edit blocks restoration"],
			[worksheetHistory, AscCH.historyitem_Worksheet_CFRuleDelete, sheetId, rule.id, null,
				false, "A concurrent deletion blocks restoration"],
			[ruleHistory, AscCH.historyitem_CFRule_SetRuleElements, sheetId, edited.id, edited.aRuleElements,
				true, "A change to another rule does not block restoration"],
			[ruleHistory, AscCH.historyitem_CFRule_SetPriority, sheetId, edited.id, rule.priority,
				false, "A later rule that takes the deleted rule's priority blocks restoration"],
			[ruleHistory, AscCH.historyitem_CFRule_SetRanges, sheetId + "-copy", rule.id, [range],
				true, "A change to the same rule ID on a different sheet does not block restoration"],
			[worksheetHistory, AscCH.historyitem_Worksheet_CFRuleAdd, sheetId + "-copy", edited.id, edited,
				true, "An addition on a different sheet does not block restoration"],
		];
		for (const [changeClass, type, editSheetId, editRuleId, value, canRestore, message] of scenarios) {
			const collaborativeHistory = new AscCommon.CCollaborativeHistory(api.collaborativeEditing);
			collaborativeHistory.AddOwnChanges([history.Item_ToSerializable(deletion)], null);
			const data = new AscCommonExcel.UndoRedoData_CF(editRuleId, null, value);
			const change = new AscCommonExcel.UndoRedoItemSerializable(changeClass, type, editSheetId, null, data);
			change.Redo();
			collaborativeHistory.AddChange(change);

			const reverse = collaborativeHistory.GetReverseOwnChanges();
			assert.strictEqual(reverse.length, canRestore ? 1 : 0, message);
		}
	});

	QUnit.test("Collaborative undo sends the current formula of a formatting threshold", function (assert) {
		ws.getRange4(0, 0).setValue("70");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.dataBar);
		rule.asc_setLocation("$B$2:$B$6");
		const bar = new AscCommonExcel.CDataBar();
		const threshold = new AscCommonExcel.CConditionalFormatValueObject();
		threshold.asc_setType(AscCommonExcel.ECfvoType.Formula);
		threshold.asc_setVal("=$A$1");
		bar.aCFVOs.push(threshold);
		rule.asc_setColorScaleOrDataBarOrIconSetRule(bar);
		ws.addCFRule(rule);
		assert.strictEqual(rule.getMin([], ws), 70);
		ws.insertRowsBefore(0, 1);
		assert.strictEqual(threshold.formula.getFormula(ws).getFormulaRaw(), "$A$2");

		const history = AscCommon.History;
		history.Create_NewPoint();
		ws.deleteCFRule(rule.id, true);
		const deletion = history.Points[history.Index].Items.find(item => item.Type === AscCH.historyitem_Worksheet_CFRuleDelete);
		const reverse = history.Item_ToSerializable(deletion).CreateReverseChange();
		const writer = new AscCommon.CMemory();
		reverse.Serialize(writer, api.collaborativeEditing);
		const received = new AscCommonExcel.UndoRedoItemSerializable();
		received.Deserialize(new AscCommon.FT_Stream2(writer.GetData(), writer.GetCurPosition()));
		assert.strictEqual(received.oData.to.aRuleElements[0].aCFVOs[0].Val, "$A$2");
		assert.strictEqual(received.oData.to.getMin([], ws), 70);
		received.oData.to.removeFormulaDependencies();
		clearData(0, 0, 0, 7);
	});

	QUnit.test("Editing a shifted data bar threshold uses its current formula", function (assert) {
		ws.getRange4(0, 0).setValue("70");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.dataBar);
		rule.asc_setLocation("$B$2:$B$6");
		const bar = new AscCommonExcel.CDataBar();
		const threshold = new AscCommonExcel.CConditionalFormatValueObject();
		threshold.asc_setType(AscCommonExcel.ECfvoType.Formula);
		threshold.asc_setVal("=$A$1");
		bar.aCFVOs.push(threshold);
		rule.asc_setColorScaleOrDataBarOrIconSetRule(bar);
		ws.addCFRule(rule);

		ws.insertRowsBefore(0, 1);
		const shiftedFormula = threshold.formula;
		assert.strictEqual(threshold.getValueText(), "$A$2");

		threshold.asc_setVal("=$A$2");
		assert.strictEqual(threshold.formula, shiftedFormula, "Setting the current value preserves the parsed formula");
		ws.insertRowsBefore(0, 1);
		assert.strictEqual(threshold.getValueText(), "$A$3", "The threshold follows the next insertion");

		ws.getRange4(0, 0).setValue("30");
		threshold.asc_setVal("=$A$1");
		assert.strictEqual(rule.getMin([], ws), 30);
		ws.insertRowsBefore(0, 1);
		ws.getRange4(0, 0).setValue("50");
		threshold.asc_setVal("=$A$1");
		assert.strictEqual(threshold.getValueText(), "$A$1", "The original reference can be entered again");
		assert.strictEqual(rule.getMin([], ws), 50);

		ws.deleteCFRule(rule.id);
		clearData(0, 2, 0, 9);
	});

	for (const type of ["Number", "Percent"]) {
		QUnit.test(type + " thresholds follow row shifts before calculation and after undo", function (assert) {
			const rule = new AscCommonExcel.CConditionalFormattingRule();
			rule.asc_setType(Asc.c_oAscCFType.dataBar);
			rule.asc_setLocation("$B$3:$B$6");
			const bar = new AscCommonExcel.CDataBar();
			const threshold = new AscCommonExcel.CConditionalFormatValueObject();
			threshold.asc_setType(AscCommonExcel.ECfvoType[type]);
			threshold.asc_setVal("=$A$2");
			bar.aCFVOs.push(threshold);
			rule.asc_setColorScaleOrDataBarOrIconSetRule(bar);
			ws.addCFRule(rule);

			ws.insertRowsBefore(0, 1);
			assert.strictEqual(threshold.getValueText(), "$A$3", "An uncalculated threshold follows the inserted row");
			threshold.asc_setVal("=$A$3");
			rule.getMin([0, 100], ws);

			ws.removeRows(0, 0);
			assert.strictEqual(threshold.getValueText(), "$A$2", "Deleting the row shifts the reference");
			AscCommon.History.Undo();
			const restored = rule.aRuleElements[0].aCFVOs[0];
			assert.strictEqual(restored.getValueText(), "$A$3", "Undo restores the reference");
			ws.insertRowsBefore(0, 1);
			assert.strictEqual(restored.getValueText(), "$A$4", "The restored reference follows the next insertion");

			ws.deleteCFRule(rule.id);
		});
	}

	QUnit.test("Copying a sheet registers formatting formulas before the copy is shown", function (assert) {
		const reference = wb.createWorksheet(wb.getWorksheetCount(), "Reference");
		reference.getRange4(0, 0).setValue("70");
		ws.getRange4(1, 1).setValue("90");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.cellIs);
		rule.asc_setOperator(AscCommonExcel.ECfOperator.Operator_greaterThan);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=Reference!$A$1");
		const fill = getRgbColor("FFC7CE");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(fill);
		rule.asc_setDxf(dxf);
		ws.addCFRule(rule);
		assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(1, 1)?.fill?.bg()), "The source rule applies");

		const index = wb.getWorksheetCount();
		const event = new AscCommonExcel.UndoRedoData_SheetAdd(index, "Copy", ws.getId(), "copied-sheet", []);
		AscCommonExcel.g_oUndoRedoWorkbook.Redo(AscCH.historyitem_Workbook_SheetAdd, event, null);
		const copy = wb.getWorksheet(index);
		reference.setName("Renamed");
		const copiedRule = copy.getCFRuleById(rule.id);
		assert.strictEqual(copiedRule.aRuleElements[0].getFormula(copy).getFormulaRaw(), "Renamed!$A$1");
		copy.setDirtyConditionalFormatting();
		assert.true(compareAscColorAndRgbColor(fill, copy.getCompiledStyle(1, 1)?.fill?.bg()), "The copied rule applies");

		wb.removeWorksheet(copy.getIndex());
		ws.deleteCFRule(rule.id);
		wb.removeWorksheet(reference.getIndex());
		clearData(0, 1, 0, 1);
	});

	QUnit.test("A formatting formula can resolve a worksheet added later", function (assert) {
		ws.getRange4(1, 1).setValue("90");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.cellIs);
		rule.asc_setOperator(AscCommonExcel.ECfOperator.Operator_greaterThan);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=Later!$A$1");
		const fill = getRgbColor("FFC7CE");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(fill);
		rule.asc_setDxf(dxf);
		ws.addCFRule(rule);

		const index = wb.getWorksheetCount();
		wb.copyWorksheet(ws.getIndex(), index, "Imported", undefined, true, undefined, ws);
		const copy = wb.getWorksheet(index);
		const reference = wb.createWorksheet(wb.getWorksheetCount(), "Later");
		reference.getRange4(0, 0).setValue("70");
		assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(1, 1)?.fill?.bg()), "The reference resolves");
		copy.setDirtyConditionalFormatting();
		assert.true(compareAscColorAndRgbColor(fill, copy.getCompiledStyle(1, 1)?.fill?.bg()), "The copied reference resolves");

		wb.removeWorksheet(copy.getIndex());
		ws.deleteCFRule(rule.id);
		wb.removeWorksheet(reference.getIndex());
		clearData(1, 1, 1, 1);
	});

	QUnit.test("Collaborative undo preserves the priority of a rule added after deletion", function (assert) {
		const history = AscCommon.History;
		ws.getRange4(0, 0).setValue("70");
		ws.getRange4(1, 1).setValue("1");
		function addRule(id, color) {
			const rule = new AscCommonExcel.CConditionalFormattingRule();
			rule.id = id;
			rule.asc_setType(Asc.c_oAscCFType.expression);
			rule.asc_setLocation("$B$2");
			rule.asc_setValue1("=$A$1>50");
			const dxf = new Asc.asc_CellXfs();
			dxf.asc_setFillColor(color);
			rule.asc_setDxf(dxf);
			api.asc_setCF([rule]);
			return rule;
		}

		const deleted = addRule("owner-a_1", getRgbColor("FF0000"));
		history.Create_NewPoint();
		ws.deleteCFRule(deleted.id, true);
		const deletion = history.Points[history.Index].Items.find(item => item.Type === AscCH.historyitem_Worksheet_CFRuleDelete);
		const collaborativeHistory = new AscCommon.CCollaborativeHistory(api.collaborativeEditing);
		collaborativeHistory.AddOwnChanges([history.Item_ToSerializable(deletion)], null);
		const green = getRgbColor("00FF00");
		const added = addRule("owner-b_1", green);
		const addition = history.Points[history.Index].Items.find(item => item.Type === AscCH.historyitem_Worksheet_CFRuleAdd);
		const wire = wb._SerializeHistoryItem(new AscCommon.CMemory(), history.Item_ToSerializable(addition));
		collaborativeHistory.AddChange(wb._DeserializeUndoRedoElems([wire])[0]);
		assert.true(compareAscColorAndRgbColor(green, ws.getCompiledStyle(1, 1)?.fill?.bg()), "The new rule applies");

		for (const change of collaborativeHistory.GetReverseOwnChanges()) {
			change.Redo();
		}
		assert.notOk(ws.getCFRuleById(deleted.id), "Undo skips restoration when the rule order has changed");
		assert.strictEqual(added.priority, 1, "The new rule keeps its priority");
		assert.true(compareAscColorAndRgbColor(green, ws.getCompiledStyle(1, 1)?.fill?.bg()), "The new rule still applies");

		ws.deleteCFRule(deleted.id);
		ws.deleteCFRule(added.id);
		clearData(0, 1, 0, 1);
	});

	QUnit.test("Restored formatting formulas follow row insertion in the same history batch", function (assert) {
		const history = AscCommon.History;
		ws.getRange4(0, 0).setValue("70");
		ws.getRange4(1, 1).setValue("1");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=$A$1>50");
		const color = getRgbColor("FF0000");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(color);
		rule.asc_setDxf(dxf);
		ws.addCFRule(rule);
		assert.true(compareAscColorAndRgbColor(color, ws.getCompiledStyle(1, 1)?.fill?.bg()), "The rule applies in B2");

		const thresholdRule = new AscCommonExcel.CConditionalFormattingRule();
		thresholdRule.asc_setType(Asc.c_oAscCFType.dataBar);
		thresholdRule.asc_setLocation("$C$2");
		const bar = new AscCommonExcel.CDataBar();
		const threshold = new AscCommonExcel.CConditionalFormatValueObject();
		threshold.asc_setType(AscCommonExcel.ECfvoType.Formula);
		threshold.asc_setVal("=$A$1");
		bar.aCFVOs.push(threshold);
		thresholdRule.asc_setColorScaleOrDataBarOrIconSetRule(bar);
		ws.addCFRule(thresholdRule);
		assert.strictEqual(thresholdRule.getMin([], ws), 70);

		history.Create_NewPoint();
		ws.deleteCFRule(rule.id, true);
		ws.deleteCFRule(thresholdRule.id, true);
		const restore = history.Points[history.Index].Items
			.filter(item => item.Type === AscCH.historyitem_Worksheet_CFRuleDelete)
			.map(item => history.Item_ToSerializable(item).CreateReverseChange());
		const addRows = new AscCommonExcel.UndoRedoItemSerializable(AscCommonExcel.g_oUndoRedoWorksheet,
			AscCH.historyitem_Worksheet_AddRows, ws.getId(), new Asc.Range(0, 0, 0, 0),
			new AscCommonExcel.UndoRedoData_FromToRowCol(true, 0, 0));
		const wire = [...restore, addRows].map(item => wb._SerializeHistoryItem(new AscCommon.CMemory(), item));
		history.Clear();
		wb.snapshot = wb._getSnapshot();
		wb.DeserializeHistory(wire);

		const restored = ws.getCFRuleById(rule.id);
		assert.strictEqual(restored.ranges[0].getName(), "B3", "The range shifts to B3");
		assert.strictEqual(restored.aRuleElements[0].getFormula(ws).getFormulaRaw(), "$A$2>50", "The formula follows A2");
		assert.true(compareAscColorAndRgbColor(color, ws.getCompiledStyle(2, 1)?.fill?.bg()), "The rule applies in B3");
		assert.strictEqual(ws.getCFRuleById(thresholdRule.id).getMin([], ws), 70, "The data bar threshold follows A2");

		const reloaded = new AscCommonExcel.Workbook(new AscCommonExcel.asc_CHandlersList(), api, false);
		const file = new AscCommonExcel.BinaryFileWriter(wb).Write();
		new AscCommonExcel.BinaryFileReader().Read(file, reloaded);
		const reloadedRules = Object.values(reloaded.getWorksheet(0).getConditionalFormattingRules());
		const expression = reloadedRules.find(item => item.type === Asc.c_oAscCFType.expression);
		const dataBar = reloadedRules.find(item => item.type === Asc.c_oAscCFType.dataBar);
		assert.strictEqual(expression.aRuleElements[0].Text, "$A$2>50", "The saved formula follows A2");
		assert.strictEqual(dataBar.aRuleElements[0].aCFVOs[0].Val, "$A$2", "The saved threshold follows A2");

		const json = new window.AscJsonConverter.WriterToJSON();
		const thresholdValue = ws.getCFRuleById(thresholdRule.id).aRuleElements[0].aCFVOs[0];
		assert.strictEqual(json.SerFormulaCF(restored.aRuleElements[0]).formula, "$A$2>50", "The exported formula follows A2");
		assert.strictEqual(json.SerCondFmtValObj(thresholdValue).val, "$A$2", "The exported threshold follows A2");

		ws.deleteCFRule(rule.id);
		ws.deleteCFRule(thresholdRule.id);
		clearData(0, 2, 0, 2);
	});

	QUnit.test("Public API modifies a formula after inserting a row", function (assert) {
		const Api = AscBuilder.Cell.Api;
		const sheet = Api.GetActiveSheet();
		sheet.GetRange("A1").SetValue(70);
		sheet.GetRange("B2").SetValue(90);
		const condition = sheet.GetRange("B2").GetFormatConditions().Add("xlCellValue", "xlGreater", "=$A$1");
		condition.SetFillColor(Api.CreateColorFromRGB(255,199,206));
		sheet.GetRows(1).Insert("down");
		sheet.GetRange("A1").SetValue(100);
		condition.Modify("xlCellValue", "xlGreater", "$A$1");
		const rule = condition.rule;
		const fill = getRgbColor("FFC7CE");
		assert.strictEqual(rule.aRuleElements[0].getFormula(ws).getFormulaRaw(), "$A$1", "The rule uses the new reference");
		assert.false(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(2, 1)?.fill?.bg()), "B3 is not formatted after threshold becomes 100");
		ws.deleteCFRule(rule.id);
		clearData(0, 1, 0, 3);
	});

	QUnit.test("Editing only a rule's color keeps its reference through a second row insert", function (assert) {
		const Api = AscBuilder.Cell.Api;
		const sheet = Api.GetActiveSheet();
		sheet.GetRange("A1").SetValue(70);
		sheet.GetRange("B2").SetValue(90);
		const condition = sheet.GetRange("B2").GetFormatConditions().Add("xlCellValue", "xlGreater", "=$A$1");
		condition.SetFillColor(Api.CreateColorFromRGB(255,199,206));
		ws.setDirtyConditionalFormatting();
		ws.getCompiledStyle(1, 1);
		sheet.GetRows(1).Insert("down");
		condition.SetFillColor(Api.CreateColorFromRGB(0,255,0));
		sheet.GetRows(1).Insert("down");
		sheet.GetRange("A2").SetValue(100);
		const rule = condition.rule;
		assert.strictEqual(rule.aRuleElements[0].getFormula(ws).getFormulaRaw(), "$A$3", "The formula still follows the shifted reference");
		assert.true(compareAscColorAndRgbColor(getRgbColor("00FF00"), ws.getCompiledStyle(3, 1)?.fill?.bg()), "B4 uses the edited fill");
		ws.deleteCFRule(rule.id);
		clearData(0, 1, 0, 4);
	});

	QUnit.test("Edited rule follows row insertion after fast undo in the same history batch", function (assert) {
		const history = AscCommon.History;
		ws.getRange4(0, 0).setValue("70");
		ws.getRange4(1, 1).setValue("1");
		ws.getRange4(0, 2).setValue("90");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.expression);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=$A$1>50");
		const dxf = new Asc.asc_CellXfs();
		const color = getRgbColor("FF0000");
		dxf.asc_setFillColor(color);
		rule.asc_setDxf(dxf);
		api.asc_setCF([rule]);
		assert.true(compareAscColorAndRgbColor(color, ws.getCompiledStyle(1, 1)?.fill?.bg()), "The rule applies in B2");
		history.Create_NewPoint();
		ws.deleteCFRule(rule.id, true);
		const deletion = history.Points[history.Index].Items.find(item => item.Type === AscCH.historyitem_Worksheet_CFRuleDelete);
		const reverse = history.Item_ToSerializable(deletion).CreateReverseChange();
		assert.ok(reverse, "Fast undo creates a restoration");
		if (!reverse) {
			return;
		}
		const addRows = new AscCommonExcel.UndoRedoItemSerializable(AscCommonExcel.g_oUndoRedoWorksheet,
			AscCH.historyitem_Worksheet_AddRows, ws.getId(), new Asc.Range(0, 0, 0, 0),
			new AscCommonExcel.UndoRedoData_FromToRowCol(true, 0, 0));
		history.Clear();
		wb.snapshot = wb._getSnapshot();
		const replacement = rule.clone();
		replacement.asc_setValue1("=$C$1>50");
		const edit = new AscCommonExcel.UndoRedoItemSerializable(AscCommonExcel.g_oUndoRedoCF,
			AscCH.historyitem_CFRule_SetRuleElements, ws.getId(), rule.getUnionRange(),
			new AscCommonExcel.UndoRedoData_CF(rule.id, null, replacement.aRuleElements));
		const wire = [reverse, edit, addRows].map(item => wb._SerializeHistoryItem(new AscCommon.CMemory(), item));
		wb.DeserializeHistory(wire);
		const restored = ws.getCFRuleById(rule.id);
		assert.strictEqual(restored.ranges[0].getName(), "B3", "Applies-to range shifts to B3");
		const f = restored.aRuleElements[0].getFormula(ws).getFormulaRaw();
		assert.strictEqual(f, "$C$2>50", "The edited formula shifts with the source cell");
		assert.true(compareAscColorAndRgbColor(color, ws.getCompiledStyle(2, 1)?.fill?.bg()), "The rule still applies to B3");
		ws.deleteCFRule(rule.id);
		clearData(0, 2, 0, 3);
	});


	QUnit.test("Undo restores a removed rule with its original reference", function (assert) {
		const history = AscCommon.History;
		const fill = getRgbColor("FFC7CE");
		const scenarios = [
			["A3", 2, 0, 1, 0, () => ws.removeRows(1, 1, false)],
			["C2", 1, 2, 1, 0, () => ws.removeCols(1, 1)],
			["B3", 2, 1, 0, 1, () => ws.getRange4(1, 1).deleteCellsShiftUp()],
			["C2", 1, 2, 1, 0, () => ws.getRange4(1, 1).deleteCellsShiftLeft()],
		];
		for (const [reference, row, col, otherRow, otherCol, remove] of scenarios) {
			ws.getRange4(row, col).setValue("70");
			ws.getRange4(otherRow, otherCol).setValue("100");
			ws.getRange4(1, 1).setValue("90");
			const rule = new AscCommonExcel.CConditionalFormattingRule();
			rule.asc_setType(Asc.c_oAscCFType.cellIs);
			rule.asc_setOperator(AscCommonExcel.ECfOperator.Operator_greaterThan);
			rule.asc_setLocation("$B$2");
			const address = "$" + reference[0] + "$" + reference[1];
			rule.asc_setValue1("=" + address);
			const dxf = new Asc.asc_CellXfs();
			dxf.asc_setFillColor(fill);
			rule.asc_setDxf(dxf);
			ws.addCFRule(rule);
			assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(1, 1)?.fill?.bg()), "The rule applies");

			history.Create_NewPoint();
			history.StartTransaction();
			remove();
			history.EndTransaction();
			assert.notOk(ws.getCFRuleById(rule.id), "Removing the range deletes the rule");
			history.Undo();
			const restored = ws.getCFRuleById(rule.id);
			assert.strictEqual(restored?.aRuleElements[0].getFormula(ws).getFormulaRaw(), address, "Undo restores the reference");
			assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(1, 1)?.fill?.bg()), "Undo restores the fill");
			history.Redo();
			assert.notOk(ws.getCFRuleById(rule.id), "Redo removes the rule again");

			clearData(0, 2, 0, 3);
		}
	});

	QUnit.test("Undo type changes and immediately insert row", function (assert) {
		const history = AscCommon.History;
		ws.getRange4(0, 0).setValue("70");
		ws.getRange4(1, 1).setValue("90");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.cellIs);
		rule.asc_setOperator(AscCommonExcel.ECfOperator.Operator_greaterThan);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=$A$1");
		const fill = getRgbColor("FFC7CE");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(fill);
		rule.asc_setDxf(dxf);
		api.asc_setCF([rule]);
		ws.setDirtyConditionalFormatting();
		assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(1, 1)?.fill?.bg()));
		const edit = rule.clone();
		edit.id = rule.id;
		edit.asc_setType(Asc.c_oAscCFType.containsErrors);
		api.asc_setCF([edit]);
		assert.strictEqual(rule.type, Asc.c_oAscCFType.containsErrors);
		history.Undo();
		assert.strictEqual(rule.type, Asc.c_oAscCFType.cellIs);
		ws.insertRowsBefore(0, 1);
		ws.getRange4(0, 0).setValue("100");
		assert.strictEqual(rule.aRuleElements[0].getFormula(ws).getFormulaRaw(), "$A$2");
		assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(2, 1)?.fill?.bg()));
		ws.deleteCFRule(rule.id);
		clearData(0, 1, 0, 3);
	});

	QUnit.test("Undo replacing a text condition formula with a literal then shift before paint", function (assert) {
		const history = AscCommon.History;
		ws.getRange4(0, 0).setValue("pass");
		ws.getRange4(1, 1).setValue("pass");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.containsText);
		rule.asc_setLocation("$B$2");
		rule.asc_setContainsText("=$A$1");
		const fill = getRgbColor("FFC7CE");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(fill);
		rule.asc_setDxf(dxf);
		api.asc_setCF([rule]);
		ws.setDirtyConditionalFormatting();
		assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(1, 1)?.fill?.bg()), "original formula condition applies");
		const edit = rule.clone();
		edit.id = rule.id;
		edit.asc_setContainsText("different");
		api.asc_setCF([edit]);
		assert.strictEqual(rule.text, "different");
		history.Undo();
		assert.strictEqual(rule.text, null);
		ws.insertRowsBefore(0, 1);
		ws.getRange4(0, 0).setValue("different");
		assert.true(rule.aRuleElements[0].getFormula(ws).getFormulaRaw().includes("$A$2"), "restored formula follows the moved threshold");
		assert.true(compareAscColorAndRgbColor(fill, ws.getCompiledStyle(2, 1)?.fill?.bg()), "restored formula condition still applies");
		ws.deleteCFRule(rule.id);
		clearData(0, 2, 0, 3);
	});

	QUnit.test("Undo and redo keep subscriptions when switching between a formula and a data bar", function (assert) {
		const history = AscCommon.History;
		ws.getRange4(0, 0).setValue("70");
		ws.getRange4(0,2).setValue("40");
		ws.getRange4(1, 1).setValue("90");
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.cellIs);
		rule.asc_setOperator(AscCommonExcel.ECfOperator.Operator_greaterThan);
		rule.asc_setLocation("$B$2");
		rule.asc_setValue1("=$A$1");
		const fill = getRgbColor("FFC7CE");
		const dxf = new Asc.asc_CellXfs();
		dxf.asc_setFillColor(fill);
		rule.asc_setDxf(dxf);
		api.asc_setCF([rule]);
		const edit = rule.clone();
		edit.id = rule.id;
		edit.asc_setType(Asc.c_oAscCFType.dataBar);
		const bar = new AscCommonExcel.CDataBar();
		const threshold = new AscCommonExcel.CConditionalFormatValueObject();
		threshold.asc_setType(AscCommonExcel.ECfvoType.Formula);
		threshold.asc_setVal("=$C$1");
		bar.aCFVOs.push(threshold);
		edit.asc_setColorScaleOrDataBarOrIconSetRule(bar);
		api.asc_setCF([edit]);
		assert.strictEqual(rule.type, Asc.c_oAscCFType.dataBar);
		history.Undo();
		assert.strictEqual(rule.type, Asc.c_oAscCFType.cellIs);
		assert.true(rule.getFormulaParsers().some(f => f.isInDependencies && f.getFormulaRaw() === "$A$1"));
		history.Redo();
		assert.strictEqual(rule.type, Asc.c_oAscCFType.dataBar);
		assert.true(rule.getFormulaParsers().some(f => f.isInDependencies && f.getFormulaRaw() === "$C$1"));
		ws.insertRowsBefore(0, 1);
		ws.getRange4(0,2).setValue("80");
		assert.strictEqual(rule.getMin([],ws),40);
		ws.deleteCFRule(rule.id);
		clearData(0, 2, 0, 3);
	});

	QUnit.test("Undo partial range deletion restores original threshold reference", function (assert) {
		const Api = AscBuilder.Cell.Api;
		const sheet = Api.GetActiveSheet();
		sheet.GetRange("A2").SetValue(70);
		sheet.GetRange("B2").SetValue(90);
		sheet.GetRange("B3").SetValue(95);
		const condition = sheet.GetRange("B2:B3").GetFormatConditions().Add("xlCellValue", "xlGreater", "=$A$2");
		condition.SetFillColor(Api.CreateColorFromRGB(255,199,206));
		const rule = condition.rule;
		sheet.GetRows(2).Delete("up");
		assert.ok(ws.getCFRuleById(rule.id), "Partially covered rule remains after deletion");
		const afterDeletion = rule.aRuleElements[0].getFormula(ws).getFormulaRaw();
		AscCommon.History.Undo();
		assert.strictEqual(rule.aRuleElements[0].getFormula(ws).getFormulaRaw(), "$A$2");
		ws.setDirtyConditionalFormatting();
		assert.true(compareAscColorAndRgbColor(getRgbColor("FFC7CE"), ws.getCompiledStyle(1, 1)?.fill?.bg()));
		AscCommon.History.Redo();
		assert.strictEqual(rule.aRuleElements[0].getFormula(ws).getFormulaRaw(), afterDeletion);
		AscCommon.History.Undo();
		assert.strictEqual(rule.aRuleElements[0].getFormula(ws).getFormulaRaw(), "$A$2");
		ws.deleteCFRule(rule.id);
		clearData(0, 2, 0, 3);
	});

	QUnit.module("Conditional formatting");

	QUnit.module("Formula parse failure", function () {
		function readWorkbook(source) {
			const workbook = new AscCommonExcel.Workbook(new AscCommonExcel.asc_CHandlersList(), api, false);
			const file = source ? new AscCommonExcel.BinaryFileWriter(source).Write(true) : AscCommon.getEmpty();
			new AscCommonExcel.BinaryFileReader().Read(file, workbook);
			return workbook;
		}

		function getCell(sheet, row, col) {
			const cell = new AscCommonExcel.Cell(sheet);
			cell.loadContent(row, col);
			return cell;
		}

		function putFormula(sheet, row, col, text, recalculate, cachedValue) {
			sheet.getRange4(row, col).setValue(String(cachedValue));
			sheet._getCell(row, col, function (cell) {
				const parent = new AscCommonExcel.CCellWithFormula(sheet, row, col);
				const formula = new AscCommonExcel.parserFormula(text, parent, sheet);
				formula.ca = recalculate;
				cell.setFormulaInternal(formula);
			});
		}

		function assertInvalidFormula(assert, cell, text) {
			const parsed = cell.getFormulaParsed();
			assert.strictEqual(parsed.getFormulaRaw(), text, cell.getName() + " keeps its source");
			assert.false(parsed.isParsed, cell.getName() + " did not parse");
			assert.strictEqual(parsed.outStack.length, 0, cell.getName() + " has no partial operands");
			assert.strictEqual(cell.getValueWithoutFormat(), "#NAME?", cell.getName() + " reports a formula error");
		}

		QUnit.test("Binary import recalculates invalid formulas and preserves them across round-trip", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const source = readWorkbook();
				const sheet = source.getWorksheet(0);
				putFormula(sheet, 0, 0, "ROUND((1),2", true, 1);
				putFormula(sheet, 1, 0, "ROUND((1),2)", true, 0);
				putFormula(sheet, 2, 0, "ROUND(2.46, 1)", true, 0);
				putFormula(sheet, 3, 0, "ROUND((1),2", false, 77);
				putFormula(sheet, 0, 1, "ROUND((A1),2", true, 1);
				putFormula(sheet, 1, 1, "ROUND((A2),2", true, 1);
				putFormula(sheet, 0, 2, "ROUND(IF(TRUE), 2", true, 1);
				sheet.getRange2("A1").setBold(true);
				source.dependencyFormulas.addDefName("BadRound", "ROUND((1),2", null, false);

				const rule = new AscCommonExcel.CConditionalFormattingRule();
				rule.asc_setType(Asc.c_oAscCFType.expression);
				rule.asc_setLocation("D1");
				rule.asc_setValue1("=ROUND(IF(TRUE), 2");
				sheet.setCFRule(rule);

				const validation = new AscCommonExcel.CDataValidation();
				validation.setType(Asc.EDataValidationType.Custom);
				validation.setShowErrorMessage(true);
				const validationFormula = new Asc.CDataFormula();
				validationFormula.asc_setValue("ROUND((1),2");
				validation.setFormula1(validationFormula);
				validation.ranges = [new Asc.Range(0, 0, 0, 0)];
				sheet.addDataValidation(validation);

				function checkReloaded(workbook, expectedCache) {
					const loaded = workbook.getWorksheet(0);
					workbook.dependencyFormulas.calcTree();
					assert.deepEqual(workbook.openErrors, []);
					assertInvalidFormula(assert, getCell(loaded, 0, 0), "ROUND((1),2");
					assert.true(getCell(loaded, 0, 0).xfs.font.getBold(), "The style survives");
					assert.strictEqual(getCell(loaded, 1, 0).number, 1);
					assert.strictEqual(getCell(loaded, 2, 0).number, 2.5);
					assert.strictEqual(getCell(loaded, 3, 0).getValueWithoutFormat(), expectedCache);
					const first = getCell(loaded, 0, 1);
					const second = getCell(loaded, 1, 1);
					assertInvalidFormula(assert, first, "ROUND((A1),2");
					assertInvalidFormula(assert, second, "ROUND((A2),2");
					assert.notStrictEqual(first.getFormulaParsed(), second.getFormulaParsed());
					assert.strictEqual(first.getFormulaParsed().getShared(), null);
					assert.strictEqual(second.getFormulaParsed().getShared(), null);
					assertInvalidFormula(assert, getCell(loaded, 0, 2), "ROUND(IF(TRUE), 2");

					const name = workbook.dependencyFormulas.getDefNameByName("BadRound");
					assert.strictEqual(name.getRef(), "ROUND((1),2");
					assert.strictEqual(name.getRef(), "ROUND((1),2", "Reading the name again preserves its source");
					assert.false(name.parsedRef.isParsed);
					const loadedRule = Object.values(loaded.getConditionalFormattingRules())[0];
					assert.strictEqual(loadedRule.aRuleElements[0].getFormulaText(), "ROUND(IF(TRUE), 2");
					const dv = loaded.getDataValidation(0, 0);
					assert.strictEqual(dv.getFormula1().getValue(loaded).toString(), "#NAME?");
					assert.false(dv.checkValue(getCell(loaded, 0, 0), loaded));
				}

				const reloaded = readWorkbook(source);
				checkReloaded(reloaded, "77");
				reloaded.calculate(Asc.c_oAscCalculateType.All);
				assertInvalidFormula(assert, getCell(reloaded.getWorksheet(0), 3, 0), "ROUND((1),2");
				checkReloaded(readWorkbook(reloaded), "#NAME?");
			}, this);
		});

		QUnit.test("Tracing skips a failed defined name and retains existing precedents", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const oldDefNameWorksheet = AscCommonExcel.g_DefNameWorksheet;
				try {
					const source = readWorkbook();
					const sheet = source.getWorksheet(0);
					const sheet2 = source.createWorksheet(null, "Sheet2");
					AscCommonExcel.g_DefNameWorksheet = new AscCommonExcel.Worksheet(source, -1);
					source.dependencyFormulas.addDefName("BadRange", "(A1", null, false);
					source.dependencyFormulas.addDefName("GoodRange", sheet.getName() + "!$A$1", null, false);
					source.dependencyFormulas.addDefName("AreaRange", sheet.getName() + "!$A$1:$A$2", null, false);
					source.dependencyFormulas.addDefName("ConstName", "1+2", null, false);
					source.dependencyFormulas.addDefName("OtherRange", sheet2.getName() + "!$C$1:$C$2", null, false);
					sheet.getRange2("A1:A2").setValue("1");
					sheet2.getRange2("C1:C2").setValue("2");
					putFormula(sheet, 0, 1, "BadRange", true, 1);
					putFormula(sheet, 1, 1, "BadRange+A2", true, 1);
					putFormula(sheet, 2, 1, "GoodRange", true, 1);
					putFormula(sheet, 3, 1, "SUM(AreaRange)", true, 1);
					putFormula(sheet, 4, 1, "ConstName+A2", true, 1);
					putFormula(sheet, 5, 1, "ConstName", true, 1);
					putFormula(sheet, 6, 1, "SUM(OtherRange)", true, 1);

					const reloaded = new AscCommonExcel.Workbook(new AscCommonExcel.asc_CHandlersList(), api, false);
					AscCommonExcel.g_DefNameWorksheet = new AscCommonExcel.Worksheet(reloaded, -1);
					const file = new AscCommonExcel.BinaryFileWriter(source).Write(true);
					new AscCommonExcel.BinaryFileReader().Read(file, reloaded);
					const loaded = reloaded.getWorksheet(0);
					reloaded.dependencyFormulas.calcTree();
					const errors = [];
					reloaded.handlers.add("asc_onError", id => errors.push(id));
					const trace = new AscCommonExcel.TraceDependentsManager({
						model: loaded,
						workbook: {model: reloaded, handlers: reloaded.handlers}
					});
					trace.calculatePrecedents(0, 1);
					trace.calculatePrecedents(1, 1);
					trace.calculatePrecedents(2, 1);
					trace.calculatePrecedents(3, 1);
					trace.calculatePrecedents(4, 1);
					trace.calculatePrecedents(5, 1);
					trace.calculatePrecedents(6, 1);
					const first = AscCommonExcel.getCellIndex(0, 1);
					const second = AscCommonExcel.getCellIndex(1, 1);
					const third = AscCommonExcel.getCellIndex(2, 1);
					const areaCell = AscCommonExcel.getCellIndex(3, 1);
					const constPlusCell = AscCommonExcel.getCellIndex(4, 1);
					const constOnlyCell = AscCommonExcel.getCellIndex(5, 1);
					const otherCell = AscCommonExcel.getCellIndex(6, 1);
					const a1 = AscCommonExcel.getCellIndex(0, 0);
					const a2 = AscCommonExcel.getCellIndex(1, 0);
					const c1 = AscCommonExcel.getCellIndex(0, 2);
					assert.notOk(trace._getPrecedents(first, a1));
					assert.ok(trace._getPrecedents(second, a2));
					assert.ok(trace._getPrecedents(third, a1));
					assert.ok(trace.precedentsAreas["$A$1:$A$2"], "same-sheet multi-cell defined name populates precedentsAreas");
					assert.ok(trace._getPrecedents(areaCell, a1), "same-sheet multi-cell defined name records area header precedent");
					assert.ok(trace._getPrecedents(constPlusCell, a2), "constant defined name plus cell ref still traces cell ref");
					assert.notOk(trace._getPrecedents(constOnlyCell, a1), "standalone constant defined name has no precedent");
					assert.notOk(trace.precedentsAreas["$C$1:$C$2"], "cross-sheet defined name is treated as 3D, not same-sheet area");
					assert.notOk(trace.precedentsAreas["C1:C2"], "cross-sheet defined name is not recorded under relative area key");
					assert.ok(trace._getPrecedents(otherCell, c1), "cross-sheet defined name records precedent");
					assert.deepEqual(errors, [
						Asc.c_oAscError.ID.TracePrecedentsNoValidReference,
						Asc.c_oAscError.ID.TracePrecedentsNoValidReference
					]);
				} finally {
					AscCommonExcel.g_DefNameWorksheet = oldDefNameWorksheet;
				}
			}, this);
		});

		QUnit.test("JSON sheet restore resolves cross-sheet formulas in the destination workbook", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const serialized = {
					styles: {},
					sheets: [{
						id: 1,
						name: "FormulaRestoreTarget",
						sheetData: [
							{r: 1, cell: [{r: "A1", t: "n", f: {t: "normal", v: "FormulaRestoreSource!A1+1"}}]},
							{r: 2, cell: [{r: "A2", t: "n", f: {t: "normal", v: "ROUND((1),2", ca: true}}]}
						]
					}]
				};

				const previousSheet = wb.getActive();
				const target = wb.createWorksheet(null, "FormulaRestoreSource");
				const setZoom = api.asc_setZoom;
				api.asc_setZoom = () => {};
				try {
					target.getRange2("A1").setValue("7");
					const reader = new window.AscJsonConverter.ReaderFromJSON();
					const [restored] = reader.WorksheetsFromJSON(serialized, wb);
					wb.dependencyFormulas.calcTree();
					assert.strictEqual(restored.getRange2("A1").getValueWithoutFormat(), "8");
					target.getRange2("A1").setValue("11");
					assert.strictEqual(restored.getRange2("A1").getValueWithoutFormat(), "12");
					assertInvalidFormula(assert, getCell(restored, 1, 0), "ROUND((1),2");
				} finally {
					api.asc_setZoom = setZoom;
					api.asc_showWorksheet(previousSheet);
					const restored = wb.getWorksheetByName("FormulaRestoreTarget");
					if (restored) {
						wb.removeWorksheet(restored.getIndex());
					}
					wb.removeWorksheet(target.getIndex());
				}
			}, this);
		});

		QUnit.test("Manual input closes parentheses, spills dynamic arrays and keeps plain numbers", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				function enter(address, text) {
					const range = ws.getRange2(address);
					const flags = wsView._getCellFlags(range.bbox.c1, range.bbox.r1);
					wsView.setSelection(range.bbox);
					const fragments = range.getValueForEdit2();
					fragments[0].setFragmentText(text);
					wsView._saveCellValueAfterEdit(range, fragments, flags, null, null);
					return getCell(ws, range.bbox.r1, range.bbox.c1);
				}

				try {
					AscCommonExcel.bIsSupportDynamicArrays = false;
					const round = enter("M100", "=ROUND((1),2");
					assert.strictEqual(round.getFormulaParsed().getFormulaRaw(), "ROUND((1),2)");
					assert.strictEqual(round.number, 1);

					AscCommonExcel.bIsSupportDynamicArrays = true;
					const sequence = enter("O100", "=SEQUENCE(2,2");
					assert.strictEqual(sequence.getFormulaParsed().getFormulaRaw(), "_xlfn.SEQUENCE(2,2)");
					assert.strictEqual(sequence.getFormulaParsed().dynamicRange.getName(), "O100:P101");
					assert.strictEqual(getCell(ws, 100, 15).number, 4);

					enter("L100", "7");
					enter("L101", "9");
					const single = enter("N100", "=SUM(@L100:L101");
					assert.true(single.getFormulaParsed().isParsed);
					assert.strictEqual(single.getFormulaParsed().getFormulaRaw(), "SUM(_xlfn.SINGLE(L100:L101))");
					assert.strictEqual(single.number, 7);
					for (const [text, expectedRaw, value] of [
						["-ROUND((1),2", "-ROUND((1),2)", -1],
						["-(1", "-(1)", -1],
						["-(1)", "-(1)", -1],
						["+(1", "+(1)", 1]
					]) {
						ws.getRange2("M101").cleanAll();
						const cell = enter("M101", text);
						assert.true(cell.getFormulaParsed()?.isParsed, text + " becomes a valid formula");
						assert.strictEqual(cell.getFormulaParsed().getFormulaRaw(), expectedRaw, text);
						assert.strictEqual(cell.number, value, text);
					}
					for (const [text, value] of [["-5", -5], ["+5", 5]]) {
						const cell = enter("M102", text);
						assert.notOk(cell.getFormulaParsed(), text + " stays numeric");
						assert.strictEqual(cell.number, value, text);
					}
				} finally {
					ws.getRange2("L100:P102").cleanAll();
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("Closing a formula with a new external reference preserves a single implicit intersection", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const range = ws.getRange2("Q101");

				try {
					AscCommonExcel.bIsSupportDynamicArrays = true;
					const flags = wsView._getCellFlags(range.bbox.c1, range.bbox.r1);
					wsView.setSelection(range.bbox);
					const fragments = range.getValueForEdit2();
					fragments[0].setFragmentText("=SUM(@Q100+'[external-formula.xlsx]Sheet1'!A1");
					wsView._saveCellValueAfterEdit(range, fragments, flags, null, null);
					const parsed = getCell(ws, 100, 16).getFormulaParsed();
					assert.ok(parsed?.isParsed);
					assert.ok(wb.getExternalLinkByName("external-formula.xlsx"));
					const extIndex = wb.getExternalLinkIndexByName("external-formula.xlsx");
					assert.strictEqual(parsed.getFormulaRaw(), "SUM(_xlfn.SINGLE(Q100)+'[" + extIndex + "]Sheet1'!A1)");
				} finally {
					range.cleanAll();
					const external = wb.getExternalLinkByName("external-formula.xlsx");
					if (external) {
						wb.removeExternalReferences([external.getAscLink()]);
					}
					wsView.setSelection(selection);
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
				}
			}, this);
		});

		QUnit.test("Cell.setValueGetParsed auto-closes dynamic array formulas and falls back on uncorrectable errors", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const book = readWorkbook();
				const sheet = book.getWorksheet(0);
				const errors = [];
				book.handlers.add("asc_onError", id => errors.push(id));

				const cell = getCell(sheet, 0, 0);
				const byRef = new Asc.Range(0, 0, 1, 1);
				const dynamicRange = new Asc.Range(0, 0, 1, 1);
				let cb;
				const parsed = cell.setValueGetParsed("=SEQUENCE(2,2", ok => { cb = ok; }, false, byRef, {range: dynamicRange});
				assert.true(parsed.isParsed);
				assert.strictEqual(parsed.getFormulaRaw(), "_xlfn.SEQUENCE(2,2)");
				assert.strictEqual(parsed.dynamicRange, dynamicRange);
				assert.true(parsed.getArrayFormulaRef().isEqual(byRef));
				assert.strictEqual(sheet.formulaArrayLink, parsed);
				assert.strictEqual(cb, undefined);
				assert.deepEqual(errors, []);

				sheet.formulaArrayLink = null;
				cb = undefined;
				const failed = cell.setValueGetParsed("=ROUND(1", ok => { cb = ok; }, false, byRef, {range: dynamicRange});
				assert.strictEqual(failed, undefined);
				assert.strictEqual(cb, false);
				assert.deepEqual(errors, [Asc.c_oAscError.ID.FrmlWrongCountArgument]);
				assert.strictEqual(sheet.formulaArrayLink, null);
			}, this);
		});

		QUnit.test("Manual input preserves table, locale, R1C1 and implicit intersection when closing parentheses", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const oldR1C1 = AscCommonExcel.g_R1C1Mode;
				const oldActiveCell = AscCommonExcel.g_ActiveCell ? AscCommonExcel.g_ActiveCell.clone() : AscCommonExcel.g_ActiveCell;
				const originalCulture = {
					LCID: AscCommon.g_oDefaultCultureInfo.LCID,
					NumberDecimalSeparator: AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator,
					NumberGroupSeparator: AscCommon.g_oDefaultCultureInfo.NumberGroupSeparator
				};
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const errors = [];
				const onError = id => errors.push(id);
				wb.handlers.add("asc_onError", onError);

				function setCulture(lcid, decimalSeparator, groupSeparator) {
					AscCommon.setCurrentCultureInfo(lcid, decimalSeparator, groupSeparator);
					AscCommon.parserHelp.setDigitSeparator(AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator);
					AscCommon.oGeneralEditFormatCache.cleanCache();
					AscCommon.oNumFormatCache.cleanCache();
				}

				function restoreCulture() {
					setCulture(
						originalCulture.LCID,
						originalCulture.NumberDecimalSeparator,
						originalCulture.NumberGroupSeparator
					);
				}

				function enter(address, text) {
					const range = ws.getRange2(address);
					wsView.setSelection(range.bbox);
					AscCommonExcel.g_ActiveCell = range.bbox.clone();
					const flags = wsView._getCellFlags(range.bbox.c1, range.bbox.r1);
					const fragments = range.getValueForEdit2();
					fragments[0].setFragmentText(text);
					wsView._saveCellValueAfterEdit(range, fragments, flags, null, null);
					return getCell(ws, range.bbox.r1, range.bbox.c1);
				}

				let tableIndex = -1;
				let tableName = null;
				try {
					const tableRange = ws.getRange2("R100:R102");
					ws.getRange2("R100").setValue("Val");
					ws.getRange2("R101").setValue("10");
					ws.getRange2("R102").setValue("20");
					const tableOptions = new AscCommonExcel.AddFormatTableOptions();
					tableOptions.range = tableRange.bbox.getName();
					tableOptions.isTitle = true;
					ws.autoFilters.addAutoFilter("TableStyleMedium2", tableRange.bbox, tableOptions);
					tableIndex = ws.TableParts.length - 1;
					tableName = ws.TableParts[tableIndex].DisplayName;

					ws.getRange2("P100").setValue("5");
					ws.getRange2("P101").setValue("4");

					AscCommonExcel.bIsSupportDynamicArrays = true;
					const withAt = enter("Q100", "=SUM(" + tableName + ", @P100:P101");
					assert.deepEqual(errors, []);
					assert.strictEqual(withAt.getFormulaParsed().getFormulaRaw(), "SUM(" + tableName + "[],_xlfn.SINGLE(P100:P101))");
					assert.strictEqual(withAt.number, 35);

					setCulture(1049);
					const localized = enter("Q102", "=SUM(" + tableName + "; 1,5");
					assert.deepEqual(errors, []);
					assert.strictEqual(localized.getFormulaParsed().getFormulaRaw(), "SUM(" + tableName + "[],1.5)");
					assert.strictEqual(localized.number, 31.5);
					restoreCulture();

					AscCommonExcel.g_R1C1Mode = true;
					const r1c1Abs = enter("Q100", "=SUM(" + tableName + ", R100C16");
					assert.deepEqual(errors, []);
					assert.strictEqual(r1c1Abs.getFormulaParsed().getFormulaRaw(), "SUM(" + tableName + "[],$P$100)");
					assert.strictEqual(r1c1Abs.number, 35);

					const r1c1Rel = enter("Q101", "=SUM(" + tableName + ", R[0]C[-1]");
					assert.deepEqual(errors, []);
					assert.strictEqual(r1c1Rel.getFormulaParsed().getFormulaRaw(), "SUM(" + tableName + "[],P101)");
					assert.strictEqual(r1c1Rel.number, 34);
				} finally {
					wb.handlers.remove("asc_onError", onError);
					restoreCulture();
					AscCommonExcel.g_R1C1Mode = oldR1C1;
					AscCommonExcel.g_ActiveCell = oldActiveCell;
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					if (tableIndex >= 0 && ws.TableParts[tableIndex] && ws.TableParts[tableIndex].DisplayName === tableName) {
						ws.deleteTablePart(tableIndex);
					}
					ws.getRange2("P100:R102").cleanAll();
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("Text-formatted cells preserve unclosed formula text verbatim", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const initialExternalRefs = wb.externalReferences.length;
				const errors = [];
				const onError = id => errors.push(id);
				wb.handlers.add("asc_onError", onError);

				try {
					for (const enabled of [true, false]) {
						AscCommonExcel.bIsSupportDynamicArrays = enabled;
						for (const format of ["@", "[Red]@"]) {
							for (const text of ["=ROUND((1),2", "=ROUND(1", "=SEQUENCE(2,2", "-(1", "-ROUND((1),2", "=SUM(@A1:A2", "=SUM([book.xlsx]Sheet1!A1", "=1+", "=SEQUENCE(2,2)"]) {
								errors.length = 0;
								const range = ws.getRange2("M103");
								ws.getRange2("M103:N104").cleanAll();
								range.setNumFormat(format);
								wsView.setSelection(range.bbox);
								const flags = wsView._getCellFlags(range.bbox.c1, range.bbox.r1);
								const fragments = range.getValueForEdit2();
								fragments[0].setFragmentText(text);
								wsView._saveCellValueAfterEdit(range, fragments, flags, null, null);
								const cell = getCell(ws, range.bbox.r1, range.bbox.c1);
								const label = "dynamicArrays=" + enabled + " format=" + format + " " + text;
								assert.deepEqual(errors, [], label);
								assert.notOk(cell.getFormulaParsed(), label);
								assert.strictEqual(cell.getValueWithoutFormat(), text, label);
								assert.strictEqual(getCell(ws, range.bbox.r1, range.bbox.c1 + 1).getValueWithoutFormat(), "", label + " does not spill");
								assert.strictEqual(wb.externalReferences.length, initialExternalRefs, label + " no external ref added");
							}
						}
					}

					errors.length = 0;
					const richRange = ws.getRange2("M103");
					ws.getRange2("M103:N104").cleanAll();
					richRange.setNumFormat("@");
					wsView.setSelection(richRange.bbox);
					const richFlags = wsView._getCellFlags(richRange.bbox.c1, richRange.bbox.r1);
					const richFragments = richRange.getValueForEdit2();
					richFragments[0].setFragmentText("=SUM(1");
					const secondFormat = richFragments[0].format.clone();
					secondFormat.setBold(true);
					richFragments.push(new AscCommonExcel.Fragment({ text: ",2", format: secondFormat }));
					wsView._saveCellValueAfterEdit(richRange, richFragments, richFlags, null, null);
					const richCell = getCell(ws, richRange.bbox.r1, richRange.bbox.c1);
					assert.deepEqual(errors, [], "rich text on @ format");
					assert.notOk(richCell.getFormulaParsed(), "rich text on @ format");
					assert.strictEqual(richCell.getValueWithoutFormat(), "=SUM(1,2", "rich text on @ format");
					assert.strictEqual(wb.externalReferences.length, initialExternalRefs, "rich text on @ format no external ref added");

					errors.length = 0;
					ws.getRange2("M103:N104").cleanAll();
					const singleCtrlRange = ws.getRange2("M103");
					singleCtrlRange.setNumFormat("@");
					wsView.setSelection(singleCtrlRange.bbox);
					const singleCtrlFlags = wsView._getCellFlags(singleCtrlRange.bbox.c1, singleCtrlRange.bbox.r1);
					singleCtrlFlags.ctrlKey = true;
					const singleCtrlFragments = singleCtrlRange.getValueForEdit2();
					singleCtrlFragments[0].setFragmentText("=ROUND((1),2");
					wsView._saveCellValueAfterEdit(singleCtrlRange, singleCtrlFragments, singleCtrlFlags, null, null);
					const singleCtrlCell = getCell(ws, singleCtrlRange.bbox.r1, singleCtrlRange.bbox.c1);
					assert.deepEqual(errors, [], "single-cell Ctrl+Enter on @ format");
					assert.notOk(singleCtrlCell.getFormulaParsed(), "single-cell Ctrl+Enter on @ format");
					assert.strictEqual(singleCtrlCell.getValueWithoutFormat(), "=ROUND((1),2", "single-cell Ctrl+Enter on @ format");

					errors.length = 0;
					ws.getRange2("M103:N104").cleanAll();
					ws.getRange2("N103").setValue("10");
					ws.getRange2("N104").setValue("20");
					const textHeader = ws.getRange2("M103");
					const mixedRange = ws.getRange2("M103:M104");
					textHeader.setNumFormat("@");
					wsView.setSelection(mixedRange.bbox);
					const mixedFlags = wsView._getCellFlags(textHeader.bbox.c1, textHeader.bbox.r1);
					mixedFlags.ctrlKey = true;
					const mixedFragments = textHeader.getValueForEdit2();
					mixedFragments[0].setFragmentText("=N103+1");
					wsView._saveCellValueAfterEdit(textHeader, mixedFragments, mixedFlags, null, null);
					const mixedTextCell = getCell(ws, mixedRange.bbox.r1, mixedRange.bbox.c1);
					const mixedFormulaCell = getCell(ws, mixedRange.bbox.r2, mixedRange.bbox.c1);
					assert.deepEqual(errors, [], "mixed Ctrl+Enter with active @ cell");
					assert.notOk(mixedTextCell.getFormulaParsed(), "mixed Ctrl+Enter preserves @ cell as text");
					assert.strictEqual(mixedTextCell.getValueWithoutFormat(), "=N103+1", "mixed Ctrl+Enter preserves @ cell text");
					assert.ok(mixedFormulaCell.getFormulaParsed(), "mixed Ctrl+Enter writes formula to General cell");
					assert.strictEqual(mixedFormulaCell.getFormulaParsed().getFormulaRaw(), "N104+1", "mixed Ctrl+Enter offsets relative ref");
					assert.strictEqual(mixedFormulaCell.number, 21, "mixed Ctrl+Enter evaluates General cell formula");

					errors.length = 0;
					ws.getRange2("M103:M104").cleanAll();
					textHeader.setNumFormat("@");
					wsView.setSelection(mixedRange.bbox);
					ws.getSelection().activeCell = new AscCommon.CellBase(mixedRange.bbox.r2, mixedRange.bbox.c1);
					const retryFlags = wsView._getCellFlags(mixedRange.bbox.c1, mixedRange.bbox.r2);
					retryFlags.ctrlKey = true;
					retryFlags.notCheckMax = true;
					const retryFragments = ws.getRange2("M104").getValueForEdit2();
					retryFragments[0].setFragmentText("=N104+1");
					wsView._saveCellValueAfterEdit(mixedRange, retryFragments, retryFlags, null, null);
					const retryTextCell = getCell(ws, mixedRange.bbox.r1, mixedRange.bbox.c1);
					const retryFormulaCell = getCell(ws, mixedRange.bbox.r2, mixedRange.bbox.c1);
					assert.deepEqual(errors, [], "multi-cell retry with @ top-left cell");
					assert.notOk(retryTextCell.getFormulaParsed(), "multi-cell retry preserves @ top-left cell as text");
					assert.strictEqual(retryTextCell.getValueWithoutFormat(), "=N103+1", "multi-cell retry writes shifted text to @ top-left cell");
					assert.ok(retryFormulaCell.getFormulaParsed(), "multi-cell retry writes formula to General cell");
					assert.strictEqual(retryFormulaCell.getFormulaParsed().getFormulaRaw(), "N104+1", "multi-cell retry keeps General formula");
					assert.strictEqual(retryFormulaCell.number, 21, "multi-cell retry evaluates General formula");
				} finally {
					wb.handlers.remove("asc_onError", onError);
					ws.getRange2("M103:N104").cleanAll();
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("Function wizard quotes a string argument with an unmatched parenthesis", function (assert) {
			const workbookView = api.wb;
			const hasOwnEditMode = Object.prototype.hasOwnProperty.call(workbookView, "getCellEditMode");
			const oldEditMode = workbookView.getCellEditMode;
			const editor = workbookView.cellEditor;
			const activeSheet = workbookView.wsActive;
			workbookView.wsActive = ws.getIndex();
			let text = "";
			workbookView.getCellEditMode = () => true;
			workbookView.cellEditor = {
				changeCellText: value => { text = value; },
				getText: () => "=LEFT(" + text + ")"
			};
			try {
				const args = ["1)"];
				workbookView.insertArgumentsInFormula(args, 0, AscCommonExcel.cElementType.string, "LEFT", true);
				assert.strictEqual(args[0], '"1)"');
				assert.strictEqual(text, '"1)"');
			} finally {
				if (hasOwnEditMode) {
					workbookView.getCellEditMode = oldEditMode;
				} else {
					delete workbookView.getCellEditMode;
				}
				workbookView.cellEditor = editor;
				workbookView.wsActive = activeSheet;
			}
		});

		QUnit.test("Multi-fragment and rejected formula edits do not mutate editor fragments", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const oldActiveCell = AscCommonExcel.g_ActiveCell ? AscCommonExcel.g_ActiveCell.clone() : AscCommonExcel.g_ActiveCell;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const errors = [];
				const onError = id => errors.push(id);
				wb.handlers.add("asc_onError", onError);

				function saveMultiFragment(address, firstText, secondText) {
					errors.length = 0;
					const range = ws.getRange2(address);
					range.cleanAll();
					wsView.setSelection(range.bbox);
					AscCommonExcel.g_ActiveCell = range.bbox.clone();
					const flags = wsView._getCellFlags(range.bbox.c1, range.bbox.r1);
					const fragments = range.getValueForEdit2();
					fragments[0].setFragmentText(firstText);
					const secondFormat = fragments[0].format.clone();
					secondFormat.setBold(true);
					fragments.push(new AscCommonExcel.Fragment({ text: secondText, format: secondFormat }));
					wsView._saveCellValueAfterEdit(range, fragments, flags, null, null);
					return { cell: getCell(ws, range.bbox.r1, range.bbox.c1), fragments };
				}

				try {
					AscCommonExcel.bIsSupportDynamicArrays = true;

					const balanced = saveMultiFragment("M105", "=SUM(1", ",2)");
					assert.deepEqual(errors, []);
					assert.strictEqual(balanced.cell.getFormulaParsed().getFormulaRaw(), "SUM(1,2)");
					assert.strictEqual(balanced.cell.number, 3);
					assert.strictEqual(balanced.fragments[0].getFragmentText(), "=SUM(1");

					const unclosed = saveMultiFragment("M106", "=SUM(1", ",2");
					assert.deepEqual(errors, []);
					assert.strictEqual(unclosed.cell.getFormulaParsed().getFormulaRaw(), "SUM(1,2)");
					assert.strictEqual(unclosed.cell.number, 3);
					assert.strictEqual(unclosed.fragments[0].getFragmentText(), "=SUM(1");

					ws.getRange2("N105").setValue("10");
					ws.getRange2("N106").setValue("20");
					const atRewrite = saveMultiFragment("M105", "=SUM(@N105", ":N106");
					assert.deepEqual(errors, []);
					assert.strictEqual(atRewrite.cell.getFormulaParsed().getFormulaRaw(), "SUM(_xlfn.SINGLE(N105:N106))");
					assert.strictEqual(atRewrite.cell.number, 10);
					assert.strictEqual(atRewrite.fragments[0].getFragmentText(), "=SUM(@N105");

					errors.length = 0;
					ws.getRange2("M105:N106").cleanAll();
					const ctrlDynRange = ws.getRange2("M105:N105");
					const ctrlDynActive = ws.getRange2("M105");
					wsView.setSelection(ctrlDynRange.bbox);
					AscCommonExcel.g_ActiveCell = ctrlDynActive.bbox.clone();
					const ctrlDynFlags = wsView._getCellFlags(ctrlDynActive.bbox.c1, ctrlDynActive.bbox.r1);
					ctrlDynFlags.ctrlKey = true;
					const ctrlDynFragments = ctrlDynActive.getValueForEdit2();
					ctrlDynFragments[0].setFragmentText("=SEQUENCE(2,1");
					wsView._saveCellValueAfterEdit(ctrlDynActive, ctrlDynFragments, ctrlDynFlags, null, null);
					assert.deepEqual(errors, [], "Ctrl+Enter unclosed dynamic array");
					assert.strictEqual(getCell(ws, ctrlDynActive.bbox.r1, ctrlDynActive.bbox.c1).number, 1);
					assert.strictEqual(getCell(ws, ctrlDynActive.bbox.r1 + 1, ctrlDynActive.bbox.c1).number, 2);
					assert.strictEqual(getCell(ws, ctrlDynActive.bbox.r1, ctrlDynActive.bbox.c1 + 1).number, 1);
					assert.strictEqual(getCell(ws, ctrlDynActive.bbox.r1 + 1, ctrlDynActive.bbox.c1 + 1).number, 2);
					assert.strictEqual(ctrlDynFragments[0].getFragmentText(), "=SEQUENCE(2,1");

					for (const [text, expectedError, expectedSaved] of [
						["=SUMIF(1,1", Asc.c_oAscError.ID.FrmlOperandExpected, false],
						["-SUMIF(1,1", Asc.c_oAscError.ID.FrmlOperandExpected, false],
						["=ROUND(1", Asc.c_oAscError.ID.FrmlWrongCountArgument, undefined]
					]) {
						errors.length = 0;
						const range = ws.getRange2("M107");
						range.cleanAll();
						wsView.setSelection(range.bbox);
						AscCommonExcel.g_ActiveCell = range.bbox.clone();
						const flags = wsView._getCellFlags(range.bbox.c1, range.bbox.r1);
						const fragments = range.getValueForEdit2();
						fragments[0].setFragmentText(text);
						fragments[0].initCharCodes();
						const originalCharCodes = fragments[0].charCodes.slice();
						const saved = wsView._saveCellValueAfterEdit(range, fragments, flags, null, null);
						assert.strictEqual(saved, expectedSaved, text + " rejected");
						assert.deepEqual(errors, [expectedError], text + " error");
						assert.strictEqual(fragments[0].getFragmentText(), text, text + " fragment text unchanged");
						assert.deepEqual(fragments[0].charCodes, originalCharCodes, text + " charCodes unchanged");
						assert.notOk(getCell(ws, range.bbox.r1, range.bbox.c1).getFormulaParsed(), text + " no formula saved");
					}
				} finally {
					wb.handlers.remove("asc_onError", onError);
					ws.getRange2("M105:N107").cleanAll();
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					AscCommonExcel.g_ActiveCell = oldActiveCell;
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("Multi-cell, merged, and array text-formatted edits preserve verbatim text", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const oldActiveCell = AscCommonExcel.g_ActiveCell ? AscCommonExcel.g_ActiveCell.clone() : AscCommonExcel.g_ActiveCell;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const errors = [];
				const onError = id => errors.push(id);
				wb.handlers.add("asc_onError", onError);

				function saveEdit(activeAddr, selAddr, text, opts) {
					errors.length = 0;
					const activeRange = ws.getRange2(activeAddr);
					const selRange = ws.getRange2(selAddr);
					wsView.setSelection(selRange.bbox);
					AscCommonExcel.g_ActiveCell = activeRange.bbox.clone();
					const flags = wsView._getCellFlags(activeRange.bbox.c1, activeRange.bbox.r1);
					if (opts && opts.ctrlKey) {
						flags.ctrlKey = true;
					}
					if (opts && opts.shiftKey) {
						flags.shiftKey = true;
					}
					const fragments = activeRange.getValueForEdit2();
					fragments[0].setFragmentText(text);
					wsView._saveCellValueAfterEdit(activeRange, fragments, flags, null, null);
				}

				function cellAt(addr) {
					const bbox = ws.getRange2(addr).bbox;
					return getCell(ws, bbox.r1, bbox.c1);
				}

				try {
					// 1a. All-@ multi-cell range + Ctrl+Enter with minus-prefixed expressions
					AscCommonExcel.bIsSupportDynamicArrays = true;
					for (const text of ["-1+2", "-ROUND((1),2", "-ROUND(1"]) {
						ws.getRange2("M103:O105").cleanAll();
						ws.getRange2("M103:M105").setNumFormat("@");
						saveEdit("M103", "M103:M105", text, { ctrlKey: true });
						assert.deepEqual(errors, [], "all-@ Ctrl+Enter " + text + " errors");
						for (const addr of ["M103", "M104", "M105"]) {
							const cell = cellAt(addr);
							assert.notOk(cell.getFormulaParsed(), "all-@ Ctrl+Enter " + text + " " + addr + " no formula");
							assert.strictEqual(cell.getValueWithoutFormat(), text, "all-@ Ctrl+Enter " + text + " " + addr);
						}
					}

					// 1b. All-@ multi-cell range + Ctrl+Enter with unclosed =SUM(1,2
					for (const enabled of [true, false]) {
						AscCommonExcel.bIsSupportDynamicArrays = enabled;
						ws.getRange2("M103:O105").cleanAll();
						ws.getRange2("M103:M105").setNumFormat("@");
						saveEdit("M103", "M103:M105", "=SUM(1,2", { ctrlKey: true });
						const label = "all-@ Ctrl+Enter =SUM(1,2 da=" + enabled;
						assert.deepEqual(errors, [], label + " errors");
						for (const addr of ["M103", "M104", "M105"]) {
							const cell = cellAt(addr);
							assert.notOk(cell.getFormulaParsed(), label + " " + addr + " no formula");
							assert.strictEqual(cell.getValueWithoutFormat(), "=SUM(1,2", label + " " + addr);
						}
					}

					// 1c. Mixed @ + General (both orientations) + Ctrl+Enter with unclosed formulas
					for (const enabled of [true, false]) {
						AscCommonExcel.bIsSupportDynamicArrays = enabled;

						// M103=@, M104=General (active M103)
						ws.getRange2("M103:O105").cleanAll();
						ws.getRange2("M103").setNumFormat("@");
						saveEdit("M103", "M103:M104", "=SUM(1,2", { ctrlKey: true });
						const label1 = "mixed [@,General] Ctrl+Enter =SUM(1,2 da=" + enabled;
						assert.deepEqual(errors, [], label1 + " errors");
						assert.notOk(cellAt("M103").getFormulaParsed(), label1 + " M103 no formula");
						assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=SUM(1,2", label1 + " M103 verbatim");
						assert.strictEqual(cellAt("M104").getFormulaParsed().getFormulaRaw(), "SUM(1,2)", label1 + " M104 formula");
						assert.strictEqual(cellAt("M104").number, 3, label1 + " M104 value");

						// M103=General, M104=@ (active M103)
						ws.getRange2("M103:O105").cleanAll();
						ws.getRange2("M104").setNumFormat("@");
						saveEdit("M103", "M103:M104", "=SUM(1,2", { ctrlKey: true });
						const label2 = "mixed [General,@] Ctrl+Enter =SUM(1,2 da=" + enabled;
						assert.deepEqual(errors, [], label2 + " errors");
						assert.strictEqual(cellAt("M103").getFormulaParsed().getFormulaRaw(), "SUM(1,2)", label2 + " M103 formula");
						assert.strictEqual(cellAt("M103").number, 3, label2 + " M103 value");
						assert.notOk(cellAt("M104").getFormulaParsed(), label2 + " M104 no formula");
						assert.strictEqual(cellAt("M104").getValueWithoutFormat(), "=SUM(1,2", label2 + " M104 verbatim");
					}

					// Mixed @ + General with relative reference =SUM(N103,1 (no closing paren and no ref shift on @ cell)
					AscCommonExcel.bIsSupportDynamicArrays = true;
					ws.getRange2("M103:O105").cleanAll();
					ws.getRange2("N103").setValue("10");
					ws.getRange2("N104").setValue("20");
					ws.getRange2("M103").setNumFormat("@");
					saveEdit("M103", "M103:M104", "=SUM(N103,1", { ctrlKey: true });
					assert.deepEqual(errors, [], "mixed [@,General] =SUM(N103,1 errors");
					assert.notOk(cellAt("M103").getFormulaParsed(), "mixed [@,General] M103 no formula");
					assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=SUM(N103,1", "mixed [@,General] M103 verbatim");
					assert.strictEqual(cellAt("M104").getFormulaParsed().getFormulaRaw(), "SUM(N103,1)", "mixed [@,General] M104 parsed formula");
					assert.strictEqual(cellAt("M104").number, 11, "mixed [@,General] M104 value");

					ws.getRange2("M103:M104").cleanAll();
					ws.getRange2("M104").setNumFormat("@");
					saveEdit("M103", "M103:M104", "=SUM(N103,1", { ctrlKey: true });
					assert.deepEqual(errors, [], "mixed [General,@] =SUM(N103,1 errors");
					assert.strictEqual(cellAt("M103").getFormulaParsed().getFormulaRaw(), "SUM(N103,1)", "mixed [General,@] M103 formula");
					assert.strictEqual(cellAt("M103").number, 11, "mixed [General,@] M103 value");
					assert.notOk(cellAt("M104").getFormulaParsed(), "mixed [General,@] M104 no formula");
					assert.strictEqual(cellAt("M104").getValueWithoutFormat(), "=SUM(N103,1", "mixed [General,@] M104 verbatim without ref shift");

					// 1d. ctrlEnterWithDynamicArray with =SEQUENCE(2,1
					AscCommonExcel.bIsSupportDynamicArrays = true;
					ws.getRange2("M103:O105").cleanAll();
					ws.getRange2("M103:N103").setNumFormat("@");
					saveEdit("M103", "M103:N103", "=SEQUENCE(2,1", { ctrlKey: true });
					assert.deepEqual(errors, [], "all-@ Ctrl+Enter =SEQUENCE(2,1 errors");
					assert.notOk(cellAt("M103").getFormulaParsed(), "all-@ SEQUENCE M103 no formula");
					assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=SEQUENCE(2,1", "all-@ SEQUENCE M103 verbatim");
					assert.notOk(cellAt("N103").getFormulaParsed(), "all-@ SEQUENCE N103 no formula");
					assert.strictEqual(cellAt("N103").getValueWithoutFormat(), "=SEQUENCE(2,1", "all-@ SEQUENCE N103 verbatim");
					assert.strictEqual(cellAt("M104").getValueWithoutFormat(), "", "all-@ SEQUENCE M104 no spill");
					assert.strictEqual(cellAt("N104").getValueWithoutFormat(), "", "all-@ SEQUENCE N104 no spill");

					ws.getRange2("M103:O105").cleanAll();
					saveEdit("M103", "M103", "=SEQUENCE(2,1)");
					assert.deepEqual(errors, [], "seed dynamic array on M103 errors");
					assert.strictEqual(cellAt("M103").number, 1, "seed dynamic array M103 value");
					assert.strictEqual(cellAt("M104").number, 2, "seed dynamic array M104 spill value");
					ws.getRange2("M103").setNumFormat("@");
					saveEdit("M103", "M103:N103", "=SEQUENCE(2,1", { ctrlKey: true });
					assert.deepEqual(errors, [], "mixed Ctrl+Enter =SEQUENCE(2,1 errors");
					assert.notOk(cellAt("M103").getFormulaParsed(), "mixed SEQUENCE M103 no formula");
					assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=SEQUENCE(2,1", "mixed SEQUENCE M103 verbatim");
					assert.notOk(cellAt("M104").getFormulaParsed(), "mixed SEQUENCE M104 spill formula cleared");
					assert.strictEqual(cellAt("M104").getValueWithoutFormat(), "", "mixed SEQUENCE M104 spill cleared");
					assert.strictEqual(cellAt("N103").number, 1, "mixed SEQUENCE N103 value");
					assert.strictEqual(cellAt("N104").number, 2, "mixed SEQUENCE N104 spill value");

					// 1e. ctrlEnterWithDynamicArray combined with @ implicit-intersection rewrite and mixed @ + General cells
					ws.getRange2("L103:O105").cleanAll();
					ws.getRange2("L103").setValue("2");
					ws.getRange2("L104").setValue("3");
					saveEdit("M103", "M103:N103", "=SEQUENCE(SUM(@$L$103:$L$104),1", { ctrlKey: true });
					assert.deepEqual(errors, [], "Ctrl+Enter @ rewrite dynamic array errors");
					assert.strictEqual(cellAt("M103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(SUM(_xlfn.SINGLE($L$103:$L$104)),1)", "Ctrl+Enter @ rewrite M103 formula");
					assert.strictEqual(cellAt("N103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(SUM(_xlfn.SINGLE($L$103:$L$104)),1)", "Ctrl+Enter @ rewrite N103 formula");
					assert.strictEqual(cellAt("M103").number, 1, "Ctrl+Enter @ rewrite M103 value");
					assert.strictEqual(cellAt("M104").number, 2, "Ctrl+Enter @ rewrite M104 spill value");
					assert.strictEqual(cellAt("M105").getValueWithoutFormat(), "", "Ctrl+Enter @ rewrite M105 no extra spill");
					assert.strictEqual(cellAt("N103").number, 1, "Ctrl+Enter @ rewrite N103 value");
					assert.strictEqual(cellAt("N104").number, 2, "Ctrl+Enter @ rewrite N104 spill value");
					assert.strictEqual(cellAt("N105").getValueWithoutFormat(), "", "Ctrl+Enter @ rewrite N105 no extra spill");

					// Mixed [General, @] with -SEQUENCE(2,1) keeps verbatim text without added = prefix
					ws.getRange2("M103:O105").cleanAll();
					ws.getRange2("N103").setNumFormat("@");
					saveEdit("M103", "M103:N103", "-SEQUENCE(2,1)", { ctrlKey: true });
					assert.deepEqual(errors, [], "mixed [General,@] -SEQUENCE(2,1) errors");
					assert.strictEqual(cellAt("M103").number, -1, "mixed [General,@] -SEQUENCE M103 value");
					assert.strictEqual(cellAt("M104").number, -2, "mixed [General,@] -SEQUENCE M104 spill value");
					assert.notOk(cellAt("N103").getFormulaParsed(), "mixed [General,@] -SEQUENCE N103 no formula");
					assert.strictEqual(cellAt("N103").getValueWithoutFormat(), "-SEQUENCE(2,1)", "mixed [General,@] -SEQUENCE N103 verbatim without = prefix");
					assert.strictEqual(cellAt("N104").getValueWithoutFormat(), "", "mixed [General,@] -SEQUENCE N104 no spill");

					// Mixed [General, @] and [@, General] with @ rewrite keeps verbatim text in @ cell
					for (const [textAddr, generalAddr, generalSpillAddr, textSpillAddr] of [
						["N103", "M103", "M104", "N104"],
						["M103", "N103", "N104", "M104"]
					]) {
						ws.getRange2("M103:O105").cleanAll();
						ws.getRange2(textAddr).setNumFormat("@");
						const expr = "=SEQUENCE(SUM(@$L$103:$L$104),1";
						saveEdit("M103", "M103:N103", expr, { ctrlKey: true });
						const label = "mixed @" + textAddr + " Ctrl+Enter @ rewrite";
						assert.deepEqual(errors, [], label + " errors");
						assert.strictEqual(cellAt(generalAddr).getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(SUM(_xlfn.SINGLE($L$103:$L$104)),1)", label + " general formula");
						assert.strictEqual(cellAt(generalAddr).number, 1, label + " general value");
						assert.strictEqual(cellAt(generalSpillAddr).number, 2, label + " general spill value");
						assert.notOk(cellAt(textAddr).getFormulaParsed(), label + " @ cell no formula");
						assert.strictEqual(cellAt(textAddr).getValueWithoutFormat(), expr, label + " @ cell verbatim without SINGLE or closing paren");
						assert.strictEqual(cellAt(textSpillAddr).getValueWithoutFormat(), "", label + " @ cell no spill");
					}

					// Relative reference shifting via changeOffset in ctrlEnterWithDynamicArray
					ws.getRange2("L103:O105").cleanAll();
					ws.getRange2("L103").setValue("10");
					ws.getRange2("L104").setValue("20");
					saveEdit("M103", "M103:M104", "=SEQUENCE(1,2,L103", { ctrlKey: true });
					assert.deepEqual(errors, [], "Ctrl+Enter dynamic array relative ref shift errors");
					assert.strictEqual(cellAt("M103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(1,2,L103)", "Ctrl+Enter relative shift M103 formula");
					assert.strictEqual(cellAt("M104").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(1,2,L104)", "Ctrl+Enter relative shift M104 formula");
					assert.strictEqual(cellAt("M103").number, 10, "Ctrl+Enter relative shift M103 value");
					assert.strictEqual(cellAt("N103").number, 11, "Ctrl+Enter relative shift N103 spill value");
					assert.strictEqual(cellAt("M104").number, 20, "Ctrl+Enter relative shift M104 value");
					assert.strictEqual(cellAt("N104").number, 21, "Ctrl+Enter relative shift N104 spill value");

					// Row and column @ formats in ctrlEnterWithDynamicArray
					ws.getRange2("P107:Q110").cleanAll();
					ws.getRange2("108:108").cleanAll();
					ws.getRange2("Q:Q").cleanAll();
					ws.getRange2("108:108").setNumFormat("@");
					saveEdit("P107", "P107:P108", "=SEQUENCE(1,2", { ctrlKey: true });
					assert.deepEqual(errors, [], "row @ Ctrl+Enter dynamic array errors");
					assert.strictEqual(cellAt("P107").number, 1, "row @ Ctrl+Enter P107 value");
					assert.strictEqual(cellAt("Q107").number, 2, "row @ Ctrl+Enter Q107 spill value");
					assert.notOk(cellAt("P108").getFormulaParsed(), "row @ Ctrl+Enter P108 stays text");
					assert.strictEqual(cellAt("P108").getValueWithoutFormat(), "=SEQUENCE(1,2", "row @ Ctrl+Enter P108 verbatim text");
					assert.strictEqual(cellAt("Q108").getValueWithoutFormat(), "", "row @ Ctrl+Enter Q108 no spill");
					ws.getRange2("P107:Q108").cleanAll();
					ws.getRange2("108:108").cleanAll();

					ws.getRange2("Q:Q").setNumFormat("@");
					saveEdit("P109", "P109:Q109", "=SEQUENCE(2,1", { ctrlKey: true });
					assert.deepEqual(errors, [], "column @ Ctrl+Enter dynamic array errors");
					assert.strictEqual(cellAt("P109").number, 1, "column @ Ctrl+Enter P109 value");
					assert.strictEqual(cellAt("P110").number, 2, "column @ Ctrl+Enter P110 spill value");
					assert.notOk(cellAt("Q109").getFormulaParsed(), "column @ Ctrl+Enter Q109 stays text");
					assert.strictEqual(cellAt("Q109").getValueWithoutFormat(), "=SEQUENCE(2,1", "column @ Ctrl+Enter Q109 verbatim text");
					assert.strictEqual(cellAt("Q110").getValueWithoutFormat(), "", "column @ Ctrl+Enter Q110 no spill");
					ws.getRange2("P109:Q110").cleanAll();
					ws.getRange2("Q:Q").cleanAll();

					// bUndoChanges === true skips dynamicArrayManager.changeCell on @ cell in ctrlEnterWithDynamicArray
					const prevUndoChanges = wb.bUndoChanges;
					const hasOwnChangeCell = Object.prototype.hasOwnProperty.call(ws.dynamicArrayManager, "changeCell");
					const origChangeCell = ws.dynamicArrayManager.changeCell;
					let changeCellCalls = 0;
					try {
						ws.getRange2("M103:O105").cleanAll();
						ws.getRange2("M103").setNumFormat("@");
						ws.dynamicArrayManager.changeCell = function () {
							changeCellCalls++;
							return origChangeCell.apply(this, arguments);
						};
						wb.bUndoChanges = true;
						saveEdit("M103", "M103:N103", "=SEQUENCE(2,1", { ctrlKey: true });
						assert.deepEqual(errors, [], "bUndoChanges Ctrl+Enter dynamic array errors");
						assert.strictEqual(changeCellCalls, 0, "bUndoChanges skips dynamicArrayManager.changeCell on @ cell");
						assert.notOk(cellAt("M103").getFormulaParsed(), "bUndoChanges keeps @ cell without formula");
						assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=SEQUENCE(2,1", "bUndoChanges keeps verbatim text on @ cell");
					} finally {
						wb.bUndoChanges = prevUndoChanges;
						if (hasOwnChangeCell) {
							ws.dynamicArrayManager.changeCell = origChangeCell;
						} else {
							delete ws.dynamicArrayManager.changeCell;
						}
						ws.getRange2("M103:O105").cleanAll();
					}
					ws.getRange2("L103:L104").cleanAll();

					// 1f. ctrlEnterWithDynamicArray in comma-decimal locale (Russian) with unclosed parens
					const originalCulture = {
						LCID: AscCommon.g_oDefaultCultureInfo.LCID,
						NumberDecimalSeparator: AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator,
						NumberGroupSeparator: AscCommon.g_oDefaultCultureInfo.NumberGroupSeparator
					};
					try {
						AscCommon.setCurrentCultureInfo(1049);
						AscCommon.parserHelp.setDigitSeparator(AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator);
						AscCommon.oGeneralEditFormatCache.cleanCache();
						AscCommon.oNumFormatCache.cleanCache();

						ws.getRange2("M103:O105").cleanAll();
						saveEdit("M103", "M103:N103", "=SEQUENCE(2;1;1,5", { ctrlKey: true });
						assert.deepEqual(errors, [], "ru-RU Ctrl+Enter =SEQUENCE(2;1;1,5 errors");
						assert.strictEqual(cellAt("M103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(2,1,1.5)", "ru-RU Ctrl+Enter 3-arg M103 formula");
						assert.strictEqual(cellAt("N103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(2,1,1.5)", "ru-RU Ctrl+Enter 3-arg N103 formula");
						assert.strictEqual(cellAt("M103").number, 1.5, "ru-RU Ctrl+Enter 3-arg M103 value");
						assert.strictEqual(cellAt("M104").number, 2.5, "ru-RU Ctrl+Enter 3-arg M104 spill value");
						assert.strictEqual(cellAt("N103").number, 1.5, "ru-RU Ctrl+Enter 3-arg N103 value");
						assert.strictEqual(cellAt("N104").number, 2.5, "ru-RU Ctrl+Enter 3-arg N104 spill value");

						ws.getRange2("M103:O105").cleanAll();
						saveEdit("M103", "M103:N103", "=SEQUENCE(2;1;1;0,5", { ctrlKey: true });
						assert.deepEqual(errors, [], "ru-RU Ctrl+Enter =SEQUENCE(2;1;1;0,5 errors");
						assert.strictEqual(cellAt("M103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(2,1,1,0.5)", "ru-RU Ctrl+Enter 4-arg M103 formula");
						assert.strictEqual(cellAt("M103").number, 1, "ru-RU Ctrl+Enter 4-arg M103 value");
						assert.strictEqual(cellAt("M104").number, 1.5, "ru-RU Ctrl+Enter 4-arg M104 spill value");
						assert.strictEqual(cellAt("N103").number, 1, "ru-RU Ctrl+Enter 4-arg N103 value");
						assert.strictEqual(cellAt("N104").number, 1.5, "ru-RU Ctrl+Enter 4-arg N104 spill value");

						const prevToLocale = AscCommonExcel.cFormulaFunctionToLocale;
						const prevLocalized = AscCommonExcel.cFormulaFunctionLocalized;
						try {
							AscCommonExcel.cFormulaFunctionToLocale = { TIME: "TID", HOUR: "TIME" };
							AscCommonExcel.cFormulaFunctionLocalized = {
								TID: AscCommonExcel.cFormulaFunction.TIME,
								TIME: AscCommonExcel.cFormulaFunction.HOUR
							};
							ws.getRange2("M103:O105").cleanAll();
							saveEdit("M103", "M103:N103", "=SEQUENCE(2;1;TID(12;0;0)", { ctrlKey: true });
							assert.deepEqual(errors, [], "localized function collision Ctrl+Enter errors");
							assert.strictEqual(cellAt("M103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(2,1,TIME(12,0,0))", "localized collision M103 raw formula");
							assert.strictEqual(cellAt("N103").getFormulaParsed()?.getFormulaRaw(), "_xlfn.SEQUENCE(2,1,TIME(12,0,0))", "localized collision N103 raw formula");
							assert.strictEqual(cellAt("M103").number, 0.5, "localized collision M103 value");
							assert.strictEqual(cellAt("M104").number, 1.5, "localized collision M104 spill value");
							assert.strictEqual(cellAt("N103").number, 0.5, "localized collision N103 value");
							assert.strictEqual(cellAt("N104").number, 1.5, "localized collision N104 spill value");
						} finally {
							AscCommonExcel.cFormulaFunctionToLocale = prevToLocale;
							AscCommonExcel.cFormulaFunctionLocalized = prevLocalized;
						}
					} finally {
						AscCommon.setCurrentCultureInfo(
							originalCulture.LCID,
							originalCulture.NumberDecimalSeparator,
							originalCulture.NumberGroupSeparator
						);
						AscCommon.parserHelp.setDigitSeparator(AscCommon.g_oDefaultCultureInfo.NumberDecimalSeparator);
						AscCommon.oGeneralEditFormatCache.cleanCache();
						AscCommon.oNumFormatCache.cleanCache();
					}

					// 2. Single merged @ cell (M103:N104) on Enter and Ctrl+Enter, plus merged @ + General neighbor
					try {
						for (const ctrlKey of [false, true]) {
							for (const text of ["-1+2", "=ROUND((1),2", "=1+"]) {
								ws.getRange2("M103:N104").unmerge();
								ws.getRange2("M103:O104").cleanAll();
								ws.getRange2("M103").setNumFormat("@");
								ws.getRange2("M103:N104").merge();
								saveEdit("M103", "M103:N104", text, { ctrlKey });
								const label = "merged @ ctrl=" + ctrlKey + " " + text;
								assert.deepEqual(errors, [], label + " errors");
								assert.notOk(cellAt("M103").getFormulaParsed(), label + " M103 no formula");
								assert.strictEqual(cellAt("M103").getValueWithoutFormat(), text, label + " M103 verbatim");
								for (const hiddenAddr of ["M104", "N103", "N104"]) {
									assert.notOk(cellAt(hiddenAddr).getFormulaParsed(), label + " " + hiddenAddr + " no formula");
									assert.strictEqual(cellAt(hiddenAddr).getValueWithoutFormat(), "", label + " " + hiddenAddr + " stays empty");
								}
							}
						}

						ws.getRange2("M103:N104").unmerge();
						ws.getRange2("M103:O104").cleanAll();
						ws.getRange2("M103").setNumFormat("@");
						ws.getRange2("M103:N104").merge();
						saveEdit("M103:N104", "M103:N104", "=1+", { ctrlKey: false });
						assert.deepEqual(errors, [], "merged @ range passed as c errors");
						assert.notOk(cellAt("M103").getFormulaParsed(), "merged @ range passed as c M103 no formula");
						assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=1+", "merged @ range passed as c M103 verbatim");

						ws.getRange2("M103:N104").unmerge();
						ws.getRange2("M103:O104").cleanAll();
						ws.getRange2("M103").setNumFormat("@");
						ws.getRange2("M103:N104").merge();
						saveEdit("M103", "M103:O104", "=1+2", { ctrlKey: true });
						assert.deepEqual(errors, [], "merged @ + General neighbor Ctrl+Enter errors");
						assert.notOk(cellAt("M103").getFormulaParsed(), "merged @ + General M103 no formula");
						assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=1+2", "merged @ + General M103 verbatim");
						assert.strictEqual(cellAt("O103").getFormulaParsed().getFormulaRaw(), "1+2", "merged @ + General O103 formula");
						assert.strictEqual(cellAt("O103").number, 3, "merged @ + General O103 value");
						assert.strictEqual(cellAt("O104").getFormulaParsed().getFormulaRaw(), "1+2", "merged @ + General O104 formula");
						assert.strictEqual(cellAt("O104").number, 3, "merged @ + General O104 value");
					} finally {
						ws.getRange2("M103:N104").unmerge();
					}

					// 3. Existing multi-cell and single-cell array formula cells formatted as text
					ws.getRange2("M103:O105").cleanAll();
					saveEdit("M103", "M103:M104", "=1+1", { ctrlKey: true, shiftKey: true });
					assert.deepEqual(errors, [], "setup CSE array formula errors");
					assert.strictEqual(cellAt("M103").number, 2, "setup CSE M103 value");
					assert.strictEqual(cellAt("M104").number, 2, "setup CSE M104 value");
					ws.getRange2("M103").setNumFormat("[Red]@");
					saveEdit("M103", "M103", "-1+2", { ctrlKey: true, shiftKey: true });
					assert.deepEqual(errors, [], "CSE on [Red]@ array cell with -1+2 errors");
					assert.notOk(cellAt("M103").getFormulaParsed(), "CSE -1+2 M103 no formula");
					assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "-1+2", "CSE -1+2 M103 literal text");
					assert.notOk(cellAt("M104").getFormulaParsed(), "CSE -1+2 M104 no formula");
					assert.strictEqual(cellAt("M104").getValueWithoutFormat(), "-1+2", "CSE -1+2 M104 literal text");
					assert.strictEqual(ws.formulaArrayLink, null, "CSE -1+2 clears formulaArrayLink");

					ws.getRange2("M103:O105").cleanAll();
					saveEdit("M103", "M103:M104", "=1+1", { ctrlKey: true, shiftKey: true });
					assert.deepEqual(errors, [], "setup second CSE array formula errors");
					ws.getRange2("M103").setNumFormat("@");
					saveEdit("M103", "M103", "=1+2", { ctrlKey: true, shiftKey: false });
					assert.deepEqual(errors, [], "plain Ctrl+Enter on @ array cell errors");
					assert.notOk(cellAt("M103").getFormulaParsed(), "plain Ctrl+Enter on @ array cell preserves M103 as text");
					assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=1+2", "plain Ctrl+Enter on @ array cell M103 text");
					assert.ok(cellAt("M104").getFormulaParsed(), "plain Ctrl+Enter on @ array cell updates M104 General cell");
					assert.strictEqual(cellAt("M104").getFormulaParsed().getFormulaRaw(), "1+2", "plain Ctrl+Enter on @ array cell M104 formula");
					assert.strictEqual(cellAt("M104").number, 3, "plain Ctrl+Enter on @ array cell M104 value");

					ws.getRange2("M103:O105").cleanAll();
					saveEdit("M103", "M103", "=1+1", { ctrlKey: true, shiftKey: true });
					assert.deepEqual(errors, [], "setup 1x1 CSE array formula errors");
					assert.ok(cellAt("M103").getFormulaParsed()?.ref?.isOneCell(), "setup 1x1 CSE has one-cell ref");
					ws.getRange2("M103").setNumFormat("@");
					saveEdit("M103", "M103", "=1+", { ctrlKey: true, shiftKey: false });
					assert.deepEqual(errors, [], "Ctrl+Enter on 1x1 CSE @ cell errors");
					assert.notOk(cellAt("M103").getFormulaParsed(), "Ctrl+Enter on 1x1 CSE @ cell keeps text");
					assert.strictEqual(cellAt("M103").getValueWithoutFormat(), "=1+", "Ctrl+Enter on 1x1 CSE @ cell stores verbatim text");
				} finally {
					wb.handlers.remove("asc_onError", onError);
					ws.getRange2("M103:N104").unmerge();
					ws.getRange2("L103:O105").cleanAll();
					ws.getRange2("P107:Q110").cleanAll();
					ws.getRange2("108:108").cleanAll();
					ws.getRange2("Q:Q").cleanAll();
					ws.formulaArrayLink = null;
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					AscCommonExcel.g_ActiveCell = oldActiveCell;
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("Conditional formatting number format does not alter text-format formula parsing", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const oldActiveCell = AscCommonExcel.g_ActiveCell ? AscCommonExcel.g_ActiveCell.clone() : AscCommonExcel.g_ActiveCell;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const errors = [];
				const onError = id => errors.push(id);
				wb.handlers.add("asc_onError", onError);
				const addedRuleIds = [];

				function addCfNumFormatRule(location, numFormat) {
					const dxf = new Asc.asc_CellXfs();
					dxf.asc_setNumFormatInfo(numFormat);
					const rule = new AscCommonExcel.CConditionalFormattingRule();
					rule.asc_setType(Asc.c_oAscCFType.expression);
					rule.asc_setLocation(location);
					rule.asc_setValue1("=TRUE");
					rule.asc_setDxf(dxf);
					ws.addCFRule(rule);
					ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange(rule.ranges));
					addedRuleIds.push(rule.id);
					return rule;
				}

				function removeCfRule(rule) {
					ws.deleteCFRule(rule.id);
					const idx = addedRuleIds.indexOf(rule.id);
					if (idx !== -1) {
						addedRuleIds.splice(idx, 1);
					}
				}

				function saveEdit(addr, text) {
					errors.length = 0;
					const range = ws.getRange2(addr);
					wsView.setSelection(range.bbox);
					AscCommonExcel.g_ActiveCell = range.bbox.clone();
					const flags = wsView._getCellFlags(range.bbox.c1, range.bbox.r1);
					const fragments = range.getValueForEdit2();
					fragments[0].setFragmentText(text);
					wsView._saveCellValueAfterEdit(range, fragments, flags, null, null);
					return getCell(ws, range.bbox.r1, range.bbox.c1);
				}

				try {
					AscCommonExcel.bIsSupportDynamicArrays = true;

					// Counterexample A: General cell with active CF rule setting dxf.num = "@"
					ws.getRange2("M103").cleanAll();
					const cfTextRule = addCfNumFormatRule("$M$103:$M$103", "@");
					assert.true(ws.getRange2("M103").getNumFormat().isTextFormat(), "CF dxf.num=@ is active on General cell");
					const generalCell = saveEdit("M103", "=1+1");
					assert.deepEqual(errors, [], "General cell with CF @ errors");
					assert.ok(generalCell.getFormulaParsed(), "General cell with CF @ parses formula");
					assert.strictEqual(generalCell.getFormulaParsed()?.getFormulaRaw(), "1+1", "General cell with CF @ formula raw");
					assert.strictEqual(generalCell.number, 2, "General cell with CF @ evaluates to 2");
					removeCfRule(cfTextRule);

					// Counterexample B: @-formatted cell with active CF rule setting dxf.num = "0.00"
					ws.getRange2("M103").cleanAll();
					ws.getRange2("M103").setNumFormat("@");
					const cfNumRule = addCfNumFormatRule("$M$103:$M$103", "0.00");
					assert.false(ws.getRange2("M103").getNumFormat().isTextFormat(), "CF dxf.num=0.00 overrides compiled numFormat on @ cell");
					const textCell = saveEdit("M103", "=1+");
					assert.deepEqual(errors, [], "@ cell with CF 0.00 errors");
					assert.notOk(textCell.getFormulaParsed(), "@ cell with CF 0.00 keeps literal text");
					assert.strictEqual(textCell.getValueWithoutFormat(), "=1+", "@ cell with CF 0.00 stores verbatim text");
					removeCfRule(cfNumRule);
					// Multi-section numeric format with text 4th section still parses formulas
					ws.getRange2("M103").cleanAll();
					ws.getRange2("M103").setNumFormat("0;-0;0;@");
					const multiSecCell = saveEdit("M103", "=1+1");
					assert.deepEqual(errors, [], "0;-0;0;@ format errors");
					assert.ok(multiSecCell.getFormulaParsed(), "0;-0;0;@ format parses formula");
					assert.strictEqual(multiSecCell.number, 2, "0;-0;0;@ format evaluates to 2");

					// ctrlEnterWithDynamicArray ignores CF number format overrides on individual cells
					ws.getRange2("M103:N104").cleanAll();
					ws.getRange2("N103").setNumFormat("@");
					const cfDynTextRule = addCfNumFormatRule("$M$103:$M$103", "@");
					const cfDynNumRule = addCfNumFormatRule("$N$103:$N$103", "0.00");
					const dynActive = ws.getRange2("M103");
					const dynSel = ws.getRange2("M103:N103");
					wsView.setSelection(dynSel.bbox);
					AscCommonExcel.g_ActiveCell = dynActive.bbox.clone();
					const dynFlags = wsView._getCellFlags(dynActive.bbox.c1, dynActive.bbox.r1);
					dynFlags.ctrlKey = true;
					const dynFragments = dynActive.getValueForEdit2();
					dynFragments[0].setFragmentText("=SEQUENCE(2,1");
					errors.length = 0;
					wsView._saveCellValueAfterEdit(dynActive, dynFragments, dynFlags, null, null);
					assert.deepEqual(errors, [], "Ctrl+Enter dynamic array with CF overrides errors");
					assert.strictEqual(getCell(ws, 102, 12).number, 1, "General cell with CF @ spills M103=1");
					assert.strictEqual(getCell(ws, 103, 12).number, 2, "General cell with CF @ spills M104=2");
					assert.notOk(getCell(ws, 102, 13).getFormulaParsed(), "@ cell with CF 0.00 stays text in Ctrl+Enter");
					assert.strictEqual(getCell(ws, 102, 13).getValueWithoutFormat(), "=SEQUENCE(2,1", "@ cell with CF 0.00 keeps verbatim text");
					assert.strictEqual(getCell(ws, 103, 13).getValueWithoutFormat(), "", "@ cell with CF 0.00 does not spill");
					removeCfRule(cfDynNumRule);
					removeCfRule(cfDynTextRule);
					ws.getRange2("M103:N104").cleanAll();

					// Row and column @ formats are preserved on empty cells
					ws.getRange2("108:108").setNumFormat("@");
					const rowTextCell = saveEdit("P108", "=1+");
					assert.deepEqual(errors, [], "row @ format errors");
					assert.notOk(rowTextCell.getFormulaParsed(), "row @ format skips formula parsing");
					assert.strictEqual(rowTextCell.getValueWithoutFormat(), "=1+", "row @ format stores verbatim text");

					ws.getRange2("Q:Q").setNumFormat("@");
					const colTextCell = saveEdit("Q109", "=1+");
					assert.deepEqual(errors, [], "column @ format errors");
					assert.notOk(colTextCell.getFormulaParsed(), "column @ format skips formula parsing");
					assert.strictEqual(colTextCell.getValueWithoutFormat(), "=1+", "column @ format stores verbatim text");
				} finally {
					while (addedRuleIds.length > 0) {
						ws.deleteCFRule(addedRuleIds.pop());
					}
					wb.handlers.remove("asc_onError", onError);
					ws.getRange2("M103:N104").cleanAll();
					ws.getRange2("108:108").cleanAll();
					ws.getRange2("Q:Q").cleanAll();
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					AscCommonExcel.g_ActiveCell = oldActiveCell;
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("Text-formatted PivotTable cell rejects formula edits with FormulaInPivotFieldName", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const oldActiveCell = AscCommonExcel.g_ActiveCell ? AscCommonExcel.g_ActiveCell.clone() : AscCommonExcel.g_ActiveCell;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const errors = [];
				const onError = id => errors.push(id);
				api.handlers.add("asc_onError", onError);

				let pivot = null;
				try {
					AscCommonExcel.bIsSupportDynamicArrays = true;
					ws.getRange2("L112:Q120").cleanAll();
					ws.getRange2("L112").setValue("Category");
					ws.getRange2("M112").setValue("Amount");
					ws.getRange2("L113").setValue("Alpha");
					ws.getRange2("M113").setValue("10");
					ws.getRange2("L114").setValue("Beta");
					ws.getRange2("M114").setValue("20");

					const dataRef = ws.getName() + "!L112:M114";
					const reportRange = AscCommonExcel.g_oRangeCache.getAscRange("O112");
					pivot = api._asc_insertPivot(wb, dataRef, ws, reportRange);
					pivot.asc_addRowField(api, 0);
					pivot.asc_addDataField(api, 1);

					const headerRange = ws.getRange2("O112");
					assert.ok(ws.getPivotTable(headerRange.bbox.c1, headerRange.bbox.r1), "O112 belongs to PivotTable");
					assert.true(pivot.canEditCell(headerRange.bbox), "O112 is editable in PivotTable");
					const initialCaption = getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat();

					headerRange.setNumFormat("@");
					assert.strictEqual(headerRange.getCompiledStyleCustom(false, true, false).num.getFormat(), "@", "O112 has @ number format");

					function editPivotCell(text) {
						errors.length = 0;
						wsView.setSelection(headerRange.bbox);
						AscCommonExcel.g_ActiveCell = headerRange.bbox.clone();
						const flags = wsView._getCellFlags(headerRange.bbox.c1, headerRange.bbox.r1);
						const fragments = headerRange.getValueForEdit2();
						fragments[0].setFragmentText(text);
						const isFormulaEdit = text.startsWith("=") || text.startsWith("-") || text.startsWith("+");
						if (isFormulaEdit) {
							ws.cloneSelection(true, null);
							assert.strictEqual(ws.selectionRange, null, "formula edit mode clears ws.selectionRange before save for " + text);
						}
						try {
							return wsView._saveCellValueAfterEdit(headerRange, fragments, flags, false, false);
						} finally {
							if (isFormulaEdit && ws.copySelection) {
								ws.cloneSelection(false);
							}
						}
					}

					editPivotCell("=1+1");
					assert.deepEqual(errors, [Asc.c_oAscError.ID.FormulaInPivotFieldName], "=1+1 emits FormulaInPivotFieldName on @ PivotTable cell");
					assert.strictEqual(getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat(), initialCaption, "=1+1 does not rename PivotTable header");

					editPivotCell("=ROUND((1),2");
					assert.deepEqual(errors, [Asc.c_oAscError.ID.FormulaInPivotFieldName], "unclosed =ROUND((1),2 emits FormulaInPivotFieldName on @ PivotTable cell");
					assert.strictEqual(getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat(), initialCaption, "unclosed =ROUND((1),2 does not rename PivotTable header");

					editPivotCell("=1+");
					assert.deepEqual(errors, [Asc.c_oAscError.ID.FrmlOperandExpected], "=1+ emits FrmlOperandExpected on @ PivotTable cell");
					assert.strictEqual(getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat(), initialCaption, "=1+ does not rename PivotTable header");

					editPivotCell("RenamedHeader");
					assert.deepEqual(errors, [], "plain text edit has no error");
					assert.strictEqual(getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat(), "RenamedHeader", "plain text renames @ PivotTable header");

					for (const [format, literalCaption] of [["@", "-1+2"], ["[Red]@", "-2+3"]]) {
						headerRange.setNumFormat(format);
						assert.strictEqual(headerRange.getCompiledStyleCustom(false, true, false).num.getFormat(), format, "O112 has " + format + " format before =1+1");
						const captionBefore = getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat();
						editPivotCell("=1+1");
						assert.deepEqual(errors, [Asc.c_oAscError.ID.FormulaInPivotFieldName], "=1+1 emits FormulaInPivotFieldName on " + format + " PivotTable cell");
						assert.strictEqual(getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat(), captionBefore, "=1+1 does not rename " + format + " PivotTable header");

						headerRange.setNumFormat(format);
						assert.strictEqual(headerRange.getCompiledStyleCustom(false, true, false).num.getFormat(), format, "O112 retains " + format + " format before " + literalCaption + " edit");
						editPivotCell(literalCaption);
						assert.deepEqual(errors, [], literalCaption + " on " + format + " PivotTable cell has no error");
						assert.strictEqual(getCell(ws, headerRange.bbox.r1, headerRange.bbox.c1).getValueWithoutFormat(), literalCaption, literalCaption + " on " + format + " PivotTable cell is treated as literal caption");
					}

					const pivotRange = pivot.getRange();
					const outsideRange = ws.getRange2("L112");

					wsView.setSelection(outsideRange.bbox);
					ws.cloneSelection(true, null);
					assert.strictEqual(ws.selectionRange, null, "null temporary selection before updateSelection");
					pivot.updateSelection(wsView);
					assert.strictEqual(ws.selectionRange, null, "updateSelection preserves null temporary selection");
					ws.cloneSelection(false);
					assert.strictEqual(ws.selectionRange.activeCell.col, pivotRange.c1, "restored activeCell col matches pivot origin after null-selection updateSelection");
					assert.strictEqual(ws.selectionRange.activeCell.row, pivotRange.r1, "restored activeCell row matches pivot origin after null-selection updateSelection");
					assert.strictEqual(ws.selectionRange.ranges[0].c1, pivotRange.c1, "restored range c1 matches pivot origin");
					assert.strictEqual(ws.selectionRange.ranges[0].r1, pivotRange.r1, "restored range r1 matches pivot origin");

					const tempRefRange = new Asc.Range(12, 112, 12, 112);
					wsView.setSelection(outsideRange.bbox);
					ws.cloneSelection(true, tempRefRange);
					pivot.updateSelection(wsView);
					assert.strictEqual(ws.copySelection.activeCell.col, pivotRange.c1, "copySelection activeCell col moves to pivot origin when both selections are non-null");
					assert.strictEqual(ws.copySelection.activeCell.row, pivotRange.r1, "copySelection activeCell row moves to pivot origin when both selections are non-null");
					assert.strictEqual(ws.copySelection.ranges[0].c1, pivotRange.c1, "copySelection range c1 moves to pivot origin");
					assert.strictEqual(ws.copySelection.ranges[0].r1, pivotRange.r1, "copySelection range r1 moves to pivot origin");
					assert.strictEqual(ws.selectionRange.activeCell.col, 12, "updateSelection preserves temporary selectionRange activeCell col");
					assert.strictEqual(ws.selectionRange.activeCell.row, 112, "updateSelection preserves temporary selectionRange activeCell row");
					assert.true(ws.selectionRange.ranges[0].isEqual(tempRefRange), "updateSelection does not clobber temporary selectionRange");
					ws.cloneSelection(false);
					assert.strictEqual(ws.selectionRange.activeCell.col, pivotRange.c1, "restored activeCell col matches pivot origin after non-null updateSelection");
					assert.strictEqual(ws.selectionRange.activeCell.row, pivotRange.r1, "restored activeCell row matches pivot origin after non-null updateSelection");

					assert.ok(pivotRange.c2 > pivotRange.c1 || pivotRange.r2 > pivotRange.r1, "pivot table spans beyond its origin cell");
					const insidePivotCell = new Asc.Range(pivotRange.c2, pivotRange.r2, pivotRange.c2, pivotRange.r2);
					wsView.setSelection(insidePivotCell);
					ws.cloneSelection(true, outsideRange.bbox);
					pivot.updateSelection(wsView);
					assert.strictEqual(ws.copySelection.activeCell.col, pivotRange.c2, "updateSelection keeps inside-pivot copySelection col with outside temporary ref");
					assert.strictEqual(ws.copySelection.activeCell.row, pivotRange.r2, "updateSelection keeps inside-pivot copySelection row with outside temporary ref");
					assert.true(ws.selectionRange.ranges[0].isEqual(outsideRange.bbox), "updateSelection keeps outside temporary ref selectionRange untouched");
					ws.cloneSelection(false);

					wsView.setSelection(insidePivotCell);
					ws.cloneSelection(true, null);
					pivot.updateSelection(wsView);
					assert.strictEqual(ws.copySelection.activeCell.col, pivotRange.c2, "updateSelection keeps inside-pivot copySelection col when selectionRange is null");
					assert.strictEqual(ws.copySelection.activeCell.row, pivotRange.r2, "updateSelection keeps inside-pivot copySelection row when selectionRange is null");
					assert.strictEqual(ws.selectionRange, null, "updateSelection keeps null selectionRange when inside pivot");
					ws.cloneSelection(false);

					const prevPivotSel = ws.selectionRange;
					try {
						ws.selectionRange = null;
						ws.copySelection = null;
						pivot.updateSelection(wsView);
						assert.strictEqual(ws.selectionRange, null, "updateSelection early-returns cleanly with null selectionRange");
						assert.strictEqual(ws.copySelection, null, "updateSelection early-returns cleanly with null copySelection");
					} finally {
						ws.selectionRange = prevPivotSel;
					}

					const hasOwnGetRowHeight = Object.prototype.hasOwnProperty.call(wsView, "_getRowHeight");
					const prevGetRowHeight = wsView._getRowHeight;
					const prevAsyncOperations = wsView.asyncOperations;
					try {
						wsView._getRowHeight = () => 20;
						wsView.setSelection(ws.getRange2("M113:M114").bbox);
						ws.cloneSelection(true, null);
						let mathInfo = null;
						wsView.getSelectionMathInfo(info => {
							mathInfo = info;
						});
						assert.ok(mathInfo, "getSelectionMathInfo invokes callback with null selectionRange");
						assert.strictEqual(mathInfo.count, 2, "getSelectionMathInfo counts 2 cells via copySelection");
						assert.strictEqual(mathInfo.countNumbers, 2, "getSelectionMathInfo counts 2 numeric cells via copySelection");
						assert.strictEqual(mathInfo.sum, "30", "getSelectionMathInfo computes formatted sum via copySelection activeCell");
						ws.cloneSelection(false);

						const prevMathSel = ws.selectionRange;
						try {
							ws.selectionRange = null;
							ws.copySelection = null;
							let emptyCbInfo = null;
							const emptyWithCb = wsView.getSelectionMathInfo(info => {
								emptyCbInfo = info;
							});
							assert.ok(emptyCbInfo, "getSelectionMathInfo invokes callback when both selections are null");
							assert.strictEqual(emptyCbInfo.count, 0, "null-selection callback receives empty mathInfo");
							assert.strictEqual(emptyWithCb.count, 0, "null-selection call with callback returns empty mathInfo");
							const emptyNoCb = wsView.getSelectionMathInfo();
							assert.strictEqual(emptyNoCb.count, 0, "null-selection call without callback returns empty mathInfo");
						} finally {
							ws.selectionRange = prevMathSel;
						}

						const largeRange = ws.getRange2("M:O");
						wsView.setSelection(largeRange.bbox);
						ws.cloneSelection(true, null);
						assert.ok(ws.copySelection.getSize() > 3000000, "M:O copySelection exceeds large-area threshold");
						let asyncMathInfo = null;
						wsView.getSelectionMathInfo(info => {
							asyncMathInfo = info;
						});
						assert.strictEqual(asyncMathInfo, null, "large-area getSelectionMathInfo defers result asynchronously");
						const asyncOp = wsView.asyncOperations && wsView.asyncOperations[0];
						assert.ok(asyncOp && asyncOp.timer !== null, "large-area getSelectionMathInfo schedules async operation");
						assert.true(asyncOp.props.ranges[0].isEqual(largeRange.bbox), "async mathInfo clones large copySelection range");
						asyncOp.stop();
						do {
							asyncOp.continueAction();
							asyncOp.stop();
						} while (asyncOp.checkContinue());
						assert.ok(asyncMathInfo, "async mathInfo delivers result after driving operation");
						assert.ok(asyncMathInfo.count >= 2, "async mathInfo counts populated cells in M:O");
						assert.strictEqual(asyncMathInfo.sum, "30", "async mathInfo computes formatted sum for M:O via copySelection");
					} finally {
						if (wsView.asyncOperations) {
							for (const key of Object.keys(wsView.asyncOperations)) {
								const op = wsView.asyncOperations[key];
								if (op) {
									op.stop();
									op.clear();
								}
							}
						}
						wsView.asyncOperations = prevAsyncOperations;
						if (ws.copySelection) {
							ws.cloneSelection(false);
						}
						if (hasOwnGetRowHeight) {
							wsView._getRowHeight = prevGetRowHeight;
						} else {
							delete wsView._getRowHeight;
						}
					}

					const mergedRange = ws.getRange2("L118:M119");
					const mergedTopLeft = ws.getRange2("L118");
					try {
						mergedRange.merge();
						wsView.setSelection(outsideRange.bbox);
						ws.cloneSelection(true, null);
						wsView.setSelection(mergedTopLeft.bbox);
						assert.strictEqual(ws.selectionRange, null, "merged setSelection preserves null temporary selection");
						ws.cloneSelection(false);
						assert.true(ws.selectionRange.ranges[0].isEqual(mergedRange.bbox), "merged setSelection expands copySelection to full merged range when selectionRange is null");

						wsView.setSelection(outsideRange.bbox);
						ws.cloneSelection(true, tempRefRange);
						wsView.setSelection(mergedTopLeft.bbox);
						assert.true(ws.selectionRange.ranges[0].isEqual(mergedRange.bbox), "merged setSelection expands temporary selectionRange to full merged range");
						assert.true(ws.copySelection.ranges[0].isEqual(outsideRange.bbox), "merged setSelection keeps copySelection intact when both selections are non-null");
						ws.cloneSelection(false);
						assert.true(ws.selectionRange.ranges[0].isEqual(outsideRange.bbox), "cloneSelection(false) restores intact copySelection after temporary setSelection");

						wsView.setSelection(outsideRange.bbox);
						ws.cloneSelection(true, tempRefRange);
						wsView.setSelection([]);
						assert.true(ws.selectionRange.ranges[0].isEqual(tempRefRange), "empty setSelection([]) does not clobber temporary selectionRange");
						assert.true(ws.copySelection.ranges[0].isEqual(outsideRange.bbox), "empty setSelection([]) does not clobber copySelection");
						ws.cloneSelection(false);
						assert.true(ws.selectionRange.ranges[0].isEqual(outsideRange.bbox), "cloneSelection(false) restores copySelection after empty setSelection([])");

						const prevSetSel = ws.selectionRange;
						try {
							ws.selectionRange = null;
							ws.copySelection = null;
							wsView.setSelection(mergedTopLeft.bbox);
							assert.strictEqual(ws.selectionRange, null, "setSelection early-returns cleanly with null selectionRange");
							assert.strictEqual(ws.copySelection, null, "setSelection early-returns cleanly with null copySelection");
						} finally {
							ws.selectionRange = prevSetSel;
						}

						const multiRangeA = ws.getRange2("L112");
						const multiRangeB = ws.getRange2("M113");
						wsView.setSelection(outsideRange.bbox);
						ws.cloneSelection(true, null);
						wsView.setSelection([multiRangeA, multiRangeB]);
						assert.strictEqual(ws.selectionRange, null, "multi-range setSelection keeps selectionRange null");
						assert.strictEqual(ws.copySelection.ranges.length, 2, "multi-range setSelection populates two ranges in copySelection");
						assert.true(ws.copySelection.ranges[0].isEqual(multiRangeA.bbox), "multi-range copySelection[0] matches L112");
						assert.true(ws.copySelection.ranges[1].isEqual(multiRangeB.bbox), "multi-range copySelection[1] matches M113");
						ws.cloneSelection(false);
						assert.strictEqual(ws.selectionRange.ranges.length, 2, "restored multi-range selection has two ranges");
						assert.true(ws.selectionRange.ranges[0].isEqual(multiRangeA.bbox), "restored multi-range[0] matches L112");
						assert.true(ws.selectionRange.ranges[1].isEqual(multiRangeB.bbox), "restored multi-range[1] matches M113");
					} finally {
						mergedRange.unmerge();
					}
				} finally {
					api.handlers.remove("asc_onError", onError);
					if (pivot) {
						ws.deletePivotTable(pivot.Get_Id());
					}
					ws.getRange2("L118:M119").unmerge();
					ws.getRange2("L112:Q120").cleanAll();
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					AscCommonExcel.g_ActiveCell = oldActiveCell;
					if (ws.copySelection) {
						ws.cloneSelection(false);
					}
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("MacrosAddData records expected formula text for manual and array edits", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const dynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
				const oldActiveCell = AscCommonExcel.g_ActiveCell ? AscCommonExcel.g_ActiveCell.clone() : AscCommonExcel.g_ActiveCell;
				const selection = ws.getSelection().ranges.map(r => AscCommonExcel.Range.prototype.createFromBBox(ws, r.clone()));
				const hasOwnMacrosAddData = Object.prototype.hasOwnProperty.call(wsView.workbook, "MacrosAddData");
				const origMacrosAddData = wsView.workbook.MacrosAddData;
				const recorded = [];
				wsView.workbook.MacrosAddData = function (desc, data) {
					recorded.push({ desc, data });
					return origMacrosAddData.apply(this, arguments);
				};

				function saveEdit(activeAddr, selAddr, text, opts) {
					recorded.length = 0;
					const activeRange = ws.getRange2(activeAddr);
					const selRange = ws.getRange2(selAddr);
					wsView.setSelection(selRange.bbox);
					AscCommonExcel.g_ActiveCell = activeRange.bbox.clone();
					const flags = wsView._getCellFlags(activeRange.bbox.c1, activeRange.bbox.r1);
					if (opts && opts.ctrlKey) {
						flags.ctrlKey = true;
					}
					if (opts && opts.shiftKey) {
						flags.shiftKey = true;
					}
					const fragments = activeRange.getValueForEdit2();
					fragments[0].setFragmentText(text);
					wsView._saveCellValueAfterEdit(activeRange, fragments, flags, null, null);
					return recorded.slice();
				}

				try {
					AscCommonExcel.bIsSupportDynamicArrays = true;
					ws.getRange2("M105:N106").cleanAll();
					ws.getRange2("N105").setValue("10");
					ws.getRange2("N106").setValue("20");

					const unclosedEq = saveEdit("M105", "M105", "=ROUND((1),2");
					assert.deepEqual(unclosedEq, [{
						desc: AscDFH.historydescription_Spreadsheet_SetCellValue,
						data: "=ROUND((1),2"
					}], "Enter =ROUND((1),2 records verbatim valText");

					ws.getRange2("M105").cleanAll();
					const unclosedMinus = saveEdit("M105", "M105", "-ROUND((1),2");
					assert.deepEqual(unclosedMinus, [{
						desc: AscDFH.historydescription_Spreadsheet_SetCellValue,
						data: "=-ROUND((1),2"
					}], "Enter -ROUND((1),2 records =-ROUND((1),2");

					ws.getRange2("M105").cleanAll();
					const withAt = saveEdit("M105", "M105", "=SUM(@N105:N106");
					assert.deepEqual(withAt, [{
						desc: AscDFH.historydescription_Spreadsheet_SetCellValue,
						data: "=SUM(SINGLE(N105:N106))"
					}], "Enter =SUM(@N105:N106 records rewritten SINGLE formula");

					ws.getRange2("M105:M106").cleanAll();
					const cseMinus = saveEdit("M105", "M105:M106", "-1+2", { ctrlKey: true, shiftKey: true });
					assert.deepEqual(cseMinus, [{
						desc: AscDFH.historydescription_Spreadsheet_SetCellFormula,
						data: "=-1+2"
					}], "Ctrl+Shift+Enter -1+2 records SetCellFormula with = prefix");

					ws.getRange2("M105:M106").cleanAll();
					const cseUnclosed = saveEdit("M105", "M105:M106", "=ROUND((1),2", { ctrlKey: true, shiftKey: true });
					assert.deepEqual(cseUnclosed, [{
						desc: AscDFH.historydescription_Spreadsheet_SetCellFormula,
						data: "=ROUND((1),2"
					}], "Ctrl+Shift+Enter =ROUND((1),2 records SetCellFormula with verbatim valText");
				} finally {
					if (hasOwnMacrosAddData) {
						wsView.workbook.MacrosAddData = origMacrosAddData;
					} else {
						delete wsView.workbook.MacrosAddData;
					}
					ws.getRange2("M105:N106").cleanAll();
					ws.formulaArrayLink = null;
					AscCommonExcel.bIsSupportDynamicArrays = dynamicArrays;
					AscCommonExcel.g_ActiveCell = oldActiveCell;
					wsView.setSelection(selection);
				}
			}, this);
		});

		QUnit.test("getDefinedNamesWB excludes unparsed and error-ref names while keeping lazy valid names", function (assert) {
			AscFormat.ExecuteNoHistory(function () {
				const prevR1C1 = AscCommonExcel.g_R1C1Mode;
				const created = [];
				try {
					const sheetName = ws.getName();
					created.push(wb.dependencyFormulas.addDefName("TestBadSyntaxName", sheetName + "!A1+?", null, false));
					const unclosedName = wb.dependencyFormulas.addDefName("TestUnclosedName", "ROUND((1),2", null, false);
					created.push(unclosedName);
					created.push(wb.dependencyFormulas.addDefName("TestRefErrorName", "#REF!", null, false));
					created.push(wb.dependencyFormulas.addDefName("TestSheetValidName", sheetName + "!$A$2", ws.getId(), false));
					const sheetBrokenName = wb.dependencyFormulas.addDefNameOpen("TestSheetBrokenName", "ROUND((1),2", ws.getIndex(), false, undefined);
					created.push(sheetBrokenName);
					sheetBrokenName.setRef(sheetBrokenName.ref, true, false, true);

					const lazyDefName = wb.dependencyFormulas.addDefNameOpen("TestLazyValidName", sheetName + "!$A$1", -1, false, undefined);
					created.push(lazyDefName);
					lazyDefName.setRef(lazyDefName.ref, true, false, true);
					assert.ok(lazyDefName.parsedRef, "TestLazyValidName has parsedRef");
					assert.strictEqual(lazyDefName.parsedRef.isParsed, false, "TestLazyValidName is unparsed before querying");

					const lazyRefError = wb.dependencyFormulas.addDefNameOpen("TestLazyRefErrorName", "#REF!", -1, false, undefined);
					created.push(lazyRefError);
					lazyRefError.setRef(lazyRefError.ref, true, false, true);
					assert.ok(lazyRefError.parsedRef, "TestLazyRefErrorName has parsedRef");
					assert.strictEqual(lazyRefError.parsedRef.isParsed, false, "TestLazyRefErrorName is unparsed before querying");

					AscCommonExcel.g_R1C1Mode = true;
					for (const [label, listType] of [
						["All", Asc.c_oAscGetDefinedNamesList.All],
						["WorksheetWorkbook", Asc.c_oAscGetDefinedNamesList.WorksheetWorkbook],
						["Worksheet", Asc.c_oAscGetDefinedNamesList.Worksheet]
					]) {
						const filteredNames = wb.getDefinedNamesWB(listType, false, true).map(item => item.asc_getName());
						assert.strictEqual(AscCommonExcel.g_R1C1Mode, true, label + " getDefinedNamesWB preserves g_R1C1Mode");
						assert.ok(filteredNames.includes("TestLazyValidName"), label + " filtered list includes TestLazyValidName");
						assert.ok(filteredNames.includes("TestSheetValidName"), label + " filtered list includes TestSheetValidName");
						assert.strictEqual(lazyDefName.parsedRef.isParsed, true, label + " filtered list parses TestLazyValidName");
						assert.strictEqual(lazyRefError.parsedRef.isParsed, true, label + " filtered list parses TestLazyRefErrorName");
						assert.notOk(filteredNames.includes("TestBadSyntaxName"), label + " filtered list excludes TestBadSyntaxName");
						assert.notOk(filteredNames.includes("TestUnclosedName"), label + " filtered list excludes TestUnclosedName");
						assert.notOk(filteredNames.includes("TestRefErrorName"), label + " filtered list excludes TestRefErrorName");
						assert.notOk(filteredNames.includes("TestLazyRefErrorName"), label + " filtered list excludes TestLazyRefErrorName");
						assert.notOk(filteredNames.includes("TestSheetBrokenName"), label + " filtered list excludes TestSheetBrokenName");
					}
					assert.strictEqual(unclosedName.getRef(), "ROUND((1),2", "unclosed defined name preserves verbatim ref after getDefinedNamesWB");

					const unfilteredNames = wb.getDefinedNamesWB(Asc.c_oAscGetDefinedNamesList.All, false, false).map(item => item.asc_getName());
					for (const name of ["TestBadSyntaxName", "TestUnclosedName", "TestRefErrorName", "TestLazyValidName", "TestLazyRefErrorName", "TestSheetValidName", "TestSheetBrokenName"]) {
						assert.ok(unfilteredNames.includes(name), "unfiltered list includes " + name);
					}
				} finally {
					AscCommonExcel.g_R1C1Mode = prevR1C1;
					for (const defName of created) {
						wb.dependencyFormulas.removeDefName(defName.sheetId, defName.name);
					}
				}
			}, this);
		});
	});
});
