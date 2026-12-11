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

"use strict";

$(function () {
	QUnit.module("Word Copy/Paste Tests");

	let logicDocument = AscTest.CreateLogicDocument();
	AscTest.Editor.WordControl.m_oDrawingDocument.m_oLogicDocument =
		logicDocument;
	AscTest.Editor.WordControl.m_oLogicDocument = logicDocument;

	// -------------------------------------------------------------------------
	// Helpers
	// -------------------------------------------------------------------------
	const charWidth = AscTest.CharWidth * AscTest.FontSize;
	const L_FIELD = 20 * charWidth;
	const R_FIELD = 30 * charWidth;
	const PAGE_W = 150 * charWidth;
	function initDocument() {
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());

		let sectPr = AscTest.GetFinalSection();
		sectPr.SetPageSize(PAGE_W, 1000);
		sectPr.SetPageMargins(L_FIELD, 50, R_FIELD, 50);
	}
	const oldPrepeare_recursive = AscCommon.PasteProcessor.prototype._Prepeare_recursive;

	AscCommon.PasteProcessor.prototype._Prepeare_recursive = function () {};

	AscCommon.g_font_loader.CheckFontsNeedLoading = function () {};

	QUnit.test('Test: "callback tests paste plain text"', function (assert) {
		initDocument();

		let done = assert.async();
		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.Text,
			"test",
			undefined,
			undefined,
			undefined,
			function (success) {
				assert.ok(success);
				done();
			}
		);
	});

	QUnit.test('Test: "callback tests paste HTML"', function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "test HTML content";
		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
			undefined,
			undefined,
			undefined,
			function (success) {
				assert.ok(success);
				done();
			}
		);
	});

	QUnit.test(
		'Test: "callback tests paste Internal format"',
		function (assert) {
			initDocument();

			let done = assert.async();
			let binaryData = "";
			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.Internal,
				binaryData,
				undefined,
				undefined,
				undefined,
				function () {
					assert.ok(true);
					done();
				}
			);
		}
	);

	let defJsonBorders = {
		bottom: {
			color: { auto: false, r: 0, g: 0, b: 0 },
			sz: 4,
			space: 0,
			value: "none",
		},
		left: {
			color: { auto: false, r: 0, g: 0, b: 0 },
			sz: 4,
			space: 0,
			value: "none",
		},
		right: {
			color: { auto: false, r: 0, g: 0, b: 0 },
			sz: 4,
			space: 0,
			value: "none",
		},
		top: {
			color: { auto: false, r: 0, g: 0, b: 0 },
			sz: 4,
			space: 0,
			value: "none",
		},
	}
	
	QUnit.test('Test: "copy HTML with JSON verification"', function (assert) {
		initDocument();

		let done = assert.async();

		// Create an HTML element to simulate copying
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "<p>Test HTML content</p>";

		// Simulate pasting the HTML content into the document
		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
			undefined,
			undefined,
			undefined,
			function () {}
		);

		const result = ToJsonString(logicDocument);

		const expected = {
			type: "document",
			textPr: "Test HTML content\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Test HTML content"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};

		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"HTML content should match expected JSON format"
		);

		done();
	});

	QUnit.test('Test: "copy complex HTML with JSON verification"', function (assert) {
			initDocument();

			let done = assert.async();

			// Create a complex HTML element to simulate copying
			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = `
								<div>
								  <h1 style="color: red;">Title</h1>
								  <p>Paragraph with <strong>bold</strong> and <em>italic</em> text.</p>
								  <ul>
									<li>List item 1</li>
									<li>List item 2</li>
								  </ul>
								</div>
							  `;

			// Simulate pasting the HTML content into the document
			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement,
				undefined,
				undefined,
				undefined,
				function () {}
			);

			const result = ToJsonString(logicDocument);

			const expected = {
				type: "document",
				textPr: "Title\r\nParagraph with bold and italic text.\r\n·\tList item 1\r\nList item 2\r\n",
				content: [
					{
						bFromDocument: true,
						pPr: {
							pBdr: defJsonBorders,
							bFromDocument: true,
							type: "paraPr",
							pStyle: "139",
						},
						rPr: { bFromDocument: true, type: "textPr" },
						content: [
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: ["Title"],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "run",
							},
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: [],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "endRun",
							},
						],
						changes: [],
						type: "paragraph",
					},
					{
						bFromDocument: true,
						pPr: {
							pBdr: defJsonBorders,
							bFromDocument: true,
							type: "paraPr",
						},
						rPr: { bFromDocument: true, type: "textPr" },
						content: [
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: [
									"Paragraph with bold and italic text.",
								],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "run",
							},
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: [],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "endRun",
							},
						],
						changes: [],
						type: "paragraph",
					},
					{
						bFromDocument: true,
						pPr: {
							numPr: { ilvl: 0, numId: "488" },
							pBdr: defJsonBorders,
							bFromDocument: true,
							type: "paraPr",
							pStyle: "165",
						},
						rPr: { bFromDocument: true, type: "textPr" },
						content: [
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: ["List item 1"],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "run",
							},
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: [],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "endRun",
							},
						],
						changes: [],
						type: "paragraph",
					},
					{
						bFromDocument: true,
						pPr: { bFromDocument: true, type: "paraPr" },
						rPr: { bFromDocument: true, type: "textPr" },
						content: [
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: ["List item 2"],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "run",
							},
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: [],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "run",
							},
							{
								bFromDocument: true,
								rPr: { bFromDocument: true, type: "textPr" },
								content: [],
								footnotes: [],
								endnotes: [],
								reviewType: "common",
								type: "endRun",
							},
						],
						changes: [],
						type: "paragraph",
					},
				],
			};

			// result json object content will have "numId\":\"...\", I need to copy that part into my expected object content
			// to make the test pass, because the numId is generated dynamically

			const numId = result.match(/"numId":"(\d+)"/);
			if (numId) {
				expected.content[2].pPr.numPr.numId = numId[1];
			}

			assert.strictEqual(
				result,
				JSON.stringify(expected),
				"Complex HTML content should match expected JSON format"
			);

			done();
		}
	);

	QUnit.test('Test: "paste html, select text, copy html, check htmls for simple lists"', function (assert) {
			initDocument();

			let done = assert.async();

			// Create a complex HTML element to simulate copying
			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = `
								<div>
								  <h1 style="color: red;">Title</h1>
								  <p>Paragraph with <strong>bold</strong> and <em>italic</em> text.</p>
								  <ul>
									<li>List item 1</li>
									<li>List item 2</li>
								  </ul>
								</div>
							  `;

			// Simulate pasting the HTML content into the document
			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement,
				undefined,
				undefined,
				undefined,
				function () {}
			);

			// Select the text in the paragraph and copy to clipboard
			logicDocument.SelectAll();
			var oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
			const sBase64 = oCopyProcessor.Start();
			const _data = oCopyProcessor.getInnerHtml();
			logicDocument.RemoveSelection();
			const jsonedData = removeBase64(JSON.stringify(_data));
			const trueExpectations =
				'"<h1 style=\\"mso-pagination:widow-orphan lines-together;page-break-after:avoid;margin-top:18pt;margin-bottom:4pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\" class=\\"docData;\\"><span style=\\"font-family:\'Arial\';font-size:20pt;color:#376092;mso-style-textfill-fill-color:#376092\\">Title</span></h1><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Paragraph with bold and italic text.</span></p><ul style=\\"padding-left:35pt\\"><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">List item 1</span></p></li></ul><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">List item 2</span></p>"';

			assert.strictEqual(
				jsonedData,
				trueExpectations,
				"Copied data should be a document type"
			);

			done();
		}
	);

	QUnit.test('Test: "paste html, select text, copy html, check htmls for marked lists"', function (assert) {
			initDocument();

			let done = assert.async();

			// Insert bulleted list only
			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = `
					<ul>
						<li>Элемент 1</li>
						<li>Элемент 2</li>
						<li>Элемент 3</li>
					</ul>`;

			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement,
				undefined,
				undefined,
				undefined,
				function () {
					// Copy back
					logicDocument.SelectAll();
					var oCopyProcessor = new AscCommon.CopyProcessor(
						AscTest.Editor
					);
					oCopyProcessor.Start();
					const copiedHtml = oCopyProcessor.getInnerHtml();
					logicDocument.RemoveSelection();

					const jsonedData = removeBase64(JSON.stringify(copiedHtml));
					const expectedHtml =
						'"<ul style=\\"padding-left:35pt\\" class=\\"docData;\\"><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Элемент 1</span></p></li><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Элемент 2</span></p></li><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Элемент 3</span></p></li></ul><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\">&nbsp;</p>"';
					assert.strictEqual(
						jsonedData,
						expectedHtml,
						"Should correctly copy unordered list"
					);
					done();
				}
			);
		}
	);

	QUnit.test(
		'Test: "paste html, select text, copy html, check htmls for numbered lists"',
		function (assert) {
			initDocument();

			let done = assert.async();

			// Insert ordered list only
			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = `
					<ol>
					  <li>Элемент 1</li>
					  <li>Элемент 2</li>
					  <li>Элемент 3</li>
					</ol>
				  `;

			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement,
				undefined,
				undefined,
				undefined,
				function () {
					// Copy back
					logicDocument.SelectAll();
					var oCopyProcessor = new AscCommon.CopyProcessor(
						AscTest.Editor
					);
					oCopyProcessor.Start();
					const copiedHtml = oCopyProcessor.getInnerHtml();
					logicDocument.RemoveSelection();

					const jsonedData = removeBase64(JSON.stringify(copiedHtml));
					const expectedHtml = "\"<ol style=\\\"padding-left:35pt\\\" class=\\\"docData;\\\"><li style=\\\"list-style-type: decimal\\\"><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\"><span style=\\\"font-family:'Times New Roman';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\\">Элемент 1</span></p></li><li style=\\\"list-style-type: decimal\\\"><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\\"><span style=\\\"font-family:'Times New Roman';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\\">Элемент 2</span></p></li></ol><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\\"><span style=\\\"font-family:'Times New Roman';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\\">Элемент 3</span></p>\"";
					assert.strictEqual(
						jsonedData,
						expectedHtml,
						"Should correctly copy numbered list"
					);
					done();
				}
			);
		}
	);

	QUnit.test('Test: "paste html, select text, copy html, check htmls for multi-level lists"', function (assert) {
			initDocument();

			let done = assert.async();

			// Insert multi-level bulleted list
			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = `
		<ul>
		  <li>Первый уровень 1
			<ul>
			  <li>Второй уровень 1</li>
			  <li>Второй уровень 2</li>
			</ul>
		  </li>
		  <li>Первый уровень 2</li>
		</ul>
	  `;

			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement,
				undefined,
				undefined,
				undefined,
				function () {
					logicDocument.SelectAll();
					var oCopyProcessor = new AscCommon.CopyProcessor(
						AscTest.Editor
					);
					oCopyProcessor.Start();
					const copiedHtml = oCopyProcessor.getInnerHtml();
					logicDocument.RemoveSelection();

					const jsonedData = removeBase64(JSON.stringify(copiedHtml));
					const expectedHtml =
						'"<ul style=\\"padding-left:35pt\\" class=\\"docData;\\"><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Первый уровень 1&nbsp;&nbsp;&nbsp; </span></p><ul style=\\"padding-left:36pt\\"><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Второй уровень 1</span></p></li><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Второй уровень 2</span></p></li></ul></li></ul><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Первый уровень 2</span></p>"';
					assert.strictEqual(
						jsonedData,
						expectedHtml,
						"Should correctly copy multilevel list"
					);
					done();
				}
			);
		}
	);

	QUnit.test('Test: "paste html, select text, copy html, check structure for 3-level nested list"', function (assert) {
		initDocument();

		let done = assert.async();

		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = `
			<ul>
			  <li>Level 1
				<ul>
				  <li>Level 2
					<ul>
					  <li>Level 3</li>
					</ul>
				  </li>
				</ul>
			  </li>
			</ul>`;

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
			undefined,
			undefined,
			undefined,
			function () {
				logicDocument.SelectAll();
				var oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
				oCopyProcessor.Start();
				const copiedHtml = oCopyProcessor.getInnerHtml();
				logicDocument.RemoveSelection();

				assert.ok(copiedHtml.indexOf('Level 1') !== -1, 'Level 1 text should be present');
				assert.ok(copiedHtml.indexOf('Level 2') !== -1, 'Level 2 text should be present');
				assert.ok(copiedHtml.indexOf('Level 3') !== -1, 'Level 3 text should be present');

				// All three <ul> must open before the first </ul> closes
				// (i.e., they are nested, not sequential at root level)
				const firstUlPos  = copiedHtml.indexOf('<ul');
				const secondUlPos = copiedHtml.indexOf('<ul', firstUlPos + 1);
				const thirdUlPos  = copiedHtml.indexOf('<ul', secondUlPos + 1);
				const firstUlClose = copiedHtml.indexOf('</ul>');

				assert.ok(secondUlPos !== -1 && secondUlPos < firstUlClose,
					'Level 2 <ul> must be nested inside level 1 (appear before first </ul>)');
				assert.ok(thirdUlPos !== -1 && thirdUlPos < firstUlClose,
					'Level 3 <ul> must be nested inside level 1 (appear before first </ul>)');

				done();
			}
		);
	});

	QUnit.test('Test: "paste html, select text, copy html, check structure for two consecutive bullet lists"', function (assert) {
		initDocument();

		let done = assert.async();

		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = `
			<ul>
			  <li>List 1 Item 1</li>
			  <li>List 1 Item 2</li>
			</ul>
			<ul>
			  <li>List 2 Item 1</li>
			  <li>List 2 Item 2</li>
			</ul>`;

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
			undefined,
			undefined,
			undefined,
			function () {
				logicDocument.SelectAll();
				var oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
				oCopyProcessor.Start();
				const copiedHtml = oCopyProcessor.getInnerHtml();
				logicDocument.RemoveSelection();

				assert.ok(copiedHtml.indexOf('List 1 Item 1') !== -1, 'List 1 Item 1 should be present');
				assert.ok(copiedHtml.indexOf('List 1 Item 2') !== -1, 'List 1 Item 2 should be present');
				assert.ok(copiedHtml.indexOf('List 2 Item 1') !== -1, 'List 2 Item 1 should be present');
				assert.ok(copiedHtml.indexOf('List 2 Item 2') !== -1, 'List 2 Item 2 should be present');

				// Items from list 1 must appear before items from list 2
				const pos1 = copiedHtml.indexOf('List 1 Item 1');
				const pos2 = copiedHtml.indexOf('List 2 Item 1');
				assert.ok(pos1 < pos2, 'List 1 items must appear before List 2 items');

				// Paste processor assigns the same numId to both <ul> blocks,
				// so they are merged into one <ul> on copy-back — just verify items are inside a list
				assert.ok(copiedHtml.indexOf('<ul') !== -1, 'Items should be placed inside a <ul>');

				done();
			}
		);
	});

	QUnit.test('Test: "paste html, select text, copy html, check structure for two consecutive numbered lists"', function (assert) {
		initDocument();

		let done = assert.async();

		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = `
			<ol>
			  <li>List A Item 1</li>
			  <li>List A Item 2</li>
			</ol>
			<ol>
			  <li>List B Item 1</li>
			  <li>List B Item 2</li>
			</ol>`;

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
			undefined,
			undefined,
			undefined,
			function () {
				logicDocument.SelectAll();
				var oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
				oCopyProcessor.Start();
				const copiedHtml = oCopyProcessor.getInnerHtml();
				logicDocument.RemoveSelection();

				assert.ok(copiedHtml.indexOf('List A Item 1') !== -1, 'List A Item 1 should be present');
				assert.ok(copiedHtml.indexOf('List A Item 2') !== -1, 'List A Item 2 should be present');
				assert.ok(copiedHtml.indexOf('List B Item 1') !== -1, 'List B Item 1 should be present');
				assert.ok(copiedHtml.indexOf('List B Item 2') !== -1, 'List B Item 2 should be present');

				// Items from list A must appear before items from list B
				const posA = copiedHtml.indexOf('List A Item 1');
				const posB = copiedHtml.indexOf('List B Item 1');
				assert.ok(posA < posB, 'List A items must appear before List B items');

				// Paste processor assigns the same numId to both <ol> blocks,
				// so they are merged into one <ol> on copy-back — just verify items are inside a list
				assert.ok(copiedHtml.indexOf('<ol') !== -1, 'Items should be placed inside an <ol>');

				done();
			}
		);
	});

	QUnit.test("Paste simple div HTML content", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "<div>Simple text</div>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);
		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Simple text\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Simple text"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};

		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste text from div element"
		);

		done();
	});

	QUnit.test("Paste simple div HTML, then select & copy back", function (assert) {
			initDocument();

			let done = assert.async();

			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = "<div>Simple text</div>";

			// Paste HTML (no callback, just call it)
			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement
			);

			// Now select & copy
			logicDocument.SelectAll();
			let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
			oCopyProcessor.Start();
			const copiedHtml = oCopyProcessor.getInnerHtml();
			logicDocument.RemoveSelection();

			// Normalize copied HTML for comparison
			const jsonedData = removeBase64(JSON.stringify(copiedHtml));
			const expectedHtml =
				'"<p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\" class=\\"docData;\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Simple text</span></p><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\">&nbsp;</p>"';
			assert.strictEqual(
				jsonedData,
				expectedHtml,
				"Copied HTML should match for simple div paste"
			);
			done();
		}
	);

	QUnit.test("Paste paragraph and span with style", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML =
			"<p><span style='color:blue;'>Blue text</span></p>";


		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Blue text\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Blue text"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste colored text from span element"
		);
		done();
	});

	QUnit.test("Paste table HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML =
			"<table><tr><td>Cell 1</td><td>Cell 2</td></tr></table>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Cell 1\tCell 2\r\n\r\n",
			content: [
				{
					bPresentation: false,
					tblGrid: [
						{ w: 4677, type: "gridCol" },
						{ w: 4677, type: "gridCol" },
					],
					tblPr: {
						tblBorders: {
							bottom: {
								color: { auto: false, r: 0, g: 0, b: 0 },
								sz: 4,
								space: 0,
								value: "none",
							},
							end: {
								color: { auto: false, r: 0, g: 0, b: 0 },
								sz: 4,
								space: 0,
								value: "none",
							},
							insideH: {
								color: { auto: false, r: 0, g: 0, b: 0 },
								sz: 4,
								space: 0,
								value: "none",
							},
							insideV: {
								color: { auto: false, r: 0, g: 0, b: 0 },
								sz: 4,
								space: 0,
								value: "none",
							},
							start: {
								color: { auto: false, r: 0, g: 0, b: 0 },
								sz: 4,
								space: 0,
								value: "none",
							},
							top: {
								color: { auto: false, r: 0, g: 0, b: 0 },
								sz: 4,
								space: 0,
								value: "none",
							},
						},
						tblCellMar: {},
						tblLayout: "autofit",
						tblLook: {
							firstColumn: true,
							firstRow: true,
							lastColumn: false,
							lastRow: false,
							noHBand: false,
							noVBand: true,
						},
						tblOverlap: "overlap",
						tblpPr: {
							horzAnchor: "page",
							vertAnchor: "page",
							tblpXSpec: "center",
							tblpYSpec: "center",
							tblpX: 0,
							tblpY: 57,
							bottomFromText: 0,
							leftFromText: 0,
							rightFromText: 0,
							topFromText: 0,
						},
						tblStyle: "12",
						tblW: { type: "auto", w: 0 },
						inline: true,
						type: "tablePr",
					},
					content: [
						{
							content: [
								{
									content: {
										bPresentation: false,
										content: [
											{
												bFromDocument: true,
												pPr: {
													spacing: {
														before: 0,
														after: 0,
													},
													bFromDocument: true,
													type: "paraPr",
												},
												rPr: {
													bFromDocument: true,
													type: "textPr",
												},
												content: [
													{
														bFromDocument: true,
														rPr: {
															bFromDocument: true,
															type: "textPr",
														},
														content: ["Cell 1"],
														footnotes: [],
														endnotes: [],
														reviewType: "common",
														type: "run",
													},
													{
														bFromDocument: true,
														rPr: {
															bFromDocument: true,
															type: "textPr",
														},
														content: [],
														footnotes: [],
														endnotes: [],
														reviewType: "common",
														type: "endRun",
													},
												],
												changes: [],
												type: "paragraph",
											},
										],
										type: "docContent",
									},
									tcPr: {
										tcBorders: {},
										tcW: { type: "dxa", w: 4677 },
										type: "tableCellPr",
									},
									id: "592",
									type: "tblCell",
								},
								{
									content: {
										bPresentation: false,
										content: [
											{
												bFromDocument: true,
												pPr: {
													spacing: {
														before: 0,
														after: 0,
													},
													bFromDocument: true,
													type: "paraPr",
												},
												rPr: {
													bFromDocument: true,
													type: "textPr",
												},
												content: [
													{
														bFromDocument: true,
														rPr: {
															bFromDocument: true,
															type: "textPr",
														},
														content: ["Cell 2"],
														footnotes: [],
														endnotes: [],
														reviewType: "common",
														type: "run",
													},
													{
														bFromDocument: true,
														rPr: {
															bFromDocument: true,
															type: "textPr",
														},
														content: [],
														footnotes: [],
														endnotes: [],
														reviewType: "common",
														type: "endRun",
													},
												],
												changes: [],
												type: "paragraph",
											},
										],
										type: "docContent",
									},
									tcPr: {
										tcBorders: {},
										tcW: { type: "dxa", w: 4677 },
										type: "tableCellPr",
									},
									id: "602",
									type: "tblCell",
								},
							],
							reviewInfo: {
								userId: "",
								author: "",
								date: "",
								moveType: "noMove",
								prevType: -1,
							},
							reviewType: "common",
							trPr: { type: "tableRowPr" },
							type: "tblRow",
						},
					],
					changes: [],
					type: "table",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numIds = result.match(/"id":"(\d+)"/g);
		if (numIds) {
			expected.content[0].content[0].content[0].id = numIds[0].replace(
				/"id":"(\d+)"/,
				"$1"
			);
			expected.content[0].content[0].content[1].id = numIds[1].replace(
				/"id":"(\d+)"/,
				"$1"
			);
		}
		const wMatches = result.match(/"w":(\d+)/g);
		if (wMatches && wMatches.length >= 5) {
			const wValues = wMatches.map((m) => m.replace(/"w":/, ""));

			// patch the 4 locations in expected
			expected.content[0].tblGrid[0].w = Number(wValues[0]);
			expected.content[0].tblGrid[1].w = Number(wValues[1]);
			expected.content[0].content[0].content[0].tcPr.tcW.w = Number(
				wValues[3]
			);
			expected.content[0].content[0].content[1].tcPr.tcW.w = Number(
				wValues[4]
			);
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste table with two cells"
		);
		done();
	});

	QUnit.test("Paste unordered list HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "<ul><li>Item 1</li><li>Item 2</li></ul>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "·\tItem 1\r\n·\tItem 2\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						numPr: { ilvl: 0, numId: "620" },
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
						pStyle: "165",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Item 1"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: {
						numPr: { ilvl: 0, numId: "620" },
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
						pStyle: "165",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Item 2"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numIds = result.match(/"numId":"(\d+)"/g);
		if (numIds) {
			expected.content[0].pPr.numPr.numId =
				numIds[0].match(/"numId":"(\d+)"/)[1];
			expected.content[1].pPr.numPr.numId =
				numIds[1].match(/"numId":"(\d+)"/)[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste unordered list with two items"
		);
		done();
	});

	QUnit.test("Paste nested list with paragraphs HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = `<ol>
			<li>
				<p>test1</p>
				<ul>
					<li>elem1</li>
				</ul>
			</li>
			<li>
				<p>test2</p>
				<ul>
					<li>elem2</li>
				</ul>
			</li>
		</ol>`;

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		
		// Verify that we have 5 paragraphs: test1, elem1, test2, elem2, and empty final paragraph
		const paragraphMatches = result.match(/"type":"paragraph"/g);
		assert.ok(paragraphMatches && paragraphMatches.length >= 4, "Should have at least 4 paragraphs");
		
		// Verify text content
		assert.ok(result.includes('"content":["test1"]'), "Should contain 'test1' text");
		assert.ok(result.includes('"content":["test2"]'), "Should contain 'test2' text");
		assert.ok(result.includes('"content":["elem1"]'), "Should contain 'elem1' text");
		assert.ok(result.includes('"content":["elem2"]'), "Should contain 'elem2' text");
		
		// Extract all numId and ilvl values
		const numIdMatches = result.match(/"numId":"(\d+)"/g);
		const ilvlMatches = result.match(/"ilvl":(\d+)/g);
		
		assert.ok(numIdMatches && numIdMatches.length >= 4, "Should have numbering for list items");
		assert.ok(ilvlMatches && ilvlMatches.length >= 4, "Should have level information");
		
		// Parse the result to check specific structure
		const resultObj = JSON.parse(result);
		
		// Find paragraphs with "test1", "elem1", "test2", "elem2"
		let test1Para = null, elem1Para = null, test2Para = null, elem2Para = null;
		
		for (let para of resultObj.content) {
			if (para.type === "paragraph" && para.content) {
				for (let run of para.content) {
					if (run.content && run.content.includes("test1")) {
						test1Para = para;
					} else if (run.content && run.content.includes("elem1")) {
						elem1Para = para;
					} else if (run.content && run.content.includes("test2")) {
						test2Para = para;
					} else if (run.content && run.content.includes("elem2")) {
						elem2Para = para;
					}
				}
			}
		}
		
		// Verify numbering structure
		assert.ok(test1Para && test1Para.pPr && test1Para.pPr.numPr, "test1 should have numbering");
		assert.ok(elem1Para && elem1Para.pPr && elem1Para.pPr.numPr, "elem1 should have numbering");
		assert.ok(test2Para && test2Para.pPr && test2Para.pPr.numPr, "test2 should have numbering");
		assert.ok(elem2Para && elem2Para.pPr && elem2Para.pPr.numPr, "elem2 should have numbering");
		
		// Check that test1 and test2 are on level 0 (ordered list)
		assert.strictEqual(test1Para.pPr.numPr.ilvl, 0, "test1 should be on level 0");
		assert.strictEqual(test2Para.pPr.numPr.ilvl, 0, "test2 should be on level 0");
		
		// Check that elem1 and elem2 are on level 1 (nested unordered list)
		assert.strictEqual(elem1Para.pPr.numPr.ilvl, 1, "elem1 should be on level 1");
		assert.strictEqual(elem2Para.pPr.numPr.ilvl, 1, "elem2 should be on level 1");
		
		// Check that test1 and test2 share the same numId (continue same numbered list)
		assert.strictEqual(
			test1Para.pPr.numPr.numId,
			test2Para.pPr.numPr.numId,
			"test1 and test2 should share the same numId to continue numbering"
		);
		
		done();
	});

	QUnit.test("Paste image HTML", function (assert) {
		// add prepare recursive to tests
		AscCommon.PasteProcessor.prototype._Prepeare_recursive = oldPrepeare_recursive;
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML =
			"<img src='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAUA' alt='Test Image'>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste image from img element"
		);

		// remove prepeare recursive from tests
		AscCommon.PasteProcessor.prototype._Prepeare_recursive = function () {};
		done();
	});

	QUnit.test("Paste bold and italic HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "<p><b>Bold</b> and <i>Italic</i></p>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Bold and Italic\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Bold and Italic"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste bold and italic text from HTML"
		);
		done();
	});

	QUnit.test("Paste underline and strikethrough HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML =
			"<p><u>Underline</u> and <s>Strikethrough</s></p>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Underline and Strikethrough\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Underline and Strikethrough"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste underlined and strikethrough text from HTML"
		);
		done();
	});

	QUnit.test("Paste hyperlink HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML =
			"<a href='https://example.com'>Example Link</a>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Example Link\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							value: "https://example.com/",
							content: [
								{
									bFromDocument: true,
									rPr: {
										bFromDocument: true,
										type: "textPr",
										rStyle: "187",
									},
									content: ["Example Link"],
									footnotes: [],
									endnotes: [],
									reviewType: "common",
									type: "run",
								},
							],
							type: "hyperlink",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste hyperlink from HTML"
		);
		done();
	});

	QUnit.test("Paste nested HTML elements", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML =
			"<div><span><b>Nested</b> <i>Elements</i></span></div>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Nested Elements\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["Nested Elements"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste nested text with bold and italic from HTML"
		);
		done();
	});

	QUnit.test("Paste line break HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "Line1<br>Line2";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "Line1\rLine2\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [
								"Line1",
								{ type: "break", breakType: "textWrapping" },
								"Line2",
							],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste line break from HTML"
		);
		done();
	});

	QUnit.test("Paste empty div HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "<div></div>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste empty paragraph from empty div element"
		);
		done();
	});

	QUnit.test("Paste special character HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "<div>&copy; &euro; &amp;</div>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "© € &\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["© € &"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste text with symbols ©, €, & from HTML"
		);
		done();
	});

	QUnit.test("Paste formula as text HTML", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = "<div>y = mx + b</div>";

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "y = mx + b\r\n\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: {
						pBdr: defJsonBorders,
						bFromDocument: true,
						type: "paraPr",
					},
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: ["y = mx + b"],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste formula text from HTML"
		);
		done();
	});

	QUnit.test("Paste HTML with mso style", function (assert) {
		initDocument();

		let done = assert.async();
		let htmlElement = document.createElement("div");
		htmlElement.innerHTML =
			'<br style="page-break-before:always;mso-break-type:section-break;">';

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement,
		);

		const result = ToJsonString(logicDocument);
		const expected = {
			type: "document",
			textPr: "\r\r\n",
			content: [
				{
					bFromDocument: true,
					pPr: { bFromDocument: true, type: "paraPr" },
					rPr: { bFromDocument: true, type: "textPr" },
					content: [
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [{ type: "break", breakType: "page" }],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "run",
						},
						{
							bFromDocument: true,
							rPr: { bFromDocument: true, type: "textPr" },
							content: [],
							footnotes: [],
							endnotes: [],
							reviewType: "common",
							type: "endRun",
						},
					],
					changes: [],
					type: "paragraph",
				},
			],
		};
		const numId = result.match(/"numId":"(\d+)"/);
		if (numId) {
			expected.content[2].pPr.numPr.numId = numId[1];
		}
		assert.strictEqual(
			result,
			JSON.stringify(expected),
			"Should paste page break from HTML with mso style"
		);
		done();
	});

	QUnit.test("Paste paragraph + span with style, then select & copy back", function (assert) {
			initDocument();
			let done = assert.async();

			let htmlElement = document.createElement("div");
			htmlElement.innerHTML =
				"<p><span style='color:blue;'>Blue text</span></p>";
			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement
			);

			logicDocument.SelectAll();
			let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
			oCopyProcessor.Start();
			const copiedHtml = oCopyProcessor.getInnerHtml();
			logicDocument.RemoveSelection();

			const jsonedData = removeBase64(JSON.stringify(copiedHtml));
			const expectedHtml =
				'"<p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\" class=\\"docData;\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Blue text</span></p><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\">&nbsp;</p>"';
			assert.strictEqual(
				jsonedData,
				expectedHtml,
				"Copied HTML should match for span with style"
			);
			done();
		}
	);

	QUnit.test("Paste unordered list HTML, then select & copy back", function (assert) {
			initDocument();
			let done = assert.async();

			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = "<ul><li>Item 1</li><li>Item 2</li></ul>";
			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement
			);

			logicDocument.SelectAll();
			let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
			oCopyProcessor.Start();
			const copiedHtml = oCopyProcessor.getInnerHtml();
			logicDocument.RemoveSelection();

			const jsonedData = removeBase64(JSON.stringify(copiedHtml));
			const expectedHtml =
				'"<ul style=\\"padding-left:35pt\\" class=\\"docData;\\"><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Item 1</span></p></li><li style=\\"list-style-type: disc\\"><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Item 2</span></p></li></ul><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\">&nbsp;</p>"';
			assert.strictEqual(
				jsonedData,
				expectedHtml,
				"Copied HTML should match for unordered list"
			);
			done();
		}
	);

	QUnit.test("Paste bold/italic HTML, then select & copy back", function (assert) {
			initDocument();
			let done = assert.async();

			let htmlElement = document.createElement("div");
			htmlElement.innerHTML = "<p><b>Bold</b> and <i>Italic</i></p>";
			AscTest.Editor.asc_PasteData(
				AscCommon.c_oAscClipboardDataFormat.HtmlElement,
				htmlElement
			);

			logicDocument.SelectAll();
			let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
			oCopyProcessor.Start();
			const copiedHtml = oCopyProcessor.getInnerHtml();
			logicDocument.RemoveSelection();

			const jsonedData = removeBase64(JSON.stringify(copiedHtml));
			const expectedHtml =
				'"<p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\" class=\\"docData;\\"><span style=\\"font-family:\'Times New Roman\';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\">Bold and Italic</span></p><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\">&nbsp;</p>"';
			assert.strictEqual(
				jsonedData,
				expectedHtml,
				"Copied HTML should match for bold + italic"
			);
			done();
		}
	);

	QUnit.test("Paste sum formula from excel to word", function (assert) {
		initDocument(logicDocument);
		let done = assert.async();

		let htmlElement = document.createElement("div");
		htmlElement.innerHTML = `<head>
			<meta http-equiv=Content-Type content="text/html; charset=utf-8">
			<meta name=ProgId content=Excel.Sheet>
			<meta name=Generator content="Microsoft Excel 15">
			<link id=Main-File rel=Main-File
			href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip.htm">
			<link rel=File-List
			href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_filelist.xml">
			<style>
			<!--table
			\t{mso-displayed-decimal-separator:"\\,";
			\tmso-displayed-thousand-separator:" ";}
			@page
			\t{margin:.75in .7in .75in .7in;
			\tmso-header-margin:.3in;
			\tmso-footer-margin:.3in;}
			tr
			\t{mso-height-source:auto;}
			col
			\t{mso-width-source:auto;}
			br
			\t{mso-data-placement:same-cell;}
			td
			\t{padding-top:1px;
			\tpadding-right:1px;
			\tpadding-left:1px;
			\tmso-ignore:padding;
			\tcolor:black;
			\tfont-size:11.0pt;
			\tfont-weight:400;
			\tfont-style:normal;
			\ttext-decoration:none;
			\tfont-family:Calibri, sans-serif;
			\tmso-font-charset:0;
			\tmso-number-format:General;
			\ttext-align:general;
			\tvertical-align:bottom;
			\tborder:none;
			\tmso-background-source:auto;
			\tmso-pattern:auto;
			\tmso-protection:locked visible;
			\twhite-space:nowrap;
			\tmso-rotate:0;}
			-->
			</style>
			</head>

			<body link="#0563C1" vlink="#954F72">

			<table border=0 cellpadding=0 cellspacing=0 width=256 style='border-collapse:
			 collapse;width:192pt'>
			<!--StartFragment-->
			 <col width=64 span=4 style='width:48pt'>
			 <tr height=20 style='height:15.0pt'>
			  <td height=20 width=64 style='height:15.0pt;width:48pt'></td>
			  <td width=64 style='width:48pt'></td>
			  <td width=64 style='width:48pt'></td>
			  <td width=64 style='width:48pt'></td>
			 </tr>
			 <tr height=20 style='height:15.0pt'>
			  <td height=20 align=right style='height:15.0pt'>1</td>
			  <td align=right>2</td>
			  <td align=right>3</td>
			  <td align=right>6</td>
			 </tr>
			 <!--EndFragment-->
			</table>
			</body>`;

		AscTest.Editor.asc_PasteData(
			AscCommon.c_oAscClipboardDataFormat.HtmlElement,
			htmlElement
		);

		logicDocument.SelectAll();
		let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
		oCopyProcessor.Start();
		const copiedHtml = oCopyProcessor.getInnerHtml();
		logicDocument.RemoveSelection();

		const jsonedData = removeBase64(JSON.stringify(copiedHtml));
		const expectedHtml = "\"<table cellspacing=\\\"0\\\" border=\\\"0\\\" cellpadding=\\\"0\\\" style=\\\"margin-left:0pt;mso-padding-alt:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-insidev:none;mso-border-insideh:none;\\\" class=\\\"docData;\\\"><tr style=\\\"height:15pt;\\\"><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\">&nbsp;</p></td><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\">&nbsp;</p></td><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\">&nbsp;</p></td><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\">&nbsp;</p></td></tr><tr style=\\\"height:15pt;\\\"><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"text-align:right;margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\"><span style=\\\"font-family:'Times New Roman';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\\">1</span></p></td><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"text-align:right;margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\"><span style=\\\"font-family:'Times New Roman';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\\">2</span></p></td><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"text-align:right;margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\"><span style=\\\"font-family:'Times New Roman';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\\">3</span></p></td><td width=\\\"472\\\" style=\\\"width:354.33070866141736pt;padding:0pt 5.3858267716535435pt 0pt 5.3858267716535435pt;border-left:none;border-top:none;border-right:none;border-bottom:none;\\\"><p style=\\\"text-align:right;margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\\"><span style=\\\"font-family:'Times New Roman';font-size:10pt;color:#000000;mso-style-textfill-fill-color:#000000\\\">6</span></p></td></tr></table><p style=\\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\\">&nbsp;</p>\""
		assert.strictEqual(
			jsonedData,
			expectedHtml,
			"Copied HTML should match for bold + italic"
		);
		done();
	});

	// QUnit.test("Paste Newton's binom formula from word", function (assert) {
	// 	initDocument(logicDocument);
	// 	let done = assert.async();
	//
	// 	// htmlElement.setAttribute("xmlns:o", "urn:schemas-microsoft-com:office:office");
	// 	// htmlElement.setAttribute("xmlns:w", "urn:schemas-microsoft-com:office:word");
	// 	// htmlElement.setAttribute('xmlns:m', "http://schemas.microsoft.com/office/2004/12/omml");
	// 	// htmlElement.setAttribute("xmlns", "http://www.w3.org/TR/REC-html40");
	//
	// 	const htmlElement = document.createElement("div");
	// 	htmlElement.innerHTML = `
	// 			<head>
	// 		<meta http-equiv=Content-Type content="text/html; charset=utf-8">
	// 		<meta name=ProgId content=Word.Document>
	// 		<meta name=Generator content="Microsoft Word 15">
	// 		<meta name=Originator content="Microsoft Word 15">
	// 		<link rel=File-List
	// 		href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_filelist.xml">
	// 		<link rel=themeData
	// 		href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_themedata.thmx">
	// 		<link rel=colorSchemeMapping
	// 		href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_colorschememapping.xml">
	//
	// 		<style>
	// 		<!--
	// 		 /* Font Definitions */
	// 		 @font-face
	// 		\t{font-family:"Cambria Math";
	// 		\tpanose-1:2 4 5 3 5 4 6 3 2 4;
	// 		\tmso-font-charset:204;
	// 		\tmso-generic-font-family:roman;
	// 		\tmso-font-pitch:variable;
	// 		\tmso-font-signature:-536869121 1107305727 33554432 0 415 0;}
	// 		@font-face
	// 		\t{font-family:Aptos;
	// 		\tmso-font-charset:0;
	// 		\tmso-generic-font-family:swiss;
	// 		\tmso-font-pitch:variable;
	// 		\tmso-font-signature:536871559 3 0 0 415 0;}
	// 		 /* Style Definitions */
	// 		 p.MsoNormal, li.MsoNormal, div.MsoNormal
	// 		\t{mso-style-unhide:no;
	// 		\tmso-style-qformat:yes;
	// 		\tmso-style-parent:"";
	// 		\tmargin-top:0cm;
	// 		\tmargin-right:0cm;
	// 		\tmargin-bottom:8.0pt;
	// 		\tmargin-left:0cm;
	// 		\tline-height:115%;
	// 		\tmso-pagination:widow-orphan;
	// 		\tfont-size:12.0pt;
	// 		\tfont-family:"Aptos",sans-serif;
	// 		\tmso-ascii-font-family:Aptos;
	// 		\tmso-ascii-theme-font:minor-latin;
	// 		\tmso-fareast-font-family:Aptos;
	// 		\tmso-fareast-theme-font:minor-latin;
	// 		\tmso-hansi-font-family:Aptos;
	// 		\tmso-hansi-theme-font:minor-latin;
	// 		\tmso-bidi-font-family:"Times New Roman";
	// 		\tmso-bidi-theme-font:minor-bidi;
	// 		\tmso-font-kerning:1.0pt;
	// 		\tmso-ligatures:standardcontextual;
	// 		\tmso-fareast-language:EN-US;}
	// 		.MsoChpDefault
	// 		\t{mso-style-type:export-only;
	// 		\tmso-default-props:yes;
	// 		\tfont-family:"Aptos",sans-serif;
	// 		\tmso-ascii-font-family:Aptos;
	// 		\tmso-ascii-theme-font:minor-latin;
	// 		\tmso-fareast-font-family:Aptos;
	// 		\tmso-fareast-theme-font:minor-latin;
	// 		\tmso-hansi-font-family:Aptos;
	// 		\tmso-hansi-theme-font:minor-latin;
	// 		\tmso-bidi-font-family:"Times New Roman";
	// 		\tmso-bidi-theme-font:minor-bidi;
	// 		\tmso-fareast-language:EN-US;}
	// 		.MsoPapDefault
	// 		\t{mso-style-type:export-only;
	// 		\tmargin-bottom:8.0pt;
	// 		\tline-height:115%;}
	// 		@page WordSection1
	// 		\t{size:595.3pt 841.9pt;
	// 		\tmargin:2.0cm 42.5pt 2.0cm 3.0cm;
	// 		\tmso-header-margin:35.4pt;
	// 		\tmso-footer-margin:35.4pt;
	// 		\tmso-paper-source:0;}
	// 		div.WordSection1
	// 		\t{page:WordSection1;}
	// 		-->
	// 		</style>
	// 		</head>
	//
	// 		<body lang=RU style='tab-interval:35.4pt;word-wrap:break-word'>
	// 		<!--StartFragment-->
	//
	// 		<p class=MsoNormal><!--[if gte msEquation 12]><m:oMathPara><m:oMath><m:sSup><m:sSupPr><span
	// 			style='font-family:"Cambria Math",serif;mso-ascii-font-family:"Cambria Math";
	// 			mso-hansi-font-family:"Cambria Math"'><m:ctrlPr></m:ctrlPr></span></m:sSupPr><m:e><m:d><m:dPr><span
	// 			  style='font-family:"Cambria Math",serif;mso-ascii-font-family:"Cambria Math";
	// 			  mso-hansi-font-family:"Cambria Math"'><m:ctrlPr></m:ctrlPr></span></m:dPr><m:e><i
	// 			  style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif'><m:r>x</m:r><m:r>+</m:r><m:r>a</m:r></span></i></m:e></m:d></m:e><m:sup><i
	// 			style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif'><m:r>n</m:r></span></i></m:sup></m:sSup><i
	// 		  style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 		  mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>=</m:r></span></i><m:nary><m:naryPr><m:chr
	// 			 m:val="в€‘"/><m:grow m:val="on"/><span style='font-family:"Cambria Math",serif;
	// 			mso-ascii-font-family:"Cambria Math";mso-hansi-font-family:"Cambria Math"'><m:ctrlPr></m:ctrlPr></span></m:naryPr><m:sub><i
	// 			style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 			mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>k</m:r><m:r>=0</m:r></span></i></m:sub><m:sup><i
	// 			style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 			mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>n</m:r></span></i></m:sup><m:e><m:d><m:dPr><span
	// 			  style='font-family:"Cambria Math",serif;mso-ascii-font-family:"Cambria Math";
	// 			  mso-hansi-font-family:"Cambria Math"'><m:ctrlPr></m:ctrlPr></span></m:dPr><m:e><m:f><m:fPr><m:type
	// 				 m:val="noBar"/><span style='font-family:"Cambria Math",serif;
	// 				mso-ascii-font-family:"Cambria Math";mso-hansi-font-family:"Cambria Math"'><m:ctrlPr></m:ctrlPr></span></m:fPr><m:num><i
	// 				style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 				mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>n</m:r></span></i></m:num><m:den><i
	// 				style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 				mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>k</m:r></span></i></m:den></m:f></m:e></m:d><m:sSup><m:sSupPr><span
	// 			  style='font-family:"Cambria Math",serif;mso-ascii-font-family:"Cambria Math";
	// 			  mso-hansi-font-family:"Cambria Math"'><m:ctrlPr></m:ctrlPr></span></m:sSupPr><m:e><i
	// 			  style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 			  mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>x</m:r></span></i></m:e><m:sup><i
	// 			  style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 			  mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>k</m:r></span></i></m:sup></m:sSup><m:sSup><m:sSupPr><span
	// 			  style='font-family:"Cambria Math",serif;mso-ascii-font-family:"Cambria Math";
	// 			  mso-hansi-font-family:"Cambria Math"'><m:ctrlPr></m:ctrlPr></span></m:sSupPr><m:e><i
	// 			  style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 			  mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>a</m:r></span></i></m:e><m:sup><i
	// 			  style='mso-bidi-font-style:normal'><span style='font-family:"Cambria Math",serif;
	// 			  mso-fareast-font-family:"Cambria Math";mso-bidi-font-family:"Cambria Math"'><m:r>n</m:r><m:r>-</m:r><m:r>k</m:r></span></i></m:sup></m:sSup></m:e></m:nary></m:oMath></m:oMathPara><![endif]--><![if !msEquation]><span
	// 		style='font-size:12.0pt;line-height:115%;font-family:"Aptos",sans-serif;
	// 		mso-ascii-theme-font:minor-latin;mso-fareast-font-family:Aptos;mso-fareast-theme-font:
	// 		minor-latin;mso-hansi-theme-font:minor-latin;mso-bidi-font-family:"Times New Roman";
	// 		mso-bidi-theme-font:minor-bidi;mso-ansi-language:RU;mso-fareast-language:EN-US;
	// 		mso-bidi-language:AR-SA'><v:shapetype id="_x0000_t75" coordsize="21600,21600"
	// 		 o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f"
	// 		 stroked="f">
	// 		 <v:stroke joinstyle="miter"/>
	// 		 <v:formulas>
	// 		  <v:f eqn="if lineDrawn pixelLineWidth 0"/>
	// 		  <v:f eqn="sum @0 1 0"/>
	// 		  <v:f eqn="sum 0 0 @1"/>
	// 		  <v:f eqn="prod @2 1 2"/>
	// 		  <v:f eqn="prod @3 21600 pixelWidth"/>
	// 		  <v:f eqn="prod @3 21600 pixelHeight"/>
	// 		  <v:f eqn="sum @0 0 1"/>
	// 		  <v:f eqn="prod @6 1 2"/>
	// 		  <v:f eqn="prod @7 21600 pixelWidth"/>
	// 		  <v:f eqn="sum @8 21600 0"/>
	// 		  <v:f eqn="prod @7 21600 pixelHeight"/>
	// 		  <v:f eqn="sum @10 21600 0"/>
	// 		 </v:formulas>
	// 		 <v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>
	// 		 <o:lock v:ext="edit" aspectratio="t"/>
	// 		</v:shapetype><v:shape id="_x0000_i1025" type="#_x0000_t75" style='width:136.5pt;
	// 		 height:41.25pt'>
	// 		 <v:imagedata src="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_image001.png"
	// 		  o:title="" chromakey="white"/>
	// 		</v:shape></span><![endif]><o:p></o:p></p>
	//
	// 		<!--EndFragment-->
	// 		</body>
	//
	// 	`;
	//
	// 	AscTest.Editor.asc_PasteData(
	// 		AscCommon.c_oAscClipboardDataFormat.HtmlElement,
	// 		htmlElement
	// 	);
	//
	// 	logicDocument.SelectAll();
	// 	let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
	// 	oCopyProcessor.Start();
	// 	const copiedHtml = oCopyProcessor.getInnerHtml();
	// 	logicDocument.RemoveSelection();
	//
	// 	const jsonedData = removeBase64(JSON.stringify(copiedHtml));
	// 	const expectedHtml =
	// 		'"<p style=\\"line-height:13.8pt;margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\" class=\\"docData;\\"><span style=\\"font-family:\'Times New Roman\';font-size:12pt;color:#000000;mso-style-textfill-fill-color:#000000\\">&nbsp; </span></p><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\">&nbsp;</p>"';
	// 	assert.strictEqual(
	// 		jsonedData,
	// 		expectedHtml,
	// 		"Copied HTML should match for Newton's binom formula"
	// 	);
	// 	done();
	// });

	// QUnit.test("Paste footnote formula from word", function (assert) {
	// 	initDocument(logicDocument);
	// 	let done = assert.async();
	//
	// 	// htmlElement.setAttribute("xmlns:o", "urn:schemas-microsoft-com:office:office");
	// 	// htmlElement.setAttribute("xmlns:w", "urn:schemas-microsoft-com:office:word");
	// 	// htmlElement.setAttribute('xmlns:m', "http://schemas.microsoft.com/office/2004/12/omml");
	// 	// htmlElement.setAttribute("xmlns", "http://www.w3.org/TR/REC-html40");
	//
	// 	const htmlElement = document.createElement("div");
	// 	htmlElement.innerHTML = `
	// 			<html xmlns:o="urn:schemas-microsoft-com:office:office"
	// 	xmlns:w="urn:schemas-microsoft-com:office:word"
	// 	xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"
	// 	xmlns="http://www.w3.org/TR/REC-html40">
	//
	// 	<head>
	// 	<meta http-equiv=Content-Type content="text/html; charset=utf-8">
	// 	<meta name=ProgId content=Word.Document>
	// 	<meta name=Generator content="Microsoft Word 15">
	// 	<meta name=Originator content="Microsoft Word 15">
	// 	<link rel=File-List
	// 	href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_filelist.xml">
	// 	<link rel=themeData
	// 	href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_themedata.thmx">
	// 	<link rel=colorSchemeMapping
	// 	href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_colorschememapping.xml">
	// 	<style>
	// 	<!--
	// 	 /* Font Definitions */
	// 	 @font-face
	// 	\t{font-family:"Cambria Math";
	// 	\tpanose-1:2 4 5 3 5 4 6 3 2 4;
	// 	\tmso-font-charset:204;
	// 	\tmso-generic-font-family:roman;
	// 	\tmso-font-pitch:variable;
	// 	\tmso-font-signature:-536869121 1107305727 33554432 0 415 0;}
	// 	@font-face
	// 	\t{font-family:Aptos;
	// 	\tmso-font-charset:0;
	// 	\tmso-generic-font-family:swiss;
	// 	\tmso-font-pitch:variable;
	// 	\tmso-font-signature:536871559 3 0 0 415 0;}
	// 	 /* Style Definitions */
	// 	 p.MsoNormal, li.MsoNormal, div.MsoNormal
	// 	\t{mso-style-unhide:no;
	// 	\tmso-style-qformat:yes;
	// 	\tmso-style-parent:"";
	// 	\tmargin-top:0cm;
	// 	\tmargin-right:0cm;
	// 	\tmargin-bottom:8.0pt;
	// 	\tmargin-left:0cm;
	// 	\tline-height:115%;
	// 	\tmso-pagination:widow-orphan;
	// 	\tfont-size:12.0pt;
	// 	\tfont-family:"Aptos",sans-serif;
	// 	\tmso-ascii-font-family:Aptos;
	// 	\tmso-ascii-theme-font:minor-latin;
	// 	\tmso-fareast-font-family:Aptos;
	// 	\tmso-fareast-theme-font:minor-latin;
	// 	\tmso-hansi-font-family:Aptos;
	// 	\tmso-hansi-theme-font:minor-latin;
	// 	\tmso-bidi-font-family:"Times New Roman";
	// 	\tmso-bidi-theme-font:minor-bidi;
	// 	\tmso-font-kerning:1.0pt;
	// 	\tmso-ligatures:standardcontextual;
	// 	\tmso-fareast-language:EN-US;}
	// 	span.MsoEndnoteReference
	// 	\t{mso-style-noshow:yes;
	// 	\tmso-style-priority:99;
	// 	\tvertical-align:super;}
	// 	.MsoChpDefault
	// 	\t{mso-style-type:export-only;
	// 	\tmso-default-props:yes;
	// 	\tfont-family:"Aptos",sans-serif;
	// 	\tmso-ascii-font-family:Aptos;
	// 	\tmso-ascii-theme-font:minor-latin;
	// 	\tmso-fareast-font-family:Aptos;
	// 	\tmso-fareast-theme-font:minor-latin;
	// 	\tmso-hansi-font-family:Aptos;
	// 	\tmso-hansi-theme-font:minor-latin;
	// 	\tmso-bidi-font-family:"Times New Roman";
	// 	\tmso-bidi-theme-font:minor-bidi;
	// 	\tmso-fareast-language:EN-US;}
	// 	.MsoPapDefault
	// 	\t{mso-style-type:export-only;
	// 	\tmargin-bottom:8.0pt;
	// 	\tline-height:115%;}
	// 	@page WordSection1
	// 	\t{size:612.0pt 792.0pt;
	// 	\tmargin:2.0cm 42.5pt 2.0cm 3.0cm;
	// 	\tmso-header-margin:36.0pt;
	// 	\tmso-footer-margin:36.0pt;
	// 	\tmso-paper-source:0;}
	// 	div.WordSection1
	// 	\t{page:WordSection1;}
	// 	-->
	// 	</style>
	// 	</head>
	//
	// 	<body lang=RU style='tab-interval:35.4pt;word-wrap:break-word'>
	// 	<!--StartFragment--><span class=MsoEndnoteReference><span
	// 	style='font-size:12.0pt;line-height:115%;font-family:"Aptos",sans-serif;
	// 	mso-ascii-theme-font:minor-latin;mso-fareast-font-family:Aptos;mso-fareast-theme-font:
	// 	minor-latin;mso-hansi-theme-font:minor-latin;mso-bidi-font-family:"Times New Roman";
	// 	mso-bidi-theme-font:minor-bidi;mso-ansi-language:RU;mso-fareast-language:EN-US;
	// 	mso-bidi-language:AR-SA'><span style='mso-special-character:footnote'><![if !supportFootnotes]><span
	// 	class=MsoEndnoteReference><span style='font-size:12.0pt;line-height:115%;
	// 	font-family:"Aptos",sans-serif;mso-ascii-theme-font:minor-latin;mso-fareast-font-family:
	// 	Aptos;mso-fareast-theme-font:minor-latin;mso-hansi-theme-font:minor-latin;
	// 	mso-bidi-font-family:"Times New Roman";mso-bidi-theme-font:minor-bidi;
	// 	mso-ansi-language:RU;mso-fareast-language:EN-US;mso-bidi-language:AR-SA'>[1]</span></span><![endif]></span></span></span><span
	// 	style='font-size:12.0pt;line-height:115%;font-family:"Aptos",sans-serif;
	// 	mso-ascii-theme-font:minor-latin;mso-fareast-font-family:Aptos;mso-fareast-theme-font:
	// 	minor-latin;mso-hansi-theme-font:minor-latin;mso-bidi-font-family:"Times New Roman";
	// 	mso-bidi-theme-font:minor-bidi;mso-ansi-language:EN-US;mso-fareast-language:
	// 	EN-US;mso-bidi-language:AR-SA'> <span lang=EN-US>Mittal, S., &amp; Vetter, J.
	// 	S. (2015). A survey of CPU-GPU heterogeneous computing techniques.&nbsp;</span></span><i><span
	// 	style='font-size:12.0pt;line-height:115%;font-family:"Aptos",sans-serif;
	// 	mso-ascii-theme-font:minor-latin;mso-fareast-font-family:Aptos;mso-fareast-theme-font:
	// 	minor-latin;mso-hansi-theme-font:minor-latin;mso-bidi-font-family:"Times New Roman";
	// 	mso-bidi-theme-font:minor-bidi;mso-ansi-language:RU;mso-fareast-language:EN-US;
	// 	mso-bidi-language:AR-SA'>ACM Computing Surveys (CSUR)</span></i><span
	// 	style='font-size:12.0pt;line-height:115%;font-family:"Aptos",sans-serif;
	// 	mso-ascii-theme-font:minor-latin;mso-fareast-font-family:Aptos;mso-fareast-theme-font:
	// 	minor-latin;mso-hansi-theme-font:minor-latin;mso-bidi-font-family:"Times New Roman";
	// 	mso-bidi-theme-font:minor-bidi;mso-ansi-language:RU;mso-fareast-language:EN-US;
	// 	mso-bidi-language:AR-SA'>,&nbsp;<i>47</i>(4), 1-35.</span><!--EndFragment-->
	// 	</body>
	//
	// 	</html>`;
	//
	// 	AscTest.Editor.asc_PasteData(
	// 		AscCommon.c_oAscClipboardDataFormat.HtmlElement,
	// 		htmlElement
	// 	);
	//
	// 	logicDocument.SelectAll();
	// 	let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
	// 	oCopyProcessor.Start();
	// 	const copiedHtml = oCopyProcessor.getInnerHtml();
	// 	logicDocument.RemoveSelection();
	//
	// 	const jsonedData = removeBase64(JSON.stringify(copiedHtml));
	// 	const expectedHtml = ``;
	// 	assert.strictEqual(
	// 		jsonedData,
	// 		expectedHtml,
	// 		"Copied HTML should match for Footnote formula"
	// 	);
	// 	done();
	// });

	// QUnit.test("Paste mso styled text from word", function (assert) {
	// 	initDocument(logicDocument);
	// 	let done = assert.async();
	//
	// 	// htmlElement.setAttribute("xmlns:o", "urn:schemas-microsoft-com:office:office");
	// 	// htmlElement.setAttribute("xmlns:w", "urn:schemas-microsoft-com:office:word");
	// 	// htmlElement.setAttribute('xmlns:m', "http://schemas.microsoft.com/office/2004/12/omml");
	// 	// htmlElement.setAttribute("xmlns", "http://www.w3.org/TR/REC-html40");
	//
	// 	const htmlElement = document.createElement("div");
	// 	htmlElement.innerHTML = `<html xmlns:v="urn:schemas-microsoft-com:vml"
	// 	xmlns:o="urn:schemas-microsoft-com:office:office"
	// 	xmlns:w="urn:schemas-microsoft-com:office:word"
	// 	xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"
	// 	xmlns="http://www.w3.org/TR/REC-html40">
	//
	// 	<head>
	// 	<meta http-equiv=Content-Type content="text/html; charset=utf-8">
	// 	<meta name=ProgId content=Word.Document>
	// 	<meta name=Generator content="Microsoft Word 15">
	// 	<meta name=Originator content="Microsoft Word 15">
	// 	<link rel=File-List
	// 	href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_filelist.xml">
	// 	<link rel=Edit-Time-Data
	// 	href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_editdata.mso">
	// 	<link rel=themeData
	// 	href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_themedata.thmx">
	// 	<link rel=colorSchemeMapping
	// 	href="file:///C:/Users/asus/AppData/Local/Temp/msohtmlclip1/01/clip_colorschememapping.xml">
	// 	<style>
	// 	<!--
	// 	 /* Font Definitions */
	// 	 @font-face
	// 	\t{font-family:"Cambria Math";
	// 	\tpanose-1:2 4 5 3 5 4 6 3 2 4;
	// 	\tmso-font-charset:204;
	// 	\tmso-generic-font-family:roman;
	// 	\tmso-font-pitch:variable;
	// 	\tmso-font-signature:-536869121 1107305727 33554432 0 415 0;}
	// 	@font-face
	// 	\t{font-family:Aptos;
	// 	\tmso-font-charset:0;
	// 	\tmso-generic-font-family:swiss;
	// 	\tmso-font-pitch:variable;
	// 	\tmso-font-signature:536871559 3 0 0 415 0;}
	// 	 /* Style Definitions */
	// 	 p.MsoNormal, li.MsoNormal, div.MsoNormal
	// 	\t{mso-style-unhide:no;
	// 	\tmso-style-qformat:yes;
	// 	\tmso-style-parent:"";
	// 	\tmargin-top:0cm;
	// 	\tmargin-right:0cm;
	// 	\tmargin-bottom:8.0pt;
	// 	\tmargin-left:0cm;
	// 	\tline-height:115%;
	// 	\tmso-pagination:widow-orphan;
	// 	\tfont-size:12.0pt;
	// 	\tfont-family:"Aptos",sans-serif;
	// 	\tmso-ascii-font-family:Aptos;
	// 	\tmso-ascii-theme-font:minor-latin;
	// 	\tmso-fareast-font-family:Aptos;
	// 	\tmso-fareast-theme-font:minor-latin;
	// 	\tmso-hansi-font-family:Aptos;
	// 	\tmso-hansi-theme-font:minor-latin;
	// 	\tmso-bidi-font-family:"Times New Roman";
	// 	\tmso-bidi-theme-font:minor-bidi;
	// 	\tmso-font-kerning:1.0pt;
	// 	\tmso-ligatures:standardcontextual;
	// 	\tmso-fareast-language:EN-US;}
	// 	.MsoChpDefault
	// 	\t{mso-style-type:export-only;
	// 	\tmso-default-props:yes;
	// 	\tfont-family:"Aptos",sans-serif;
	// 	\tmso-ascii-font-family:Aptos;
	// 	\tmso-ascii-theme-font:minor-latin;
	// 	\tmso-fareast-font-family:Aptos;
	// 	\tmso-fareast-theme-font:minor-latin;
	// 	\tmso-hansi-font-family:Aptos;
	// 	\tmso-hansi-theme-font:minor-latin;
	// 	\tmso-bidi-font-family:"Times New Roman";
	// 	\tmso-bidi-theme-font:minor-bidi;
	// 	\tmso-fareast-language:EN-US;}
	// 	.MsoPapDefault
	// 	\t{mso-style-type:export-only;
	// 	\tmargin-bottom:8.0pt;
	// 	\tline-height:115%;}
	// 	@page WordSection1
	// 	\t{size:595.3pt 841.9pt;
	// 	\tmargin:2.0cm 42.5pt 2.0cm 3.0cm;
	// 	\tmso-header-margin:35.4pt;
	// 	\tmso-footer-margin:35.4pt;
	// 	\tmso-paper-source:0;}
	// 	div.WordSection1
	// 	\t{page:WordSection1;}
	// 	-->
	// 	</style>
	// 	</head>
	//
	// 	<body lang=RU style='tab-interval:35.4pt;word-wrap:break-word'>
	// 	<!--StartFragment-->
	//
	// 	<p class=MsoNormal><v:rect id="Р СѓРєРѕРїРёСЃРЅС‹Р№_x0020_РІРІРѕРґ_x0020_2" o:spid="_x0000_s1026"
	// 	 style='position:absolute;margin-left:230.8pt;margin-top:91.35pt;width:1.15pt;
	// 	 height:1.05pt;z-index:251660288;visibility:visible;mso-wrap-style:square;
	// 	 mso-wrap-distance-left:9pt;mso-wrap-distance-top:0;mso-wrap-distance-right:9pt;
	// 	 mso-wrap-distance-bottom:0;mso-position-horizontal:absolute;
	// 	 mso-position-horizontal-relative:text;mso-position-vertical:absolute;
	// 	 mso-position-vertical-relative:text' coordorigin=",1" coordsize="6,1"
	// 	 filled="f" strokecolor="#e71224" strokeweight=".35mm">
	// 	 <v:stroke endcap="round"/>
	// 	 <v:path shadowok="f" o:extrusionok="f" fillok="f" insetpenok="f"/>
	// 	 <o:lock v:ext="edit" rotation="t" aspectratio="t" verticies="t" text="t"
	// 	  shapetype="t"/>
	// 	 <o:ink i="AE0dAgYEARBYz1SK5pfFT48G+LrS4ZsiAwtIEETnpZABRSNGIwUDOAtkGQs4CQD+/wMAAAAAAAoW
	// 	AgRQAlAQX/9f/woAESBQvSN0PyncAS==
	// 	" annotation="t"/>
	// 	</v:rect><i style='mso-bidi-font-style:normal'><span lang=EN-US
	// 	style='mso-ansi-language:EN-US'>a<span style='color:#EE0000'>sdfasdfas</span><span
	// 	style='background:yellow;mso-highlight:yellow'>df</span><o:p></o:p></span></i></p>
	//
	// 	<!--EndFragment-->
	// 	</body>
	//
	// 	</html>`;
	//
	// 	AscTest.Editor.asc_PasteData(
	// 		AscCommon.c_oAscClipboardDataFormat.HtmlElement,
	// 		htmlElement
	// 	);
	//
	// 	logicDocument.SelectAll();
	// 	let oCopyProcessor = new AscCommon.CopyProcessor(AscTest.Editor);
	// 	oCopyProcessor.Start();
	// 	const copiedHtml = oCopyProcessor.getInnerHtml();
	// 	logicDocument.RemoveSelection();
	//
	// 	const jsonedData = removeBase64(JSON.stringify(copiedHtml));
	// 	const expectedHtml =
	// 		'"<p style=\\"line-height:13.8pt;margin-top:0pt;margin-bottom:0pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none\\" class=\\"docData;\\"><span style=\\"font-family:\'Times New Roman\';font-size:12pt;color:#000000;mso-style-textfill-fill-color:#000000\\"><i>a</i></span><span style=\\"font-family:\'Times New Roman\';font-size:12pt;color:#ee0000;mso-style-textfill-fill-color:#ee0000\\"><i>sdfasdfas</i></span><span style=\\"font-family:\'Times New Roman\';font-size:12pt;background-color:#ffff00;color:#000000;mso-style-textfill-fill-color:#000000\\"><i>df</i></span></p><p style=\\"margin-top:0pt;margin-bottom:0pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none\\">&nbsp;</p>"';
	// 	assert.strictEqual(
	// 		jsonedData,
	// 		expectedHtml,
	// 		"Copied HTML should match for mso styled text from word"
	// 	);
	// 	done();
	// });

	QUnit.module("HTML content control paste", function (hooks) {
		let prepareRecursive;
		hooks.beforeEach(function () {
			prepareRecursive = AscCommon.PasteProcessor.prototype._Prepeare_recursive;
			AscCommon.PasteProcessor.prototype._Prepeare_recursive = oldPrepeare_recursive;
		});
		hooks.afterEach(function () {
			AscCommon.PasteProcessor.prototype._Prepeare_recursive = prepareRecursive;
		});

		async function pasteHtml(html) {
			const element = document.createElement("div");
			element.innerHTML = html;
			document.body.appendChild(element);
			const result = {ok: false, calls: 0};
			try {
				await new Promise((resolve, reject) => {
					AscTest.Editor.asc_PasteData(
						AscCommon.c_oAscClipboardDataFormat.HtmlElement,
						element, undefined, undefined, undefined,
						(success) => {
							result.ok = success;
							result.calls++;
							resolve();
						},
						undefined,
						() => reject(new Error("HTML paste was rejected"))
					);
				});
				return result;
			} finally {
				element.remove();
			}
		}

		async function withFormsDisabled(fn) {
			const addons = window.Asc.Addons;
			if (!addons)
				return fn();

			const forms = addons.forms;
			try {
				addons.forms = false;
				return await fn();
			} finally {
				addons.forms = forms;
			}
		}

		async function pasteIntoEmptyDocument(assert, html) {
			initDocument();
			assert.deepEqual(await pasteHtml(html), {ok: true, calls: 1}, "HTML paste completes once");
			return logicDocument.GetAllContentControls();
		}

		function paragraphText(paragraph) {
			return paragraph.GetText({ParaSeparator: "", TableCellSeparator: "", TableRowSeparator: "", NewLineSeparator: "\n"});
		}

		function assertBlock(assert, control, title, paragraphs) {
			assert.ok(control instanceof CBlockLevelSdt, "Block content control");
			if (!(control instanceof CBlockLevelSdt))
				return;

			if (title !== undefined)
				assert.strictEqual(control.GetAlias(), title);
			assert.deepEqual(control.Content.GetAllParagraphs().map(paragraphText), paragraphs);
		}

		QUnit.test("pastes ordinary content controls without extra paragraphs", async function (assert) {
			for (const markup of [
				'<w:Sdt Title="Block"><p>Text</p><p>Second paragraph</p></w:Sdt>',
				'<div>\n  <w:Sdt Title="Block"><p>Text</p><p>Second paragraph</p>\n  </w:Sdt>\n  </div>',
				'<w:Sdt Title="Block"><w:TextForm MaxCharacters="2"></w:TextForm><p>Text</p><p>Second paragraph</p></w:Sdt>'
			]) {
				const controls = await pasteIntoEmptyDocument(assert, markup);
				assert.strictEqual(controls.length, 1);
				assertBlock(assert, controls[0], "Block", ["Text", "Second paragraph"]);
				assert.strictEqual(logicDocument.Content[0], controls[0]);
				assert.strictEqual(logicDocument.Content.length, 2, "Only the block and the document end paragraph");
				assert.true(logicDocument.Content[1].IsEmpty());
			}

			const controls = await pasteIntoEmptyDocument(assert, '<p><w:Sdt Text="t">Text</w:Sdt></p>');
			assert.strictEqual(controls.length, 1);
			const [control] = controls;
			assert.ok(control instanceof CInlineLevelSdt);
			assert.false(control.IsForm());
			assert.false(control.IsTextForm());
			assert.strictEqual(control.GetInnerText(), "Text");
		});

		QUnit.test("preserves document order around block content controls", async function (assert) {
			const block = '<w:Sdt Title="Block"><p>Inside</p></w:Sdt>';
			for (const [markup, expected] of [
				["<p>First</p>" + block, ["First", ["Inside"], ""]],
				[block + " <p>Next</p>", [["Inside"], "Next", ""]],
				[block + "<span>After</span>", [["Inside"], "After"]],
				["<w:Sdt><p>One</p></w:Sdt> <w:Sdt><p>Two</p></w:Sdt>", [["One"], ["Two"], ""]],
				["<div>Before<br>" + block + "</div>", ["Before", ["Inside"], ""]],
				["<div>Before<br>&nbsp;" + block + "</div>", ["Before\n\u00a0", ["Inside"], ""]],
				['<div>Before<br style="mso-special-character:line-break">' + block + "</div>", ["Before\n", ["Inside"], ""]],
				["<div>Before<br><br>" + block + "</div>", ["Before\n", ["Inside"], ""]],
				["<div>Before<br><br><br>" + block + "</div>", ["Before\n\n", ["Inside"], ""]]
			]) {
				await pasteIntoEmptyDocument(assert, markup);
				const actual = logicDocument.Content.map(element => element instanceof CBlockLevelSdt
					? element.Content.GetAllParagraphs().map(paragraphText)
					: paragraphText(element));
				assert.deepEqual(actual, expected, markup);
			}

			const controls = await pasteIntoEmptyDocument(assert,
				'<div>Before<w:Sdt Title="Outer">\n  <w:Sdt Title="Inner"><p>Nested</p></w:Sdt></w:Sdt></div>');
			assert.strictEqual(controls.length, 2);
			const [outer, inner] = controls;
			assert.strictEqual(logicDocument.Content.length, 3);
			assert.strictEqual(paragraphText(logicDocument.Content[0]), "Before");
			assert.strictEqual(logicDocument.Content[1], outer);
			assert.true(logicDocument.Content[2].IsEmpty());
			assert.strictEqual(outer.GetAlias(), "Outer");
			assert.strictEqual(outer.Content.Content.length, 1);
			assert.strictEqual(outer.Content.Content[0], inner, "Indentation does not add a paragraph before the nested block");
			assertBlock(assert, inner, "Inner", ["Nested"]);
		});

		QUnit.test("keeps hyperlink text on its side of a block content control", async function (assert) {
			const controls = await pasteIntoEmptyDocument(assert,
				'<a href="https://example.com/" title="Tip">Before<w:Sdt><p>First</p></w:Sdt>' +
				'Between<w:Sdt><p>Second</p></w:Sdt>After</a>');
			assert.strictEqual(controls.length, 2);
			assert.strictEqual(logicDocument.Content.length, 5);
			const [firstBlock, secondBlock] = controls;
			const [before, first, between, second, after] = logicDocument.Content;
			assert.strictEqual(first, firstBlock);
			assert.strictEqual(second, secondBlock);
			for (const [paragraph, text] of [[before, "Before"], [between, "Between"], [after, "After"]]) {
				assert.strictEqual(paragraphText(paragraph), text);
				const link = paragraph.Content.find(element => element instanceof ParaHyperlink);
				assert.strictEqual(link?.GetValue(), "https://example.com/");
				assert.strictEqual(link?.GetToolTip(), "Tip");
			}
		});

		QUnit.test("preserves block content controls in HTML footnotes and endnotes", async function (assert) {
			const editor = AscTest.Editor;
			const isDocumentEditor = editor.isDocumentEditor;
			editor.isDocumentEditor = true;
			try {
				for (const type of ["ftn", "edn"]) {
					await pasteIntoEmptyDocument(assert, '<p>Text<a name="_' + type + 'ref1" href="#_' + type
						+ '1">[1]</a></p><div id="' + type + '1"><w:Sdt Title="Note"><p>Inside</p></w:Sdt></div>');
					logicDocument.ClearListsCache();
					const notes = type === "ftn" ? logicDocument.GetFootnotesList(null, null) : logicDocument.GetEndnotesList(null, null);
					assert.strictEqual(notes.length, 1, "The pasted reference points to one " + type);
					const [note] = notes;
					assert.strictEqual(note.Content.length, 2);
					assert.true(note.Content[0].IsParagraph(), "The paragraph with the note reference remains first");
					assertBlock(assert, note.Content[1], "Note", ["Inside"]);
					assert.strictEqual(note.Content[1].GetParent(), note);
				}
			} finally {
				editor.isDocumentEditor = isDocumentEditor;
			}
		});

		QUnit.test("places a Word inline equation and its following text after a block content control", async function (assert) {
			const addons = Asc.Addons;
			const clipboard = AscCommon.g_clipboardBase;
			const pastedFrom = clipboard.pastedFrom;
			const element = document.createElement("div");
			document.body.appendChild(element);
			Asc.Addons = {...addons, ooxml: true};
			clipboard.pastedFrom = AscCommon.c_oClipboardPastedFrom.Word;
			try {
				const block = "<w:Sdt><p>Inside</p></w:Sdt>";
				const equation = "<!--[if gte msEquation 12]><m:oMath><m:r>x</m:r></m:oMath><![endif]-->";
				function assertEquationAndText(paragraph) {
					assert.ok(paragraph.Content.some(element => element.Get_Type() === para_Math), "The equation follows the control");
					assert.ok(paragraphText(paragraph).endsWith("After"), "Following text stays with the inline equation");
				}
				for (const textBefore of ["", "Before"]) {
					initDocument();
					element.innerHTML = "<div>" + textBefore + block + equation + "After</div>";
					const processor = new AscCommon.PasteProcessor(AscTest.Editor, false, false, false);
					processor._Execute(element, {}, true, true, false);
					// When the OOXML reader is absent, insertion into the document removes empty math objects.
					const content = processor.aContent;
					const index = textBefore ? 1 : 0;
					assert.strictEqual(content.length, index + 2);
					if (textBefore)
						assert.strictEqual(paragraphText(content[0]), textBefore);
					assertBlock(assert, content[index], undefined, ["Inside"]);
					assertEquationAndText(content[index + 1]);
				}

				const displayEquation = "<!--[if gte msEquation 12]><m:oMathPara><m:oMath><m:r>x</m:r></m:oMath></m:oMathPara><![endif]-->";
				for (const [breaks, expectedText] of [["<br>", "Before\n"], ["<br><br>", "Before\n\n"]]) {
					initDocument();
					element.innerHTML = "<div>Before" + breaks + equation + block + "</div>";
					const processor = new AscCommon.PasteProcessor(AscTest.Editor, false, false, false);
					processor._Execute(element, {}, true, true, false);
					const content = processor.aContent;
					assert.strictEqual(content.length, 2, breaks + " before inline equation");
					assert.strictEqual(paragraphText(content[0]), expectedText, breaks + " stays before inline equation");
					assert.ok(content[0].Content.findIndex(item => item.Get_Type() === para_Math) > 0, "The inline equation follows the break");
					assertBlock(assert, content[1], undefined, ["Inside"]);
				}

				initDocument();
				element.innerHTML = "<div>Before<br>" + displayEquation + block + "</div>";
				const displayProcessor = new AscCommon.PasteProcessor(AscTest.Editor, false, false, false);
				displayProcessor._Execute(element, {}, true, true, false);
				assert.strictEqual(displayProcessor.aContent.length, 3);
				assert.strictEqual(paragraphText(displayProcessor.aContent[0]), "Before");
				assertBlock(assert, displayProcessor.aContent[2], undefined, ["Inside"]);

				initDocument();
				const table = AscTest.CreateTable(2, 1);
				logicDocument.AddToContent(0, table);
				AscTest.SelectTableCells(table, 0, 0, 0, 1);
				assert.true(logicDocument.IsTableCellSelection());
				assert.deepEqual(await pasteHtml(block + equation + "After"), {ok: true, calls: 1});
				const firstCell = table.Content[0].Content[0].GetContent();
				const secondCell = table.Content[1].Content[0].GetContent();
				assert.strictEqual(firstCell.Content.length, 2);
				assertBlock(assert, firstCell.Content[0], undefined, ["Inside"]);
				assert.true(firstCell.Content[1].IsEmpty());
				assert.strictEqual(secondCell.Content.length, 1);
				assertEquationAndText(secondCell.Content[0]);
			} finally {
				element.remove();
				clipboard.pastedFrom = pastedFrom;
				Asc.Addons = addons;
			}
		});

		const textFormMarkup = '<w:TextForm MaxCharacters="2" MultiLine="t"></w:TextForm>';

		QUnit.test("applies explicit text form properties only when Form=t", async function (assert) {
			if (!AscCommon.IsSupportOFormFeature()) {
				assert.ok(true, "Forms addon is not loaded");
				return;
			}

			for (const attribute of [' Form="t"', "", ' Form="f"']) {
				const [control] = await pasteIntoEmptyDocument(assert, "<p><w:Sdt" + attribute + ">" + textFormMarkup + "ab</w:Sdt></p>");
				const isForm = attribute === ' Form="t"';
				assert.strictEqual(control.IsForm(), isForm);
				assert.strictEqual(control.IsTextForm(), isForm);
				if (isForm) {
					const properties = control.GetTextFormPr();
					assert.strictEqual(properties.GetMaxCharacters(), 2);
					assert.true(properties.GetMultiLine());
				}

				control.SetThisElementCurrent();
				control.MoveCursorToEndPos();
				control.Add(new AscWord.CRunText(99));
				assert.strictEqual(control.GetInnerText(), isForm ? "ab" : "abc");
			}
		});

		QUnit.test("preserves default, fixed and paragraph-wrapped text forms", async function (assert) {
			if (!AscCommon.IsSupportOFormFeature()) {
				assert.ok(true, "Forms addon is not loaded");
				return;
			}

			for (const [markup, text, fixed] of [
				['<p><w:Sdt Form="t">ab</w:Sdt> tail</p>', "ab", false],
				['<p><w:Sdt Form="t" Fixed="t" FixedWidth="53" FixedHeight="11">ab</w:Sdt></p>', "ab", true],
				['<w:Sdt Form="t"><p>Text</p></w:Sdt>', "Text", false]
			]) {
				const [control] = await pasteIntoEmptyDocument(assert, markup);
				assert.ok(control instanceof CInlineLevelSdt);
				assert.true(control.IsForm());
				assert.true(control.IsTextForm());
				assert.strictEqual(control.IsFixedForm(), fixed);
				assert.strictEqual(control.GetTextFormPr().GetMaxCharacters(), -1);
				assert.strictEqual(control.GetInnerText(), text);
				if (markup.includes("tail"))
					assert.strictEqual(paragraphText(logicDocument.Content[0]), "ab tail");
			}
		});

		QUnit.test("keeps nested form properties when importing complex content controls", async function (assert) {
			if (!AscCommon.IsSupportOFormFeature()) {
				assert.ok(true, "Forms addon is not loaded");
				return;
			}

			for (const attribute of [' Form="t"', "", ' Form="f"']) {
				const markup = '<p><w:Sdt Key="ParentKey" ComplexForm="t" ComplexFormType="0"' + attribute
					+ '>before <w:Sdt Key="ChildKey" Form="t">' + textFormMarkup + "ab</w:Sdt> after</w:Sdt></p>";
				const [parent, child] = await pasteIntoEmptyDocument(assert, markup);
				const isForm = attribute === ' Form="t"';
				assert.strictEqual(parent.IsComplexForm(), isForm);
				assert.strictEqual(parent.IsForm(), isForm);
				assert.strictEqual(child.GetParent(), parent);
				assert.strictEqual(child.GetTextFormPr().GetMaxCharacters(), 2);
				assert.strictEqual(child.GetContentControlPr().FormPr.GetKey(), isForm ? "ParentKey" : "ChildKey");
				assert.strictEqual(paragraphText(logicDocument.Content[0]), "before ab after");
			}
		});

		QUnit.test("pastes an ordinary block without form support", async function (assert) {
			await withFormsDisabled(async function () {
				assert.false(AscCommon.IsSupportOFormFeature());
				const controls = await pasteIntoEmptyDocument(assert, '<w:Sdt Title="Block"><p>Text</p></w:Sdt>');
				assert.strictEqual(controls.length, 1);
				assertBlock(assert, controls[0], "Block", ["Text"]);
				assert.strictEqual(logicDocument.Content[0], controls[0]);
				assert.strictEqual(logicDocument.Content.length, 2);
				assert.true(logicDocument.Content[1].IsEmpty());
			});
		});

		QUnit.test("retains the HTML paste behavior of date, checkbox and list controls", async function (assert) {
			const checkControls = async function () {
				const [checkbox] = await pasteIntoEmptyDocument(assert,
					'<p><w:Sdt CheckBox="t" CheckBoxIsChecked="t">☑</w:Sdt></p>');
				assert.true(checkbox.IsCheckBoxChecked());

				for (const type of ["DropDown", "ComboBox"]) {
					const [list] = await pasteIntoEmptyDocument(assert, '<p><w:Sdt ' + type
						+ '="t"><w:ListItem ListValue="item-key" DataValue="Item caption"></w:ListItem>Item caption</w:Sdt></p>');
					assert.true(list.IsComboBox());
					assert.strictEqual(list.GetComboBoxPr().GetItemDisplayText(0), "Item caption");
					assert.strictEqual(list.GetComboBoxPr().GetItemValue(0), "item-key");
				}
			};
			await checkControls();
			if (AscCommon.IsSupportOFormFeature()) {
				const [date] = await pasteIntoEmptyDocument(assert,
					'<p><w:Sdt MapToDateTime="t" Date="2026-01-02T00:00:00Z">02.01.2026</w:Sdt></p>');
				assert.strictEqual(date.GetDatePickerPr().GetFullDate(), "2026-01-02T00:00:00Z");
				await withFormsDisabled(checkControls);
			}
		});

		QUnit.test("skips word sdt branch when pasting html in presentation mode", function (assert) {
			const ids = AscCommon.PasteElementsId;
			const isDocument = ids.g_bIsDocumentCopyPaste;
			const isPdf = ids.g_bIsPDFCopyPaste;
			ids.g_bIsDocumentCopyPaste = false;
			const element = document.createElement("div");
			document.body.appendChild(element);
			try {
				for (const pdf of [false, true]) {
					ids.g_bIsPDFCopyPaste = pdf;
					for (const [markup, text] of [
						['<w:Sdt Title="Block"><p>Slide text</p></w:Sdt>', "Slide text"],
						["<p><w:Sdt>Inline</w:Sdt></p>", "Inline"]
					]) {
						element.innerHTML = markup;
						const processor = new AscCommon.PasteProcessor(AscTest.Editor, false, false, false);
						const shape = pdf ? new AscPDF.CPdfShape() : new AscFormat.CShape();
						shape.setTxBody(AscFormat.CreateTextBodyFromString("", AscTest.DrawingDocument, shape));
						processor._Execute(element, {}, true, true, false, [shape], [], []);
						assert.strictEqual(shape.getDocContent().GetText({ParaSeparator: ""}), text, pdf ? "PDF" : "Slide");
					}
				}
			} finally {
				element.remove();
				ids.g_bIsDocumentCopyPaste = isDocument;
				ids.g_bIsPDFCopyPaste = isPdf;
			}
		});

		QUnit.test("pastes block content controls into presentation drawing content as paragraphs", async function (assert) {
			initDocument();
			assert.true(AscCommon.PasteElementsId.g_bIsDocumentCopyPaste, "Word paste mode is active");
			const drawingObjects = logicDocument.DrawingObjects;
			const previousTextSelection = drawingObjects.selection.textSelection;
			const previousDocPosType = logicDocument.GetDocPosType();
			try {
				for (const [initialText, moveToEnd, markup, expected] of [
					["", false, '<w:Sdt Title="Block"><p>Text</p><p>Second</p></w:Sdt>', ["Text", "Second", ""]],
					["Title", true, '<w:Sdt Title="Block"><p>Text</p></w:Sdt>', ["TitleText", ""]],
					["", false, '<p>First</p><w:Sdt Title="Block"><p>Second</p></w:Sdt>', ["First", "Second", ""]],
					["Title", true, '<w:Sdt Form="t">Inline</w:Sdt>', ["TitleInline"]],
					["", false, '<p><w:Sdt Form="t">Inline</w:Sdt></p>', ["Inline", ""]]
				]) {
					const shape = new AscFormat.CShape();
					shape.setTxBody(AscFormat.CreateTextBodyFromString(initialText, AscTest.DrawingDocument, shape));
					const content = shape.getDocContent();
					assert.true(content.bPresentation, "Target drawing content is in presentation mode");
					if (moveToEnd)
						content.Content[0].MoveCursorToEndPos();
					else
						content.Content[0].MoveCursorToStartPos();

					drawingObjects.selection.textSelection = shape;
					logicDocument.SetDocPosType(docpostype_DrawingObjects);

					assert.deepEqual(await pasteHtml(markup), {ok: true, calls: 1}, markup);
					assert.strictEqual(content.Content.length, expected.length, markup);
					assert.deepEqual(content.Content.map(paragraphText), expected, markup);
					assert.true(content.Content.every(element => element instanceof AscWord.Paragraph), markup);
					assert.strictEqual(content.GetAllContentControls().length, 0, markup);
					assert.strictEqual(logicDocument.GetAllContentControls().length, 0, markup);
				}
			} finally {
				drawingObjects.selection.textSelection = previousTextSelection;
				logicDocument.SetDocPosType(previousDocPosType);
			}
		});

		QUnit.test("pastes block content controls into presentation drawings inside headers and notes", async function (assert) {
			const editor = AscTest.Editor;
			const isDocumentEditor = editor.isDocumentEditor;
			editor.isDocumentEditor = true;
			const drawingObjects = logicDocument.DrawingObjects;
			const previousTextSelection = drawingObjects.selection.textSelection;
			const previousDocPosType = logicDocument.GetDocPosType();
			const previousCurHdrFtr = logicDocument.HdrFtr.CurHdrFtr;
			const previousCurFootnote = logicDocument.Footnotes.CurFootnote;
			const previousCurEndnote = logicDocument.Endnotes.CurEndnote;
			try {
				const targets = [
					["header", () => {
						const header = new CHeaderFooter(logicDocument.HdrFtr, logicDocument, logicDocument.DrawingDocument, hdrftr_Header);
						AscTest.GetFinalSection().Set_Header_Default(header);
						logicDocument.SetDocPosType(docpostype_HdrFtr);
						logicDocument.HdrFtr.CurHdrFtr = header;
						assert.strictEqual(logicDocument.GetDocPosType(), docpostype_HdrFtr);
						return header.Content;
					}],
					["footnote", () => {
						logicDocument.AddFootnote();
						assert.strictEqual(logicDocument.GetDocPosType(), docpostype_Footnotes);
						return logicDocument.Footnotes.CurFootnote;
					}],
					["endnote", () => {
						logicDocument.AddEndnote();
						assert.strictEqual(logicDocument.GetDocPosType(), docpostype_Endnotes);
						return logicDocument.Endnotes.CurEndnote;
					}]
				];

				for (const [label, enterContainer] of targets) {
					for (const [markup, expected] of [
						['<w:Sdt Title="Block"><p>Text</p><p>Second</p></w:Sdt>', ["Text", "Second", ""]],
						['<p>First</p><w:Sdt Title="Block"><p>Second</p></w:Sdt>', ["First", "Second", ""]]
					]) {
						logicDocument.SetDocPosType(docpostype_Content);
						initDocument();
						const container = enterContainer();
						const shape = new AscFormat.CShape();
						shape.setTxBody(AscFormat.CreateTextBodyFromString("", AscTest.DrawingDocument, shape));
						const content = shape.getDocContent();
						assert.true(content.bPresentation, label + " drawing content is in presentation mode");
						content.Content[0].MoveCursorToStartPos();

						drawingObjects.selection.textSelection = shape;
						container.SetDocPosType(docpostype_DrawingObjects);

						assert.deepEqual(await pasteHtml(markup), {ok: true, calls: 1}, label + ": " + markup);
						assert.deepEqual(content.Content.map(paragraphText), expected, label + ": " + markup);
						assert.true(content.Content.every(element => element instanceof AscWord.Paragraph), label + ": " + markup);
						assert.strictEqual(content.GetAllContentControls().length, 0, label + ": " + markup);
					}

					logicDocument.SetDocPosType(docpostype_Content);
					initDocument();
					const container = enterContainer();
					assert.strictEqual(container.GetDocPosType(), docpostype_Content, label + " text mode");
					assert.deepEqual(await pasteHtml('<w:Sdt Title="Block"><p>Text</p></w:Sdt>'), {ok: true, calls: 1}, label + " text");
					const controls = container.GetAllContentControls();
					assert.strictEqual(controls.length, 1, label + " preserves block SDT outside presentation drawings");
					assertBlock(assert, controls[0], "Block", ["Text"]);
				}
			} finally {
				logicDocument.SetDocPosType(docpostype_Content);
				initDocument();
				logicDocument.ClearListsCache();
				logicDocument.HdrFtr.CurHdrFtr = previousCurHdrFtr;
				logicDocument.Footnotes.CurFootnote = previousCurFootnote;
				logicDocument.Endnotes.CurEndnote = previousCurEndnote;
				drawingObjects.selection.textSelection = previousTextSelection;
				logicDocument.SetDocPosType(previousDocPosType);
				editor.isDocumentEditor = isDocumentEditor;
			}
		});

		QUnit.test("preserves pasted text from links and content controls in a header chart title", async function (assert) {
			const editor = AscTest.Editor;
			const drawingObjects = logicDocument.DrawingObjects;
			const previousChartSelection = drawingObjects.selection.chartSelection;
			const previousDocPosType = logicDocument.GetDocPosType();
			const previousHeader = logicDocument.HdrFtr.CurHdrFtr;
			const isDocumentEditor = editor.isDocumentEditor;
			try {
				editor.isDocumentEditor = true;
				AscFormat.CHART_STYLE_MANAGER.init();
				const radioButton = '<w:Sdt CheckBox="t" CheckBoxIsChecked="f" CheckBoxValueUnchecked="○" '
					+ 'CheckBoxFontUnchecked="Segoe UI Symbol" GroupKey="Group 1" Form="t" Text="Choice 1"></w:Sdt>';
				for (const [markup, expected] of [
					['<p>Before <a href="https://example.com">caption</a> after</p>', ["Before caption after", ""]],
					['<w:Sdt Title="Block"><p>First</p><p>Second</p></w:Sdt>', ["First", "Second", ""]],
					["<p>Before " + radioButton + " after</p>", ["Before ○Choice 1 after", ""]]
				]) {
					logicDocument.SetDocPosType(docpostype_Content);
					initDocument();
					const header = new CHeaderFooter(logicDocument.HdrFtr, logicDocument, logicDocument.DrawingDocument, hdrftr_Header);
					AscTest.GetFinalSection().Set_Header_Default(header);
					logicDocument.HdrFtr.CurHdrFtr = header;
					logicDocument.SetDocPosType(docpostype_HdrFtr);
					header.Content.SetDocPosType(docpostype_DrawingObjects);

					const chartSpace = new AscFormat.CChartSpace();
					chartSpace.setChart(new AscFormat.CChart());
					const title = new AscFormat.CTitle();
					chartSpace.chart.setTitle(title);
					title.setTx(new AscFormat.CChartText());
					title.tx.setRich(AscFormat.CreateTextBodyFromString("", AscTest.DrawingDocument, title));
					chartSpace.selection.textSelection = title;
					drawingObjects.selection.chartSelection = chartSpace;
					const content = title.getDocContent();
					content.Content[0].MoveCursorToStartPos();

					assert.deepEqual(await pasteHtml(markup), {ok: true, calls: 1}, markup);
					assert.deepEqual(content.Content.map(paragraphText), expected, markup);
					assert.strictEqual(content.GetAllContentControls().length, 0, markup);
				}
			} finally {
				logicDocument.SetDocPosType(docpostype_Content);
				initDocument();
				logicDocument.HdrFtr.CurHdrFtr = previousHeader;
				drawingObjects.selection.chartSelection = previousChartSelection;
				logicDocument.SetDocPosType(previousDocPosType);
				editor.isDocumentEditor = isDocumentEditor;
			}
		});

		QUnit.test("pastes block content controls into selected table cells", async function (assert) {
			function selectTable(rows) {
				initDocument();
				const table = AscTest.CreateTable(rows, 2);
				logicDocument.AddToContent(0, table);
				const cells = table.Content.map(row => row.Content.map(cell => cell.GetContent()));
				cells[0].forEach((content, index) => {
					const run = AscTest.CreateRun();
					run.AddText("old" + index);
					content.Content[0].AddToContent(0, run);
				});
				AscTest.SelectTableCells(table, 0, 0, 1, rows - 1);
				assert.true(logicDocument.IsTableCellSelection());
				return cells;
			}

			const block = '<w:Sdt Title="Block"><p>Text</p><p>Second paragraph</p></w:Sdt>';
			async function pasteUndoRedo() {
				const [row] = selectTable(1);
				assert.deepEqual(await pasteHtml(block), {ok: true, calls: 1});
				function assertPasted() {
					for (const cell of row) {
						assert.strictEqual(cell.Content.length, 2);
						assertBlock(assert, cell.Content[0], "Block", ["Text", "Second paragraph"]);
						assert.true(cell.Content[1].IsEmpty());
					}
				}
				assertPasted();
				logicDocument.Document_Undo();
				assert.deepEqual(row.map(cell => cell.Content.length), [1, 1]);
				assert.deepEqual(row.map(cell => paragraphText(cell.GetAllParagraphs()[0])), ["old0", "old1"]);
				logicDocument.Document_Redo();
				assertPasted();
			}

			await pasteUndoRedo();
			if (AscCommon.IsSupportOFormFeature())
				await withFormsDisabled(pasteUndoRedo);

			for (const [markup, first, second] of [
				["<p>First</p>" + block, "First", ["Text", "Second paragraph"]],
				["<p><br></p>" + block, "", ["Text", "Second paragraph"]],
				["<p>&nbsp;</p>" + block, "\u00a0", ["Text", "Second paragraph"]],
				["<w:Sdt><p>One</p></w:Sdt> <w:Sdt><p>Two</p></w:Sdt>", ["One"], ["Two"]],
				["<w:Sdt><p>One</p></w:Sdt>\n  <w:Sdt><p>Two</p></w:Sdt>", ["One"], ["Two"]]
			]) {
				const cells = selectTable(2);
				assert.deepEqual(await pasteHtml(markup), {ok: true, calls: 1});
				for (let row = 0; row < cells.length; row++) {
					const expected = row === 0 ? first : second;
					for (const cell of cells[row]) {
						const element = cell.Content[0];
						if (Array.isArray(expected)) {
							assert.strictEqual(cell.Content.length, 2);
							assertBlock(assert, element, undefined, expected);
							assert.true(cell.Content[1].IsEmpty());
						} else {
							assert.strictEqual(cell.Content.length, expected === "" ? 2 : 1, markup);
							assert.ok(element instanceof AscWord.Paragraph);
							assert.strictEqual(paragraphText(element), expected);
							if (expected === "")
								assert.true(cell.Content[1].IsEmpty());
						}
					}
				}
			}
		});
	});

	for (const isEndnote of [false, true]) {
		QUnit.test((isEndnote ? 'endnote' : 'footnote') + ' internal number keeps its copy value', function (assert) {
			const done = assert.async();
			AscTest.ClearDocument();
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			const controller = isEndnote ? logicDocument.Endnotes : logicDocument.Footnotes;
			const method = isEndnote ? 'CreateEndnote' : 'CreateFootnote';
			const original = controller[method];
			controller[method] = function () {
				const note = original.call(this);
				note.LogicDocument = logicDocument;
				return note;
			};
			let note;
			try {
				note = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
			} finally {
				controller[method] = original;
			}
			const paragraph = note.Content[0];
			const marker = paragraph.Content[0].Content[0];
			const originalReference = note.Ref;
			AscTest.SelectParagraphRange(paragraph, 0, 1);
			const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
			const processor = new AscCommon.PasteProcessor(AscTest.Editor, false, false, false, false);
			const result = processor.ReadFromBinary(binary.slice('docData;'.length));
			const readMarker = result.content[0].Content.flatMap(run => run.Content || [])
				.find(item => item.Type === marker.Type);
			assert.ok(readMarker, 'the native copy contains the internal marker');
			assert.strictEqual(readMarker.ClipboardText, marker.private_GetString());
			assert.strictEqual(note.Ref, originalReference, 'copy keeps the external reference');
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
				undefined, undefined, undefined, function () {
					const items = logicDocument.Content[0].Content.flatMap(run => run.Content || []);
					assert.notOk(items.some(item => item.Type === marker.Type), 'the body has no internal marker');
					assert.ok(logicDocument.GetText().includes(marker.private_GetString()),
						'the body contains the copied number');
					assert.strictEqual(note.Ref, originalReference, 'paste keeps the external reference');
					const history = AscCommon.History;
					const point = history.Points[history.Index];
					history.CollaborativeEditing.Refresh_DCChanges();
					let readItems = 0;
					for (const entry of point.Items) {
						if (!entry.Data.Items || !entry.Binary)
							continue;
						const stream = new AscCommon.FT_Stream2(history.BinaryWriter.data,
							history.BinaryWriter.GetCurPosition());
						stream.Seek2(entry.Binary.Pos);
						stream.GetString2();
						stream.GetLong();
						const change = new entry.Data.constructor(entry.Class);
						change.ReadFromBinary(stream);
						readItems++;
					}
					assert.ok(readItems > 0, 'history changes can be decoded after refresh');
					const pastedText = logicDocument.Content[0].GetText();
					logicDocument.Document_Undo();
					assert.notStrictEqual(logicDocument.Content[0].GetText(), pastedText);
					logicDocument.Document_Redo();
					assert.strictEqual(logicDocument.Content[0].GetText(), pastedText);
					assert.strictEqual(note.Ref, originalReference);
					logicDocument.SetDocPosType(docpostype_Content);
					AscTest.ClearDocument();
					done();
				});
		});
	}
	QUnit.test('copied note markers keep their captured value when copied again', function (assert) {
		for (const Marker of [AscWord.CRunFootnoteRef, AscWord.CRunEndnoteRef]) {
			const marker = new Marker(null);
			marker.ClipboardText = 'iii';
			assert.strictEqual(marker.Copy().ClipboardText, 'iii');
			assert.strictEqual(marker.Copy().Copy().ClipboardText, 'iii');
		}
	});
	QUnit.test('text-only extraction keeps a captured note number between adjacent text', function (assert) {
		AscTest.ClearDocument();
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		const run = AscTest.AddTextToParagraph(paragraph, 'ab');
		const marker = new AscWord.CRunEndnoteRef(null);
		marker.ClipboardText = 'iii';
		run.AddToContent(1, marker);
		const processor = new AscCommon.PasteProcessor(AscTest.Editor, false, false, false, false);
		assert.ok(processor._getTextFromContent([paragraph], {Numbering: false}).includes('aiiib'));
		AscTest.ClearDocument();
	});
	for (const isEndnote of [false, true]) {
		QUnit.test((isEndnote ? 'endnote' : 'footnote')
			+ ' pasted number and next edit apply to another document run', function (assert) {
			const done = assert.async();
			AscTest.ClearDocument();
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			const controller = isEndnote ? logicDocument.Endnotes : logicDocument.Footnotes;
			const method = isEndnote ? 'CreateEndnote' : 'CreateFootnote';
			const create = controller[method];
			controller[method] = function () {
				const note = create.call(this);
				note.LogicDocument = logicDocument;
				return note;
			};
			const note = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
			controller[method] = create;
			const originalReference = note.Ref;
			AscTest.SelectParagraphRange(note.Content[0], 0, 1);
			const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
				undefined, undefined, undefined, function () {
					const history = AscCommon.History;
					const firstPoint = history.Points[history.Index];
					const sender = logicDocument.Content[0].Content.find(run => run.Content
						&& run.Content.some(item => item.Type === para_Text));
					let recipient;
					try {
						recipient = AscFormat.ExecuteNoHistory(function () {
							const document = new AscWord.CDocument(AscTest.DrawingDocument, true);
							document.Api = AscTest.Editor;
							const run = AscTest.CreateRun();
							document.Content[0].AddToContent(0, run);
							return run;
						}, null, []);
					} finally {
						AscCommon.History.Set_LogicDocument(logicDocument);
						AscCommon.CollaborativeEditing.SetLogicDocument(logicDocument);
						AscTest.DrawingDocument.m_oLogicDocument = logicDocument;
						AscTest.Editor.WordControl.m_oLogicDocument = logicDocument;
						AscTest.Editor.WordControl.m_oDrawingDocument.m_oLogicDocument = logicDocument;
					}
					assert.strictEqual(history.Document, logicDocument);
					assert.strictEqual(AscCommon.CollaborativeEditing.GetLogicDocument(), logicDocument);
					const senderId = sender.Get_Id();
					const mappedSender = AscCommon.g_oTableId.map[senderId];
					function applyPoint(point) {
						const entries = point.Items.filter(entry => entry.Class === sender && entry.Data.Items);
						AscCommon.g_oTableId.map[senderId] = recipient;
						try {
							for (const entry of entries) {
								const remote = new AscCommon.CCollaborativeChanges();
								assert.ok(remote.Set_FromUndoRedo(entry.Class, entry.Data, entry.Binary));
								assert.ok(remote.Apply_Data(), 'change applies to the matched recipient run');
							}
						} finally {
							AscCommon.g_oTableId.map[senderId] = mappedSender;
						}
						return entries.length;
					}
					history.CollaborativeEditing.Refresh_DCChanges();
					assert.ok(applyPoint(firstPoint) > 0);
					assert.strictEqual(recipient.GetText(), sender.GetText());
					assert.notOk(recipient.Content.some(item => item.Type === (isEndnote
						? para_EndnoteRef : para_FootnoteRef)));
					logicDocument.StartAction(AscDFH.historydescription_Document_PasteHotKey);
					sender.AddText('X');
					logicDocument.FinalizeAction();
					const nextPoint = history.Points[history.Index];
					history.CollaborativeEditing.Refresh_DCChanges();
					assert.ok(applyPoint(nextPoint) > 0);
					assert.strictEqual(recipient.GetText(), sender.GetText());
					assert.ok(recipient.Paragraph.GetText().includes('1X'));
					assert.strictEqual(note.Ref, originalReference);
					logicDocument.SetDocPosType(docpostype_Content);
					AscTest.ClearDocument();
					done();
				});
		});
	}
	QUnit.test('copied footnote number keeps neighboring text in order', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		const originalReference = note.Ref;
		AscTest.AddTextToParagraph(note.Content[0], ' ab');
		AscTest.SelectParagraphRange(note.Content[0], 0, 5);
		const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const count = Object.keys(controller.Footnote).length;
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
			undefined, undefined, undefined, function () {
				const body = logicDocument.Content[0];
				assert.ok(body.GetText().includes('1  ab'));
				assert.notOk(body.Content.flatMap(run => run.Content || [])
					.some(item => item.Type === para_FootnoteRef));
				assert.strictEqual(Object.keys(controller.Footnote).length, count);
				assert.strictEqual(note.Ref, originalReference);
				logicDocument.SetDocPosType(docpostype_Content);
				AscTest.ClearDocument();
				done();
			});
	});
	QUnit.test('copied Roman endnote number stays text after source renumbering', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Endnotes;
		const create = controller.CreateEndnote;
		controller.CreateEndnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddEndnote();
		controller.CreateEndnote = create;
		const marker = note.Content[0].Content[0].Content[0];
		const section = AscTest.GetFinalSection();
		note.SetNumber(3, section, false);
		marker.UpdateNumber(note);
		marker.NumFormat = Asc.c_oAscNumberingFormat.LowerRoman;
		AscTest.SelectParagraphRange(note.Content[0], 0, 1);
		const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		note.SetNumber(4, section, false);
		marker.UpdateNumber(note);
		marker.NumFormat = Asc.c_oAscNumberingFormat.LowerRoman;
		assert.strictEqual(marker.private_GetString(), 'iv');
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const before = Object.keys(controller.Endnote).length;
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
			undefined, undefined, undefined, function () {
				assert.ok(logicDocument.Content[0].GetText().includes('iii'));
				logicDocument.Recalculate();
				assert.ok(logicDocument.Content[0].GetText().includes('iii'));
				assert.strictEqual(Object.keys(controller.Endnote).length, before);
				assert.notOk(logicDocument.Content[0].Content.flatMap(run => run.Content || [])
					.some(item => item.Type === marker.Type));
				logicDocument.SetDocPosType(docpostype_Content);
				AscTest.ClearDocument();
				done();
			});
	});
	QUnit.test('a textual custom footnote mark is copied once with adjacent text', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote('*');
		controller.CreateFootnote = create;
		const noteCount = Object.keys(controller.Footnote).length;
		AscTest.AddTextToParagraph(note.Content[0], 'x');
		AscTest.SelectParagraphRange(note.Content[0], 0, 4);
		const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		const target = AscTest.CreateParagraph();
		logicDocument.AddToContent(1, target);
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.RemoveSelection();
		target.Document_SetThisElementCurrent();
		target.MoveCursorToEndPos();
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
			undefined, undefined, undefined, function () {
				assert.strictEqual(target.GetText(), '* x\r\n');
				assert.strictEqual(Object.keys(controller.Footnote).length, noteCount);
				logicDocument.SetDocPosType(docpostype_Content);
				AscTest.ClearDocument();
				done();
			});
	});
	QUnit.test('drag copy keeps the source footnote reference and captured number', function (assert) {
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		const reference = note.Ref;
		AscTest.SelectParagraphRange(note.Content[0], 0, 1);
		logicDocument.StartAction(AscDFH.historydescription_Document_DragText);
		const content = logicDocument.GetSelectedContent(true);
		const copiedMarker = content.Elements[0].Element.Content.flatMap(run => run.Content || [])
			.find(item => item.Type === para_FootnoteRef);
		assert.ok(copiedMarker);
		assert.strictEqual(copiedMarker.ClipboardText, '1');
		assert.strictEqual(note.Ref, reference);
		logicDocument.CancelAction();
		logicDocument.FinalizeAction(false);
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.ClearDocument();
	});
	QUnit.test('drag move does not convert its note marker to copied text', function (assert) {
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		const content = new AscCommonWord.CSelectedContent();
		let prepared = false;
		const stop = new Error('stop after checking preparation');
		content.CanInsert = () => true;
		content.private_PrepareNoteRefsForInsert = () => { prepared = true; };
		content.PrepareObjectsForInsert = () => { throw stop; };
		assert.throws(() => content.Insert({Paragraph: logicDocument.Content[0]}, true, false), stop);
		assert.notOk(prepared);
		AscTest.ClearDocument();
	});
	QUnit.test('old marker-only paste preserves selection and redo', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		const marker = note.Content[0].Content[0].Content[0];
		const copy = marker.constructor.prototype.Copy;
		marker.constructor.prototype.Copy = function (options) {
			const oldCopy = copy.call(this, options);
			delete oldCopy.ClipboardText;
			return oldCopy;
		};
		AscTest.SelectParagraphRange(note.Content[0], 0, 1);
		let oldBinary;
		try {
			oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		} finally {
			marker.constructor.prototype.Copy = copy;
		}
		assert.ok(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(oldBinary.slice('docData;'.length)));
		assert.notOk(AscCommonWord.IsLegacyNoteMarkerOnlyCopy('DOCY;v5;100;AA=='));
		const originalDecode = AscCommon.Base64.decode;
		let decodedInputLength = 0;
		AscCommon.Base64.decode = function (input, ...args) {
			decodedInputLength = Math.max(decodedInputLength, input.length);
			return originalDecode.call(this, input, ...args);
		};
		try {
			AscCommonWord.IsLegacyNoteMarkerOnlyCopy(oldBinary.slice('docData;'.length));
		} finally {
			AscCommon.Base64.decode = originalDecode;
		}
		assert.ok(decodedInputLength < oldBinary.length - 'docData;'.length,
			'the probe does not decode the whole clipboard payload');
		const target = AscTest.CreateParagraph();
		logicDocument.AddToContent(1, target);
		const run = AscTest.AddTextToParagraph(target, 'TARGET');
		logicDocument.StartAction(AscDFH.historydescription_Document_PasteHotKey);
		run.AddText('!');
		logicDocument.FinalizeAction();
		logicDocument.Document_Undo();
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.SelectParagraphRange(target, 0, 6);
		const before = {text: target.GetText(), index: AscCommon.History.Index,
			points: AscCommon.History.Points.length};
		assert.ok(before.points - before.index > 1, 'redo is available before paste');
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, oldBinary,
			undefined, undefined, undefined, function () {
				assert.strictEqual(target.GetText(), before.text);
				assert.ok(logicDocument.IsSelectionUse(), 'target selection remains');
				assert.strictEqual(AscCommon.History.Index, before.index);
				assert.strictEqual(AscCommon.History.Points.length, before.points);
				logicDocument.RemoveSelection();
				target.MoveCursorToEndPos();
				const cursorText = target.GetText();
				AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, oldBinary,
					undefined, undefined, undefined, function () {
						assert.strictEqual(target.GetText(), cursorText);
						assert.notOk(logicDocument.IsSelectionUse(), 'cursor remains without selection');
						assert.strictEqual(AscCommon.History.Index, before.index);
						assert.strictEqual(AscCommon.History.Points.length, before.points);
						logicDocument.SetDocPosType(docpostype_Content);
						AscTest.ClearDocument();
						done();
					});
			});
	});
	QUnit.test('direct special paste of an old marker keeps selected text', function (assert) {
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		const marker = note.Content[0].Content[0].Content[0];
		const copy = marker.constructor.prototype.Copy;
		marker.constructor.prototype.Copy = function (options) {
			const copied = copy.call(this, options);
			delete copied.ClipboardText;
			return copied;
		};
		AscTest.SelectParagraphRange(note.Content[0], 0, 1);
		let oldBinary;
		try {
			oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		} finally {
			marker.constructor.prototype.Copy = copy;
		}
		assert.ok(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(oldBinary.slice('docData;'.length)));
		const target = AscTest.CreateParagraph();
		logicDocument.AddToContent(1, target);
		AscTest.AddTextToParagraph(target, 'TARGET');
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.SelectParagraphRange(target, 0, 6);
		const before = target.GetText();
		const helper = AscCommon.g_specialPasteHelper;
		const oldData = helper.specialPasteData;
		const clipboard = AscCommon.g_clipboardBase;
		const oldInit = clipboard.initSpecialPasteData;
		helper.specialPasteData = {
			_format: AscCommon.c_oAscClipboardDataFormat.Internal,
			data1: oldBinary,
		};
		clipboard.initSpecialPasteData = callback => callback();
		try {
			AscCommon.DocumentEditorApi.prototype.asc_SpecialPasteData.call(AscTest.Editor,
				Asc.c_oSpecialPasteProps.destinationFormatting, true);
			assert.strictEqual(target.GetText(), before);
			assert.ok(logicDocument.IsSelectionUse());
		} finally {
			clipboard.initSpecialPasteData = oldInit;
			helper.specialPasteData = oldData;
			AscTest.ClearDocument();
		}
	});
	QUnit.test('old marker-only HTML paste keeps the selection', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		const marker = note.Content[0].Content[0].Content[0];
		const copy = marker.constructor.prototype.Copy;
		marker.constructor.prototype.Copy = function (options) {
			const oldCopy = copy.call(this, options);
			delete oldCopy.ClipboardText;
			return oldCopy;
		};
		AscTest.SelectParagraphRange(note.Content[0], 0, 1);
		let oldBinary;
		try {
			oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		} finally {
			marker.constructor.prototype.Copy = copy;
		}
		const html = document.createElement('div');
		const paragraph = document.createElement('p');
		paragraph.className = oldBinary;
		paragraph.textContent = '1';
		html.appendChild(paragraph);
		const target = AscTest.CreateParagraph();
		logicDocument.AddToContent(1, target);
		AscTest.AddTextToParagraph(target, 'TARGET');
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.SelectParagraphRange(target, 0, 6);
		const before = target.GetText();
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.HtmlElement, html,
			undefined, undefined, undefined, function () {
				assert.strictEqual(target.GetText(), before);
				assert.ok(logicDocument.IsSelectionUse());
				logicDocument.SetDocPosType(docpostype_Content);
				AscTest.ClearDocument();
				done();
			});
	});
	for (const revision of [
		{type: reviewtype_Add, move: null, name: 'insertion'},
		{type: reviewtype_Remove, move: null, name: 'deletion'},
		{type: reviewtype_Add, move: Asc.c_oAscRevisionsMove.MoveTo, name: 'move to'},
		{type: reviewtype_Remove, move: Asc.c_oAscRevisionsMove.MoveFrom, name: 'move from'},
	]) {
		QUnit.test('old marker with ' + revision.name + ' revision keeps the target selection', function (assert) {
			const done = assert.async();
			AscTest.ClearDocument();
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			const controller = logicDocument.Footnotes;
			const create = controller.CreateFootnote;
			controller.CreateFootnote = function () {
				const note = create.call(this);
				note.LogicDocument = logicDocument;
				return note;
			};
			const note = logicDocument.AddFootnote();
			controller.CreateFootnote = create;
			const run = note.Content[0].Content[0];
			const reviewInfo = new AscWord.ReviewInfo();
			if (revision.move !== null)
				reviewInfo.SetMove(revision.move);
			run.SetReviewTypeWithInfo(revision.type, reviewInfo, false);
			const runCopy = run.Copy;
			if (revision.move !== null) {
				run.Copy = function (...args) {
					const copiedRun = runCopy.apply(this, args);
					copiedRun.GetReviewInfo().SetMove(revision.move);
					return copiedRun;
				};
			}
			const marker = run.Content[0];
			const copy = marker.constructor.prototype.Copy;
			marker.constructor.prototype.Copy = function (options) {
				const oldCopy = copy.call(this, options);
				delete oldCopy.ClipboardText;
				return oldCopy;
			};
			let oldBinary;
			try {
				AscTest.SelectParagraphRange(note.Content[0], 0, 1);
				oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
			} finally {
				run.Copy = runCopy;
				if (revision.move !== null)
					reviewInfo.SetMove(revision.move);
				marker.constructor.prototype.Copy = copy;
			}
			const data = oldBinary.slice('docData;'.length);
			const header = /^DOCY;v\d+;(\d+);/.exec(data);
			const bytes = AscCommon.Base64.decode(data.slice(header[0].length), false, Number(header[1]));
			const readLong = pos => (bytes[pos] | (bytes[pos + 1] << 8)
				| (bytes[pos + 2] << 16) | (bytes[pos + 3] << 24)) >>> 0;
			let documentOffset;
			for (let pos = 1; pos < 1 + bytes[0] * 5; pos += 5) {
				if (bytes[pos] === c_oSerTableTypes.Document)
					documentOffset = readLong(pos + 1);
			}
			const paragraphOffset = documentOffset + 4;
			const paragraphEnd = paragraphOffset + 5 + readLong(paragraphOffset + 1);
			let firstContentType;
			for (let pos = paragraphOffset + 5; pos < paragraphEnd; pos += 5 + readLong(pos + 1)) {
				if (bytes[pos] === c_oSerParType.Content)
					firstContentType = bytes[pos + 5];
			}
			assert.strictEqual(firstContentType, revision.move === Asc.c_oAscRevisionsMove.MoveTo
				? c_oSerParType.MoveTo : revision.move === Asc.c_oAscRevisionsMove.MoveFrom
					? c_oSerParType.MoveFrom : revision.type === reviewtype_Add
						? c_oSerParType.Ins : c_oSerParType.Del);
			assert.ok(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(oldBinary.slice('docData;'.length)));
			const target = AscTest.CreateParagraph();
			logicDocument.AddToContent(1, target);
			AscTest.AddTextToParagraph(target, 'TARGET');
			logicDocument.SetDocPosType(docpostype_Content);
			AscTest.SelectParagraphRange(target, 0, 6);
			const before = target.GetText();
			AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, oldBinary,
				undefined, undefined, undefined, function () {
					assert.strictEqual(target.GetText(), before);
					assert.ok(logicDocument.IsSelectionUse());
					logicDocument.SetDocPosType(docpostype_Content);
					AscTest.ClearDocument();
					done();
				});
		});
	}
	QUnit.test('two old markers inside a hyperlink keep the target selection', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		const paragraph = note.Content[0];
		const run = paragraph.Content[0];
		const marker = run.Content[0];
		run.AddToContent(1, marker.Copy());
		const link = new ParaHyperlink();
		link.SetParagraph(paragraph);
		link.SetValue('https://example.test');
		paragraph.RemoveFromContent(0, 1);
		link.AddToContentToEnd(run);
		paragraph.AddToContent(0, link);
		const copy = marker.constructor.prototype.Copy;
		marker.constructor.prototype.Copy = function (options) {
			const oldCopy = copy.call(this, options);
			delete oldCopy.ClipboardText;
			return oldCopy;
		};
		let oldBinary;
		try {
			AscTest.SelectParagraphRange(paragraph, 0, 2);
			oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		} finally {
			marker.constructor.prototype.Copy = copy;
		}
		assert.ok(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(oldBinary.slice('docData;'.length)));
		const target = AscTest.CreateParagraph();
		logicDocument.AddToContent(1, target);
		AscTest.AddTextToParagraph(target, 'TARGET');
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.SelectParagraphRange(target, 0, 6);
		const before = target.GetText();
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, oldBinary,
			undefined, undefined, undefined, function () {
				assert.strictEqual(target.GetText(), before);
				assert.ok(logicDocument.IsSelectionUse());
				logicDocument.SetDocPosType(docpostype_Content);
				AscTest.ClearDocument();
				done();
			});
	});
	QUnit.test('old marker with a selected paragraph boundary is not empty', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		const marker = note.Content[0].Content[0].Content[0];
		const copy = marker.constructor.prototype.Copy;
		marker.constructor.prototype.Copy = function (options) {
			const oldCopy = copy.call(this, options);
			delete oldCopy.ClipboardText;
			return oldCopy;
		};
		AscTest.SelectParagraph(note.Content[0]);
		let oldBinary;
		try {
			oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		} finally {
			marker.constructor.prototype.Copy = copy;
		}
		assert.notOk(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(oldBinary.slice('docData;'.length)));
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, oldBinary,
			undefined, undefined, undefined, function () {
				assert.strictEqual(logicDocument.Content.length, 2, 'selected paragraph boundary remains');
				AscTest.ClearDocument();
				done();
			});
	});
	QUnit.test('the legacy marker probe skips comments before ordinary copied text', function (assert) {
		AscTest.ClearDocument();
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		AscTest.AddTextToParagraph(paragraph, 'ordinary text');
		const commentData = new AscCommon.CCommentData();
		commentData.Set_Text('x'.repeat(16000));
		const comment = new AscCommon.CComment(logicDocument.Comments, commentData);
		logicDocument.Comments.Add(comment);
		AscTest.SelectParagraph(paragraph);
		const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start().slice('docData;'.length);
		assert.ok(binary.length > 16000, 'the clipboard contains the long comment');
		const decode = AscCommon.Base64.decode;
		let totalInput = 0;
		AscCommon.Base64.decode = function (input, ...args) {
			totalInput += input.length;
			return decode.call(this, input, ...args);
		};
		try {
			assert.notOk(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(binary));
		} finally {
			AscCommon.Base64.decode = decode;
			logicDocument.RemoveComment(comment.GetId(), false, false);
		}
		assert.ok(totalInput < binary.length / 2, 'the probe does not decode the comment');
		AscTest.ClearDocument();
	});
	for (const isEndnote of [false, true]) {
		QUnit.test('copying an outer ' + (isEndnote ? 'endnote' : 'footnote')
			+ ' reference can be undone without orphan notes', function (assert) {
			const done = assert.async();
			AscTest.ClearDocument();
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			const controller = isEndnote ? logicDocument.Endnotes : logicDocument.Footnotes;
			const method = isEndnote ? 'CreateEndnote' : 'CreateFootnote';
			const notes = isEndnote ? controller.Endnote : controller.Footnote;
			const create = controller[method];
			controller[method] = function () {
				const note = create.call(this);
				note.LogicDocument = logicDocument;
				return note;
			};
			const note = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
			controller[method] = create;
			const reference = note.Ref;
			AscTest.AddTextToParagraph(note.Content[0], 'note text');
			const body = logicDocument.Content[0];
			AscTest.SelectParagraphRange(body, 0, 1);
			const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
			assert.strictEqual(note.Ref, reference);
			assert.notOk(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(binary.slice('docData;'.length)));
			body.MoveCursorToEndPos();
			const before = Object.keys(notes).length;
			AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
				undefined, undefined, undefined, function () {
					assert.strictEqual(Object.keys(notes).length, before + 1);
					const references = body.Content.flatMap(run => run.Content || [])
						.filter(item => item.Type === (isEndnote ? para_EndnoteReference : para_FootnoteReference));
					assert.strictEqual(references.length, 2);
					assert.strictEqual(references[0].Footnote, note);
					const pastedNote = references[1].Footnote;
					assert.ok(pastedNote && pastedNote !== note);
					assert.ok(pastedNote.Content[0].GetText().includes('note text'));
					const pastedMarker = pastedNote.Content[0].Content.flatMap(run => run.Content || [])
						.find(item => item.Type === (isEndnote ? para_EndnoteRef : para_FootnoteRef));
					assert.strictEqual(pastedMarker.Footnote, pastedNote);
					assert.strictEqual(pastedNote.Ref, references[1]);
					logicDocument.Document_Undo();
					assert.strictEqual(Object.keys(notes).length, before,
						'undo removes the pasted note');
					assert.strictEqual(note.Ref, reference);
					const read = new AscCommon.PasteProcessor(AscTest.Editor, false, false, false, false)
						.ReadFromBinary(binary.slice('docData;'.length));
					const external = read.content[0].Content.flatMap(run => run.Content || [])
						.find(item => item.Type === (isEndnote ? para_EndnoteReference : para_FootnoteReference));
					const internal = external.Footnote.Content[0].Content.flatMap(run => run.Content || [])
						.find(item => item.Type === (isEndnote ? para_EndnoteRef : para_FootnoteRef));
					assert.strictEqual(internal.ClipboardText, undefined,
						'a copied outer reference has no clipboard text inside its note');
					logicDocument.SetDocPosType(docpostype_Content);
					AscTest.ClearDocument();
					done();
				});
		});
	}
	QUnit.test('old marker with neighboring text keeps its spaces and characters', function (assert) {
		const done = assert.async();
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		const controller = logicDocument.Footnotes;
		const create = controller.CreateFootnote;
		controller.CreateFootnote = function () {
			const note = create.call(this);
			note.LogicDocument = logicDocument;
			return note;
		};
		const note = logicDocument.AddFootnote();
		controller.CreateFootnote = create;
		AscTest.AddTextToParagraph(note.Content[0], ' ab');
		const marker = note.Content[0].Content[0].Content[0];
		const copy = marker.constructor.prototype.Copy;
		marker.constructor.prototype.Copy = function (options) {
			const oldCopy = copy.call(this, options);
			delete oldCopy.ClipboardText;
			return oldCopy;
		};
		AscTest.SelectParagraphRange(note.Content[0], 0, 4);
		let oldBinary;
		try {
			oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
		} finally {
			marker.constructor.prototype.Copy = copy;
		}
		assert.notOk(AscCommonWord.IsLegacyNoteMarkerOnlyCopy(oldBinary.slice('docData;'.length)));
		logicDocument.SetDocPosType(docpostype_Content);
		logicDocument.Content[0].MoveCursorToEndPos();
		AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, oldBinary,
			undefined, undefined, undefined, function () {
				const body = logicDocument.Content[0];
				assert.ok(body.GetText().includes('  a'), 'selected spaces and text remain');
				assert.notOk(body.Content.flatMap(run => run.Content || [])
					.some(item => item.Type === marker.Type), 'old marker is absent from body');
				const history = AscCommon.History;
				const point = history.Points[history.Index];
				history.CollaborativeEditing.Refresh_DCChanges();
				const recipients = {};
				for (const entry of point.Items.filter(item => item.Class.Parent === body && item.Data.Items)) {
					const senderId = entry.Class.Get_Id();
					if (!recipients[senderId]) {
						const paragraph = AscTest.CreateParagraph();
						recipients[senderId] = AscTest.CreateRun();
						paragraph.AddToContent(0, recipients[senderId]);
					}
					const mappedSender = AscCommon.g_oTableId.map[senderId];
					AscCommon.g_oTableId.map[senderId] = recipients[senderId];
					try {
						const remote = new AscCommon.CCollaborativeChanges();
						assert.ok(remote.Set_FromUndoRedo(entry.Class, entry.Data, entry.Binary));
						assert.ok(remote.Apply_Data());
					} finally {
						AscCommon.g_oTableId.map[senderId] = mappedSender;
					}
				}
				const appliedText = body.Content.filter(run => recipients[run.Get_Id()])
					.map(run => recipients[run.Get_Id()].GetText()).join('');
				assert.ok(appliedText.includes('  a'));
				assert.notOk(Object.values(recipients).some(run => run.Content
					.some(item => item.Type === marker.Type)));
				logicDocument.SetDocPosType(docpostype_Content);
				AscTest.ClearDocument();
				done();
			});
	});
	for (const isEndnote of [false, true]) {
		QUnit.test((isEndnote ? 'endnote' : 'footnote') + ' copy into the same note stays dynamic', function (assert) {
			const done = assert.async();
			AscTest.ClearDocument();
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			const controller = isEndnote ? logicDocument.Endnotes : logicDocument.Footnotes;
			const method = isEndnote ? 'CreateEndnote' : 'CreateFootnote';
			const create = controller[method];
			controller[method] = function () {
				const note = create.call(this);
				note.LogicDocument = logicDocument;
				return note;
			};
			const note = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
			controller[method] = create;
			const outerReference = note.Ref;
			const paragraph = note.Content[0];
			const markerType = paragraph.Content[0].Content[0].Type;
			AscTest.SelectParagraphRange(paragraph, 0, 1);
			const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
			paragraph.MoveCursorToEndPos();
			logicDocument.SetDocPosType(isEndnote ? docpostype_Endnotes : docpostype_Footnotes);
			AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
				undefined, undefined, undefined, function () {
					logicDocument.Recalculate();
					const markers = paragraph.Content.flatMap(run => run.Content || [])
						.filter(item => item.Type === markerType);
					assert.strictEqual(markers.length, 2);
					assert.strictEqual(markers[1].Footnote, note);
					assert.strictEqual(markers[1].Number, note.GetNumber());
					assert.strictEqual(note.Ref, outerReference);
					logicDocument.SetDocPosType(docpostype_Content);
					AscTest.ClearDocument();
					done();
				});
		});
		QUnit.test('old ' + (isEndnote ? 'endnote' : 'footnote')
			+ ' marker still pastes into its own note', function (assert) {
			const done = assert.async();
			AscTest.ClearDocument();
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
			logicDocument.SetDocPosType(docpostype_Content);
			logicDocument.Content[0].MoveCursorToEndPos();
			const controller = isEndnote ? logicDocument.Endnotes : logicDocument.Footnotes;
			const method = isEndnote ? 'CreateEndnote' : 'CreateFootnote';
			const create = controller[method];
			controller[method] = function () {
				const note = create.call(this);
				note.LogicDocument = logicDocument;
				return note;
			};
			const note = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
			controller[method] = create;
			const marker = note.Content[0].Content[0].Content[0];
			const copy = marker.constructor.prototype.Copy;
			marker.constructor.prototype.Copy = function (options) {
				const oldCopy = copy.call(this, options);
				delete oldCopy.ClipboardText;
				return oldCopy;
			};
			AscTest.SelectParagraphRange(note.Content[0], 0, 1);
			let oldBinary;
			try {
				oldBinary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
			} finally {
				marker.constructor.prototype.Copy = copy;
			}
			note.Content[0].MoveCursorToEndPos();
			logicDocument.SetDocPosType(isEndnote ? docpostype_Endnotes : docpostype_Footnotes);
			AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, oldBinary,
				undefined, undefined, undefined, function () {
					const markers = note.Content[0].Content.flatMap(run => run.Content || [])
						.filter(item => item.Type === marker.Type);
					assert.strictEqual(markers.length, 2);
					assert.strictEqual(markers[1].Footnote, note);
					logicDocument.SetDocPosType(docpostype_Content);
					AscTest.ClearDocument();
					done();
				});
		});
		QUnit.test((isEndnote ? 'endnote' : 'footnote') + ' copy into another note uses its number', function (assert) {
			const done = assert.async();
			AscTest.ClearDocument();
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
			logicDocument.SetDocPosType(docpostype_Content);
			const body = logicDocument.Content[0];
			body.MoveCursorToEndPos();
			const controller = isEndnote ? logicDocument.Endnotes : logicDocument.Footnotes;
			const method = isEndnote ? 'CreateEndnote' : 'CreateFootnote';
			const create = controller[method];
			controller[method] = function () {
				const note = create.call(this);
				note.LogicDocument = logicDocument;
				return note;
			};
			const source = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
			const sourceRef = source.Ref;
			AscTest.SelectParagraphRange(source.Content[0], 0, 1);
			const binary = new AscCommon.CopyProcessor(AscTest.Editor).Start();
			logicDocument.SetDocPosType(docpostype_Content);
			body.MoveCursorToEndPos();
			const target = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
			controller[method] = create;
			const targetRef = target.Ref;
			const paragraph = target.Content[0];
			paragraph.MoveCursorToEndPos();
			logicDocument.SetDocPosType(isEndnote ? docpostype_Endnotes : docpostype_Footnotes);
			AscTest.Editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, binary,
				undefined, undefined, undefined, function () {
					logicDocument.Recalculate();
					const markers = paragraph.Content.flatMap(run => run.Content || [])
						.filter(item => item.Type === (isEndnote ? para_EndnoteRef : para_FootnoteRef));
					assert.strictEqual(markers.length, 2);
					assert.strictEqual(markers[1].Footnote, target);
					assert.strictEqual(markers[1].Number, target.GetNumber());
					assert.strictEqual(markers[1].Copy().ClipboardText, markers[1].private_GetString());
					assert.strictEqual(source.Ref, sourceRef);
					assert.strictEqual(target.Ref, targetRef);
					logicDocument.SetDocPosType(docpostype_Content);
					AscTest.ClearDocument();
					done();
				});
		});
	}


	QUnit.module("Word Copy/Paste Tests");
});

function removeBase64(html) {
	// 1. Remove long base64-like strings (letters, digits, +, /, =)
	html = html.replace(/([A-Za-z0-9+/=]{50,})/g, "");

	// 2. Remove dynamic docData metadata like: docData;DOCY;v5;3707;
	html = html.replace(/docData;DOCY;v\d+;\d+;?/g, "docData;");

	return html;
}

function ToJsonString(logicDocument) {
	var oWriter = new AscJsonConverter.WriterToJSON();

	var oResult = {
		type: "document",
		textPr: logicDocument.GetText(),
		content: oWriter.SerContent(
			logicDocument.Content,
			undefined,
			undefined,
			undefined,
			true
		),
		// "paraPr":    bWriteDefaultParaPr ? oWriter.SerParaPr(this.GetDefaultParaPr().ParaPr) : undefined,
		// "theme":     bWriteTheme ? oWriter.SerTheme(this.Document.GetTheme()) : undefined,
		// "sectPr":    bWriteSectionPr ? oWriter.SerSectionPr(this.Document.SectPr) : undefined,
		// "numbering": bWriteNumberings ? oWriter.jsonWordNumberings : undefined,
		// "styles":    bWriteStyles ? oWriter.SerWordStylesForWrite() : undefined
	};

	return JSON.stringify(oResult);
}
