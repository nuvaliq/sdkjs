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

const fs = require("fs");
const path = require("path");

// If first argument is provided, use it as custom test directory
const customTestDir = process.argv[2];

let allTests;
let dir = __dirname;

if (customTestDir) 
{
	dir = "";
	function collectHtmlTests(rootDir) 
	{
		const tests = [];
		const skipDirs = new Set(['node_modules', '.git', '.vscode', 'Editor']);

		function walk(dir) 
		{
			for (const entry of fs.readdirSync(dir, { withFileTypes: true })) 
			{
				const fullPath = path.join(dir, entry.name);
				if (entry.isDirectory()) 
				{
					if (!skipDirs.has(entry.name))
						walk(fullPath);
				} 
				else if (entry.isFile() && entry.name.toLowerCase().endsWith('.html')) 
				{
					tests.push(path.relative(rootDir, fullPath));
				}
			}
		}

		try 
		{
			walk(rootDir);
		} 
		catch (e) 
		{
			console.error(`Error scanning test directory ${rootDir}:`, e.message);
		}

		tests.sort();
		return tests;
	}

	allTests = collectHtmlTests(customTestDir).map(t => path.join(customTestDir, t));
} else {
	// Default hardcoded tests
	allTests = [
	'cell/spreadsheet-calculation/FormulaTests.html',
	'cell/spreadsheet-calculation/PivotTests.html',
	'cell/spreadsheet-calculation/copy-paste-tests.html',
	'cell/spreadsheet-calculation/SheetStructureTests.html',
	'cell/spreadsheet-calculation/autoFilterTests.html',
	'cell/spreadsheet-calculation/UserProtectedRangesTest.html',
	'cell/spreadsheet-calculation/FormulaTrace.html',
	'cell/spreadsheet-calculation/SelectionInfoBordersTests.html',
	'cell/spreadsheet-calculation/whatIfAnalysisTests.html',
	'cell/spreadsheet-calculation/NumFormatParse.html',
	'cell/spreadsheet-calculation/DataValidationTests.html',
	'cell/spreadsheet-calculation/conditionalFormattingTests.html',
	'cell/spreadsheet-calculation/ExternalReference.html',
	'cell/spreadsheet-calculation/SheetMemoryTest.html',
	'cell/js-api/js-api.html',

	'word/unit-tests/paragraphContentPos.html',
	'word/unit-tests/deleted-text-recovery.html',
	'word/content-control/block-level/cursorAndSelection.html',
	'word/content-control/inline-level/checkbox.html',
	'word/content-control/inline-level/cursorAndSelection.html',
	'word/content-control/inline-level/date-time.html',
	'word/custom-xml/custom-xml.html',
	'word/document-calculation/floating-position/drawing.html',
	'word/image-horizontal-rule/horizontalRule.html',
	'word/document-calculation/paragraph.html',
	'word/document-calculation/table/correctBadTable.html',
	'word/document-calculation/table/flowTablePosition.html',
	'word/document-calculation/table/pageBreak.html',
	'word/document-calculation/table/table-flow.html',
	'word/document-calculation/table/table-grid.html',
	'word/document-calculation/table/table-header.html',
	'word/document-calculation/textShaper/textShaper.html',
	'word/document-calculation/text-hyphenator/text-hyphenator.html',
	'word/forms/forms.html',
	'word/forms/complexForm.html',
	'word/numbering/numberingApplicator.html',
	'word/numbering/numberingCalculation.html',
	'word/numbering/numberingAutocorrect.html',
	'word/api/api.html',
	'word/api/cross-ref.html',
	'word/api/textInput.html',
	'word/styles/displayStyle.html',
	'word/styles/paraPr.html',
	'word/styles/styleApplicator.html',
	'word/text-autocorrection/as-you-type.html',
	'word/plugins/pluginsApi.html',
	'word/revisions/document-content.html',
	'word/revisions/paragraph.html',
	'word/merge-documents/mergeDocuments.html',
	'word/math-autocorrection/math-autocorrection.html',
	'word/math-ml/math-ml.html',
	'word/change-case/change-case.html',
	'word/js-api/js-api.html',
	'word/js-api/js-api-forms.html',

	'cell/shortcuts/shortcuts.html',
	'slide/shortcuts/shortcuts.html',
	'word/shortcuts/shortcuts.html',

	//related ooxml tests
	'oform/xml/oformXml.html',
	'word/custom-xml/custom-xml-ooxml.html',
	];
}


const maxTestsAtOnce = require('events').defaultMaxListeners;

const {performance} = require('perf_hooks');

const {
  runQunitPuppeteer,
  printResultSummary,
  printFailedTests
} = require("node-qunit-puppeteer");

(async function()
{
	let startTime = performance.now();
	let count  = 0;
	let failed = [];
	let promiseTests = [];
	
	async function flushTests()
	{
		await Promise.all(promiseTests);
		promiseTests = [];
	}
	
	for (let nIndex = 0, nCount = allTests.length; nIndex < nCount; ++nIndex)
	{
		promiseTests.push(runQunitPuppeteer({targetUrl : path.join(dir, allTests[nIndex]), timeout : 60000})
			.then(result =>
			{
				count++;
				console.log("\n" + allTests[nIndex].yellow.bold);
				printResultSummary(result, console);

				if (result.stats.failed > 0)
				{
					printFailedTests(result, console);
					failed.push(allTests[nIndex]);
				}
			})
			.catch(ex =>
			{
				count++;
				failed.push(allTests[nIndex]);
				console.error(ex);
			}));
		
		if (maxTestsAtOnce === promiseTests.length)
			await flushTests();
	}
	
	await flushTests();
	
	console.log("\nOverall Elapsed " + (Math.round(( ((performance.now() - startTime) / 1000) + Number.EPSILON) * 1000) / 1000) + "s");
	console.log("\n"+ (count - failed.length) + "/" + count + " modules successfully passed the tests");

	if (failed.length)
	{
		console.log("\nFAILED".red.bold);
		for (let nIndex = 0, nCount = failed.length; nIndex < nCount; ++nIndex)
		{
			console.log(failed[nIndex]);
		}
	}
	else
	{
		console.log("\nPASSED".green.bold);
	}
	
	process.exit();
})();

