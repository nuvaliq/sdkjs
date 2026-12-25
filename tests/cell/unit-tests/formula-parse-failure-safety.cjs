const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const root = path.resolve(__dirname, "../../..");
const sdk = vm.createContext({document: {}, AscFonts: {IsCheckSymbols: false}});
sdk.window = sdk;

function load(file) {
	vm.runInContext(fs.readFileSync(path.join(root, file), "utf8"), sdk, {filename: file});
}

for (const file of [
	"common/commonDefines.js",
	"common/errorCodes.js",
	"common/SerializeCommonWordExcel.js",
	"common/intervalTree.js",
	"cell/utils/utils.js",
	"common/NumFormat.js",
	"vendor/xregexp-all-min.js"
]) {
	load(file);
}

sdk.AscCommon.AscBrowser = {};
sdk.AscCommon.CColor = function () {};
load("common/editorscommon.js");
load("cell/apiDefines.js");
sdk.Asc.editor = {};
sdk.AscCommonExcel.CCellWithFormula = function (ws, row, col) {
	this.ws = ws;
	this.nRow = row;
	this.nCol = col;
};
sdk.AscCommonExcel.tryTranslateToPrintArea = () => null;
sdk.AscCommon.asc_CFormula = function (formula) {
	this.asc_getName = () => formula.name;
};

for (const file of [
	"cell/model/FormulaObjects/parserFormula.js",
	"cell/model/FormulaObjects/mathematicFunctions.js",
	"cell/model/FormulaObjects/logicalFunctions.js",
	"cell/model/FormulaObjects/lookupandreferenceFunctions.js",
	"cell/model/FormulaObjects/textanddataFunctions.js",
	"cell/model/Serialize.js",
	"cell/model/ConditionalFormatting.js"
]) {
	load(file);
}

const excel = sdk.AscCommonExcel;
const errors = sdk.Asc.c_oAscError.ID;
for (const name of ["ROUND", "SUM", "IF", "IMPORTRANGE", "RAND", "VLOOKUP", "HLOOKUP"]) {
	const fn = Object.values(excel.cFormulaFunctionGroup).flat().find(fn => fn.prototype.name === name);
	assert.ok(fn, name);
	excel.addNewFunction(fn);
}

function sheet(workbook = {}) {
	workbook.asyncFormulasManager = {getPromiseByIndex: () => undefined};
	return {
		workbook,
		getId: () => 0,
		getRange2: name => ({getBBox0: () => excel.g_oRangeCache.getAscRange(name)})
	};
}

function formula(text, ws = sheet()) {
	return new excel.parserFormula(text, null, ws);
}

function lookupSheet() {
	const names = new Map();
	const ws = sheet({
		getDefinesNames: name => names.get(name.toUpperCase()),
		getWorksheetByName: () => ws
	});
	ws.getName = () => "Sheet1";
	ws.getRange2 = address => ({
		worksheet: ws,
		bbox: excel.g_oRangeCache.getAscRange(address).clone(),
		getBBox0() { return this.bbox; },
		clone() { return ws.getRange2(address); }
	});
	for (const [name, ref] of [["PRICES", "$A$1:$B$5"], ["KEY", "$D$1"], ["FIXED", "42"]]) {
		const parsedRef = formula(ref, ws);
		assert.ok(parsedRef.parse(), ref);
		names.set(name, {name, ref, parsedRef});
	}
	return ws;
}

for (const [fn, resultRange] of [["VLOOKUP", "$B$1:$B$5"], ["HLOOKUP", "$A$2:$B$2"]]) {
	for (const optionalArg of ["", ",FALSE"]) {
		const lookup = (key, table) => fn + "(" + key + "," + table + ",2" + optionalArg + ")";
		test(lookup("D1", "Prices") + " preserves the named dependency during cycle checks", () => {
			const ws = lookupSheet();
			for (const [table, expected] of [
				["Prices", "$A$1:$B$5"], ["Sheet1!Prices", "$A$1:$B$5"], ["Missing", "#NAME?"], ["Fixed", "42"]
			]) {
				const source = lookup("D1", table);
				const parsed = formula(source, ws);
				assert.ok(parsed.parse(), source);
				const refs = parsed.getRefElements();
				assert.equal(refs.length, 2, source);
				assert.equal(refs[0].getRange().getBBox0().getName(), "D1");
				assert.equal(refs[1].toRef().toString(), expected, source);
			}
		});
		test(lookup("Key", "A1:B5") + " checks the result range even with a named key", () => {
			const ws = lookupSheet();
			for (const key of ["D1", "Key"]) {
				const source = lookup(key, "A1:B5");
				const parsed = formula(source, ws);
				assert.ok(parsed.parse(), source);
				const refs = parsed.getRefElements();
				assert.equal(refs.length, 2, source);
				assert.equal(refs[0].value.toUpperCase(), key.toUpperCase());
				assert.equal(refs[1].bbox.getName(), resultRange);
			}
		});
	}
}

function lookupBook() {
	const workbook = {asyncFormulasManager: {getPromiseByIndex: () => undefined}};
	const names = new Map();
	const sheets = ["Sheet1", "PricesSheet"].map((title, index) => {
		const ws = {workbook, getId: () => index, getIndex: () => index, getName: () => title};
		ws.getRange2 = address => ({
			worksheet: ws,
			bbox: excel.g_oRangeCache.getAscRange(address).clone(),
			getBBox0() { return this.bbox; },
			clone() { return ws.getRange2(this.bbox.getName()); }
		});
		return ws;
	});
	Object.assign(workbook, {
		getWorksheet: index => sheets[index],
		getWorksheetByName: title => sheets.find(ws => ws.getName().toUpperCase() === String(title).toUpperCase()),
		getDefinesNames: name => names.get(name.toUpperCase())
	});
	for (const [name, ref] of [
		["LOCAL", "Sheet1!$A$1:$B$2"],
		["OTHER", "PricesSheet!$A$1:$B$2"],
		["MULTI", "Sheet1:PricesSheet!$A$1:$B$2"],
		["KEY", "Sheet1!$D$1"]
	]) {
		const parsedRef = formula(ref, sheets[0]);
		assert.ok(parsedRef.parse(), ref);
		names.set(name, {name, ref, parsedRef});
	}
	return sheets[0];
}

function describeRefs(source) {
	const parsed = formula(source, lookupBook());
	assert.ok(parsed.parse(), source);
	return withRangeFromBBox(() => refNames(parsed.getRefElements()));
}

function refNames(elements) {
	return Array.from(elements, elem => {
		const ref = elem.toRef ? elem.toRef() : elem;
		const range = ref.getRange && ref.getRange();
		return range ? range.worksheet.getName() + "!" + range.getBBox0().getName() : ref.toString();
	});
}

// Narrowing builds ranges through Range.createFromBBox, which the test environment lacks.
function withRangeFromBBox(callback) {
	const previousRange = excel.Range;
	const previousCreateFromBBox = previousRange && previousRange.prototype.createFromBBox;
	excel.Range = previousRange || function () {};
	excel.Range.prototype.createFromBBox = previousCreateFromBBox || ((ws, bbox) => ws.getRange2(bbox.getName()));
	try {
		return callback();
	} finally {
		if (previousRange) {
			previousRange.prototype.createFromBBox = previousCreateFromBBox;
		} else {
			delete excel.Range;
		}
	}
}

for (const [fn, resultRange] of [["VLOOKUP", "$B$1:$B$2"], ["HLOOKUP", "$A$2:$B$2"]]) {
	for (const optionalArg of ["", ",FALSE"]) {
		const lookup = (key, table) => fn + "(" + key + "," + table + ",2" + optionalArg + ")";
		test(lookup("D1", "<name>") + " keeps the whole named table on any sheet", () => {
			assert.deepEqual(describeRefs(lookup("D1", "Local")), ["Sheet1!D1", "Sheet1!$A$1:$B$2"]);
			assert.deepEqual(describeRefs(lookup("D1", "Sheet1!Local")), ["Sheet1!D1", "Sheet1!$A$1:$B$2"]);
			assert.deepEqual(describeRefs(lookup("D1", "Other")), ["Sheet1!D1", "PricesSheet!$A$1:$B$2"]);
			assert.deepEqual(describeRefs(lookup("D1", "Multi")), ["Sheet1!D1", "Sheet1:PricesSheet!$A$1:$B$2"]);
		});
		test(lookup("D1", "<name>") + " leaves other references with the same address intact", () => {
			for (const table of ["Local", "Other"]) {
				const source = "SUM($A$1:$B$2)+" + lookup("D1", table);
				assert.equal(describeRefs(source)[0], "Sheet1!$A$1:$B$2", source);
			}
		});
		test(lookup("D1", "<multi-sheet range>") + " does not interrupt cycle checks", () => {
			assert.deepEqual(describeRefs(lookup("D1", "Sheet1:PricesSheet!$A$1:$B$2")),
				["Sheet1!D1", "Sheet1:PricesSheet!$A$1:$B$2"]);
		});
		test(lookup("Key", "$A$1:$B$2") + " still narrows a direct table", () => {
			assert.deepEqual(describeRefs(lookup("Key", "$A$1:$B$2")), ["Sheet1!$D$1", "Sheet1!" + resultRange]);
		});
		test(fn + "(D1,<table>,Key" + optionalArg + ") keeps the table when the index is a name", () => {
			assert.deepEqual(describeRefs(fn + "(D1,Local,Key" + optionalArg + ")"),
				["Sheet1!D1", "Sheet1!$A$1:$B$2", "Sheet1!$D$1"]);
			assert.deepEqual(describeRefs(fn + "(D1,$A$1:$B$2,Key" + optionalArg + ")"),
				["Sheet1!D1", "Sheet1!$A$1:$B$2", "Sheet1!$D$1"]);
		});
		test(fn + "(D1,<table>,<array>" + optionalArg + ") keeps the whole table", () => {
			for (const index of ["{2}", "{1,2}", "{1;2}"]) {
				for (const [table, tableDependency] of [["Local", "Sheet1!$A$1:$B$2"], ["$A$1:$B$2", "Sheet1!$A$1:$B$2"]]) {
					const source = fn + "(D1," + table + "," + index + optionalArg + ")";
					assert.deepEqual(describeRefs(source), ["Sheet1!D1", tableDependency], source);
				}
			}
		});
		test(fn + "(D1,<table>,1+{1}" + optionalArg + ") keeps the whole table on recheck", () => {
			const index = new excel.cArray();
			index.fillFromArray([[new excel.cNumber(2)]]);
			const source = fn + "(D1,$A$1:$B$2,1+{1}" + optionalArg + ")";
			const refs = describeRefsOnRecheck(source, 0, "$A$1:$B$2", index);
			assert.ok(refs.includes("Sheet1!$A$1:$B$2"), source + ": " + refs.join(", "));
		});
		test(fn + "(D1,<table>,1+1" + optionalArg + ") keeps references from another sheet on recheck", () => {
			for (const [table, sheetIndex, tableDependency] of [
				["Other", 1, "PricesSheet!$A$1:$B$2"],
				["PricesSheet!$A$1:$B$2", 1, "PricesSheet!" + resultRange],
				["Local", 0, "Sheet1!$A$1:$B$2"]
			]) {
				const source = "SUM($A$1:$B$2)+" + fn + "(D1," + table + ",1+1" + optionalArg + ")";
				const refs = describeRefsOnRecheck(source, sheetIndex, "$A$1:$B$2");
				assert.ok(refs.includes("Sheet1!$A$1:$B$2"), source + ": " + refs.join(", "));
				assert.ok(refs.includes(tableDependency), source + ": " + refs.join(", "));
			}
		});
	}
}

function describeRefsOnRecheck(source, sheetIndex, address, indexValue) {
	const ws = lookupBook();
	const parsed = formula(source, ws);
	assert.ok(parsed.parse(), source);
	const recursion = excel.g_cCalcRecursion;
	try {
		recursion.setRecheckFormula(true);
		recursion.addCalculatedArgument("table_array", new excel.cArea3D(address, ws.workbook.getWorksheet(sheetIndex)));
		recursion.addCalculatedArgument("index_num", indexValue || new excel.cNumber(2));
		return withRangeFromBBox(() => refNames(parsed.getRefElements()));
	} finally {
		recursion.resetRecheckFormula();
		recursion.clearCalculatedArguments();
		recursion.clearRecheckingFormulaData();
	}
}

function assertUnparsed(parsed, text) {
	assert.equal(parsed.isParsed, false);
	assert.equal(parsed.outStack.length, 0);
	assert.equal(parsed.getFormulaRaw(), text);
	assert.equal(parsed.calculate().toString(), "#NAME?");
}

function importColumn(formulas) {
	const workbook = {openErrors: []};
	const ws = sheet(workbook);
	const manager = new excel.InitOpenManager(false, workbook);
	const tmp = {ws, bNoBuildDep: true, prevFormulas: [], siFormulas: {}, sharedFormulas: {}};
	const parsed = formulas.map((v, nRow) => {
		let result;
		tmp.cell = {
			ws, nRow, nCol: 1,
			getName: () => "B" + (nRow + 1),
			isNullTextString: () => false,
			setFormulaInternal: formula => { result = formula; }
		};
		tmp.formula = {v, si: null, ref: null, ca: false, cm: null, vm: null};
		manager.setFormulaOpen(tmp);
		return result;
	});
	return {parsed, openErrors: workbook.openErrors};
}

test("unbalanced ROUND fails repeatedly without changing the source", () => {
	const text = "ROUND((1),2";
	const parsed = formula(text);
	const result = new excel.ParseResult();
	assert.equal(parsed.parse(false, false, result), false);
	assertUnparsed(parsed, text);
	assert.equal(result.error, errors.FrmlParenthesesCorrectCount);
	assert.equal(result.correctedFormula, "ROUND((1),2)");
	assert.equal(parsed.parse(), false);
	assertUnparsed(parsed, text);
	assert.equal(parsed.findRefByOutStack(), false);
	parsed.ref = new sdk.Asc.Range(0, 0, 1, 1);
	assert.equal(parsed.findRefByOutStack(), false);
});

test("syntax failures discard partial operands even in permissive mode", () => {
	for (const [text, expectedError, expectedCorrected] of [
		["SUM((1+2", errors.FrmlParenthesesCorrectCount, "SUM((1+2))"],
		["ROUND(1, ?)", errors.FrmlAnotherParsingError, null],
		["1+", errors.FrmlOperandExpected, null]
	]) {
		for (const result of [undefined, new excel.ParseResult()]) {
			const parsed = formula(text);
			assert.equal(parsed.parse(false, false, result), false, text);
			assertUnparsed(parsed, text);
			if (result) {
				assert.equal(result.error, expectedError, text);
				assert.equal(result.correctedFormula, expectedCorrected, text);
			}
		}
	}
	for (const [text, expectedError] of [
		["1)", errors.FrmlWrongCountParentheses],
		["1==", errors.FrmlWrongOperator]
	]) {
		for (const result of [undefined, new excel.ParseResult()]) {
			const parsed = formula(text);
			assert.equal(parsed.parse(false, false, result, true), false, text);
			assertUnparsed(parsed, text);
			if (result) {
				assert.equal(result.error, expectedError, text);
				assert.equal(result.correctedFormula, null, text);
			}
		}
	}
});

test("binary import keeps invalid formula text and separate relative references", () => {
	const sources = ["ROUND(IF(TRUE), 2", "ROUND((A2),2", "ROUND((A3),2"];
	const {parsed, openErrors} = importColumn(sources);
	assert.deepEqual(openErrors, []);
	for (let i = 0; i < sources.length; i++) {
		assertUnparsed(parsed[i], sources[i]);
		assert.equal(parsed[i].getShared(), null);
	}
	assert.notEqual(parsed[1], parsed[2]);

	const {parsed: valid, openErrors: validErrors} = importColumn(["ROUND((A2),2)", "ROUND((A3),2)"]);
	assert.deepEqual(validErrors, []);
	assert.equal(valid[0], valid[1]);
	assert.notEqual(valid[0].getShared(), null);
	assert.equal(valid[0].getShared().ref.getName(), "B1:B2");
	assert.equal(valid[0].getFormulaRaw(), "ROUND((A2),2)");
});

test("conditional formatting retains the source of a failed formula", () => {
	for (const text of ["ROUND(IF(TRUE), 2", "ROUND((1),2"]) {
		const rule = new excel.CFormulaCF();
		rule.Text = text;
		rule.init(sheet(), undefined, false);
		assert.equal(rule.Text, text);
		assertUnparsed(rule._f, text);
	}
});

test("evaluation and reference lookup reject a stack that has not been parsed", () => {
	const parsed = formula("1");
	parsed.outStack.push(new excel.cNumber(1));
	assert.equal(parsed.calculate().toString(), "#NAME?");
	parsed.ref = new sdk.Asc.Range(0, 0, 1, 1);
	assert.equal(parsed.findRefByOutStack(), false);
});

test("valid formulas still calculate and IF argument correction still assembles", () => {
	for (const [source, expected] of [["ROUND(2.46, 1)", "2.5"], ["ROUND((1),2)", "1"]]) {
		const parsed = formula(source);
		assert.equal(parsed.parse(), true);
		assert.equal(parsed.calculate().toString(), expected);
	}
	const {parsed} = importColumn(["IF(TRUE)"]);
	assert.equal(parsed[0].getFormulaRaw(), "IF(TRUE,TRUE)");
	assert.equal(parsed[0].calculate().toString(), "TRUE");
});

test("import still reports formulas that exceed the operand or length limit", () => {
	const maxLength = sdk.AscCommon.c_oAscMaxFormulaLength;
	const tooManyOperands = Array(2050).fill("A1").join("+");
	const {parsed, openErrors} = importColumn([tooManyOperands, "1".repeat(maxLength + 1)]);
	assert.equal(parsed.filter(Boolean).length, 0);
	assert.deepEqual(openErrors, ["B1", "B2"]);
});

test("assembly accepts a manually populated stack", () => {
	const parsed = formula("");
	parsed.outStack.push(new excel.cNumber(42));
	assert.equal(parsed.assemble(), "42");
	assert.equal(parsed.isParsed, false);
});

test("manual correction can reuse its parse result and the wizard keeps argument positions", () => {
	const parsed = formula("ROUND((1),2");
	const result = new excel.ParseResult();
	assert.equal(parsed.parse(false, false, result), false);
	assert.equal(result.correctedFormula, "ROUND((1),2)");
	const corrected = formula(result.correctedFormula);
	assert.equal(corrected.parse(false, false, result), true);
	assert.equal(result.error, undefined);
	assert.equal(result.correctedFormula, null);
	assert.equal(corrected.calculate().toString(), "1");

	const text = "SUM(D1,D2";
	const wizard = new excel.ParseResult();
	assert.equal(formula(text).parse(false, false, wizard, true), false);
	assert.equal(wizard.error, errors.FrmlParenthesesCorrectCount);
	assert.deepEqual(Array.from(wizard.getArgumentsValue(text)), ["D1", "D2"]);
});

test("IMPORTRANGE discovers a link during parsing after an unrelated failure", () => {
	const oldNotUpdateIdMap = excel.importRangeLinksState.notUpdateIdMap
		? {...excel.importRangeLinksState.notUpdateIdMap}
		: excel.importRangeLinksState.notUpdateIdMap;
	try {
		assert.equal(formula("1+").parse(), false);
		const workbook = {getExternalLinkIndexByName: () => 0};
		const parsed = formula('IMPORTRANGE("book.xlsx","Sheet1!A1")', sheet(workbook));
		assert.equal(parsed.parse(), true);
		assert.ok(parsed.importFunctionsRangeLinks?.["book.xlsx"]?.some(link => link.sheet === "Sheet1"));
	} finally {
		excel.importRangeLinksState.notUpdateIdMap = oldNotUpdateIdMap;
	}
});

test("failed parse rolls back volatile, 3D, and defined name flags", () => {
	const volatileFalse = formula("RAND()+(1");
	volatileFalse.ca = false;
	assert.equal(volatileFalse.parse(), false);
	assert.equal(volatileFalse.ca, false);

	const volatileTrue = formula("RAND()+(1");
	volatileTrue.ca = true;
	assert.equal(volatileTrue.parse(), false);
	assert.equal(volatileTrue.ca, true);

	const {parsed: imported, openErrors} = importColumn(["RAND()+(1"]);
	assert.deepEqual(openErrors, []);
	assertUnparsed(imported[0], "RAND()+(1");
	assert.equal(imported[0].ca, false);

	const validVolatile = formula("RAND()+1");
	assert.equal(validVolatile.parse(), true);
	assert.equal(validVolatile.ca, true);

	const workbook3D = {};
	const ws3D = sheet(workbook3D);
	workbook3D.getWorksheetByName = () => ws3D;
	const failed3D = formula("Sheet1!A1+(", ws3D);
	assert.equal(failed3D.parse(), false);
	assert.equal(failed3D.is3D, false);

	const valid3D = formula("Sheet1!A1", ws3D);
	assert.equal(valid3D.parse(), true);
	assert.equal(valid3D.is3D, true);

	const defName = {parsedRef: {ca: false}};
	const workbookDef = {getDefinesNames: () => defName};
	const wsDef = sheet(workbookDef);
	const failedDef = formula("RAND()+MYNAME+(", wsDef);
	assert.equal(failedDef.parse(), false);
	assert.equal(defName.parsedRef.ca, false);

	const validDef = formula("RAND()+MYNAME", wsDef);
	assert.equal(validDef.parse(), true);
	assert.equal(defName.parsedRef.ca, true);
});

test("failed formula has no reference with dynamic arrays disabled", () => {
	const old = excel.bIsSupportDynamicArrays;
	excel.bIsSupportDynamicArrays = false;
	try {
		const parsed = formula("ROUND((1),2");
		assert.equal(parsed.parse(), false);
		assert.equal(parsed.findRefByOutStack(), false);
	} finally {
		excel.bIsSupportDynamicArrays = old;
	}
});

test("syntax error is reported while custom function recalculation is locked", () => {
	const parsed = formula("MISSING(1");
	assert.equal(parsed.parse(), false);
	assert.equal(parsed.unknownOrCustomFunction, null);
	const valid = formula("MISSING(1)");
	assert.equal(valid.parse(), true);
	assert.equal(valid.unknownOrCustomFunction, "MISSING");
	const old = excel.g_LockCustomFunctionRecalculate;
	excel.g_LockCustomFunctionRecalculate = true;
	try {
		assert.equal(valid.calculate(), undefined);
		assertUnparsed(parsed, "MISSING(1");
	} finally {
		excel.g_LockCustomFunctionRecalculate = old;
	}
	assert.equal(valid.calculate().toString(), "#NAME?");

	const oldWb = sdk.Asc.editor.wb;
	sdk.Asc.editor.wb = {customFunctionEngine: {getFunc: name => name === "SUM"}};
	try {
		const failedCustom = formula("SUM(1");
		assert.equal(failedCustom.parse(), false);
		assert.equal(failedCustom.unknownOrCustomFunction, null);
		const validCustom = formula("SUM(1)");
		assert.equal(validCustom.parse(), true);
		assert.equal(validCustom.unknownOrCustomFunction, "SUM");
	} finally {
		sdk.Asc.editor.wb = oldWb;
	}

	const unparsed = formula("1");
	unparsed.unknownOrCustomFunction = "CUSTOM";
	const prevLock = excel.g_LockCustomFunctionRecalculate;
	excel.g_LockCustomFunctionRecalculate = true;
	try {
		assert.equal(unparsed.calculate().toString(), "#NAME?");
	} finally {
		excel.g_LockCustomFunctionRecalculate = prevLock;
	}
});

test("parse enforces max length and rolls back flags across all main-loop failures", () => {
	const maxLength = sdk.AscCommon.c_oAscMaxFormulaLength;
	const longText = "1".repeat(maxLength);
	const longFormula = formula(longText);
	longFormula.ca = true;
	const lengthResult = new excel.ParseResult();
	assert.equal(longFormula.parse(false, false, lengthResult), false);
	assert.equal(lengthResult.error, errors.FrmlMaxLength);
	assertUnparsed(longFormula, longText);
	assert.equal(longFormula.ca, true);

	for (const [text, expectedError] of [
		["RAND()+1==", errors.FrmlWrongOperator],
		["RAND()+1)", errors.FrmlWrongCountParentheses],
		["RAND()+(1,2)", errors.FrmlWrongOperator],
		["RAND()+{1,2;3}", errors.FrmlAnotherParsingError],
		["RAND()+?", errors.FrmlAnotherParsingError]
	]) {
		const parsed = formula(text);
		const result = new excel.ParseResult();
		assert.equal(parsed.parse(false, false, result), false, text);
		assert.equal(result.error, expectedError, text);
		assertUnparsed(parsed, text);
		assert.equal(parsed.ca, false, text);
	}

	const permissiveValid = formula("SUM(1,2)");
	const permissiveResult = new excel.ParseResult();
	assert.equal(permissiveValid.parse(false, false, permissiveResult, true), true);
	assert.equal(permissiveValid.isParsed, true);
	assert.equal(permissiveResult.error, undefined);
	assert.equal(permissiveValid.calculate().toString(), "3");

	const defNames = {
		NAME1: {parsedRef: {ca: false}},
		NAME2: {parsedRef: {ca: false}}
	};
	const workbook = {getDefinesNames: name => defNames[name]};
	const ws = sheet(workbook);
	const failedMultiDef = formula("RAND()+NAME1+NAME2+(", ws);
	assert.equal(failedMultiDef.parse(), false);
	assert.equal(defNames.NAME1.parsedRef.ca, false);
	assert.equal(defNames.NAME2.parsedRef.ca, false);

	const validMultiDef = formula("RAND()+NAME1+NAME2", ws);
	assert.equal(validMultiDef.parse(), true);
	assert.equal(defNames.NAME1.parsedRef.ca, true);
	assert.equal(defNames.NAME2.parsedRef.ca, true);

	for (const emptyText of ["", "   "]) {
		for (const prevCa of [false, true]) {
			const emptyFormula = formula(emptyText);
			emptyFormula.ca = prevCa;
			assert.equal(emptyFormula.parse(), false, JSON.stringify(emptyText));
			assertUnparsed(emptyFormula, emptyText);
			assert.equal(emptyFormula.ca, prevCa, JSON.stringify(emptyText));
			assert.equal(emptyFormula.findRefByOutStack(true), false, JSON.stringify(emptyText));
		}
	}
});

test("permissive mode isolates nested parse calls, keeps scanning after bad operators, and rolls back flags", () => {
	const nestedWs = sheet({getDefinesNames: () => { formula("1").parse(); return null; }});
	const nestedPermissive = formula("SUM(1==2,MYNAME)", nestedWs);
	assert.equal(nestedPermissive.parse(false, false, undefined, true), false);
	assertUnparsed(nestedPermissive, "SUM(1==2,MYNAME)");

	const badOpText = "SUM(1==2,D2)";
	const badOpWizard = new excel.ParseResult();
	const badOpFormula = formula(badOpText);
	assert.equal(badOpFormula.parse(false, false, badOpWizard, true), false);
	assert.equal(badOpWizard.error, errors.FrmlWrongOperator);
	assertUnparsed(badOpFormula, badOpText);
	assert.deepEqual(Array.from(badOpWizard.getArgumentsValue(badOpText)), ["1==2", "D2"]);

	const rollbackText = "RAND()+Sheet1!A1+MISSING(1)+MYNAME+1==2";
	for (const prevCa of [false, true]) {
		const defName = {parsedRef: {ca: false}};
		const rollbackWb = {getDefinesNames: () => defName};
		const rollbackWs = sheet(rollbackWb);
		rollbackWb.getWorksheetByName = () => rollbackWs;
		const parsed = formula(rollbackText, rollbackWs);
		parsed.ca = prevCa;
		const res = new excel.ParseResult();
		assert.equal(parsed.parse(false, false, res, true), false);
		assert.equal(res.error, errors.FrmlWrongOperator);
		assertUnparsed(parsed, rollbackText);
		assert.equal(parsed.ca, prevCa);
		assert.equal(parsed.is3D, false);
		assert.equal(parsed.unknownOrCustomFunction, null);
		assert.equal(defName.parsedRef.ca, false);
	}

	for (const [text, expectedError] of [
		["RAND()+1+*2", errors.FrmlWrongOperator],
		["RAND()+1+)", errors.FrmlOperandExpected],
		["RAND()+{?}", errors.FrmlAnotherParsingError],
		["RAND()+1+?", errors.FrmlAnotherParsingError]
	]) {
		const parsed = formula(text);
		const parseResult = new excel.ParseResult();
		assert.equal(parsed.parse(undefined, undefined, parseResult, true), false, text);
		assert.equal(parseResult.error, expectedError, text);
		assertUnparsed(parsed, text);
		assert.equal(parsed.ca, false, text);
	}
});
