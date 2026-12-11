// Run: node --test tests/common/unit-tests/theme-color-schemes.cjs
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const sdk = vm.createContext({
	document: {}, AscFormat: {},
	AscFonts: {CFontManager: class { Initialize() {} SetHintsProps() {} }},
	AscCommon: {AscBrowser: {}, History: {Add() {}}}
});
sdk.window = sdk;
for (const file of [
	"vendor/xregexp-all-min.js", "common/commonDefines.js", "common/apiCommon.js",
	"common/SerializeCommonWordExcel.js", "common/editorscommon.js", "common/HistoryCommon.js",
	"common/TableId.js", "common/Drawings/DrawingsChanges.js", "common/Drawings/Format/Format.js",
	"common/Drawings/Format/GraphicObjectBase.js", "common/Drawings/Format/Shape.js",
	"common/apiBase.js", "common/Shapes/ColorSchemes.js", "common/Shapes/Serialize.js",
	"common/Shapes/SerializeWriter.js", "common/Drawings/GraphicsBase.js", "common/Drawings/Metafile.js",
	"vendor/easysax.js", "cell/apiDefines.js",
	"common/intervalTree.js", "cell/utils/utils.js", "common/NumFormat.js",
	"cell/model/FormulaObjects/parserFormula.js", "cell/model/WorkbookElems.js"
]) {
	const source = fs.readFileSync(path.resolve(__dirname, "../../..", file), "utf8");
	vm.runInContext(source, sdk, {filename: file});
}

sdk.AscCommon.g_oTableId.TurnOff();
const format = sdk.AscFormat;
const api = sdk.AscCommon.baseEditorsApi.prototype;
const defaultColors = [
	"000000", "ffffff", "1f497d", "eeece1", "4f81bd", "c0504d",
	"9bbb59", "8064a2", "4bacc6", "f79646", "0000ff", "800080"
];

function hexColors(palette) {
	return Array.from(palette.get_colors(), color => color.get_hex());
}

test("complete theme keeps its palette order and custom colors", () => {
	const theme = format.GenerateDefaultTheme(null);
	const scheme = theme.themeElements.clrScheme;
	scheme.name = "Custom";
	scheme.colors[format.CLR_IDX_MAP.lt1] = format.CreateUniColorRGB(1, 2, 3);

	const {schemes, index} = api.getColorSchemes(theme);
	const expected = defaultColors.slice();
	expected[1] = "010203";
	assert.equal(schemes[index].scheme, scheme);
	assert.deepEqual(hexColors(schemes[index]), expected);
});

function writeTheme(theme) {
	const writer = new sdk.AscCommon.CBinaryFileWriter();
	writer.WriteTheme(theme);
	return writer.GetData();
}

function readTheme(data) {
	const reader = new sdk.AscCommon.BinaryPPTYLoader();
	reader.stream = new sdk.AscCommon.FileStream(data, data.length);
	return reader.ReadTheme();
}

const slots = format.CLR_IDX_MAP;

function customScheme(complete) {
	const scheme = complete ? format.GetDefaultTheme().themeElements.clrScheme.createDuplicate() : new format.ClrScheme();
	scheme.name = "Custom";
	scheme.colors[slots.accent1] = format.CreateUniColorRGB(10, 11, 12);
	if (!complete) {
		scheme.colors[slots.lt1] = new format.CUniColor();
	}
	return scheme;
}

function themeWithExtraScheme(complete) {
	const theme = new format.CTheme();
	theme.setColorScheme(customScheme(complete));
	const extra = new format.ExtraClrScheme();
	extra.setClrScheme(customScheme(complete));
	extra.clrScheme.name = "Extra";
	theme.addExtraClrSceme(extra, 0);
	return theme;
}

function rgb(color) {
	return (color.R << 16) | (color.G << 8) | color.B;
}

test("import completes main and extra schemes before rendering and writes the repaired colors", () => {
	const original = writeTheme(themeWithExtraScheme(false));
	const theme = readTheme(original);
	const main = theme.themeElements.clrScheme;
	const extra = theme.extraClrSchemeLst[0].clrScheme;
	const standard = format.GetDefaultTheme().themeElements.clrScheme;
	const expected = defaultColors.slice();
	expected[4] = "0a0b0c";
	const drawingColor = format.CreateSchemeUnicolorWithMods(slots.accent3);
	drawingColor.Calculate(theme);
	const cellColor = new sdk.AscCommonExcel.ThemeColor();
	cellColor.theme = 6;
	cellColor.rebuild(theme);
	assert.equal(rgb(drawingColor.RGBA), 0x9bbb59);
	assert.equal(cellColor.rgb, rgb(drawingColor.RGBA));
	const {schemes, index} = api.getColorSchemes(theme);
	assert.equal(schemes[index].scheme, main);
	for (const scheme of [main, extra]) {
		for (const slot of Object.values(slots)) {
			assert.ok(scheme.colors[slot]?.color);
			assert.notEqual(scheme.colors[slot], standard.colors[slot]);
			assert.notEqual(scheme.colors[slot].color, standard.colors[slot].color);
		}
		assert.deepEqual(hexColors(schemes.find(item => item.scheme === scheme)), expected);
	}
	const explicit = themeWithExtraScheme(true);
	assert.ok(schemes[index].isEqual(sdk.AscCommon.getAscColorScheme(explicit.themeElements.clrScheme, explicit)));
	const repaired = writeTheme(theme);
	assert.notDeepEqual(repaired, original);
	assert.deepEqual(repaired, writeTheme(explicit));
});

test("reading an empty XML color scheme fills its required slots", () => {
	const scheme = new format.ClrScheme();
	const xml = '<a:clrScheme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>';
	scheme.fromXml(new sdk.AscCommon.StaxParser(xml), true);
	assert.equal(rgb(scheme.colors[slots.accent3].color.RGBA), 0x9bbb59);
});

function emptyExtraScheme() {
	const data = new Uint8Array(4);
	const reader = new sdk.AscCommon.BinaryPPTYLoader();
	reader.stream = new sdk.AscCommon.FileStream(data, data.length);
	return reader.ReadExtraColorScheme();
}

test("an extra record without a color scheme does not hide valid palettes", () => {
	const theme = themeWithExtraScheme(true);
	const validScheme = theme.extraClrSchemeLst[0].clrScheme;
	theme.addExtraClrSceme(emptyExtraScheme(), 0);

	const extras = theme.getExtraAscColorSchemes();
	assert.equal(extras.length, 1);
	assert.equal(extras[0].scheme, validScheme);
	assert.equal(extras[0].get_accent1().get_hex(), "0a0b0c");
	const {schemes, index} = api.getColorSchemes(theme);
	assert.equal(schemes[index].get_accent1().get_hex(), "0a0b0c");
	assert.ok(schemes.some(scheme => scheme.scheme === validScheme));
});

test("an extra record without a color scheme survives a binary round trip", () => {
	const theme = themeWithExtraScheme(true);
	theme.addExtraClrSceme(emptyExtraScheme(), 0);

	const serialized = writeTheme(theme);
	const restored = readTheme(serialized);
	assert.equal(restored.extraClrSchemeLst.length, 2);
	assert.equal(restored.extraClrSchemeLst[0].clrScheme, null);
	assert.equal(restored.extraClrSchemeLst[1].clrScheme.name, "Extra");
	assert.equal(rgb(restored.extraClrSchemeLst[1].clrScheme.colors[slots.accent1].color.RGBA), 0x0a0b0c);
	const {schemes, index} = api.getColorSchemes(restored);
	assert.equal(schemes[index].get_accent1().get_hex(), "0a0b0c");
	assert.equal(restored.getExtraAscColorSchemes().length, 1);
	assert.deepEqual(writeTheme(restored), serialized);
});

test("selecting an extra palette removes its record after an empty record", () => {
	const theme = new format.CTheme();
	const previous = customScheme(true);
	previous.name = "Previous";
	previous.colors[slots.accent1] = format.CreateUniColorRGB(1, 2, 3);
	theme.setColorScheme(previous);
	const empty = emptyExtraScheme();
	const extra = new format.ExtraClrScheme();
	extra.setClrScheme(customScheme(true));
	theme.addExtraClrSceme(empty, 0);
	theme.addExtraClrSceme(extra, 1);

	theme.changeColorScheme(extra.clrScheme.createDuplicate());
	assert.equal(theme.extraClrSchemeLst.length, 2);
	assert.equal(theme.extraClrSchemeLst[1], empty);
	assert.equal(theme.getExtraClrScheme("Custom"), null);
	assert.equal(rgb(theme.getExtraClrScheme("Previous").colors[slots.accent1].color.RGBA), 0x010203);
	assert.equal(rgb(theme.themeElements.clrScheme.colors[slots.accent1].color.RGBA), 0x0a0b0c);
	assert.equal(theme.getExtraAscColorSchemes().length, 1);
});

test("cell and drawing colors handle an empty slot before theme preparation", () => {
	const theme = format.GenerateDefaultTheme(null);
	theme.themeElements.clrScheme.colors[slots.accent3] = new format.CUniColor();
	const cellColor = new sdk.AscCommonExcel.ThemeColor();
	cellColor.theme = 6;
	cellColor.rebuild(theme);
	assert.equal(cellColor.rgb, 0);
	const drawingColor = format.CreateSchemeUnicolorWithMods(slots.accent3);
	drawingColor.check(theme, format.GetDefaultColorMap());
	assert.equal(rgb(drawingColor.RGBA), 0);
	const palette = sdk.AscCommon.getAscColorScheme(theme.themeElements.clrScheme, theme);
	assert.equal(palette.get_accent3().get_hex(), "000000");
	const mapped = format.CreateSchemeUnicolorWithMods(slots.accent4);
	const colorMap = format.GenerateDefaultColorMap();
	colorMap.color_map[slots.accent4] = slots.accent2;
	mapped.check(theme, colorMap);
	assert.equal(rgb(mapped.RGBA), 0xc0504d);
	colorMap.color_map[slots.accent4] = slots.accent3;
	mapped.check(theme, colorMap);
	assert.equal(rgb(mapped.RGBA), 0x8064a2);
});

test("changing a partial custom scheme retains the old scheme in the extra palettes", () => {
	const theme = new format.CTheme();
	theme.setColorScheme(customScheme(false));
	theme.changeColorScheme(format.GetDefaultTheme().themeElements.clrScheme.createDuplicate());
	const saved = theme.getExtraClrScheme("Custom");
	assert.ok(saved);
	assert.equal(rgb(saved.colors[slots.accent1].color.RGBA), 0x0a0b0c);
});

test("an unsupported color record preserves the following custom color", () => {
	const writer = new sdk.AscCommon.CBinaryFileWriter();
	writer.StartRecord(0);
	writer.WriteUChar(sdk.AscCommon.g_nodeAttributeStart);
	writer.WriteUChar(sdk.AscCommon.g_nodeAttributeEnd);
	writer.StartRecord(slots.accent3);
	writer.StartRecord(99);
	writer.WriteUChar(0);
	writer.EndRecord();
	writer.EndRecord();
	writer.WriteRecord1(slots.accent4, format.CreateUniColorRGB(1, 2, 3), writer.WriteUniColor);
	writer.EndRecord();

	const data = writer.GetData();
	const reader = new sdk.AscCommon.BinaryPPTYLoader();
	reader.stream = new sdk.AscCommon.FileStream(data, data.length);
	reader.stream.GetUChar();
	const scheme = new format.ClrScheme();
	reader.ReadClrScheme(scheme);
	assert.equal(rgb(scheme.colors[slots.accent3].color.RGBA), 0x9bbb59);
	assert.equal(rgb(scheme.colors[slots.accent4].color.RGBA), 0x010203);
});

test("the repaired scheme survives a serialized history change and undo", () => {
	const theme = readTheme(writeTheme(themeWithExtraScheme(false)));
	const before = theme.themeElements.clrScheme;
	const after = format.GetDefaultTheme().themeElements.clrScheme;
	const type = sdk.AscDFH.historyitem_ThemeSetColorScheme;
	const change = new sdk.AscDFH.CChangesDrawingsObjectNoId(theme, type, before, after);
	const writer = new sdk.AscCommon.CMemory();
	writer.WriteLong(type);
	change.WriteToBinary(writer);

	const stream = new sdk.AscCommon.FT_Stream2(writer.data, writer.pos);
	const peer = new format.CTheme();
	const Change = sdk.AscDFH.changesFactory[stream.GetLong()];
	const received = new Change(peer);
	received.ReadFromBinary(stream);
	received.Redo();
	assert.deepEqual(hexColors(sdk.AscCommon.getAscColorScheme(peer.themeElements.clrScheme, peer)), defaultColors);
	received.Undo();
	const restored = peer.themeElements.clrScheme;
	assert.equal(restored.name, before.name);
	assert.equal(rgb(restored.colors[slots.accent1].color.RGBA), 0x0a0b0c);
	assert.equal(rgb(restored.colors[slots.accent3].color.RGBA), 0x9bbb59);
});
