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

(function () {
	const types = ["lineNormal", "line3D", "pie", "pie3D"];
	const storages = ["numLit", "numRef"];
	const snapshots = window.chartPointCountSnapshots = {};

	function roundTrip(chart) {
		const memory = new AscCommon.CMemory();
		new AscCommon.BinaryChartWriter(memory).WriteCT_ChartSpace(chart, null, true);
		const data = memory.GetData();
		const restored = new AscFormat.CChartSpace();
		const reader = new AscCommon.BinaryChartReader(new AscCommon.FT_Stream2(data, data.length));
		reader.ExternalReadCT_ChartSpace(data.length, restored, null);
		restored.setSpPr(chart.spPr.createDuplicate());
		restored.parent = chart.parent;
		restored.setBDeleted(false);
		return restored;
	}

	function makeChart(options, explicit) {
		const indexes = options.indexes || [0, 1, 2];
		const length = options.length === undefined ? (indexes.length ? Math.max.apply(null, indexes) + 1 : 0) : options.length;
		const categories = Array.from({length: length}, function (_, index) { return "Category " + index; });
		const inputs = options.series || [{}];
		const names = inputs.map(function (_, index) { return "Values " + index; });
		const values = inputs.map(function () { return [1, 2, 3]; });
		const chart = AscFormat.builder_CreateChart(100, 70, options.type, categories, names, values, 2);
		const host = AscTest.CreateLogicDocument();
		chart.parent = host.DrawingObjects || host.Slides[0];
		chart.setBDeleted(false);
		chart.isFrameChart = true;
		chart.chart.setDispBlanksAs(options.blanks === undefined ? AscFormat.DISP_BLANKS_AS_ZERO : options.blanks);
		if (options.type === "pie3D") {
			chart.chart.view3D.setRAngAx(options.rightAngle !== false);
			chart.chart.view3D.setRotY(25);
			chart.chart.view3D.setRotX(25);
		}
		AscFormat.builder_SetShowDataLabels(chart, false, false, options.labels !== false, false);
		const model = chart.chart.plotArea.charts[0];
		model.series.forEach(function (series, position) {
			const input = inputs[position];
			const pointIndexes = input.indexes || indexes;
			const count = input.count === undefined
				? (pointIndexes.length ? Math.max.apply(null, pointIndexes) + 1 : 0) : input.count;
			const cache = createNumericCache(pointIndexes, explicit || input.explicit ? count : undefined);
			const pointValues = input.values || options.values;
			if (pointValues) {
				cache.pts.forEach(function (point, index) { point.setVal(pointValues[index]); });
			}
			if (options.zeros) {
				cache.pts.forEach(function (point) { point.setVal(0); });
			}
			if (options.storage === "numRef") {
				series.val.numRef.setNumCache(cache);
			} else {
				series.val.setNumRef(null);
				series.val.setNumLit(cache);
			}
			if (options.noCategories) { series.setCat(null); }
			if (options.smooth !== undefined) { series.setSmooth(options.smooth); }
			if (options.strokeWidth) {
				if (!series.spPr) { series.setSpPr(new AscFormat.CSpPr()); }
				const line = new AscFormat.CLn();
				line.w = options.strokeWidth;
				line.Fill = AscFormat.CreateSolidFillRGB(0, 0, 0);
				series.spPr.setLn(line);
			}
			(options.colors || []).forEach(function (color) {
				const point = new AscFormat.CDPt();
				point.setIdx(color.index);
				point.setSpPr(new AscFormat.CSpPr());
				point.spPr.setFill(AscFormat.CreateSolidFillRGB(color.rgb[0], color.rgb[1], color.rgb[2]));
				series.addDPt(point);
			});
		});
		if (options.trendline) { chart.showTrendlines(true, AscFormat.TRENDLINE_TYPE_LINEAR); }
		if (options.upDownBars) {
			const bars = new AscFormat.CUpDownBars();
			bars.setUpBars(new AscFormat.CSpPr());
			bars.setDownBars(new AscFormat.CSpPr());
			model.setUpDownBars(bars);
		}
		if (options.errorBars) {
			const bars = new AscFormat.CErrBars();
			bars.setErrBarType(AscFormat.st_errbartypeBOTH);
			bars.setErrDir(AscFormat.st_errdirY);
			if (options.errorBars === "stddev") {
				bars.setErrValType(AscFormat.st_errvaltypeSTDDEV);
			} else if (options.errorBars === "stderr") {
				bars.setErrValType(AscFormat.st_errvaltypeSTDERR);
			} else if (options.errorBars === "percentage") {
				bars.setErrValType(AscFormat.st_errvaltypePERCENTAGE);
				bars.setVal(10);
			} else {
				bars.setErrValType(AscFormat.st_errvaltypeFIXEDVAL);
				bars.setVal(1);
			}
			model.series[0].addErrBars(bars);
		}
		if (options.legend === false) { chart.chart.setLegend(null); }
		if (options.roundTrip !== false) {
			const restored = roundTrip(chart);
			restored.isFrameChart = true;
			restored.chart.plotArea.charts[0].series.forEach(function (series, position) {
				if (inputs[position].hidden) { series.isHidden = true; }
			});
			return restored;
		}
		return chart;
	}

	function snapshot(chart, drawn) {
		const model = chart.chart.plotArea.charts[0];
		const drawer = chart.chartObj.charts[model.Id];
		function paths(value) {
			if (typeof value === "number") {
				const path = chart.GetPath(value);
				return Array.from(path.getArrPathCommand().slice(value + 1, value + 1 + path.getMemoryLength()));
			}
			if (!value || typeof value !== "object") { return value; }
			if (Array.isArray(value)) { return value.map(paths); }
			const result = {};
			Object.keys(value).forEach(function (key) { result[key] = paths(value[key]); });
			return result;
		}
		function text(body) { return body && body.content ? body.content.GetText() : null; }
		const result = {
			drawn: drawn,
			paths: paths(drawer.paths),
			points: model.series.map(function (series) {
				return series.getNumPts().map(function (point) {
					const label = point.compiledDlb;
					return {idx: point.idx, value: point.val, label: label ? {x: label.x, y: label.y, text: text(label.txBody)} : null};
				});
			}),
			axes: model.axId.map(function (axis) {
				return (axis.xPoints || axis.yPoints || []).map(function (point) { return {value: point.val, pos: point.pos}; });
			}),
			legend: chart.chart.legend ? chart.chart.legend.calcEntryes.map(function (entry) {
				function origin(transform) {
					return [transform.TransformPointX(0, 0), transform.TransformPointY(0, 0)];
				}
				return {idx: entry.idx, text: text(entry.txBody), textOrigin: origin(entry.transformText),
					markers: ["marker", "lineMarker"].map(function (kind) {
						const marker = entry.calcMarkerUnion && entry.calcMarkerUnion[kind];
						return marker ? origin(marker.transform) : null;
					})};
			}) : []
		};
		function checkFinite(value) {
			if (typeof value === "number" && !Number.isFinite(value)) { throw new Error("Non-finite geometry"); }
			if (value && typeof value === "object") { Object.keys(value).forEach(function (key) { checkFinite(value[key]); }); }
		}
		checkFinite(result);
		return JSON.parse(JSON.stringify(result));
	}

	function paint(fill) {
		if (!fill) { return null; }
		const rgba = fill.getRGBAColor();
		return {type: fill.fill && fill.fill.type, color: [rgba.R, rgba.G, rgba.B, rgba.A]};
	}

	function calculate(chart) {
		chart.recalculate();
		const drawn = [];
		const drawPath = chart.chartObj.drawPath;
		chart.chartObj.drawPath = function (id, pen, brush) {
			if (AscFormat.isRealNumber(id)) {
				const path = chart.GetPath(id);
				drawn.push({commands: Array.from(path.getArrPathCommand().slice(id + 1, id + 1 + path.getMemoryLength())),
					pen: pen ? {width: pen.w, fill: paint(pen.Fill)} : null, brush: paint(brush)});
			}
			return drawPath.apply(this, arguments);
		};
		const canvas = document.createElement("canvas");
		canvas.width = 600;
		canvas.height = 420;
		const graphics = new AscCommon.CGraphics();
		graphics.init(canvas.getContext("2d"), 600, 420, 100, 70);
		graphics.m_oFontManager = AscCommon.g_fontManager;
		try {
			chart.chartObj.draw(chart, graphics);
		} finally {
			chart.chartObj.drawPath = drawPath;
		}
		return snapshot(chart, drawn);
	}

	function equalNumbers(assert, actual, expected, name) {
		if (typeof expected === "number") {
			assert.ok(Number.isFinite(actual) && Math.abs(actual - expected) <= 1e-6, name);
		} else if (expected && typeof expected === "object") {
			if (!actual || typeof actual !== "object") {
				assert.ok(false, name + " is missing");
				return;
			}
			assert.deepEqual(Object.keys(actual), Object.keys(expected), name + " structure");
			Object.keys(expected).forEach(function (key) { equalNumbers(assert, actual[key], expected[key], name + "." + key); });
		} else {
			assert.strictEqual(actual, expected, name);
		}
	}

	function register(name, options) {
		QUnit.test(name, function (assert) {
			const control = makeChart(options, true);
			const expected = calculate(control);
			snapshots[name] = expected;
			if (window.chartPointCountBaseline && window.chartPointCountBaseline[name]) {
				const baseline = window.chartPointCountBaseline[name];
				const inputs = options.series || [{indexes: options.indexes || [0, 1, 2]}];
				const sparse3D = options.type === "line3D" && inputs.some(function (input) {
					return (input.indexes || options.indexes || []).some(function (index, position) { return index !== position; });
				});
				if (sparse3D) {
					// Older builds created paths for synthetic points. Compare geometry at stored points.
					const storedGeometry = function (snapshot) {
						const paths = Object.assign({}, snapshot.paths);
						if (paths.points) {
							paths.points = paths.points.map(function (series, index) {
								return snapshot.points[index].map(function (point) { return series[point.idx] || null; });
							});
						}
						if (paths.series) {
							paths.series = paths.series.map(function (series, index) {
								return snapshot.points[index].map(function (point) {
									return [series[point.idx - 1] || null, series[point.idx] || null];
								});
							});
						}
						const result = Object.assign({}, snapshot, {paths: paths});
						delete result.drawn;
						return result;
					};
					equalNumbers(assert, storedGeometry(expected), storedGeometry(baseline), "Explicit geometry baseline");
				} else if ((options.type === "pie" || options.type === "pie3D") && options.indexes &&
					options.indexes.some(function (index, position) { return index !== position; })) {
					// Older builds created unpainted paths for the gaps between real sectors.
					const visibleSectors = function (snapshot) {
						return Object.assign({}, snapshot, {
							paths: Object.assign({}, snapshot.paths, {
								series: options.indexes.map(function (index) { return snapshot.paths.series[index]; })
							}),
							drawn: snapshot.drawn.filter(function (path) { return path.pen || path.brush; })
						});
					};
					equalNumbers(assert, visibleSectors(expected), visibleSectors(baseline), "Explicit visible sectors");
				} else {
					equalNumbers(assert, expected, baseline, "Explicit baseline");
				}
			}
			const actualChart = makeChart(options, false);
			const beforeCounts = actualChart.chart.plotArea.charts[0].series.map(function (series) {return series.val.getNumCache().ptCount;});
			assert.ok(beforeCounts.indexOf(null) !== -1, "A count is absent before the full recalculation");
			const actual = calculate(actualChart);
			assert.deepEqual(actualChart.chart.plotArea.charts[0].series.map(function (series) {return series.val.getNumCache().ptCount;}), beforeCounts, "Stored counts are unchanged");
			assert.deepEqual(actual.points[0].map(function (point) {return point.idx;}), (options.series && options.series[0].indexes) || options.indexes || [0, 1, 2], "Point indexes are retained");
			actual.points.forEach(function (points, position) {
				const input = (options.series || [{}])[position];
				const indexes = input.indexes || options.indexes || [0, 1, 2];
				const values = indexes.map(function (index, valueIndex) {
					const inputValues = input.values || options.values;
					return [index, options.zeros ? 0 : (inputValues ? inputValues[valueIndex] : valueIndex + 1)];
				});
				assert.deepEqual(points.map(function (point) { return [point.idx, point.value]; }), values,
					"Input values and sparse positions are retained");
				points.forEach(function (point) {
					if (options.labels === false) { assert.strictEqual(point.label, null, "Labels remain disabled"); }
					if (point.label && point.label.text !== null) {
						assert.strictEqual(point.label.text.trim(), String(point.value), "Label shows its own point value");
					}
				});
			});
			equalNumbers(assert, actual, expected, "Absent count matches explicit count");
		});
	}

	QUnit.module("Chart geometry without stored point counts");
	types.forEach(function (type) {
		storages.forEach(function (storage) {
			register(type + " " + storage + " binary round trip", {type: type, storage: storage});
			register(type + " " + storage + " sparse last point", {type: type, storage: storage, indexes: [0, 2, 5]});
			register(type + " " + storage + " missing first point", {type: type, storage: storage, indexes: [2, 5], values: [2, 3]});
			register(type + " " + storage + " no labels", {type: type, storage: storage, labels: false});
			register(type + " " + storage + " sparse no labels",
				{type: type, storage: storage, indexes: [0, 2, 5], labels: false});
		});
		register(type + " created in memory", {type: type, storage: "numLit", roundTrip: false});
		register(type + " sparse created in memory",
			{type: type, storage: "numLit", indexes: [0, 2, 5], roundTrip: false});
		register(type + " empty", {type: type, storage: "numLit", indexes: []});
		register(type + " single point", {type: type, storage: "numLit", indexes: [0]});
		register(type + " zero values", {type: type, storage: "numLit", zeros: true});
	});
	storages.forEach(function (storage) {
		register("pie3D perspective " + storage, {type: "pie3D", storage: storage, rightAngle: false});
		register("pie3D perspective sparse " + storage, {type: "pie3D", storage: storage, rightAngle: false, indexes: [0, 2, 5]});
		register("pie3D perspective missing first " + storage,
			{type: "pie3D", storage: storage, rightAngle: false, indexes: [2, 5], values: [2, 3]});
		register("pie3D perspective no labels " + storage,
			{type: "pie3D", storage: storage, rightAngle: false, labels: false});
		register("pie3D perspective sparse no labels " + storage,
			{type: "pie3D", storage: storage, rightAngle: false, indexes: [0, 2, 5], labels: false});
		[false, true].forEach(function (rightAngle) {
			register("pie3D visible border " + storage + " " + rightAngle,
				{type: "pie3D", storage: storage, rightAngle: rightAngle, strokeWidth: 72000});
		});
	});
	[false, true].forEach(function (rightAngle) {
		QUnit.test("Sparse 3D pie allocates paths only for stored points: " + rightAngle, function (assert) {
			const indexes = [2, 8191];
			const chart = makeChart({type: "pie3D", storage: "numLit", indexes: indexes, length: 2,
				noCategories: true, legend: false, rightAngle: rightAngle}, false);
			let allocations = 0;
			const allocatePath = chart.AllocPath;
			chart.AllocPath = function () {
				++allocations;
				return allocatePath.apply(this, arguments);
			};
			const result = calculate(chart);
			assert.deepEqual(Object.keys(result.paths.series).filter(function (index) {
				return result.paths.series[index] !== null;
			}).map(Number), indexes, "Sectors retain their logical point indexes");
			assert.ok(allocations < 32, "Only the two sectors need paths: " + allocations);
			assert.ok(result.points[0].every(function (point) { return point.label && point.label.text; }),
				"Both stored points retain their labels");
			assert.ok(result.drawn.some(function (path) { return path.brush && path.brush.type === 3; }),
				"The chart draws filled sectors");
		});
	});
	[false, true].forEach(function (zeros) {
		QUnit.test("Sparse 2D pie allocates paths only for stored points, all zero: " + zeros, function (assert) {
			const indexes = [8191, 2];
			const chart = makeChart({type: "pie", storage: "numLit", indexes: indexes, length: 2,
				noCategories: true, legend: false, zeros: zeros}, false);
			let allocations = 0;
			const allocatePath = chart.AllocPath;
			chart.AllocPath = function () {
				++allocations;
				return allocatePath.apply(this, arguments);
			};
			const result = calculate(chart);
			assert.deepEqual(Object.keys(result.paths.series).filter(function (index) {
				return result.paths.series[index] !== null;
			}).map(Number), [2, 8191],
				"Both sectors retain their logical point indexes regardless of cache order");
			assert.ok(allocations < 16, "Only the two sectors need paths: " + allocations);
			assert.deepEqual(result.points[0].map(function (point) { return point.label.text.trim(); }),
				zeros ? ["0", "0"] : ["1", "2"], "The labels show the original values");
		});
	});
	QUnit.test("3D pie can recalculate labels when the explicit count excludes every value", function (assert) {
		const chart = makeChart({type: "pie3D", storage: "numLit", indexes: [2, 3], length: 2,
			noCategories: true, legend: false, series: [{count: 1, explicit: true}]}, true);
		const result = calculate(chart);
		assert.deepEqual(Object.keys(result.paths.series || []), [], "No sector lies within the explicit range");
		assert.deepEqual(result.points[0].map(function (point) { return point.idx; }), [2, 3],
			"Stored points survive recalculation");
	});
	QUnit.test("A missing first 3D pie slot does not absorb its sweep into a stored sector", function (assert) {
		function sector(indexes, values) {
			const chart = makeChart({type: "pie3D", storage: "numLit", indexes: indexes, length: 3,
				values: values, labels: false, legend: false, rightAngle: false}, false);
			return calculate(chart).paths.series[2];
		}
		equalNumbers(assert, sector([2, 2], [1, 1]), sector([0, 2, 2], [0, 1, 1]), "Stored sector geometry");
	});
	["lineNormal", "line3D"].forEach(function (type) {
		register(type + " automatic categories", {type: type, storage: "numLit", noCategories: true});
		register(type + " sparse automatic categories",
			{type: type, storage: "numLit", indexes: [0, 2, 5], noCategories: true});
		[AscFormat.DISP_BLANKS_AS_GAP, AscFormat.DISP_BLANKS_AS_SPAN].forEach(function (blanks) {
			register(type + " blanks " + blanks, {type: type, storage: "numLit", indexes: [0, 2, 5], blanks: blanks});
		});
	});
	[false, true].forEach(function (smooth) {
		register("lineNormal smooth " + smooth, {type: "lineNormal", storage: "numLit", indexes: [0, 2, 5], smooth: smooth});
		register("lineNormal dense smooth " + smooth, {type: "lineNormal", storage: "numLit", smooth: smooth});
	});
	["lineNormal", "line3D"].forEach(function (type) {
		register(type + " empty first and mixed count series", {type: type, storage: "numLit", indexes: [0, 2, 5], series: [{indexes: []}, {indexes: [0, 1, 2], explicit: true}, {indexes: [0, 2, 5]}]});
		register(type + " explicit first series", {type: type, storage: "numLit", indexes: [0, 2, 5], series: [{indexes: [0, 1, 2], explicit: true}, {indexes: [0, 2, 5]}]});
		register(type + " hidden longer series", {type: type, storage: "numLit", series: [{indexes: [0, 1, 2]}, {indexes: [0, 2, 5], hidden: true}], length: 6});
		register(type + " reversed mixed series", {type: type, storage: "numLit", indexes: [0, 2, 5],
			series: [{indexes: [0, 2, 5]}, {indexes: [0, 1, 2], explicit: true}, {indexes: []}]});
		QUnit.test(type + " series visibility changes retain the range", function (assert) {
			const options = {type: type, storage: "numLit", length: 6,
				series: [{indexes: [0, 1, 2]}, {indexes: [0, 2, 5], hidden: true}]};
			const chart = makeChart(options, false);
			calculate(chart);
			const model = chart.chart.plotArea.charts[0];
			assert.strictEqual(chart.chartObj.calculateCountSeries(model).points, 3);
			model.series[1].isHidden = false;
			chart.setRecalculateInfo();
			const visible = calculate(chart);
			assert.strictEqual(chart.chartObj.calculateCountSeries(model).points, 6);
			options.series[1].hidden = false;
			equalNumbers(assert, visible, calculate(makeChart(options, true)), "Visible series matches explicit control");
		});
	});
	["lineStacked", "lineStackedPercent"].forEach(function (type) {
		register(type + " sparse series", {type: type, storage: "numLit", indexes: [0, 2, 5], series: [{}, {}]});
	});
	register("line trendline sparse", {type: "lineNormal", storage: "numLit", indexes: [0, 2, 5], trendline: true});
	register("line upDownBars sparse", {type: "lineNormal", storage: "numLit", indexes: [0, 2, 5], series: [{}, {}], upDownBars: true});
	register("line errorBars sparse", {type: "lineNormal", storage: "numLit", indexes: [0, 2, 5], errorBars: true});
	["stddev", "stderr"].forEach(function (errorBars) {
		storages.forEach(function (storage) {
			register("line errorBars " + errorBars + " sparse without categories " + storage,
				{type: "lineNormal", storage: storage, indexes: [0, 2, 5], errorBars: errorBars, noCategories: true});
			register("line errorBars " + errorBars + " sparse with extra categories " + storage,
				{type: "lineNormal", storage: storage, indexes: [0, 2, 5], length: 8, errorBars: errorBars});
		});
	});

	QUnit.test("Standard deviation error bars use the effective series count", function (assert) {
		["stddev", "stderr"].forEach(function (errorBars) {
			storages.forEach(function (storage) {
				[undefined, 6, 8].forEach(function (storedCount) {
					const chart = makeChart({type: "lineNormal", storage: storage, indexes: [0, 2, 5],
						length: 8, errorBars: errorBars, series: [{count: storedCount}]}, storedCount !== undefined);
					calculate(chart);
					const model = chart.chart.plotArea.charts[0];
					const bar = model.series[0].errBars[0];
					const drawer = chart.chartObj;
					const paths = drawer.errBars.paths[model.Id][0][bar.Id];
					assert.strictEqual(paths.length, 3, errorBars + " draws a bar for each real point");
					const count = storedCount === undefined ? 6 : storedCount;
					const mean = 6 / count;
					const deviation = count === 6 ? 1 : Math.sqrt(6.6875 / 7);
					const center = errorBars === "stddev" ? mean : 1;
					const magnitude = errorBars === "stddev" ? deviation : deviation / Math.sqrt(count);
					const axis = drawer.getAxisByPos(model.axId, false);
					const path = chart.GetPath(paths[0]);
					[center - magnitude, center + magnitude].forEach(function (value, index) {
						const expected = drawer.getYPosition(value, axis, true);
						assert.ok(Math.abs(path.getCommandByIndex(index).Y - expected) < 1e-6,
							errorBars + " " + storage + " endpoint with stored count " + storedCount);
					});
				});
			});
		});
	});

	["STDDEV", "STDERR"].forEach(function (type) {
		QUnit.test("Scatter " + type + " error bars use the range of their own axis", function (assert) {
			[true, false].forEach(function (explicitX) {
				const chart = AscFormat.builder_CreateChart(100, 70, "scatter", [], ["Values"], [[10, 20, 30]], 2);
				const host = AscTest.CreateLogicDocument();
				chart.parent = host.DrawingObjects || host.Slides[0];
				const series = chart.chart.plotArea.charts[0].series[0];
				const xValues = explicitX ? new AscFormat.CCat() : null;
				if (xValues) {
					xValues.setNumLit(createNumericCache([0, 1, 2, 3]));
				}
				series.setXVal(xValues);
				[AscFormat.st_errdirX, AscFormat.st_errdirY].forEach(function (direction) {
					const bar = new AscFormat.CErrBars();
					bar.setErrDir(direction);
					bar.setErrBarType(AscFormat.st_errbartypeBOTH);
					bar.setErrValType(AscFormat["st_errvaltype" + type]);
					series.addErrBars(bar);
				});
				const restored = roundTrip(chart);
				restored.isFrameChart = true;
				calculate(restored);
				const drawer = restored.chartObj;
				const model = restored.chart.plotArea.charts[0];
				const barPaths = drawer.errBars.paths[model.Id][0];
				const isDeviation = type === "STDDEV";
				const xCount = explicitX ? 4 : 3;
				const xDeviation = explicitX ? Math.sqrt(5 / 3) : 1;
				model.series[0].errBars.forEach(function (bar) {
					const horizontal = bar.errDir === AscFormat.st_errdirX;
					const center = horizontal ? (isDeviation ? (xCount + 1) / 2 : 1) : (isDeviation ? 20 : 10);
					const deviation = horizontal ? xDeviation : 10;
					const magnitude = isDeviation ? deviation : deviation / Math.sqrt(horizontal ? xCount : 3);
					const axis = drawer.getAxisByPos(model.axId, horizontal);
					const paths = barPaths[bar.Id];
					assert.strictEqual(paths.length, 3, "Bars are drawn at all three paired positions");
					const path = restored.GetPath(paths[0]);
					[center - magnitude, center + magnitude].forEach(function (value, index) {
						const command = path.getCommandByIndex(index);
						const expected = drawer.getYPosition(value, axis, true);
						assert.ok(Math.abs((horizontal ? command.X : command.Y) - expected) < 1e-6,
							(explicitX ? "Explicit X, " : "Implicit X, ") + (horizontal ? "horizontal" : "vertical") +
							" endpoint at " + value);
					});
				});
			});
		});
	});

	QUnit.test("Stacked line deviation uses current series values after recalculation", function (assert) {
		const chart = makeChart({type: "lineStacked", storage: "numLit", indexes: [0, 2, 5],
			series: [{values: [1, 2, 3]}, {values: [2, 4, 6]}], errorBars: "stddev", labels: false}, false);
		const model = chart.chart.plotArea.charts[0];
		const bar = model.series[0].errBars[0];
		model.series[0].removeErrBars(0);
		model.series[1].addErrBars(bar);

		function checkEndpoints(mean, deviation) {
			calculate(chart);
			const drawer = chart.chartObj;
			const axis = drawer.getAxisByPos(model.axId, false);
			const paths = drawer.errBars.paths[model.Id][1][bar.Id];
			assert.strictEqual(paths.length, 3, "Bars are drawn at all three stacked points");
			const path = chart.GetPath(paths[0]);
			[mean - deviation, mean + deviation].forEach(function (value, index) {
				assert.ok(Math.abs(path.getCommandByIndex(index).Y - drawer.getYPosition(value, axis, true)) < 1e-6,
					"Stacked bar endpoint at " + value);
			});
		}

		checkEndpoints(3, 3);
		model.series[1].val.getNumCache().getPtByIndex(5).setVal(9);
		chart.setRecalculateInfo();
		checkEndpoints(3.5, Math.sqrt(15.75));
	});

	QUnit.test("Forced recalculation and another binary round trip preserve sparse data", function (assert) {
		const chart = makeChart({type: "lineNormal", storage: "numLit", indexes: [0, 2, 5]}, false);
		const before = calculate(chart);
		chart.setRecalculateInfo();
		equalNumbers(assert, calculate(chart), before, "Forced recalculation");
		const cache = chart.chart.plotArea.charts[0].series[0].val.getNumCache();
		const added = new AscFormat.CNumericPoint();
		added.setIdx(8);
		added.setVal(4);
		cache.addPt(added);
		chart.setRecalculateInfo();
		const changed = calculate(chart);
		assert.strictEqual(cache.getPtCount(), 9, "New last index extends the range");
		assert.deepEqual(changed.points[0].map(function (point) {return point.idx;}), [0, 2, 5, 8]);
		const restored = roundTrip(chart);
		restored.isFrameChart = true;
		const restoredCache = restored.chart.plotArea.charts[0].series[0].val.getNumCache();
		assert.strictEqual(restoredCache.ptCount, null, "Binary writer does not add a count");
		assert.deepEqual(restoredCache.pts.map(function (point) {return [point.idx, point.val];}), [[0, 1], [2, 2], [5, 3], [8, 4]]);
		cache.removeDPt(3);
		chart.setRecalculateInfo();
		equalNumbers(assert, calculate(chart), before, "Removed last point");
	});

	QUnit.test("Sparse line3D draws the segment reaching the last real point", function (assert) {
		const chart = makeChart({type: "line3D", storage: "numLit", indexes: [0, 2, 5], labels: false}, false);
		chart.recalculate();
		const calls = [];
		const original = chart.chartObj.drawPath;
		chart.chartObj.drawPath = function (id) {
			calls.push(id);
			return original.apply(this, arguments);
		};
		calculate(chart);
		const model = chart.chart.plotArea.charts[0];
		const segment = chart.chartObj.charts[model.Id].paths.series[0][4];
		assert.ok(segment && segment.length > 0, "The segment reaching idx=5 exists");
		assert.ok(segment.some(function (id) {return AscFormat.isRealNumber(id) && calls.indexOf(id) !== -1;}), "The last segment reaches the real drawing method");
	});

	[
		["normal", AscFormat.GROUPING_STANDARD, AscFormat.DISP_BLANKS_AS_ZERO],
		["stacked", AscFormat.GROUPING_STACKED, AscFormat.DISP_BLANKS_AS_ZERO],
		["percent stacked", AscFormat.GROUPING_PERCENT_STACKED, AscFormat.DISP_BLANKS_AS_ZERO],
		["stacked gap", AscFormat.GROUPING_STACKED, AscFormat.DISP_BLANKS_AS_GAP],
		["percent stacked span", AscFormat.GROUPING_PERCENT_STACKED, AscFormat.DISP_BLANKS_AS_SPAN]
	].forEach(function ([name, grouping, blanks]) {
		QUnit.test("Sparse line3D crosses zero without allocating paths for each blank: " + name,
			function (assert) {
				const last = 8191;
				const fixture = makeChart({type: "line3D", storage: "numLit", indexes: [0, last], length: 2,
					noCategories: true, legend: false, smooth: false, roundTrip: false,
					blanks: blanks}, false);
				fixture.chart.plotArea.charts[0].setGrouping(grouping);
				const chart = roundTrip(fixture);
				chart.isFrameChart = true;
				let allocations = 0;
				const allocatePath = chart.AllocPath;
				chart.AllocPath = function () {
					++allocations;
					return allocatePath.apply(this, arguments);
				};
				const result = calculate(chart);
				const paths = result.paths.series[0];
				assert.deepEqual(Object.keys(paths).filter(function (index) { return paths[index]; }).map(Number),
					[0, 1, last - 1], "The zero section and both slopes are present");
				assert.ok(allocations < 64, "Path allocations do not grow with the number of blanks: " + allocations);
				const zeroFaces = paths[1].filter(Boolean).map(JSON.stringify);
				const drawn = result.drawn.filter(function (path) { return zeroFaces.includes(JSON.stringify(path.commands)); });
				assert.ok(drawn.some(function (path) { return path.brush &&
					Math.max(path.commands[1], path.commands[4], path.commands[7], path.commands[10]) -
					Math.min(path.commands[1], path.commands[4], path.commands[7], path.commands[10]) > 50;
				}), "A filled zero section spans the plot");
				assert.deepEqual(result.points[0].map(function (point) { return point.label.text.trim(); }),
					["1", "2"], "The stored values retain their labels");
			});
	});
	[AscFormat.GROUPING_STACKED, AscFormat.GROUPING_PERCENT_STACKED].forEach(function (grouping) {
		QUnit.test("Sparse line3D retains the change in height caused by another series: " + grouping,
			function (assert) {
				const last = 255;
				const middle = 127;
				const fixture = makeChart({type: "line3D", storage: "numLit", length: 2, noCategories: true,
					legend: false, labels: false, smooth: false, roundTrip: false, blanks: AscFormat.DISP_BLANKS_AS_ZERO,
					series: [{indexes: [0, middle, last], values: [1, 4, 2]}, {indexes: [0, last], values: [2, 1]}]
				}, false);
				fixture.chart.plotArea.charts[0].setGrouping(grouping);
				const chart = roundTrip(fixture);
				chart.isFrameChart = true;
				const result = calculate(chart);
				const paths = result.paths.series[1];
				assert.deepEqual(Object.keys(paths).filter(function (index) { return paths[index]; }).map(Number),
					[0, 1, middle - 1, middle, middle + 1, last - 1],
					"The upper series keeps both slopes around the lower series' value");
			});
	});

	QUnit.test("An explicit trailing range is preserved", function (assert) {
		const chart = makeChart({type: "lineNormal", storage: "numLit", indexes: [0, 2, 5], length: 8, series: [{count: 8}]}, true);
		calculate(chart);
		const cache = chart.chart.plotArea.charts[0].series[0].val.getNumCache();
		assert.strictEqual(cache.ptCount, 8);
		assert.strictEqual(cache.getPtCount(), 8);
		assert.strictEqual(chart.chartObj.calculateCountSeries(chart.chart.plotArea.charts[0]).points, 8);
	});

	if (AscTest.Editor.wbModel) {
		QUnit.test("Accessible references update the real worksheet cache", function (assert) {
			const api = AscTest.Editor;
			api.asc_insertWorksheet(["PointCountSource"]);
			const worksheet = api.wbModel.getWorksheetByName("PointCountSource");
			worksheet.getRange2("A1:A6").fillData([[1], [""], [2], [""], [""], [3]]);
			const chart = makeChart({type: "lineNormal", storage: "numRef", indexes: [0, 2, 5]}, false);
			chart.setWorksheet(worksheet);
			const reference = chart.chart.plotArea.charts[0].series[0].val.numRef;
			reference.setF("'PointCountSource'!$A$1:$A$6");
			chart.setRecalculateInfo();
			calculate(chart);
			assert.strictEqual(reference.numCache.ptCount, 6, "The source supplies the explicit count");
			worksheet.getRange2("A6").setValue("42");
			chart.setRecalculateInfo();
			calculate(chart);
			assert.strictEqual(reference.numCache.getPtByIndex(5).val, 42, "The last value updates from the worksheet");
		});

		QUnit.test("Embedded worksheet restoration retains sparse positions", function (assert) {
			const chart = makeChart({type: "lineNormal", storage: "numRef", indexes: [0, 2, 5]}, false);
			chart.chart.plotArea.charts[0].series[0].val.numRef.setF("'Recovered'!$A$1:$A$6");
			const sheets = AscFormat.ExecuteNoHistory(function () {
				const workbook = new AscCommonExcel.Workbook(new AscCommonExcel.asc_CHandlersList(), AscTest.Editor, true);
				return chart.getWorksheetsFromCache(workbook, false, true);
			}, null, []);
			const worksheet = sheets.Recovered.ws;
			assert.strictEqual(worksheet.getRange2("A1").getValue(), "1");
			assert.strictEqual(worksheet.getRange2("A3").getValue(), "2");
			assert.strictEqual(worksheet.getRange2("A6").getValue(), "3");
			assert.strictEqual(worksheet.getRange2("A2").getValue(), "");
		});
	}

	QUnit.test("Sparse line3D uses the color of the logical point", function (assert) {
		const chart = makeChart({type: "line3D", storage: "numLit", indexes: [0, 2, 5], labels: false,
			colors: [{index: 2, rgb: [255, 0, 0]}, {index: 5, rgb: [0, 255, 0]}]}, false);
		chart.recalculate();
		const model = chart.chart.plotArea.charts[0];
		const renderer = chart.chartObj.charts[model.Id];
		const segment = renderer.paths.series[0][2];
		const colors = [];
		const drawLine = renderer._drawLine3D;
		renderer._drawLine3D = function (path, pen, brush) {
			if (AscFormat.isRealNumber(path) && segment.indexOf(path) !== -1) { colors.push(paint(brush).color); }
			return drawLine.apply(this, arguments);
		};
		calculate(chart);
		assert.ok(colors.length > 0, "The styled segment is drawn");
		colors.forEach(function (color) { assert.deepEqual(color, [255, 0, 0, 255], "idx=2 keeps its red brush"); });
	});

	QUnit.test("Short line3D series skip point lookup when no segment exists", function (assert) {
		const chart = makeChart({type: "line3D", storage: "numLit",
			series: [{indexes: [0, 1, 2]}, {indexes: [0, 1, 2, 3, 4, 5]}], length: 6}, false);
		chart.recalculate();
		const model = chart.chart.plotArea.charts[0];
		const renderer = chart.chartObj.charts[model.Id];
		const cache = model.series[0].val.getNumCache();
		const points = cache.pts;
		const reads = [];
		const drawLines3D = renderer._drawLines3D;
		renderer._drawLines3D = function () {
			cache.pts = new Proxy(points, {get: function (target, key) {
				if (typeof key === "string" && /^\d+$/.test(key)) { reads.push(Number(key)); }
				return target[key];
			}});
			try {
				return drawLines3D.apply(this, arguments);
			} finally {
				cache.pts = points;
			}
		};
		try {
			calculate(chart);
		} finally {
			renderer._drawLines3D = drawLines3D;
		}
		const paths = chart.chartObj.charts[model.Id].paths.series[0];
		assert.ok(reads.length > 0, "Existing segments read their point");
		assert.ok(reads.every(function (index) {return !!paths[index];}), "Empty segments perform no point reads");
	});

	const performanceSamples = window.chartPerformanceSamples = [];
	QUnit.test("Pie legend preserves point precedence, empty slots and explicit counts", function (assert) {
		const chart = makeChart({type: "pie", storage: "numLit", indexes: [0, 2, 5], labels: false}, false);
		chart.recalculate();
		const series = chart.chart.plotArea.charts[0].series[0];
		const cache = series.getNumLit();
		const categories = series.cat.getLit();
		const first = cache.pts[1];
		const second = first.createDuplicate();
		first.brush = AscFormat.CreateSolidFillRGB(255, 0, 0);
		second.brush = AscFormat.CreateSolidFillRGB(0, 255, 0);
		const firstCategory = categories.pts[2];
		const secondCategory = firstCategory.createDuplicate();
		firstCategory.setVal("First");
		secondCategory.setVal("Second");
		cache.pts = [first, second, cache.pts[2]];
		categories.pts = [firstCategory, secondCategory];
		chart.recalculateLegend();
		let entries = chart.chart.legend.calcEntryes;
		assert.deepEqual(entries.slice(0, 3).map(function (entry) { return entry.idx; }), [0, 1, 2],
			"Missing points retain their legend positions");
		assert.strictEqual(entries[2].calcMarkerUnion.marker.brush, first.brush, "First matching numeric point wins");
		assert.ok(entries[2].txBody.content.GetText().includes("First"), "First matching category wins");
		assert.strictEqual(entries[0].txBody.content.GetText().trim(), "", "An empty slot has an empty label");
		cache.pts = [first, cache.pts[2], second];
		categories.pts = [firstCategory, categories.pts[0].createDuplicate(), secondCategory];
		chart.recalculateLegend();
		entries = chart.chart.legend.calcEntryes;
		assert.strictEqual(entries[2].calcMarkerUnion.marker.brush, second.brush,
			"Direct numeric position wins after replacement");
		assert.ok(entries[2].txBody.content.GetText().includes("Second"), "Direct category position wins after replacement");
		const deleted = new AscFormat.CLegendEntry();
		deleted.setIdx(1);
		deleted.setDelete(true);
		chart.chart.legend.addLegendEntry(deleted);
		cache.setPtCount(3);
		chart.recalculateLegend();
		assert.deepEqual(chart.chart.legend.calcEntryes.map(function (entry) { return entry.idx; }), [0, 2],
			"Explicit count limits entries and deleted slots remain hidden");
		cache.setPtCount(0);
		chart.recalculateLegend();
		assert.strictEqual(chart.chart.legend.calcEntryes.length, 0, "Explicit zero count keeps the legend empty");
	});

	[128, 256, 512, 1024].forEach(function (count) {
		QUnit.test("Sparse pie legend reads point storage linearly: " + count, function (assert) {
			const indexes = Array.from({length: count / 2}, function (_, index) { return index * 2 + 1; });
			const chart = makeChart({type: "pie", storage: "numLit", indexes: indexes, labels: false}, false);
			chart.recalculate();
			const series = chart.chart.plotArea.charts[0].series[0];
			const caches = [series.getNumLit(), series.cat.getLit()];
			caches[1].pts = caches[1].pts.filter(function (point) { return point.idx % 2 === 1; });
			const points = caches.map(function (cache) { return cache.pts; });
			const reads = [0, 0];
			caches.forEach(function (cache, index) {
				cache.pts = new Proxy(points[index], {get: function (target, key) {
					if (typeof key === "string" && /^\d+$/.test(key)) { ++reads[index]; }
					return target[key];
				}});
			});
			try {
				chart.recalculateLegend();
			} finally {
				caches.forEach(function (cache, index) { cache.pts = points[index]; });
			}
			performanceSamples.push({type: "pie-legend-lookup", count: count, reads: reads});
			reads.forEach(function (value, index) {
				assert.ok(value > 0 && value < count * 8,
					"Cache " + index + " reads stay linear, including missing positions: " + value);
			});
		});

		QUnit.test("Spanning line reads long gaps linearly: " + count, function (assert) {
			const chart = makeChart({type: "lineNormal", storage: "numLit", indexes: [0, count - 1],
				blanks: AscFormat.DISP_BLANKS_AS_SPAN, smooth: false, labels: false, legend: false}, false);
			chart.recalculate();
			const model = chart.chart.plotArea.charts[0];
			const renderer = chart.chartObj.charts[model.Id];
			const original = renderer._calculateAllLines;
			let reads = 0;
			renderer._calculateAllLines = function (points) {
				return original.call(this, points.map(function (seriesPoints) {
					return new Proxy(seriesPoints, {get: function (target, key) {
						if (typeof key === "string" && /^\d+$/.test(key)) { ++reads; }
						return target[key];
					}});
				}));
			};
			try {
				renderer.recalculate();
				const result = calculate(chart);
				assert.strictEqual(result.paths.series[0].filter(Boolean).length, 1,
					"One segment connects the two endpoints across the gap");
			} finally {
				renderer._calculateAllLines = original;
			}
			performanceSamples.push({type: "line-span", count: count, reads: reads});
			assert.ok(reads > 0 && reads < count * 8, "Gap reads stay linear: " + reads);
		});
	});

	[128, 256, 512, 2048].forEach(function (count) {
		QUnit.test("Pie legend preserves palette colors without allocating a full palette: " + count, function (assert) {
			const chart = makeChart({type: "pie", storage: "numLit", indexes: [0, count - 1], labels: false}, false);
			calculate(chart);
			const style = AscFormat.CHART_STYLE_MANAGER.getStyleByIndex(chart.style);
			const baseFills = new Set(style.fill2);
			let copies = 0;
			const original = AscFormat.CUniFill.prototype.createDuplicate;
			AscFormat.CUniFill.prototype.createDuplicate = function () {
				if (baseFills.has(this)) {
					++copies;
				}
				return original.apply(this, arguments);
			};
			try {
				chart.recalculateLegend();
			} finally {
				AscFormat.CUniFill.prototype.createDuplicate = original;
			}
			const missing = chart.chart.legend.calcEntryes.find(function (entry) {
				return entry.idx > 0 && entry.idx < count - 1;
			});
			assert.ok(missing, "The legend displays a missing numeric point");
			const expected = AscFormat.getArrayFillsFromBase(style.fill2, count)[missing.idx];
			const parents = chart.getParentObjects();
			expected.calculate(parents.theme, parents.slide, parents.layout, parents.master,
				{R: 0, G: 0, B: 0, A: 255}, chart.clrMapOvr);
			assert.deepEqual(paint(missing.calcMarkerUnion.marker.brush), paint(expected), "The range controls the shade");
			assert.ok(copies > 0 && copies <= chart.chart.legend.calcEntryes.length,
				"Palette copies are limited to visible entries: " + copies);
		});

		QUnit.test("Sparse line3D reads point storage linearly: " + count, function (assert) {
			const indexes = Array.from({length: count}, function (_, index) {return index + 1;});
			const chart = makeChart({type: "line3D", storage: "numLit", indexes: indexes, length: count + 1,
				values: indexes, labels: false, legend: false}, false);
			chart.recalculate();
			const model = chart.chart.plotArea.charts[0];
			const cache = model.series[0].val.getNumCache();
			const points = cache.pts;
			const renderer = chart.chartObj.charts[model.Id];
			const drawLines3D = renderer._drawLines3D;
			let reads = 0;
			renderer._drawLines3D = function () {
				cache.pts = new Proxy(points, {get: function (target, key) {
					if (typeof key === "string" && /^\d+$/.test(key)) { ++reads; }
					return target[key];
				}});
				const start = performance.now();
				try {
					return drawLines3D.apply(this, arguments);
				} finally {
					cache.pts = points;
					performanceSamples.push({type: "line3D", count: count, reads: reads,
						milliseconds: performance.now() - start});
				}
			};
			calculate(chart);
			assert.ok(reads > 0, "Real point storage is read during drawing");
			assert.ok(reads < count * 8, "Point storage reads stay linear: " + reads + " for " + count);
		});
	});

	function sparsePositions(count) {
		const indexes = [];
		for (let index = 1; index < count; index += 2) { indexes.push(index); }
		return indexes;
	}

	function measurePointReads(chart, action) {
		const caches = chart.chart.plotArea.charts[0].series.map(function (series) {
			return series.val && series.val.getNumCache ? series.val.getNumCache() : null;
		}).filter(Boolean);
		const points = caches.map(function (cache) { return cache.pts; });
		let reads = 0;
		caches.forEach(function (cache, index) {
			cache.pts = new Proxy(points[index], {get: function (target, key) {
				if (typeof key === "string" && /^\d+$/.test(key)) { ++reads; }
				return target[key];
			}});
		});
		try {
			action();
		} finally {
			caches.forEach(function (cache, index) { cache.pts = points[index]; });
		}
		return reads;
	}

	QUnit.test("Sparse line standard error bars read point storage linearly", function (assert) {
		let previousReads = 0;
		[32, 64, 128].forEach(function (count) {
			const indexes = sparsePositions(count);
			const chart = makeChart({type: "lineNormal", storage: "numLit", indexes: indexes, length: count,
				values: indexes, errorBars: "stderr", labels: false, legend: false, smooth: false}, false);
			const reads = measurePointReads(chart, function () { calculate(chart); });
			const model = chart.chart.plotArea.charts[0];
			const bar = model.series[0].errBars[0];
			const paths = chart.chartObj.errBars.paths[model.Id][0][bar.Id];
			assert.strictEqual(paths.length, indexes.length, "A standard error bar is drawn at every stored point");
			performanceSamples.push({type: "line-standard-error", count: count, reads: reads});
			assert.ok(reads > 0 && reads < count * 40, "Point storage reads are bounded: " + reads + " for " + count);
			if (previousReads) {
				assert.ok(reads < previousReads * 3, "Point reads grow linearly: " + previousReads + " to " + reads);
			}
			previousReads = reads;
		});
	});

	QUnit.test("Sparse line fixed error bars read point storage linearly", function (assert) {
		[256, 512, 1024, 2048].forEach(function (count) {
			const indexes = sparsePositions(count);
			const chart = makeChart({type: "lineNormal", storage: "numLit", indexes: indexes, length: count,
				values: indexes, errorBars: true, labels: false, legend: false, smooth: false}, false);
			const reads = measurePointReads(chart, function () { calculate(chart); });
			const model = chart.chart.plotArea.charts[0];
			const bar = model.series[0].errBars[0];
			assert.strictEqual(chart.chartObj.errBars.paths[model.Id][0][bar.Id].length, indexes.length,
				"A fixed error bar is drawn at every stored point");
			performanceSamples.push({type: "line-fixed-error", count: count, reads: reads});
			assert.ok(reads > 0 && reads < count * 40, "Point storage reads are bounded: " + reads + " for " + count);
		});
	});

	QUnit.test("Sparse line percentage error bars read point storage linearly", function (assert) {
		[512, 1024, 2048].forEach(function (count) {
			const indexes = sparsePositions(count);
			const chart = makeChart({type: "lineNormal", storage: "numLit", indexes: indexes, length: count,
				values: indexes, errorBars: "percentage", labels: false, legend: false, smooth: false}, false);
			const reads = measurePointReads(chart, function () { calculate(chart); });
			const model = chart.chart.plotArea.charts[0];
			const drawer = chart.chartObj;
			const bar = model.series[0].errBars[0];
			const paths = drawer.errBars.paths[model.Id][0][bar.Id];
			assert.strictEqual(paths.length, indexes.length, "A percentage error bar is drawn at every stored point");
			const axis = drawer.getAxisByPos(model.axId, false);
			const path = chart.GetPath(paths[0]);
			[0.9, 1.1].forEach(function (value, index) {
				assert.ok(Math.abs(path.getCommandByIndex(index).Y - drawer.getYPosition(value, axis, true)) < 1e-6,
					"The first value has a ten percent error");
			});
			performanceSamples.push({type: "line-percentage-error", count: count, reads: reads});
			assert.ok(reads > 0 && reads < count * 40, "Point storage reads are bounded: " + reads + " for " + count);
		});
	});

	QUnit.test("Sparse line custom error bars index the series and both error ranges", function (assert) {
		[512, 1024, 2048].forEach(function (count) {
			const indexes = sparsePositions(count);
			const source = makeChart({type: "lineNormal", storage: "numLit", indexes: indexes, length: count,
				values: indexes, errorBars: true, labels: false, legend: false, smooth: false, roundTrip: false}, false);
			const bar = source.chart.plotArea.charts[0].series[0].errBars[0];
			bar.setErrValType(AscFormat.st_errvaltypeCUST);
			const plus = new AscFormat.CMinusPlus();
			const minus = new AscFormat.CMinusPlus();
			const minusRef = new AscFormat.CNumRef();
			const minusCache = createNumericCache(indexes, count);
			minusCache.pts.forEach(function (point, index) { point.setVal(index % 2 + 1); });
			minusRef.setNumCache(minusCache);
			minus.setNumRef(minusRef);
			const plusCache = createNumericCache(indexes, count);
			plusCache.pts.forEach(function (point, index) { point.setVal(index % 2 + 2); });
			plus.setNumLit(plusCache);
			bar.setPlus(plus);
			bar.setMinus(minus);
			const chart = roundTrip(source);
			chart.isFrameChart = true;
			const model = chart.chart.plotArea.charts[0];
			const restoredBar = model.series[0].errBars[0];
			const ranges = [restoredBar.plus.numLit, restoredBar.minus.numRef.numCache];
			const points = ranges.map(function (cache) { return cache.pts; });
			let errorReads = 0;
			ranges.forEach(function (cache, index) {
				cache.pts = new Proxy(points[index], {get: function (target, key) {
					if (typeof key === "string" && /^\d+$/.test(key)) { ++errorReads; }
					return target[key];
				}});
			});
			let seriesReads;
			try {
				seriesReads = measurePointReads(chart, function () { calculate(chart); });
			} finally {
				ranges.forEach(function (cache, index) { cache.pts = points[index]; });
			}
			const drawer = chart.chartObj;
			const paths = drawer.errBars.paths[model.Id][0][restoredBar.Id];
			assert.strictEqual(paths.length, indexes.length, "A custom error bar is drawn at every stored point");
			const axis = drawer.getAxisByPos(model.axId, false);
			[[0, 3], [1, 6]].forEach(function (endpoints, barIndex) {
				const path = chart.GetPath(paths[barIndex]);
				endpoints.forEach(function (value, index) {
					assert.ok(Math.abs(path.getCommandByIndex(index).Y - drawer.getYPosition(value, axis, true)) < 1e-6,
						"The error range determines endpoint " + index + " of bar " + barIndex);
				});
			});
			assert.ok(seriesReads > 0 && seriesReads < count * 40, "Series reads are bounded: " + seriesReads);
			assert.ok(errorReads > 0 && errorReads < count * 12, "Error range reads are bounded: " + errorReads);
			performanceSamples.push({type: "line-custom-error", count: count, seriesReads: seriesReads, errorReads: errorReads});
		});
	});

	QUnit.test("Sparse line point legend materializes only visible entries", function (assert) {
		const count = 8192;
		const source = makeChart({type: "lineNormal", storage: "numLit", indexes: [0, count - 1], length: 2,
			noCategories: true, labels: false, legend: false, roundTrip: false,
			colors: [{index: 0, rgb: [255, 0, 0]}]}, false);
		const legend = new AscFormat.CLegend();
		legend.setLegendPos(Asc.c_oAscChartLegendShowSettings.right);
		source.chart.setLegend(legend);
		const chart = roundTrip(source);
		chart.isFrameChart = true;
		calculate(chart);

		let bodies = 0;
		const createTextBody = AscFormat.CreateTextBodyFromString;
		AscFormat.CreateTextBodyFromString = function () {
			++bodies;
			return createTextBody.apply(this, arguments);
		};
		try {
			chart.recalculateLegend();
		} finally {
			AscFormat.CreateTextBodyFromString = createTextBody;
		}
		const entries = chart.chart.legend.calcEntryes;
		assert.ok(entries.length > 1, "The legend retains the visible gaps between real points");
		assert.strictEqual(entries[0].idx, 0, "The first point retains its position");
		assert.ok(entries[0].calcMarkerUnion.lineMarker, "The first point keeps its line marker");
		assert.strictEqual(entries[1].txBody.content.GetText().trim(), "", "The first gap retains its empty label");
		assert.ok(bodies <= entries.length + 2, "Only visible entries and the template need text: " + bodies);
		performanceSamples.push({type: "line-point-legend", count: count, textBodies: bodies, visible: entries.length});
	});

	QUnit.test("Sparse pie legend reads overrides linearly", function (assert) {
		const count = 512;
		const chart = makeChart({type: "pie", storage: "numLit", indexes: [0, count - 1], length: 2,
			noCategories: true, labels: false}, false);
		const legend = chart.chart.legend;
		legend.setLegendPos(Asc.c_oAscChartLegendShowSettings.right);
		calculate(chart);
		for (let index = 1; index < count; ++index) {
			const entry = new AscFormat.CLegendEntry();
			entry.setIdx(index);
			entry.setDelete(true);
			legend.addLegendEntry(entry);
		}
		const duplicate = new AscFormat.CLegendEntry();
		duplicate.setIdx(1);
		duplicate.setDelete(false);
		legend.addLegendEntry(duplicate);
		const overrides = legend.legendEntryes;
		let reads = 0;
		legend.legendEntryes = new Proxy(overrides, {get: function (target, key) {
			if (typeof key === "string" && /^\d+$/.test(key)) { ++reads; }
			return target[key];
		}});
		try {
			chart.recalculateLegend();
		} finally {
			legend.legendEntryes = overrides;
		}
		assert.deepEqual(legend.calcEntryes.map(function (entry) { return entry.idx; }), [0],
			"Deleted entries remain hidden and the first override wins");
		assert.ok(reads > 0 && reads <= overrides.length * 4, "Override reads are bounded: " + reads);
	});

	QUnit.test("Pie legend measures a long category outside the visible entries", function (assert) {
		function measure(lastLabel) {
			const chart = makeChart({type: "pie", storage: "numLit", indexes: [0, 31], length: 32, labels: false}, false);
			const legend = chart.chart.legend;
			legend.setLegendPos(Asc.c_oAscChartLegendShowSettings.right);
			const series = chart.chart.plotArea.charts[0].series[0];
			const cache = series.cat.getLit();
			cache.pts.forEach(function (point) { point.setVal(point.idx === 31 ? lastLabel : "X"); });
			calculate(chart);
			assert.ok(legend.calcEntryes.length > 0 && legend.calcEntryes.every(function (entry) {
				return entry.idx < 31;
			}), "The late category is outside the visible legend");
			return legend.extX;
		}

		const short = measure("X");
		const wide = measure("Longer category");
		assert.ok(wide > short + 1, "The width reflects the late category: " + short + " to " + wide);
	});

	["blank", "named"].forEach(function (categoryType) {
		QUnit.test("Sparse pie legend materializes only visible entries with " + categoryType + " categories", function (assert) {
			const count = 16384;
			const source = makeChart({type: "pie", storage: "numLit", indexes: [0, count - 1], length: 2,
				noCategories: true, labels: false, roundTrip: false}, false);
			const categories = new AscFormat.CCat();
			const cache = new AscFormat.CStrCache();
			for (let index = 0; index < count; ++index) {
				const point = new AscFormat.CStringPoint();
				point.setIdx(index);
				point.setVal(categoryType === "blank" ? "" : "Category " + index);
				cache.addPt(point);
			}
			cache.setPtCount(count);
			categories.setStrLit(cache);
			source.chart.plotArea.charts[0].series[0].setCat(categories);
			const chart = roundTrip(source);
			chart.isFrameChart = true;
			assert.strictEqual(chart.chart.plotArea.charts[0].series[0].cat.getLit().pts.length, count,
				"The binary round trip preserves the category cache");

			let textBodies = 0;
			let markers = 0;
			const createTextBody = AscFormat.CreateTextBodyFromString;
			const createMarker = AscFormat.CreateMarkerGeometryByType;
			AscFormat.CreateTextBodyFromString = function () {
				++textBodies;
				return createTextBody.apply(this, arguments);
			};
			AscFormat.CreateMarkerGeometryByType = function () {
				++markers;
				return createMarker.apply(this, arguments);
			};
			try {
				calculate(chart);
			} finally {
				AscFormat.CreateTextBodyFromString = createTextBody;
				AscFormat.CreateMarkerGeometryByType = createMarker;
			}
			const entries = chart.chart.legend.calcEntryes;
			assert.ok(entries.length > 1, "The legend retains the visible slots");
			assert.strictEqual(entries[1].txBody.content.GetText().trim(), categoryType === "blank" ? "" : "Category 1",
				"The visible slot retains its label");
			assert.ok(textBodies <= entries.length + 3, "Only visible entries and the measuring template need text: " + textBodies);
			assert.ok(markers <= entries.length + 2, "Only visible entries need markers: " + markers);
			performanceSamples.push({type: "pie-legend-categories", categoryType: categoryType,
				count: count, textBodies: textBodies, markers: markers, visible: entries.length});
		});
	});

	QUnit.test("Sparse pie legend materializes only visible empty entries", function (assert) {
		const count = 16384;
		const chart = makeChart({type: "pie", storage: "numLit", indexes: [0, count - 1], length: 2,
			noCategories: true, labels: false}, false);
		const original = AscFormat.CreateTextBodyFromString;
		let created = 0;
		AscFormat.CreateTextBodyFromString = function () {
			++created;
			return original.apply(this, arguments);
		};
		try {
			calculate(chart);
		} finally {
			AscFormat.CreateTextBodyFromString = original;
		}
		const entries = chart.chart.legend.calcEntryes;
		assert.ok(entries.length > 1, "The compact legend still includes visible empty slots");
		assert.deepEqual(entries.map(function (entry) { return entry.idx; }),
			Array.from({length: entries.length}, function (_, index) { return index; }), "Visible positions stay in order");
		assert.strictEqual(entries[1].txBody.content.GetText().trim(), "", "The visible gap has a blank label");
		assert.ok(created <= entries.length + 3, "Only visible entries, the two real points and a template need text: " + created);
		performanceSamples.push({type: "pie-legend-text", count: count, created: created, visible: entries.length});
	});

	QUnit.test("Sparse pie legend measures an individually formatted empty entry", function (assert) {
		function renderLegend(withCategory) {
			const chart = makeChart({type: "pie", storage: "numLit", indexes: [0, 31], length: 2,
				noCategories: true, labels: false}, false);
			const legend = chart.chart.legend;
			const styledEntry = new AscFormat.CLegendEntry();
			styledEntry.setIdx(7);
			const text = AscFormat.CreateTextBodyFromString("", chart.getDrawingDocument(), styledEntry);
			const textProperties = new AscCommonWord.CTextPr();
			textProperties.FontSize = 36;
			text.getFirstParaParaPr().DefaultRunPr = textProperties;
			styledEntry.setTxPr(text);
			legend.addLegendEntry(styledEntry);
			if (withCategory) {
				const categories = new AscFormat.CCat();
				const cache = new AscFormat.CStrCache();
				const point = new AscFormat.CStringPoint();
				point.setIdx(7);
				point.setVal("");
				cache.addPt(point);
				cache.setPtCount(32);
				categories.setStrLit(cache);
				chart.chart.plotArea.charts[0].series[0].setCat(categories);
			}
			return calculate(chart).legend;
		}

		assert.deepEqual(renderLegend(false), renderLegend(true),
			"A styled gap reserves the same space as an explicitly blank category with that style");
	});

	[["lineNormal", "line", {smooth: false}], ["pie", "pie", {}]].forEach(function (target) {
		QUnit.test("Sparse " + target[1] + " geometry reads point storage linearly", function (assert) {
			let previousCount = 0;
			let previousReads = 0;
			[256, 512, 1024, 2048].forEach(function (count) {
				const indexes = sparsePositions(count);
				const options = Object.assign({type: target[0], storage: "numLit", indexes: indexes, length: count,
					values: indexes.map(function (index) { return index + 1; }), labels: false, legend: false}, target[2]);
				const chart = makeChart(options, false);
				const reads = measurePointReads(chart, function () { calculate(chart); });
				performanceSamples.push({type: target[1] + "-geometry", count: count, reads: reads});
				assert.ok(reads > 0, "Point storage is read while building " + target[1] + " geometry: " + count);
				assert.ok(reads < count * 32,
					target[1] + " geometry reads stay bounded by the range: " + reads + " for " + count);
				if (previousCount) {
					assert.ok(reads < previousReads * 3,
						target[1] + " geometry reads grow linearly: " + previousReads + " at " + previousCount +
						", " + reads + " at " + count);
				}
				previousCount = count;
				previousReads = reads;
			});
		});
	});

	QUnit.test("Sparse line3D preserves duplicate point precedence and refreshes changed points", function (assert) {
		const chart = makeChart({type: "line3D", storage: "numLit", indexes: [0, 2, 5], labels: false}, false);
		calculate(chart);
		const model = chart.chart.plotArea.charts[0];
		const cache = model.series[0].val.getNumCache();
		const renderer = chart.chartObj.charts[model.Id];
		const originalPoints = cache.pts;
		const first = new AscFormat.CNumericPoint();
		first.setIdx(2);
		first.brush = AscFormat.CreateSolidFillRGB(255, 0, 0);
		const second = new AscFormat.CNumericPoint();
		second.setIdx(2);
		second.brush = AscFormat.CreateSolidFillRGB(0, 255, 0);
		const segment = renderer.paths.series[0][2];
		const brushes = [];
		const originalDraw = renderer._drawLine3D;
		renderer._drawLine3D = function (path, pen, brush) {
			if (AscFormat.isRealNumber(path) && segment.indexOf(path) !== -1) { brushes.push(brush); }
			return originalDraw.apply(this, arguments);
		};
		try {
			cache.pts = [first, second, originalPoints[2]];
			renderer._drawLines3D();
			assert.ok(brushes.length > 0, "The sparse segment is drawn");
			assert.ok(brushes.every(function (brush) {return brush === first.brush;}), "First duplicate wins a scan");
			brushes.length = 0;
			cache.pts = [first, originalPoints[2], second];
			renderer._drawLines3D();
			assert.ok(brushes.length > 0, "The changed segment is drawn");
			assert.ok(brushes.every(function (brush) {return brush === second.brush;}), "Direct position wins after mutation");
			brushes.length = 0;
			cache.pts = [second, first, originalPoints[2]];
			renderer._drawLines3D();
			assert.ok(brushes.length > 0, "The reordered sparse segment is drawn");
			assert.ok(brushes.every(function (brush) {return brush === second.brush;}), "The sparse index is rebuilt");
		} finally {
			cache.pts = originalPoints;
			renderer._drawLine3D = originalDraw;
		}
	});

})();
