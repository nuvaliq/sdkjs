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

QUnit.module("Numeric chart point count");

function createNumericCache(indexes, count) {
	const cache = new AscFormat.CNumLit();
	indexes.forEach(function (index, position) {
		const point = new AscFormat.CNumericPoint();
		point.setIdx(index);
		point.setVal(position + 1);
		cache.addPt(point);
	});
	if (count !== undefined) {
		cache.setPtCount(count);
	}
	return cache;
}

QUnit.test("Missing count includes the highest numeric index", function (assert) {
	[
		{indexes: [], expected: 0},
		{indexes: [0, 1, 2], expected: 3},
		{indexes: [0, 2, 5], expected: 6},
		{indexes: [2, 5], expected: 6},
		{indexes: [5, 0, 2], expected: 6}
	].forEach(function (test) {
		const cache = createNumericCache(test.indexes);
		assert.strictEqual(cache.getPtCount(), test.expected, JSON.stringify(test.indexes));
		assert.strictEqual(cache.ptCount, null, "Reading does not materialize a count");
		cache.ptCount = undefined;
		assert.strictEqual(cache.getPtCount(), test.expected, "Undefined count uses the same range");
	});
});

QUnit.test("Explicit counts retain priority over the point array", function (assert) {
	[0, 3, 6, 8, -1].forEach(function (count) {
		const cache = createNumericCache([0, 2, 5], count);
		assert.strictEqual(cache.getPtCount(), count, "Explicit count " + count);
	});
	["6", NaN, Infinity].forEach(function (count) {
		assert.strictEqual(createNumericCache([0, 2, 5], count).getPtCount(), 3, "Legacy fallback");
	});
});

QUnit.test("Missing count follows added and removed points without changing the cache", function (assert) {
	const cache = createNumericCache([0, 2]);
	const point = new AscFormat.CNumericPoint();
	point.setIdx(5);
	point.setVal(3);
	cache.addPt(point);
	assert.strictEqual(cache.getPtCount(), 6, "Added last point extends the range");
	const before = cache.pts.slice();
	const historyIndex = AscCommon.History.Index;
	const historyLength = AscCommon.History.Points.length;
	assert.strictEqual(cache.getPtCount(), 6);
	assert.deepEqual(cache.pts, before, "Reading retains point order and identity");
	assert.strictEqual(AscCommon.History.Index, historyIndex, "History index is unchanged");
	assert.strictEqual(AscCommon.History.Points.length, historyLength, "No new history point");
	cache.removeDPt(2);
	assert.strictEqual(cache.getPtCount(), 3, "Removing the last point shrinks the range");
	assert.strictEqual(cache.ptCount, null, "The stored count is still absent");
});

QUnit.test("Missing count stays within the worksheet row limit", function (assert) {
	assert.strictEqual(createNumericCache([2000000]).getPtCount(), 1048576, "Oversized index is bounded");
});

QUnit.test("Error bar range follows the bar direction", function (assert) {
	const xCache = createNumericCache([0, 2, 5]);
	const yCache = createNumericCache([0, 2]);
	const seria = {
		xVal: {getNumCache: function () { return xCache; }},
		yVal: {getNumCache: function () { return yCache; }}
	};
	const drawer = {getNumCache: AscFormat.CChartsDrawer.prototype.getNumCache};
	const getSeriesPointRange = AscFormat.CChartsDrawer.prototype.getSeriesPointRange;
	assert.strictEqual(getSeriesPointRange.call(drawer, seria, true), 6, "X bars count x values");
	assert.strictEqual(getSeriesPointRange.call(drawer, seria, false), 3, "Y bars count y values");
	seria.val = {getNumCache: function () { return xCache; }};
	assert.strictEqual(getSeriesPointRange.call(drawer, seria, false), 6, "Stored values win in both directions");
});
