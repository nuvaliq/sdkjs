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
QUnit.config.autostart = false;
$(function () {
	"use strict";

	const logicDocument = AscTest.CreateLogicDocument();

	function createImage(horizontalRule) {
		const image = logicDocument.DrawingObjects.createImage(AscCommon.g_sWordPlaceholderImage, 0, 0, 20, 10);
		const drawing = new AscCommonWord.ParaDrawing(20, 10, null, logicDocument.DrawingDocument, logicDocument, null);
		drawing.Set_GraphicObject(image);
		image.setParent(drawing);
		if (horizontalRule) {
			image.spPr.geometry.setHR(new AscFormat.CHorizontalRule());
		}
		image.recalculate();
		image.extX = 20;
		image.extY = 10;
		image.invertTransform = new AscCommon.CMatrix();
		image.recalcInfo.recalculateTransform = false;
		return image;
	}

	QUnit.module("Image horizontal-rule hit testing");

	QUnit.test("Inline horizontal-rule image is hit inside its rectangle", function (assert) {
		const image = createImage(true);
		assert.strictEqual(image.isHorizontalRule(), true);
		assert.strictEqual(image.hit(10, 5), true, "The HR branch accepts an internal point");
		assert.strictEqual(image.hit(30, 5), false, "The HR branch rejects an external point");
	});

	QUnit.test("Rectangle hit excludes sides, corners and external points", function (assert) {
		const image = createImage(true);
		const points = [[0, 5], [20, 5], [10, 0], [10, 10], [0, 0], [20, 0],
			[0, 10], [20, 10], [-1, 5], [21, 5], [10, -1], [10, 11]];
		assert.strictEqual(image.hitInRect(10, 5), true, "Internal point");
		points.forEach(function (point) {
			assert.strictEqual(image.hitInRect(point[0], point[1]), false, point.join(", "));
		});
	});

	QUnit.test("Rectangle hit uses the inverse transformation", function (assert) {
		const image = createImage(true);
		const transform = new AscCommon.CMatrix();
		transform.sx = 2;
		transform.sy = 3;
		transform.tx = 30;
		transform.ty = 40;
		image.invertTransform = AscCommon.global_MatrixTransformer.Invert(transform);
		assert.strictEqual(image.hit(50, 55), true, "Local center 10,5 becomes 50,55");
		assert.strictEqual(image.hit(28, 55), false, "Local -1,5 is outside");
	});

	QUnit.test("Missing inverse transformation cannot be hit", function (assert) {
		const image = createImage(true);
		image.invertTransform = null;
		assert.strictEqual(image.hit(10, 5), false);
	});

	QUnit.test("Zero width or height cannot be hit", function (assert) {
		const image = createImage(true);
		image.extX = 0;
		assert.strictEqual(image.hit(0, 5), false, "Zero width");
		image.extX = 20;
		image.extY = 0;
		assert.strictEqual(image.hit(10, 0), false, "Zero height");
	});

	QUnit.test("Ordinary and floating images keep their existing hit branch", function (assert) {
		const normal = createImage(false);
		assert.strictEqual(normal.isHorizontalRule(), false);
		assert.strictEqual(normal.hit(10, 5), true);
		assert.strictEqual(normal.hit(100, 100), false);
		const floating = createImage(true);
		floating.parent.Set_DrawingType(2);
		assert.strictEqual(floating.isHorizontalRule(), false);
		assert.strictEqual(floating.hit(10, 5), true);
		assert.strictEqual(floating.hit(100, 100), false);
	});

	QUnit.test("Grouped images do not enter the horizontal-rule branch", function (assert) {
		const image = createImage(true);
		image.setGroup(new AscFormat.CGroupShape());
		assert.strictEqual(image.isHorizontalRule(), false);
		assert.strictEqual(image.hit(10, 5), true);
		assert.strictEqual(image.hit(100, 100), false);
	});

	[["OLE", AscFormat.COleObject]].forEach(function (entry) {
		QUnit.test(entry[0] + " image without HR keeps its existing hit behavior", function (assert) {
			const image = new entry[1]();
			const drawing = new AscCommonWord.ParaDrawing(20, 10, null, logicDocument.DrawingDocument, logicDocument, null);
			drawing.Set_GraphicObject(image);
			image.setParent(drawing);
			image.setBDeleted(false);
			AscFormat.fillImage(image, AscCommon.g_sWordPlaceholderImage, 0, 0, 20, 10);
			image.recalculate();
			assert.strictEqual(image.isHorizontalRule(), false);
			image.invertTransform = new AscCommon.CMatrix();
			image.recalcInfo.recalculateTransform = false;
			assert.strictEqual(image.hit(10, 5), true);
			assert.strictEqual(image.hit(100, 100), false);
		});
	});

	["picture-hr", "picture-normal", "rect-hr", "dml-picture"].forEach(function (name) {
		QUnit.test("Imported " + name + " responds to the real drawing controller", async function (assert) {
			const response = await fetch("fixtures/" + name + ".bin");
			assert.strictEqual(response.ok, true, "Fixture is available");
			const data = await response.text();
			AscTest.ClearDocument();
			const wasLoading = AscCommon.g_oIdCounter.m_bLoad;
			try {
				AscCommon.g_oIdCounter.Set_Load(true);
				assert.strictEqual(new AscCommonWord.BinaryFileReader(logicDocument, {}).Read(data), true);
			} finally {
				AscCommon.g_oIdCounter.Set_Load(wasLoading);
			}
			logicDocument.Recalculate();
			const drawings = logicDocument.GetAllDrawingObjects();
			assert.strictEqual(drawings.length, 1);
			const image = drawings[0].GraphicObj;
			assert.strictEqual(image instanceof AscFormat.CImageShape, name !== "rect-hr");
			assert.strictEqual(image.isHorizontalRule(), name === "picture-hr" || name === "rect-hr");
			assert.strictEqual(image.parent.Is_Inline(), true);
			const transform = image.getTransformMatrix();
			const x = transform.TransformPointX(image.extX / 2, image.extY / 2);
			const y = transform.TransformPointY(image.extX / 2, image.extY / 2);
			const page = image.selectStartPage;
			const controller = logicDocument.DrawingObjects;
			controller.resetSelection();
			controller.changeCurrentState(new AscFormat.NullState(controller));
			const selected = controller.selectedObjects.slice();
			const event = AscCommon.global_mouseEvent;
			const ctrl = event.CtrlKey;
			const shift = event.ShiftKey;
			try {
				event.CtrlKey = false;
				event.ShiftKey = false;
				assert.strictEqual(controller.isPointInDrawingObjects(x, y, page), 0, "Inline drawing array");
				assert.strictEqual(controller.handleEventMode, AscFormat.HANDLE_EVENT_MODE_HANDLE);
				assert.strictEqual(image.hit(x, y), true, "The imported drawing is hit at its center");
				assert.deepEqual(controller.selectedObjects, selected, "Hover does not select the object");
				assert.notOk(image.selected, "Image selection remains clear");
			} finally {
				event.CtrlKey = ctrl;
				event.ShiftKey = shift;
				controller.handleEventMode = AscFormat.HANDLE_EVENT_MODE_HANDLE;
			}
		});
	});

	QUnit.start();
});
