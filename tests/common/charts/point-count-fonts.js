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
	const root = new URL("../../../", document.currentScript.src);

	function loadScript(name) {
		return new Promise(function (resolve, reject) {
			const script = document.createElement("script");
			script.src = new URL(name, root).href;
			script.onload = resolve;
			script.onerror = reject;
			document.head.appendChild(script);
		});
	}

	window.initializeChartFonts = async function () {
		// Restore the real engine after the shared document test harness installs its measurer.
		await loadScript("common/Drawings/Externals.js");
		await loadScript("common/libfont/loader.js");
		await loadScript("common/libfont/manager.js");
		await loadScript("common/libfont/engine.js");
		const ready = new Promise(function (resolve, reject) {
			const timer = setTimeout(function () { reject(new Error("Font engine initialization timed out")); }, 15000);
			AscFonts.onSuccess = function () { clearTimeout(timer); resolve(); };
		});
		await loadScript("common/libfont/engine/fonts.js");
		await ready;
		const fontPath = new URL(new URLSearchParams(location.search).get("font")
			|| "tests/common/charts/fonts/Abel-Regular.ttf", root);
		const response = await fetch(fontPath.href);
		if (!response.ok) { throw new Error("Chart test font request failed: " + response.status); }
		const file = new AscFonts.CFontFileLoader(fontPath.pathname.split("/").pop());
		file.LoadFontFromData(new Uint8Array(await response.arrayBuffer()));
		if (!file.CheckLoaded()) { throw new Error("Chart test font did not load"); }
		const info = new AscFonts.CFontInfo("PointCountTest", 0, 0, 0, -1, 0, -1, 0, -1, 0);
		AscFonts.g_font_infos = [info];
		AscFonts.g_map_font_index.PointCountTest = 0;
		AscCommon.g_font_loader.fontFiles = [file];
		window.g_fontApplication = AscFonts.g_fontApplication;
		g_fontApplication.LoadFont = g_fontApplication.LoadFontWithoutEmbed;
		g_fontApplication.GetFontFileWeb = function () { return {m_wsFontName: "PointCountTest"}; };
		await loadScript("common/libfont/textmeasurer.js");
		window.g_oTextMeasurer = AscCommon.g_oTextMeasurer;
		const prototype = AscFonts.CTextShaper.prototype;
		await loadScript("common/libfont/textshaper.js");
		Object.getOwnPropertyNames(AscFonts.CTextShaper.prototype).forEach(function (key) {
			if (key !== "constructor") { prototype[key] = AscFonts.CTextShaper.prototype[key]; }
		});
		window.lcid_unknown = 0;
		["fontslot_ASCII", "fontslot_EastAsia", "fontslot_CS", "fontslot_HAnsi"].forEach(function (key) {
			window[key] = AscWord[key];
		});
		window.g_dKoef_pt_to_mm = AscCommon.g_dKoef_pt_to_mm;
		window.g_dKoef_mm_to_pix = AscCommon.g_dKoef_mm_to_pix;
		window.g_dKoef_pix_to_mm = AscCommon.g_dKoef_pix_to_mm;
		AscCommon.g_oTextMeasurer.SetFontInternal("PointCountTest", 10, 0);
		if (!AscCommon.g_oTextMeasurer.GetCurrentFont()) { throw new Error("Chart font has no metrics"); }
		AscFormat.CHART_STYLE_MANAGER.init();
		AscTest.Editor.ImageLoader = AscCommon.g_image_loader;
	};
})();
