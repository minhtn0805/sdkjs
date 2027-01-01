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

(function(window)
{
	const EPS = 0.001;

	/**
	 * Working copy of the text properties of the current selection. It is used by the "Font" dialog.
	 * Nothing in the document changes until FontEditor.Apply is called, and only the changed properties are applied.
	 * @param {AscWord.CDocument} logicDocument
	 * @param {AscWord.CTextPr} textPr properties of the selection, undefined means different values
	 * @constructor
	 */
	function FontEditor(logicDocument, textPr)
	{
		this.LogicDocument = logicDocument;
		this.TextPr        = textPr.Copy();
		this.Changes       = new AscWord.CTextPr();
		this.PreviewCanvas = null;

		if (!this.TextPr.Underline)
			this.TextPr.UnderlineType = undefined;
	}
	FontEditor.prototype.private_Get = function(key)
	{
		return undefined !== this.Changes[key] ? this.Changes[key] : this.TextPr[key];
	};
	FontEditor.prototype.private_Set = function(key, value)
	{
		let current = this.TextPr[key];
		let isEqual = typeof(value) === "number" && typeof(current) === "number" ? Math.abs(value - current) < EPS : value === current;
		this.Changes[key] = isEqual ? undefined : value;
	};
	/**
	 * Only one property of the pair can be turned on
	 */
	FontEditor.prototype.private_SetPair = function(key, oppositeKey, value)
	{
		this.private_Set(key, value);
		if (value)
			this.private_Set(oppositeKey, false);
	};
	//------------------------------------------------------------------------------------------------------------------
	// Properties. Getters return undefined if the selection has different values
	//------------------------------------------------------------------------------------------------------------------
	FontEditor.prototype.GetFontFamily = function()
	{
		let fontFamily = this.private_Get("FontFamily");
		return fontFamily ? fontFamily.Name : undefined;
	};
	FontEditor.prototype.SetFontFamily = function(name)
	{
		let current = this.TextPr.FontFamily;
		this.Changes.FontFamily = current && name === current.Name ? undefined : {Name : name, Index : -1};
	};
	FontEditor.prototype.GetBold = function()
	{
		return this.private_Get("Bold");
	};
	FontEditor.prototype.SetBold = function(isBold)
	{
		this.private_Set("Bold", isBold);
	};
	FontEditor.prototype.GetItalic = function()
	{
		return this.private_Get("Italic");
	};
	FontEditor.prototype.SetItalic = function(isItalic)
	{
		this.private_Set("Italic", isItalic);
	};
	FontEditor.prototype.GetFontSize = function()
	{
		return this.private_Get("FontSize");
	};
	FontEditor.prototype.SetFontSize = function(size)
	{
		this.private_Set("FontSize", size);
	};
	/**
	 * @returns {Asc.UnderlineType | undefined}
	 */
	FontEditor.prototype.GetUnderline = function()
	{
		let textPr = undefined !== this.Changes.Underline ? this.Changes : this.TextPr;
		if (undefined === textPr.Underline || null === textPr.UnderlineType)
			return undefined;

		if (!textPr.Underline)
			return Asc.UnderlineType.None;

		return undefined === textPr.UnderlineType ? Asc.UnderlineType.Single : textPr.UnderlineType;
	};
	/**
	 * @param {Asc.UnderlineType} type
	 */
	FontEditor.prototype.SetUnderline = function(type)
	{
		this.Changes.Underline     = undefined;
		this.Changes.UnderlineType = undefined;
		if (type !== this.GetUnderline())
			this.Changes.SetUnderlineFromType(type);
	};
	/**
	 * @returns {Asc.asc_CColor | undefined}
	 */
	FontEditor.prototype.GetColor = function()
	{
		if (this.Changes.Color || this.Changes.Unifill)
			return this.Changes.GetAscColor();

		// Color of the text effects has a priority
		let textFill = this.TextPr.TextFill;
		if (textFill)
		{
			let isSolid = textFill.fill && Asc.c_oAscFill.FILL_TYPE_SOLID === textFill.fill.type && textFill.fill.color;
			return isSolid ? AscCommon.CreateAscColor(textFill.fill.color) : undefined;
		}

		return this.TextPr.GetAscColor();
	};
	/**
	 * @param {Asc.asc_CColor} color
	 */
	FontEditor.prototype.SetColor = function(color)
	{
		this.Changes.SetAscColor(color);
		if (!color.Auto && Asc.c_oAscColor.COLOR_TYPE_SRGB === color.asc_getType())
		{
			this.Changes.Color   = new AscWord.CDocumentColor(color.asc_getR(), color.asc_getG(), color.asc_getB(), false);
			this.Changes.Unifill = undefined;
		}
	};
	FontEditor.prototype.GetStrikeout = function()
	{
		return this.private_Get("Strikeout");
	};
	FontEditor.prototype.SetStrikeout = function(isStrikeout)
	{
		this.private_SetPair("Strikeout", "DStrikeout", isStrikeout);
	};
	FontEditor.prototype.GetDStrikeout = function()
	{
		return this.private_Get("DStrikeout");
	};
	FontEditor.prototype.SetDStrikeout = function(isDStrikeout)
	{
		this.private_SetPair("DStrikeout", "Strikeout", isDStrikeout);
	};
	FontEditor.prototype.GetSmallCaps = function()
	{
		return this.private_Get("SmallCaps");
	};
	FontEditor.prototype.SetSmallCaps = function(isSmallCaps)
	{
		this.private_SetPair("SmallCaps", "Caps", isSmallCaps);
	};
	FontEditor.prototype.GetAllCaps = function()
	{
		return this.private_Get("Caps");
	};
	FontEditor.prototype.SetAllCaps = function(isAllCaps)
	{
		this.private_SetPair("Caps", "SmallCaps", isAllCaps);
	};
	FontEditor.prototype.private_GetVertAlign = function(type)
	{
		let vertAlign = this.private_Get("VertAlign");
		return undefined === vertAlign ? undefined : type === vertAlign;
	};
	FontEditor.prototype.GetSuperscript = function()
	{
		return this.private_GetVertAlign(AscCommon.vertalign_SuperScript);
	};
	FontEditor.prototype.SetSuperscript = function(isSuperscript)
	{
		this.private_Set("VertAlign", isSuperscript ? AscCommon.vertalign_SuperScript : AscCommon.vertalign_Baseline);
	};
	FontEditor.prototype.GetSubscript = function()
	{
		return this.private_GetVertAlign(AscCommon.vertalign_SubScript);
	};
	FontEditor.prototype.SetSubscript = function(isSubscript)
	{
		this.private_Set("VertAlign", isSubscript ? AscCommon.vertalign_SubScript : AscCommon.vertalign_Baseline);
	};
	FontEditor.prototype.GetSpacing = function()
	{
		return this.private_Get("Spacing");
	};
	FontEditor.prototype.SetSpacing = function(spacing)
	{
		this.private_Set("Spacing", spacing);
	};
	FontEditor.prototype.GetPosition = function()
	{
		return this.private_Get("Position");
	};
	FontEditor.prototype.SetPosition = function(position)
	{
		this.private_Set("Position", position);
	};
	//------------------------------------------------------------------------------------------------------------------
	// Apply
	//------------------------------------------------------------------------------------------------------------------
	FontEditor.prototype.IsChanged = function()
	{
		return !this.Changes.IsEmpty() || undefined !== this.Changes.FontFamily;
	};
	/**
	 * Apply all changed properties to the current selection as a single action. The new font has to be loaded already.
	 * @returns {boolean}
	 */
	FontEditor.prototype.Apply = function()
	{
		let logicDocument = this.LogicDocument;
		if (!this.IsChanged() || logicDocument.IsSelectionLocked(AscCommon.changestype_Paragraph_TextProperties))
			return false;

		logicDocument.StartAction(AscDFH.historydescription_Document_SetParagraphPr);
		logicDocument.AddToParagraph(new AscWord.ParaTextPr(this.Changes));
		logicDocument.Recalculate();
		logicDocument.UpdateInterface();
		logicDocument.FinalizeAction();
		return true;
	};
	//------------------------------------------------------------------------------------------------------------------
	// Preview
	//------------------------------------------------------------------------------------------------------------------
	/**
	 * @param {string} divId
	 * @param {string} text
	 */
	FontEditor.prototype.DrawPreview = function(divId, text)
	{
		let parent = document.getElementById(divId);
		if (!parent)
			return;

		let canvas = this.PreviewCanvas;
		if (!canvas || canvas.parentNode !== parent)
		{
			canvas = document.createElement("canvas");
			parent.appendChild(canvas);
			this.PreviewCanvas = canvas;
		}
		canvas.style.width  = parent.clientWidth + "px";
		canvas.style.height = parent.clientHeight + "px";
		AscCommon.calculateCanvasSize(canvas);

		let logicDocument = this.LogicDocument;
		let api           = logicDocument.GetApi();
		let showParaMarks = api.ShowParaMarks;
		api.ShowParaMarks = false;

		let _t = this;
		AscCommon.executeNoRevisions(function()
		{
			AscCommon.ExecuteNoHistory(function()
			{
				_t.private_DrawPreview(canvas, text);
			}, logicDocument);
		}, logicDocument);

		api.ShowParaMarks = showParaMarks;
	};
	FontEditor.prototype.private_GetPreviewPr = function()
	{
		let textPr = new AscWord.CTextPr();
		textPr.InitDefault();
		textPr.Merge(this.TextPr);
		textPr.Merge(this.Changes);

		let color = this.GetColor();
		if (color)
		{
			textPr.Color    = new AscWord.CDocumentColor(color.asc_getR(), color.asc_getG(), color.asc_getB(), !!color.Auto);
			textPr.Unifill  = undefined;
			textPr.TextFill = undefined;
		}

		let fontName = this.GetFontFamily();
		if (fontName)
			textPr.RFonts.SetAll(fontName);

		textPr.RStyle        = undefined;
		textPr.Underline     = !!this.private_Get("Underline");
		textPr.UnderlineType = this.GetUnderline();
		return textPr;
	};
	FontEditor.prototype.private_DrawPreview = function(canvas, text)
	{
		let logicDocument = this.LogicDocument;

		let koef     = AscCommon.g_dKoef_pix_to_mm / AscCommon.AscBrowser.retinaPixelRatio;
		let widthMM  = canvas.width * koef;
		let heightMM = canvas.height * koef;
		let margin   = 3;

		let ctx = canvas.getContext("2d");
		ctx.setTransform(1, 0, 0, 1, 0, 0);
		ctx.fillStyle = "#FFFFFF";
		ctx.fillRect(0, 0, canvas.width, canvas.height);

		let hdr     = new CHeaderFooter(logicDocument.HdrFtr, logicDocument, logicDocument.GetDrawingDocument(), AscCommon.hdrftr_Header);
		let content = hdr.Content;
		let par     = content.GetElement(0);
		let run     = new AscWord.ParaRun(par, false);
		let paraPr  = new AscWord.CParaPr();
		paraPr.InitDefault();
		run.AddText(text);
		par.Add_ToContent(0, run);
		par.Set_Pr(paraPr);
		run.Set_Pr(this.private_GetPreviewPr());

		// one line, because the text which doesn't fit is cut
		content.Reset(0, 0, 10000, 10000);
		content.Recalculate_Page(0, true);

		let textW  = par.Lines[0].Ranges[0].W;
		let bounds = par.Get_PageBounds(0);
		let shiftX = Math.max(margin, (widthMM - textW) / 2);
		let shiftY = (heightMM - (bounds.Bottom - bounds.Top)) / 2;
		content.Shift(0, shiftX, shiftY);

		// the base line helps to see the position of the text
		let lineW = shiftX - 2 * margin;
		if (lineW > margin)
		{
			let lineY = ((par.Lines[0].Y + shiftY) / koef >> 0) + 0.5;
			ctx.strokeStyle = "#AAAAAA";
			ctx.lineWidth   = 1;
			ctx.beginPath();
			ctx.moveTo(margin / koef, lineY);
			ctx.lineTo((margin + lineW) / koef, lineY);
			ctx.moveTo((widthMM - margin - lineW) / koef, lineY);
			ctx.lineTo((widthMM - margin) / koef, lineY);
			ctx.stroke();
			ctx.beginPath();
		}

		let graphics = new AscCommon.CGraphics();
		graphics.init(ctx, canvas.width, canvas.height, widthMM, heightMM);
		graphics.m_oFontManager = AscCommon.g_fontManager;
		graphics.transform(1, 0, 0, 1, 0, 0);
		content.Draw(0, graphics);
	};

	//--------------------------------------------------------export----------------------------------------------------
	AscWord.FontEditor = FontEditor;

	FontEditor.prototype["get_FontFamily"]  = FontEditor.prototype.GetFontFamily;
	FontEditor.prototype["put_FontFamily"]  = FontEditor.prototype.SetFontFamily;
	FontEditor.prototype["get_Bold"]        = FontEditor.prototype.GetBold;
	FontEditor.prototype["put_Bold"]        = FontEditor.prototype.SetBold;
	FontEditor.prototype["get_Italic"]      = FontEditor.prototype.GetItalic;
	FontEditor.prototype["put_Italic"]      = FontEditor.prototype.SetItalic;
	FontEditor.prototype["get_FontSize"]    = FontEditor.prototype.GetFontSize;
	FontEditor.prototype["put_FontSize"]    = FontEditor.prototype.SetFontSize;
	FontEditor.prototype["get_Underline"]   = FontEditor.prototype.GetUnderline;
	FontEditor.prototype["put_Underline"]   = FontEditor.prototype.SetUnderline;
	FontEditor.prototype["get_Color"]       = FontEditor.prototype.GetColor;
	FontEditor.prototype["put_Color"]       = FontEditor.prototype.SetColor;
	FontEditor.prototype["get_Strikeout"]   = FontEditor.prototype.GetStrikeout;
	FontEditor.prototype["put_Strikeout"]   = FontEditor.prototype.SetStrikeout;
	FontEditor.prototype["get_DStrikeout"]  = FontEditor.prototype.GetDStrikeout;
	FontEditor.prototype["put_DStrikeout"]  = FontEditor.prototype.SetDStrikeout;
	FontEditor.prototype["get_SmallCaps"]   = FontEditor.prototype.GetSmallCaps;
	FontEditor.prototype["put_SmallCaps"]   = FontEditor.prototype.SetSmallCaps;
	FontEditor.prototype["get_AllCaps"]     = FontEditor.prototype.GetAllCaps;
	FontEditor.prototype["put_AllCaps"]     = FontEditor.prototype.SetAllCaps;
	FontEditor.prototype["get_Superscript"] = FontEditor.prototype.GetSuperscript;
	FontEditor.prototype["put_Superscript"] = FontEditor.prototype.SetSuperscript;
	FontEditor.prototype["get_Subscript"]   = FontEditor.prototype.GetSubscript;
	FontEditor.prototype["put_Subscript"]   = FontEditor.prototype.SetSubscript;
	FontEditor.prototype["get_Spacing"]     = FontEditor.prototype.GetSpacing;
	FontEditor.prototype["put_Spacing"]     = FontEditor.prototype.SetSpacing;
	FontEditor.prototype["get_Position"]    = FontEditor.prototype.GetPosition;
	FontEditor.prototype["put_Position"]    = FontEditor.prototype.SetPosition;
	FontEditor.prototype["drawPreview"]     = FontEditor.prototype.DrawPreview;

})(window);
