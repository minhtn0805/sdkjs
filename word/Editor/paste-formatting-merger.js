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
	/**
	 * "Merge Formatting" paste: the pasted text looks like the text around the cursor.
	 * It takes the paragraph settings and the text settings of the place we paste into. Everything of the source is
	 * dropped, except for emphasis (bold, italic and so on) which is applied only to a part of the pasted text.
	 * Images, tables, hyperlinks, footnotes, formulas and lists stay.
	 * @param {Array} content - the whole pasted content
	 * @param {AscWord.CDocument} logicDocument
	 * @param {AscWord.CParaPr} paraPr - direct settings of the paragraph we paste into
	 * @param {AscWord.CTextPr} textPr - direct settings of the text we paste into
	 * @param {boolean} [isKeepLists=false] - do not join pasted lists to the list we paste into
	 * @constructor
	 */
	function PasteFormattingMerger(content, logicDocument, paraPr, textPr, isKeepLists)
	{
		this.styles = logicDocument.GetStyles();
		this.paraPr = paraPr ? paraPr.Copy() : new AscWord.CParaPr();
		this.textPr = textPr ? textPr.Copy() : new AscWord.CTextPr();

		// settings of the place itself, they must not be repeated in every pasted paragraph
		this.paraPr.PageBreakBefore = undefined;
		this.paraPr.FramePr         = undefined;
		this.paraPr.PrChange        = undefined;
		this.paraPr.ReviewInfo      = undefined;
		this.textPr.PrChange        = undefined;
		this.textPr.ReviewInfo      = undefined;

		this.isList = !isKeepLists && !!(this.paraPr.NumPr && this.paraPr.NumPr.IsValid());

		this.whole = this.findWholeEmphasis(content);
	}

	const EMPHASIS = ["Bold", "Italic", "Underline", "Strikeout", "DStrikeout", "VertAlign"];

	/**
	 * Convert one pasted element (paragraph, table or block content control)
	 */
	PasteFormattingMerger.prototype.convert = function(element)
	{
		forEachParagraph(element, false, this.convertParagraph, this);
	};
	PasteFormattingMerger.prototype.convertParagraph = function(paragraph, isInTable)
	{
		// everything that depends on the source style goes first
		let runs = [];
		forEachRun(paragraph, false, function(run, isHyperlink)
		{
			runs.push({run : run, pr : this.getRunPr(run, paragraph, isHyperlink)});
		}, this);

		paragraph.SetPr(this.getParaPr(paragraph, isInTable));
		runs.forEach(function(item) {item.run.SetPr(item.pr);});
		paragraph.TextPr.Set_Value(this.textPr.Copy());
	};
	PasteFormattingMerger.prototype.getParaPr = function(paragraph, isInTable)
	{
		let paraPr = this.paraPr.Copy();
		if (isInTable)
		{
			paraPr.Ind   = new AscWord.CParaInd();
			paraPr.NumPr = undefined;
		}

		let numPr = this.getListNumPr(paragraph);
		if (!numPr)
			return paraPr;

		if (this.isList && !isInTable)
		{
			paraPr.NumPr.Lvl = numPr.Lvl;
		}
		else
		{
			// the list defines indents itself
			paraPr.NumPr = numPr;
			paraPr.Ind   = new AscWord.CParaInd();
		}
		return paraPr;
	};
	/**
	 * Numbering of the pasted list item, both direct and from the list style. Numbering of headings goes away with the style
	 */
	PasteFormattingMerger.prototype.getListNumPr = function(paragraph)
	{
		let numPr = paragraph.Pr.NumPr;
		let style = paragraph.Style_Get();
		if (!numPr && style)
		{
			let stylePr = this.styles.Get_Pr(style, styletype_Paragraph, null, null).ParaPr;
			if (undefined === stylePr.OutlineLvl)
				numPr = stylePr.NumPr;
		}

		if (!numPr || !numPr.IsValid())
			return null;

		numPr = numPr.Copy();
		numPr.Lvl = numPr.Lvl || 0;
		return numPr;
	};
	PasteFormattingMerger.prototype.getRunPr = function(run, paragraph, isHyperlink)
	{
		if (isNoteReference(run))
			return run.Pr.Copy();

		let source = run.Pr;
		let textPr = this.textPr.Copy();

		if (isHyperlink)
		{
			textPr.RStyle    = this.styles.GetDefaultHyperlink() || undefined;
			textPr.Color     = undefined;
			textPr.Unifill   = undefined;
			textPr.Underline = undefined;
		}

		let emphasis = this.getEmphasis(run, paragraph, isHyperlink);
		EMPHASIS.forEach(function(name)
		{
			if (!emphasis[name] || this.whole[name])
				return;

			textPr[name] = emphasis[name];
			if ("Bold" === name)
				textPr.BoldCS = true;
			else if ("Italic" === name)
				textPr.ItalicCS = true;
		}, this);

		// not formatting: language, direction, hidden text, symbols of a special font
		textPr.Lang   = source.Lang.Copy();
		textPr.CS     = source.CS;
		textPr.RTL    = source.RTL;
		textPr.Vanish = source.Vanish;
		if (isSymbolFont(source.RFonts))
			textPr.RFonts = source.RFonts.Copy();

		return textPr;
	};
	/**
	 * Emphasis of the run itself or of its character style, but not of the paragraph style
	 */
	PasteFormattingMerger.prototype.getEmphasis = function(run, paragraph, isHyperlink)
	{
		let direct    = run.Pr;
		let charPr    = direct.RStyle ? this.styles.Get_Pr(direct.RStyle, styletype_Character).TextPr : null;
		let paraStyle = paragraph.Style_Get();
		let stylePr   = paraStyle ? this.styles.Get_Pr(paraStyle, styletype_Paragraph, null, null).TextPr : null;

		let result = {};
		EMPHASIS.forEach(function(name)
		{
			if ("Underline" === name && isHyperlink)
				return;

			let value = undefined !== direct[name] ? direct[name] : (charPr ? charPr[name] : undefined);
			if (isEmphasis(name, value) && !(stylePr && isEmphasis(name, stylePr[name])))
				result[name] = value;
		});
		return result;
	};
	/**
	 * Emphasis applied to the whole pasted text emphasizes nothing
	 */
	PasteFormattingMerger.prototype.findWholeEmphasis = function(content)
	{
		let result = {}, isText = false;
		EMPHASIS.forEach(function(name) {result[name] = true;});

		content.forEach(function(element)
		{
			forEachParagraph(element, false, function(paragraph)
			{
				forEachRun(paragraph, false, function(run, isHyperlink)
				{
					if (!hasText(run))
						return;

					isText = true;
					let emphasis = this.getEmphasis(run, paragraph, isHyperlink);
					EMPHASIS.forEach(function(name) {result[name] = result[name] && !!emphasis[name];});
				}, this);
			}, this);
		}, this);

		// superscript and subscript change the meaning of the text
		result["VertAlign"] = false;
		return isText ? result : {};
	};

	function isEmphasis(name, value)
	{
		if ("VertAlign" === name)
			return AscCommon.vertalign_SuperScript === value || AscCommon.vertalign_SubScript === value;

		return true === value;
	}
	function isSymbolFont(fonts)
	{
		let name = fonts && fonts.Ascii ? fonts.Ascii.Name : "";
		return /^(symbol|webdings|wingdings( [23])?|zapfdingbats)$/i.test(name);
	}
	function hasText(run)
	{
		return run.Content.some(function(item) {return item.IsText() && !item.IsSpace();});
	}
	function isNoteReference(run)
	{
		return run.Content.some(function(item)
		{
			return (para_FootnoteReference === item.Type
				|| para_EndnoteReference === item.Type
				|| para_FootnoteRef === item.Type
				|| para_EndnoteRef === item.Type);
		});
	}
	function forEachParagraph(element, isInTable, callback, context)
	{
		if (element.IsParagraph())
		{
			callback.call(context, element, isInTable);
		}
		else if (element.IsTable())
		{
			element.Content.forEach(function(row)
			{
				row.Content.forEach(function(cell)
				{
					cell.Content.Content.forEach(function(item) {forEachParagraph(item, true, callback, context);});
				});
			});
		}
		else if (element.IsBlockLevelSdt())
		{
			element.Content.Content.forEach(function(item) {forEachParagraph(item, isInTable, callback, context);});
		}
	}
	function forEachRun(element, isHyperlink, callback, context)
	{
		element.Content.forEach(function(item)
		{
			if (para_Run === item.Type)
				callback.call(context, item, isHyperlink);
			else if (para_Math !== item.Type && Array.isArray(item.Content))
				forEachRun(item, isHyperlink || para_Hyperlink === item.Type, callback, context);
		});
	}
	//--------------------------------------------------------export----------------------------------------------------
	AscWord.PasteFormattingMerger = PasteFormattingMerger;

})(window);
