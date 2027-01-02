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
	const LVL_COUNT = 9;

	/**
	 * Changes links between levels of the numbering and paragraph styles.
	 * Should be created before the levels are changed, because it remembers the current state of the numbering.
	 * @param {AscWord.CDocument} logicDocument
	 * @param {AscWord.CNum} num
	 * @constructor
	 */
	function NumStyleLinker(logicDocument, num)
	{
		this.LogicDocument = logicDocument;
		this.StyleManager  = logicDocument.GetStyleManager();
		this.Numbering     = logicDocument.GetNumbering();
		this.Num           = num;

		this.OldStyles = [];
		this.NewStyles = [];
		for (let iLvl = 0; iLvl < LVL_COUNT; ++iLvl)
		{
			let styleId = this.private_CheckStyleId(num.GetLvl(iLvl).GetPStyle());
			this.OldStyles[iLvl] = styleId;
			this.NewStyles[iLvl] = styleId;
		}
	}
	/**
	 * Paragraph styles which can be linked to a level of the numbering. Headings go first
	 * @param {AscWord.CDocument} logicDocument
	 * @returns {{id: string, name: string, headingLvl: number}[]} names are translated
	 */
	NumStyleLinker.GetStyleList = function(logicDocument)
	{
		let styleManager = logicDocument.GetStyleManager();
		let headings     = [];
		let others       = [];
		for (let id in styleManager.Style)
		{
			let style = styleManager.Style[id];
			let name  = style.GetName();
			if (!name || AscWord.styletype_Paragraph !== style.GetType() || id === styleManager.GetDefaultParagraph())
				continue;

			let headingLvl = styleManager.GetHeadingLevelById(id);
			let item       = {"id" : id, "name" : AscCommon.translateManager.getValue(name), "headingLvl" : headingLvl};
			if (-1 !== headingLvl)
				headings[headingLvl] = item;
			else if (true === style.GetQFormat() || (true !== style.GetSemiHidden() && true !== style.GetHidden()))
				others.push(item);
		}
		return headings.filter(function(item){return !!item;}).concat(others);
	};
	/**
	 * @param {number} iLvl
	 * @param {?string} styleId
	 */
	NumStyleLinker.prototype.SetStyle = function(iLvl, styleId)
	{
		if (iLvl < 0 || iLvl >= LVL_COUNT)
			return;

		styleId = this.private_CheckStyleId(styleId);

		// A style can be linked to a single level only
		if (styleId)
		{
			for (let index = 0; index < LVL_COUNT; ++index)
			{
				if (this.NewStyles[index] === styleId)
					this.NewStyles[index] = null;
			}
		}
		this.NewStyles[iLvl] = styleId;
	};
	NumStyleLinker.prototype.IsChanged = function()
	{
		for (let iLvl = 0; iLvl < LVL_COUNT; ++iLvl)
		{
			if (this.private_IsLvlChanged(iLvl))
				return true;
		}
		return false;
	};
	/**
	 * @returns {boolean} true if somebody else is changing the same objects
	 */
	NumStyleLinker.prototype.IsLocked = function()
	{
		let elements = [this.Num];
		if (!this.IsChanged())
			return this.LogicDocument.IsSelectionLocked(AscCommon.changestype_None, this.private_GetLockData(elements));

		for (let iLvl = 0; iLvl < LVL_COUNT; ++iLvl)
		{
			if (!this.private_IsLvlChanged(iLvl))
				continue;

			elements = elements.concat(this.private_GetParagraphs(iLvl));

			let prevNum = this.private_GetPrevNum(this.NewStyles[iLvl]);
			if (prevNum && -1 === elements.indexOf(prevNum))
				elements.push(prevNum);
		}
		return this.LogicDocument.IsSelectionLocked(AscCommon.changestype_Document_Styles, this.private_GetLockData(elements));
	};
	/**
	 * Should be called inside of the action, after all other changes of the levels
	 * @param {boolean} [isKeepLinkedStyle=false] don't change the style of a paragraph if it's linked to another level
	 */
	NumStyleLinker.prototype.Apply = function(isKeepLinkedStyle)
	{
		if (!this.IsChanged())
			return;

		let _t         = this;
		let numId      = this.Num.GetId();
		let selected   = this.LogicDocument.GetParagraphsToFormat();
		let paragraphs = [];
		let changed    = [];
		for (let iLvl = 0; iLvl < LVL_COUNT; ++iLvl)
		{
			if (!this.private_IsLvlChanged(iLvl))
				continue;

			changed.push(iLvl);

			// Paragraphs which have got the numbering from the old style leave the list together with this style,
			// except the ones the user works with at the moment
			paragraphs[iLvl] = this.private_GetParagraphs(iLvl).filter(function(paragraph)
			{
				return _t.private_HaveOwnNumPr(paragraph) || -1 !== selected.indexOf(paragraph);
			});
		}

		let related = [];
		function addRelated(style)
		{
			style.GetRelatedParagraphs().forEach(function(paragraph)
			{
				if (-1 === related.indexOf(paragraph))
					related.push(paragraph);
			});
		}

		changed.forEach(function(iLvl)
		{
			let style = _t.StyleManager.Get(_t.OldStyles[iLvl]);
			if (style && _t.private_IsLinked(style, numId, iLvl))
			{
				addRelated(style);
				style.SetNumPr(null);
			}
		});

		changed.forEach(function(iLvl)
		{
			let styleId = _t.NewStyles[iLvl];
			let style   = _t.StyleManager.Get(styleId);
			if (style)
			{
				_t.private_UnlinkPrevNum(styleId);
				addRelated(style);

				// Indents are defined by the level
				let paraPr = style.GetParaPr().Copy();
				paraPr.NumPr         = new AscWord.NumPr(numId, iLvl);
				paraPr.Ind.Left      = undefined;
				paraPr.Ind.FirstLine = undefined;
				style.SetParaPr(paraPr);
			}
			_t.private_SetPStyle(_t.Num, iLvl, styleId);
		});

		changed.forEach(function(iLvl)
		{
			let styleId = _t.NewStyles[iLvl];
			paragraphs[iLvl].forEach(function(paragraph)
			{
				let paraStyleId = paragraph.GetParagraphStyle();
				if (!styleId)
				{
					if (!_t.private_HaveOwnNumPr(paragraph))
						paragraph.SetNumPr(numId, iLvl);
				}
				else if (styleId === paraStyleId || (isKeepLinkedStyle && paraStyleId && -1 !== _t.NewStyles.indexOf(paraStyleId)))
				{
					paragraph.SetNumPr(undefined);
				}
				else
				{
					paragraph.SetParagraphStyleById(styleId);
				}
				if (-1 === related.indexOf(paragraph))
					related.push(paragraph);
			});
		});

		related.forEach(function(paragraph)
		{
			paragraph.RecalcCompiledPr();
			paragraph.Recalc_RunsCompiledPr();
			paragraph.Refresh_RecalcData2(0);
			paragraph.UpdateDocumentOutline();
		});
		this.LogicDocument.UpdateStylePanel();
	};
	NumStyleLinker.prototype.private_CheckStyleId = function(styleId)
	{
		let style = styleId ? this.StyleManager.Get(styleId) : null;
		return style && AscWord.styletype_Paragraph === style.GetType() ? styleId : null;
	};
	NumStyleLinker.prototype.private_IsLvlChanged = function(iLvl)
	{
		return this.OldStyles[iLvl] !== this.NewStyles[iLvl];
	};
	NumStyleLinker.prototype.private_IsLinked = function(style, numId, iLvl)
	{
		let numPr = style.GetParaPr().NumPr;
		return !!numPr && numId === numPr.NumId && iLvl === (numPr.Lvl ? numPr.Lvl : 0);
	};
	NumStyleLinker.prototype.private_HaveOwnNumPr = function(paragraph)
	{
		return !!paragraph.Pr.NumPr && paragraph.Pr.NumPr.IsValid();
	};
	NumStyleLinker.prototype.private_GetParagraphs = function(iLvl)
	{
		return this.LogicDocument.GetAllParagraphsByNumbering(new AscWord.NumPr(this.Num.GetId(), iLvl));
	};
	NumStyleLinker.prototype.private_GetLockData = function(elements)
	{
		return {
			Type      : AscCommon.changestype_2_ElementsArray_and_Type,
			Elements  : elements,
			CheckType : AscCommon.changestype_Paragraph_Properties
		};
	};
	/**
	 * Another numbering the given style is linked to
	 */
	NumStyleLinker.prototype.private_GetPrevNum = function(styleId)
	{
		let style = this.StyleManager.Get(styleId);
		let numPr = style ? style.GetParaPr().NumPr : null;
		return numPr && numPr.NumId && numPr.NumId !== this.Num.GetId() ? this.Numbering.GetNum(numPr.NumId) : null;
	};
	NumStyleLinker.prototype.private_UnlinkPrevNum = function(styleId)
	{
		let num  = this.private_GetPrevNum(styleId);
		let iLvl = num ? num.GetLvlByStyle(styleId) : -1;
		if (-1 !== iLvl)
			this.private_SetPStyle(num, iLvl, null);
	};
	NumStyleLinker.prototype.private_SetPStyle = function(num, iLvl, styleId)
	{
		let pStyle = styleId ? styleId : undefined;
		let numLvl = num.GetLvl(iLvl);
		if (numLvl.GetPStyle() === pStyle)
			return;

		numLvl = numLvl.Copy();
		numLvl.SetPStyle(pStyle);
		num.SetLvl(numLvl, iLvl);
	};
	//--------------------------------------------------------export----------------------------------------------------
	AscWord.NumStyleLinker = NumStyleLinker;

})(window);
