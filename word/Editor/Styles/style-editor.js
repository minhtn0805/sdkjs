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
	 * Working copy of a paragraph or character style. It is used by the "Modify Style" dialog.
	 * Nothing in the document changes until CDocument.ApplyStyleEditor is called.
	 * Only the properties which differ from the parent style are stored in the style itself.
	 * @param {AscWord.CDocument} logicDocument
	 * @param {AscWord.CStyle} style
	 * @constructor
	 */
	function StyleEditor(logicDocument, style)
	{
		this.LogicDocument = logicDocument;
		this.StyleManager  = logicDocument.GetStyleManager();

		this.StyleId = style.GetId();
		this.Type    = style.GetType();
		this.Name    = style.GetName();
		this.BasedOn = this.private_CheckStyleId(style.GetBasedOn());
		this.Next    = this.private_CheckStyleId(style.GetNext());
		this.QFormat = true === style.GetQFormat();
		this.TextPr  = style.GetTextPr().Copy();
		this.ParaPr  = style.GetParaPr().Copy();

		this.DefaultTab = undefined;

		this.PreviewCanvas = null;
	}
	StyleEditor.prototype.private_CheckStyleId = function(styleId)
	{
		return styleId && this.StyleManager.Get(styleId) ? styleId : null;
	};
	StyleEditor.prototype.GetStyleId = function()
	{
		return this.StyleId;
	};
	StyleEditor.prototype.GetName = function()
	{
		return this.Name;
	};
	StyleEditor.prototype.SetName = function(name)
	{
		if (this.CanRename())
			this.Name = name;
	};
	/**
	 * Built-in styles are searched by their names, so they can't be renamed
	 * @returns {boolean}
	 */
	StyleEditor.prototype.CanRename = function()
	{
		return !this.StyleManager.IsStyleDefaultById(this.StyleId);
	};
	/**
	 * @param {string} name
	 * @returns {boolean} true if there is no other style with the given name
	 */
	StyleEditor.prototype.IsNameFree = function(name)
	{
		let _name = name.toLowerCase();
		for (let id in this.StyleManager.Style)
		{
			if (id === this.StyleId)
				continue;

			let styleName = this.StyleManager.Style[id].GetName();
			if (!styleName)
				continue;

			if (_name === styleName.toLowerCase()
				|| (this.StyleManager.IsStyleDefaultById(id) && _name === AscCommon.translateManager.getValue(styleName).toLowerCase()))
				return false;
		}
		return true;
	};
	StyleEditor.prototype.IsParagraphStyle = function()
	{
		return AscWord.styletype_Paragraph === this.Type;
	};
	StyleEditor.prototype.GetBasedOn = function()
	{
		return this.BasedOn ? this.StyleManager.GetName(this.BasedOn) : null;
	};
	StyleEditor.prototype.SetBasedOn = function(name)
	{
		if (!this.CanChangeBasedOn())
			return;

		let styleId = name ? this.StyleManager.GetStyleIdByName(name) : null;
		if (styleId && (!this.private_CheckStyleType(styleId) || this.private_IsDerived(styleId)))
			return;

		this.BasedOn = styleId;
	};
	/**
	 * The default style is the root of the inheritance tree
	 * @returns {boolean}
	 */
	StyleEditor.prototype.CanChangeBasedOn = function()
	{
		return this.StyleId !== this.StyleManager.Default.Paragraph && this.StyleId !== this.StyleManager.Default.Character;
	};
	StyleEditor.prototype.GetNext = function()
	{
		return this.StyleManager.GetName(this.Next ? this.Next : this.StyleId);
	};
	StyleEditor.prototype.SetNext = function(name)
	{
		let styleId = name ? this.StyleManager.GetStyleIdByName(name) : null;
		this.Next = styleId && styleId !== this.StyleId ? styleId : null;
	};
	StyleEditor.prototype.private_CheckStyleType = function(styleId)
	{
		let style = this.StyleManager.Get(styleId);
		return !!style && this.Type === style.GetType();
	};
	/**
	 * Is the given style equal to the current one or based on it (directly or not)
	 */
	StyleEditor.prototype.private_IsDerived = function(styleId)
	{
		let passed = {};
		while (styleId && !passed[styleId])
		{
			if (styleId === this.StyleId)
				return true;

			passed[styleId] = true;

			let style = this.StyleManager.Get(styleId);
			styleId   = style ? style.GetBasedOn() : null;
		}
		return false;
	};
	StyleEditor.prototype.private_IsVisible = function(style)
	{
		return true === style.GetQFormat() || (true !== style.GetSemiHidden() && true !== style.GetHidden());
	};
	/**
	 * @returns {string[]} names of the styles which can be a parent for this one
	 */
	StyleEditor.prototype.GetBasedOnList = function()
	{
		let result = [];
		for (let id in this.StyleManager.Style)
		{
			let style = this.StyleManager.Style[id];
			if (this.private_CheckStyleType(id)
				&& !this.private_IsDerived(id)
				&& (id === this.BasedOn || this.private_IsVisible(style)))
				result.push(style.GetName());
		}
		return result;
	};
	/**
	 * @returns {string[]} names of the styles which can follow this one
	 */
	StyleEditor.prototype.GetNextList = function()
	{
		let result = [];
		for (let id in this.StyleManager.Style)
		{
			let style = this.StyleManager.Style[id];
			if (AscWord.styletype_Paragraph === style.GetType()
				&& (id === this.StyleId || id === this.Next || this.private_IsVisible(style)))
				result.push(style.GetName());
		}
		return result;
	};
	StyleEditor.prototype.GetQFormat = function()
	{
		return this.QFormat;
	};
	StyleEditor.prototype.SetQFormat = function(isQFormat)
	{
		this.QFormat = isQFormat;
	};
	/**
	 * Properties which this style inherits
	 * @returns {{TextPr: AscWord.CTextPr, ParaPr: AscWord.CParaPr}}
	 */
	StyleEditor.prototype.private_GetBasePr = function()
	{
		if (!this.IsParagraphStyle())
			return this.BasedOn ? this.StyleManager.Get_Pr(this.BasedOn, AscWord.styletype_Character) : {
				TextPr : new AscWord.CTextPr(),
				ParaPr : new AscWord.CParaPr()
			};

		let pr = this.BasedOn ? this.StyleManager.Get_Pr(this.BasedOn, AscWord.styletype_Paragraph) : {
			TextPr : this.StyleManager.Default.TextPr.Copy(),
			ParaPr : this.StyleManager.Default.ParaPr.Copy()
		};

		let numPr = this.ParaPr.NumPr;
		if (numPr)
		{
			if (0 === numPr.NumId || "0" === numPr.NumId)
			{
				pr.ParaPr.NumPr         = undefined;
				pr.ParaPr.Ind.Left      = 0;
				pr.ParaPr.Ind.FirstLine = 0;
			}
			else
			{
				let parentNumPr = pr.ParaPr.NumPr;
				let numId = undefined !== numPr.NumId ? numPr.NumId : (parentNumPr ? parentNumPr.NumId : undefined);
				let iLvl  = undefined !== numPr.Lvl ? numPr.Lvl : (parentNumPr && undefined !== parentNumPr.Lvl ? parentNumPr.Lvl : 0);

				let numbering = this.LogicDocument.GetNumbering();
				if (numId && numbering.GetNum(numId))
					pr.ParaPr.Merge(numbering.GetParaPr(numId, iLvl));
			}
		}
		return pr;
	};
	/**
	 * Full set of properties: inherited and own ones
	 * @returns {{TextPr: AscWord.CTextPr, ParaPr: AscWord.CParaPr}}
	 */
	StyleEditor.prototype.private_GetCompiledPr = function()
	{
		let pr = this.private_GetBasePr();
		if (!this.IsParagraphStyle())
		{
			let defaultPr = this.StyleManager.Get_Pr(this.StyleManager.Default.Paragraph, AscWord.styletype_Paragraph);
			defaultPr.TextPr.Merge(pr.TextPr);
			pr = defaultPr;
		}

		pr.TextPr.Merge(this.TextPr);
		if (this.IsParagraphStyle())
			pr.ParaPr.Merge(this.ParaPr);

		this.private_ResolveTheme(pr.TextPr);
		if (pr.ParaPr.Shd && pr.ParaPr.Shd.Unifill)
		{
			pr.ParaPr.Shd = pr.ParaPr.Shd.Copy();
			pr.ParaPr.Shd.Unifill.check(this.LogicDocument.GetTheme(), this.LogicDocument.GetColorMap());
		}
		return pr;
	};
	StyleEditor.prototype.private_ResolveTheme = function(textPr)
	{
		// Merge copies font objects by reference, and ReplaceThemeFonts modifies them
		textPr.RFonts = textPr.RFonts.Copy();
		let rFonts = textPr.RFonts;
		["Ascii", "HAnsi", "EastAsia", "CS"].forEach(function(key)
		{
			if (rFonts[key])
				rFonts[key] = {Name : rFonts[key].Name, Index : rFonts[key].Index};
		});
		
		let theme = this.LogicDocument.GetTheme();
		textPr.ReplaceThemeFonts(theme.themeElements.fontScheme);

		if (textPr.Unifill)
		{
			textPr.Unifill = textPr.Unifill.createDuplicate();
			textPr.Unifill.check(theme, this.LogicDocument.GetColorMap());
		}
	};
	//------------------------------------------------------------------------------------------------------------------
	// Text properties
	//------------------------------------------------------------------------------------------------------------------
	/**
	 * @returns {AscWord.CTextPr}
	 */
	StyleEditor.prototype.GetTextPr = function()
	{
		return this.private_GetCompiledPr().TextPr;
	};
	/**
	 * Set the own value, or drop it if the parent has the same one
	 */
	StyleEditor.prototype.private_SetValue = function(pr, basePr, key, value)
	{
		let baseValue = basePr[key];
		let isEqual   = typeof(value) === "number" && typeof(baseValue) === "number" ? Math.abs(value - baseValue) < EPS : value === baseValue;
		pr[key] = isEqual ? undefined : value;
	};
	StyleEditor.prototype.private_SetTextValue = function(key, value)
	{
		this.private_SetValue(this.TextPr, this.private_GetBasePr().TextPr, key, value);
	};
	StyleEditor.prototype.SetBold = function(isBold)
	{
		this.private_SetTextValue("Bold", isBold);
		this.private_SetTextValue("BoldCS", isBold);
	};
	StyleEditor.prototype.SetItalic = function(isItalic)
	{
		this.private_SetTextValue("Italic", isItalic);
		this.private_SetTextValue("ItalicCS", isItalic);
	};
	StyleEditor.prototype.SetUnderline = function(isUnderline)
	{
		this.private_SetTextValue("Underline", isUnderline);
	};
	StyleEditor.prototype.SetFontSize = function(fontSize)
	{
		this.private_SetTextValue("FontSize", fontSize);
		this.private_SetTextValue("FontSizeCS", fontSize);
	};
	StyleEditor.prototype.SetFontFamily = function(name)
	{
		let base = this.private_GetBasePr().TextPr;
		this.private_ResolveTheme(base);

		this.TextPr.FontFamily = undefined;
		this.TextPr.RFonts     = new CRFonts();

		let isInherited = ["Ascii", "HAnsi", "EastAsia", "CS"].every(function(key)
		{
			return base.RFonts[key] && name === base.RFonts[key].Name;
		});

		if (!isInherited)
			this.TextPr.RFonts.SetAll(name);
	};
	/**
	 * @param {Asc.asc_CColor} color
	 */
	StyleEditor.prototype.SetColor = function(color)
	{
		let newPr = new AscWord.CTextPr();
		newPr.SetAscColor(color);

		let base = this.private_GetBasePr().TextPr;

		this.TextPr.Color    = undefined;
		this.TextPr.Unifill  = undefined;
		this.TextPr.TextFill = undefined;

		let isInherited = !base.TextFill && (newPr.Unifill
			? !!base.Unifill && newPr.Unifill.IsIdentical(base.Unifill)
			: !base.Unifill && !!base.Color && newPr.Color.IsEqual(base.Color));

		if (!isInherited)
		{
			this.TextPr.Color   = newPr.Color;
			this.TextPr.Unifill = newPr.Unifill;
		}
	};
	//------------------------------------------------------------------------------------------------------------------
	// Paragraph properties
	//------------------------------------------------------------------------------------------------------------------
	/**
	 * Get properties in the same form in which they are passed to the paragraph settings dialog
	 * @returns {Asc.asc_CParagraphProperty}
	 */
	StyleEditor.prototype.GetParagraphProps = function()
	{
		let pr     = this.private_GetCompiledPr();
		let paraPr = pr.ParaPr;
		let textPr = pr.TextPr;

		paraPr.CheckBorderSpaces();

		paraPr.Subscript   = textPr.VertAlign === AscCommon.vertalign_SubScript;
		paraPr.Superscript = textPr.VertAlign === AscCommon.vertalign_SuperScript;
		paraPr.Strikeout   = textPr.Strikeout;
		paraPr.DStrikeout  = textPr.DStrikeout;
		paraPr.AllCaps     = textPr.Caps;
		paraPr.SmallCaps   = textPr.SmallCaps;
		paraPr.TextSpacing = textPr.Spacing;
		paraPr.Position    = textPr.Position;
		paraPr.Ligatures   = textPr.Ligatures;

		if (true === paraPr.Spacing.BeforeAutoSpacing)
			paraPr.Spacing.Before = AscCommonWord.spacing_Auto;
		else if (undefined !== paraPr.Spacing.BeforeLines)
			paraPr.Spacing.Before = paraPr.Spacing.CalculateBefore();

		if (true === paraPr.Spacing.AfterAutoSpacing)
			paraPr.Spacing.After = AscCommonWord.spacing_Auto;
		else if (undefined !== paraPr.Spacing.AfterLines)
			paraPr.Spacing.After = paraPr.Spacing.CalculateAfter();

		paraPr.Jc = this.private_CheckBidiAlign(paraPr.Jc, paraPr.Bidi);

		let headingLvl = this.StyleManager.Default.Headings.indexOf(this.StyleId);
		if (-1 !== headingLvl)
		{
			paraPr.OutlineLvl      = headingLvl;
			paraPr.OutlineLvlStyle = true;
		}
		else if (9 === paraPr.OutlineLvl)
		{
			paraPr.OutlineLvl = undefined;
		}

		paraPr.FramePr = undefined;
		if (undefined !== this.DefaultTab)
			paraPr.DefaultTab = this.DefaultTab;

		return new Asc.asc_CParagraphProperty(paraPr);
	};
	StyleEditor.prototype.private_CheckBidiAlign = function(jc, isBidi)
	{
		if (!isBidi)
			return jc;

		if (AscCommon.align_Left === jc)
			return AscCommon.align_Right;
		else if (AscCommon.align_Right === jc)
			return AscCommon.align_Left;

		return jc;
	};
	/**
	 * Apply changes. Only the filled properties are changed
	 * @param {Asc.asc_CParagraphProperty} props
	 */
	StyleEditor.prototype.ApplyParagraphProps = function(props)
	{
		this.private_ApplyTextEffects(props);

		if (!this.IsParagraphStyle())
			return;

		let _t     = this;
		let base   = this.private_GetBasePr().ParaPr;
		let paraPr = this.ParaPr;

		function isFilled(value)
		{
			return undefined !== value && null !== value;
		}
		function setSimple(key)
		{
			if (isFilled(props[key]))
				_t.private_SetValue(paraPr, base, key, props[key]);
		}

		["ContextualSpacing", "KeepLines", "KeepNext", "WidowControl", "PageBreakBefore", "SuppressLineNumbers"].forEach(setSimple);

		let oldBidi = undefined !== paraPr.Bidi ? paraPr.Bidi : base.Bidi;
		let oldJc   = this.private_CheckBidiAlign(undefined !== paraPr.Jc ? paraPr.Jc : base.Jc, oldBidi);
		setSimple("Bidi");
		let newBidi = undefined !== paraPr.Bidi ? paraPr.Bidi : base.Bidi;

		if (isFilled(props.Jc))
			this.private_SetValue(paraPr, base, "Jc", this.private_CheckBidiAlign(props.Jc, newBidi));
		else if (!!oldBidi !== !!newBidi)
			this.private_SetValue(paraPr, base, "Jc", this.private_CheckBidiAlign(this.private_CheckBidiAlign(oldJc, true), newBidi));

		if (props.Ind)
		{
			["Left", "Right", "FirstLine"].forEach(function(key)
			{
				if (isFilled(props.Ind[key]))
					_t.private_SetValue(paraPr.Ind, base.Ind, key, props.Ind[key]);
			});
		}

		if (props.Spacing)
			this.private_ApplySpacing(props.Spacing, base.Spacing);

		if (undefined !== props.OutlineLvl && null !== props.OutlineLvl && -1 === this.StyleManager.Default.Headings.indexOf(this.StyleId))
		{
			let outlineLvl = -1 === props.OutlineLvl ? undefined : props.OutlineLvl;
			if (outlineLvl === (9 === base.OutlineLvl ? undefined : base.OutlineLvl))
				paraPr.OutlineLvl = undefined;
			else
				paraPr.OutlineLvl = undefined === outlineLvl ? 9 : outlineLvl; // 9 - body text in OOXML
		}

		if (props.Shd)
			this.private_ApplyShd(props.Shd, base.Shd);

		if (props.Brd)
			this.private_ApplyBorders(props.Brd, base.Brd);

		if (props.Tabs)
			this.private_ApplyTabs(props.Tabs.Tabs, base.Tabs);
	};
	StyleEditor.prototype.private_ApplyTextEffects = function(props)
	{
		if (true === props.Subscript)
			this.private_SetTextValue("VertAlign", AscCommon.vertalign_SubScript);
		else if (true === props.Superscript)
			this.private_SetTextValue("VertAlign", AscCommon.vertalign_SuperScript);
		else if (false === props.Superscript || false === props.Subscript)
			this.private_SetTextValue("VertAlign", AscCommon.vertalign_Baseline);

		// At most one property in each pair can be turned on
		let _t = this;
		function applyPair(value1, key1, value2, key2)
		{
			if (undefined !== value1 && null !== value1)
				_t.private_SetTextValue(key1, value1);
			if (undefined !== value2 && null !== value2)
				_t.private_SetTextValue(key2, value2);

			if (true === value1)
				_t.private_SetTextValue(key2, false);
			else if (true === value2)
				_t.private_SetTextValue(key1, false);
		}
		applyPair(props.Strikeout, "Strikeout", props.DStrikeout, "DStrikeout");
		applyPair(props.SmallCaps, "SmallCaps", props.AllCaps, "Caps");

		if (undefined !== props.TextSpacing && null !== props.TextSpacing)
			this.private_SetTextValue("Spacing", props.TextSpacing);
		if (undefined !== props.Position && null !== props.Position)
			this.private_SetTextValue("Position", props.Position);
		if (undefined !== props.Ligatures && null !== props.Ligatures)
			this.private_SetTextValue("Ligatures", props.Ligatures);

		if (undefined !== props.DefaultTab && null !== props.DefaultTab)
			this.DefaultTab = props.DefaultTab;
	};
	StyleEditor.prototype.private_ApplySpacing = function(newSpacing, baseSpacing)
	{
		let _t      = this;
		let spacing = this.ParaPr.Spacing;

		// Value of the line height makes sense only with its rule
		if ((undefined !== newSpacing.Line && null !== newSpacing.Line)
			|| (undefined !== newSpacing.LineRule && null !== newSpacing.LineRule))
		{
			let current  = baseSpacing.Copy();
			current.Merge(spacing);

			let line     = undefined !== newSpacing.Line && null !== newSpacing.Line ? newSpacing.Line : current.Line;
			let lineRule = undefined !== newSpacing.LineRule && null !== newSpacing.LineRule ? newSpacing.LineRule : current.LineRule;

			let isInherited = lineRule === baseSpacing.LineRule && Math.abs(line - baseSpacing.Line) < EPS;
			spacing.Line     = isInherited ? undefined : line;
			spacing.LineRule = isInherited ? undefined : lineRule;
		}

		function applyInterval(key)
		{
			let value = newSpacing[key];
			if (undefined === value || null === value)
				return;

			let autoKey  = key + "AutoSpacing";
			let linesKey = key + "Lines";
			let isAuto   = value < 0;

			_t.private_SetValue(spacing, baseSpacing, autoKey, isAuto);
			if (isAuto)
				return;

			if (baseSpacing[linesKey])
			{
				spacing[linesKey] = 0;
				spacing[key]      = value;
			}
			else
			{
				spacing[linesKey] = undefined;
				_t.private_SetValue(spacing, baseSpacing, key, value);
			}
		}
		applyInterval("Before");
		applyInterval("After");
	};
	StyleEditor.prototype.private_ApplyShd = function(ascShd, baseShd)
	{
		if (Asc.c_oAscShd.Nil === ascShd.Value || !ascShd.Color)
		{
			if (!baseShd || baseShd.IsNil())
			{
				this.ParaPr.Shd = undefined;
			}
			else
			{
				// The shading of the parent style is overlapped with the empty one
				this.ParaPr.Shd = new CDocumentShd();
				this.ParaPr.Shd.Set_FromObject({
					Value : Asc.c_oAscShd.Clear,
					Color : {r : 0, g : 0, b : 0, Auto : true},
					Fill  : {r : 255, g : 255, b : 255, Auto : true}
				});
			}
			return;
		}

		let unifill = AscFormat.CreateUnifillFromAscColor(ascShd.Color, 1);
		unifill.check(this.LogicDocument.GetTheme(), this.LogicDocument.GetColorMap());
		let color = {
			r    : ascShd.Color.asc_getR(),
			g    : ascShd.Color.asc_getG(),
			b    : ascShd.Color.asc_getB(),
			Auto : false
		};

		let shd = new CDocumentShd();
		shd.Set_FromObject({
			Value   : Asc.c_oAscShd.Clear,
			Color   : color,
			Fill    : color,
			Unifill : unifill
		});
		this.ParaPr.Shd = shd.IsEqual(baseShd) ? undefined : shd;
	};
	StyleEditor.prototype.private_ApplyBorders = function(ascBorders, baseBorders)
	{
		let borders = this.ParaPr.Brd;
		["Left", "Top", "Right", "Bottom", "Between"].forEach(function(key)
		{
			let ascBorder = ascBorders[key];
			if (!ascBorder || undefined === ascBorder.Value || null === ascBorder.Value)
				return;

			let base    = baseBorders[key];
			let current = borders[key] ? borders[key] : base;

			let border   = new CDocumentBorder();
			border.Value = ascBorder.Value;
			if (border_None !== ascBorder.Value)
			{
				border.Size  = undefined !== ascBorder.Size && null !== ascBorder.Size ? ascBorder.Size : current.Size;
				border.Space = undefined !== ascBorder.Space && null !== ascBorder.Space ? ascBorder.Space : current.Space;

				if (ascBorder.Color)
				{
					border.Color = new CDocumentColor(ascBorder.Color.r, ascBorder.Color.g, ascBorder.Color.b, !!ascBorder.Color.Auto);
					if (!ascBorder.Color.Auto)
						border.Unifill = AscFormat.CreateUnifillFromAscColor(ascBorder.Color, 1);
				}
				else if (current)
				{
					border.Color   = current.Color.Copy();
					border.Unifill = current.Unifill ? current.Unifill.createDuplicate() : undefined;
				}
			}

			let isInherited = base && (border_None === border.Value ? border_None === base.Value : border.IsEqual(base));
			borders[key] = isInherited ? undefined : border;
		});
	};
	StyleEditor.prototype.private_ApplyTabs = function(ascTabs, baseTabs)
	{
		let tabs = new CParaTabs();

		function findTab(arrTabs, pos)
		{
			// The dialog rounds positions to 0.1 mm
			return arrTabs.find(function(tab){return Math.abs(tab.Pos - pos) < 0.1;});
		}

		let _baseTabs = baseTabs ? baseTabs.Tabs : [];
		ascTabs.forEach(function(tab)
		{
			let baseTab = findTab(_baseTabs, tab.Pos);
			if (!baseTab || baseTab.Value !== tab.Value || baseTab.Leader !== tab.Leader)
				tabs.Add(new CParaTab(tab.Value, baseTab ? baseTab.Pos : tab.Pos, tab.Leader));
		});
		_baseTabs.forEach(function(tab)
		{
			if (!findTab(ascTabs, tab.Pos))
				tabs.Add(new CParaTab(tab_Clear, tab.Pos));
		});

		this.ParaPr.Tabs = tabs.GetCount() ? tabs : undefined;
	};
	//------------------------------------------------------------------------------------------------------------------
	// Description
	//------------------------------------------------------------------------------------------------------------------
	/**
	 * List of the properties defined in the style itself. The text is made in the interface, where it can be translated
	 * @returns {{type: string, value: *}[]}
	 */
	StyleEditor.prototype.GetOwnProps = function()
	{
		let result = [];
		function add(type, value)
		{
			if (undefined !== value && null !== value)
				result.push({"type" : type, "value" : value});
		}

		let textPr = this.TextPr.Copy();
		this.private_ResolveTheme(textPr);

		add("font", textPr.RFonts.Ascii ? textPr.RFonts.Ascii.Name : undefined);
		add("size", textPr.FontSize);
		add("bold", textPr.Bold);
		add("italic", textPr.Italic);
		add("underline", textPr.Underline);
		add("strikeout", textPr.Strikeout);
		add("dstrikeout", textPr.DStrikeout);
		add("smallcaps", textPr.SmallCaps);
		add("caps", textPr.Caps);
		add("vertalign", textPr.VertAlign);
		add("color", textPr.GetAscColor());
		add("spacing", textPr.Spacing);
		add("position", textPr.Position);

		if (!this.IsParagraphStyle())
			return result;

		let compiled = this.private_GetCompiledPr().ParaPr;
		let paraPr   = this.ParaPr;
		add("align", undefined !== paraPr.Jc ? this.private_CheckBidiAlign(paraPr.Jc, compiled.Bidi) : undefined);
		add("left", paraPr.Ind.Left);
		add("right", paraPr.Ind.Right);
		add("firstline", paraPr.Ind.FirstLine);
		if (undefined !== paraPr.Spacing.Line || undefined !== paraPr.Spacing.LineRule)
			result.push({"type" : "line", "value" : compiled.Spacing.Line, "rule" : compiled.Spacing.LineRule});
		add("before", true === paraPr.Spacing.BeforeAutoSpacing ? -1 : paraPr.Spacing.Before);
		add("after", true === paraPr.Spacing.AfterAutoSpacing ? -1 : paraPr.Spacing.After);
		add("contextual", paraPr.ContextualSpacing);
		add("keepnext", paraPr.KeepNext);
		add("keeplines", paraPr.KeepLines);
		add("pagebreak", paraPr.PageBreakBefore);
		add("widow", paraPr.WidowControl);
		if (paraPr.Brd.Left || paraPr.Brd.Top || paraPr.Brd.Right || paraPr.Brd.Bottom || paraPr.Brd.Between)
			add("borders", true);
		if (paraPr.Shd)
			add("shade", !paraPr.Shd.IsNil());
		if (paraPr.Tabs)
			add("tabs", true);
		if (paraPr.NumPr)
			add("numbering", true);
		if (undefined !== paraPr.OutlineLvl)
			add("outline", paraPr.OutlineLvl);

		return result;
	};
	//------------------------------------------------------------------------------------------------------------------
	// Preview
	//------------------------------------------------------------------------------------------------------------------
	/**
	 * Draw a sample between two grey paragraphs
	 * @param {string} divId
	 * @param {string} prevText
	 * @param {string} sampleText
	 * @param {string} nextText
	 */
	StyleEditor.prototype.DrawPreview = function(divId, prevText, sampleText, nextText)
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
				_t.private_DrawPreview(canvas, prevText, sampleText, nextText);
			}, logicDocument);
		}, logicDocument);

		api.ShowParaMarks = showParaMarks;
	};
	StyleEditor.prototype.private_DrawPreview = function(canvas, prevText, sampleText, nextText)
	{
		let logicDocument   = this.LogicDocument;
		let drawingDocument = logicDocument.GetDrawingDocument();

		let koef     = AscCommon.g_dKoef_pix_to_mm / AscCommon.AscBrowser.retinaPixelRatio;
		let widthMM  = canvas.width * koef;
		let heightMM = canvas.height * koef;
		let margin   = 3;

		let ctx = canvas.getContext("2d");
		ctx.setTransform(1, 0, 0, 1, 0, 0);
		ctx.fillStyle = "#FFFFFF";
		ctx.fillRect(0, 0, canvas.width, canvas.height);

		let graphics = new AscCommon.CGraphics();
		graphics.init(ctx, canvas.width, canvas.height, widthMM, heightMM);
		graphics.m_oFontManager = AscCommon.g_fontManager;
		graphics.transform(1, 0, 0, 1, 0, 0);

		let hdr     = new CHeaderFooter(logicDocument.HdrFtr, logicDocument, drawingDocument, AscCommon.hdrftr_Header);
		let content = hdr.Content;

		function addParagraph(pos, text, paraPr, textPr)
		{
			let par = new AscWord.Paragraph(content, false);
			let run = new AscWord.ParaRun(par, false);
			run.AddText(text);
			content.Internal_Content_Add(pos, par, false);
			par.Add_ToContent(0, run);
			par.Set_Pr(paraPr);
			run.Set_Pr(textPr);
			return par;
		}

		let greyParaPr = new AscWord.CParaPr();
		greyParaPr.InitDefault();
		let greyTextPr = new AscWord.CTextPr();
		greyTextPr.InitDefault();
		greyTextPr.RFonts.SetAll("Arial");
		greyTextPr.FontSize = 7;
		greyTextPr.Color    = new CDocumentColor(170, 170, 170, false);

		let pr = this.private_GetCompiledPr();
		pr.ParaPr.NumPr           = undefined;
		pr.ParaPr.FramePr         = undefined;
		pr.ParaPr.PStyle          = undefined;
		pr.ParaPr.PageBreakBefore = false;
		pr.TextPr.RStyle          = undefined;

		addParagraph(0, prevText, greyParaPr.Copy(), greyTextPr.Copy());
		let sample = addParagraph(1, sampleText, pr.ParaPr, pr.TextPr);
		addParagraph(2, nextText, greyParaPr.Copy(), greyTextPr.Copy());
		if (content.Content.length > 3)
			content.Internal_Content_Remove(3, content.Content.length - 3);

		content.Reset(margin, 0, widthMM - margin, 10000);
		content.Recalculate_Page(0, true);

		// Keep the beginning of the sample visible
		let bounds      = sample.Get_PageBounds(0);
		let totalHeight = content.Get_PageBounds(0).Bottom;
		let shiftY      = margin;
		if (totalHeight + 2 * margin < heightMM)
			shiftY = (heightMM - totalHeight) / 2;
		else if (bounds.Bottom + 2 * margin > heightMM)
			shiftY = Math.max(margin - bounds.Top, Math.min(margin, heightMM - margin - bounds.Bottom));

		content.Shift(0, 0, shiftY);
		content.Draw(0, graphics);
	};

	//--------------------------------------------------------export----------------------------------------------------
	AscWord.StyleEditor = StyleEditor;

	StyleEditor.prototype["get_Name"]            = StyleEditor.prototype.GetName;
	StyleEditor.prototype["put_Name"]            = StyleEditor.prototype.SetName;
	StyleEditor.prototype["can_Rename"]          = StyleEditor.prototype.CanRename;
	StyleEditor.prototype["is_NameFree"]         = StyleEditor.prototype.IsNameFree;
	StyleEditor.prototype["is_ParagraphStyle"]   = StyleEditor.prototype.IsParagraphStyle;
	StyleEditor.prototype["get_BasedOn"]         = StyleEditor.prototype.GetBasedOn;
	StyleEditor.prototype["put_BasedOn"]         = StyleEditor.prototype.SetBasedOn;
	StyleEditor.prototype["can_ChangeBasedOn"]   = StyleEditor.prototype.CanChangeBasedOn;
	StyleEditor.prototype["get_BasedOnList"]     = StyleEditor.prototype.GetBasedOnList;
	StyleEditor.prototype["get_Next"]            = StyleEditor.prototype.GetNext;
	StyleEditor.prototype["put_Next"]            = StyleEditor.prototype.SetNext;
	StyleEditor.prototype["get_NextList"]        = StyleEditor.prototype.GetNextList;
	StyleEditor.prototype["get_QFormat"]         = StyleEditor.prototype.GetQFormat;
	StyleEditor.prototype["put_QFormat"]         = StyleEditor.prototype.SetQFormat;
	StyleEditor.prototype["get_TextPr"]          = StyleEditor.prototype.GetTextPr;
	StyleEditor.prototype["put_Bold"]            = StyleEditor.prototype.SetBold;
	StyleEditor.prototype["put_Italic"]          = StyleEditor.prototype.SetItalic;
	StyleEditor.prototype["put_Underline"]       = StyleEditor.prototype.SetUnderline;
	StyleEditor.prototype["put_FontSize"]        = StyleEditor.prototype.SetFontSize;
	StyleEditor.prototype["put_FontFamily"]      = StyleEditor.prototype.SetFontFamily;
	StyleEditor.prototype["put_Color"]           = StyleEditor.prototype.SetColor;
	StyleEditor.prototype["get_ParagraphProps"]  = StyleEditor.prototype.GetParagraphProps;
	StyleEditor.prototype["put_ParagraphProps"]  = StyleEditor.prototype.ApplyParagraphProps;
	StyleEditor.prototype["get_OwnProps"]        = StyleEditor.prototype.GetOwnProps;
	StyleEditor.prototype["drawPreview"]         = StyleEditor.prototype.DrawPreview;

})(window);
