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
	 * Mail merge in a document. In addition to the simple fields (ParaField), which are inserted by the editor, it works with
	 * the complex ones, which are created by Word: nested fields, conditions and formats of values.
	 *
	 * The methods of CDocument below replace the ones from Document.js.
	 */
	const CDocument = AscWord.CDocument;

	function isCodeChar(item)
	{
		return item.IsInstrText() || item.IsText() || item.IsSpace();
	}
	function getItemText(item)
	{
		return item.IsInstrText() ? item.GetValue() : String.fromCodePoint(item.GetCodePoint());
	}

	/**
	 * A complex field. It doesn't depend on recalculation, because a merged document isn't recalculated
	 */
	function MergeComplexField(paragraph, run)
	{
		this.code         = [];   // see AscWord.MailMergeFields
		this.text         = "";
		this.paragraphs   = [paragraph];
		this.allItems     = [];
		this.resultItems  = [];
		this.children     = [];
		this.isCode       = true;
		this.codeRun      = null;
		this.beginRun     = run;
		this.separateItem = null;
		this.separateRun  = null;
		this.endItem      = null;
		this.endRun       = null;
	}
	MergeComplexField.prototype.addText = function(text)
	{
		if (!this.isCode)
			this.text += text;
		else if ("string" === typeof(this.code[this.code.length - 1]))
			this.code[this.code.length - 1] += text;
		else
			this.code.push(text);
	};
	MergeComplexField.prototype.addItem = function(item, run, isInSimpleField)
	{
		let element = {item : item, run : run, isInSimpleField : isInSimpleField};
		this.allItems.push(element);
		if (!this.isCode)
			this.resultItems.push(element);
	};
	MergeComplexField.prototype.addParagraph = function(paragraph)
	{
		if (paragraph === this.paragraphs[this.paragraphs.length - 1])
			return;

		this.paragraphs.push(paragraph);
		this.addText("\n");
	};
	MergeComplexField.prototype.getTextRun = function()
	{
		for (let index = 0; index < this.resultItems.length; ++index)
		{
			if (this.resultItems[index].item.IsText() && !this.resultItems[index].isInSimpleField)
				return this.resultItems[index].run;
		}
		return null;
	};

	/**
	 * A merge field of the editor
	 */
	function MergeSimpleField(field)
	{
		this.simpleField = field;
		this.code        = ["MERGEFIELD " + field.Arguments.map(AscWord.MailMergeFields.quote).join(" ") + " " + (field.Switches || []).join(" ")];
		this.children    = [];
	}
	function getSimpleFieldsOfRuns(paragraph)
	{
		let result = new Map();
		(function check(container, field)
		{
			container.Content.forEach(function(element)
			{
				if (element instanceof ParaField && AscWord.fieldtype_MERGEFIELD === element.Get_FieldType())
					check(element, field || element);
				else if (element instanceof AscWord.Run)
					field && result.set(element, field);
				else if (Array.isArray(element.Content))
					check(element, field);
			});
		})(paragraph, null);
		return result;
	}

	/**
	 * @returns {Array.<MergeComplexField | MergeSimpleField>} the fields of the top level in the order of the document
	 */
	function collectComplexFields(paragraphs)
	{
		let stacks = new Map();
		let result = [];
		paragraphs.forEach(function(paragraph)
		{
			let parent = paragraph.GetParent();
			if (!stacks.has(parent))
				stacks.set(parent, []);

			let stack = stacks.get(parent);
			stack.forEach(function(field)
			{
				field.addParagraph(paragraph);
			});

			let simpleFields = getSimpleFieldsOfRuns(paragraph);
			let simpleField  = null;
			let simplePart   = null;
			paragraph.CheckRunContent(function(run)
			{
				if (simpleFields.has(run))
				{
					let parentField = stack[stack.length - 1];
					if (!simpleField || simpleField.simpleField !== simpleFields.get(run))
					{
						simpleField = new MergeSimpleField(simpleFields.get(run));
						simplePart  = {field : simpleField.code, text : ""};
						if (!parentField)
							result.push(simpleField);
						else
							parentField.children.push(simpleField);

						if (parentField && parentField.isCode)
							parentField.code.push(simplePart);
					}
					run.Content.forEach(function(item)
					{
						let text = isCodeChar(item) ? getItemText(item) : "";
						simplePart.text += text;
						if (parentField && !parentField.isCode)
							parentField.text += text;

						stack.forEach(function(field)
						{
							field.addItem(item, run, true);
						});
					});
					return false;
				}

				for (let pos = 0; pos < run.Content.length; ++pos)
				{
					let item = run.Content[pos];
					if (item.IsFieldChar() && item.IsBegin())
						stack.push(new MergeComplexField(paragraph, run));

					let field = stack[stack.length - 1];
					if (!field)
						continue;

					if (item.IsFieldChar() && item.IsSeparate())
					{
						field.separateItem = item;
						field.separateRun  = run;
					}
					stack.forEach(function(field)
					{
						field.addItem(item, run);
					});

					if (!item.IsFieldChar())
					{
						if (isCodeChar(item))
						{
							field.addText(getItemText(item));
							if (field.isCode && !field.codeRun && !item.IsSpace())
								field.codeRun = run;
						}
					}
					else if (item.IsSeparate())
					{
						field.isCode = false;
					}
					else if (item.IsEnd())
					{
						field.endItem = item;
						field.endRun  = run;
						// The end isn't a part of the result
						if (!field.isCode)
							field.resultItems.pop();

						stack.pop();
						let parentField = stack[stack.length - 1];
						if (!parentField)
						{
							result.push(field);
						}
						else
						{
							parentField.children.push(field);
							if (parentField.isCode)
								parentField.code.push({field : field.code, text : field.text});
							else
								parentField.text += field.text;
						}
					}
				}
				return false;
			});
		});
		return result;
	}

	/**
	 * Gives records to the fields of a letter. The fields NEXT and NEXTIF move it to the next record
	 * @param {AscWord.CDocument} logicDocument
	 * @param {number} index of the first record
	 * @param {number} endIndex of the last possible record, the values after it are empty
	 * @param {number} number of the first record in the result of the merge
	 */
	function RecordCursor(logicDocument, index, endIndex, number)
	{
		this.logicDocument = logicDocument;
		this.index         = index;
		this.endIndex      = endIndex;
		this.number        = number;
		this.isPreview     = false;
		this.isSkipped     = false;
		this.record        = null;
	}
	RecordCursor.prototype.getRecord = function()
	{
		if (!this.record)
			this.record = this.logicDocument.GetMailMergeRecord(this.index <= this.endIndex ? this.index : -1, this.number);
		return this.record;
	};
	RecordCursor.prototype.applyAction = function(action)
	{
		if ("next" === action)
		{
			++this.index;
			++this.number;
			this.record = null;
		}
		else if ("skip" === action && !this.isPreview)
		{
			this.isSkipped = true;
		}
	};

	/**
	 * Calls the function for the fields whose value is known. Merge fields can be nested in the other fields, such as HYPERLINK
	 */
	function forEachMergeField(fields, cursor, callback)
	{
		fields.forEach(function(field)
		{
			if (cursor.isSkipped)
				return;

			let record = cursor.getRecord();
			let value  = AscWord.MailMergeFields.evaluate(field.code, record);
			if (undefined === value)
				return forEachMergeField(field.children, cursor, callback);

			if (null !== value)
				callback(field, value);

			cursor.applyAction(AscWord.MailMergeFields.getRecordAction(field.code, record));
		});
	}
	/**
	 * The simple fields inside the code of a complex one
	 */
	function forEachNestedSimpleField(field, callback)
	{
		field.children.forEach(function(child)
		{
			child.simpleField ? callback(child.simpleField) : forEachNestedSimpleField(child, callback);
		});
	}
	function removeItems(items)
	{
		let runs = new Map();
		items.forEach(function(element)
		{
			if (!runs.has(element.run))
				runs.set(element.run, new Set());
			runs.get(element.run).add(element.item);
		});
		runs.forEach(function(removed, run)
		{
			setRunContent(run, run.Content.filter(function(item)
			{
				return !removed.has(item);
			}));
		});
	}
	function setRunContent(run, content)
	{
		run.Content = content;
		run.State.ContentPos       = Math.min(run.State.ContentPos, content.length);
		run.State.Selection.Use      = false;
		run.State.Selection.StartPos = 0;
		run.State.Selection.EndPos   = 0;
		run.RecalcMeasure();
		run.OnContentChange();
	}
	/**
	 * Places a value of a field. The position is found before the items are removed.
	 */
	function replaceWithText(field, items, value)
	{
		let run = field.getTextRun();
		let pos;
		if (run)
		{
			pos = run.Content.indexOf(items.find(function(element)
			{
				return element.run === run;
			}).item);
		}
		else if (items === field.allItems)
		{
			run = field.codeRun || field.beginRun;
			pos = run.Content.indexOf(items.find(function(element)
			{
				return element.run === run;
			}).item);
		}
		else if (field.separateItem)
		{
			run = field.separateRun;
			pos = run.Content.indexOf(field.separateItem) + 1;
		}
		else
		{
			run = field.endRun;
			pos = run.Content.indexOf(field.endItem) + 1;
		}

		removeItems(items);
		run.AddText(value, pos);
	}

	function forEachSimpleField(fieldsManager, callback)
	{
		for (let name in fieldsManager.m_oMailMergeFields)
		{
			fieldsManager.m_oMailMergeFields[name].forEach(callback);
		}
	}
	//------------------------------------------------------------------------------------------------------------------
	// CDocument
	//------------------------------------------------------------------------------------------------------------------
	const startMailMerge = CDocument.prototype.Start_MailMerge;
	CDocument.prototype.Start_MailMerge = function(MailMergeMap, arrFields)
	{
		this.MailMergeCells = null;
		startMailMerge.apply(this, arguments);
	};
	/**
	 * Sets numbers and dates of the list. Without them formats are applied to texts
	 * @param {?Array.<Array>} cells - see AscWord.MailMergeList, rows without the header
	 */
	CDocument.prototype.SetMailMergeCells = function(cells)
	{
		this.MailMergeCells = cells;
	};
	CDocument.prototype.Get_MailMergeFieldsNameList = function()
	{
		return this.MailMergeFields.slice();
	};
	CDocument.prototype.GetMailMergeCulture = function()
	{
		return AscCommon.g_aCultureInfos[this.MailMergeLcid] || AscCommon.g_oDefaultCultureInfo;
	};
	/**
	 * The values are empty if there is no record with this index
	 */
	CDocument.prototype.GetMailMergeRecord = function(index, number)
	{
		let names = this.MailMergeFields;
		let row   = this.MailMergeMap[index] || {};
		let cells = this.MailMergeCells ? this.MailMergeCells[index] : null;
		return {
			index   : index + 1,
			number  : undefined !== number ? number : index + 1,
			culture : this.GetMailMergeCulture(),
			get     : function(fieldName)
			{
				let name = AscWord.MailMergeFields.findColumn(names, fieldName);
				if (null === name)
					return null;

				let text = undefined === row[name] || null === row[name] ? "" : "" + row[name];
				let cell = cells ? cells[names.indexOf(name)] : null;
				return cell && cell.text === text ? cell : {text : text, type : "s", value : 0};
			}
		};
	};
	CDocument.prototype.Preview_MailMergeResult = function(Index)
	{
		if (null === this.MailMergeMap || !this.MailMergeMap[Index])
			return;

		if (true !== this.MailMergePreview)
		{
			this.MailMergePreview = true;
			this.RemoveSelection();
			AscCommon.CollaborativeEditing.Set_GlobalLock(true);
		}

		this.restoreMailMergeRuns();

		let logicDocument = this;
		let usedFields    = new Set();
		function mapSimpleField(field, value)
		{
			usedFields.add(field);
			field.Map_MailMerge(value);
		}
		function createCursor()
		{
			let cursor = new RecordCursor(logicDocument, Index, logicDocument.MailMergeMap.length - 1, Index + 1);
			cursor.isPreview = true;
			return cursor;
		}

		let runs = this.MailMergeRuns = new Map();
		function saveRun(element)
		{
			if (!runs.has(element.run))
				runs.set(element.run, element.run.Content.slice());
		}

		AscCommon.History.TurnOff();
		try
		{
			// The fields in headers don't change a record of the text
			[this.SectionsInfo.GetAllParagraphs({All : true}, []), this.GetMailMergeBodyParagraphs()].forEach(function(paragraphs)
			{
				forEachMergeField(collectComplexFields(paragraphs), createCursor(), function(field, value)
				{
					if (field.simpleField)
						return mapSimpleField(field.simpleField, value);

					field.allItems.forEach(saveRun);
					replaceWithText(field, field.resultItems, value);
				});
			});

			// Unknown columns and the fields outside of the text
			forEachSimpleField(this.FieldsManager, function(field)
			{
				if (usedFields.has(field))
					return;

				let value = AscWord.MailMergeFields.evaluate(new MergeSimpleField(field).code, createCursor().getRecord());
				field.Map_MailMerge(null === value ? "«" + field.Arguments[0] + "»" : value);
			});
		}
		finally
		{
			AscCommon.History.TurnOn();
		}

		this.RecalculateFromStart(true);
		this.Api.sync_PreviewMailMergeResult(Index);
	};
	CDocument.prototype.GetMailMergeBodyParagraphs = function()
	{
		return getElementsParagraphs(this.Content);
	};
	/**
	 * Finds records of letters: some of them are skipped by SKIPIF, and some are in the same letter because of NEXT
	 * @returns {Array.<{index : number, number : number}>}
	 */
	CDocument.prototype.GetMailMergeLetters = function(startIndex, endIndex)
	{
		let fields = collectComplexFields(this.GetMailMergeBodyParagraphs());
		let result = [];
		let number = 1;
		for (let index = startIndex; index <= endIndex;)
		{
			let cursor = new RecordCursor(this, index, endIndex, number);
			forEachMergeField(fields, cursor, function(){});
			if (!cursor.isSkipped)
			{
				result.push({index : index, number : number});
				number = cursor.number + 1;
			}
			index = cursor.index + 1;
		}
		return result;
	};
	CDocument.prototype.restoreMailMergeRuns = function()
	{
		if (!this.MailMergeRuns)
			return;

		AscCommon.History.TurnOff();
		this.MailMergeRuns.forEach(function(content, run)
		{
			setRunContent(run, content);
		});
		AscCommon.History.TurnOn();
		this.MailMergeRuns = null;
	};
	const endPreviewMailMergeResult = CDocument.prototype.EndPreview_MailMergeResult;
	CDocument.prototype.EndPreview_MailMergeResult = function()
	{
		this.restoreMailMergeRuns();
		endPreviewMailMergeResult.apply(this, arguments);
	};
	/**
	 * Names of the fields in the document, which aren't in the list of recipients
	 * @returns {string[]}
	 */
	CDocument.prototype.GetUnknownMailMergeFields = function()
	{
		let names  = this.MailMergeFields;
		let result = [];
		function check(name)
		{
			if (undefined !== name && null === AscWord.MailMergeFields.findColumn(names, name) && -1 === result.indexOf(name))
				result.push(name);
		}
		function checkCode(code)
		{
			if ("MERGEFIELD" === AscWord.MailMergeFields.getFieldName(code))
			{
				AscWord.MailMergeFields.evaluate(code, {index : 1, number : 1, get : function(name)
				{
					// The whole name can be without quotes. In this case the function is called twice
					lastName = name;
					return null !== AscWord.MailMergeFields.findColumn(names, name) ? {text : "", type : "s", value : 0} : null;
				}});
				check(lastName);
			}
			code.forEach(function(part)
			{
				if ("string" !== typeof(part))
					checkCode(part.field);
			});
		}

		let lastName;
		forEachSimpleField(this.FieldsManager, function(field)
		{
			if (field.IsUseInDocument())
				check(field.Arguments[0]);
		});

		(function checkFields(fields)
		{
			fields.forEach(function(field)
			{
				if (undefined === AscWord.MailMergeFields.evaluate(field.code, {index : 1, number : 1, get : function(){return null;}}))
					checkFields(field.children);
				else
					checkCode(field.code);
			});
		})(collectComplexFields(this.GetAllParagraphs({All : true})));
		return result;
	};
	CDocument.prototype.Add_MailMergeField = function(Name)
	{
		if (this.IsSelectionLocked(AscCommon.changestype_Paragraph_Content))
			return;

		this.StartAction(AscDFH.historydescription_Document_AddMailMergeField);

		let run    = new AscWord.Run();
		let textPr = this.GetDirectTextPr();
		run.AddText("«" + Name + "»");
		if (textPr)
			run.SetPr(textPr.Copy());

		let field = new ParaField(AscWord.fieldtype_MERGEFIELD, [Name], []);
		field.Add_ToContent(0, run);

		this.Register_Field(field);
		this.AddToParagraph(field);
		this.UpdateInterface();
		this.FinalizeAction();
	};
	/**
	 * Adds a field { IF { MERGEFIELD name } = "value" "textTrue" "textFalse" }
	 */
	CDocument.prototype.AddMailMergeCondition = function(name, operator, value, textTrue, textFalse)
	{
		if (this.IsSelectionLocked(AscCommon.changestype_Paragraph_Content))
			return;

		let paragraph = this.GetCurrentParagraph(false, false, {ReplacePlaceHolder : true});
		if (!paragraph)
			return;

		this.StartAction(AscDFH.historydescription_Document_AddMailMergeField);

		if (this.IsTextSelectionUse())
			this.RemoveBeforePaste();
		paragraph = this.GetCurrentParagraph(false, false, {ReplacePlaceHolder : true}) || paragraph;

		let logicDocument = this;
		let directTextPr  = this.GetDirectTextPr();
		function addRun(fill)
		{
			let run = new AscWord.Run();
			fill(run);
			if (directTextPr)
				run.SetPr(directTextPr.Copy());
			paragraph.Add(run);
		}
		function addChar(type)
		{
			addRun(function(run)
			{
				let char = new ParaFieldChar(type, logicDocument);
				run.AddToContent(-1, char);
				char.SetRun(run);
			});
		}
		function addCode(text)
		{
			addRun(function(run)
			{
				run.AddInstrText(text);
			});
		}
		function addText(text)
		{
			addRun(function(run)
			{
				run.AddText(text);
			});
		}

		let quote = AscWord.MailMergeFields.quote;
		addChar(fldchartype_Begin);
		addCode(" IF ");
		addChar(fldchartype_Begin);
		addCode(" MERGEFIELD " + quote(name) + " ");
		addChar(fldchartype_Separate);
		addText("«" + name + "»");
		addChar(fldchartype_End);
		addCode(" " + operator + " " + quote(value) + " " + quote(textTrue) + " " + quote(textFalse) + " ");
		addChar(fldchartype_Separate);
		addText(textTrue || textFalse || "«" + name + "»");
		addChar(fldchartype_End);

		this.Recalculate();
		this.UpdateInterface();
		this.UpdateSelection();
		this.FinalizeAction();
	};
	function getHeaderParagraphs(sections)
	{
		let paragraphs = [];
		sections.forEach(function(sectPr)
		{
			sectPr.GetAllHdrFtrs().forEach(function(hdrFtr)
			{
				hdrFtr.GetAllParagraphs({All : true}, paragraphs);
			});
		});
		return paragraphs;
	}
	function getElementsParagraphs(elements)
	{
		let paragraphs = [];
		elements.forEach(function(element)
		{
			element.GetAllParagraphs({All : true}, paragraphs);
		});
		return paragraphs;
	}
	CDocument.prototype.Get_MailMergedDocument = function(_nStartIndex, _nEndIndex)
	{
		if (null === this.MailMergeMap)
			return null;

		let lastIndex  = this.MailMergeMap.length - 1;
		let startIndex = undefined !== _nStartIndex ? Math.max(0, _nStartIndex) : 0;
		let endIndex   = undefined !== _nEndIndex ? Math.min(_nEndIndex, lastIndex) : lastIndex;
		let letters    = startIndex <= endIndex ? this.GetMailMergeLetters(startIndex, endIndex) : [];
		if (!letters.length)
			return null;

		this.Api.macroRecorder.stop();

		AscCommon.History.TurnOff();
		AscCommon.g_oTableId.TurnOff();

		let fieldsManager  = this.FieldsManager;
		let changedStyles  = Object.assign({}, this.ChangedStyles);
		let mergedDocument = null;
		try
		{
			mergedDocument = this.createMailMergedDocument(letters, endIndex);
		}
		finally
		{
			this.FieldsManager   = fieldsManager;
			this.ChangedStyles   = changedStyles;
			this.ForceCopySectPr = false;
			AscCommon.History.Document = this;
			AscCommon.g_oTableId.TurnOn();
			AscCommon.History.TurnOn();
		}
		return mergedDocument;
	};
	CDocument.prototype.createMailMergedDocument = function(letters, endIndex)
	{
		let logicDocument = new CDocument(undefined, false);
		AscCommon.History.Document = this;

		// The styles are only written to a file. Styles.Copy() loses the default styles and doubles the built-in ones
		logicDocument.Styles = this.Styles;
		logicDocument.Numbering.Clear();
		// The styles refer to these numberings too. They still belong to the main document
		Object.assign(logicDocument.Numbering.AbstractNum, this.Numbering.AbstractNum);
		Object.assign(logicDocument.Numbering.Num, this.Numbering.Num);
		logicDocument.DrawingDocument = this.DrawingDocument;
		logicDocument.theme        = this.theme.createDuplicate();
		logicDocument.clrSchemeMap = this.clrSchemeMap.createDuplicate();
		logicDocument.Background   = this.Background.copy();

		// The result isn't protected
		logicDocument.Settings = Object.create(this.Settings);
		logicDocument.Settings.DocumentProtection = null;
		logicDocument.Settings.WriteProtection    = null;

		this.ForceCopySectPr = true;

		let content = [];
		letters.forEach(function(letter, letterIndex)
		{
			let isLast = letterIndex === letters.length - 1;

			// The fields are registered in the main document while they are copied
			this.FieldsManager = new this.FieldsManager.constructor();

			let sections = [];
			let elements = this.Content.map(function(element)
			{
				let copy   = element.Copy(logicDocument, this.DrawingDocument);
				let sectPr = element.IsParagraph() ? element.Get_SectionPr() : null;
				if (sectPr)
				{
					let newSectPr = new AscWord.SectPr(logicDocument);
					newSectPr.Copy(sectPr, true);
					copy.Set_SectionPr(newSectPr, false);
					sections.push(newSectPr);
				}
				return copy;
			}, this);

			// The last section of a record is described in its last paragraph, and of the last record in the document
			let lastSectPr = isLast ? logicDocument.SectPr : new AscWord.SectPr(logicDocument);
			lastSectPr.Copy(this.SectPr, true);
			sections.push(lastSectPr);
			if (!isLast)
			{
				let lastElement = elements[elements.length - 1];
				if (!lastElement || !lastElement.IsParagraph() || lastElement.Get_SectionPr())
				{
					lastElement = new AscWord.Paragraph();
					elements.push(lastElement);
				}
				lastElement.Set_SectionPr(lastSectPr, false);
			}

			// Every record starts from a new page with the first number
			let firstSectPr = sections[0];
			if (c_oAscSectionBreakType.OddPage !== firstSectPr.Get_Type() && c_oAscSectionBreakType.EvenPage !== firstSectPr.Get_Type())
				firstSectPr.Set_Type(c_oAscSectionBreakType.NextPage);
			if (-1 === firstSectPr.PageNumType.Start)
				firstSectPr.SetPageNumStart(1);

			if (letterIndex > 0)
				this.restartMailMergeNumbering(elements, sections, logicDocument);

			let removed = this.fillMailMergeRecord(elements, sections, letter, endIndex);
			elements.forEach(function(element)
			{
				if (!removed.has(element))
					content.push(element);
			});
		}, this);

		logicDocument.Content = content;
		content.forEach(function(element, index)
		{
			element.Prev   = content[index - 1] || null;
			element.Next   = content[index + 1] || null;
			element.Parent = logicDocument;
		});
		return logicDocument;
	};
	/**
	 * Numbered lists of every record start from the beginning
	 */
	CDocument.prototype.restartMailMergeNumbering = function(elements, sections, logicDocument)
	{
		let numbering = logicDocument.GetNumbering();
		let newNums   = {};
		let restarted = {};
		function getRestartedNum(num)
		{
			let numId = num.GetId();
			if (!newNums[numId])
			{
				// The numberings with a common abstract numbering continue each other
				let abstractNumId = num.GetAbstractNumId();
				let isFirst       = !restarted[abstractNumId];
				restarted[abstractNumId] = true;

				let newNum = new AscWord.CNum(numbering, abstractNumId);
				for (let iLvl = 0; iLvl < 9; ++iLvl)
				{
					let lvlOverride = num.LvlOverride[iLvl];
					let overrideLvl = lvlOverride ? lvlOverride.GetLvl() : null;
					let start       = num.GetStartOverride(iLvl);
					newNum.SetLvlOverride(overrideLvl ? overrideLvl.Copy() : undefined, iLvl, -1 === start && isFirst ? num.GetLvl(iLvl).GetStart() : start);
				}
				newNums[numId] = newNum;
				numbering.AppendNums({[newNum.GetId()] : newNum});
			}
			return newNums[numId];
		}

		elements.forEach(function(element)
		{
			element.Parent = logicDocument;
		});
		getHeaderParagraphs(sections).concat(getElementsParagraphs(elements)).forEach(function(paragraph)
		{
			let numPr = paragraph.GetNumPr();
			let num   = numPr ? numbering.GetNum(numPr.NumId) : null;
			if (!num || !num.GetLvl(numPr.Lvl || 0).IsNumbered())
				return;

			// A numbering from a style doesn't change indents of the style, but a direct one does
			if (!paragraph.Pr.NumPr || undefined === paragraph.Pr.NumPr.NumId)
				paragraph.Pr.Ind = paragraph.Get_CompiledPr2(false).ParaPr.Ind.Copy();

			paragraph.Pr.NumPr = new AscWord.NumPr(getRestartedNum(num).GetId(), numPr.Lvl || 0);
			paragraph.RecalcCompiledPr();
		});
	};
	/**
	 * Replaces the fields of a copy with values
	 * @returns {Set} paragraphs, which were inside a field and aren't needed anymore
	 */
	CDocument.prototype.fillMailMergeRecord = function(elements, sections, letter, endIndex)
	{
		let logicDocument = this;
		let usedFields    = new Set();
		let removed       = new Set();
		function replaceSimpleField(field, value)
		{
			usedFields.add(field);
			field.Replace_MailMerge(value);
		}
		function createCursor()
		{
			return new RecordCursor(logicDocument, letter.index, endIndex, letter.number);
		}

		// The fields in headers don't change a record of the text
		[getHeaderParagraphs(sections), getElementsParagraphs(elements)].forEach(function(paragraphs)
		{
			forEachMergeField(collectComplexFields(paragraphs), createCursor(), function(field, value)
			{
				if (field.simpleField)
					return replaceSimpleField(field.simpleField, value);

				replaceWithText(field, field.allItems, value);
				forEachNestedSimpleField(field, function(simpleField)
				{
					replaceSimpleField(simpleField, "");
				});
				for (let index = 1; index < field.paragraphs.length; ++index)
				{
					let paragraph = field.paragraphs[index];
					if (paragraph.IsEmpty() && !paragraph.Get_SectionPr())
						removed.add(paragraph);
				}
			});
		});

		// The fields outside of the text
		forEachSimpleField(this.FieldsManager, function(field)
		{
			if (usedFields.has(field))
				return;

			let value = AscWord.MailMergeFields.evaluate(new MergeSimpleField(field).code, createCursor().getRecord());
			if (null !== value)
				field.Replace_MailMerge(value);
		});
		return removed;
	};

})(window);
