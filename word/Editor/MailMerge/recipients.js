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
	 * Filters, sorts and excludes recipients of a list.
	 *
	 * A view is an object
	 * {
	 *   conditions : [{name : string, operator : string, value : string}],
	 *   isAny      : boolean, one of the conditions is enough
	 *   sort       : [{name : string, isDescending : boolean}],
	 *   excluded   : string[] keys of rows, see getRowKeys
	 * }
	 * Operators: = <> < > <= >= contains notContains empty notEmpty
	 */

	/**
	 * Keys don't depend on an order of rows in a file, and don't show private data of recipients, because they are saved in
	 * a document
	 * @param {Array.<Array>} rows cells of AscWord.MailMergeList without the header
	 * @returns {string[]}
	 */
	function getRowKeys(rows)
	{
		let counts = {};
		return rows.map(function(row)
		{
			let hash1 = 0x811c9dc5;
			let hash2 = 5381;
			row.forEach(function(cell)
			{
				let text = cell.text + "\u0001";
				for (let index = 0; index < text.length; ++index)
				{
					let code = text.charCodeAt(index);
					hash1 = Math.imul(hash1 ^ code, 0x01000193) >>> 0;
					hash2 = (Math.imul(hash2, 33) + code) >>> 0;
				}
			});

			// The same rows have different keys
			let key = hash1.toString(36) + hash2.toString(36);
			counts[key] = (counts[key] || 0) + 1;
			return counts[key] > 1 ? key + "-" + counts[key] : key;
		});
	}

	function simplifyText(text)
	{
		return text.normalize("NFC").trim().toLowerCase();
	}
	function isEmpty(cell)
	{
		return !cell || "" === cell.text.trim();
	}
	/**
	 * @returns {?number} null if the value can't be compared with the cell as a number or a date
	 */
	function getNumericValue(cell, value)
	{
		if ("d" === cell.type)
			return AscWord.MailMergeFields.parseDateToSerial(value);
		if ("n" === cell.type)
			return AscWord.MailMergeFields.parseNumber(value);
		return null;
	}
	function checkCondition(cell, condition)
	{
		let operator = condition.operator;
		if ("empty" === operator || "notEmpty" === operator)
			return isEmpty(cell) === ("empty" === operator);

		let text  = simplifyText(cell ? cell.text : "");
		let value = simplifyText(condition.value);
		if ("contains" === operator || "notContains" === operator)
			return (-1 !== text.indexOf(value)) === ("contains" === operator);

		let result;
		let number = cell ? getNumericValue(cell, condition.value) : null;
		if (null !== number)
		{
			result = cell.value - number;
		}
		else
		{
			let textNumber  = AscWord.MailMergeFields.parseNumber(text);
			let valueNumber = AscWord.MailMergeFields.parseNumber(value);
			if ("=" === operator || "<>" === operator || null === textNumber || null === valueNumber)
				result = text === value ? 0 : compareTexts(text, value);
			else
				result = textNumber - valueNumber;
		}

		switch (operator)
		{
			case "=": return 0 === result;
			case "<>": return 0 !== result;
		}

		// An empty cell is neither less nor greater
		if (isEmpty(cell))
			return false;

		switch (operator)
		{
			case "<": return result < 0;
			case ">": return result > 0;
			case "<=": return result <= 0;
			case ">=": return result >= 0;
		}
		return true;
	}

	let collator = null;
	function compareTexts(text1, text2)
	{
		if (!collator)
			collator = new Intl.Collator("vi", {numeric : true});
		return collator.compare(text1, text2);
	}
	function compareCells(cell1, cell2)
	{
		let isNumber1 = "s" !== cell1.type;
		let isNumber2 = "s" !== cell2.type;
		if (isNumber1 && isNumber2)
			return cell1.value - cell2.value;
		if (isNumber1 !== isNumber2)
			return isNumber1 ? -1 : 1;
		return compareTexts(cell1.text, cell2.text);
	}

	/**
	 * Filters and sorts rows. The excluded ones are in the result
	 * @param {string[]} names
	 * @param {Array.<Array>} rows
	 * @param {object} view
	 * @returns {number[]} indexes of rows
	 */
	function select(names, rows, view)
	{
		let conditions = view.conditions.filter(function(condition)
		{
			return -1 !== names.indexOf(condition.name);
		});
		let sort = view.sort.filter(function(item)
		{
			return -1 !== names.indexOf(item.name);
		});

		let result = [];
		rows.forEach(function(row, index)
		{
			function check(condition)
			{
				return checkCondition(row[names.indexOf(condition.name)], condition);
			}
			if (!conditions.length || (view.isAny ? conditions.some(check) : conditions.every(check)))
				result.push(index);
		});

		if (sort.length)
		{
			result.sort(function(index1, index2)
			{
				for (let index = 0; index < sort.length; ++index)
				{
					let column = names.indexOf(sort[index].name);
					let cell1  = rows[index1][column];
					let cell2  = rows[index2][column];

					// Empty cells are always in the end
					let result = isEmpty(cell1) - isEmpty(cell2);
					if (!result && !isEmpty(cell1))
						result = sort[index].isDescending ? compareCells(cell2, cell1) : compareCells(cell1, cell2);
					if (result)
						return result;
				}
				return index1 - index2;
			});
		}
		return result;
	}
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].MailMergeRecipients = {
		getRowKeys : getRowKeys,
		select     : select
	};

})(window);
