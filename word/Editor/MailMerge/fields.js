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
	 * Calculates the text of the mail merge fields: MERGEFIELD, IF, MERGEREC and MERGESEQ.
	 *
	 * The code of a field is an array. Its items are strings and objects {field : code, text : string}, where an object
	 * is a nested field, and the text is its current result, which is used when the field isn't a mail merge one.
	 *
	 * The record is an object {get : function(name), index : number, number : number, culture : object}. The get function
	 * returns {text : string, type : "s"|"n"|"d", value : number}, or null if there is no such column.
	 */

	const MAX_DEPTH = 20;

	function isSpace(char)
	{
		return " " === char || "\t" === char || "\n" === char || "\r" === char || "\u00A0" === char;
	}
	function isQuote(char)
	{
		return "\"" === char || "\u201C" === char || "\u201D" === char || "\u201E" === char;
	}
	function normalize(text)
	{
		// The same Vietnamese text can be typed with composed and decomposed letters
		return text.normalize ? text.normalize("NFC") : text;
	}

	/**
	 * Splits the code of a field into tokens
	 * @returns {?Array.<{type : string, text : string}>} null if the code has a field with an unknown column
	 */
	function tokenize(code, record, isSplitOperators, depth)
	{
		let tokens  = [];
		let current = null;
		let inQuote = false;

		function append(text)
		{
			if (!current)
			{
				current = {type : "text", text : ""};
				tokens.push(current);
			}
			current.text += text;
		}

		for (let partIndex = 0; partIndex < code.length; ++partIndex)
		{
			let part = code[partIndex];
			if ("string" !== typeof(part))
			{
				let text = evaluate(part.field, record, depth + 1);
				if (null === text)
					return null;

				append(undefined === text ? part.text : text);
				continue;
			}

			for (let pos = 0; pos < part.length; ++pos)
			{
				let char = part[pos];
				let next = part[pos + 1];
				if (inQuote)
				{
					if ("\\" === char && (isQuote(next) || "\\" === next))
					{
						append(next);
						++pos;
					}
					else if (isQuote(char))
					{
						inQuote = false;
						current = null;
					}
					else
					{
						append(char);
					}
				}
				else if (isQuote(char))
				{
					inQuote = true;
					current = null;
					append("");
				}
				else if (isSpace(char))
				{
					current = null;
				}
				else if ("\\" === char && undefined !== next && !isSpace(next))
				{
					tokens.push({type : "switch", text : next.toLowerCase()});
					current = null;
					++pos;
				}
				else if (isSplitOperators && ("=" === char || "<" === char || ">" === char))
				{
					let operator = char;
					if ("=" === next && "=" !== char || "<" === char && ">" === next)
					{
						operator += next;
						++pos;
					}
					tokens.push({type : "operator", text : operator});
					current = null;
				}
				else
				{
					append(char);
				}
			}
		}
		return tokens;
	}

	function getFieldName(code)
	{
		for (let index = 0; index < code.length; ++index)
		{
			if ("string" !== typeof(code[index]))
				return "";

			let text = code[index].trim();
			if (text)
				return text.split(/[\s"\u201C\u201D\\]/)[0].toUpperCase();
		}
		return "";
	}

	/**
	 * @returns {string|null|undefined} null if there is no column for a field, undefined if it isn't a mail merge field
	 */
	function evaluate(code, record, depth)
	{
		depth = depth || 0;
		if (depth > MAX_DEPTH)
			return null;

		switch (getFieldName(code))
		{
			case "MERGEFIELD":
				return evaluateMergeField(tokenize(code, record, false, depth), record);
			case "IF":
				return evaluateIf(tokenize(code, record, true, depth), record);
			case "MERGEREC":
				return applySwitches({text : "" + record.index, type : "n", value : record.index}, tokenize(code, record, false, depth), record);
			case "MERGESEQ":
				return applySwitches({text : "" + record.number, type : "n", value : record.number}, tokenize(code, record, false, depth), record);
			case "NEXT":
				return "";
			case "NEXTIF":
			case "SKIPIF":
				return null === evaluateCondition(tokenize(code, record, true, depth)) ? null : "";
		}
		return undefined;
	}
	/**
	 * @returns {string} "next" if the following fields get values of the next record, "skip" if there is no letter for the record
	 */
	function getRecordAction(code, record)
	{
		switch (getFieldName(code))
		{
			case "NEXT":
				return "next";
			case "NEXTIF":
				return evaluateCondition(tokenize(code, record, true, 0)) ? "next" : "";
			case "SKIPIF":
				return evaluateCondition(tokenize(code, record, true, 0)) ? "skip" : "";
		}
		return "";
	}
	/**
	 * @returns {boolean} the fields of a mail merge, which aren't simple fields of the editor
	 */
	function isComplexFieldCode(text)
	{
		return -1 !== ["IF", "MERGEREC", "MERGESEQ", "NEXT", "NEXTIF", "SKIPIF"].indexOf(getFieldName([text]));
	}
	function evaluateMergeField(tokens, record)
	{
		if (!tokens)
			return null;

		let names = [];
		for (let index = 1; index < tokens.length && "text" === tokens[index].type; ++index)
			names.push(tokens[index].text);

		if (!names.length)
			return null;

		let value = record.get(names[0]);
		if (!value && names.length > 1)
			value = record.get(names.join(" "));

		return value ? applySwitches(value, tokens, record) : null;
	}
	function createReader(tokens)
	{
		let index = 1;
		return {
			readText     : function()
			{
				return index < tokens.length && "text" === tokens[index].type ? tokens[index++].text : "";
			},
			readOperator : function()
			{
				return index < tokens.length && "operator" === tokens[index].type ? tokens[index++].text : null;
			}
		};
	}
	/**
	 * @returns {?boolean} null if the condition is wrong
	 */
	function readCondition(reader)
	{
		let left     = reader.readText();
		let operator = reader.readOperator();
		if (!operator)
			return null;

		return compare(left, operator, reader.readText());
	}
	function evaluateCondition(tokens)
	{
		return tokens ? readCondition(createReader(tokens)) : null;
	}
	function evaluateIf(tokens, record)
	{
		if (!tokens)
			return null;

		let reader    = createReader(tokens);
		let condition = readCondition(reader);
		if (null === condition)
			return null;

		let textTrue  = reader.readText();
		let textFalse = reader.readText();
		return applySwitches({text : condition ? textTrue : textFalse, type : "s"}, tokens, record);
	}

	function compare(left, operator, right)
	{
		left  = normalize(left).trim();
		right = normalize(right).trim();

		let isEqual    = "=" === operator || "<>" === operator;
		let leftNumber  = parseNumber(left);
		let rightNumber = parseNumber(right);
		let result;
		if (null !== leftNumber && null !== rightNumber)
			result = leftNumber - rightNumber;
		else if (isEqual && /[*?]/.test(right))
			result = wildcardToRegExp(right).test(left) ? 0 : 1;
		else
			result = left === right ? 0 : (left < right ? -1 : 1);

		switch (operator)
		{
			case "=": return 0 === result;
			case "<>": return 0 !== result;
			case "<": return result < 0;
			case ">": return result > 0;
			case "<=": return result <= 0;
			case ">=": return result >= 0;
		}
		return false;
	}
	function wildcardToRegExp(text)
	{
		return new RegExp("^" + text.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, "[\\s\\S]*").replace(/\?/g, "[\\s\\S]") + "$");
	}

	/**
	 * Reads numbers like 1234.5, 1,234.5 and 1.234,5
	 */
	function parseNumber(text)
	{
		text = text.trim();
		if (/^[-+]?\d+([.,]\d+)?$/.test(text))
		{
			// '12.500' and '12,500' are thousands, but '0.125' isn't
			if (/^[-+]?[1-9]\d{0,2}[.,]\d{3}$/.test(text))
				return parseFloat(text.replace(/[.,]/, ""));

			return parseFloat(text.replace(",", "."));
		}
		if (/^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(text))
			return parseFloat(text.replace(/,/g, ""));
		if (/^[-+]?\d{1,3}(\.\d{3})+(,\d+)?$/.test(text))
			return parseFloat(text.replace(/\./g, "").replace(",", "."));

		return null;
	}

	/**
	 * @returns {?Date} a date in UTC
	 */
	function serialToDate(serial)
	{
		// 1900 is a leap year in spreadsheets
		if (serial < 60)
			serial += 1;

		return new Date(Math.round((serial - 25569) * 86400) * 1000);
	}
	function parseDate(text)
	{
		let year, month, day, rest;
		let match = /^(\d{4})-(\d{1,2})-(\d{1,2})(.*)$/.exec(text.trim());
		if (match)
		{
			year  = +match[1];
			month = +match[2];
			day   = +match[3];
			rest  = match[4];
		}
		else
		{
			match = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4}|\d{2})(.*)$/.exec(text.trim());
			if (!match)
				return null;

			day   = +match[1];
			month = +match[2];
			year  = +match[3];
			rest  = match[4];
			if (month > 12)
			{
				day   = +match[2];
				month = +match[1];
			}
			if (match[3].length < 3)
				year += year < 30 ? 2000 : 1900;
		}

		let time = /^[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(rest);
		if (rest.trim() && !time)
			return null;

		let date = new Date(Date.UTC(year, month - 1, day, time ? +time[1] : 0, time ? +time[2] : 0, time && time[3] ? +time[3] : 0));
		return date.getUTCMonth() === month - 1 && date.getUTCDate() === day ? date : null;
	}

	function parseDateToSerial(text)
	{
		let date = parseDate(text);
		return date ? date.getTime() / 86400000 + 25569 : null;
	}

	function applySwitches(value, tokens, record)
	{
		if (!tokens)
			return null;

		let text   = value.text;
		let before = "";
		let after  = "";
		for (let index = 1; index < tokens.length; ++index)
		{
			if ("switch" !== tokens[index].type)
				continue;

			let type     = tokens[index].text;
			let argument = tokens[index + 1] && "text" === tokens[index + 1].type ? tokens[index + 1].text : null;
			if (null === argument)
				continue;

			if ("#" === type)
			{
				let number = "n" === value.type ? value.value : parseNumber(text);
				if (null !== number)
					text = formatNumber(number, argument);
			}
			else if ("@" === type)
			{
				let date = "s" !== value.type && text ? serialToDate(value.value) : parseDate(text);
				if (date)
					text = formatDate(date, argument, record.culture);
			}
			else if ("*" === type)
			{
				text = formatCase(text, argument);
			}
			else if ("b" === type)
			{
				before = argument;
			}
			else if ("f" === type)
			{
				after = argument;
			}
		}
		return text ? before + text + after : "";
	}
	function formatCase(text, format)
	{
		switch (format.toUpperCase())
		{
			case "UPPER":
				return text.toUpperCase();
			case "LOWER":
				return text.toLowerCase();
			case "FIRSTCAP":
				return text.charAt(0).toUpperCase() + text.slice(1);
			case "CAPS":
				return text.replace(/(^|\s)(\S)/g, function(match, space, letter)
				{
					return space + letter.toUpperCase();
				});
		}
		return text;
	}
	/**
	 * Formats a number with a picture like '#,##0.00' or '#.##0 "đồng"'. The separators are the same as in the picture.
	 */
	function formatNumber(number, picture)
	{
		let sections = picture.split(";");
		let isSigned = true;
		if (number < 0 && undefined !== sections[1])
		{
			picture  = sections[1];
			isSigned = false;
		}
		else
		{
			picture = 0 === number && undefined !== sections[2] ? sections[2] : sections[0];
		}

		picture = picture.replace(/['"]/g, "");
		let match = /[#0](?:[#0.,]*[#0])?/.exec(picture);
		if (!match)
			return picture;

		let mask      = match[0];
		let lastDot   = mask.lastIndexOf(".");
		let lastComma = mask.lastIndexOf(",");
		let last      = Math.max(lastDot, lastComma);
		let decimal   = "";
		let group     = "";
		if (-1 !== last)
		{
			let char  = mask.charAt(last);
			let other = "." === char ? "," : ".";
			if (-1 !== mask.indexOf(other))
			{
				decimal = char;
				group   = other;
			}
			else if (mask.indexOf(char) !== last || /^##[#0]$/.test(mask.slice(last + 1)))
			{
				group = char;
			}
			else
			{
				decimal = char;
			}
		}

		let decimalMask = decimal ? mask.slice(last + 1) : "";
		let integerMask = (decimal ? mask.slice(0, last) : mask).replace(/[.,]/g, "");

		let parts    = roundNumber(Math.abs(number), decimalMask.length).split(".");
		let fraction = parts[1] || "";
		while (fraction.length && "#" === decimalMask.charAt(fraction.length - 1) && "0" === fraction.charAt(fraction.length - 1))
			fraction = fraction.slice(0, -1);

		let minLength = (integerMask.match(/0/g) || []).length;
		let integer   = "0" === parts[0] ? "" : parts[0];
		while (integer.length < minLength)
			integer = "0" + integer;
		if (group)
			integer = integer.replace(/\B(?=(\d{3})+$)/g, group);

		let result = integer + (fraction ? decimal + fraction : "");
		if (isSigned && number < 0 && /[1-9]/.test(result))
			result = "-" + result;

		return picture.slice(0, match.index) + result + picture.slice(match.index + mask.length);
	}
	function roundNumber(number, digits)
	{
		if (number >= 1e21)
			return number.toLocaleString("en-US", {useGrouping : false});

		// 1.005 is 1.00499999999999989...
		let rounded = Number(Number(number.toPrecision(15) + "e" + digits).toFixed(0) + "e-" + digits);
		if (isNaN(rounded))
			rounded = number;
		return rounded.toFixed(digits);
	}
	function formatDate(date, picture, culture)
	{
		function pad(value, length)
		{
			value = "" + value;
			return value.length < length ? "0" + value : value;
		}

		let hours  = date.getUTCHours();
		let is12   = /am\/pm/i.test(picture);
		let result = "";
		let regExp = /'([^']*)'|am\/pm|d+|M+|y+|h+|H+|m+|s+|[\s\S]/g;
		picture.replace(/am\/pm/i, "am/pm").replace(regExp, function(token, literal)
		{
			let length = token.length;
			if (undefined !== literal)
				result += literal;
			else if ("am/pm" === token)
				result += hours < 12 ? (culture && culture.AMDesignator || "AM") : (culture && culture.PMDesignator || "PM");
			else if ("d" === token[0])
				result += length < 3 || !culture ? pad(date.getUTCDate(), length) : (3 === length ? culture.AbbreviatedDayNames : culture.DayNames)[date.getUTCDay()];
			else if ("M" === token[0])
				result += length < 3 || !culture ? pad(date.getUTCMonth() + 1, length) : (3 === length ? culture.AbbreviatedMonthNames : culture.MonthNames)[date.getUTCMonth()];
			else if ("y" === token[0])
				result += length < 3 ? pad(date.getUTCFullYear() % 100, 2) : date.getUTCFullYear();
			else if ("h" === token[0].toLowerCase())
				result += pad("h" === token[0] && is12 ? (hours % 12 || 12) : hours, length);
			else if ("m" === token[0])
				result += pad(date.getUTCMinutes(), length);
			else if ("s" === token[0])
				result += pad(date.getUTCSeconds(), length);
			else
				result += token;
			return "";
		});
		return result;
	}

	/**
	 * Word replaces spaces and signs in the names of columns with underscores
	 */
	function simplifyName(name)
	{
		return normalize(name).trim().toLowerCase().replace(/[\s!-\/:-@\[-`{-~\u00A0]/g, "_");
	}
	function findColumn(names, name)
	{
		if (-1 !== names.indexOf(name))
			return name;

		let simpleName = simplifyName(name);
		for (let index = 0; index < names.length; ++index)
		{
			if (simplifyName(names[index]) === simpleName)
				return names[index];
		}
		return null;
	}
	function quote(text)
	{
		return "\"" + text.replace(/(["\u201C\u201D\u201E\\])/g, "\\$1") + "\"";
	}
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].MailMergeFields = {
		evaluate           : evaluate,
		getFieldName       : getFieldName,
		getRecordAction    : getRecordAction,
		isComplexFieldCode : isComplexFieldCode,
		findColumn         : findColumn,
		parseNumber        : parseNumber,
		parseDateToSerial  : parseDateToSerial,
		quote              : quote
	};

})(window);
