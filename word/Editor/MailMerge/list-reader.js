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
	 * Reads lists of recipients from .xlsx and .csv files without a server.
	 *
	 * A cell is an object {text : string, type : "s"|"n"|"d", value : number}, where the text is the same as
	 * in a spreadsheet editor, and the value is a number of a cell with a number or a date.
	 */

	const HEADER_SEARCH_ROWS = 20;
	const VIETNAMESE_LCID    = 1066;

	const BUILT_IN_FORMATS = {
		1 : "0", 2 : "0.00", 3 : "#,##0", 4 : "#,##0.00", 9 : "0%", 10 : "0.00%", 11 : "0.00E+00", 12 : "# ?/?", 13 : "# ??/??",
		14 : "m/d/yyyy", 15 : "d-mmm-yy", 16 : "d-mmm", 17 : "mmm-yy", 18 : "h:mm AM/PM", 19 : "h:mm:ss AM/PM", 20 : "h:mm", 21 : "h:mm:ss",
		22 : "m/d/yyyy h:mm", 37 : "#,##0;-#,##0", 38 : "#,##0;-#,##0", 39 : "#,##0.00;-#,##0.00", 40 : "#,##0.00;-#,##0.00",
		45 : "mm:ss", 46 : "[h]:mm:ss", 47 : "mm:ss.0", 48 : "##0.0E+0", 49 : "@"
	};

	function textCell(text)
	{
		return {text : text, type : "s", value : 0};
	}
	function getChildren(node, name)
	{
		let result = [];
		for (let child = node ? node.firstChild : null; child; child = child.nextSibling)
		{
			if (1 === child.nodeType && name === child.localName)
				result.push(child);
		}
		return result;
	}
	function getChild(node, name)
	{
		return getChildren(node, name)[0] || null;
	}
	function getRichText(node)
	{
		let text = "";
		for (let child = node ? node.firstChild : null; child; child = child.nextSibling)
		{
			// Phonetic runs (rPh) aren't a part of the text
			if ("t" === child.localName)
				text += child.textContent;
			else if ("r" === child.localName)
				text += getRichText(child);
		}
		return text.replace(/_x([0-9A-Fa-f]{4})_/g, function(match, code)
		{
			return String.fromCharCode(parseInt(code, 16));
		});
	}
	function getAttribute(node, name)
	{
		// Attributes like r:id, whose prefix can be any
		for (let index = 0; index < node.attributes.length; ++index)
		{
			if (name === node.attributes[index].localName && node.attributes[index].prefix)
				return node.attributes[index].value;
		}
		return null;
	}
	function getColumn(reference)
	{
		let column = 0;
		for (let index = 0; index < reference.length; ++index)
		{
			let code = reference.toUpperCase().charCodeAt(index) - 64;
			if (code < 1 || code > 26)
				break;
			column = column * 26 + code;
		}
		return column - 1;
	}
	function isDateFormat(format)
	{
		let clean = format.split(";")[0].replace(/"[^"]*"|\\.|_.|\*./g, "").replace(/\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, "");
		return !/general/i.test(clean) && /[dmyhs]/i.test(clean);
	}

	/**
	 * @param {Uint8Array} data
	 * @param {number} lcid
	 */
	function readXlsx(data, lcid)
	{
		let zip = new AscCommon.ZLib();
		if (!zip.open(data))
			return null;

		function readXml(path)
		{
			path = path.replace(/^\//, "");
			if (-1 === zip.files.indexOf(path))
				return null;

			let xml = new DOMParser().parseFromString(new TextDecoder("utf-8").decode(zip.getFile(path)), "application/xml");
			return xml.getElementsByTagName("parsererror").length ? null : xml.documentElement;
		}
		function readRelations(path)
		{
			let result = {types : {}, ids : {}};
			let slash  = path.lastIndexOf("/") + 1;
			getChildren(readXml(path.slice(0, slash) + "_rels/" + path.slice(slash) + ".rels"), "Relationship").forEach(function(relation)
			{
				let target = relation.getAttribute("Target");
				if ("/" !== target.charAt(0))
				{
					let parts = (path.slice(0, slash) + target).split("/");
					let full  = [];
					parts.forEach(function(part)
					{
						if (".." === part)
							full.pop();
						else if ("." !== part)
							full.push(part);
					});
					target = full.join("/");
				}
				result.ids[relation.getAttribute("Id")] = target;
				result.types[relation.getAttribute("Type").split("/").pop()] = target;
			});
			return result;
		}

		let sheets = null;
		try
		{
			let workbookPath = readRelations("").types["officeDocument"];
			let workbook     = workbookPath ? readXml(workbookPath) : null;
			if (workbook)
			{
				let relations     = readRelations(workbookPath);
				let workbookPr    = getChild(workbook, "workbookPr");
				let is1904        = !!workbookPr && /^(1|true)$/.test(workbookPr.getAttribute("date1904") || "");
				let sharedStrings = relations.types["sharedStrings"] ? getChildren(readXml(relations.types["sharedStrings"]), "si").map(getRichText) : [];
				let formats       = readFormats(relations.types["styles"] ? readXml(relations.types["styles"]) : null, lcid);

				sheets = [];
				getChildren(getChild(workbook, "sheets"), "sheet").forEach(function(sheet)
				{
					let path = relations.ids[getAttribute(sheet, "id")];
					if (!path || /hidden/i.test(sheet.getAttribute("state") || ""))
						return;

					let xml = readXml(path);
					if (xml && "worksheet" === xml.localName)
						sheets.push({name : sheet.getAttribute("name"), rows : readRows(xml, sharedStrings, formats, is1904, lcid)});
				});
			}
		}
		finally
		{
			zip.close();
		}
		return sheets;
	}
	function readFormats(styles, lcid)
	{
		let codes = {};
		getChildren(getChild(styles, "numFmts"), "numFmt").forEach(function(format)
		{
			codes[format.getAttribute("numFmtId")] = format.getAttribute("formatCode");
		});
		return getChildren(getChild(styles, "cellXfs"), "xf").map(function(xf)
		{
			let id = xf.getAttribute("numFmtId") || "0";
			if (VIETNAMESE_LCID === lcid && ("14" === id || "22" === id))
				return "14" === id ? "dd/mm/yyyy" : "dd/mm/yyyy h:mm";

			return codes[id] || BUILT_IN_FORMATS[id] || "General";
		});
	}
	function readRows(worksheet, sharedStrings, formats, is1904, lcid)
	{
		let rows = [];
		getChildren(getChild(worksheet, "sheetData"), "row").forEach(function(row)
		{
			let cells = [];
			getChildren(row, "c").forEach(function(cell)
			{
				let reference = cell.getAttribute("r");
				cells[reference ? getColumn(reference) : cells.length] = readCell(cell, sharedStrings, formats, is1904, lcid);
			});
			rows.push(cells);
		});
		return rows;
	}
	function readCell(cell, sharedStrings, formats, is1904, lcid)
	{
		let type = cell.getAttribute("t") || "n";
		if ("inlineStr" === type)
			return textCell(getRichText(getChild(cell, "is")));

		let valueNode = getChild(cell, "v");
		let value     = valueNode ? valueNode.textContent : "";
		if ("" === value)
			return textCell("");

		if ("s" === type)
			return textCell(sharedStrings[parseInt(value)] || "");
		if ("b" === type)
			return textCell("1" === value ? "TRUE" : "FALSE");
		if ("n" !== type)
			return textCell(value);

		let number = parseFloat(value);
		if (isNaN(number))
			return textCell(value);

		let format = formats[parseInt(cell.getAttribute("s") || "0")] || "General";
		let isDate = isDateFormat(format);
		if (isDate && is1904)
			number += 1462;

		return {text : formatValue(number, format, lcid), type : isDate ? "d" : "n", value : number};
	}
	function formatValue(number, format, lcid)
	{
		let text = null;
		try
		{
			text = AscCommon.oNumFormatCache.get(format).formatToChart(number, undefined, AscCommon.g_aCultureInfos[lcid]);
		}
		catch (e)
		{
		}
		return (null === text || undefined === text ? "" + number : text).trim();
	}

	function decodeText(data)
	{
		if (0xFF === data[0] && 0xFE === data[1])
			return new TextDecoder("utf-16le").decode(data);
		if (0xFE === data[0] && 0xFF === data[1])
			return new TextDecoder("utf-16be").decode(data);

		try
		{
			return new TextDecoder("utf-8", {"fatal" : true}).decode(data);
		}
		catch (e)
		{
			// The Vietnamese code page of Windows. It uses combining marks
			let text = new TextDecoder("windows-1258").decode(data);
			return text.normalize ? text.normalize("NFC") : text;
		}
	}
	function readCsv(data)
	{
		let text = decodeText(data);

		let separator = /^sep=(.)\r?\n/i.exec(text);
		if (separator)
			text = text.slice(separator[0].length);

		let firstLine = text.split(/\r?\n/, 1)[0].replace(/"[^"]*"/g, "");
		let delimiter = separator ? separator[1] : [",", ";", "\t"].reduce(function(best, char)
		{
			return firstLine.split(char).length > firstLine.split(best).length ? char : best;
		});

		let rows    = [];
		let row     = [];
		let value   = "";
		let inQuote = false;
		function endCell()
		{
			row.push(textCell(value.trim()));
			value = "";
		}
		function endRow()
		{
			endCell();
			rows.push(row);
			row = [];
		}
		for (let pos = 0; pos < text.length; ++pos)
		{
			let char = text[pos];
			if (inQuote)
			{
				if ("\"" !== char)
					value += char;
				else if ("\"" === text[pos + 1])
					value += text[++pos];
				else
					inQuote = false;
			}
			else if ("\"" === char && "" === value.trim())
			{
				value   = "";
				inQuote = true;
			}
			else if (delimiter === char)
			{
				endCell();
			}
			else if ("\n" === char)
			{
				endRow();
			}
			else if ("\r" !== char)
			{
				value += char;
			}
		}
		if (value || row.length)
			endRow();

		return [{name : "", rows : rows}];
	}

	function isFilled(cell)
	{
		return !!cell && "" !== cell.text.trim();
	}
	/**
	 * Removes empty rows, empty columns and a title above the header
	 * @returns {?Array.<Array>} null if there are no columns
	 */
	function normalizeRows(rows)
	{
		rows = rows.filter(function(row)
		{
			return row.some(isFilled);
		});

		let counts = rows.slice(0, HEADER_SEARCH_ROWS).map(function(row)
		{
			return row.filter(isFilled).length;
		});
		let maxCount = Math.max.apply(null, counts.concat(0));
		let header   = counts.findIndex(function(count)
		{
			return count * 2 > maxCount;
		});
		if (-1 === header)
			return null;

		rows = rows.slice(header);

		let columns = [];
		rows.forEach(function(row)
		{
			row.forEach(function(cell, index)
			{
				if (isFilled(cell))
					columns[index] = true;
			});
		});
		let indexes = Object.keys(columns).map(Number);
		return rows.map(function(row)
		{
			return indexes.map(function(index)
			{
				return row[index] || textCell("");
			});
		});
	}

	/**
	 * @param {Uint8Array} data
	 * @param {number} [lcid] the language of numbers and dates
	 * @returns {?Array.<{name : string, rows : Array.<Array>}>} sheets with data, the first row of a sheet is a header
	 */
	function read(data, lcid)
	{
		let isZip  = 0x50 === data[0] && 0x4B === data[1];
		let isOle  = 0xD0 === data[0] && 0xCF === data[1];
		let sheets = isOle ? null : (isZip ? readXlsx(data, lcid) : readCsv(data));
		if (!sheets)
			return null;

		sheets.forEach(function(sheet)
		{
			sheet.rows = normalizeRows(sheet.rows);
		});
		return sheets.filter(function(sheet)
		{
			return !!sheet.rows;
		});
	}
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].MailMergeList = {
		read : read
	};

})(window);
