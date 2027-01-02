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
	 * Mail merge in the desktop application without a server: a list is read from a local file, and the result is opened
	 * in a new tab as a new document.
	 */
	const Api = Asc['asc_docs_api'];

	// The other formats are converted by the application
	const READABLE_EXTENSIONS = ["xlsx", "xlsm", "xltx", "xltm", "csv"];

	function loadLocalFile(path, callback)
	{
		window["AscDesktopEditor"]["loadLocalFile"](path, function(data)
		{
			callback(data && data.length ? data : null);
		});
	}
	function convertLocalFile(path, format, callback)
	{
		window["AscDesktopEditor"]["convertFile"](path, format, function(file)
		{
			let data = file ? file["get"]() : null;
			if (file)
				file["close"]();
			callback(data && data.byteLength ? new Uint8Array(data) : null);
		});
	}
	function getExtension(path)
	{
		let match = /\.([^.\\\/]+)$/.exec(path);
		return match ? match[1].toLowerCase() : "";
	}
	function readList(data, lcid)
	{
		try
		{
			return data ? AscWord.MailMergeList.read(data, lcid) : null;
		}
		catch (e)
		{
			return null;
		}
	}

	/**
	 * A link to the list is stored in the document as a custom xml part: {path, sheet, conditions, isAny, sort, excluded}. It's hidden in editors, and they keep it
	 */
	const LINK_NAMESPACE = "urn:office-word:mail-merge";

	function readLink(logicDocument)
	{
		try
		{
			let part = getLinkPart(logicDocument);
			let xml  = part ? new DOMParser().parseFromString(part.getText(), "application/xml") : null;
			let link = xml ? JSON.parse(xml.documentElement.textContent) : null;
			return link && "string" === typeof(link["path"]) && link["path"] ? link : null;
		}
		catch (e)
		{
			return null;
		}
	}
	function getLinkPart(logicDocument)
	{
		return logicDocument.getCustomXmlManager().getXmlByNamespace(LINK_NAMESPACE)[0] || null;
	}
	function isSameLink(link1, link2)
	{
		return JSON.stringify(link1) === JSON.stringify(link2);
	}
	function writeLink(logicDocument, link)
	{
		if (isSameLink(readLink(logicDocument), link))
			return;

		let text = JSON.stringify(link).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

		logicDocument.StartAction(AscDFH.historydescription_Document_AddMailMergeField);
		let point   = AscCommon.History.Points[AscCommon.History.Index];
		let manager = logicDocument.getCustomXmlManager();
		manager.getXmlByNamespace(LINK_NAMESPACE).forEach(function(part)
		{
			manager.deleteExactXml(part.itemId, LINK_NAMESPACE);
		});
		manager.createCustomXml("<mailMerge xmlns=\"" + LINK_NAMESPACE + "\">" + text + "</mailMerge>", [LINK_NAMESPACE]);
		if (point)
			point.Additional.isMailMergeLink = true;
		logicDocument.FinalizeAction();
	}
	function isLinkPoint(index)
	{
		let point = AscCommon.History.Points[index];
		return !!(point && point.Additional && point.Additional.isMailMergeLink);
	}

	/**
	 * The choice of recipients isn't undone: the user doesn't see it in the text, so a letter could be sent to an excluded
	 * person. That's why the link is written to the document only when the user saves it, and undo skips this change
	 */
	const undo = AscWord.CDocument.prototype.Document_Undo;
	AscWord.CDocument.prototype.Document_Undo = function()
	{
		let history = AscCommon.History;
		if (isLinkPoint(history.Index))
		{
			let index = history.Index;
			while (isLinkPoint(index))
				--index;
			if (index < 0)
				return;

			while (isLinkPoint(history.Index))
			{
				let prevIndex = history.Index;
				undo.apply(this, arguments);
				if (history.Index >= prevIndex)
					return;
			}
		}
		return undo.apply(this, arguments);
	};
	const redo = AscWord.CDocument.prototype.Document_Redo;
	AscWord.CDocument.prototype.Document_Redo = function()
	{
		let history = AscCommon.History;
		redo.apply(this, arguments);
		while (isLinkPoint(history.Index + 1))
		{
			let prevIndex = history.Index;
			redo.apply(this, arguments);
			if (history.Index <= prevIndex)
				return;
		}
	};
	const haveChanges = AscCommon.CHistory.prototype.Have_Changes;
	AscCommon.CHistory.prototype.Have_Changes = function(isNotUserSave)
	{
		if (haveChanges.apply(this, arguments))
			return true;

		// An autosave doesn't write the link
		return !isNotUserSave && !!this.Document && !this.Document.IsViewModeInReview()
			&& !!this.Api && !!this.Api.isMailMergeLinkChanged && this.Api.isMailMergeLinkChanged();
	};
	const save = Api.prototype.asc_Save;
	Api.prototype.asc_Save = function(isNoUserSave)
	{
		if (true !== isNoUserSave && this.canSave && this._saveLocalCheck() && this.isMailMergeLinkChanged())
		{
			let list = this.mailMergeList;
			writeLink(this.private_GetLogicDocument(), list.link);
			list.linkPart = getLinkPart(this.private_GetLogicDocument());
		}
		return save.apply(this, arguments);
	};
	Api.prototype["asc_Save"] = Api.prototype.asc_Save;
	/**
	 * @returns {boolean} the document doesn't have the last settings of the merge
	 */
	Api.prototype.isMailMergeLinkChanged = function()
	{
		let logicDocument = this.private_GetLogicDocument();
		let list          = this.mailMergeList;
		return !!(logicDocument && list && list.link && getLinkPart(logicDocument) !== list.linkPart);
	};
	function getFileName(path)
	{
		return path.replace(/^.*[\\\/]/, "");
	}
	/**
	 * A file on a network is opened only with a permission of the user: the document can be received from somebody else
	 */
	function isNetworkPath(path)
	{
		return /^([\\\/]{2}|[a-z][a-z\d+.\-]+:)/i.test(path);
	}

	function readView(link)
	{
		function getArray(name)
		{
			return link && Array.isArray(link[name]) ? link[name] : [];
		}
		return {
			conditions : getArray("conditions").map(function(condition)
			{
				return {name : "" + condition[0], operator : "" + condition[1], value : "" + condition[2]};
			}),
			isAny      : !!(link && link["isAny"]),
			sort       : getArray("sort").map(function(item)
			{
				return {name : "" + item[0], isDescending : !!item[1]};
			}),
			excluded   : getArray("excluded")
		};
	}
	function getCellText(cell)
	{
		return cell.text;
	}
	/**
	 * The same names as in asc_StartMailMergeByList
	 */
	function getUniqueNames(names)
	{
		let used = {};
		return names.map(function(name, index)
		{
			name = name || "F" + (index + 1);
			let result = name;
			for (let number = 1; used.hasOwnProperty(result); ++number)
				result = name + number;
			used[result] = true;
			return result;
		});
	}

	const startMailMerge = Api.prototype.asc_StartMailMerge;
	Api.prototype.asc_StartMailMerge = function(data)
	{
		if (data || !window["AscDesktopEditor"])
			return startMailMerge.apply(this, arguments);

		let api = this;
		window["AscDesktopEditor"]["OpenFilenameDialog"]("cell", false, function(file)
		{
			let path = Array.isArray(file) ? file[0] : file;
			if (path)
				api.startMailMergeByFile(path);
		});
	};
	/**
	 * @returns {?{fileName : string, isNetwork : boolean}} the list which was used when the document was saved
	 */
	Api.prototype.asc_GetMailMergeLink = function()
	{
		let logicDocument = this.private_GetLogicDocument();
		let link          = logicDocument ? readLink(logicDocument) : null;
		return link ? {"fileName" : getFileName(link["path"]), "isNetwork" : isNetworkPath(link["path"])} : null;
	};
	/**
	 * Opens the list which was used when the document was saved. If it has been moved, it's searched near the document.
	 * Sends asc_onMailMergeLinkLost(fileName) if the list isn't found
	 */
	Api.prototype.asc_RestoreMailMerge = function()
	{
		let logicDocument = this.private_GetLogicDocument();
		let link          = logicDocument ? readLink(logicDocument) : null;
		if (!link)
			return;

		let api      = this;
		let fileName = getFileName(link["path"]);
		let folder   = (window["AscDesktopEditor"]["LocalFileGetSourcePath"]() || "").replace(/[^\\\/]*$/, "");
		let paths    = [link["path"]];
		if (folder && folder + fileName !== link["path"])
			paths.push(folder + fileName);

		(function next()
		{
			let path = paths.shift();
			if (!path)
				return api.sendEvent("asc_onMailMergeLinkLost", fileName);

			loadLocalFile(path, function(data)
			{
				data ? api.startMailMergeByFile(path, link, true) : next();
			});
		})();
	};
	/**
	 * Sends asc_onMailMergeSelectSheet if there are several sheets with data
	 * @param {string} path
	 * @param {?object} [link] the settings from the document, see readLink
	 * @param {boolean} [isRestore=false] the document isn't changed when it's opened
	 */
	Api.prototype.startMailMergeByFile = function(path, link, isRestore)
	{
		// The user can show a new place of the lost list
		if (!link && !this.mailMergeList)
		{
			let savedLink = readLink(this.private_GetLogicDocument());
			if (savedLink && getFileName(savedLink["path"]) === getFileName(path))
				link = savedLink;
		}

		let api  = this;
		let lcid = this.mailMergeLcid;
		this.sync_StartAction(Asc.c_oAscAsyncActionType.BlockInteraction, Asc.c_oAscAsyncAction.MailMergeLoadFile);

		function onRead(sheets)
		{
			api.sync_EndAction(Asc.c_oAscAsyncActionType.BlockInteraction, Asc.c_oAscAsyncAction.MailMergeLoadFile);
			sheets = (sheets || []).filter(function(sheet)
			{
				return sheet.rows.length > 1;
			});
			if (!sheets.length)
			{
				api.sendEvent("asc_onMailMergeLoadError");
				return;
			}

			function start(index)
			{
				if (sheets[index])
					api.startMailMergeBySheet(sheets[index], path, names[index] === (link && link["sheet"]) ? link : null, isRestore);
			}

			let names = sheets.map(function(sheet)
			{
				return sheet.name;
			});
			let linkIndex = link ? names.indexOf(link["sheet"]) : -1;
			isRestore = isRestore && -1 !== linkIndex;
			if (-1 !== linkIndex)
				start(linkIndex);
			else if (1 === sheets.length || !api.sendEvent("asc_onMailMergeSelectSheet", names, start))
				start(0);
		}
		function convert()
		{
			convertLocalFile(path, Asc.c_oAscFileType.XLSX, function(data)
			{
				onRead(readList(data, lcid));
			});
		}

		if (-1 === READABLE_EXTENSIONS.indexOf(getExtension(path)))
			return convert();

		loadLocalFile(path, function(data)
		{
			let sheets = readList(data, lcid);
			sheets ? onRead(sheets) : convert();
		});
	};
	Api.prototype.startMailMergeBySheet = function(sheet, path, link, isRestore)
	{
		let logicDocument = this.private_GetLogicDocument();
		if (!logicDocument)
			return;

		let rows = sheet.rows.slice(1);
		this.mailMergeList = {
			path  : path,
			sheet : sheet.name,
			names : getUniqueNames(sheet.rows[0].map(getCellText)),
			rows  : rows,
			keys  : AscWord.MailMergeRecipients.getRowKeys(rows),
			view  : readView(link)
		};
		this.applyMailMergeView();
		if (!isRestore)
			this.saveMailMergeLink();

		// A changed row isn't excluded anymore, so the user must check the list
		let keys = new Set(this.mailMergeList.keys);
		let lost = this.mailMergeList.view.excluded.filter(function(key)
		{
			return !keys.has(key);
		});
		if (lost.length)
			this.sendEvent("asc_onMailMergeRecipientsChanged", lost.length);
	};
	/**
	 * Recipients of the view become records of the merge, so the other code doesn't know about filters
	 */
	Api.prototype.applyMailMergeView = function()
	{
		let logicDocument = this.private_GetLogicDocument();
		let list          = this.mailMergeList;

		let excluded = new Set(list.view.excluded);
		let rows     = AscWord.MailMergeRecipients.select(list.names, list.rows, list.view).filter(function(index)
		{
			return !excluded.has(list.keys[index]);
		}).map(function(index)
		{
			return list.rows[index];
		});

		this.asc_StartMailMergeByList([list.names.slice()].concat(rows.map(function(row)
		{
			return row.map(getCellText);
		})));
		logicDocument.MailMergeLcid = this.mailMergeLcid;
		logicDocument.SetMailMergeCells(rows);
	};
	Api.prototype.saveMailMergeLink = function()
	{
		let list = this.mailMergeList;
		let view = list.view;
		let link = {"path" : list.path, "sheet" : list.sheet};
		if (view.conditions.length)
		{
			link["conditions"] = view.conditions.map(function(condition)
			{
				return [condition.name, condition.operator, condition.value];
			});
			link["isAny"] = view.isAny;
		}
		if (view.sort.length)
		{
			link["sort"] = view.sort.map(function(item)
			{
				return [item.name, item.isDescending];
			});
		}
		if (view.excluded.length)
			link["excluded"] = view.excluded;

		let logicDocument = this.private_GetLogicDocument();
		list.link     = link;
		list.linkPart = isSameLink(readLink(logicDocument), link) ? getLinkPart(logicDocument) : undefined;
		this.CheckChangedDocument();
	};
	/**
	 * @returns {?object} all the recipients, the excluded ones are given with indexes of rows
	 */
	Api.prototype.asc_GetMailMergeRecipients = function()
	{
		let list = this.mailMergeList;
		if (!list)
			return null;

		let excluded = new Set(list.view.excluded);
		return {
			"names"      : list.names.slice(),
			"rows"       : list.rows.map(function(row)
			{
				return row.map(getCellText);
			}),
			"conditions" : list.view.conditions.map(function(condition)
			{
				return {"name" : condition.name, "operator" : condition.operator, "value" : condition.value};
			}),
			"isAny"      : list.view.isAny,
			"sort"       : list.view.sort.map(function(item)
			{
				return {"name" : item.name, "isDescending" : item.isDescending};
			}),
			"excluded"   : list.keys.map(function(key, index)
			{
				return excluded.has(key) ? index : -1;
			}).filter(function(index)
			{
				return -1 !== index;
			})
		};
	};
	/**
	 * @param {object} settings conditions, isAny and sort, see asc_GetMailMergeRecipients
	 * @returns {number[]} indexes of rows after filtering and sorting
	 */
	Api.prototype.asc_SelectMailMergeRecipients = function(settings)
	{
		let list = this.mailMergeList;
		return list ? AscWord.MailMergeRecipients.select(list.names, list.rows, this.getMailMergeView(settings)) : [];
	};
	Api.prototype.asc_SetMailMergeRecipients = function(settings)
	{
		if (!this.mailMergeList)
			return;

		this.mailMergeList.view = this.getMailMergeView(settings);
		this.applyMailMergeView();
		this.saveMailMergeLink();
	};
	Api.prototype.getMailMergeView = function(settings)
	{
		let keys = this.mailMergeList.keys;
		return {
			conditions : settings["conditions"].map(function(condition)
			{
				return {name : condition["name"], operator : condition["operator"], value : condition["value"]};
			}),
			isAny      : !!settings["isAny"],
			sort       : settings["sort"].map(function(item)
			{
				return {name : item["name"], isDescending : !!item["isDescending"]};
			}),
			excluded   : (settings["excluded"] || []).map(function(index)
			{
				return keys[index];
			})
		};
	};
	Api.prototype.asc_GetMailMergeTotalCount = function()
	{
		return this.mailMergeList ? this.mailMergeList.rows.length : 0;
	};
	/**
	 * The language of numbers and dates of the list, the default one is English
	 */
	Api.prototype.asc_SetMailMergeLanguage = function(lcid)
	{
		this.mailMergeLcid = lcid;
	};
	Api.prototype.asc_GetUnknownMailMergeFields = function()
	{
		let logicDocument = this.private_GetLogicDocument();
		return logicDocument && logicDocument.MailMergeMap ? logicDocument.GetUnknownMailMergeFields() : [];
	};
	/**
	 * @param {string} name - a column
	 * @returns {string[]} different values of the column
	 */
	Api.prototype.asc_GetMailMergeFieldValues = function(name)
	{
		let logicDocument = this.private_GetLogicDocument();
		if (!logicDocument || !logicDocument.MailMergeMap)
			return [];

		return Array.from(new Set(logicDocument.MailMergeMap.map(function(record)
		{
			return record[name];
		}))).filter(function(value)
		{
			return !!value;
		});
	};
	/**
	 * @param {string} name - a column
	 * @param {string} operator - one of = <> < > <= >=
	 * @param {string} value
	 * @param {string} textTrue
	 * @param {string} textFalse
	 */
	Api.prototype.asc_AddMailMergeCondition = function(name, operator, value, textTrue, textFalse)
	{
		let logicDocument = this.private_GetLogicDocument();
		if (logicDocument)
			logicDocument.AddMailMergeCondition(name, operator, value, textTrue, textFalse);
	};

	/**
	 * The converter gets only one file, so the images are stored in it
	 */
	function loadImages(images, callback)
	{
		let result = {};
		let names  = Object.keys(images).filter(function(name)
		{
			return !/^(data|https?):/i.test(name);
		});

		(function next()
		{
			let name = names.shift();
			if (undefined === name)
				return callback(result);

			let path = (AscCommon.g_oDocumentUrls.documentUrl + "/media/" + name).replace(/^file:\/\//, "").replace(/^\/([A-Za-z]:)/, "$1");
			let type = {"jpg" : "jpeg", "svg" : "svg+xml", "emf" : "x-emf", "wmf" : "x-wmf", "tif" : "tiff"}[getExtension(name)] || getExtension(name);
			function add(data)
			{
				if (data)
					result[name] = "data:image/" + type + ";base64," + AscCommon.Base64.encode(data, 0, data.length);
				next();
			}
			loadLocalFile(path, function(data)
			{
				if (data || -1 === path.indexOf("%"))
					add(data);
				else
					loadLocalFile(decodeURIComponent(path), add);
			});
		})();
	}
	function writeDocument(logicDocument, images)
	{
		let urls          = AscCommon.g_oDocumentUrls;
		let getImageLocal = urls.getImageLocal;
		let names         = {};
		urls.getImageLocal = function(url)
		{
			let name = getImageLocal.call(urls, url) || url;
			names[name] = true;
			return images && images[name] || name;
		};
		try
		{
			let writer = new AscCommonWord.BinaryFileWriter(logicDocument);
			return {data : writer.Write(), images : names};
		}
		finally
		{
			urls.getImageLocal = getImageLocal;
		}
	}
	let tmpFile = "";
	let isCleanupSet = false;
	function removeTmpFile()
	{
		if (tmpFile)
			window["AscDesktopEditor"]["removeTmpFile"](tmpFile);
		tmpFile = "";
	}
	function writeTmpFile(data)
	{
		// The application adds data to the same file until it's removed
		removeTmpFile();

		// The last file is opened in a new tab, so it can't be removed at once. The handler is added here, because this code
		// is also loaded by the application without a browser when it saves a file
		if (!isCleanupSet)
			window.addEventListener("beforeunload", removeTmpFile);
		isCleanupSet = true;

		tmpFile = window["AscDesktopEditor"]["writeTmpFile"](data);
		return tmpFile;
	}
	/**
	 * A new tab knows only a name of its document, so the name of the result is passed through the storage
	 */
	const RESULT_KEY     = "de-mail-merge-result:";
	const RESULT_TIMEOUT = 5 * 60 * 1000;

	function saveResultTitle(title)
	{
		try
		{
			window.localStorage.setItem(RESULT_KEY + title, "" + Date.now());
		}
		catch (e)
		{
		}
	}
	function checkResultTitle(title)
	{
		try
		{
			let time = window.localStorage.getItem(RESULT_KEY + title);
			if (!time)
				return false;

			window.localStorage.removeItem(RESULT_KEY + title);
			return Date.now() - time < RESULT_TIMEOUT;
		}
		catch (e)
		{
			return false;
		}
	}
	/**
	 * The result of a merge is a document with unsaved changes, so the application asks to save it when it's closed.
	 * Must be called when a document is opened
	 */
	Api.prototype.asc_CheckMailMergeResult = function()
	{
		if (!window["AscDesktopEditor"] || window["AscDesktopEditor"]["LocalFileGetSaved"]() || !checkResultTitle(this.documentTitle))
			return;

		AscCommon.History.ForceSave = true;
		this.SetDocumentModified(true);
		this.UpdateInterfaceState();
	};
	/**
	 * Merges records and opens the result as a new document
	 * @param {number} startIndex
	 * @param {number} endIndex
	 * @param {string} title - a name of the new document
	 */
	Api.prototype.asc_MailMergeToNewDocument = function(startIndex, endIndex, title)
	{
		let api           = this;
		let desktop       = window["AscDesktopEditor"];
		let logicDocument = this.private_GetLogicDocument();
		if (!logicDocument || !desktop || this.isLongAction())
			return;

		function end(isError)
		{
			api.sync_EndAction(Asc.c_oAscAsyncActionType.BlockInteraction, Asc.c_oAscAsyncAction.SlowOperation);
			if (isError)
				api.sendEvent("asc_onError", Asc.c_oAscError.ID.MailMergeSaveFile, Asc.c_oAscError.Level.NoCritical);
		}
		title = title || "Document.docx";
		function open(data)
		{
			let path = writeTmpFile(new TextEncoder().encode(data));
			if (!path)
				return end(true);

			convertLocalFile(path, Asc.c_oAscFileType.DOCX, function(docx)
			{
				path = docx ? writeTmpFile(docx) : "";
				if (path)
				{
					saveResultTitle(title);
					desktop["openTemplate"](path, title);
				}
				end(!path);
			});
		}

		logicDocument.EndPreview_MailMergeResult();
		this.sync_StartAction(Asc.c_oAscAsyncActionType.BlockInteraction, Asc.c_oAscAsyncAction.SlowOperation);

		// Shows the action before the long work
		setTimeout(function()
		{
			try
			{
				let mergedDocument = logicDocument.Get_MailMergedDocument(startIndex, endIndex);
				if (!mergedDocument)
				{
					end(false);
					api.sendEvent("asc_onMailMergeEmpty");
					return;
				}

				let result = writeDocument(mergedDocument);
				if (!Object.keys(result.images).length)
					return open(result.data);

				loadImages(result.images, function(images)
				{
					try
					{
						open(writeDocument(mergedDocument, images).data);
					}
					catch (e)
					{
						console.error(e);
						end(true);
					}
				});
			}
			catch (e)
			{
				console.error(e);
				end(true);
			}
		}, 50);
	};
	//--------------------------------------------------------export----------------------------------------------------
	Api.prototype["asc_StartMailMerge"]            = Api.prototype.asc_StartMailMerge;
	Api.prototype["asc_GetMailMergeLink"]          = Api.prototype.asc_GetMailMergeLink;
	Api.prototype["asc_RestoreMailMerge"]          = Api.prototype.asc_RestoreMailMerge;
	Api.prototype["asc_GetMailMergeRecipients"]    = Api.prototype.asc_GetMailMergeRecipients;
	Api.prototype["asc_SelectMailMergeRecipients"] = Api.prototype.asc_SelectMailMergeRecipients;
	Api.prototype["asc_SetMailMergeRecipients"]    = Api.prototype.asc_SetMailMergeRecipients;
	Api.prototype["asc_GetMailMergeTotalCount"]    = Api.prototype.asc_GetMailMergeTotalCount;
	Api.prototype["asc_SetMailMergeLanguage"]      = Api.prototype.asc_SetMailMergeLanguage;
	Api.prototype["asc_GetUnknownMailMergeFields"] = Api.prototype.asc_GetUnknownMailMergeFields;
	Api.prototype["asc_AddMailMergeCondition"]     = Api.prototype.asc_AddMailMergeCondition;
	Api.prototype["asc_GetMailMergeFieldValues"]   = Api.prototype.asc_GetMailMergeFieldValues;
	Api.prototype["asc_CheckMailMergeResult"]      = Api.prototype.asc_CheckMailMergeResult;
	Api.prototype["asc_MailMergeToNewDocument"]    = Api.prototype.asc_MailMergeToNewDocument;

})(window);
