# -*- coding: UTF-8 -*-
# Copyright (C) 2026 KIRAN G T {MisterK} and Antigravity 2
# This file is covered by the GNU General Public License (GPL), version 2.
# See the file COPYING.txt for more details.

"""
BOA Word Notes & Comments Engine

Architectural Intent:
Provides three distinct, synchronized reading mechanisms:
1. Caret-Landing Mode (Character/Word Navigation): Triggered passively by event_caret
   when the cursor lands directly onto a reference mark or enters a commented span.
   Synchronous inspection, zero keystroke interception, zero typing lag.
   Features span-aware entry tracking for comments and priority collision sequencing.
2. Continuous & Say All Mode: Dynamically intercepts UIA TextInfo format and control
   field events in-stream during Say All, line, paragraph, and chunk reading, framing
   embedded annotations with synchronized in-band acoustic earcons (BeepCommand).
3. On-Demand Inspection & Modal Editors: Rapid cursor queries and focused editor dialogs
   for Footnotes, Endnotes, and Comments with reliable COM window acquisition and cleanup.
"""

from typing import Any, Callable
import html
import re
import time
import wx
import gui
import api
import ui
import config
import speech
from speech.commands import BeepCommand, EndUtteranceCommand
import textInfos
import controlTypes
import addonHandler
from logHandler import log
from core import callLater
from appModules.boa_enhancements import boa_config

try:
	from NVDAObjects.UIA.wordDocument import getReferenceFromPosition, getCommentInfoFromPosition
except Exception:
	getReferenceFromPosition = None
	getCommentInfoFromPosition = None

addonHandler.initTranslation()

WD_MAIN_TEXT_STORY = 1
WD_NO_PROTECTION = -1
WD_COLLAPSE_START = 1
WD_COLLAPSE_END = 0
WD_PARAGRAPH = 4
WD_ACTIVE_END_PAGE = 3
WD_FIRST_CHAR_LINE = 10
MAX_COM_SCAN = 2000
MAX_RICH_OBJECTS = 50
MAX_TABLE_CELLS = 200
MAX_PROSE_PARAGRAPHS = 50
ASYNC_NOTE_THRESHOLD = 25
ASYNC_COMMENT_THRESHOLD = 25
_isEditorOpen = False
_activeBrowseDialog: Any = None
_noteReturnAnchor: dict[str, Any] | None = None


def formatBeepSpeechSequence(textList: list[str], useBeeps: bool = True) -> list[Any]:
	"""
	Formats a list of strings into an in-band NVDA speech sequence,
	optionally framed by synchronized acoustic BeepCommands (600 Hz start, 400 Hz end).
	Architectural Why: BeepCommand is processed directly by NVDA's speech synthesizer in-band.
	This guarantees tones synchronize perfectly with spoken syllables without hardware race conditions.

	:param textList: List of text strings to speak.
	:param useBeeps: Whether to bracket with acoustic tones.
	:return: List of speech sequence commands and strings.
	"""
	if not useBeeps:
		return list(textList)

	out = [
		EndUtteranceCommand(),
		BeepCommand(600, 40),
		EndUtteranceCommand(),
	]
	out.extend(textList)
	out.extend([
		EndUtteranceCommand(),
		BeepCommand(400, 40),
		EndUtteranceCommand(),
	])
	return out


def speakNoteWithEarcons(text: str, useBeeps: bool = True) -> None:
	"""
	Speaks an annotation string, optionally bracketed by in-band acoustic earcons.

	:param text: The spoken text of the note or comment.
	:param useBeeps: Whether to play framing in-band beeps.
	"""
	if not text:
		return

	if useBeeps:
		seq = formatBeepSpeechSequence([text], useBeeps=True)
		speech.speak(seq)
	else:
		speech.speakMessage(text)


def _getComWordObjects(obj: Any) -> tuple[Any, Any, Any]:
	"""
	Retrieves the live Word Document, Selection, and Application COM objects.
	Works reliably whether NVDA is operating under UIA or legacy COM.

	:param obj: The Word document NVDAObject.
	:return: Tuple of (document, selection, application) COM objects, or (None, None, None).
	"""
	try:
		from appModules.boa_enhancements.word_enhancements.document_analyzer import WordDocumentAnalyzer
		return WordDocumentAnalyzer._get_com_document_and_selection(obj)
	except Exception:
		return None, None, None


def _safeComGetAttr(obj: Any, name: str) -> Any:
	"""
	Safely retrieves an attribute from a COM object, catching AttributeError, COMError,
	and other dispatch exceptions without bubbling.

	:param obj: Target COM object.
	:param name: Attribute name to fetch.
	:return: Attribute value or None if unavailable.
	"""
	if obj is None:
		return None
	try:
		return getattr(obj, name, None)
	except Exception:
		return None


def _getCollectionItem(collection: Any, index: int) -> Any:
	"""
	Safely retrieves an item from a Word COM collection using dispatch indexing.
	Handles comtypes direct invocation, __getitem__, and .Item() method variants.

	:param collection: The COM collection (e.g. Footnotes, Endnotes, Comments).
	:param index: 1-based index into the collection.
	:return: The COM item object or None if retrieval fails.
	"""
	if collection is None:
		return None
	try:
		return collection(index)
	except Exception:
		pass
	try:
		return collection[index]
	except Exception:
		pass
	try:
		return collection.Item(index)
	except Exception:
		pass
	return None


def _isCaretInMainStory(obj: Any) -> bool:
	"""
	Verifies that the caret is in Word's main document body (wdMainTextStory).
	Returns False if the caret is inside a Footnote, Endnote, Comment pane,
	Header, Footer, or any secondary story area.

	:param obj: The Word document NVDAObject.
	:return: True if the caret is in the main document story, False otherwise.
	"""
	if obj is None:
		return True
	try:
		_unused_doc, selection, _unused_app = _getComWordObjects(obj)
		if selection is not None:
			storyType = _safeComGetAttr(selection, "StoryType")
			if storyType is not None and storyType != WD_MAIN_TEXT_STORY:
				return False
	except Exception:
		pass
	return True


_CONTROL_OBJECT_CHARS = ("\x01", "\x07", "\x08", "\x13")
_RICH_UIA_ROLES = {
	getattr(controlTypes.Role, "TABLE", None),
	getattr(controlTypes.Role, "TABLECELL", None),
	getattr(controlTypes.Role, "GRAPHIC", None),
	getattr(controlTypes.Role, "CHART", None),
	getattr(controlTypes.Role, "LIST", None),
	getattr(controlTypes.Role, "LISTITEM", None),
	getattr(controlTypes.Role, "LINK", None),
	getattr(controlTypes.Role, "CHECKBOX", None),
	getattr(controlTypes.Role, "BUTTON", None),
	getattr(controlTypes.Role, "RADIOBUTTON", None),
	getattr(controlTypes.Role, "COMBOBOX", None),
	getattr(controlTypes.Role, "MATH", None),
	getattr(controlTypes.Role, "EMBEDDEDOBJECT", None),
}
_RICH_UIA_ROLES.discard(None)


def _stripWordControlChars(rawText: str) -> str:
	"""
	Removes Word story markers and structural control bytes for clean plain-text inspection.

	:param rawText: Raw Word Range text string.
	:return: Cleaned single-line/normalized string.
	"""
	if not rawText:
		return ""
	text = rawText.replace("\x02", "").replace("\xa0", " ")
	text = re.sub(r"\x07+", " | ", text)
	text = re.sub(r"[\x01\x08\x13\x14\x15\x00-\x08\x0b\x0c\x0e-\x1f]", " ", text)
	return re.sub(r"\s+", " ", text).strip()


def _getSafeCollectionCount(obj: Any, attrName: str) -> int:
	"""
	Safely fetches the Count attribute of a COM child collection on a Range or Note.

	:param obj: Parent COM object.
	:param attrName: Collection property name (e.g. 'Tables', 'InlineShapes').
	:return: Non-negative integer count, or 0 if unavailable.
	"""
	col = _safeComGetAttr(obj, attrName)
	if col is None:
		return 0
	cnt = _safeComGetAttr(col, "Count")
	try:
		return int(cnt) if cnt else 0
	except Exception:
		return 0


def _inspectUiaReferenceFields(uiaRef: Any) -> tuple[bool, list[Any] | None]:
	"""
	Safely inspects an NVDA UIA note reference object for Token/Field richness.

	:param uiaRef: UIA footnote or endnote NVDAObject.
	:return: Tuple of (hasRichFields, rawFieldsOrNone).
	"""
	if uiaRef is None:
		return False, None
	try:
		refTi = uiaRef.makeTextInfo(textInfos.POSITION_ALL)
		fields = refTi.getTextWithFields()
		for item in fields:
			if isinstance(item, textInfos.FieldCommand) and item.command == "controlStart":
				role = item.field.get("role")
				if role in _RICH_UIA_ROLES:
					return True, fields
			elif isinstance(item, textInfos.FieldCommand) and item.command == "formatChange":
				if item.field.get("mathml"):
					return True, fields
		return False, fields
	except Exception:
		return False, None


def inspectNoteStructure(noteRange: Any, uiaRef: Any = None) -> dict[str, Any]:
	"""
	Inspects a Word Footnote/Endnote Range and optional UIA reference to determine
	whether the note is plain text or contains complex objects (tables, images, equations,
	lists, links, fields, or embedded controls).

	:param noteRange: Word COM Range object of the note body.
	:param uiaRef: Optional NVDA UIA note object.
	:return: Dictionary describing object counts, raw text, and complexity flag.
	"""
	tablesCount = _getSafeCollectionCount(noteRange, "Tables")
	inlineShapesCount = _getSafeCollectionCount(noteRange, "InlineShapes")
	shapesCount = _getSafeCollectionCount(noteRange, "ShapeRange")
	omathsCount = _getSafeCollectionCount(noteRange, "OMaths")
	hyperlinksCount = _getSafeCollectionCount(noteRange, "Hyperlinks")
	fieldsCount = _getSafeCollectionCount(noteRange, "Fields")
	listParagraphsCount = _getSafeCollectionCount(noteRange, "ListParagraphs")

	if listParagraphsCount == 0 and noteRange is not None:
		try:
			paras = _safeComGetAttr(noteRange, "Paragraphs")
			pCount = _safeComGetAttr(paras, "Count") or 0
			for pIdx in range(1, min(int(pCount), 20) + 1):
				pItem = _getCollectionItem(paras, pIdx)
				lf = _safeComGetAttr(_safeComGetAttr(pItem, "Range"), "ListFormat")
				if (_safeComGetAttr(lf, "ListType") or 0) != 0:
					listParagraphsCount = 1
					break
		except Exception:
			pass

	rawText = (_safeComGetAttr(noteRange, "Text") or "") if noteRange is not None else ""
	hasControlObjects = any(ch in rawText for ch in _CONTROL_OBJECT_CHARS)
	hasUiaRich, uiaFields = _inspectUiaReferenceFields(uiaRef)

	isComplex = bool(
		tablesCount
		or inlineShapesCount
		or shapesCount
		or omathsCount
		or hyperlinksCount
		or fieldsCount
		or listParagraphsCount
		or hasControlObjects
		or hasUiaRich
	)

	return {
		"tablesCount": tablesCount,
		"inlineShapesCount": inlineShapesCount,
		"shapesCount": shapesCount,
		"omathsCount": omathsCount,
		"hyperlinksCount": hyperlinksCount,
		"fieldsCount": fieldsCount,
		"listParagraphsCount": listParagraphsCount,
		"hasControlObjects": hasControlObjects,
		"hasUiaRich": hasUiaRich,
		"uiaFields": uiaFields,
		"rawText": rawText,
		"isComplex": isComplex,
	}


def formatNoteContentsSummary(meta: dict[str, Any]) -> str:
	"""
	Builds a concise human-readable summary of a note's structural contents.

	:param meta: Metadata dictionary returned by inspectNoteStructure.
	:return: Localized summary string such as 'Plain Text' or 'Complex (1 table, 1 graphic)'.
	"""
	if not meta or not meta.get("isComplex"):
		# Translators: Column summary label when a note contains plain text only.
		return _("Plain Text")

	parts: list[str] = []
	tables = meta.get("tablesCount", 0)
	if tables == 1:
		# Translators: Object count label for a single table in a note summary.
		parts.append(_("1 table"))
	elif tables > 1:
		# Translators: Object count label for multiple tables in a note summary.
		parts.append(_("{count} tables").format(count=tables))

	graphics = meta.get("inlineShapesCount", 0) + meta.get("shapesCount", 0)
	if graphics == 1:
		# Translators: Object count label for a single image or shape in a note summary.
		parts.append(_("1 graphic"))
	elif graphics > 1:
		# Translators: Object count label for multiple images or shapes in a note summary.
		parts.append(_("{count} graphics").format(count=graphics))

	omaths = meta.get("omathsCount", 0)
	if omaths == 1:
		# Translators: Object count label for a single equation in a note summary.
		parts.append(_("1 equation"))
	elif omaths > 1:
		# Translators: Object count label for multiple equations in a note summary.
		parts.append(_("{count} equations").format(count=omaths))

	if meta.get("listParagraphsCount", 0) > 0:
		# Translators: Object label indicating formatted list items in a note summary.
		parts.append(_("list"))

	links = meta.get("hyperlinksCount", 0)
	if links == 1:
		# Translators: Object count label for a single hyperlink in a note summary.
		parts.append(_("1 link"))
	elif links > 1:
		# Translators: Object count label for multiple hyperlinks in a note summary.
		parts.append(_("{count} links").format(count=links))

	fields = meta.get("fieldsCount", 0)
	if fields == 1:
		# Translators: Object count label for a single dynamic field in a note summary.
		parts.append(_("1 field"))
	elif fields > 1:
		# Translators: Object count label for multiple dynamic fields in a note summary.
		parts.append(_("{count} fields").format(count=fields))

	if not parts:
		# Translators: Fallback object label when an unrecognized embedded object is present in a note.
		parts.append(_("embedded object"))

	# Translators: Column summary label for a note containing rich/complex objects.
	return _("Complex ({details})").format(details=", ".join(parts))


def cleanNotePreview(rawText: str, meta: dict[str, Any] | None = None, maxLen: int = 80) -> str:
	"""
	Sanitizes raw Word note text for clean list previews and read-only display,
	stripping control markers and substituting a short object summary if text is empty.

	:param rawText: Raw Word COM Range.Text string.
	:param meta: Optional metadata dictionary from inspectNoteStructure.
	:param maxLen: Maximum preview length when greater than 0.
	:return: Clean preview string.
	"""
	cleaned = _stripWordControlChars(rawText)
	if not cleaned and meta and meta.get("isComplex"):
		cleaned = formatNoteContentsSummary(meta)
	if maxLen > 0 and len(cleaned) > maxLen:
		return cleaned[:maxLen - 3].rstrip() + "..."
	return cleaned


def _describeComShape(shapeObj: Any) -> dict[str, Any]:
	"""
	Extracts an accessible descriptor dictionary from a Word InlineShape or floating Shape COM object.

	:param shapeObj: Word InlineShape or Shape COM object.
	:return: Descriptor dictionary with 'kind', 'spoken', 'title', and 'alt'.
	"""
	altText = (_safeComGetAttr(shapeObj, "AlternativeText") or "").strip()
	titleText = (_safeComGetAttr(shapeObj, "Title") or "").strip()

	# 1. Chart check
	try:
		if _safeComGetAttr(shapeObj, "HasChart"):
			chartObj = _safeComGetAttr(shapeObj, "Chart")
			chartTitle = ""
			if chartObj is not None and _safeComGetAttr(chartObj, "HasTitle"):
				ctObj = _safeComGetAttr(chartObj, "ChartTitle")
				chartTitle = (_safeComGetAttr(ctObj, "Text") or "").strip()
			parts = [p for p in (chartTitle, altText, titleText) if p]
			uniqueParts = list(dict.fromkeys(parts))
			if uniqueParts:
				desc = " — ".join(uniqueParts)
				# Translators: Spoken and displayed when an embedded chart has a title or description.
				spoken = _("chart: {desc}").format(desc=desc)
			else:
				# Translators: Spoken and displayed when an embedded chart has no title or description.
				spoken = _("chart (no description)")
			return {"type": "shape", "kind": "chart", "spoken": spoken, "title": chartTitle or titleText, "alt": altText}
	except Exception:
		pass

	# 2. OLE embedded object check (Excel sheet, Equation.DSMT, PDF, etc.)
	try:
		ole = _safeComGetAttr(shapeObj, "OLEFormat")
		if ole is not None:
			prog = (_safeComGetAttr(ole, "ClassType") or _safeComGetAttr(ole, "ProgID") or "").strip()
			detailsParts = [p for p in (prog, altText or titleText) if p]
			if detailsParts:
				details = ", ".join(detailsParts)
				# Translators: Spoken and displayed for an embedded OLE object.
				spoken = _("embedded object: {details}").format(details=details)
			else:
				# Translators: Spoken and displayed when an embedded object has no type or Alt Text.
				spoken = _("embedded object")
			return {"type": "shape", "kind": "ole", "spoken": spoken, "title": prog, "alt": altText or titleText}
	except Exception:
		pass

	# 3. Standard graphic / picture
	desc = altText or titleText
	if desc:
		# Translators: Spoken and displayed when a graphic has an Alt Text or Title description.
		spoken = _("graphic: {desc}").format(desc=desc)
	else:
		# Translators: Spoken and displayed when a graphic has no Alt Text description.
		spoken = _("graphic (no description)")
	return {"type": "shape", "kind": "graphic", "spoken": spoken, "title": titleText, "alt": altText}


def _describeComOMath(omObj: Any) -> dict[str, Any]:
	"""
	Extracts linear preview text from a Word OMath COM equation object.

	:param omObj: Word OMath COM object.
	:return: Descriptor dictionary with 'type' == 'omath', 'text', and 'spoken'.
	"""
	eqText = ""
	try:
		omRange = _safeComGetAttr(omObj, "Range")
		raw = _safeComGetAttr(omRange, "Text") if omRange is not None else ""
		eqText = _stripWordControlChars(raw or "")
	except Exception:
		pass
	if eqText:
		# Translators: Spoken when reading an inline or display equation inside a note.
		spoken = _("equation: {text}").format(text=eqText)
	else:
		# Translators: Spoken when reading an equation without extractable text.
		spoken = _("equation")
	return {"type": "omath", "text": eqText, "spoken": spoken}


def _serializeProseSubrange(
	subRange: Any,
	stripLeadingMark: bool = False,
	mark: str = "",
	stripMarkDigits: bool = False,
) -> list[dict[str, Any]]:
	"""
	Extracts ordered paragraph/list/hyperlink/unknown-object items from a plain COM subrange.

	:param subRange: Word COM Range spanning prose outside tables/shapes/OMaths.
	:param stripLeadingMark: True on the first span of a note to strip leading auto-mark \\x02.
	:param mark: Optional note reference mark for Option A seamless stripping.
	:param stripMarkDigits: True to strip leading reference digits from initial prose.
	:return: List of paragraph/item descriptors for speech and HTML output.
	"""
	if subRange is None:
		return []

	items: list[dict[str, Any]] = []
	paras = _safeComGetAttr(subRange, "Paragraphs")
	pCount = int(_safeComGetAttr(paras, "Count") or 0) if paras is not None else 0

	if pCount <= 0:
		raw = _safeComGetAttr(subRange, "Text") or ""
		if stripLeadingMark:
			raw = re.sub(r"^\x02+", "", raw)
		cleaned = _stripWordControlChars(raw)
		if stripMarkDigits and cleaned:
			cleaned = _stripLeadingMarkDigits(cleaned, mark)
		hasUnknown = any(ch in raw for ch in ("\x01", "\x08"))
		if cleaned or hasUnknown:
			# Translators: Spoken label for an unrecognized embedded object inside note prose.
			fallbackObj = _("embedded object") if hasUnknown else ""
			textOut = f"{cleaned} {fallbackObj}".strip() if cleaned and fallbackObj else (cleaned or fallbackObj)
			if textOut:
				items.append({"listPrefix": "", "listType": 0, "text": textOut, "links": []})
		return items

	for pIdx in range(1, min(pCount, MAX_PROSE_PARAGRAPHS) + 1):
		try:
			pObj = _getCollectionItem(paras, pIdx)
			pRange = _safeComGetAttr(pObj, "Range")
			if pRange is None:
				continue
			raw = _safeComGetAttr(pRange, "Text") or ""
			if stripLeadingMark and pIdx == 1:
				raw = re.sub(r"^\x02+", "", raw)

			lf = _safeComGetAttr(pRange, "ListFormat")
			listType = int(_safeComGetAttr(lf, "ListType") or 0) if lf is not None else 0
			rawPrefix = (_safeComGetAttr(lf, "ListString") or "").strip() if listType != 0 else ""
			isPuaGlyph = any(0xE000 <= ord(ch) <= 0xF8FF for ch in rawPrefix)
			isBullet = (listType == 2 or isPuaGlyph)
			listPrefix = "" if isBullet else rawPrefix

			links: list[dict[str, str]] = []
			hlCol = _safeComGetAttr(pRange, "Hyperlinks")
			hlCount = int(_safeComGetAttr(hlCol, "Count") or 0) if hlCol is not None else 0
			for hIdx in range(1, min(hlCount, 20) + 1):
				hl = _getCollectionItem(hlCol, hIdx)
				if hl is not None:
					hText = (_safeComGetAttr(hl, "TextToDisplay") or "").strip()
					hAddr = (_safeComGetAttr(hl, "Address") or _safeComGetAttr(hl, "SubAddress") or "").strip()
					if hText or hAddr:
						links.append({"text": hText or hAddr, "href": hAddr})

			hasUnknown = any(ch in raw for ch in ("\x01", "\x08"))
			cleaned = _stripWordControlChars(raw)
			if stripMarkDigits and pIdx == 1 and listType == 0 and cleaned:
				cleaned = _stripLeadingMarkDigits(cleaned, mark)

			if not cleaned and not links and not hasUnknown:
				continue

			unknownLabel = ""
			if hasUnknown:
				# Translators: Spoken when a paragraph contains an unrecognized inline or embedded object.
				unknownLabel = _("embedded object")
				fCol = _safeComGetAttr(pRange, "Fields")
				if int(_safeComGetAttr(fCol, "Count") or 0) > 0:
					firstField = _getCollectionItem(fCol, 1)
					fType = _safeComGetAttr(firstField, "Type")
					if fType is not None:
						# Translators: Spoken when a paragraph contains an embedded Word field object with type ID.
						unknownLabel = _("embedded field {typeId}").format(typeId=fType)

			items.append({
				"listPrefix": listPrefix,
				"listType": listType,
				"isBullet": isBullet,
				"text": cleaned,
				"links": links,
				"unknownLabel": unknownLabel,
			})
		except Exception:
			continue

	return items


def _stripLeadingMarkDigits(text: str, mark: str = "") -> str:
	"""
	Strips leading note mark characters/digits from initial prose for seamless Option A speech.

	:param text: Cleaned leading prose text.
	:param mark: Optional exact reference mark string.
	:return: Text with leading reference mark removed if safe.
	"""
	if not text:
		return ""
	if mark and text.startswith(mark):
		trimmed = text[len(mark):].lstrip(" \t\xa0.:)")
		if trimmed:
			return trimmed
	trimmed = re.sub(r"^\d+[\s\xa0\t]+", "", text)
	return trimmed if trimmed else text


def _serializeComTable(tbl: Any) -> dict[str, Any]:
	"""
	Extracts a bounded, merged-cell-safe representation of a Word Table COM object.

	:param tbl: Word Table COM object.
	:return: Table block descriptor dictionary.
	"""
	rowsCount = 0
	colsCount = 0
	try:
		rowsCount = int(_safeComGetAttr(_safeComGetAttr(tbl, "Rows"), "Count") or 0)
	except Exception:
		rowsCount = 0
	try:
		colsCount = int(_safeComGetAttr(_safeComGetAttr(tbl, "Columns"), "Count") or 0)
	except Exception:
		colsCount = 0

	cells: list[dict[str, Any]] = []
	truncated = False
	try:
		tblRange = _safeComGetAttr(tbl, "Range")
		cellsCol = _safeComGetAttr(tblRange, "Cells")
		totalCells = int(_safeComGetAttr(cellsCol, "Count") or 0) if cellsCol is not None else 0
		if totalCells > MAX_TABLE_CELLS:
			truncated = True
		for cIdx in range(1, min(totalCells, MAX_TABLE_CELLS) + 1):
			cellObj = _getCollectionItem(cellsCol, cIdx)
			if cellObj is None:
				continue
			rNum = int(_safeComGetAttr(cellObj, "RowIndex") or 1)
			cNum = int(_safeComGetAttr(cellObj, "ColumnIndex") or 1)
			cellRange = _safeComGetAttr(cellObj, "Range")
			cellRaw = (_safeComGetAttr(cellRange, "Text") or "") if cellRange is not None else ""
			# Strip trailing Word end-of-cell delimiter cleanly
			cellClean = _stripWordControlChars(re.sub(r"[\r\x07]+$", "", cellRaw))

			cellShapes: list[dict[str, Any]] = []
			if cellRange is not None:
				shpCol = _safeComGetAttr(cellRange, "InlineShapes")
				shpCnt = int(_safeComGetAttr(shpCol, "Count") or 0) if shpCol is not None else 0
				for sIdx in range(1, min(shpCnt, 20) + 1):
					shp = _getCollectionItem(shpCol, sIdx)
					if shp is not None:
						cellShapes.append(_describeComShape(shp))

			cellOmaths: list[dict[str, Any]] = []
			if cellRange is not None:
				omCol = _safeComGetAttr(cellRange, "OMaths")
				omCnt = int(_safeComGetAttr(omCol, "Count") or 0) if omCol is not None else 0
				for oIdx in range(1, min(omCnt, 20) + 1):
					om = _getCollectionItem(omCol, oIdx)
					if om is not None:
						cellOmaths.append(_describeComOMath(om))

			cells.append({
				"row": rNum,
				"col": cNum,
				"text": cellClean,
				"shapes": cellShapes,
				"omaths": cellOmaths,
			})
			rowsCount = max(rowsCount, rNum)
			colsCount = max(colsCount, cNum)
	except Exception as e:
		log.debugWarning(f"BOA NoteTable serialization warning: {e}")

	return {
		"type": "table",
		"rows": rowsCount,
		"cols": colsCount,
		"cells": cells,
		"truncated": truncated,
	}


def _collectAnchoredBlocks(noteRange: Any) -> list[tuple[int, int, str, Any]]:
	"""
	Collects top-level visual blocks (Tables, OMaths, InlineShapes, floating Shapes)
	inside a note Range sorted in exact document offset order without overlaps.

	:param noteRange: Word COM Range of a footnote or endnote.
	:return: Sorted non-overlapping list of (start, end, blockKind, comObject).
	"""
	rawBlocks: list[tuple[int, int, str, Any]] = []
	priority = {"table": 0, "omath": 1, "inlineshape": 2, "shape": 3}

	def _appendFromCol(colName: str, kind: str, useAnchor: bool = False) -> None:
		col = _safeComGetAttr(noteRange, colName)
		cnt = int(_safeComGetAttr(col, "Count") or 0) if col is not None else 0
		for i in range(1, min(cnt, MAX_RICH_OBJECTS) + 1):
			try:
				item = _getCollectionItem(col, i)
				if item is None:
					continue
				r = _safeComGetAttr(item, "Anchor" if useAnchor else "Range")
				if r is None:
					continue
				sPos = int(_safeComGetAttr(r, "Start") or 0)
				ePos = int(_safeComGetAttr(r, "End") or sPos)
				rawBlocks.append((sPos, max(sPos, ePos), kind, item))
			except Exception:
				continue

	_appendFromCol("Tables", "table", useAnchor=False)
	_appendFromCol("OMaths", "omath", useAnchor=False)
	_appendFromCol("InlineShapes", "inlineshape", useAnchor=False)
	_appendFromCol("ShapeRange", "shape", useAnchor=True)

	rawBlocks.sort(key=lambda b: (b[0], priority.get(b[2], 9), -(b[1] - b[0])))

	# Drop nested shapes/equations already inside an outer table or equation block
	filtered: list[tuple[int, int, str, Any]] = []
	for sPos, ePos, kind, obj in rawBlocks:
		if any(os <= sPos and ePos <= oe and (os, oe) != (sPos, ePos) for os, oe, _unused_k, _unused_o in filtered):
			continue
		if filtered and kind != "table" and filtered[-1][0] == sPos and filtered[-1][1] == ePos:
			continue
		filtered.append((sPos, ePos, kind, obj))
	return filtered


def extractStructuredNoteBlocks(noteRange: Any, mark: str = "", stripMarkDigits: bool = False) -> list[dict[str, Any]]:
	"""
	Walks a Word Footnote/Endnote COM Range strictly in document offset order
	and returns unified block descriptors usable for both speech and HTML rendering.

	:param noteRange: Word COM Range object of the note body.
	:param mark: Optional reference mark for Option A plain-prose trimming.
	:param stripMarkDigits: True when leading prose digits should be stripped after a spoken link.
	:return: Ordered list of block dictionaries ('prose', 'table', 'shape', 'omath').
	"""
	if noteRange is None:
		return []

	try:
		noteStart = int(_safeComGetAttr(noteRange, "Start") or 0)
		noteEnd = int(_safeComGetAttr(noteRange, "End") or noteStart)
	except Exception:
		return []

	blocks: list[dict[str, Any]] = []
	anchored = _collectAnchoredBlocks(noteRange)
	pos = noteStart
	isFirstProse = True

	def _emitProseSpan(startPos: int, endPos: int) -> None:
		nonlocal isFirstProse
		if endPos <= startPos:
			return
		try:
			sub = noteRange.Duplicate
			sub.SetRange(startPos, endPos)
			items = _serializeProseSubrange(
				sub,
				stripLeadingMark=isFirstProse,
				mark=mark,
				stripMarkDigits=(isFirstProse and stripMarkDigits),
			)
			isFirstProse = False
			if items:
				blocks.append({"type": "prose", "items": items})
		except Exception:
			pass

	for bStart, bEnd, kind, bObj in anchored:
		if bStart > pos:
			_emitProseSpan(pos, bStart)
		if kind == "table":
			blocks.append(_serializeComTable(bObj))
			isFirstProse = False
		elif kind in ("inlineshape", "shape"):
			blocks.append(_describeComShape(bObj))
			isFirstProse = False
		elif kind == "omath":
			blocks.append(_describeComOMath(bObj))
			isFirstProse = False
		pos = max(pos, bEnd)

	if pos < noteEnd:
		_emitProseSpan(pos, noteEnd)

	return blocks


def _stripCallbackCommands(seq: list[Any]) -> list[Any]:
	"""
	Removes Say All CallbackCommand items from nested sequences to protect tracking callbacks.

	:param seq: Speech sequence list.
	:return: Sequence safe to splice into Say All speech output.
	"""
	return [item for item in seq if "CallbackCommand" not in type(item).__name__]


def _blocksToSpeechItems(blocks: list[dict[str, Any]]) -> list[Any]:
	"""
	Converts ordered note block descriptors into an NVDA speech sequence respecting formatting config.

	:param blocks: Ordered list of blocks produced by extractStructuredNoteBlocks.
	:return: Flat list of spoken strings and speech commands.
	"""
	seq: list[Any] = []
	docFmt = config.conf.get("documentFormatting", {}) if hasattr(config, "conf") else {}
	reportTables = bool(docFmt.get("reportTables", True))
	reportCoords = bool(docFmt.get("reportTableCellCoords", True))
	reportLinks = bool(docFmt.get("reportLinks", True))
	reportLists = bool(docFmt.get("reportLists", True))

	for block in blocks:
		bType = block.get("type")
		if bType == "prose":
			for item in block.get("items", []):
				parts: list[str] = []
				prefix = item.get("listPrefix", "")
				isBullet = bool(item.get("isBullet", False))
				if reportLists:
					if isBullet:
						# Translators: Spoken marker before a bulleted list item inside a note.
						parts.append(_("bullet"))
					elif prefix:
						parts.append(prefix)
				textVal = item.get("text", "")
				links = item.get("links", [])
				if textVal:
					if links and reportLinks:
						# Annotate hyperlinks inline without breaking natural reading
						linkNames = {lnk["text"] for lnk in links if lnk.get("text")}
						if textVal in linkNames:
							# Translators: Spoken when an entire prose line is a hyperlink.
							parts.append(_("link: {text}").format(text=textVal))
						else:
							parts.append(textVal)
					else:
						parts.append(textVal)
				unknownLbl = item.get("unknownLabel", "")
				if unknownLbl:
					parts.append(unknownLbl)
				combined = " ".join(p for p in parts if p).strip()
				if combined:
					seq.append(combined)

		elif bType == "table":
			cells = block.get("cells", [])
			if reportTables and hasattr(speech, "getTableInfoSpeech"):
				oldTableInfo: dict[str, Any] | None = None
				tableId = id(block)
				colsCount = block.get("cols", 0)
				rowsCount = block.get("rows", 0)
				for cell in cells:
					tInfo: dict[str, Any] = {
						"table-id": tableId,
						"column-count": colsCount,
						"row-count": rowsCount,
					}
					if reportCoords:
						tInfo["column-number"] = cell.get("col", 1)
						tInfo["row-number"] = cell.get("row", 1)
					hdrSeq = speech.getTableInfoSpeech(tInfo, oldTableInfo, extraDetail=True)
					oldTableInfo = tInfo
					seq.extend([x for x in hdrSeq if x])
					cellText = cell.get("text", "")
					if cellText:
						seq.append(cellText)
					for shp in cell.get("shapes", []):
						seq.append(shp.get("spoken", ""))
					for om in cell.get("omaths", []):
						seq.append(om.get("spoken", ""))
				if oldTableInfo is not None:
					outSeq = speech.getTableInfoSpeech(None, oldTableInfo, extraDetail=True)
					seq.extend([x for x in outSeq if x])
			else:
				for cell in cells:
					cParts = [cell.get("text", "")]
					cParts.extend(shp.get("spoken", "") for shp in cell.get("shapes", []))
					cParts.extend(om.get("spoken", "") for om in cell.get("omaths", []))
					rowStr = " ".join(p for p in cParts if p).strip()
					if rowStr:
						seq.append(rowStr)
			if block.get("truncated"):
				# Translators: Spoken when a very large table inside a note was truncated.
				seq.append(_("table truncated"))

		elif bType in ("shape", "omath"):
			spoken = block.get("spoken", "")
			if spoken:
				seq.append(spoken)

	return [item for item in seq if item]


def buildNoteSpeechSequence(
	noteComObj: Any,
	noteKind: str,
	mark: str = "",
	includeLabel: bool = True,
	uiaRef: Any = None,
	rawFallbackText: str = "",
	useBeeps: bool = False,
	isSayAllContext: bool = False,
) -> list[Any]:
	"""
	Builds an interruptible, earcon-ready speech sequence reading a Footnote or Endnote 'as-is'
	across plain prose, UIA nested controls, tables, images/charts/OLE, equations, lists, and links.

	:param noteComObj: Word Footnote or Endnote COM object (or None on pure UIA fallback).
	:param noteKind: Either 'footnote' or 'endnote'.
	:param mark: Optional reference mark string.
	:param includeLabel: False for Option A seamless inline continuation after NVDA link speech.
	:param uiaRef: Optional NVDA UIA note reference NVDAObject.
	:param rawFallbackText: Plain fallback text if COM object is unavailable.
	:param useBeeps: True to wrap sequence with synchronized acoustic BeepCommands.
	:param isSayAllContext: True to strip inner CallbackCommands for Say All safety.
	:return: Flat NVDA speech sequence list.
	"""
	noteRange = _safeComGetAttr(noteComObj, "Range") if noteComObj is not None else None
	meta = inspectNoteStructure(noteRange, uiaRef=uiaRef) if (noteRange is not None or uiaRef is not None) else {"isComplex": False, "rawText": rawFallbackText}

	items: list[Any] = []
	isEndnote = (noteKind == "endnote")

	if includeLabel:
		if mark:
			if isEndnote:
				# Translators: Spoken prefix for an endnote with a reference mark.
				prefixLabel = _("Endnote {mark}:").format(mark=mark)
			else:
				# Translators: Spoken prefix for a footnote with a reference mark.
				prefixLabel = _("Footnote {mark}:").format(mark=mark)
		else:
			if isEndnote:
				# Translators: Spoken prefix for an endnote without a mark.
				prefixLabel = _("Endnote:")
			else:
				# Translators: Spoken prefix for a footnote without a mark.
				prefixLabel = _("Footnote:")
	else:
		prefixLabel = ""

	if meta.get("isComplex"):
		# Prefer UIA Tier 1 ONLY if UIA exposed real richness AND didn't silence COM tables/shapes/OMaths
		useUiaTier = False
		uiaFields = meta.get("uiaFields")
		if meta.get("hasUiaRich") and uiaFields is not None:
			uiaRolesPresent = {
				fc.field.get("role")
				for fc in uiaFields
				if isinstance(fc, textInfos.FieldCommand) and fc.command == "controlStart"
			}
			comSilenced = (
				(meta.get("tablesCount", 0) > 0 and controlTypes.Role.TABLE not in uiaRolesPresent)
				or ((meta.get("inlineShapesCount", 0) + meta.get("shapesCount", 0)) > 0
					and not uiaRolesPresent.intersection({controlTypes.Role.GRAPHIC, controlTypes.Role.CHART, controlTypes.Role.EMBEDDEDOBJECT}))
				or (meta.get("omathsCount", 0) > 0 and controlTypes.Role.MATH not in uiaRolesPresent)
			)
			if not comSilenced:
				useUiaTier = True

		if useUiaTier and uiaRef is not None:
			try:
				refTi = uiaRef.makeTextInfo(textInfos.POSITION_ALL)
				useCache = speech.SpeakTextInfoState(uiaRef)
				uiaSeq = list(speech.getTextInfoSpeech(
					refTi,
					useCache=useCache,
					reason=controlTypes.OutputReason.CARET,
					unit=textInfos.UNIT_STORY,
				))
				if prefixLabel:
					items.append(prefixLabel)
				items.extend(_stripCallbackCommands(uiaSeq) if isSayAllContext else uiaSeq)
			except Exception:
				items = []

		if not items and noteRange is not None:
			blocks = extractStructuredNoteBlocks(noteRange, mark=mark, stripMarkDigits=(not includeLabel))
			blockSeq = _blocksToSpeechItems(blocks)
			if blockSeq:
				if prefixLabel:
					items.append(prefixLabel)
				items.extend(blockSeq)

	if not items:
		# Fast plain-text fallback / clean path
		plain = _stripWordControlChars(meta.get("rawText") or rawFallbackText)
		if not plain and meta.get("isComplex"):
			plain = formatNoteContentsSummary(meta)
		if plain:
			if not includeLabel:
				items.append(_stripLeadingMarkDigits(plain, mark))
			elif prefixLabel:
				items.append(f"{prefixLabel} {plain}")
			else:
				items.append(plain)

	if not items:
		return []

	if isSayAllContext:
		items = _stripCallbackCommands(items)

	if useBeeps:
		return [
			EndUtteranceCommand(),
			BeepCommand(600, 40),
			EndUtteranceCommand(),
			*items,
			EndUtteranceCommand(),
			BeepCommand(400, 40),
			EndUtteranceCommand(),
		]
	return items


def _extractNoteMark(noteObj: Any, fallbackIndex: int | str | None = None) -> str:
	"""
	Extracts a clean reference mark from a Footnote/Endnote COM object,
	falling back to noteObj.Index or fallbackIndex when Word returns auto-mark byte \\x02.

	:param noteObj: Word Footnote or Endnote COM object.
	:param fallbackIndex: Optional explicit fallback index when COM Index is unavailable.
	:return: Clean reference mark string or empty string.
	"""
	if noteObj is None:
		return str(fallbackIndex) if fallbackIndex is not None else ""
	refObj = _safeComGetAttr(noteObj, "Reference")
	rawMark = (_safeComGetAttr(refObj, "Text") or "") if refObj is not None else ""
	cleanMark = _stripWordControlChars(rawMark)
	if cleanMark:
		return cleanMark
	comIdx = _safeComGetAttr(noteObj, "Index")
	if comIdx:
		return str(comIdx)
	return str(fallbackIndex) if fallbackIndex is not None else ""


def _getNoteDetailsAtCaret(obj: Any, noteKind: str) -> tuple[Any, str, str, Any] | None:
	"""
	Inspects the caret position specifically and exclusively for either a Footnote or an Endnote,
	returning the COM object (if available), reference mark, cleaned preview text, and optional UIA ref.

	:param obj: The Word document NVDAObject.
	:param noteKind: Either 'footnote' or 'endnote'.
	:return: Tuple of (noteComObj, referenceMark, cleanText, uiaRef) or None.
	"""
	if not _isCaretInMainStory(obj):
		return None

	isEndnote = (noteKind == "endnote")
	colAttr = "Endnotes" if isEndnote else "Footnotes"

	def _extractFromComNote(noteObj: Any) -> tuple[Any, str, str, Any] | None:
		if noteObj is None:
			return None
		mark = _extractNoteMark(noteObj)
		noteRange = _safeComGetAttr(noteObj, "Range")
		rawText = (_safeComGetAttr(noteRange, "Text") or "") if noteRange is not None else ""
		meta = inspectNoteStructure(noteRange) if noteRange is not None else None
		clean = cleanNotePreview(rawText, meta=meta, maxLen=0)
		if clean or (meta and meta.get("isComplex")):
			return (noteObj, mark, clean, None)
		return None

	try:
		# 1. Primary COM check via Word Selection (mutually exclusive between Footnotes and Endnotes)
		doc, selection, _unused_app = _getComWordObjects(obj)
		if selection is not None:
			try:
				noteCol = _safeComGetAttr(selection, colAttr)
				if noteCol and (_safeComGetAttr(noteCol, "Count") or 0) > 0:
					extracted = _extractFromComNote(_getCollectionItem(noteCol, 1))
					if extracted is not None:
						return extracted
			except Exception:
				pass

		# 2. TextInfo range check (Legacy COM Word fallback)
		ti = obj.makeTextInfo(textInfos.POSITION_CARET)
		ti.expand(textInfos.UNIT_CHARACTER)

		if hasattr(ti, "_rangeObj") and ti._rangeObj is not None:
			noteCol = _safeComGetAttr(ti._rangeObj, colAttr)
			if noteCol and (_safeComGetAttr(noteCol, "Count") or 0) > 0:
				extracted = _extractFromComNote(_getCollectionItem(noteCol, 1))
				if extracted is not None:
					return extracted

		# 3. UIA reference fallback (attach COM note object when matchable)
		if getReferenceFromPosition is not None and hasattr(obj, "UIAElement"):
			try:
				ref = getReferenceFromPosition(ti)
				if ref is not None:
					refIsEndnote = (getattr(ref, "role", None) == controlTypes.Role.ENDNOTE)
					if refIsEndnote == isEndnote:
						noteText = ""
						try:
							noteText = ref.UIATextPattern.DocumentRange.GetText(-1).strip()
						except Exception:
							pass
						if not noteText:
							try:
								noteText = ref.makeTextInfo(textInfos.POSITION_ALL).text.strip()
							except Exception:
								pass
						comNote = _findComNoteForUiaRef(doc, selection, noteKind, markHint="", refTextHint=noteText)
						if comNote is not None:
							mark = _extractNoteMark(comNote)
							noteRange = _safeComGetAttr(comNote, "Range")
							rawText = (_safeComGetAttr(noteRange, "Text") or "") if noteRange is not None else ""
							meta = inspectNoteStructure(noteRange, uiaRef=ref)
							clean = cleanNotePreview(rawText, meta=meta, maxLen=0) or noteText
							return (comNote, mark, clean, ref)
						if noteText:
							return (None, "", noteText, ref)
			except Exception:
				pass
	except Exception:
		pass
	return None


def _findComNoteForUiaRef(
	doc: Any,
	selection: Any,
	noteKind: str,
	markHint: str = "",
	refTextHint: str = "",
) -> Any:
	"""
	Resolves the Word COM Footnote or Endnote corresponding to a UIA reference position,
	supporting in-stream Say All runs where Selection remains at the paragraph start.

	:param doc: Word Document COM object.
	:param selection: Word Selection COM object.
	:param noteKind: Either 'footnote' or 'endnote'.
	:param markHint: Optional reference mark string (e.g. '1', 'ii').
	:param refTextHint: Optional UIA text preview inside the note reference.
	:return: Matching Footnote/Endnote COM object or None.
	"""
	if doc is None:
		return None
	colAttr = "Endnotes" if noteKind == "endnote" else "Footnotes"
	try:
		col = _safeComGetAttr(doc, colAttr)
		total = int(_safeComGetAttr(col, "Count") or 0) if col is not None else 0
		if total <= 0:
			return None

		selStart = _safeComGetAttr(selection, "Start") if selection is not None else 0
		if selStart is None:
			selStart = 0
		normMark = markHint.strip()
		cleanHint = _stripLeadingMarkDigits(_stripWordControlChars(refTextHint), normMark).lower()

		best: tuple[tuple[int, int], Any] | None = None
		for i in range(1, min(total, MAX_COM_SCAN) + 1):
			try:
				noteObj = _getCollectionItem(col, i)
				if noteObj is None:
					continue
				refObj = _safeComGetAttr(noteObj, "Reference")
				noteMark = _extractNoteMark(noteObj)
				refStart = int(_safeComGetAttr(refObj, "Start") or 0) if refObj is not None else 0
				noteRange = _safeComGetAttr(noteObj, "Range")
				noteClean = _stripLeadingMarkDigits(_stripWordControlChars(_safeComGetAttr(noteRange, "Text") or ""), noteMark).lower()

				score = 0
				markMatch = bool(normMark and noteMark == normMark)
				if markMatch:
					score += 400
				textMatch = False
				if cleanHint and noteClean:
					if cleanHint == noteClean:
						score += 800
						textMatch = True
					elif cleanHint[:60] in noteClean or noteClean[:60] in cleanHint:
						score += 400
						textMatch = True

				if not (markMatch or textMatch or total == 1):
					continue

				rank = (-score, abs(refStart - selStart))
				if best is None or rank < best[0]:
					best = (rank, noteObj)
			except Exception:
				continue

		if best is not None:
			return best[1]
	except Exception:
		pass
	return None


def _resolveNoteFromRangeCollection(col: Any, field: dict[str, Any] | None) -> Any:
	"""
	Resolves the specific COM Footnote or Endnote matching a Legacy Word ControlField
	when a single line/range contains multiple annotations.

	:param col: Word Range.Footnotes or Range.Endnotes collection.
	:param field: NVDA ControlField dictionary containing 'value' and/or 'name'.
	:return: Matching COM note item or None.
	"""
	if col is None:
		return None
	total = int(_safeComGetAttr(col, "Count") or 0)
	if total <= 0:
		return None
	if total == 1 or not field:
		return _getCollectionItem(col, 1)

	candidates: list[str] = []
	valStr = str(field.get("value") or "").strip()
	nameStr = str(field.get("name") or "").strip()
	if valStr:
		candidates.append(valStr)
	if nameStr:
		candidates.append(nameStr)
		# Extract trailing token from e.g. 'footnote reference 2'
		tailMatch = re.search(r"(\S+)$", nameStr)
		if tailMatch:
			candidates.append(tailMatch.group(1))

	for i in range(1, min(total, MAX_RICH_OBJECTS) + 1):
		try:
			item = _getCollectionItem(col, i)
			if item is None:
				continue
			refObj = _safeComGetAttr(item, "Reference")
			itemMark = (_safeComGetAttr(refObj, "Text") or "").strip() if refObj is not None else ""
			if itemMark and itemMark in candidates:
				return item
		except Exception:
			continue

	return _getCollectionItem(col, 1)


def getFootnoteAtCaret(obj: Any) -> tuple[Any, str, str] | None:
	"""
	Inspects the caret position specifically and exclusively for a Footnote.
	Guaranteed not to capture or confuse with Endnotes.

	:param obj: The Word document NVDAObject.
	:return: Tuple of (footnoteComObj, referenceMark, text) or None.
	"""
	details = _getNoteDetailsAtCaret(obj, "footnote")
	if details is None:
		return None
	fnObj, mark, text, _unused_ref = details
	return (fnObj, mark, text)


def getEndnoteAtCaret(obj: Any) -> tuple[Any, str, str] | None:
	"""
	Inspects the caret position specifically and exclusively for an Endnote.
	Guaranteed not to capture or confuse with Footnotes.

	:param obj: The Word document NVDAObject.
	:return: Tuple of (endnoteComObj, referenceMark, text) or None.
	"""
	details = _getNoteDetailsAtCaret(obj, "endnote")
	if details is None:
		return None
	enObj, mark, text, _unused_ref = details
	return (enObj, mark, text)


def _readComCommentFields(cm: Any) -> tuple[str, str, int, str, bool]:
	"""
	Reads author, body text, reply thread info, and resolved state from a Word Comment COM object.

	:param cm: The Word Comment COM object.
	:return: Tuple of (author, text, repliesCount, latestReply, isDone).
	"""
	if cm is None:
		return ("", "", 0, "", False)

	isDone = bool(_safeComGetAttr(cm, "Done"))
	author = (_safeComGetAttr(cm, "Author") or "").strip()
	cmRange = _safeComGetAttr(cm, "Range")
	rawText = _safeComGetAttr(cmRange, "Text") if cmRange is not None else ""
	# Normalize Word 365 non-breaking spaces (\xa0) to standard spaces for clean speech output
	text = (rawText or "").strip().replace("\xa0", " ")

	replies = _safeComGetAttr(cm, "Replies")
	repliesCount = 0
	latestReply = ""
	if replies is not None:
		try:
			repliesCount = _safeComGetAttr(replies, "Count") or 0
			if repliesCount > 0:
				latestItem = _getCollectionItem(replies, repliesCount)
				latestRange = _safeComGetAttr(latestItem, "Range")
				rawReply = _safeComGetAttr(latestRange, "Text") if latestRange is not None else ""
				latestReply = (rawReply or "").strip().replace("\xa0", " ")
		except Exception:
			pass

	return (author, text, repliesCount, latestReply, isDone)


def _extractComCommentDetails(cm: Any, ignoreResolved: bool) -> tuple[Any, str, str, int, str] | None:
	"""
	Extracts author, body text, and reply thread metadata from a Word Comment COM object.

	:param cm: The Word Comment COM object.
	:param ignoreResolved: Whether to return None if the comment is marked resolved/done.
	:return: Tuple of (commentComObj, author, text, repliesCount, latestReply) or None.
	"""
	if cm is None:
		return None
	author, text, repliesCount, latestReply, isDone = _readComCommentFields(cm)
	if ignoreResolved and isDone:
		return None
	if not text:
		return None
	return (cm, author, text, repliesCount, latestReply)


def _findComCommentAtCaret(obj: Any, authorHint: str = "", ignoreResolved: bool = True) -> Any:
	"""
	Finds the COM Comment object active at the current Word caret selection.
	Tries Selection.Comments first, then scans doc.Comments by Scope range containment
	because Word COM Selection.Comments returns 0 when a collapsed caret sits inside
	the commented words rather than on the trailing anchor reference mark.

	:param obj: The Word document NVDAObject.
	:param authorHint: Optional author string from UIA to break ties on nested comments.
	:param ignoreResolved: Whether to skip resolved/done comments.
	:return: Matching Word Comment COM object or None.
	"""
	doc, selection, _unused_app = _getComWordObjects(obj)
	if selection is not None:
		try:
			cmCol = _safeComGetAttr(selection, "Comments")
			if cmCol and (_safeComGetAttr(cmCol, "Count") or 0) > 0:
				cm = _getCollectionItem(cmCol, 1)
				if cm is not None and not (ignoreResolved and _safeComGetAttr(cm, "Done")):
					return cm
		except Exception:
			pass

	if doc is None or selection is None:
		return None

	try:
		docComments = _safeComGetAttr(doc, "Comments")
		total = _safeComGetAttr(docComments, "Count") or 0
		if total <= 0:
			return None

		selStart = _safeComGetAttr(selection, "Start")
		selEnd = _safeComGetAttr(selection, "End")
		selStory = _safeComGetAttr(selection, "StoryType")
		if selStart is None:
			return None
		if selEnd is None:
			selEnd = selStart

		bestMatch: tuple[tuple[int, int], Any] | None = None
		normAuthor = authorHint.strip().lower()

		for i in range(1, min(total, MAX_COM_SCAN) + 1):
			try:
				cm = _getCollectionItem(docComments, i)
				if cm is None:
					continue
				if ignoreResolved and _safeComGetAttr(cm, "Done"):
					continue
				scope = _safeComGetAttr(cm, "Scope")
				if scope is None:
					continue
				scopeStory = _safeComGetAttr(scope, "StoryType")
				if selStory is not None and scopeStory is not None and scopeStory != selStory:
					continue
				cStart = _safeComGetAttr(scope, "Start")
				cEnd = _safeComGetAttr(scope, "End")
				if cStart is None or cEnd is None:
					continue

				# Strict interior/anchor check: never trigger on the space immediately after cEnd ('out of comment')
				isPointAnchor = (cStart == cEnd and selStart == cStart and selEnd == cStart)
				isCollapsedInside = (selStart == selEnd and cStart <= selStart < cEnd)
				isRangeOverlap = (selStart < selEnd and cStart < selEnd and selStart < cEnd)
				if not (isPointAnchor or isCollapsedInside or isRangeOverlap):
					continue

				cmAuthor = (_safeComGetAttr(cm, "Author") or "").strip().lower()
				authorMismatch = 0 if (not normAuthor or cmAuthor == normAuthor) else 1
				rank = (authorMismatch, cEnd - cStart)
				if bestMatch is None or rank < bestMatch[0]:
					bestMatch = (rank, cm)
			except Exception:
				continue

		if bestMatch is not None:
			return bestMatch[1]
	except Exception:
		pass
	return None


def _findComCommentForRun(
	obj: Any,
	spanText: str = "",
	authorHint: str = "",
	rangeObj: Any = None,
) -> Any:
	"""
	Finds the COM Comment object corresponding to a TextInfo run during Say All or line reading.
	Matches doc.Comments Scope against UIA commented span text, Non-UIA COM Range offsets,
	author, and caret proximity.

	:param obj: The Word document NVDAObject.
	:param spanText: Document text inside the commented run from UIA.
	:param authorHint: Optional author string from UIA.
	:param rangeObj: Optional Word COM Range from Legacy Word TextInfo.
	:return: Matching Word Comment COM object or None.
	"""
	doc, selection, _unused_app = _getComWordObjects(obj)
	if doc is None:
		return None

	try:
		docComments = _safeComGetAttr(doc, "Comments")
		total = _safeComGetAttr(docComments, "Count") or 0
		if total <= 0:
			return None

		selStart = _safeComGetAttr(selection, "Start") if selection is not None else 0
		if selStart is None:
			selStart = 0
		selStory = _safeComGetAttr(selection, "StoryType") if selection is not None else WD_MAIN_TEXT_STORY
		rStart = _safeComGetAttr(rangeObj, "Start") if rangeObj is not None else None
		rEnd = _safeComGetAttr(rangeObj, "End") if rangeObj is not None else None
		rStory = _safeComGetAttr(rangeObj, "StoryType") if rangeObj is not None else None
		refStory = rStory if rStory is not None else selStory
		anchorPos = rStart if rStart is not None else selStart

		cleanSpan = spanText.replace("\xa0", " ").strip().lower()
		normAuthor = authorHint.strip().lower()

		bestMatch: tuple[tuple[int, int], Any] | None = None

		for i in range(1, min(total, MAX_COM_SCAN) + 1):
			try:
				cm = _getCollectionItem(docComments, i)
				if cm is None:
					continue
				scope = _safeComGetAttr(cm, "Scope")
				if scope is None:
					continue
				scopeStory = _safeComGetAttr(scope, "StoryType")
				if refStory is not None and scopeStory is not None and scopeStory != refStory:
					continue

				cStart = _safeComGetAttr(scope, "Start") or 0
				cEnd = _safeComGetAttr(scope, "End") or 0
				scopeText = (_safeComGetAttr(scope, "Text") or "").replace("\xa0", " ").strip().lower()
				cmAuthor = (_safeComGetAttr(cm, "Author") or "").strip().lower()

				score = 0
				rangeMatched = False
				if rStart is not None and rEnd is not None:
					if (cStart < rEnd and cEnd > rStart) or (cStart == cEnd and rStart <= cStart <= rEnd):
						score += 1000
						rangeMatched = True
				if cStart <= selStart < cEnd:
					score += 900
				spanMatched = False
				if cleanSpan and scopeText:
					if cleanSpan == scopeText:
						score += 500
						spanMatched = True
					elif cleanSpan in scopeText or scopeText in cleanSpan:
						score += 250
						spanMatched = True
				authorMatched = bool(normAuthor and cmAuthor == normAuthor)
				if authorMatched:
					score += 100

				# Require caret containment, Non-UIA range intersection, span overlap, or unique match
				if not (
					rangeMatched
					or (cStart <= selStart < cEnd)
					or spanMatched
					or (authorMatched and not cleanSpan)
					or total == 1
				):
					continue

				rank = (-score, abs(cStart - anchorPos))
				if bestMatch is None or rank < bestMatch[0]:
					bestMatch = (rank, cm)
			except Exception:
				continue

		if bestMatch is not None:
			return bestMatch[1]
	except Exception:
		pass
	return None


def getCommentAtCaret(obj: Any, ignoreResolved: bool = True) -> tuple[Any, str, str, int, str] | None:
	"""
	Inspects the caret position for a Comment.
	Works reliably across Modern Word 365 UIA and legacy COM.

	:param obj: The Word document NVDAObject.
	:param ignoreResolved: Whether to ignore resolved/done comments.
	:return: Tuple of (commentComObj, author, text, repliesCount, latestReply) or None.
	"""
	if not _isCaretInMainStory(obj):
		return None
	try:
		# 1. Native UIA Comment Check (Modern Word 365 only)
		if getCommentInfoFromPosition is not None and hasattr(obj, "UIAElement"):
			isUIA = False
			try:
				ti = obj.makeTextInfo(textInfos.POSITION_CARET)
				isUIA = True
				commentInfo = getCommentInfoFromPosition(ti)
				if commentInfo and commentInfo.get("comment"):
					author = commentInfo.get("author", "").strip()
					text = commentInfo.get("comment", "").strip().replace("\xa0", " ")
					repliesCount = 0
					latestReply = ""

					# Enrich with real comment body, author, resolved state, and replies via COM
					cm = _findComCommentAtCaret(obj, authorHint=author, ignoreResolved=False)
					if cm is not None:
						comAuthor, comText, repliesCount, latestReply, isDone = _readComCommentFields(cm)
						if ignoreResolved and isDone:
							return None
						commentInfo["done"] = isDone
						cmIdx = _safeComGetAttr(cm, "Index")
						if cmIdx is not None:
							commentInfo["index"] = cmIdx
						if comText:
							text = comText
						if not author:
							author = comAuthor

					if text:
						return (commentInfo, author, text, repliesCount, latestReply)
				elif isUIA:
					# UIA explicitly checked and verified NO comment is at this caret position.
					# Do NOT fall through to COM selection which produces false-positive boundary touches
					# on the trailing space/punctuation immediately after a comment!
					return None
			except Exception:
				pass

		# 2. Primary check via Word Selection / doc.Comments Scope (COM)
		cm = _findComCommentAtCaret(obj, ignoreResolved=ignoreResolved)
		if cm is not None:
			details = _extractComCommentDetails(cm, ignoreResolved)
			if details is not None:
				return details

		# 3. TextInfo range check (Legacy Word fallback)
		ti = obj.makeTextInfo(textInfos.POSITION_CARET)
		ti.expand(textInfos.UNIT_CHARACTER)

		if hasattr(ti, "_rangeObj") and ti._rangeObj is not None:
			cmCol = _safeComGetAttr(ti._rangeObj, "Comments")
			if cmCol and cmCol.Count > 0:
				details = _extractComCommentDetails(_getCollectionItem(cmCol, 1), ignoreResolved)
				if details is not None:
					return details
	except Exception:
		pass
	return None


_boaWordTextInfoClasses = {}


def _getBOAWordTextInfoClass(baseClass: type) -> type:
	"""
	Dynamically constructs or retrieves a cached subclass of baseClass
	that intercepts getFormatFieldSpeech and getControlFieldSpeech for in-stream reading.
	Architectural Why: This ensures footnotes, endnotes, and comments are spoken directly
	at their reference markers during continuous reading and Say All, completely eliminating
	the timing defect where annotations were spoken at the end of the line.

	:param baseClass: The base TextInfo class to subclass.
	:return: Cached BOAWordTextInfo subclass of baseClass.
	"""
	if baseClass in _boaWordTextInfoClasses:
		return _boaWordTextInfoClasses[baseClass]
	if getattr(baseClass, "_isBOAWordTextInfo", False):
		return baseClass

	class BOAWordTextInfo(baseClass):
		"""
		TextInfo subclass that injects UIA annotation attributes and formats in-stream
		footnote, endnote, and comment speech during Say All and continuous reading.
		"""

		_isBOAWordTextInfo = True

		def _isBulkSpeechContext(self, kwargs: dict[str, Any]) -> bool:
			"""
			Determines whether speech is being generated for Say All or bulk/line/paragraph navigation.

			:param kwargs: Keyword arguments from getFormatFieldSpeech or getControlFieldSpeech.
			:return: True when reading via Say All, line, paragraph, or reading chunk.
			"""
			reason = kwargs.get("reason")
			unit = kwargs.get("unit")
			return bool(
				reason == controlTypes.OutputReason.SAYALL
				or (hasattr(reason, "value") and reason.value == controlTypes.OutputReason.SAYALL.value)
				or unit in (textInfos.UNIT_LINE, textInfos.UNIT_PARAGRAPH, textInfos.UNIT_READINGCHUNK)
			)

		def _getFormatFieldAtRange(self, textRange: Any, formatConfig: Any, *args: Any, **kwargs: Any) -> Any:
			"""
			Injects 'footnote' and 'endnote' format flags into FormatField when Word 365 UIA
			exposes annotation types on a text range, enabling in-stream speech at the marker.

			:param textRange: The UIA text range being inspected.
			:param formatConfig: NVDA document formatting configuration.
			:return: FormatChange FieldCommand or None.
			"""
			fieldCmd = None
			if hasattr(super(BOAWordTextInfo, self), "_getFormatFieldAtRange"):
				fieldCmd = super(BOAWordTextInfo, self)._getFormatFieldAtRange(textRange, formatConfig, *args, **kwargs)
			try:
				import UIAHandler
				from UIAHandler.utils import getUIATextAttributeValueFromRange, UIAMixedAttributeError
				ignoreMixed = kwargs.get("ignoreMixedValues", False)
				try:
					typesVal = getUIATextAttributeValueFromRange(
						textRange,
						UIAHandler.UIA_AnnotationTypesAttributeId,
						ignoreMixedValues=ignoreMixed,
					)
				except UIAMixedAttributeError:
					raise
				except Exception:
					typesVal = None
				if typesVal and typesVal != UIAHandler.handler.reservedNotSupportedValue:
					if not isinstance(typesVal, (tuple, list)):
						typesVal = (typesVal,)
					isFootnote = (UIAHandler.AnnotationType_Footnote in typesVal)
					isEndnote = (UIAHandler.AnnotationType_Endnote in typesVal)
					if isFootnote or isEndnote:
						if fieldCmd is None or not hasattr(fieldCmd, "field") or fieldCmd.field is None:
							formatField = textInfos.FormatField()
							fieldCmd = textInfos.FieldCommand("formatChange", formatField)
						if isFootnote:
							fieldCmd.field["footnote"] = True
						if isEndnote:
							fieldCmd.field["endnote"] = True
				# Capture the commented run's text for accurate COM Scope matching during continuous reading
				if fieldCmd is not None and getattr(fieldCmd, "field", None) and fieldCmd.field.get("comment"):
					try:
						spanText = textRange.GetText(200)
						if spanText:
							fieldCmd.field["_boaCommentSpan"] = spanText
					except Exception:
						pass
			except Exception as e:
				# UIAMixedAttributeError must propagate to split the text range
				if "MixedAttributeError" in type(e).__name__:
					raise
			return fieldCmd

		def getFormatFieldSpeech(self, attrs: Any, *args: Any, **kwargs: Any) -> list[Any]:
			"""
			Intercepts format-field speech to filter native comment entry noise during caret
			navigation and inject in-stream comments/footnotes/endnotes during continuous reading.

			:param attrs: FormatField attributes dictionary.
			:return: Modified NVDA speech sequence.
			"""
			seq = super(BOAWordTextInfo, self).getFormatFieldSpeech(attrs, *args, **kwargs)
			try:
				if not _isCaretInMainStory(self.obj):
					return seq

				isSayAllOrBulk = self._isBulkSpeechContext(kwargs)
				if isSayAllOrBulk and self.obj is not None:
					# Stamp bulk-read timestamp regardless of sayall_reading_mode so event_caret
					# never leaks post-line/paragraph announcements when continuous reading is Off.
					self.obj._lastBulkReadTime = time.monotonic()

				if not isSayAllOrBulk:
					# Character / caret navigation mode:
					# Filter out NVDA core's default 'has comment' entry announcements
					# so the character is spoken first cleanly without being overshadowed,
					# while preserving 'out of comment' exit announcements.
					cmMode = boa_config.get_feature_state("word", "comment_reading_mode")
					if cmMode != "native" and isinstance(seq, list):
						def _shouldKeep(item: Any) -> bool:
							if not isinstance(item, str):
								return True
							s = item.lower()
							if "out of" in s:
								return True
							if "has comment" in s or s == "comment":
								return False
							return True
						seq = [item for item in seq if _shouldKeep(item)]
					return seq

				sayallMode = boa_config.get_feature_state("word", "sayall_reading_mode")
				if sayallMode not in ("speech", "earcons"):
					return seq

				useBeeps = (sayallMode == "earcons")

				# 1. In-stream Comment reading during Say All and continuous reading
				sayallCm = boa_config.get_feature_state("word", "sayall_read_comments")
				if sayallCm and attrs and attrs.get("comment"):
					sayallIgnoreResolved = bool(boa_config.get_feature_state("word", "sayall_ignore_resolved"))
					spanText = attrs.get("_boaCommentSpan", "") if isinstance(attrs, dict) else ""
					author = ""
					text = ""
					hasReplies = False
					latestReply = ""
					isDone = (attrs.get("comment") == getattr(getattr(textInfos, "CommentType", None), "RESOLVED", object()))

					# Primary: UIA comment retrieval (Modern Word 365)
					if getCommentInfoFromPosition is not None and hasattr(self.obj, "UIAElement"):
						try:
							commentInfo = getCommentInfoFromPosition(self)
							if commentInfo and commentInfo.get("comment"):
								author = commentInfo.get("author", "").strip()
								text = commentInfo.get("comment", "").strip().replace("\xa0", " ")
						except Exception:
							pass

					# Fallback or enrichment via COM (matches doc.Comments Scope even when selection sits at line start
					# or on Legacy Non-UIA Word where self._rangeObj provides the active range bounds)
					cm = _findComCommentForRun(
						self.obj,
						spanText=spanText,
						authorHint=author,
						rangeObj=getattr(self, "_rangeObj", None),
					)
					if cm is not None:
						comAuthor, comText, repliesCount, latestReply, comDone = _readComCommentFields(cm)
						isDone = isDone or comDone
						if comText:
							text = comText
						if not author:
							author = comAuthor
						hasReplies = (repliesCount > 0)

					if sayallIgnoreResolved and isDone:
						if isinstance(seq, list):
							seq = [item for item in seq if not (isinstance(item, str) and "comment" in item.lower())]
					elif text:
						# De-duplicate: Ensure comment is spoken only ONCE per comment span
						cmKey = (author, text[:40])
						lastCmKey = getattr(self.obj, "_lastSpokenInStreamCommentKey", None)
						if lastCmKey == cmKey:
							return seq
						self.obj._lastSpokenInStreamCommentKey = cmKey

						latestText = latestReply if (hasReplies and latestReply) else text
						if author:
							if hasReplies:
								# Translators: Spoken in-stream during Say All when encountering a comment with author and replies.
								msg = _("Comment by {author}: {text}, has replies").format(author=author, text=latestText)
							else:
								# Translators: Spoken in-stream during Say All when encountering a comment with author.
								msg = _("Comment by {author}: {text}").format(author=author, text=latestText)
						else:
							if hasReplies:
								# Translators: Spoken in-stream during Say All when encountering a comment with replies.
								msg = _("Comment: {text}, has replies").format(text=latestText)
							else:
								# Translators: Spoken in-stream during Say All when encountering a comment.
								msg = _("Comment: {text}").format(text=latestText)

						richSeq = formatBeepSpeechSequence([msg], useBeeps=useBeeps)
						replaced = False
						if isinstance(seq, list):
							for idx, item in enumerate(seq):
								if isinstance(item, str) and "comment" in item.lower():
									seq = seq[:idx] + richSeq + seq[idx + 1:]
									replaced = True
									break
						if not replaced:
							if isinstance(seq, list):
								seq.extend(richSeq)
							else:
								seq = richSeq

				# 2. In-stream Footnote & Endnote reading (Modern Word 365 UIA + COM structure enrichment)
				sayallFn = boa_config.get_feature_state("word", "sayall_read_footnotes")
				sayallEn = boa_config.get_feature_state("word", "sayall_read_endnotes")
				if (
					(sayallFn or sayallEn)
					and attrs
					and ("footnote" in attrs or "endnote" in attrs)
					and getReferenceFromPosition is not None
					and hasattr(self.obj, "UIAElement")
				):
					try:
						ref = getReferenceFromPosition(self)
						if ref:
							isEndnote = (getattr(ref, "role", None) == controlTypes.Role.ENDNOTE or "endnote" in attrs)
							if (isEndnote and not sayallEn) or (not isEndnote and not sayallFn):
								return seq

							noteKind = "endnote" if isEndnote else "footnote"
							refText = ""
							try:
								refText = ref.UIATextPattern.DocumentRange.GetText(-1).strip()
							except Exception:
								pass
							if not refText:
								try:
									refText = ref.makeTextInfo(textInfos.POSITION_ALL).text.strip()
								except Exception:
									pass

							refLink = getattr(self.obj, "_lastSpokenRefLinkName", "") or ""
							self.obj._lastSpokenRefLinkName = None
							markMatch = re.search(r"(?:footnote|endnote)\s+reference\s+(\S+)$", refLink, re.I)
							markHint = markMatch.group(1).strip() if markMatch else ""
							if not markHint:
								try:
									markHint = (self.text or "").strip()
								except Exception:
									pass

							doc, selection, _unused_app = _getComWordObjects(self.obj)
							noteComObj = _findComNoteForUiaRef(
								doc,
								selection,
								noteKind,
								markHint=markHint,
								refTextHint=refText,
							)
							comIdx = str(_safeComGetAttr(noteComObj, "Index") or "")
							noteKey = (noteKind, comIdx, markHint, (refText or "")[:80])
							lastNote = getattr(self.obj, "_lastSpokenInStreamNote", None)
							if lastNote == noteKey:
								return seq

							if not refText and noteComObj is None:
								return seq

							self.obj._lastSpokenInStreamNote = noteKey
							# Seamless Inline Flow (Option A): if NVDA already spoke "Footnote/Endnote reference X",
							# continue directly into the note content without repeating "Footnote: 1".
							useSeamless = bool(
								refLink
								and (
									("footnote" in refLink.lower() and not isEndnote)
									or ("endnote" in refLink.lower() and isEndnote)
								)
							)
							richSeq = buildNoteSpeechSequence(
								noteComObj,
								noteKind,
								mark=markHint,
								includeLabel=(not useSeamless),
								uiaRef=ref,
								rawFallbackText=refText,
								useBeeps=useBeeps,
								isSayAllContext=True,
							)
							if richSeq:
								seq.extend(richSeq)
					except Exception:
						pass
			except Exception as e:
				log.debugWarning(f"BOA In-Stream Format Speech error: {e}")
			return seq

		def getControlFieldSpeech(self, field: Any, *args: Any, **kwargs: Any) -> list[Any]:
			"""
			Intercepts control-field speech to track native footnote/endnote reference links
			for seamless inline flow and handle legacy COM Word in-stream rich fallback.

			:param field: ControlField attributes dictionary.
			:return: Modified NVDA speech sequence.
			"""
			seq = super(BOAWordTextInfo, self).getControlFieldSpeech(field, *args, **kwargs)
			try:
				if not _isCaretInMainStory(self.obj):
					return seq

				isSayAllOrBulk = self._isBulkSpeechContext(kwargs)
				if isSayAllOrBulk and self.obj is not None:
					self.obj._lastBulkReadTime = time.monotonic()

				# Track native reference link announcement for seamless inline flow in getFormatFieldSpeech
				if field:
					linkName = field.get("name") or ""
					if linkName and ("footnote reference" in linkName.lower() or "endnote reference" in linkName.lower()):
						self.obj._lastSpokenRefLinkName = linkName

				# Strictly limit in-stream control-field note injection to Say All / bulk navigation
				# so Legacy COM character arrows leave announcements cleanly to event_caret.
				if not isSayAllOrBulk:
					return seq

				sayallMode = boa_config.get_feature_state("word", "sayall_reading_mode")
				sayallFn = boa_config.get_feature_state("word", "sayall_read_footnotes")
				sayallEn = boa_config.get_feature_state("word", "sayall_read_endnotes")
				if sayallMode not in ("speech", "earcons") or not field:
					return seq

				role = field.get("role")
				extendedRole = field.get("extendedRole")
				isFootnoteRole = (role == controlTypes.Role.FOOTNOTE or extendedRole == controlTypes.Role.FOOTNOTE)
				isEndnoteRole = (role == controlTypes.Role.ENDNOTE or extendedRole == controlTypes.Role.ENDNOTE)

				if (isFootnoteRole and sayallFn) or (isEndnoteRole and sayallEn):
					noteKind = "endnote" if isEndnoteRole else "footnote"
					colAttr = "Endnotes" if isEndnoteRole else "Footnotes"
					useBeeps = (sayallMode == "earcons")

					noteObj = None
					fallbackText = ""
					mark = str(field.get("value") or field.get("name") or "").strip()

					if hasattr(self, "_rangeObj") and self._rangeObj is not None:
						try:
							col = _safeComGetAttr(self._rangeObj, colAttr)
							noteObj = _resolveNoteFromRangeCollection(col, field)
							if noteObj is not None:
								comMark = _extractNoteMark(noteObj)
								if comMark:
									mark = comMark
						except Exception:
							pass

					if noteObj is None:
						noteData = _getNoteDetailsAtCaret(self.obj, noteKind)
						if noteData is not None:
							noteObj, comMark, fallbackText, _unused_ref = noteData
							if comMark:
								mark = comMark

					if noteObj is not None or fallbackText:
						comIdx = str(_safeComGetAttr(noteObj, "Index") or "")
						noteKey = (noteKind, comIdx, mark, fallbackText[:80])
						if getattr(self.obj, "_lastSpokenInStreamNote", None) == noteKey:
							return seq
						self.obj._lastSpokenInStreamNote = noteKey

						richSeq = buildNoteSpeechSequence(
							noteObj,
							noteKind,
							mark=mark,
							includeLabel=True,
							rawFallbackText=fallbackText,
							useBeeps=useBeeps,
							isSayAllContext=True,
						)
						if richSeq:
							return richSeq
			except Exception as e:
				log.debugWarning(f"BOA In-Stream Note Speech error: {e}")
			return seq

	BOAWordTextInfo.__name__ = f"BOA_{baseClass.__name__}"
	_boaWordTextInfoClasses[baseClass] = BOAWordTextInfo
	return BOAWordTextInfo


class BOAWordNotesCommentsOverlay(object):
	"""
	An NVDAObject overlay that provides synchronized character/word caret-landing reading
	and in-stream speech interception for Say All and continuous reading in Microsoft Word.
	Architectural Rule: Does NOT define __init__ because NVDA mixes in overlay classes
	dynamically on existing objects without invoking __init__.
	"""

	@property
	def TextInfo(self) -> Any:
		"""
		Returns the wrapped TextInfo class for in-stream annotation speech interception.

		:return: Cached BOAWordTextInfo subclass or None.
		"""
		baseCls = getattr(super(BOAWordNotesCommentsOverlay, self), "TextInfo", None)
		if baseCls:
			return _getBOAWordTextInfoClass(baseCls)
		return None

	def makeTextInfo(self, position: Any) -> Any:
		"""
		Overrides makeTextInfo to wrap the generated TextInfo instance with BOAWordTextInfo,
		enabling in-stream speech interception for Say All and continuous reading.

		:param position: NVDA TextInfo position constant or bookmark.
		:return: Wrapped TextInfo instance or None.
		"""
		ti = super(BOAWordNotesCommentsOverlay, self).makeTextInfo(position)
		if ti is not None:
			ti.__class__ = _getBOAWordTextInfoClass(ti.__class__)
		return ti

	def event_caret(self, **kwargs: Any) -> None:
		"""
		Event handler triggered by NVDA after the caret naturally moves in Word.
		Calls the base handler first, then performs synchronous character/word caret-landing check.
		Skips execution during active or recently-ended Say All and bulk/line/paragraph navigation.
		"""
		# Always call base event_caret to ensure native NVDA navigation is completely untouched
		super(BOAWordNotesCommentsOverlay, self).event_caret(**kwargs)

		# If cursor is inside a footnote, endnote, comment pane, or other secondary story,
		# do not trigger inline note reading (user is already reading/editing inside it)
		if not _isCaretInMainStory(self):
			return

		# Reset in-stream Say All de-duplication caches on natural caret moves
		self._lastSpokenInStreamNote = None
		self._lastSpokenInStreamCommentKey = None
		batchSeq = getattr(self, "_caretBatchSeq", 0) + 1
		self._caretBatchSeq = batchSeq

		now = time.monotonic()

		# Skip caret-landing during active Say All streaming (and brief post-stop cooldown)
		try:
			from speech.sayAll import SayAllHandler
			if SayAllHandler is not None and SayAllHandler.isRunning():
				self._lastSayAllActiveTime = now
				return
		except Exception:
			pass
		if (now - getattr(self, "_lastSayAllActiveTime", 0.0)) < 0.35:
			return

		# Skip caret-landing when the caret move was triggered by line/paragraph/chunk navigation
		if (now - getattr(self, "_lastBulkReadTime", 0.0)) < 0.25:
			return

		# Fetch user preferences for character/word caret-landing mode
		fnMode = boa_config.get_feature_state("word", "footnote_reading_mode")
		enMode = boa_config.get_feature_state("word", "endnote_reading_mode")
		cmMode = boa_config.get_feature_state("word", "comment_reading_mode")

		# If all caret-landing modes are disabled, exit immediately with zero processing
		if fnMode == "native" and enMode == "native" and cmMode == "native":
			return

		# =========================================================================
		# CARET-LANDING MODE (Character / Word Navigation)
		# Triggered when cursor lands directly onto a reference character or comment span
		# =========================================================================
		sequencesToSpeak: list[list[Any]] = []

		try:
			# 1 & 2. Footnote & Endnote Checks at caret (parameterized to avoid duplication)
			for noteKind, modeVal, cacheAttr in (
				("footnote", fnMode, "_lastSpokenFootnoteID"),
				("endnote", enMode, "_lastSpokenEndnoteID"),
			):
				if modeVal == "native":
					continue
				noteDetails = _getNoteDetailsAtCaret(self, noteKind)
				if noteDetails is not None:
					noteComObj, mark, noteText, uiaRef = noteDetails
					comIdx = str(_safeComGetAttr(noteComObj, "Index") or "")
					noteID = (mark, comIdx, noteText[:40])
					if noteID != getattr(self, cacheAttr, None):
						setattr(self, cacheAttr, noteID)
						richSeq = buildNoteSpeechSequence(
							noteComObj,
							noteKind,
							mark=mark,
							includeLabel=True,
							uiaRef=uiaRef,
							rawFallbackText=noteText,
							useBeeps=(modeVal == "inline_beeps"),
							isSayAllContext=False,
						)
						if richSeq:
							sequencesToSpeak.append(richSeq)
				else:
					setattr(self, cacheAttr, None)

			# 3. Comment Check with span-aware entry tracking
			if cmMode != "native":
				cmData = getCommentAtCaret(self, ignoreResolved=True)
				if cmData is not None:
					cmObj, author, text, repliesCount, _unused_reply = cmData
					if isinstance(cmObj, dict):
						cmID = cmObj.get("index") or (author + text[:40])
					else:
						cmID = _safeComGetAttr(cmObj, "Index") or (author + text[:40])
					lastID = getattr(self, "_lastSpokenCommentID", None)
					if cmID != lastID:
						self._lastSpokenCommentID = cmID
						if text:
							if author:
								# Translators: Spoken inline when entering a commented text range.
								msg = _("has comment by {author}: {text}").format(author=author, text=text)
							else:
								# Translators: Spoken inline when entering a comment without author.
								msg = _("has comment: {text}").format(text=text)

							if repliesCount > 0:
								# Translators: Spoken inline indicating the number of replies in a comment thread.
								msg += _(", has {count} replies").format(count=repliesCount)
							sequencesToSpeak.append(
								formatBeepSpeechSequence([msg], useBeeps=(cmMode == "inline_beeps"))
							)
				else:
					self._lastSpokenCommentID = None

			# Dispatch single interruptible combined speech sequence: Footnote -> Endnote -> Comment
			if sequencesToSpeak:
				combinedSeq: list[Any] = []
				for seqPart in sequencesToSpeak:
					combinedSeq.extend(seqPart)

				def _speakBatch() -> None:
					if batchSeq != getattr(self, "_caretBatchSeq", 0):
						return
					try:
						from speech.sayAll import SayAllHandler
						if SayAllHandler is not None and SayAllHandler.isRunning():
							return
					except Exception:
						pass
					speech.speak(combinedSeq)

				callLater(120, _speakBatch)
				return
		except Exception as e:
			log.debugWarning(f"BOA Inline Caret Read error: {e}")


def _handleNoteInspection(obj: Any, noteType: str, isDoubleTap: bool = False) -> None:
	"""
	Routes Footnote or Endnote on-demand inspection: single-tap speaks the full rich note in place;
	double-tap dispatches Option C smart routing (HtmlMessageDialog vs WordNoteEditorDialog).

	:param obj: The Word document NVDAObject.
	:param noteType: Either 'footnote' or 'endnote'.
	:param isDoubleTap: True to open the interactive HTML viewer or editor dialog.
	"""
	isEndnote = (noteType == "endnote")
	if isDoubleTap:
		doc, _unused_sel, _unused_app = _getComWordObjects(obj)
		col = _safeComGetAttr(doc, "Endnotes" if isEndnote else "Footnotes")
		if col is not None and (_safeComGetAttr(col, "Count") or 0) == 0:
			if isEndnote:
				# Translators: Spoken on-demand when attempting to open editor but no endnotes exist in document.
				speech.speakMessage(_("No endnotes in document."))
			else:
				# Translators: Spoken on-demand when attempting to open editor but no footnotes exist in document.
				speech.speakMessage(_("No footnotes in document."))
			return
		wx.CallAfter(_dispatchSmartNoteInspector, gui.mainFrame, obj, noteType)
	else:
		noteDetails = _getNoteDetailsAtCaret(obj, noteType)
		if noteDetails is not None:
			noteComObj, mark, noteText, uiaRef = noteDetails
			seq = buildNoteSpeechSequence(
				noteComObj,
				noteType,
				mark=mark,
				includeLabel=True,
				uiaRef=uiaRef,
				rawFallbackText=noteText,
				useBeeps=True,
				isSayAllContext=False,
			)
			if seq:
				speech.speak(seq)
				return
		if isEndnote:
			# Translators: Spoken on-demand when no endnote exists at the cursor.
			speech.speakMessage(_("No endnote at cursor."))
		else:
			# Translators: Spoken on-demand when no footnote exists at the cursor.
			speech.speakMessage(_("No footnote at cursor."))


def handleFootnoteInspection(obj: Any, isDoubleTap: bool = False) -> None:
	"""
	Routes footnote on-demand inspection: single-tap announces in place; double-tap opens viewer/editor.

	:param obj: The Word document NVDAObject.
	:param isDoubleTap: True to open the viewer/editor instead of speaking at cursor.
	"""
	_handleNoteInspection(obj, "footnote", isDoubleTap=isDoubleTap)


def handleEndnoteInspection(obj: Any, isDoubleTap: bool = False) -> None:
	"""
	Routes endnote on-demand inspection: single-tap announces in place; double-tap opens viewer/editor.

	:param obj: The Word document NVDAObject.
	:param isDoubleTap: True to open the viewer/editor instead of speaking at cursor.
	"""
	_handleNoteInspection(obj, "endnote", isDoubleTap=isDoubleTap)


def handleCommentInspection(obj: Any, isDoubleTap: bool = False) -> None:
	"""
	Routes comment on-demand inspection: single-tap announces in place; double-tap opens the editor dialog.

	:param obj: The Word document NVDAObject.
	:param isDoubleTap: True to open the modal editor dialog instead of speaking at cursor.
	"""
	if isDoubleTap:
		doc, _unused_sel, _unused_app = _getComWordObjects(obj)
		cmCol = _safeComGetAttr(doc, "Comments")
		if cmCol is not None and _safeComGetAttr(cmCol, "Count") == 0:
			# Translators: Spoken on-demand when attempting to open editor but no comments exist in document.
			speech.speakMessage(_("No comments in document."))
			return
		wx.CallAfter(_openCommentEditor, gui.mainFrame, obj)
	else:
		cmData = getCommentAtCaret(obj, ignoreResolved=False)
		if cmData is not None:
			cmObj, author, text, repliesCount, latestReply = cmData
			isDone = cmObj.get("done", False) if isinstance(cmObj, dict) else (_safeComGetAttr(cmObj, "Done") or False)
			# Translators: Prefix spoken when an inspected comment is marked as resolved.
			prefix = _("[Resolved] ") if isDone else ""
			if author:
				# Translators: Spoken on-demand when a comment with an author is inspected.
				msg = _("{prefix}Comment by {author}: {text}").format(prefix=prefix, author=author, text=text)
			else:
				# Translators: Spoken on-demand when a comment without an author is inspected.
				msg = _("{prefix}Comment: {text}").format(prefix=prefix, text=text)

			if repliesCount > 0:
				if latestReply:
					# Translators: Spoken on-demand describing comment replies and latest reply text.
					msg += _(", has {count} replies. Latest: {reply}").format(count=repliesCount, reply=latestReply)
				else:
					# Translators: Spoken on-demand describing comment replies count.
					msg += _(", has {count} replies").format(count=repliesCount)
			speakNoteWithEarcons(msg, useBeeps=True)
		else:
			# Translators: Spoken on-demand when no comment exists at the cursor.
			speech.speakMessage(_("No comment at cursor."))


def _outwardOrderIndices(totalCount: int, centerIdx: int) -> list[int]:
	"""
	Orders list indices outward from centerIdx (nearest neighbors first) so adjacent
	Previous/Next items are hydrated before distant notes or comments.

	:param totalCount: Total number of entries in the collection.
	:param centerIdx: Starting 0-based active entry index.
	:return: Ordered list of remaining indices excluding centerIdx.
	"""
	if totalCount <= 1:
		return []
	center = max(0, min(centerIdx, totalCount - 1))
	order: list[int] = []
	for dist in range(1, totalCount):
		right = center + dist
		if right < totalCount:
			order.append(right)
		left = center - dist
		if left >= 0:
			order.append(left)
	return order


def _asPositivePageInt(val: Any) -> int | None:
	"""
	Safely coerces a Word COM Information(wdActiveEndPageNumber) return value to a positive int.

	:param val: Raw COM property result.
	:return: Positive integer page number or None when unavailable.
	"""
	if isinstance(val, int) and not isinstance(val, bool) and val > 0:
		return val
	return None


def computeNotePageSpan(noteObj: Any, noteType: str = "footnote") -> dict[str, Any]:
	"""
	Computes anchor page, anchor line, body page span, and overflow metadata for a
	Word COM Footnote or Endnote object without assuming anchor and body share a story.

	:param noteObj: Word COM Footnote or Endnote object.
	:param noteType: Either 'footnote' or 'endnote'.
	:return: Dictionary with anchorPage, anchorLine, bodyStartPage, bodyEndPage,
		isOverflowing, columnLabel, previewLabel, and treeBadge.
	"""
	anchorPage: int | None = None
	anchorLine: int | None = None
	bodyStartPage: int | None = None
	bodyEndPage: int | None = None

	if noteObj is not None:
		try:
			refObj = _safeComGetAttr(noteObj, "Reference")
			if refObj is not None and hasattr(refObj, "Information"):
				anchorPage = _asPositivePageInt(refObj.Information(WD_ACTIVE_END_PAGE))
				anchorLine = _asPositivePageInt(refObj.Information(WD_FIRST_CHAR_LINE))
		except Exception:
			pass

		try:
			noteRange = _safeComGetAttr(noteObj, "Range")
			if noteRange is not None:
				startDup = getattr(noteRange, "Duplicate", None) or noteRange
				try:
					if hasattr(startDup, "Collapse"):
						startDup.Collapse(WD_COLLAPSE_START)
					else:
						rStartVal = int(_safeComGetAttr(noteRange, "Start") or 0)
						if hasattr(startDup, "SetRange"):
							startDup.SetRange(rStartVal, rStartVal)
				except Exception:
					pass
				if hasattr(startDup, "Information"):
					bodyStartPage = _asPositivePageInt(startDup.Information(WD_ACTIVE_END_PAGE))

				endDup = getattr(noteRange, "Duplicate", None) or noteRange
				try:
					rStartVal = int(_safeComGetAttr(noteRange, "Start") or 0)
					rEndVal = int(_safeComGetAttr(noteRange, "End") or rStartVal)
					endOffset = max(rStartVal, rEndVal - 1) if rEndVal > rStartVal else rStartVal
					if hasattr(endDup, "SetRange"):
						endDup.SetRange(endOffset, endOffset)
					elif hasattr(endDup, "Collapse"):
						endDup.Collapse(WD_COLLAPSE_END)
				except Exception:
					pass
				if hasattr(endDup, "Information"):
					bodyEndPage = _asPositivePageInt(endDup.Information(WD_ACTIVE_END_PAGE))
		except Exception:
			pass

	isOverflowing = False
	columnLabel = ""
	previewLabel = ""
	treeBadge = ""

	if noteType == "endnote":
		effectiveBodyStart = bodyStartPage or bodyEndPage
		effectiveBodyEnd = bodyEndPage or bodyStartPage
		bodySpanPreview = ""
		bodySpanShort = ""
		if effectiveBodyStart is not None:
			if effectiveBodyEnd is not None and effectiveBodyEnd > effectiveBodyStart:
				# Translators: Endnote body page span shown in preview when an endnote spans pages.
				bodySpanPreview = _("Pages {start} to {end}").format(start=effectiveBodyStart, end=effectiveBodyEnd)
				bodySpanShort = f"{effectiveBodyStart}-{effectiveBodyEnd}"
			else:
				# Translators: Single page where an endnote body is printed.
				bodySpanPreview = _("Page {page}").format(page=effectiveBodyStart)
				bodySpanShort = str(effectiveBodyStart)

		if anchorPage is not None and bodySpanPreview:
			# Translators: Endnote anchor and endnote-section page info shown in preview/HTML.
			previewLabel = _("Ref: Page {anchor} (Body: {body})").format(anchor=anchorPage, body=bodySpanPreview)
			# Translators: Compact endnote reference and body page label for list columns.
			columnLabel = _("Ref {anchor} (Body {body})").format(anchor=anchorPage, body=bodySpanShort)
			# Translators: Badge appended to an endnote tree node showing where the note body lives.
			treeBadge = _("Body: {body}").format(body=bodySpanPreview)
		elif anchorPage is not None:
			# Translators: Fallback page label when only anchor page is known.
			previewLabel = _("Page {page}").format(page=anchorPage)
			columnLabel = str(anchorPage)
		elif bodySpanPreview:
			# Translators: Fallback label when only body page is known.
			previewLabel = _("Body: {body}").format(body=bodySpanPreview)
			columnLabel = bodySpanShort
	else:
		if anchorPage is not None and bodyEndPage is not None and bodyEndPage > anchorPage:
			if bodyStartPage is not None and bodyStartPage > anchorPage:
				if bodyEndPage > bodyStartPage:
					bodyShort = f"{bodyStartPage}-{bodyEndPage}"
					# Translators: Preview notice when Word pushed a whole footnote body to later pages.
					previewLabel = _("Page {anchor} (body on Pages {start} to {end})").format(
						anchor=anchorPage, start=bodyStartPage, end=bodyEndPage
					)
				else:
					bodyShort = str(bodyStartPage)
					# Translators: Preview notice when Word pushed a whole footnote body onto the next page.
					previewLabel = _("Page {anchor} (body on Page {body})").format(anchor=anchorPage, body=bodyStartPage)
				# Translators: Compact column notice when Word pushed a footnote body to another page.
				columnLabel = _("{anchor} (body p. {body})").format(anchor=anchorPage, body=bodyShort)
				# Translators: Tree node badge indicating the footnote body starts on another page.
				treeBadge = _("Body on p. {body}").format(body=bodyShort)
			else:
				isOverflowing = True
				# Translators: Preview label for a footnote that starts on one page and overflows onto later pages.
				previewLabel = _("Pages {start} to {end} (overflows)").format(start=anchorPage, end=bodyEndPage)
				# Translators: Compact list column label for an overflowing footnote spanning pages.
				columnLabel = _("{start}-{end} (overflows)").format(start=anchorPage, end=bodyEndPage)
				# Translators: Tree node badge indicating the footnote overflows onto another page.
				treeBadge = _("Overflows to Page {end}").format(end=bodyEndPage)
		elif anchorPage is not None:
			# Translators: Standard page label for a note residing on a single page.
			previewLabel = _("Page {page}").format(page=anchorPage)
			columnLabel = str(anchorPage)

	return {
		"anchorPage": anchorPage,
		"anchorLine": anchorLine,
		"bodyStartPage": bodyStartPage,
		"bodyEndPage": bodyEndPage,
		"isOverflowing": isOverflowing,
		"columnLabel": columnLabel,
		"previewLabel": previewLabel,
		"treeBadge": treeBadge,
	}


def _ensureNoteEntryLoaded(entry: dict[str, Any] | None) -> dict[str, Any] | None:
	"""
	Hydrates a lightweight footnote/endnote stub entry on demand with full COM mark,
	structural metadata, summary, page span, preview, and plain text.

	:param entry: Note entry dictionary created by _collectNotesSnapshot.
	:return: The hydrated note entry dictionary or None.
	"""
	if entry is None or entry.get("loaded"):
		return entry
	noteItem = entry.get("note")
	if noteItem is None:
		entry["loaded"] = True
		return entry
	try:
		entry["mark"] = _extractNoteMark(noteItem, fallbackIndex=entry.get("index"))
		noteRange = _safeComGetAttr(noteItem, "Range")
		meta = inspectNoteStructure(noteRange)
		rawText = meta.get("rawText", "")
		entry["meta"] = meta
		entry["summary"] = formatNoteContentsSummary(meta)
		entry["preview"] = cleanNotePreview(rawText, meta=meta, maxLen=80)
		entry["plainText"] = cleanNotePreview(rawText, meta=meta, maxLen=0)
		span = computeNotePageSpan(noteItem, entry.get("noteType", "footnote"))
		entry["pageSpan"] = span
		entry["pageColumn"] = span["columnLabel"]
		entry["pagePreview"] = span["previewLabel"]
	except Exception:
		pass
	entry["loaded"] = True
	return entry


def _ensureCommentEntryLoaded(entry: dict[str, Any] | None) -> dict[str, Any] | None:
	"""
	Hydrates a lightweight comment stub entry on demand with author, resolved status,
	preview snippet, commented scope excerpt, reply thread, and body text.

	:param entry: Comment entry dictionary created by WordCommentEditorDialog.
	:return: The hydrated comment entry dictionary or None.
	"""
	if entry is None or entry.get("loaded"):
		return entry
	cm = entry.get("comment")
	if cm is None:
		entry["loaded"] = True
		return entry
	try:
		author = (_safeComGetAttr(cm, "Author") or "").strip()
		isDone = bool(_safeComGetAttr(cm, "Done"))
		# Translators: Status indicator for a resolved comment.
		resolvedLbl = _("Resolved")
		# Translators: Status indicator for an active unresolved comment.
		activeLbl = _("Active")
		statusStr = resolvedLbl if isDone else activeLbl
		cmRange = _safeComGetAttr(cm, "Range")
		text = (_safeComGetAttr(cmRange, "Text") or "").strip()
		preview = text[:80].replace("\r", " ").replace("\n", " ")

		scopePreview = ""
		try:
			scopeObj = _safeComGetAttr(cm, "Scope")
			scopeTxt = (_safeComGetAttr(scopeObj, "Text") or "").strip().replace("\r", " ").replace("\n", " ")
			scopePreview = scopeTxt[:80]
		except Exception:
			pass

		repliesList: list[dict[str, str]] = []
		try:
			repliesCol = _safeComGetAttr(cm, "Replies")
			rCount = int(_safeComGetAttr(repliesCol, "Count") or 0) if repliesCol is not None else 0
			for rIdx in range(1, min(rCount, MAX_RICH_OBJECTS) + 1):
				rItem = _getCollectionItem(repliesCol, rIdx)
				if rItem is None:
					continue
				rAuthor = (_safeComGetAttr(rItem, "Author") or "").strip()
				rRange = _safeComGetAttr(rItem, "Range")
				rText = (_safeComGetAttr(rRange, "Text") or "").strip()
				repliesList.append({"author": rAuthor, "text": rText})
		except Exception:
			pass

		entry["author"] = author
		entry["status"] = statusStr
		entry["text"] = text
		entry["preview"] = preview
		entry["scopePreview"] = scopePreview
		entry["replies"] = repliesList
	except Exception:
		pass
	entry["loaded"] = True
	return entry


def _startQuietPrefetchTask(
	entries: list[dict[str, Any]],
	centerIdx: int,
	hydrator: Callable[[dict[str, Any]], Any],
	onChunk: Callable[[list[int]], None] | None = None,
	onComplete: Callable[[Any], None] | None = None,
) -> Any:
	"""
	Launches a silent, dialog-safe AsyncCOMTask prefetch worker that hydrates remaining
	entries outward from centerIdx in small time-sliced chunks without audio beeps
	or global Escape interruption.

	:param entries: Shared mutable list of entry stub dicts.
	:param centerIdx: Starting 0-based active index already loaded synchronously.
	:param hydrator: Callable hydrating a single entry dict in place.
	:param onChunk: Optional callback receiving a list of newly hydrated indices per tick.
	:param onComplete: Optional callback invoked when all remaining entries are hydrated.
	:return: Running AsyncCOMTask instance or None if all entries were already loaded.
	"""
	order = [idx for idx in _outwardOrderIndices(len(entries), centerIdx) if not entries[idx].get("loaded")]
	if not order:
		return None

	from appModules.boa_enhancements.async_engine import AsyncCOMTask

	def _prefetchGen():
		for idx in order:
			if idx < 0 or idx >= len(entries):
				continue
			entry = entries[idx]
			if not entry.get("loaded"):
				hydrator(entry)
				yield idx

	task = AsyncCOMTask(
		_prefetchGen(),
		on_complete=onComplete,
		max_tick_time=0.015,
		silent=True,
		cancel_on_escape=False,
		tick_delay=25,
		on_chunk=onChunk,
	)
	task.start()
	return task


def _collectNotesSnapshot(
	wordObj: Any,
	noteType: str,
	eagerAll: bool = False,
	initialIndex: int | None = None,
) -> tuple[Any, Any, list[dict[str, Any]], int, bool]:
	"""
	Safely gathers a bounded COM snapshot of Footnotes or Endnotes in the active document,
	hydrating either all entries (for small documents / eager callers) or the nearest target
	entry immediately so large documents open without freezing and prefetch silently.

	:param wordObj: The Word document NVDAObject.
	:param noteType: Either 'footnote' or 'endnote'.
	:param eagerAll: True to synchronously hydrate every entry regardless of threshold.
	:param initialIndex: Optional target 0-based index to hydrate immediately when deferred.
	:return: Tuple of (doc, selection, noteEntries, closestIndex, isReadOnly).
	"""
	doc, sel, _unused_app = _getComWordObjects(wordObj)
	entries: list[dict[str, Any]] = []
	closestIdx = 0
	isReadOnly = False

	if doc is None:
		return None, sel, entries, 0, False

	try:
		protType = _safeComGetAttr(doc, "ProtectionType")
		if protType is not None and protType != WD_NO_PROTECTION:
			isReadOnly = True

		colAttr = "Footnotes" if noteType == "footnote" else "Endnotes"
		collection = _safeComGetAttr(doc, colAttr)
		totalNotes = int(_safeComGetAttr(collection, "Count") or 0) if collection is not None else 0

		caretStart = int(_safeComGetAttr(sel, "Start") or 0) if sel is not None else 0
		closestDist = float("inf")
		# Translators: Temporary column text while background scan hydrates a note row.
		loadingLabel = _("Loading...")

		for i in range(1, min(totalNotes, MAX_COM_SCAN) + 1):
			try:
				noteItem = _getCollectionItem(collection, i)
				if noteItem is None:
					continue
				refObj = _safeComGetAttr(noteItem, "Reference")
				noteStart = int(_safeComGetAttr(refObj, "Start") or 0) if refObj is not None else 0
				dist = abs(noteStart - caretStart)
				if dist < closestDist:
					closestDist = dist
					closestIdx = len(entries)

				entries.append({
					"index": i,
					"note": noteItem,
					"noteType": noteType,
					"mark": str(i),
					"meta": {},
					"summary": loadingLabel,
					"pageColumn": loadingLabel,
					"pagePreview": "",
					"pageSpan": None,
					"preview": "",
					"plainText": "",
					"loaded": False,
				})
			except Exception:
				continue

		if entries:
			targetIdx = initialIndex if (initialIndex is not None and 0 <= initialIndex < len(entries)) else closestIdx
			if eagerAll or len(entries) <= ASYNC_NOTE_THRESHOLD:
				for entry in entries:
					_ensureNoteEntryLoaded(entry)
			else:
				_ensureNoteEntryLoaded(entries[targetIdx])
	except Exception as e:
		log.error(f"BOA NoteSnapshot: Failed to scan notes: {e}")

	return doc, sel, entries, (closestIdx if entries else 0), isReadOnly


def _saveNoteReturnAnchor(doc: Any, sel: Any, noteObj: Any, noteType: str, mark: str) -> None:
	"""
	Stores the main-document cursor anchor so NVDA+E, Backslash can return the user
	to their exact reading location after editing in Word's Footnote or Endnote pane.

	:param doc: Word Document COM object.
	:param sel: Word Selection COM object.
	:param noteObj: Target Footnote or Endnote COM object.
	:param noteType: Either 'footnote' or 'endnote'.
	:param mark: Reference mark label for spoken confirmation.
	"""
	global _noteReturnAnchor
	if doc is None:
		_noteReturnAnchor = None
		return

	docKey = (_safeComGetAttr(doc, "FullName") or _safeComGetAttr(doc, "Name") or "")
	selStory = _safeComGetAttr(sel, "StoryType") if sel is not None else None
	anchorStart = 0
	anchorEnd = 0

	if sel is not None and (selStory is None or selStory == WD_MAIN_TEXT_STORY):
		anchorStart = int(_safeComGetAttr(sel, "Start") or 0)
		anchorEnd = int(_safeComGetAttr(sel, "End") or anchorStart)
	elif noteObj is not None:
		refObj = _safeComGetAttr(noteObj, "Reference")
		anchorStart = int(_safeComGetAttr(refObj, "Start") or 0) if refObj is not None else 0
		anchorEnd = anchorStart

	if noteType == "endnote":
		# Translators: Spoken label for an endnote return anchor position.
		label = _("Endnote {mark}").format(mark=mark) if mark else _("Endnote")
	else:
		# Translators: Spoken label for a footnote return anchor position.
		label = _("Footnote {mark}").format(mark=mark) if mark else _("Footnote")

	_noteReturnAnchor = {
		"docKey": str(docKey),
		"start": anchorStart,
		"end": anchorEnd,
		"label": label,
	}


def _scheduleWxAction(delayMs: int, callback: Callable[..., Any], *args: Any) -> None:
	"""
	Schedules a UI transition or modal launch outside NVDA's CorePump/watchdog frame.

	Using core.callLater executes callbacks inside queueHandler.flushQueue while watchdog.alive()
	is armed, so opening a blocking ShowModal() dialog or slow activation freezes CorePump speech
	and triggers watchdog freeze recovery. Chaining wx.CallLater -> wx.CallAfter runs cleanly
	on wxPython's event loop after prior dialogs finish tearing down.

	:param delayMs: Delay in milliseconds before queuing callback on wx's event loop.
	:param callback: Callable to invoke on the main GUI thread.
	:param args: Positional arguments forwarded to callback.
	"""
	wx.CallLater(delayMs, wx.CallAfter, callback, *args)


def _isWordFocusObject(focus: Any) -> bool:
	"""
	Checks whether the active NVDA focus object belongs to Microsoft Word.

	:param focus: Candidate NVDAObject returned by api.getFocusObject().
	:return: True when focus is inside a Microsoft Word editing window.
	"""
	if focus is None:
		return False
	appMod = getattr(focus, "appModule", None)
	appName = str(getattr(appMod, "appName", "") or "").lower()
	if appName == "winword":
		return True
	winCls = str(getattr(focus, "windowClassName", "") or "")
	if winCls.startswith("_Ww") or winCls == "OpusApp":
		return True
	return hasattr(focus, "WinwordSelection")


def _extractComParagraphFirstLine(targetRange: Any, maxLen: int = 160) -> str:
	"""
	Safely extracts the first readable text snippet at a Word COM Range as a fallback
	if UIA caret TextInfo lookup has not settled yet.

	:param targetRange: Word Range COM object near the target cursor offset.
	:param maxLen: Maximum character length before ellipsis truncation.
	:return: Cleaned single-line text snippet, or empty string if blank/unavailable.
	"""
	if targetRange is None:
		return ""
	try:
		paraRange = targetRange.Duplicate
		paraRange.Expand(WD_PARAGRAPH)
		rawText = str(_safeComGetAttr(paraRange, "Text") or "")
		cleaned = rawText.replace("\x02", "").replace("\x07", "")
		for line in re.split(r"[\r\n]+", cleaned):
			collapsed = " ".join(line.split()).strip()
			if collapsed:
				if len(collapsed) > maxLen:
					return collapsed[: maxLen - 3].rstrip() + "..."
				return collapsed
	except Exception:
		pass
	return ""


def _speakLandedCaretLine(fallbackText: str = "", delayMs: int = 50) -> None:
	"""
	Reads the actual line at Word's landed cursor position after focus settles,
	without speaking synthetic instructions or misleading note numbers.

	:param fallbackText: Safe COM-extracted line snippet used only if caret TextInfo fails.
	:param delayMs: Milliseconds to wait via wx timer for Word selection/UIA sync.
	"""
	def _speakNow() -> None:
		if _isEditorOpen:
			return
		focus = None
		getFocusFn = getattr(api, "getFocusObject", None)
		if callable(getFocusFn):
			try:
				focus = getFocusFn()
			except Exception:
				focus = None

		# Only speak or cancel speech when focus is actually inside Microsoft Word
		if _isWordFocusObject(focus) and hasattr(focus, "makeTextInfo"):
			try:
				info = focus.makeTextInfo(textInfos.POSITION_CARET)
				info.expand(textInfos.UNIT_LINE)
				infoText = getattr(info, "text", None)
				if infoText is not None and (infoText != "" or not fallbackText):
					try:
						speech.cancelSpeech()
					except Exception:
						pass
					speech.speakTextInfo(
						info,
						unit=textInfos.UNIT_LINE,
						reason=controlTypes.OutputReason.CARET,
					)
					return
			except Exception as e:
				log.debugWarning(f"BOA CaretLineRead: TextInfo fallback triggered: {e}")

		if fallbackText and (_isWordFocusObject(focus) or focus is None):
			try:
				speech.cancelSpeech()
			except Exception:
				pass
			speech.speakMessage(fallbackText)

	_scheduleWxAction(delayMs, _speakNow)


def _scheduleJumpToWordNote(doc: Any, noteType: str, oneBasedIdx: int, label: str = "") -> None:
	"""
	Schedules safe post-dialog COM navigation into the specified Footnote or Endnote pane in Word,
	placing a collapsed 0-character caret inside the note and reading the landed line cleanly.

	:param doc: Word Document COM object (valid only while document stays open).
	:param noteType: Either 'footnote' or 'endnote'.
	:param oneBasedIdx: 1-based collection index of the footnote or endnote.
	:param label: Unused legacy note label kept for call-site compatibility.
	"""
	def _performJump() -> None:
		try:
			if doc is None:
				return
			win = _safeComGetAttr(doc, "ActiveWindow")
			if win is not None:
				try:
					win.Activate()
				except Exception:
					pass

			col = _safeComGetAttr(doc, "Endnotes" if noteType == "endnote" else "Footnotes")
			targetNote = _getCollectionItem(col, oneBasedIdx)
			if targetNote is None:
				# Translators: Spoken if navigating to Word's footnote or endnote pane fails.
				ui.message(_("Could not locate note in Word."))
				return

			noteRange = _safeComGetAttr(targetNote, "Range")
			if noteRange is None:
				return

			startPos = int(_safeComGetAttr(noteRange, "Start") or 0)
			endPos = int(_safeComGetAttr(noteRange, "End") or startPos)
			rawText = _safeComGetAttr(noteRange, "Text") or ""
			if rawText.startswith("\x02") and endPos > startPos:
				startPos += 1
				if len(rawText) > 1 and rawText[1] in (" ", "\t", "\xa0") and endPos > startPos:
					startPos += 1

			# Start == End produces a 0-width insertion point (caret), never a text selection.
			targetRange = noteRange.Duplicate
			targetRange.SetRange(startPos, startPos)
			targetRange.Select()
			if win is not None:
				try:
					win.ScrollIntoView(targetRange, True)
				except Exception:
					pass

			firstRaw = re.split(r"[\r\n]+", str(rawText).replace("\x02", "").replace("\x07", "").strip())[0]
			fallbackLine = cleanNotePreview(firstRaw, maxLen=160) or cleanNotePreview(rawText, maxLen=160)
			_speakLandedCaretLine(fallbackText=fallbackLine, delayMs=50)
		except Exception as e:
			log.error(f"BOA NotePaneJump error: {e}")
			# Translators: Spoken when moving into Word's footnote or endnote pane fails.
			ui.message(_("Failed to jump to note in Word."))

	_scheduleWxAction(80, _performJump)


def jumpBackFromNotePane(obj: Any) -> None:
	"""
	Restores the user's saved main-document cursor position after editing a Footnote
	or Endnote directly inside Word's native pane and speaks the restored line.

	:param obj: The Word document NVDAObject.
	"""
	global _noteReturnAnchor
	anchor = _noteReturnAnchor
	if not anchor:
		# Translators: Spoken when returning from note editing with no saved anchor.
		speech.speakMessage(_("No saved return position."))
		return

	doc, _unused_sel, _unused_app = _getComWordObjects(obj)
	if doc is None:
		# Translators: Spoken when returning from note editing fails because Word COM is unavailable.
		speech.speakMessage(_("Could not access Word document."))
		return

	currentDocKey = str(_safeComGetAttr(doc, "FullName") or _safeComGetAttr(doc, "Name") or "")
	if anchor.get("docKey") and currentDocKey and anchor["docKey"] != currentDocKey:
		_noteReturnAnchor = None
		# Translators: Spoken when the document associated with the saved return anchor is no longer active.
		speech.speakMessage(_("Original document is no longer active."))
		return

	try:
		win = _safeComGetAttr(doc, "ActiveWindow")
		if win is not None:
			try:
				win.Activate()
			except Exception:
				pass

		startPos = int(anchor.get("start", 0))
		targetRange = doc.Range(startPos, startPos)
		targetRange.Select()
		if win is not None:
			try:
				win.ScrollIntoView(targetRange, True)
			except Exception:
				pass

		fallbackLine = _extractComParagraphFirstLine(targetRange, maxLen=160)
		_noteReturnAnchor = None
		_speakLandedCaretLine(fallbackText=fallbackLine, delayMs=50)
	except Exception as e:
		log.error(f"BOA ReturnAnchor restore error: {e}")
		# Translators: Spoken when restoring the saved document position fails.
		speech.speakMessage(_("Failed to return to saved document position."))


def _sanitizeHref(href: str) -> str:
	"""
	Allows only safe URL schemes inside rendered HTML note links.

	:param href: Raw hyperlink address string from Word.
	:return: Safe URL string or empty string if disallowed.
	"""
	clean = (href or "").strip()
	lower = clean.lower()
	if lower.startswith(("http://", "https://", "mailto:", "#")):
		return clean
	return ""


def _renderNoteHtmlFragment(
	entry: dict[str, Any],
	noteType: str,
	totalNotes: int,
	includeActionLinks: bool = True,
	entryPos: int | None = None,
) -> tuple[str, str, str]:
	"""
	Renders a structured Footnote/Endnote entry into semantic, HTML-escaped Browse Mode content
	and also returns a clean plain-text copy buffer string.

	:param entry: Entry dictionary produced by _collectNotesSnapshot.
	:param noteType: Either 'footnote' or 'endnote'.
	:param totalNotes: Total notes of this type in the document.
	:param includeActionLinks: True when rendering inside HtmlMessageDialog with nvda-action buttons.
	:param entryPos: Optional 0-based position in the note list for Prev/Next button state.
	:return: Tuple of (titleText, bodyHtmlFragment, plainCopyText).
	"""
	mark = entry.get("mark", "")
	idx = entry.get("index", 1)
	listPos = (idx - 1) if entryPos is None else entryPos
	meta = entry.get("meta", {})
	summary = entry.get("summary", "")
	noteObj = entry.get("note")
	noteRange = _safeComGetAttr(noteObj, "Range") if noteObj is not None else None
	isEndnote = (noteType == "endnote")

	if isEndnote:
		# Translators: Title/heading prefix for an Endnote viewer window.
		kindTitle = _("Endnote {mark}").format(mark=mark) if mark else _("Endnote")
	else:
		# Translators: Title/heading prefix for a Footnote viewer window.
		kindTitle = _("Footnote {mark}").format(mark=mark) if mark else _("Footnote")

	# Translators: Header showing current note title, position count, and object summary.
	headingText = _("{title} ({index} of {total}) — {summary}").format(
		title=kindTitle,
		index=idx,
		total=totalNotes,
		summary=summary,
	)

	htmlParts: list[str] = [f"<h1>{html.escape(headingText)}</h1>"]
	copyParts: list[str] = [headingText]
	pagePreview = entry.get("pagePreview", "")
	if pagePreview:
		# Translators: Page location header line rendered in HTML note browser.
		locLine = _("Location: {location}").format(location=pagePreview)
		htmlParts.append(f'<p class="boa-meta"><strong>{html.escape(locLine)}</strong></p>')
		copyParts.append(locLine)
	copyParts.append("")

	blocks = extractStructuredNoteBlocks(noteRange, mark=mark, stripMarkDigits=False) if noteRange is not None else []
	if not blocks:
		plain = entry.get("plainText", "")
		if plain:
			htmlParts.append(f"<p>{html.escape(plain)}</p>")
			copyParts.append(plain)
	else:
		for block in blocks:
			bType = block.get("type")
			if bType == "prose":
				inListTag: str | None = None
				for item in block.get("items", []):
					isListItem = bool(item.get("listType", 0) != 0)
					isBullet = bool(item.get("isBullet", False))
					prefix = item.get("listPrefix", "")
					textVal = item.get("text", "")
					links = item.get("links", [])
					unknownLbl = item.get("unknownLabel", "")

					rendered = html.escape(textVal)
					for lnk in links:
						lText = lnk.get("text", "")
						safeHref = _sanitizeHref(lnk.get("href", ""))
						if lText and safeHref:
							escText = html.escape(lText)
							anchorTag = f'<a href="{html.escape(safeHref, quote=True)}">{escText}</a>'
							if escText in rendered:
								rendered = rendered.replace(escText, anchorTag, 1)
							else:
								rendered = f"{rendered} {anchorTag}".strip()

					if prefix:
						rendered = f'<span class="list-mark">{html.escape(prefix)}</span> {rendered}'.strip()
					if unknownLbl:
						rendered = f"{rendered} <em>[{html.escape(unknownLbl)}]</em>".strip()

					if isListItem:
						desiredTag = "<ul>" if isBullet else '<ul class="boa-list">'
						if inListTag != desiredTag:
							if inListTag is not None:
								htmlParts.append("</ul>")
							htmlParts.append(desiredTag)
							inListTag = desiredTag
						htmlParts.append(f"<li>{rendered}</li>")
						copyPrefix = "•" if isBullet else prefix
						copyParts.append(f"{copyPrefix} {textVal}".strip())
					else:
						if inListTag is not None:
							htmlParts.append("</ul>")
							inListTag = None
						if rendered:
							htmlParts.append(f"<p>{rendered}</p>")
							copyParts.append(f"{textVal} {unknownLbl}".strip())
				if inListTag is not None:
					htmlParts.append("</ul>")

			elif bType == "table":
				cells = block.get("cells", [])
				maxRow = max([c.get("row", 1) for c in cells], default=block.get("rows", 0))
				maxCol = max([c.get("col", 1) for c in cells], default=block.get("cols", 0))
				grid: dict[tuple[int, int], dict[str, Any]] = {}
				for cell in cells:
					grid[(cell.get("row", 1), cell.get("col", 1))] = cell

				# Translators: HTML caption heading before an embedded table in note viewer.
				tableCaption = _("Table ({rows} rows by {cols} columns)").format(rows=maxRow, cols=maxCol)
				htmlParts.append(f'<table><caption>{html.escape(tableCaption)}</caption><tbody>')
				copyParts.append(tableCaption)
				for r in range(1, maxRow + 1):
					rowHtml: list[str] = ["<tr>"]
					rowCopy: list[str] = []
					hasAnyCell = False
					for c in range(1, maxCol + 1):
						cObj = grid.get((r, c))
						if cObj is None:
							continue
						hasAnyCell = True
						cPieces: list[str] = []
						cPlainPieces: list[str] = []
						if cObj.get("text"):
							cPieces.append(html.escape(cObj["text"]))
							cPlainPieces.append(cObj["text"])
						for shp in cObj.get("shapes", []):
							sp = shp.get("spoken", "")
							if sp:
								cPieces.append(f"<em>[{html.escape(sp)}]</em>")
								cPlainPieces.append(f"[{sp}]")
						for om in cObj.get("omaths", []):
							sp = om.get("spoken", "")
							if sp:
								cPieces.append(f"<code>{html.escape(sp)}</code>")
								cPlainPieces.append(sp)
						cellInner = "<br>".join(cPieces) if cPieces else "&nbsp;"
						rowHtml.append(f"<td>{cellInner}</td>")
						rowCopy.append(" ".join(cPlainPieces))
					rowHtml.append("</tr>")
					if hasAnyCell:
						htmlParts.append("".join(rowHtml))
						copyParts.append(" | ".join(rowCopy))
				htmlParts.append("</tbody></table>")
				if block.get("truncated"):
					# Translators: HTML notice shown when a very large table inside a note is truncated.
					truncMsg = _("Note: Large table truncated for display speed.")
					htmlParts.append(f"<p><em>{html.escape(truncMsg)}</em></p>")
					copyParts.append(truncMsg)

			elif bType == "shape":
				spoken = block.get("spoken", "")
				if spoken:
					htmlParts.append(f"<p><strong>{html.escape(spoken)}</strong></p>")
					copyParts.append(f"[{spoken}]")

			elif bType == "omath":
				eqText = block.get("text", "")
				if eqText:
					# Translators: HTML prefix label before equation formula in note viewer.
					eqLabel = _("Equation:")
					htmlParts.append(f"<p><strong>{html.escape(eqLabel)}</strong> <code>{html.escape(eqText)}</code></p>")
					copyParts.append(f"{eqLabel} {eqText}")
				else:
					spoken = block.get("spoken", "")
					if spoken:
						htmlParts.append(f"<p><strong>{html.escape(spoken)}</strong></p>")
						copyParts.append(f"[{spoken}]")

	if includeActionLinks:
		actionButtons: list[str] = []
		if not meta.get("isComplex"):
			# Translators: Action button inside HTML note browser to open plain text editor for a simple note.
			editPlainLbl = html.escape(_("Edit Plain Text..."))
			actionButtons.append(
				f'<button type="button" onclick="window.location.href=\'nvda-action://edit_plain\'">{editPlainLbl}</button>'
			)
		# Translators: Action button inside HTML note browser to jump into Word to edit the note.
		editWordLbl = html.escape(_("Edit in Word"))
		actionButtons.append(
			f'<button type="button" onclick="window.location.href=\'nvda-action://edit_word\'">{editWordLbl}</button>'
		)
		if totalNotes > 1:
			prevDisabled = " disabled" if listPos <= 0 else ""
			nextDisabled = " disabled" if listPos >= (totalNotes - 1) else ""
			# Translators: Action button inside HTML note browser to view the previous note.
			prevLbl = html.escape(_("Previous Note"))
			# Translators: Action button inside HTML note browser to view the next note.
			nextLbl = html.escape(_("Next Note"))
			# Translators: Action button inside HTML note browser to open the full All Notes List dialog.
			allNotesLbl = html.escape(_("All Notes List"))
			actionButtons.append(
				f'<button type="button" onclick="window.location.href=\'nvda-action://prev_note\'"{prevDisabled}>{prevLbl}</button>'
			)
			actionButtons.append(
				f'<button type="button" onclick="window.location.href=\'nvda-action://next_note\'"{nextDisabled}>{nextLbl}</button>'
			)
			actionButtons.append(
				f'<button type="button" onclick="window.location.href=\'nvda-action://all_notes\'">{allNotesLbl}</button>'
			)
		# Translators: Action button inside HTML note browser to copy formatted note text.
		copyLbl = html.escape(_("Copy"))
		# Translators: Action button inside HTML note browser to close the viewer window.
		closeLbl = html.escape(_("Close"))
		actionButtons.append(
			f'<button type="button" onclick="window.location.href=\'nvda-action://copy\'">{copyLbl}</button>'
		)
		actionButtons.append(
			f'<button type="button" onclick="window.location.href=\'nvda-action://close\'">{closeLbl}</button>'
		)
		# Translators: Accessible toolbar label grouping note action buttons inside Browse Mode.
		toolbarLabel = html.escape(_("Note Actions"), quote=True)
		htmlParts.append(f'<div class="boa-actions" role="toolbar" aria-label="{toolbarLabel}">{" ".join(actionButtons)}</div>')

	return headingText, "\n".join(htmlParts), "\n".join(copyParts).strip()


def _wrapNoteHtmlDocument(title: str, bodyFragment: str) -> str:
	"""
	Wraps an HTML note fragment in a standalone HTML5 document with keyboard action forwarding
	for NVDA's HtmlMessageDialog WebView.

	:param title: Document window/page title.
	:param bodyFragment: Inner HTML fragment generated by _renderNoteHtmlFragment.
	:return: Complete HTML document string.
	"""
	escTitle = html.escape(title)
	return (
		"<!doctype html>\n"
		"<html>\n<head>\n"
		'\t<meta http-equiv="X-UA-Compatible" content="IE=edge">\n'
		'\t<meta charset="utf-8">\n'
		f"\t<title>{escTitle}</title>\n"
		"\t<style>\n"
		"\t\tbody { font-family: Segoe UI, sans-serif; margin: 1em; overflow-wrap: break-word; line-height: 1.45; }\n"
		"\t\th1 { font-size: 1.25em; margin-bottom: 0.4em; }\n"
		"\t\t.boa-meta { color: #333; margin: 0 0 0.8em 0; font-size: 0.95em; }\n"
		"\t\t.boa-actions { margin: 1.2em 0 0.4em 0; }\n"
		"\t\t.boa-actions button { margin: 2px 6px 2px 0; padding: 4px 10px; }\n"
		"\t\t.boa-list { list-style-type: none; padding-left: 1.4em; }\n"
		"\t\ttable { border-collapse: collapse; margin: 0.8em 0; width: 100%; }\n"
		"\t\tth, td { border: 1px solid #666; padding: 6px 8px; text-align: left; vertical-align: top; }\n"
		"\t\tcaption { font-weight: bold; text-align: left; margin-bottom: 0.3em; }\n"
		"\t\tcode { background: #f2f2f2; padding: 2px 4px; }\n"
		"\t</style>\n"
		"\t<script>\n"
		"\t\tdocument.addEventListener('keydown', function (e) {\n"
		"\t\t\tif (e.key === 'Escape') {\n"
		"\t\t\t\te.preventDefault();\n"
		"\t\t\t\twindow.location.href = 'nvda-action://close';\n"
		"\t\t\t} else if (e.altKey) {\n"
		"\t\t\t\tvar k = (e.key || '').toLowerCase();\n"
		"\t\t\t\tvar map = {'w': 'edit_word', 'e': 'edit_plain', 'p': 'prev_note', 'n': 'next_note', 'l': 'all_notes', 'c': 'copy'};\n"
		"\t\t\t\tif (map[k]) {\n"
		"\t\t\t\t\te.preventDefault();\n"
		"\t\t\t\t\twindow.location.href = 'nvda-action://' + map[k];\n"
		"\t\t\t\t}\n"
		"\t\t\t}\n"
		"\t\t});\n"
		"\t</script>\n"
		"</head>\n<body>\n"
		f"\t<main>\n{bodyFragment}\n\t</main>\n"
		"</body>\n</html>"
	)


def _openRichNoteBrowser(
	parent: wx.Window,
	obj: Any,
	noteType: str,
	initialIndex: int | None = None,
	snapshot: tuple[Any, Any, list[dict[str, Any]], int, bool] | None = None,
) -> bool:
	"""
	Opens NVDA 2026.3+ HtmlMessageDialog to display rich Footnotes or Endnotes 'as-is'
	in Browse Mode with Previous/Next, All Notes List, Edit Plain Text, and Edit in Word actions.

	:param parent: Parent wx window.
	:param obj: The Word document NVDAObject.
	:param noteType: Either 'footnote' or 'endnote'.
	:param initialIndex: Optional 0-based index to focus initially.
	:param snapshot: Optional pre-scanned tuple from _collectNotesSnapshot.
	:return: True if HtmlMessageDialog opened cleanly; False if unavailable or failed.
	"""
	global _activeBrowseDialog
	try:
		import gui.message as guiMessage
		HtmlMessageDialogCls = getattr(guiMessage, "HtmlMessageDialog", None)
	except Exception:
		HtmlMessageDialogCls = None

	if HtmlMessageDialogCls is None:
		return False

	# Avoid overlapping non-modal browse windows
	if _activeBrowseDialog is not None:
		try:
			_activeBrowseDialog.Close()
		except Exception:
			pass
		_activeBrowseDialog = None

	doc, sel, entries, closestIdx, _unused_ro = (
		snapshot
		if snapshot is not None
		else _collectNotesSnapshot(obj, noteType, eagerAll=False, initialIndex=initialIndex)
	)
	if not entries:
		return False

	idx = initialIndex if (initialIndex is not None and 0 <= initialIndex < len(entries)) else closestIdx
	_ensureNoteEntryLoaded(entries[idx])
	state: dict[str, Any] = {
		"doc": doc,
		"sel": sel,
		"entries": entries,
		"idx": idx,
		"copyText": "",
		"cleaned": False,
		"idRefs": [],
		"prefetchTask": None,
	}

	def _cleanup(*_unused_args: Any) -> None:
		global _activeBrowseDialog
		if state["cleaned"]:
			return
		state["cleaned"] = True
		task = state.get("prefetchTask")
		if task is not None:
			try:
				task.cancel()
			except Exception:
				pass
			state["prefetchTask"] = None
		state["doc"] = None
		state["sel"] = None
		state["entries"].clear()
		state["idRefs"].clear()
		if _activeBrowseDialog is dlg:
			_activeBrowseDialog = None

	title, fragment, copyText = _renderNoteHtmlFragment(entries[idx], noteType, len(entries), includeActionLinks=True, entryPos=idx)
	state["copyText"] = copyText
	fullHtml = _wrapNoteHtmlDocument(title, fragment)

	dlg = None
	idRefs = [wx.NewIdRef() for _unused_idx in range(5)]
	state["idRefs"] = idRefs
	editWordBtnId, editPlainBtnId, prevBtnId, nextBtnId, allNotesBtnId = [ref.GetId() for ref in idRefs]

	def _refreshView() -> None:
		curEntries = state["entries"]
		if not curEntries or dlg is None:
			return
		curIdx = state["idx"]
		curEntry = _ensureNoteEntryLoaded(curEntries[curIdx]) or curEntries[curIdx]
		newTitle, newFrag, newCopy = _renderNoteHtmlFragment(curEntry, noteType, len(curEntries), includeActionLinks=True, entryPos=curIdx)
		state["copyText"] = newCopy
		dlg.SetTitle(newTitle)
		dlg.setMessage(_wrapNoteHtmlDocument(newTitle, newFrag))
		editPlainBtn = dlg.FindWindowById(editPlainBtnId)
		if editPlainBtn is not None:
			editPlainBtn.Enable(not curEntry.get("meta", {}).get("isComplex", False))
		prevBtn = dlg.FindWindowById(prevBtnId)
		if prevBtn is not None:
			prevBtn.Enable(len(curEntries) > 1 and curIdx > 0)
		nextBtn = dlg.FindWindowById(nextBtnId)
		if nextBtn is not None:
			nextBtn.Enable(len(curEntries) > 1 and curIdx < len(curEntries) - 1)

	def _closeDialogCleanly() -> None:
		if dlg is not None:
			try:
				dlg.Close()
			except Exception:
				pass

	def _onEditInWord(*args: Any) -> None:
		curEntries = state["entries"]
		if not curEntries:
			if not args:
				_closeDialogCleanly()
			return
		curEntry = _ensureNoteEntryLoaded(curEntries[state["idx"]]) or curEntries[state["idx"]]
		targetDoc = state["doc"]
		targetSel = state["sel"]
		targetNote = curEntry.get("note")
		targetMark = curEntry.get("mark", "")
		targetOneBasedIdx = curEntry.get("index", 1)
		_saveNoteReturnAnchor(targetDoc, targetSel, targetNote, noteType, targetMark)
		anchorLabel = _noteReturnAnchor.get("label", targetMark) if _noteReturnAnchor else targetMark
		if not args:
			_closeDialogCleanly()
		_scheduleJumpToWordNote(targetDoc, noteType, targetOneBasedIdx, anchorLabel)

	def _onEditPlain(*args: Any) -> None:
		curEntries = state["entries"]
		if not curEntries:
			return
		curIdx = state["idx"]
		curEntry = _ensureNoteEntryLoaded(curEntries[curIdx]) or curEntries[curIdx]
		if curEntry.get("meta", {}).get("isComplex", False):
			# Translators: Spoken when user attempts plain text edit on a complex note in HTML viewer.
			ui.message(_("This note contains complex objects. Use Edit in Word instead."))
			return
		if not args:
			_closeDialogCleanly()
		_scheduleWxAction(80, _openNoteEditor, parent, obj, noteType, curIdx, False)

	def _onPrevNote(*_unused_args: Any) -> None:
		if state["idx"] > 0:
			state["idx"] -= 1
			_refreshView()

	def _onNextNote(*_unused_args: Any) -> None:
		if state["idx"] + 1 < len(state["entries"]):
			state["idx"] += 1
			_refreshView()

	def _onAllNotes(*args: Any) -> None:
		curIdx = state["idx"]
		if not args:
			_closeDialogCleanly()
		_scheduleWxAction(80, _openNoteEditor, parent, obj, noteType, curIdx, True)

	def _onCopy(*_unused_args: Any) -> None:
		if state["copyText"]:
			api.copyToClip(state["copyText"], notify=True)

	try:
		dlg = HtmlMessageDialogCls(parent, fullHtml, title, buttons=None)

		# Translators: Button label to jump directly into Microsoft Word's note pane for editing.
		dlg.addButton(editWordBtnId, _("Edit in &Word"), callback=_onEditInWord, closesDialog=True)
		# Translators: Button label to edit a simple plain-text note inline.
		dlg.addButton(editPlainBtnId, _("&Edit Plain Text..."), callback=_onEditPlain, closesDialog=True)
		editPlainBtn = dlg.FindWindowById(editPlainBtnId)
		if editPlainBtn is not None:
			editPlainBtn.Enable(not entries[idx].get("meta", {}).get("isComplex", False))

		if len(entries) > 1:
			# Translators: Button label to display the previous footnote or endnote in Browse Mode.
			dlg.addButton(prevBtnId, _("&Previous Note"), callback=_onPrevNote, closesDialog=False)
			# Translators: Button label to display the next footnote or endnote in Browse Mode.
			dlg.addButton(nextBtnId, _("&Next Note"), callback=_onNextNote, closesDialog=False)
			# Translators: Button label to switch to the full All Notes List dialog.
			dlg.addButton(allNotesBtnId, _("All Notes &List"), callback=_onAllNotes, closesDialog=True)
			prevBtn = dlg.FindWindowById(prevBtnId)
			if prevBtn is not None:
				prevBtn.Enable(idx > 0)
			nextBtn = dlg.FindWindowById(nextBtnId)
			if nextBtn is not None:
				nextBtn.Enable(idx < len(entries) - 1)

		# Translators: Button label to copy formatted note text to clipboard.
		dlg.addButton(wx.ID_COPY, _("&Copy"), callback=_onCopy, closesDialog=False)
		dlg.addCloseButton(fallbackAction=True)

		# Register both bare and trailing-slash actions because IE/MSHTML WebViewBackendIE
		# normalizes custom 'nvda-action://<name>' URLs to 'nvda-action://<name>/'.
		for actName, actHandler in (
			("edit_word", _onEditInWord),
			("edit_plain", _onEditPlain),
			("prev_note", _onPrevNote),
			("next_note", _onNextNote),
			("all_notes", _onAllNotes),
			("copy", _onCopy),
			("close", lambda *_unused: _closeDialogCleanly()),
		):
			dlg.registerAction(actName, actHandler)
			dlg.registerAction(f"{actName}/", actHandler)

		def _onCloseEvt(evt: wx.CloseEvent) -> None:
			_cleanup()
			# Let MessageDialog._onCloseEvent handle Hide() and DestroyLater() cleanly once.
			evt.Skip()

		def _onDestroyEvt(evt: Any) -> None:
			_cleanup()
			if evt is not None and hasattr(evt, "Skip"):
				evt.Skip()

		dlg.Bind(wx.EVT_CLOSE, _onCloseEvt)
		dlg.Bind(wx.EVT_WINDOW_DESTROY, _onDestroyEvt)

		_activeBrowseDialog = dlg
		gui.mainFrame.prePopup()
		dlg.Show()
		dlg.Raise()
		gui.mainFrame.postPopup()
		if len(entries) > 1:
			# Silently hydrate remaining notes in memory without reloading active HTML view
			state["prefetchTask"] = _startQuietPrefetchTask(entries, idx, _ensureNoteEntryLoaded)
		return True
	except Exception as e:
		log.warning(f"BOA RichNoteBrowser unavailable, falling back to NoteEditorDialog: {e}")
		if dlg is not None:
			try:
				dlg.Destroy()
			except Exception:
				pass
		_cleanup()
		return False


def _dispatchSmartNoteInspector(parent: wx.Window, obj: Any, noteType: str) -> None:
	"""
	Routes double-tap inspection per Option C Hybrid Smart Routing:
	- Simple plain-text nearest note -> opens WordNoteEditorDialog ready for inline editing.
	- Complex nearest note -> opens HtmlMessageDialog (2026.3+) with fallback to WordNoteEditorDialog.

	:param parent: Parent wx window (typically gui.mainFrame).
	:param obj: The Word document NVDAObject.
	:param noteType: Either 'footnote' or 'endnote'.
	"""
	snapshot = _collectNotesSnapshot(obj, noteType, eagerAll=False)
	_unused_doc, _unused_sel, entries, closestIdx, _unused_ro = snapshot
	if entries:
		_ensureNoteEntryLoaded(entries[closestIdx])
	if entries and entries[closestIdx].get("meta", {}).get("isComplex", False):
		if _openRichNoteBrowser(parent, obj, noteType, initialIndex=closestIdx, snapshot=snapshot):
			return
		# Clear COM snapshot references before fallback modal rescan
		entries.clear()
		_openNoteEditor(parent, obj, noteType, initialIndex=closestIdx, focusList=True)
		return

	entries.clear()
	_openNoteEditor(parent, obj, noteType, initialIndex=closestIdx, focusList=False)


def _showModalEditor(
	dlgFactory: Callable[[], wx.Dialog],
	errorTag: str,
	postActionRunner: Callable[[wx.Dialog], None] | None = None,
) -> None:
	"""
	Safely opens a modal BOA Word editor dialog with NVDA prePopup/postPopup focus management
	and a reentrancy guard so multiple modal editors cannot stack behind Word.

	:param dlgFactory: Callable creating and returning the wx.Dialog instance to show.
	:param errorTag: Short component label used when logging errors.
	:param postActionRunner: Optional callback invoked cleanly after modal teardown and postPopup.
	"""
	global _isEditorOpen
	if _isEditorOpen:
		return
	_isEditorOpen = True
	dlg = None
	pendingAction = None
	try:
		gui.mainFrame.prePopup()
		dlg = dlgFactory()
		dlg.Raise()
		dlg.ShowModal()
		if postActionRunner is not None and dlg is not None:
			pendingAction = getattr(dlg, "_postCloseAction", None)
	except Exception as e:
		log.error(f"BOA {errorTag}: Failed to open dialog: {e}")
	finally:
		if dlg is not None:
			try:
				dlg.Destroy()
			except Exception:
				pass
		try:
			gui.mainFrame.postPopup()
		except Exception:
			pass
		_isEditorOpen = False

	if postActionRunner is not None and pendingAction is not None:
		try:
			postActionRunner(pendingAction)
		except Exception as postErr:
			log.error(f"BOA {errorTag}: Post-modal action failed: {postErr}")


def _openNoteEditor(
	parent: wx.Window,
	obj: Any,
	noteType: str,
	initialIndex: int | None = None,
	focusList: bool = False,
) -> None:
	"""
	Helper scheduled on the main GUI thread to display the Note Editor dialog
	and execute any post-modal action (Browse Formatted or Edit in Word).

	:param parent: Parent wx window (typically gui.mainFrame).
	:param obj: The Word document NVDAObject.
	:param noteType: Note type identifier ("footnote" or "endnote").
	:param initialIndex: Optional 0-based initial selection index.
	:param focusList: True to initially focus the Available Notes list instead of textCtrl.
	"""
	def _runPostAction(actionInfo: dict[str, Any]) -> None:
		actionKind = actionInfo.get("kind")
		targetIdx = actionInfo.get("index", 0)
		if actionKind == "edit_word":
			targetDoc = actionInfo.get("doc")
			oneBasedIdx = actionInfo.get("oneBasedIndex", 1)
			label = actionInfo.get("label", "")
			_scheduleJumpToWordNote(targetDoc, noteType, oneBasedIdx, label)
		elif actionKind == "browse":
			title = actionInfo.get("title", "")
			fragment = actionInfo.get("fragment", "")
			def _launchBrowse() -> None:
				if not _openRichNoteBrowser(parent, obj, noteType, initialIndex=targetIdx):
					if fragment:
						ui.browseableMessage(fragment, title=title, isHtml=True, closeButton=True, copyButton=True)
			_scheduleWxAction(80, _launchBrowse)

	_showModalEditor(
		lambda: WordNoteEditorDialog(parent, obj, noteType, initialIndex=initialIndex, focusList=focusList),
		"NoteEditor",
		postActionRunner=_runPostAction,
	)


def _openCommentEditor(parent: wx.Window, obj: Any) -> None:
	"""
	Helper scheduled on the main GUI thread to display the Comment Editor dialog.

	:param parent: Parent wx window (typically gui.mainFrame).
	:param obj: The Word document NVDAObject.
	"""
	_showModalEditor(lambda: WordCommentEditorDialog(parent, obj), "CommentEditor")


def _isValidTreeItem(tid: Any, rootId: Any = None) -> bool:
	"""
	Validates a wx.TreeItemId cleanly before calling GetItemData or IsExpanded on Windows.

	:param tid: Tree item handle returned by wx.TreeCtrl.
	:param rootId: Hidden root item handle to exclude cleanly.
	:return: True when tid represents a valid user-visible tree node.
	"""
	if not tid or (rootId is not None and tid == rootId):
		return False
	isOkFn = getattr(tid, "IsOk", None)
	if callable(isOkFn):
		try:
			return bool(isOkFn())
		except Exception:
			return False
	return True


def _loadPersistedViewMode(configKey: str) -> str:
	"""
	Loads the persisted 'list' or 'tree' presentation mode for a dialog cleanly.

	:param configKey: Configuration key under boa_config 'word' settings.
	:return: Either 'tree' or 'list' (always defaults to 'list').
	"""
	try:
		val = boa_config.get_feature_state("word", configKey)
		return "tree" if val == "tree" else "list"
	except Exception:
		return "list"


def _savePersistedViewMode(configKey: str, mode: str) -> None:
	"""
	Saves the selected 'list' or 'tree' presentation mode without interrupting dialog flow.

	:param configKey: Configuration key under boa_config 'word' settings.
	:param mode: Selected view mode ('list' or 'tree').
	"""
	normalized = "tree" if mode == "tree" else "list"
	try:
		boa_config.set_feature_state("word", configKey, normalized)
		boa_config.save_config()
	except Exception:
		pass


class ViewModeControl:
	"""
	Encapsulates an isolated wx.Panel containing 'Presentation &View:' and two grouped
	wx.RadioButton controls ('List view' and 'Tree view').

	Isolating the radio buttons inside a dedicated child panel with no StaticBox/GroupBox
	prevents Windows MSAA/NVDA from grouping following ComboBoxes or Lists under
	'Presentation View grouping', while enabling reliable Alt+V accelerator focus.
	"""

	def __init__(
		self,
		parent: Any,
		viewMode: str,
		handler: Callable[[Any], None],
	) -> None:
		"""
		Initializes the isolated presentation selector panel and radio buttons.

		:param parent: Outer wx.Panel or wx.Dialog hosting the selector.
		:param viewMode: Initial presentation mode ('list' or 'tree').
		:param handler: Callback bound to EVT_RADIOBUTTON on both radio buttons.
		"""
		self.panel = wx.Panel(parent)
		if hasattr(self.panel, "SetLabel"):
			try:
				# Translators: Accessible container label for the presentation mode selector panel.
				self.panel.SetLabel(_("Presentation View"))
			except Exception:
				pass

		sizer = wx.BoxSizer(wx.HORIZONTAL)
		alignVert = getattr(wx, "ALIGN_CENTER_VERTICAL", 0)

		# Translators: Label for switching between List view and Tree view in note/comment dialogs.
		self.labelCtrl = wx.StaticText(self.panel, label=_("Presentation &View:"))
		sizer.Add(self.labelCtrl, 0, alignVert | wx.RIGHT, 8)

		# Translators: Option label for flat List view presentation.
		self.listRadio = wx.RadioButton(self.panel, label=_("List view"), style=getattr(wx, "RB_GROUP", 0))
		# Translators: Option label for hierarchical Tree view presentation.
		self.treeRadio = wx.RadioButton(self.panel, label=_("Tree view"))

		sizer.Add(self.listRadio, 0, alignVert | wx.RIGHT, 8)
		sizer.Add(self.treeRadio, 0, alignVert)
		self.panel.SetSizer(sizer)

		self.SetSelection(1 if viewMode == "tree" else 0)
		evtRadio = getattr(wx, "EVT_RADIOBUTTON", "EVT_RADIOBUTTON")
		self.listRadio.Bind(evtRadio, handler)
		self.treeRadio.Bind(evtRadio, handler)

	def GetSelection(self) -> int:
		"""Returns 1 when Tree view is selected, or 0 for List view."""
		return 1 if self.treeRadio.GetValue() else 0

	def SetSelection(self, idx: int) -> None:
		"""Updates active radio button state without triggering GroupBox leaks."""
		isTree = (idx == 1)
		self.listRadio.SetValue(not isTree)
		self.treeRadio.SetValue(isTree)

	def GetActiveRadio(self) -> Any:
		"""Returns whichever wx.RadioButton ('List view' or 'Tree view') is currently active."""
		return self.treeRadio if self.treeRadio.GetValue() else self.listRadio

	def SetFocus(self) -> None:
		"""Moves focus directly to the currently selected radio button."""
		self.GetActiveRadio().SetFocus()

	@property
	def focused(self) -> bool:
		"""Reports whether either presentation radio button currently holds focus (mock/test helper)."""
		return bool(getattr(self.listRadio, "focused", False) or getattr(self.treeRadio, "focused", False))

	def ContainsFocus(self, focusedWin: Any) -> bool:
		"""Returns True when focusedWin is the view panel or one of its radio buttons."""
		return focusedWin in (self.panel, self.listRadio, self.treeRadio)


def getFocusedWindowSafe(*fallbackCandidates: Any) -> Any:
	"""
	Resolves the currently focused wx window using wx.Window.FindFocus(), falling back cleanly
	to checking '.focused' attributes when running under lightweight test mocks.

	:param fallbackCandidates: Candidate mock controls with optional '.focused' flags.
	:return: Focused window/control object or None.
	"""
	findFocusFn = getattr(getattr(wx, "Window", None), "FindFocus", None)
	if callable(findFocusFn):
		try:
			focused = findFocusFn()
			if focused is not None:
				return focused
		except Exception:
			pass
	for ctrl in fallbackCandidates:
		if ctrl is not None and getattr(ctrl, "focused", False):
			return ctrl
	return None


def beginSafeTreeRebuild(treeCtrl: Any, parentPanel: Any = None) -> dict[str, Any]:
	"""
	Prepares a wx.TreeCtrl for a full rebuild without stealing focus from radio/filter
	controls and clears selection before DeleteAllItems() to avoid SysTreeView32 MSAA churn.

	:param treeCtrl: Target wx.TreeCtrl instance.
	:param parentPanel: Optional outer wx.Panel frozen if temporarily hiding an unfocused tree.
	:return: State token to pass to endSafeTreeRebuild().
	"""
	prevFocus = getFocusedWindowSafe(treeCtrl)
	treeHadFocus = (prevFocus is treeCtrl)
	wasShown = False
	panelFrozen = False
	treeFrozen = False

	# When treeCtrl is visible while unfocused, hide inside a frozen parent during rebuild
	# so DeleteAllItems()/SelectItem() emit zero MSAA focus or spurious level events.
	if not treeHadFocus and hasattr(treeCtrl, "IsShown"):
		try:
			wasShown = bool(treeCtrl.IsShown())
		except Exception:
			wasShown = False
		if wasShown:
			if parentPanel is not None and hasattr(parentPanel, "Freeze"):
				try:
					parentPanel.Freeze()
					panelFrozen = True
				except Exception:
					pass
			if hasattr(treeCtrl, "Show"):
				try:
					treeCtrl.Show(False)
				except Exception:
					pass

	if hasattr(treeCtrl, "Freeze"):
		try:
			treeCtrl.Freeze()
			treeFrozen = True
		except Exception:
			pass

	if hasattr(treeCtrl, "UnselectAll"):
		try:
			treeCtrl.UnselectAll()
		except Exception:
			pass

	return {
		"treeCtrl": treeCtrl,
		"parentPanel": parentPanel,
		"prevFocus": prevFocus,
		"treeHadFocus": treeHadFocus,
		"wasShown": wasShown,
		"panelFrozen": panelFrozen,
		"treeFrozen": treeFrozen,
	}


def endSafeTreeRebuild(state: dict[str, Any]) -> None:
	"""
	Restores Freeze/Show state after rebuilding a wx.TreeCtrl and verifies focus was
	not hijacked away from the active control when the tree did not originally own focus.

	:param state: State token produced by beginSafeTreeRebuild().
	"""
	treeCtrl = state.get("treeCtrl")
	parentPanel = state.get("parentPanel")
	prevFocus = state.get("prevFocus")
	treeHadFocus = bool(state.get("treeHadFocus"))

	if state.get("treeFrozen") and treeCtrl is not None and hasattr(treeCtrl, "Thaw"):
		try:
			treeCtrl.Thaw()
		except Exception:
			pass

	if state.get("wasShown") and treeCtrl is not None and hasattr(treeCtrl, "Show"):
		try:
			treeCtrl.Show(True)
		except Exception:
			pass

	if state.get("panelFrozen") and parentPanel is not None and hasattr(parentPanel, "Thaw"):
		try:
			parentPanel.Thaw()
		except Exception:
			pass

	if not treeHadFocus and prevFocus is not None and prevFocus is not treeCtrl:
		nowFocus = getFocusedWindowSafe(treeCtrl)
		if nowFocus is treeCtrl and hasattr(prevFocus, "SetFocus"):
			try:
				prevFocus.SetFocus()
			except Exception:
				pass


def handleViewAndPaneNavigationHook(
	event: Any,
	viewControl: Any,
	onTogglePane: Callable[[], None] | None = None,
) -> bool:
	"""
	Shared EVT_CHAR_HOOK dispatcher enabling Alt+V view-selector focus and Ctrl+Tab / F6
	region toggling across BOA Word organizer dialogs.

	:param event: wxPython key event.
	:param viewControl: ViewModeControl instance (or compatible view switcher).
	:param onTogglePane: Callback switching focus between criteria/editor and results list/tree.
	:return: True if the keystroke was handled and consumed.
	"""
	try:
		key = event.GetKeyCode()
		altDown = bool(event.AltDown())
		ctrlDown = bool(event.ControlDown())
		shiftDown = bool(event.ShiftDown())
	except Exception:
		return False

	# Alt+V (without Ctrl or Shift): jump directly to the active Presentation View radio button
	if altDown and not ctrlDown and not shiftDown and key in (ord("V"), ord("v")):
		if viewControl is not None and hasattr(viewControl, "SetFocus"):
			viewControl.SetFocus()
		return True

	# Ctrl+Tab or F6 (never with Alt): jump cleanly between criteria/editor pane and results list/tree
	if onTogglePane is not None and not altDown:
		isCtrlTab = (key == getattr(wx, "WXK_TAB", 9) and ctrlDown)
		isF6 = (key == getattr(wx, "WXK_F6", 345) and not ctrlDown)
		if isCtrlTab or isF6:
			onTogglePane()
			return True

	return False


def _createViewModeRadioBox(panel: Any, viewMode: str, handler: Callable[[Any], None]) -> ViewModeControl:
	"""
	Builds the shared isolated Presentation &View panel (List view / Tree view) for editor dialogs.

	:param panel: Parent wx.Panel inside the dialog.
	:param viewMode: Initial presentation mode ('list' or 'tree').
	:param handler: EVT_RADIOBUTTON event callback.
	:return: Configured ViewModeControl wrapper holding the isolated child panel.
	"""
	return ViewModeControl(panel, viewMode, handler)


class WordNoteEditorDialog(wx.Dialog):
	"""
	Dialog for viewing, navigating, and safely editing Word Footnotes or Endnotes,
	featuring 4-column rich object and page/overflow visibility, optional Page Tree View,
	overwrite protection, Browse Mode preview, and direct Edit-in-Word launch with Return Anchor support.
	"""

	def __init__(
		self,
		parent: wx.Window,
		wordObj: Any,
		noteType: str = "footnote",
		initialIndex: int | None = None,
		focusList: bool = False,
	) -> None:
		"""
		Initializes the Note Editor dialog and loads notes sorted around the current caret position.

		:param parent: Parent wx window.
		:param wordObj: The Word document NVDAObject.
		:param noteType: Type of notes to display ("footnote" or "endnote").
		:param initialIndex: Optional 0-based index to highlight initially.
		:param focusList: True to place initial focus on Available Notes instead of Note Text.
		"""
		self.wordObj = wordObj
		self.noteType = noteType
		self.doc: Any = None
		self.selection: Any = None
		self.noteEntries: list[dict[str, Any]] = []
		self.activeNoteIndex: int = 0
		self.isReadOnly: bool = False
		self.focusListInitially: bool = focusList
		self.viewMode: str = _loadPersistedViewMode("note_editor_view_mode")
		self._postCloseAction: dict[str, Any] | None = None
		self._prefetchTask: Any = None
		self._isDestroyed: bool = False
		self._noteTreeRoot: Any = None
		self._noteTreeItems: dict[int, Any] = {}
		self._noteGroupTreeIds: dict[Any, Any] = {}
		self._expandedNoteFolders: set[Any] = set()
		self._hasInitializedTreeExpansion: bool = False
		self._pendingTreeFlushCount: int = 0
		self._treeSelectionKind: str = "item"
		self._focusedGroupKey: Any = None
		self._isRebuildingTree: bool = False

		title = (
			# Translators: Title of the Footnote Editor dialog.
			_("Footnote Editor")
			if noteType == "footnote"
			# Translators: Title of the Endnote Editor dialog.
			else _("Endnote Editor")
		)
		super(WordNoteEditorDialog, self).__init__(
			parent,
			title=title,
			style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER,
			size=(760, 560),
		)

		self._loadDocumentAndNotes(initialIndex=initialIndex)
		self._initUI()
		self.CentreOnParent()

	def _loadDocumentAndNotes(self, initialIndex: int | None = None) -> None:
		"""
		Scans the active document for notes of the requested type, eagerly hydrating small
		documents or deferring distant notes to background prefetch while loading the active note.

		:param initialIndex: Optional 0-based initial selection index.
		"""
		doc, sel, entries, closestIdx, isReadOnly = _collectNotesSnapshot(
			self.wordObj,
			self.noteType,
			eagerAll=False,
			initialIndex=initialIndex,
		)
		self.doc = doc
		self.selection = sel
		self.noteEntries = entries
		self.isReadOnly = isReadOnly
		if initialIndex is not None and 0 <= initialIndex < len(entries):
			self.activeNoteIndex = initialIndex
		else:
			self.activeNoteIndex = closestIdx
		if self.noteEntries:
			_ensureNoteEntryLoaded(self.noteEntries[self.activeNoteIndex])

	def _initUI(self) -> None:
		"""Builds the presentation selector, 4-column list, page tree, note preview/edit box, warning banner, and action buttons."""
		self.panel = wx.Panel(self)
		mainSizer = wx.BoxSizer(wx.VERTICAL)

		# 0. Isolated Presentation Switcher Panel (before Available Notes label; initial focus remains unchanged)
		self.viewRadioBox = _createViewModeRadioBox(self.panel, self.viewMode, self._onViewModeChanged)
		mainSizer.Add(self.viewRadioBox.panel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		# 1. 4-Column Notes Overview List & Optional Page Tree View
		# Translators: Label for the list or tree of notes in the document.
		listLabel = wx.StaticText(self.panel, label=_("&Available Notes (Arrow to switch; Enter on complex to browse):"))
		mainSizer.Add(listLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		self.listCtrl = wx.ListCtrl(self.panel, style=wx.LC_REPORT | wx.LC_SINGLE_SEL, size=(-1, 150))
		# Translators: Column header for the note identifier or mark.
		self.listCtrl.InsertColumn(0, _("Mark / Index"), width=100)
		# Translators: Column header describing whether the note is plain text or contains complex objects.
		self.listCtrl.InsertColumn(1, _("Contents"), width=180)
		# Translators: Column header displaying the anchor page and overflow span for a note.
		self.listCtrl.InsertColumn(2, _("Page"), width=130)
		# Translators: Column header for the sanitized preview text of a note.
		self.listCtrl.InsertColumn(3, _("Preview"), width=280)

		for i, entry in enumerate(self.noteEntries):
			idx = self.listCtrl.InsertItem(i, entry["mark"])
			self.listCtrl.SetItem(idx, 1, entry["summary"])
			self.listCtrl.SetItem(idx, 2, entry.get("pageColumn", ""))
			self.listCtrl.SetItem(idx, 3, entry["preview"])

		if self.noteEntries:
			self.listCtrl.Select(self.activeNoteIndex)
			self.listCtrl.Focus(self.activeNoteIndex)

		self.listCtrl.Bind(wx.EVT_LIST_ITEM_SELECTED, self.onNoteSelected)
		self.listCtrl.Bind(wx.EVT_LIST_ITEM_ACTIVATED, self.onNoteActivated)
		mainSizer.Add(self.listCtrl, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)

		self.treeCtrl = wx.TreeCtrl(
			self.panel,
			style=wx.TR_HIDE_ROOT | wx.TR_HAS_BUTTONS | wx.TR_LINES_AT_ROOT | wx.TR_SINGLE,
			size=(-1, 150),
		)
		self._noteTreeRoot = self.treeCtrl.AddRoot("root")
		self.treeCtrl.Bind(wx.EVT_TREE_SEL_CHANGED, self._onTreeSelected)
		self.treeCtrl.Bind(wx.EVT_TREE_ITEM_ACTIVATED, self._onTreeActivated)
		self.treeCtrl.Bind(wx.EVT_TREE_ITEM_EXPANDED, self._onTreeItemExpanded)
		self.treeCtrl.Bind(wx.EVT_TREE_ITEM_COLLAPSED, self._onTreeItemCollapsed)
		self.treeCtrl.Bind(wx.EVT_KEY_DOWN, self._onTreeKeyDown)
		mainSizer.Add(self.treeCtrl, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)

		# 2. Warning Banner (read-only doc or complex object protection)
		self.warnLabel = wx.StaticText(self.panel, label="")
		self.warnLabel.SetForegroundColour(wx.Colour(180, 0, 0))
		mainSizer.Add(self.warnLabel, 0, wx.EXPAND | wx.TOP | wx.LEFT | wx.RIGHT, 8)

		# 3. Note Text Edit / Preview Field
		# Translators: Label for the multi-line note content box.
		editLabel = wx.StaticText(self.panel, label=_("&Note Text:"))
		mainSizer.Add(editLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		self.textCtrl = wx.TextCtrl(self.panel, value="", style=wx.TE_MULTILINE, size=(-1, 150))
		mainSizer.Add(self.textCtrl, 1, wx.EXPAND | wx.ALL, 8)

		# 4. Dialog Buttons
		btnSizer = wx.BoxSizer(wx.HORIZONTAL)

		# Translators: Button label to open formatted Browse Mode view for the selected note.
		self.browseBtn = wx.Button(self.panel, label=_("&Browse Formatted"))
		btnSizer.Add(self.browseBtn, 0, wx.RIGHT, 8)

		# Translators: Button label to jump directly into Microsoft Word's note pane for editing.
		self.editWordBtn = wx.Button(self.panel, label=_("Edit in &Word"))
		btnSizer.Add(self.editWordBtn, 0, wx.RIGHT, 8)

		btnSizer.AddStretchSpacer()

		# Translators: Label for the Save button in the note editor.
		self.saveBtn = wx.Button(self.panel, wx.ID_OK, label=_("&Save Note"))
		btnSizer.Add(self.saveBtn, 0, wx.RIGHT, 8)

		# Translators: Label for the Cancel button in the note editor.
		self.cancelBtn = wx.Button(self.panel, wx.ID_CANCEL, label=_("&Cancel"))
		btnSizer.Add(self.cancelBtn, 0)

		mainSizer.Add(btnSizer, 0, wx.EXPAND | wx.ALL, 8)

		self.panel.SetSizer(mainSizer)

		self.browseBtn.Bind(wx.EVT_BUTTON, self.onBrowseFormatted)
		self.editWordBtn.Bind(wx.EVT_BUTTON, self.onEditInWord)
		self.saveBtn.Bind(wx.EVT_BUTTON, self.onSave)
		self.Bind(wx.EVT_CHAR_HOOK, self.onCharHook)

		self._applyPresentationView(restoreSelection=False)
		self._applySelectedNoteState()

		# Smart initial focus: list/tree when opened from All Notes / complex fallback; text box for editable simple note
		activeComplex = bool(
			self.noteEntries
			and self.noteEntries[self.activeNoteIndex].get("meta", {}).get("isComplex", False)
		)
		if self.focusListInitially or activeComplex or self.isReadOnly or not self.noteEntries:
			if self.viewMode == "tree":
				self.treeCtrl.SetFocus()
			else:
				self.listCtrl.SetFocus()
		else:
			self.textCtrl.SetFocus()

		if self.noteEntries:
			self._prefetchTask = _startQuietPrefetchTask(
				self.noteEntries,
				self.activeNoteIndex,
				_ensureNoteEntryLoaded,
				onChunk=self._onNotePrefetchChunk,
				onComplete=self._onNotePrefetchComplete,
			)

	def _updateNoteRow(self, idx: int) -> None:
		"""Refreshes columns 0-3 of a single Available Notes row without changing focus."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)() or not getattr(self, "listCtrl", None):
			return
		if not (0 <= idx < len(self.noteEntries)):
			return
		entry = self.noteEntries[idx]
		self.listCtrl.SetItem(idx, 0, entry["mark"])
		self.listCtrl.SetItem(idx, 1, entry["summary"])
		self.listCtrl.SetItem(idx, 2, entry.get("pageColumn", ""))
		self.listCtrl.SetItem(idx, 3, entry["preview"])

	def _getNoteTreeGroupKey(self, entry: dict[str, Any]) -> tuple[str, int]:
		"""Returns a deterministic sort key grouping loaded notes by physical anchor page."""
		if not entry.get("loaded"):
			return ("loading", 999999)
		span = entry.get("pageSpan") or {}
		anchorPage = span.get("anchorPage")
		if isinstance(anchorPage, int) and not isinstance(anchorPage, bool) and anchorPage > 0:
			return ("page", anchorPage)
		return ("unknown", 999998)

	def _formatNoteFolderLabel(self, groupKey: tuple[str, int], count: int) -> str:
		"""Formats the readable label for a Page group node in WordNoteEditorDialog."""
		kind, pageVal = groupKey
		if kind == "page":
			if count == 1:
				# Translators: Single-note page folder heading in the note tree view.
				return _("Page {page} (1 note)").format(page=pageVal)
			# Translators: Multi-note page folder heading in the note tree view.
			return _("Page {page} ({count} notes)").format(page=pageVal, count=count)
		if kind == "loading":
			# Translators: Temporary folder heading showing how many notes still need page hydration.
			return _("Loading pages ({count} remaining)...").format(count=count)
		if count == 1:
			# Translators: Fallback page folder heading for 1 note whose page number could not be resolved.
			return _("Page Unknown (1 note)")
		# Translators: Fallback page folder heading for notes whose page numbers could not be resolved.
		return _("Page Unknown ({count} notes)").format(count=count)

	def _formatNoteTreeItemLabel(self, entry: dict[str, Any]) -> str:
		"""Formats a single footnote/endnote child label with mark, richness summary, and overflow badge."""
		mark = entry.get("mark", "") or str(entry.get("index", ""))
		summary = entry.get("summary", "")
		span = entry.get("pageSpan") or {}
		badge = span.get("treeBadge", "") if isinstance(span, dict) else ""
		preview = entry.get("preview", "")
		parts = [f"{mark} — {summary}" if summary else mark]
		if badge:
			parts.append(f"[{badge}]")
		if preview:
			parts.append(preview)
		return " — ".join(parts)

	def _rebuildNoteTree(self, preserveSelection: bool = True, preserveExpansion: bool = True) -> None:
		"""Projects cached note entries into Option B Page X folders cleanly using Freeze/Thaw."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)() or not getattr(self, "treeCtrl", None):
			return

		if preserveExpansion and self._noteGroupTreeIds and hasattr(self.treeCtrl, "IsExpanded"):
			for gKey, gTid in list(self._noteGroupTreeIds.items()):
				try:
					if self.treeCtrl.IsExpanded(gTid):
						self._expandedNoteFolders.add(gKey)
					else:
						self._expandedNoteFolders.discard(gKey)
				except Exception:
					pass

		buckets: dict[tuple[str, int], list[int]] = {}
		entryToGroup: dict[int, tuple[str, int]] = {}
		for idx, entry in enumerate(self.noteEntries):
			gKey = self._getNoteTreeGroupKey(entry)
			buckets.setdefault(gKey, []).append(idx)
			entryToGroup[idx] = gKey

		orderRank = {"page": 0, "unknown": 1, "loading": 2}
		sortedKeys = sorted(buckets.keys(), key=lambda k: (orderRank.get(k[0], 9), k[1]))

		if not self._hasInitializedTreeExpansion and self.noteEntries:
			activeKey = entryToGroup.get(self.activeNoteIndex)
			if activeKey is not None:
				self._expandedNoteFolders = {activeKey}
			self._hasInitializedTreeExpansion = True

		rebuildState = beginSafeTreeRebuild(self.treeCtrl, getattr(self, "panel", None))
		self._isRebuildingTree = True
		try:
			self.treeCtrl.DeleteAllItems()
			self._noteTreeRoot = self.treeCtrl.AddRoot("root")
			self._noteTreeItems.clear()
			self._noteGroupTreeIds.clear()

			for gKey in sortedKeys:
				indices = buckets[gKey]
				folderLabel = self._formatNoteFolderLabel(gKey, len(indices))
				gTid = self.treeCtrl.AppendItem(self._noteTreeRoot, folderLabel)
				self.treeCtrl.SetItemData(gTid, {"kind": "group", "groupKey": gKey, "count": len(indices)})
				self._noteGroupTreeIds[gKey] = gTid

				for entryIdx in indices:
					entry = self.noteEntries[entryIdx]
					childTid = self.treeCtrl.AppendItem(gTid, self._formatNoteTreeItemLabel(entry))
					self.treeCtrl.SetItemData(childTid, {"kind": "item", "index": entryIdx})
					self._noteTreeItems[entryIdx] = childTid

				if gKey in self._expandedNoteFolders and hasattr(self.treeCtrl, "Expand"):
					try:
						self.treeCtrl.Expand(gTid)
					except Exception:
						pass

			targetTid = None
			if preserveSelection and self._treeSelectionKind == "group" and self._focusedGroupKey in self._noteGroupTreeIds:
				targetTid = self._noteGroupTreeIds[self._focusedGroupKey]
			elif self.activeNoteIndex in self._noteTreeItems:
				targetTid = self._noteTreeItems[self.activeNoteIndex]
				activeGKey = entryToGroup.get(self.activeNoteIndex)
				if (
					activeGKey in self._noteGroupTreeIds
					and activeGKey not in self._expandedNoteFolders
					and hasattr(self.treeCtrl, "Expand")
				):
					try:
						self.treeCtrl.Expand(self._noteGroupTreeIds[activeGKey])
						self._expandedNoteFolders.add(activeGKey)
					except Exception:
						pass

			if targetTid is not None:
				self.treeCtrl.SelectItem(targetTid)
				if rebuildState["treeHadFocus"] and hasattr(self.treeCtrl, "EnsureVisible"):
					try:
						self.treeCtrl.EnsureVisible(targetTid)
					except Exception:
						pass
		finally:
			self._isRebuildingTree = False
			endSafeTreeRebuild(rebuildState)

	def _applyPresentationView(self, restoreSelection: bool = True) -> None:
		"""Switches visibility between List View and Tree View in memory without COM scans."""
		isTree = (self.viewMode == "tree")
		self.listCtrl.Show(not isTree)
		if isTree:
			self._treeSelectionKind = "item"
			self._focusedGroupKey = None
			# Rebuild while treeCtrl is still hidden to suppress Win32 SysTreeView32 WinEvents
			self._rebuildNoteTree(preserveSelection=True, preserveExpansion=True)
			self.treeCtrl.Show(True)
		else:
			self.treeCtrl.Show(False)
			if restoreSelection and self.noteEntries and 0 <= self.activeNoteIndex < len(self.noteEntries):
				self.listCtrl.Select(self.activeNoteIndex)
				self.listCtrl.Focus(self.activeNoteIndex)
				self._treeSelectionKind = "item"
				self._focusedGroupKey = None
		self.panel.Layout()

	def _onViewModeChanged(self, _unused_event: Any) -> None:
		"""Handles Presentation RadioBox toggles while keeping keyboard focus on the RadioBox."""
		self.viewMode = "tree" if self.viewRadioBox.GetSelection() == 1 else "list"
		_savePersistedViewMode("note_editor_view_mode", self.viewMode)
		self._applyPresentationView(restoreSelection=True)
		self._applySelectedNoteState()

	def _onTreeItemExpanded(self, event: Any) -> None:
		"""Tracks expanded Page folders in Option B tree mode."""
		try:
			payload = self.treeCtrl.GetItemData(event.GetItem())
			if isinstance(payload, dict) and payload.get("kind") == "group":
				self._expandedNoteFolders.add(payload.get("groupKey"))
		except Exception:
			pass

	def _onTreeItemCollapsed(self, event: Any) -> None:
		"""Tracks collapsed Page folders in Option B tree mode."""
		try:
			payload = self.treeCtrl.GetItemData(event.GetItem())
			if isinstance(payload, dict) and payload.get("kind") == "group":
				self._expandedNoteFolders.discard(payload.get("groupKey"))
		except Exception:
			pass

	def _onTreeSelected(self, event: Any) -> None:
		"""Syncs selected Tree node (either Page folder or Note child) with the editor pane."""
		if self._isRebuildingTree or self._isDestroyed:
			return
		try:
			tid = event.GetItem()
			if not _isValidTreeItem(tid, self._noteTreeRoot):
				return
			payload = self.treeCtrl.GetItemData(tid)
		except Exception:
			payload = None
		if not isinstance(payload, dict):
			return

		if payload.get("kind") == "group":
			self._treeSelectionKind = "group"
			self._focusedGroupKey = payload.get("groupKey")
			self._applySelectedNoteState()
			return

		idx = payload.get("index", -1)
		if 0 <= idx < len(self.noteEntries):
			self._treeSelectionKind = "item"
			self._focusedGroupKey = None
			self.activeNoteIndex = idx
			wasLoaded = bool(self.noteEntries[idx].get("loaded"))
			if not wasLoaded:
				_ensureNoteEntryLoaded(self.noteEntries[idx])
				self._updateNoteRow(idx)
				if tid and hasattr(self.treeCtrl, "SetItemText"):
					self.treeCtrl.SetItemText(tid, self._formatNoteTreeItemLabel(self.noteEntries[idx]))
			self._applySelectedNoteState()

	def _handleNoteTreeActivate(self, tid: Any) -> None:
		"""Expands/collapses Page folders on Enter or opens/focuses the selected Note child."""
		try:
			payload = self.treeCtrl.GetItemData(tid) if tid else None
		except Exception:
			payload = None
		if not isinstance(payload, dict):
			return
		if payload.get("kind") == "group":
			gKey = payload.get("groupKey")
			count = payload.get("count", 0)
			isExpanded = bool(hasattr(self.treeCtrl, "IsExpanded") and self.treeCtrl.IsExpanded(tid))
			if isExpanded:
				if hasattr(self.treeCtrl, "Collapse"):
					self.treeCtrl.Collapse(tid)
				self._expandedNoteFolders.discard(gKey)
				# Translators: Speech announcement when collapsing a page group folder.
				ui.message(_("Collapsed, {count} notes").format(count=count))
			else:
				if hasattr(self.treeCtrl, "Expand"):
					self.treeCtrl.Expand(tid)
				self._expandedNoteFolders.add(gKey)
				# Translators: Speech announcement when expanding a page group folder.
				ui.message(_("Expanded, {count} notes").format(count=count))
			return
		self.onNoteActivated(None)

	def _onTreeActivated(self, event: Any) -> None:
		"""Handles double-click/Enter activation inside the note Tree View."""
		tid = event.GetItem() if event is not None and hasattr(event, "GetItem") else self.treeCtrl.GetSelection()
		self._handleNoteTreeActivate(tid)

	def _onTreeKeyDown(self, event: wx.KeyEvent) -> None:
		"""Routes Enter inside Tree View consistently without dropping standard arrow/expand keys."""
		if event.GetKeyCode() == wx.WXK_RETURN:
			self._handleNoteTreeActivate(self.treeCtrl.GetSelection())
			return
		event.Skip()

	def _onNotePrefetchChunk(self, loadedIndices: list[int]) -> None:
		"""Applies hydrated note metadata rows cleanly across List View and coalesced Page folders."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)():
			return
		for idx in loadedIndices:
			self._updateNoteRow(idx)
		if self.viewMode == "tree":
			self._pendingTreeFlushCount += len(loadedIndices)
			if self._pendingTreeFlushCount >= 12:
				self._pendingTreeFlushCount = 0
				self._rebuildNoteTree(preserveSelection=True, preserveExpansion=True)

	def _onNotePrefetchComplete(self, _unused_result: Any) -> None:
		"""Flushes final Page folder grouping cleanly after background note prefetch finishes."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)():
			return
		if self.viewMode == "tree" and self._pendingTreeFlushCount > 0:
			self._pendingTreeFlushCount = 0
			self._rebuildNoteTree(preserveSelection=True, preserveExpansion=True)

	def _isActiveNoteComplex(self) -> bool:
		"""Returns True if the currently selected note contains rich/non-text objects."""
		if not self.noteEntries or not (0 <= self.activeNoteIndex < len(self.noteEntries)):
			return False
		return bool(self.noteEntries[self.activeNoteIndex].get("meta", {}).get("isComplex", False))

	def _applySelectedNoteState(self) -> None:
		"""Updates the warning banner, text box read-only status, and button states for activeNoteIndex."""
		if self.viewMode == "tree" and self._treeSelectionKind == "group":
			# Translators: Message shown when a Page group folder is focused in Tree View.
			self.textCtrl.SetValue(_("Page folder selected. Expand to view or edit individual notes."))
			self.textCtrl.SetEditable(False)
			self.saveBtn.Disable()
			self.browseBtn.Disable()
			self.editWordBtn.Disable()
			self.warnLabel.Hide()
			self.panel.Layout()
			return

		if not self.noteEntries or not (0 <= self.activeNoteIndex < len(self.noteEntries)):
			self.textCtrl.SetValue("")
			self.textCtrl.SetEditable(False)
			self.saveBtn.Disable()
			self.browseBtn.Disable()
			self.editWordBtn.Disable()
			self.warnLabel.Hide()
			self.panel.Layout()
			return

		entry = self.noteEntries[self.activeNoteIndex]
		self.textCtrl.SetValue(entry.get("plainText", ""))
		self.browseBtn.Enable()
		self.editWordBtn.Enable()

		isComplex = bool(entry.get("meta", {}).get("isComplex", False))
		if self.isReadOnly:
			self.textCtrl.SetEditable(False)
			self.saveBtn.Disable()
			# Translators: Warning message shown in the note editor when the document is read-only.
			self.warnLabel.SetLabel(_("Notice: Document is read-only or protected. Text editing is disabled."))
			self.warnLabel.Show()
		elif isComplex:
			self.textCtrl.SetEditable(False)
			self.saveBtn.Disable()
			# Translators: Warning explaining why direct plain-text overwrite is blocked for a complex note.
			warnMsg = _("{summary}. Plain text overwrite is disabled to preserve objects; use Browse Formatted or Edit in Word.").format(
				summary=entry.get("summary", "")
			)
			self.warnLabel.SetLabel(warnMsg)
			self.warnLabel.Show()
		else:
			self.textCtrl.SetEditable(True)
			self.saveBtn.Enable()
			self.warnLabel.SetLabel("")
			self.warnLabel.Hide()

		self.panel.Layout()

	def onNoteSelected(self, event: wx.ListEvent) -> None:
		"""
		Updates the text editor field, warning banner, and buttons when selecting another note.

		:param event: wxPython list selection event.
		"""
		idx = event.GetIndex()
		if 0 <= idx < len(self.noteEntries):
			self.activeNoteIndex = idx
			if not self.noteEntries[idx].get("loaded"):
				_ensureNoteEntryLoaded(self.noteEntries[idx])
				self._updateNoteRow(idx)
			self._applySelectedNoteState()

	def onNoteActivated(self, event: wx.ListEvent) -> None:
		"""
		Pressing Enter on a row jumps to Note Text if plain text, or opens Browse Formatted if complex.

		:param event: wxPython list activation event.
		"""
		if not self.noteEntries:
			return
		if not self.noteEntries[self.activeNoteIndex].get("loaded"):
			_ensureNoteEntryLoaded(self.noteEntries[self.activeNoteIndex])
			self._updateNoteRow(self.activeNoteIndex)
		if self._isActiveNoteComplex() or self.isReadOnly:
			self.onBrowseFormatted(None)
		else:
			self.textCtrl.SetFocus()

	def onBrowseFormatted(self, event: Any) -> None:
		"""
		Schedules formatted Browse Mode inspection for the selected note and dismisses the modal dialog.

		:param event: wxPython button event or None.
		"""
		if not self.noteEntries or (self.viewMode == "tree" and self._treeSelectionKind == "group"):
			return
		entry = _ensureNoteEntryLoaded(self.noteEntries[self.activeNoteIndex]) or self.noteEntries[self.activeNoteIndex]
		title, fragment, _unused_copy = _renderNoteHtmlFragment(
			entry,
			self.noteType,
			len(self.noteEntries),
			includeActionLinks=False,
		)
		self._postCloseAction = {
			"kind": "browse",
			"index": self.activeNoteIndex,
			"title": title,
			"fragment": fragment,
		}
		self.EndModal(wx.ID_OK)

	def onEditInWord(self, event: Any) -> None:
		"""
		Saves the main-body Return Anchor and closes the modal dialog to jump into Word's note pane.

		:param event: wxPython button event or None.
		"""
		if not self.noteEntries or (self.viewMode == "tree" and self._treeSelectionKind == "group"):
			return
		entry = _ensureNoteEntryLoaded(self.noteEntries[self.activeNoteIndex]) or self.noteEntries[self.activeNoteIndex]
		_saveNoteReturnAnchor(self.doc, self.selection, entry.get("note"), self.noteType, entry.get("mark", ""))
		anchorLabel = _noteReturnAnchor.get("label", entry.get("mark", "")) if _noteReturnAnchor else entry.get("mark", "")
		self._postCloseAction = {
			"kind": "edit_word",
			"index": self.activeNoteIndex,
			"oneBasedIndex": entry.get("index", 1),
			"doc": self.doc,
			"label": anchorLabel,
		}
		self.EndModal(wx.ID_OK)

	def _toggleFocusPane(self) -> None:
		"""Toggles keyboard focus directly between Available Notes (List/Tree) and Note Text."""
		activeResults = self.treeCtrl if self.viewMode == "tree" else self.listCtrl
		focused = getFocusedWindowSafe(self.listCtrl, self.treeCtrl, self.textCtrl)
		if focused in (self.listCtrl, self.treeCtrl):
			self.textCtrl.SetFocus()
		else:
			activeResults.SetFocus()

	def onCharHook(self, event: wx.KeyEvent) -> None:
		"""
		Handles Escape to close, Ctrl+S to save plain-text notes safely, Alt+V to focus
		Presentation View, and Ctrl+Tab / F6 to switch between Available Notes and Note Text.

		:param event: wxPython key event.
		"""
		if handleViewAndPaneNavigationHook(event, self.viewRadioBox, self._toggleFocusPane):
			return
		if event.GetKeyCode() == wx.WXK_ESCAPE:
			self.EndModal(wx.ID_CANCEL)
		elif (
			event.GetKeyCode() == ord('S')
			and event.ControlDown()
			and not self.isReadOnly
			and not (self.viewMode == "tree" and self._treeSelectionKind == "group")
			and not self._isActiveNoteComplex()
		):
			self.onSave(None)
		else:
			event.Skip()

	def onSave(self, event: Any) -> None:
		"""
		Writes the edited plain text back to Word COM Range after verifying the note is non-complex.

		:param event: wxPython button event or None when triggered via Ctrl+S.
		"""
		if not self.noteEntries:
			self.EndModal(wx.ID_CANCEL)
			return
		if self.viewMode == "tree" and self._treeSelectionKind == "group":
			return
		_ensureNoteEntryLoaded(self.noteEntries[self.activeNoteIndex])
		if self.isReadOnly:
			self.EndModal(wx.ID_CANCEL)
			return
		if self._isActiveNoteComplex():
			# Translators: Spoken error if user attempts to save plain text over a complex note.
			ui.message(_("Cannot overwrite a complex note with plain text. Use Edit in Word instead."))
			return

		newText = self.textCtrl.GetValue().strip()
		try:
			activeNote = self.noteEntries[self.activeNoteIndex]["note"]
			activeNote.Range.Text = newText
			# Translators: Announcement spoken when a note's text is successfully saved.
			ui.message(_("Note updated successfully."))
			self.EndModal(wx.ID_OK)
		except Exception as e:
			log.error(f"BOA NoteEditor: Failed to save note text: {e}")
			# Translators: Spoken error message when saving a note fails.
			ui.message(_("Failed to update note: Document error."))
			self.EndModal(wx.ID_CANCEL)

	def Destroy(self) -> bool:
		"""
		Stops any active background prefetch task and releases COM references immediately,
		preventing WINWORD.EXE zombie processes from lingering in the background.

		:return: True if the dialog was destroyed successfully.
		"""
		self._isDestroyed = True
		if self._prefetchTask is not None:
			try:
				self._prefetchTask.cancel()
			except Exception:
				pass
			self._prefetchTask = None
		if getattr(self, "treeCtrl", None) is not None:
			try:
				self.treeCtrl.DeleteAllItems()
			except Exception:
				pass
		self._noteTreeItems.clear()
		self._noteGroupTreeIds.clear()
		self._expandedNoteFolders.clear()
		self.doc = None
		self.selection = None
		self.noteEntries.clear()
		return super(WordNoteEditorDialog, self).Destroy()


class WordCommentEditorDialog(wx.Dialog):
	"""
	Dialog for viewing, navigating, and safely editing Word Comments and reviewing replies.
	"""

	def __init__(self, parent: wx.Window, wordObj: Any) -> None:
		"""
		Initializes the Comment Editor dialog and loads comments sorted around the caret.

		:param parent: Parent wx window.
		:param wordObj: The Word document NVDAObject.
		"""
		self.wordObj = wordObj
		self.doc: Any = None
		self.commentsList: list[Any] = []
		self.commentEntries: list[dict[str, Any]] = []
		self.activeCommentIndex: int = 0
		self.isReadOnly: bool = False
		self.viewMode: str = _loadPersistedViewMode("comment_editor_view_mode")
		self._prefetchTask: Any = None
		self._isDestroyed: bool = False
		self._commentTreeRoot: Any = None
		self._commentTreeIds: dict[int, Any] = {}
		self._expandedCommentIndices: set[int] = set()
		self._hasInitializedTreeExpansion: bool = False
		self._isRebuildingTree: bool = False

		# Translators: Title of the Comment Editor dialog.
		dlgTitle = _("Comment Editor & Thread Viewer")
		super(WordCommentEditorDialog, self).__init__(
			parent,
			title=dlgTitle,
			style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER,
			size=(660, 560),
		)

		self._loadDocumentAndComments()
		self._initUI()
		self.CentreOnParent()

	def _loadDocumentAndComments(self) -> None:
		"""
		Scans the active document for comments, hydrating either all entries (small documents)
		or the nearest comment immediately while leaving remaining rows for background prefetch.
		"""
		try:
			doc, sel, _unused_app = _getComWordObjects(self.wordObj)
			if doc is not None:
				self.doc = doc

				protType = _safeComGetAttr(self.doc, "ProtectionType")
				if protType is not None and protType != WD_NO_PROTECTION:
					self.isReadOnly = True

				collection = _safeComGetAttr(self.doc, "Comments")
				totalComments = _safeComGetAttr(collection, "Count") or 0

				# Auto-focus the comment nearest to the current caret offset
				caretStart = _safeComGetAttr(sel, "Start") or 0
				closestIdx = 0
				closestDist = float("inf")
				# Translators: Temporary status label while background scan hydrates a comment row.
				loadingLabel = _("Loading...")

				for i in range(1, min(int(totalComments), MAX_COM_SCAN) + 1):
					try:
						cmItem = _getCollectionItem(collection, i)
						if cmItem is not None:
							scopeObj = _safeComGetAttr(cmItem, "Scope")
							cmStart = _safeComGetAttr(scopeObj, "Start") or 0
							dist = abs(cmStart - caretStart)
							if dist < closestDist:
								closestDist = dist
								closestIdx = len(self.commentEntries)
							self.commentsList.append(cmItem)
							self.commentEntries.append({
								"index": i,
								"comment": cmItem,
								"author": "",
								"status": loadingLabel,
								"preview": "",
								"text": "",
								"scopePreview": "",
								"replies": [],
								"loaded": False,
							})
					except Exception:
						pass

				if self.commentEntries:
					self.activeCommentIndex = closestIdx
					if len(self.commentEntries) <= ASYNC_COMMENT_THRESHOLD:
						for entry in self.commentEntries:
							_ensureCommentEntryLoaded(entry)
					else:
						_ensureCommentEntryLoaded(self.commentEntries[self.activeCommentIndex])
		except Exception as e:
			log.error(f"BOA CommentEditor: Failed to scan comments: {e}")

	def _initUI(self) -> None:
		"""Builds the presentation switcher, comment list, comment thread tree, text editor, replies viewer, and buttons."""
		self.panel = wx.Panel(self)
		mainSizer = wx.BoxSizer(wx.VERTICAL)

		# 0. Isolated Presentation Switcher Panel (before Comments List; initial focus remains on textCtrl)
		self.viewRadioBox = _createViewModeRadioBox(self.panel, self.viewMode, self._onViewModeChanged)
		mainSizer.Add(self.viewRadioBox.panel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		# 1. Comments List & Optional Thread Tree View
		# Translators: Label for the list or tree of comments in the document.
		listLabel = wx.StaticText(self.panel, label=_("&Comments List (Shift+Tab from text to browse):"))
		mainSizer.Add(listLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		self.listCtrl = wx.ListCtrl(self.panel, style=wx.LC_REPORT | wx.LC_SINGLE_SEL, size=(-1, 130))
		# Translators: Column header for the comment author.
		self.listCtrl.InsertColumn(0, _("Author"), width=120)
		# Translators: Column header for the status of a comment (Active or Resolved).
		self.listCtrl.InsertColumn(1, _("Status"), width=90)
		# Translators: Column header for the comment content preview.
		self.listCtrl.InsertColumn(2, _("Comment Preview"), width=390)

		for i, entry in enumerate(self.commentEntries):
			idx = self.listCtrl.InsertItem(i, entry["author"])
			self.listCtrl.SetItem(idx, 1, entry["status"])
			self.listCtrl.SetItem(idx, 2, entry["preview"])

		if self.commentEntries:
			self.listCtrl.Select(self.activeCommentIndex)
			self.listCtrl.Focus(self.activeCommentIndex)

		self.listCtrl.Bind(wx.EVT_LIST_ITEM_SELECTED, self.onCommentSelected)
		mainSizer.Add(self.listCtrl, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)

		self.treeCtrl = wx.TreeCtrl(
			self.panel,
			style=wx.TR_HIDE_ROOT | wx.TR_HAS_BUTTONS | wx.TR_LINES_AT_ROOT | wx.TR_SINGLE,
			size=(-1, 130),
		)
		self._commentTreeRoot = self.treeCtrl.AddRoot("root")
		self.treeCtrl.Bind(wx.EVT_TREE_SEL_CHANGED, self._onCommentTreeSelected)
		self.treeCtrl.Bind(wx.EVT_TREE_ITEM_ACTIVATED, self._onCommentTreeActivated)
		self.treeCtrl.Bind(wx.EVT_TREE_ITEM_EXPANDED, self._onCommentTreeExpanded)
		self.treeCtrl.Bind(wx.EVT_TREE_ITEM_COLLAPSED, self._onCommentTreeCollapsed)
		self.treeCtrl.Bind(wx.EVT_KEY_DOWN, self._onCommentTreeKeyDown)
		mainSizer.Add(self.treeCtrl, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)

		# 2. Editable Comment Text
		# Translators: Label for the editable comment text box.
		editLabel = wx.StaticText(self.panel, label=_("&Comment Text:"))
		mainSizer.Add(editLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		initialText = ""
		if self.commentEntries:
			activeEntry = _ensureCommentEntryLoaded(self.commentEntries[self.activeCommentIndex])
			initialText = activeEntry.get("text", "") if activeEntry else ""

		self.textCtrl = wx.TextCtrl(self.panel, value=initialText, style=wx.TE_MULTILINE, size=(-1, 110))
		if self.isReadOnly:
			self.textCtrl.SetEditable(False)
		mainSizer.Add(self.textCtrl, 1, wx.EXPAND | wx.ALL, 8)

		# 3. Replies Thread Display
		# Translators: Label for the replies thread box.
		threadLabel = wx.StaticText(self.panel, label=_("&Thread Replies (Read-Only):"))
		mainSizer.Add(threadLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		self.repliesCtrl = wx.TextCtrl(self.panel, value=self._formatRepliesText(), style=wx.TE_MULTILINE | wx.TE_READONLY, size=(-1, 90))
		mainSizer.Add(self.repliesCtrl, 0, wx.EXPAND | wx.ALL, 8)

		# 4. Buttons
		btnSizer = wx.BoxSizer(wx.HORIZONTAL)
		btnSizer.AddStretchSpacer()

		# Translators: Label for the Save Comment button.
		self.saveBtn = wx.Button(self.panel, wx.ID_OK, label=_("&Save Comment"))
		if self.isReadOnly or not self.commentEntries:
			self.saveBtn.Disable()
		btnSizer.Add(self.saveBtn, 0, wx.RIGHT, 8)

		# Translators: Label for the Close button in the comment editor.
		self.cancelBtn = wx.Button(self.panel, wx.ID_CANCEL, label=_("&Close"))
		btnSizer.Add(self.cancelBtn, 0)

		mainSizer.Add(btnSizer, 0, wx.EXPAND | wx.ALL, 8)

		self.panel.SetSizer(mainSizer)

		self.saveBtn.Bind(wx.EVT_BUTTON, self.onSave)
		self.Bind(wx.EVT_CHAR_HOOK, self.onCharHook)

		self._applyPresentationView(restoreSelection=False)
		self.textCtrl.SetFocus()

		if self.commentEntries:
			self._prefetchTask = _startQuietPrefetchTask(
				self.commentEntries,
				self.activeCommentIndex,
				_ensureCommentEntryLoaded,
				onChunk=self._onCommentPrefetchChunk,
			)

	def _updateCommentRow(self, idx: int) -> None:
		"""Refreshes columns 0-2 of a single Comments List row without changing focus."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)() or not getattr(self, "listCtrl", None):
			return
		if not (0 <= idx < len(self.commentEntries)):
			return
		entry = self.commentEntries[idx]
		self.listCtrl.SetItem(idx, 0, entry["author"])
		self.listCtrl.SetItem(idx, 1, entry["status"])
		self.listCtrl.SetItem(idx, 2, entry["preview"])

	def _formatCommentTreeLabel(self, entry: dict[str, Any]) -> str:
		"""Formats a Level-0 comment node label with author, status, reply count, and preview."""
		if not entry.get("loaded"):
			idx = entry.get("index", "")
			status = entry.get("status", "")
			# Translators: Placeholder label for a comment node before background hydration completes.
			return _("Comment {num} ({status})").format(num=idx, status=status)
		# Translators: Fallback author name when comment author is empty in tree view.
		author = entry.get("author") or _("Unknown Author")
		status = entry.get("status", "")
		replies = entry.get("replies", [])
		preview = entry.get("preview", "")
		if replies:
			# Translators: Comment node label with author, status, reply count, and snippet.
			return _("{author} ({status}, {replies} replies): {preview}").format(
				author=author, status=status, replies=len(replies), preview=preview
			)
		# Translators: Comment node label with author, status, and snippet.
		return _("{author} ({status}): {preview}").format(author=author, status=status, preview=preview)

	def _appendCommentDetailChildren(self, parentTid: Any, idx: int, entry: dict[str, Any]) -> None:
		"""Populates Level-1 commented-text excerpt and reply children under a comment tree node."""
		if not entry.get("loaded"):
			return
		scopePreview = entry.get("scopePreview", "")
		if scopePreview:
			# Translators: Detail node under a comment showing the commented document excerpt.
			scopeText = _('Commented text: "{text}"').format(text=scopePreview)
			childTid = self.treeCtrl.AppendItem(parentTid, scopeText)
			self.treeCtrl.SetItemData(childTid, {"kind": "detail", "index": idx, "detailText": scopeText})

		for rIdx, rep in enumerate(entry.get("replies", []), start=1):
			rAuth = rep.get("author", "")
			rTxt = rep.get("text", "")
			if rAuth:
				# Translators: Reply child node under a comment showing reply number, author, and text.
				repLine = _("Reply {num} by {author}: {text}").format(num=rIdx, author=rAuth, text=rTxt)
			else:
				# Translators: Reply child node under a comment showing reply number and text.
				repLine = _("Reply {num}: {text}").format(num=rIdx, text=rTxt)
			repTid = self.treeCtrl.AppendItem(parentTid, repLine)
			self.treeCtrl.SetItemData(repTid, {"kind": "detail", "index": idx, "detailText": repLine})

	def _rebuildCommentTree(self, preserveSelection: bool = True) -> None:
		"""Builds fixed document-order Comment -> Reply tree nodes without COM calls."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)() or not getattr(self, "treeCtrl", None):
			return

		if not self._hasInitializedTreeExpansion and self.commentEntries:
			self._expandedCommentIndices = {self.activeCommentIndex}
			self._hasInitializedTreeExpansion = True

		rebuildState = beginSafeTreeRebuild(self.treeCtrl, getattr(self, "panel", None))
		self._isRebuildingTree = True
		try:
			self.treeCtrl.DeleteAllItems()
			self._commentTreeRoot = self.treeCtrl.AddRoot("root")
			self._commentTreeIds.clear()

			for i, entry in enumerate(self.commentEntries):
				tid = self.treeCtrl.AppendItem(self._commentTreeRoot, self._formatCommentTreeLabel(entry))
				self.treeCtrl.SetItemData(tid, {"kind": "item", "index": i})
				self._commentTreeIds[i] = tid
				self._appendCommentDetailChildren(tid, i, entry)
				if i in self._expandedCommentIndices and hasattr(self.treeCtrl, "Expand"):
					try:
						self.treeCtrl.Expand(tid)
					except Exception:
						pass

			if preserveSelection and self.activeCommentIndex in self._commentTreeIds:
				targetTid = self._commentTreeIds[self.activeCommentIndex]
				self.treeCtrl.SelectItem(targetTid)
				if rebuildState["treeHadFocus"] and hasattr(self.treeCtrl, "EnsureVisible"):
					try:
						self.treeCtrl.EnsureVisible(targetTid)
					except Exception:
						pass
		finally:
			self._isRebuildingTree = False
			endSafeTreeRebuild(rebuildState)

	def _updateCommentTreeNode(self, idx: int) -> None:
		"""Updates a single comment tree item and its reply children in place without moving nodes."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)() or not getattr(self, "treeCtrl", None):
			return
		tid = self._commentTreeIds.get(idx)
		if not tid or not (0 <= idx < len(self.commentEntries)):
			return
		entry = self.commentEntries[idx]
		if hasattr(self.treeCtrl, "SetItemText"):
			self.treeCtrl.SetItemText(tid, self._formatCommentTreeLabel(entry))
		if hasattr(self.treeCtrl, "DeleteChildren"):
			try:
				self.treeCtrl.DeleteChildren(tid)
				self._appendCommentDetailChildren(tid, idx, entry)
			except Exception:
				pass
		else:
			# Fallback for lightweight test tree mocks lacking DeleteChildren
			self._rebuildCommentTree(preserveSelection=True)

	def _applyPresentationView(self, restoreSelection: bool = True) -> None:
		"""Toggles List View and Tree View in memory without re-scanning comments."""
		isTree = (self.viewMode == "tree")
		self.listCtrl.Show(not isTree)
		if isTree:
			# Rebuild while treeCtrl is still hidden to suppress Win32 SysTreeView32 WinEvents
			self._rebuildCommentTree(preserveSelection=True)
			self.treeCtrl.Show(True)
		else:
			self.treeCtrl.Show(False)
			if restoreSelection and self.commentEntries and 0 <= self.activeCommentIndex < len(self.commentEntries):
				self.listCtrl.Select(self.activeCommentIndex)
				self.listCtrl.Focus(self.activeCommentIndex)
		self.panel.Layout()

	def _onViewModeChanged(self, _unused_event: Any) -> None:
		"""Handles Presentation RadioBox toggles while keeping keyboard focus on the RadioBox."""
		self.viewMode = "tree" if self.viewRadioBox.GetSelection() == 1 else "list"
		_savePersistedViewMode("comment_editor_view_mode", self.viewMode)
		self._applyPresentationView(restoreSelection=True)

	def _onCommentTreeExpanded(self, event: Any) -> None:
		"""Tracks expanded comment threads in Tree View."""
		try:
			payload = self.treeCtrl.GetItemData(event.GetItem())
			if isinstance(payload, dict) and payload.get("kind") == "item":
				self._expandedCommentIndices.add(payload["index"])
		except Exception:
			pass

	def _onCommentTreeCollapsed(self, event: Any) -> None:
		"""Tracks collapsed comment threads in Tree View."""
		try:
			payload = self.treeCtrl.GetItemData(event.GetItem())
			if isinstance(payload, dict) and payload.get("kind") == "item":
				self._expandedCommentIndices.discard(payload["index"])
		except Exception:
			pass

	def _onCommentTreeSelected(self, event: Any) -> None:
		"""Loads the owning comment into textCtrl and repliesCtrl when selecting a comment or reply child."""
		if self._isRebuildingTree or self._isDestroyed:
			return
		try:
			tid = event.GetItem()
			if not _isValidTreeItem(tid, self._commentTreeRoot):
				return
			payload = self.treeCtrl.GetItemData(tid)
		except Exception:
			payload = None
		if not isinstance(payload, dict):
			return
		idx = payload.get("index", -1)
		if 0 <= idx < len(self.commentEntries):
			self.activeCommentIndex = idx
			entry = self.commentEntries[idx]
			if not entry.get("loaded"):
				_ensureCommentEntryLoaded(entry)
				self._updateCommentRow(idx)
				self._updateCommentTreeNode(idx)
			try:
				self.textCtrl.SetValue(entry.get("text", ""))
				self.repliesCtrl.SetValue(self._formatRepliesText())
			except Exception:
				pass

	def _onCommentTreeActivated(self, _unused_event: Any) -> None:
		"""Focuses editable Comment Text when activating a comment or reply node."""
		self.textCtrl.SetFocus()

	def _onCommentTreeKeyDown(self, event: wx.KeyEvent) -> None:
		"""Routes Enter inside the comment tree to focus Comment Text cleanly."""
		if event.GetKeyCode() == wx.WXK_RETURN:
			self.textCtrl.SetFocus()
			return
		event.Skip()

	def _onCommentPrefetchChunk(self, loadedIndices: list[int]) -> None:
		"""Applies hydrated comment metadata rows and in-place tree updates as ticks finish."""
		if self._isDestroyed or getattr(self, "IsBeingDeleted", lambda: False)():
			return
		for idx in loadedIndices:
			self._updateCommentRow(idx)
			if self.viewMode == "tree":
				self._updateCommentTreeNode(idx)

	def _formatRepliesText(self) -> str:
		"""
		Extracts and formats chronological replies for the active comment.

		:return: Formatted multi-line string of replies or a fallback message.
		"""
		if 0 <= self.activeCommentIndex < len(self.commentEntries):
			cachedEntry = self.commentEntries[self.activeCommentIndex]
			if cachedEntry.get("loaded"):
				cachedReplies = cachedEntry.get("replies", [])
				if cachedReplies:
					return "\n".join(f"[{r.get('author', '')}]: {r.get('text', '')}" for r in cachedReplies)
				# Translators: Displayed when a comment has no replies.
				return _("No replies in this thread.")

		if not self.commentsList or self.activeCommentIndex >= len(self.commentsList):
			# Translators: Displayed when a comment has no replies.
			return _("No replies in this thread.")

		cm = self.commentsList[self.activeCommentIndex]
		replies = _safeComGetAttr(cm, "Replies")
		repliesCount = _safeComGetAttr(replies, "Count") or 0
		if replies is None or repliesCount == 0:
			# Translators: Displayed when a comment has no replies.
			return _("No replies in this thread.")

		lines = []
		for r in range(1, repliesCount + 1):
			try:
				item = _getCollectionItem(replies, r)
				if item is not None:
					author = _safeComGetAttr(item, "Author") or ""
					rRange = _safeComGetAttr(item, "Range")
					rText = (_safeComGetAttr(rRange, "Text") or "").strip()
					lines.append(f"[{author}]: {rText}")
			except Exception:
				pass
		if lines:
			return "\n".join(lines)
		# Translators: Displayed when a comment has no replies.
		return _("No replies in this thread.")

	def onCommentSelected(self, event: wx.ListEvent) -> None:
		"""
		Updates the comment editor and reply thread viewer when another comment is selected.

		:param event: wxPython list selection event.
		"""
		idx = event.GetIndex()
		if 0 <= idx < len(self.commentEntries):
			self.activeCommentIndex = idx
			entry = self.commentEntries[idx]
			if not entry.get("loaded"):
				_ensureCommentEntryLoaded(entry)
				self._updateCommentRow(idx)
			try:
				self.textCtrl.SetValue(entry.get("text", ""))
				self.repliesCtrl.SetValue(self._formatRepliesText())
			except Exception:
				pass

	def _toggleFocusPane(self) -> None:
		"""Toggles keyboard focus directly between Comments (List/Tree) and Comment Text."""
		activeResults = self.treeCtrl if self.viewMode == "tree" else self.listCtrl
		focused = getFocusedWindowSafe(self.listCtrl, self.treeCtrl, self.textCtrl)
		if focused in (self.listCtrl, self.treeCtrl):
			self.textCtrl.SetFocus()
		else:
			activeResults.SetFocus()

	def onCharHook(self, event: wx.KeyEvent) -> None:
		"""
		Handles Escape to close, Ctrl+S to save, Alt+V to focus Presentation View,
		and Ctrl+Tab / F6 to switch between Comments and Comment Text.

		:param event: wxPython key event.
		"""
		if handleViewAndPaneNavigationHook(event, self.viewRadioBox, self._toggleFocusPane):
			return
		if event.GetKeyCode() == wx.WXK_ESCAPE:
			self.EndModal(wx.ID_CANCEL)
		elif event.GetKeyCode() == ord('S') and event.ControlDown() and not self.isReadOnly:
			self.onSave(None)
		else:
			event.Skip()

	def onSave(self, event: Any) -> None:
		"""
		Writes the edited comment text back to the Word COM Range and dismisses the dialog.

		:param event: wxPython button event or None when triggered via Ctrl+S.
		"""
		if self.isReadOnly or not self.commentsList:
			self.EndModal(wx.ID_CANCEL)
			return

		newText = self.textCtrl.GetValue().strip()
		try:
			activeCm = self.commentsList[self.activeCommentIndex]
			activeCm.Range.Text = newText
			# Translators: Announcement spoken when a comment is successfully saved.
			ui.message(_("Comment updated successfully."))
			self.EndModal(wx.ID_OK)
		except Exception as e:
			log.error(f"BOA CommentEditor: Failed to save comment text: {e}")
			# Translators: Spoken error message when saving a comment fails.
			ui.message(_("Failed to update comment: Document error."))
			self.EndModal(wx.ID_CANCEL)

	def Destroy(self) -> bool:
		"""
		Stops any active background prefetch task and releases COM references immediately,
		preventing WINWORD.EXE zombie processes from lingering in the background.

		:return: True if the dialog was destroyed successfully.
		"""
		self._isDestroyed = True
		if self._prefetchTask is not None:
			try:
				self._prefetchTask.cancel()
			except Exception:
				pass
			self._prefetchTask = None
		if getattr(self, "treeCtrl", None) is not None:
			try:
				self.treeCtrl.DeleteAllItems()
			except Exception:
				pass
		self._commentTreeIds.clear()
		self._expandedCommentIndices.clear()
		self.doc = None
		self.commentsList.clear()
		self.commentEntries.clear()
		return super(WordCommentEditorDialog, self).Destroy()
