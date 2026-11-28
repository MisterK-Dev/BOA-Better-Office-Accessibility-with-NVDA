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
import re
import time
import wx
import gui
import ui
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
MAX_COM_SCAN = 2000
_isEditorOpen = False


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


def getFootnoteAtCaret(obj: Any) -> tuple[Any, str, str] | None:
	"""
	Inspects the caret position specifically and exclusively for a Footnote.
	Guaranteed not to capture or confuse with Endnotes.

	:param obj: The Word document NVDAObject.
	:return: Tuple of (footnoteComObj, referenceMark, text) or None.
	"""
	if not _isCaretInMainStory(obj):
		return None
	try:
		# 1. Primary COM check via Word Selection (100% mutually exclusive with Endnotes)
		_unused_doc, selection, _unused_app = _getComWordObjects(obj)
		if selection is not None:
			try:
				fnCol = _safeComGetAttr(selection, "Footnotes")
				if fnCol and fnCol.Count > 0:
					fn = _getCollectionItem(fnCol, 1)
					if fn is not None:
						refObj = _safeComGetAttr(fn, "Reference")
						mark = refObj.Text.strip() if refObj and hasattr(refObj, "Text") else ""
						rangeObj = _safeComGetAttr(fn, "Range")
						text = rangeObj.Text.strip() if rangeObj and hasattr(rangeObj, "Text") else ""
						if text:
							return (fn, mark, text)
			except Exception:
				pass

		# 2. TextInfo range check (Legacy Word fallback)
		ti = obj.makeTextInfo(textInfos.POSITION_CARET)
		ti.expand(textInfos.UNIT_CHARACTER)

		if hasattr(ti, "_rangeObj") and ti._rangeObj is not None:
			rangeObj = ti._rangeObj
			fnCol = _safeComGetAttr(rangeObj, "Footnotes")
			if fnCol and fnCol.Count > 0:
				fn = _getCollectionItem(fnCol, 1)
				if fn is not None:
					refObj = _safeComGetAttr(fn, "Reference")
					mark = refObj.Text.strip() if refObj and hasattr(refObj, "Text") else ""
					fnRange = _safeComGetAttr(fn, "Range")
					text = fnRange.Text.strip() if fnRange and hasattr(fnRange, "Text") else ""
					if text:
						return (fn, mark, text)

		# 3. UIA reference fallback
		if getReferenceFromPosition is not None:
			try:
				ref = getReferenceFromPosition(ti)
				if ref and getattr(ref, "role", None) != controlTypes.Role.ENDNOTE:
					noteText = ""
					try:
						noteText = ref.UIATextPattern.DocumentRange.GetText(-1).strip()
					except Exception:
						pass
					if not noteText:
						noteText = ref.makeTextInfo(textInfos.POSITION_ALL).text.strip()
					if noteText:
						return (None, "", noteText)
			except Exception:
				pass
	except Exception:
		pass
	return None


def getEndnoteAtCaret(obj: Any) -> tuple[Any, str, str] | None:
	"""
	Inspects the caret position specifically and exclusively for an Endnote.
	Guaranteed not to capture or confuse with Footnotes.

	:param obj: The Word document NVDAObject.
	:return: Tuple of (endnoteComObj, referenceMark, text) or None.
	"""
	if not _isCaretInMainStory(obj):
		return None
	try:
		# 1. Primary COM check via Word Selection (100% mutually exclusive with Footnotes)
		_unused_doc, selection, _unused_app = _getComWordObjects(obj)
		if selection is not None:
			try:
				enCol = _safeComGetAttr(selection, "Endnotes")
				if enCol and enCol.Count > 0:
					en = _getCollectionItem(enCol, 1)
					if en is not None:
						refObj = _safeComGetAttr(en, "Reference")
						mark = refObj.Text.strip() if refObj and hasattr(refObj, "Text") else ""
						rangeObj = _safeComGetAttr(en, "Range")
						text = rangeObj.Text.strip() if rangeObj and hasattr(rangeObj, "Text") else ""
						if text:
							return (en, mark, text)
			except Exception:
				pass

		# 2. TextInfo range check (Legacy Word fallback)
		ti = obj.makeTextInfo(textInfos.POSITION_CARET)
		ti.expand(textInfos.UNIT_CHARACTER)

		if hasattr(ti, "_rangeObj") and ti._rangeObj is not None:
			rangeObj = ti._rangeObj
			enCol = _safeComGetAttr(rangeObj, "Endnotes")
			if enCol and enCol.Count > 0:
				en = _getCollectionItem(enCol, 1)
				if en is not None:
					refObj = _safeComGetAttr(en, "Reference")
					mark = refObj.Text.strip() if refObj and hasattr(refObj, "Text") else ""
					enRange = _safeComGetAttr(en, "Range")
					text = enRange.Text.strip() if enRange and hasattr(enRange, "Text") else ""
					if text:
						return (en, mark, text)

		# 3. UIA reference fallback
		if getReferenceFromPosition is not None:
			try:
				ref = getReferenceFromPosition(ti)
				if ref and getattr(ref, "role", None) == controlTypes.Role.ENDNOTE:
					noteText = ""
					try:
						noteText = ref.UIATextPattern.DocumentRange.GetText(-1).strip()
					except Exception:
						pass
					if not noteText:
						noteText = ref.makeTextInfo(textInfos.POSITION_ALL).text.strip()
					if noteText:
						return (None, "", noteText)
			except Exception:
				pass
	except Exception:
		pass
	return None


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

		bestStrict: tuple[tuple[int, int], Any] | None = None
		bestEdge: tuple[tuple[int, int], Any] | None = None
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

				# Prefer tightest enclosing Scope span (cEnd - cStart) and matching UIA author
				cmAuthor = (_safeComGetAttr(cm, "Author") or "").strip().lower()
				authorMismatch = 0 if (not normAuthor or cmAuthor == normAuthor) else 1
				rank = (authorMismatch, cEnd - cStart)

				if cStart <= selStart and selEnd < cEnd:
					if bestStrict is None or rank < bestStrict[0]:
						bestStrict = (rank, cm)
				elif cStart <= selStart <= cEnd:
					if bestEdge is None or rank < bestEdge[0]:
						bestEdge = (rank, cm)
			except Exception:
				continue

		if bestStrict is not None:
			return bestStrict[1]
		if bestEdge is not None:
			return bestEdge[1]
	except Exception:
		pass
	return None


def _findComCommentForRun(obj: Any, spanText: str = "", authorHint: str = "") -> Any:
	"""
	Finds the COM Comment object corresponding to a TextInfo run during Say All or line reading.
	Because Word's live Selection remains at the start of the line while NVDA scans runs,
	matches doc.Comments against the UIA commented span text, author, and caret proximity.

	:param obj: The Word document NVDAObject.
	:param spanText: Document text inside the commented run from UIA.
	:param authorHint: Optional author string from UIA.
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
				if selStory is not None and scopeStory is not None and scopeStory != selStory:
					continue

				cStart = _safeComGetAttr(scope, "Start") or 0
				cEnd = _safeComGetAttr(scope, "End") or 0
				scopeText = (_safeComGetAttr(scope, "Text") or "").replace("\xa0", " ").strip().lower()
				cmAuthor = (_safeComGetAttr(cm, "Author") or "").strip().lower()

				score = 0
				if cStart <= selStart <= cEnd:
					score += 1000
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

				# Require at least caret containment, span text overlap, or unique/author match
				if not (cStart <= selStart <= cEnd or spanMatched or (authorMatched and not cleanSpan) or total == 1):
					continue

				rank = (-score, abs(cStart - selStart))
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
		# 1. Native UIA Comment Check (Modern Word 365)
		if getCommentInfoFromPosition is not None:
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
					if getCommentInfoFromPosition is not None:
						try:
							commentInfo = getCommentInfoFromPosition(self)
							if commentInfo and commentInfo.get("comment"):
								author = commentInfo.get("author", "").strip()
								text = commentInfo.get("comment", "").strip().replace("\xa0", " ")
						except Exception:
							pass

					# Fallback or enrichment via COM (matches doc.Comments Scope even when selection sits at line start)
					cm = _findComCommentForRun(self.obj, spanText=spanText, authorHint=author)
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

				# 2. In-stream Footnote & Endnote reading (Modern Word 365 UIA)
				sayallFn = boa_config.get_feature_state("word", "sayall_read_footnotes")
				sayallEn = boa_config.get_feature_state("word", "sayall_read_endnotes")
				if (sayallFn or sayallEn) and attrs and ("footnote" in attrs or "endnote" in attrs) and getReferenceFromPosition is not None:
					try:
						ref = getReferenceFromPosition(self)
						if ref:
							isEndnote = (getattr(ref, "role", None) == controlTypes.Role.ENDNOTE or "endnote" in attrs)
							noteText = ""
							try:
								noteText = ref.UIATextPattern.DocumentRange.GetText(-1).strip()
							except Exception:
								pass
							if not noteText:
								noteText = ref.makeTextInfo(textInfos.POSITION_ALL).text.strip()
							if noteText:
								# De-duplicate: Ensure note is spoken only ONCE per reference mark
								lastNote = getattr(self.obj, "_lastSpokenInStreamNote", None)
								if lastNote == noteText:
									return seq
								self.obj._lastSpokenInStreamNote = noteText

								# Strip leading marker digits/spaces from noteText (e.g. "1 First foot note...")
								cleanText = re.sub(r"^\d+[\s\xa0\t]+", "", noteText)
								if not cleanText:
									cleanText = noteText

								# Seamless Inline Flow (Option A): if NVDA just spoke the native link
								# ("Footnote reference 1"), attach the note text directly without repeating "Footnote: 1".
								refLink = getattr(self.obj, "_lastSpokenRefLinkName", "")
								self.obj._lastSpokenRefLinkName = None

								if refLink and (("footnote" in refLink.lower() and not isEndnote) or ("endnote" in refLink.lower() and isEndnote)):
									msg = cleanText
								elif isEndnote and sayallEn:
									# Translators: Spoken in-stream during Say All for an endnote.
									msg = _("Endnote: {text}").format(text=noteText)
								elif not isEndnote and sayallFn:
									# Translators: Spoken in-stream during Say All for a footnote.
									msg = _("Footnote: {text}").format(text=noteText)
								else:
									msg = ""

								if msg:
									seq.extend(formatBeepSpeechSequence([msg], useBeeps=useBeeps))
					except Exception:
						pass
			except Exception as e:
				log.debugWarning(f"BOA In-Stream Format Speech error: {e}")
			return seq

		def getControlFieldSpeech(self, field: Any, *args: Any, **kwargs: Any) -> list[Any]:
			"""
			Intercepts control-field speech to track native footnote/endnote reference links
			for seamless inline flow and handle legacy COM Word in-stream fallback.

			:param field: ControlField attributes dictionary.
			:return: Modified NVDA speech sequence.
			"""
			seq = super(BOAWordTextInfo, self).getControlFieldSpeech(field, *args, **kwargs)
			try:
				if not _isCaretInMainStory(self.obj):
					return seq

				if self._isBulkSpeechContext(kwargs) and self.obj is not None:
					self.obj._lastBulkReadTime = time.monotonic()

				# Track native reference link announcement for seamless inline flow in getFormatFieldSpeech
				if field:
					linkName = field.get("name") or ""
					if linkName and ("footnote reference" in linkName.lower() or "endnote reference" in linkName.lower()):
						self.obj._lastSpokenRefLinkName = linkName
				sayallMode = boa_config.get_feature_state("word", "sayall_reading_mode")
				sayallFn = boa_config.get_feature_state("word", "sayall_read_footnotes")
				sayallEn = boa_config.get_feature_state("word", "sayall_read_endnotes")
				if sayallMode in ("speech", "earcons") and field:
					role = field.get("role")
					extendedRole = field.get("extendedRole")
					useBeeps = (sayallMode == "earcons")

					# 1. Footnote (Legacy COM Word Fallback)
					if sayallFn and (role == controlTypes.Role.FOOTNOTE or extendedRole == controlTypes.Role.FOOTNOTE):
						noteText = ""
						mark = field.get("value") or field.get("name") or ""
						if hasattr(self, "_rangeObj") and self._rangeObj is not None:
							try:
								fnCol = _safeComGetAttr(self._rangeObj, "Footnotes")
								if fnCol and fnCol.Count > 0:
									fn = _getCollectionItem(fnCol, 1)
									if fn is not None:
										refObj = _safeComGetAttr(fn, "Reference")
										if refObj and hasattr(refObj, "Text"):
											fnMark = refObj.Text.strip()
											if fnMark:
												mark = fnMark
										rangeObj = _safeComGetAttr(fn, "Range")
										if rangeObj and hasattr(rangeObj, "Text"):
											noteText = rangeObj.Text.strip()
							except Exception:
								pass
						if not noteText:
							fnData = getFootnoteAtCaret(self.obj)
							if fnData is not None:
								_unused_fn, fnMark, noteText = fnData
								if fnMark:
									mark = fnMark
						if noteText:
							if mark:
								# Translators: Spoken in-stream during Say All when encountering a footnote with a mark.
								msg = _("Footnote {mark}: {text}").format(mark=mark, text=noteText)
							else:
								# Translators: Spoken in-stream during Say All when encountering a footnote without a mark.
								msg = _("Footnote: {text}").format(text=noteText)
							return formatBeepSpeechSequence([msg], useBeeps=useBeeps)

					# 2. Endnote (Legacy COM Word Fallback)
					if sayallEn and (role == controlTypes.Role.ENDNOTE or extendedRole == controlTypes.Role.ENDNOTE):
						noteText = ""
						mark = field.get("value") or field.get("name") or ""
						if hasattr(self, "_rangeObj") and self._rangeObj is not None:
							try:
								enCol = _safeComGetAttr(self._rangeObj, "Endnotes")
								if enCol and enCol.Count > 0:
									en = _getCollectionItem(enCol, 1)
									if en is not None:
										refObj = _safeComGetAttr(en, "Reference")
										if refObj and hasattr(refObj, "Text"):
											enMark = refObj.Text.strip()
											if enMark:
												mark = enMark
										rangeObj = _safeComGetAttr(en, "Range")
										if rangeObj and hasattr(rangeObj, "Text"):
											noteText = rangeObj.Text.strip()
							except Exception:
								pass
						if not noteText:
							enData = getEndnoteAtCaret(self.obj)
							if enData is not None:
								_unused_en, enMark, noteText = enData
								if enMark:
									mark = enMark
						if noteText:
							if mark:
								# Translators: Spoken in-stream during Say All when encountering an endnote with a mark.
								msg = _("Endnote {mark}: {text}").format(mark=mark, text=noteText)
							else:
								# Translators: Spoken in-stream during Say All when encountering an endnote without a mark.
								msg = _("Endnote: {text}").format(text=noteText)
							return formatBeepSpeechSequence([msg], useBeeps=useBeeps)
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
		itemsToSpeak = []

		try:
			# 1. Footnote Check at caret
			if fnMode != "native":
				fnData = getFootnoteAtCaret(self)
				if fnData is not None:
					_unused_fn, mark, noteText = fnData
					if noteText:
						fnID = (mark, noteText[:40])
						if fnID != getattr(self, "_lastSpokenFootnoteID", None):
							self._lastSpokenFootnoteID = fnID
							if mark:
								# Translators: Spoken inline when landing directly on a footnote marker.
								msg = _("Footnote {mark}: {text}").format(mark=mark, text=noteText)
							else:
								# Translators: Spoken inline when landing directly on a footnote without a mark.
								msg = _("Footnote: {text}").format(text=noteText)
							itemsToSpeak.append((msg, fnMode == "inline_beeps"))
				else:
					self._lastSpokenFootnoteID = None

			# 2. Endnote Check at caret
			if enMode != "native":
				enData = getEndnoteAtCaret(self)
				if enData is not None:
					_unused_en, mark, noteText = enData
					if noteText:
						enID = (mark, noteText[:40])
						if enID != getattr(self, "_lastSpokenEndnoteID", None):
							self._lastSpokenEndnoteID = enID
							if mark:
								# Translators: Spoken inline when landing directly on an endnote marker.
								msg = _("Endnote {mark}: {text}").format(mark=mark, text=noteText)
							else:
								# Translators: Spoken inline when landing directly on an endnote without a mark.
								msg = _("Endnote: {text}").format(text=noteText)
							itemsToSpeak.append((msg, enMode == "inline_beeps"))
				else:
					self._lastSpokenEndnoteID = None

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
							itemsToSpeak.append((msg, cmMode == "inline_beeps"))
				else:
					self._lastSpokenCommentID = None

			# Dispatch spoken announcements in strict priority sequence: Footnote -> Endnote -> Comment
			if itemsToSpeak:
				def _speakBatch() -> None:
					for msg, useBeeps in itemsToSpeak:
						speakNoteWithEarcons(msg, useBeeps)
				callLater(120, _speakBatch)
				return
		except Exception as e:
			log.debugWarning(f"BOA Inline Caret Read error: {e}")


def handleFootnoteInspection(obj: Any, isDoubleTap: bool = False) -> None:
	"""
	Routes footnote on-demand inspection: single-tap announces in place; double-tap opens the editor dialog.

	:param obj: The Word document NVDAObject.
	:param isDoubleTap: True to open the modal editor dialog instead of speaking at cursor.
	"""
	if isDoubleTap:
		doc, _unused_sel, _unused_app = _getComWordObjects(obj)
		fnCol = _safeComGetAttr(doc, "Footnotes")
		if fnCol is not None and _safeComGetAttr(fnCol, "Count") == 0:
			# Translators: Spoken on-demand when attempting to open editor but no footnotes exist in document.
			speech.speakMessage(_("No footnotes in document."))
			return
		wx.CallAfter(_openNoteEditor, gui.mainFrame, obj, "footnote")
	else:
		fnData = getFootnoteAtCaret(obj)
		if fnData is not None:
			_unused_fn, mark, noteText = fnData
			if mark:
				# Translators: Spoken on-demand when a footnote with a mark is inspected.
				msg = _("Footnote {mark}: {text}").format(mark=mark, text=noteText)
			else:
				# Translators: Spoken on-demand when a footnote without a mark is inspected.
				msg = _("Footnote: {text}").format(text=noteText)
			speakNoteWithEarcons(msg, useBeeps=True)
		else:
			# Translators: Spoken on-demand when no footnote exists at the cursor.
			speech.speakMessage(_("No footnote at cursor."))


def handleEndnoteInspection(obj: Any, isDoubleTap: bool = False) -> None:
	"""
	Routes endnote on-demand inspection: single-tap announces in place; double-tap opens the editor dialog.

	:param obj: The Word document NVDAObject.
	:param isDoubleTap: True to open the modal editor dialog instead of speaking at cursor.
	"""
	if isDoubleTap:
		doc, _unused_sel, _unused_app = _getComWordObjects(obj)
		enCol = _safeComGetAttr(doc, "Endnotes")
		if enCol is not None and _safeComGetAttr(enCol, "Count") == 0:
			# Translators: Spoken on-demand when attempting to open editor but no endnotes exist in document.
			speech.speakMessage(_("No endnotes in document."))
			return
		wx.CallAfter(_openNoteEditor, gui.mainFrame, obj, "endnote")
	else:
		enData = getEndnoteAtCaret(obj)
		if enData is not None:
			_unused_en, mark, noteText = enData
			if mark:
				# Translators: Spoken on-demand when an endnote with a mark is inspected.
				msg = _("Endnote {mark}: {text}").format(mark=mark, text=noteText)
			else:
				# Translators: Spoken on-demand when an endnote without a mark is inspected.
				msg = _("Endnote: {text}").format(text=noteText)
			speakNoteWithEarcons(msg, useBeeps=True)
		else:
			# Translators: Spoken on-demand when no endnote exists at the cursor.
			speech.speakMessage(_("No endnote at cursor."))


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


def _showModalEditor(dlgFactory: Callable[[], wx.Dialog], errorTag: str) -> None:
	"""
	Safely opens a modal BOA Word editor dialog with NVDA prePopup/postPopup focus management
	and a reentrancy guard so multiple modal editors cannot stack behind Word.

	:param dlgFactory: Callable creating and returning the wx.Dialog instance to show.
	:param errorTag: Short component label used when logging errors.
	"""
	global _isEditorOpen
	if _isEditorOpen:
		return
	_isEditorOpen = True
	dlg = None
	try:
		gui.mainFrame.prePopup()
		dlg = dlgFactory()
		dlg.Raise()
		dlg.ShowModal()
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


def _openNoteEditor(parent: wx.Window, obj: Any, noteType: str) -> None:
	"""
	Helper scheduled on the main GUI thread to display the Note Editor dialog.

	:param parent: Parent wx window (typically gui.mainFrame).
	:param obj: The Word document NVDAObject.
	:param noteType: Note type identifier ("footnote" or "endnote").
	"""
	_showModalEditor(lambda: WordNoteEditorDialog(parent, obj, noteType), "NoteEditor")


def _openCommentEditor(parent: wx.Window, obj: Any) -> None:
	"""
	Helper scheduled on the main GUI thread to display the Comment Editor dialog.

	:param parent: Parent wx window (typically gui.mainFrame).
	:param obj: The Word document NVDAObject.
	"""
	_showModalEditor(lambda: WordCommentEditorDialog(parent, obj), "CommentEditor")


class WordNoteEditorDialog(wx.Dialog):
	"""
	Dialog for viewing, navigating, and safely editing Word Footnotes or Endnotes.
	"""

	def __init__(self, parent: wx.Window, wordObj: Any, noteType: str = "footnote") -> None:
		"""
		Initializes the Note Editor dialog and loads notes sorted around the current caret position.

		:param parent: Parent wx window.
		:param wordObj: The Word document NVDAObject.
		:param noteType: Type of notes to display ("footnote" or "endnote").
		"""
		self.wordObj = wordObj
		self.noteType = noteType
		self.doc: Any = None
		self.notesList: list[Any] = []
		self.activeNoteIndex: int = 0
		self.isReadOnly: bool = False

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
			size=(620, 480),
		)

		self._loadDocumentAndNotes()
		self._initUI()
		self.CentreOnParent()

	def _loadDocumentAndNotes(self) -> None:
		"""
		Scans the active document for all notes of the requested type.
		Uses direct COM indexing and selects the note closest to the user's cursor.
		"""
		try:
			doc, sel, _unused_app = _getComWordObjects(self.wordObj)
			if doc is not None:
				self.doc = doc

				protType = _safeComGetAttr(self.doc, "ProtectionType")
				if protType is not None and protType != WD_NO_PROTECTION:
					self.isReadOnly = True

				collection = _safeComGetAttr(self.doc, "Footnotes" if self.noteType == "footnote" else "Endnotes")
				totalNotes = _safeComGetAttr(collection, "Count") or 0

				# Auto-focus the note nearest to the current caret offset for immediate editing
				caretStart = _safeComGetAttr(sel, "Start") or 0
				closestIdx = 0
				closestDist = float("inf")

				for i in range(1, totalNotes + 1):
					try:
						noteItem = _getCollectionItem(collection, i)
						if noteItem is not None:
							refObj = _safeComGetAttr(noteItem, "Reference")
							noteStart = _safeComGetAttr(refObj, "Start") or 0
							dist = abs(noteStart - caretStart)
							if dist < closestDist:
								closestDist = dist
								closestIdx = len(self.notesList)
							self.notesList.append(noteItem)
					except Exception:
						pass

				self.activeNoteIndex = closestIdx if self.notesList else 0
		except Exception as e:
			log.error(f"BOA NoteEditor: Failed to scan notes: {e}")

	def _initUI(self) -> None:
		"""Builds the dialog layout, note overview list, edit box, and action buttons."""
		panel = wx.Panel(self)
		mainSizer = wx.BoxSizer(wx.VERTICAL)

		# 1. Notes Overview List
		# Translators: Label for the list of notes in the document.
		listLabel = wx.StaticText(panel, label=_("&Available Notes (Shift+Tab from text to browse):"))
		mainSizer.Add(listLabel, 0, wx.ALL, 8)

		self.listCtrl = wx.ListCtrl(panel, style=wx.LC_REPORT | wx.LC_SINGLE_SEL, size=(-1, 140))
		# Translators: Column header for the note identifier or mark.
		self.listCtrl.InsertColumn(0, _("Mark / Index"), width=120)
		# Translators: Column header for the preview text of a note.
		self.listCtrl.InsertColumn(1, _("Preview"), width=440)

		for i, note in enumerate(self.notesList):
			refObj = _safeComGetAttr(note, "Reference")
			rangeObj = _safeComGetAttr(note, "Range")
			mark = (_safeComGetAttr(refObj, "Text") or "").strip() or str(i + 1)
			preview = (_safeComGetAttr(rangeObj, "Text") or "").strip()[:80].replace("\r", " ").replace("\n", " ")
			idx = self.listCtrl.InsertItem(i, mark)
			self.listCtrl.SetItem(idx, 1, preview)

		if self.notesList:
			self.listCtrl.Select(self.activeNoteIndex)
			self.listCtrl.Focus(self.activeNoteIndex)

		self.listCtrl.Bind(wx.EVT_LIST_ITEM_SELECTED, self.onNoteSelected)
		mainSizer.Add(self.listCtrl, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)

		# 2. Editable Text Field
		# Translators: Label for the multi-line note content edit box.
		editLabel = wx.StaticText(panel, label=_("&Note Text:"))
		mainSizer.Add(editLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		initialText = ""
		if self.notesList:
			try:
				initialText = self.notesList[self.activeNoteIndex].Range.Text.strip()
			except Exception:
				pass

		self.textCtrl = wx.TextCtrl(panel, value=initialText, style=wx.TE_MULTILINE, size=(-1, 150))
		if self.isReadOnly:
			self.textCtrl.SetEditable(False)
		mainSizer.Add(self.textCtrl, 1, wx.EXPAND | wx.ALL, 8)

		# 3. Read-Only Warning if Applicable
		if self.isReadOnly:
			# Translators: Warning message shown in the note editor when the document is read-only.
			warnLabel = wx.StaticText(panel, label=_("Notice: Document is read-only or protected. Text editing is disabled."))
			warnLabel.SetForegroundColour(wx.Colour(180, 0, 0))
			mainSizer.Add(warnLabel, 0, wx.LEFT | wx.RIGHT | wx.BOTTOM, 8)

		# 4. Dialog Buttons
		btnSizer = wx.BoxSizer(wx.HORIZONTAL)
		btnSizer.AddStretchSpacer()

		# Translators: Label for the Save button in the note editor.
		self.saveBtn = wx.Button(panel, wx.ID_OK, label=_("&Save Note"))
		if self.isReadOnly or not self.notesList:
			self.saveBtn.Disable()
		btnSizer.Add(self.saveBtn, 0, wx.RIGHT, 8)

		# Translators: Label for the Cancel button in the note editor.
		self.cancelBtn = wx.Button(panel, wx.ID_CANCEL, label=_("&Cancel"))
		btnSizer.Add(self.cancelBtn, 0)

		mainSizer.Add(btnSizer, 0, wx.EXPAND | wx.ALL, 8)

		panel.SetSizer(mainSizer)

		self.saveBtn.Bind(wx.EVT_BUTTON, self.onSave)
		self.Bind(wx.EVT_CHAR_HOOK, self.onCharHook)

		self.textCtrl.SetFocus()

	def onNoteSelected(self, event: wx.ListEvent) -> None:
		"""
		Updates the text editor field when the user selects a different note in the list.

		:param event: wxPython list selection event.
		"""
		idx = event.GetIndex()
		if 0 <= idx < len(self.notesList):
			self.activeNoteIndex = idx
			try:
				txt = self.notesList[idx].Range.Text.strip()
				self.textCtrl.SetValue(txt)
			except Exception:
				pass

	def onCharHook(self, event: wx.KeyEvent) -> None:
		"""
		Handles Escape to close and Ctrl+S to save the active note.

		:param event: wxPython key event.
		"""
		if event.GetKeyCode() == wx.WXK_ESCAPE:
			self.EndModal(wx.ID_CANCEL)
		elif event.GetKeyCode() == ord('S') and event.ControlDown() and not self.isReadOnly:
			self.onSave(None)
		else:
			event.Skip()

	def onSave(self, event: Any) -> None:
		"""
		Writes the edited note text back to the Word COM Range and dismisses the dialog.

		:param event: wxPython button event or None when triggered via Ctrl+S.
		"""
		if self.isReadOnly or not self.notesList:
			self.EndModal(wx.ID_CANCEL)
			return

		newText = self.textCtrl.GetValue().strip()
		try:
			activeNote = self.notesList[self.activeNoteIndex]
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
		Guarantees immediate cleanup of COM references upon dialog dismissal,
		preventing WINWORD.EXE zombie processes from lingering in the background.

		:return: True if the dialog was destroyed successfully.
		"""
		self.doc = None
		self.notesList.clear()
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
		self.activeCommentIndex: int = 0
		self.isReadOnly: bool = False

		# Translators: Title of the Comment Editor dialog.
		dlgTitle = _("Comment Editor & Thread Viewer")
		super(WordCommentEditorDialog, self).__init__(
			parent,
			title=dlgTitle,
			style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER,
			size=(640, 520),
		)

		self._loadDocumentAndComments()
		self._initUI()
		self.CentreOnParent()

	def _loadDocumentAndComments(self) -> None:
		"""
		Scans the active document for all comments.
		Uses direct COM indexing and selects the comment closest to the user's cursor.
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

				for i in range(1, totalComments + 1):
					try:
						cmItem = _getCollectionItem(collection, i)
						if cmItem is not None:
							scopeObj = _safeComGetAttr(cmItem, "Scope")
							cmStart = _safeComGetAttr(scopeObj, "Start") or 0
							dist = abs(cmStart - caretStart)
							if dist < closestDist:
								closestDist = dist
								closestIdx = len(self.commentsList)
							self.commentsList.append(cmItem)
					except Exception:
						pass

				self.activeCommentIndex = closestIdx if self.commentsList else 0
		except Exception as e:
			log.error(f"BOA CommentEditor: Failed to scan comments: {e}")

	def _initUI(self) -> None:
		"""Builds the dialog layout, comment list, text editor, replies viewer, and buttons."""
		panel = wx.Panel(self)
		mainSizer = wx.BoxSizer(wx.VERTICAL)

		# 1. Comments List
		# Translators: Label for the list of comments in the document.
		listLabel = wx.StaticText(panel, label=_("&Comments List (Shift+Tab from text to browse):"))
		mainSizer.Add(listLabel, 0, wx.ALL, 8)

		self.listCtrl = wx.ListCtrl(panel, style=wx.LC_REPORT | wx.LC_SINGLE_SEL, size=(-1, 130))
		# Translators: Column header for the comment author.
		self.listCtrl.InsertColumn(0, _("Author"), width=120)
		# Translators: Column header for the status of a comment (Active or Resolved).
		self.listCtrl.InsertColumn(1, _("Status"), width=90)
		# Translators: Column header for the comment content preview.
		self.listCtrl.InsertColumn(2, _("Comment Preview"), width=390)

		for i, cm in enumerate(self.commentsList):
			author = _safeComGetAttr(cm, "Author") or ""
			isDone = _safeComGetAttr(cm, "Done") or False
			# Translators: Status indicator for a resolved comment.
			statusStr = _("Resolved") if isDone else _("Active")
			cmRange = _safeComGetAttr(cm, "Range")
			preview = (_safeComGetAttr(cmRange, "Text") or "").strip()[:80].replace("\r", " ").replace("\n", " ")
			idx = self.listCtrl.InsertItem(i, author)
			self.listCtrl.SetItem(idx, 1, statusStr)
			self.listCtrl.SetItem(idx, 2, preview)

		if self.commentsList:
			self.listCtrl.Select(self.activeCommentIndex)
			self.listCtrl.Focus(self.activeCommentIndex)

		self.listCtrl.Bind(wx.EVT_LIST_ITEM_SELECTED, self.onCommentSelected)
		mainSizer.Add(self.listCtrl, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)

		# 2. Editable Comment Text
		# Translators: Label for the editable comment text box.
		editLabel = wx.StaticText(panel, label=_("&Comment Text:"))
		mainSizer.Add(editLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		initialText = ""
		if self.commentsList:
			try:
				initialText = self.commentsList[self.activeCommentIndex].Range.Text.strip()
			except Exception:
				pass

		self.textCtrl = wx.TextCtrl(panel, value=initialText, style=wx.TE_MULTILINE, size=(-1, 110))
		if self.isReadOnly:
			self.textCtrl.SetEditable(False)
		mainSizer.Add(self.textCtrl, 1, wx.EXPAND | wx.ALL, 8)

		# 3. Replies Thread Display
		# Translators: Label for the replies thread box.
		threadLabel = wx.StaticText(panel, label=_("&Thread Replies (Read-Only):"))
		mainSizer.Add(threadLabel, 0, wx.TOP | wx.LEFT | wx.RIGHT, 8)

		self.repliesCtrl = wx.TextCtrl(panel, value=self._formatRepliesText(), style=wx.TE_MULTILINE | wx.TE_READONLY, size=(-1, 90))
		mainSizer.Add(self.repliesCtrl, 0, wx.EXPAND | wx.ALL, 8)

		# 4. Buttons
		btnSizer = wx.BoxSizer(wx.HORIZONTAL)
		btnSizer.AddStretchSpacer()

		# Translators: Label for the Save Comment button.
		self.saveBtn = wx.Button(panel, wx.ID_OK, label=_("&Save Comment"))
		if self.isReadOnly or not self.commentsList:
			self.saveBtn.Disable()
		btnSizer.Add(self.saveBtn, 0, wx.RIGHT, 8)

		# Translators: Label for the Close button in the comment editor.
		self.cancelBtn = wx.Button(panel, wx.ID_CANCEL, label=_("&Close"))
		btnSizer.Add(self.cancelBtn, 0)

		mainSizer.Add(btnSizer, 0, wx.EXPAND | wx.ALL, 8)

		panel.SetSizer(mainSizer)

		self.saveBtn.Bind(wx.EVT_BUTTON, self.onSave)
		self.Bind(wx.EVT_CHAR_HOOK, self.onCharHook)

		self.textCtrl.SetFocus()

	def _formatRepliesText(self) -> str:
		"""
		Extracts and formats chronological replies for the active comment.

		:return: Formatted multi-line string of replies or a fallback message.
		"""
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
		if 0 <= idx < len(self.commentsList):
			self.activeCommentIndex = idx
			try:
				txt = self.commentsList[idx].Range.Text.strip()
				self.textCtrl.SetValue(txt)
				self.repliesCtrl.SetValue(self._formatRepliesText())
			except Exception:
				pass

	def onCharHook(self, event: wx.KeyEvent) -> None:
		"""
		Handles Escape to close and Ctrl+S to save the active comment.

		:param event: wxPython key event.
		"""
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
		Guarantees immediate cleanup of COM references upon dialog dismissal,
		preventing WINWORD.EXE zombie processes from lingering in the background.

		:return: True if the dialog was destroyed successfully.
		"""
		self.doc = None
		self.commentsList.clear()
		return super(WordCommentEditorDialog, self).Destroy()
