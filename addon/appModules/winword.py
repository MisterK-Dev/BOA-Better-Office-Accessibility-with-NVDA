# -*- coding: UTF-8 -*-
# Copyright (C) 2026 KIRAN G T {MisterK} and Antigravity 2
# This file is covered by the GNU General Public License (GPL), version 2.

import api
import controlTypes
import addonHandler

addonHandler.initTranslation()

from nvdaBuiltin.appModules.winword import AppModule as CoreWinwordAppModule  # noqa: E402
from appModules.boa_enhancements.word_enhancements import manager as word_manager  # noqa: E402
from appModules.boa_enhancements.safe_rich_edit import SafeRichEdit  # noqa: E402

class AppModule(CoreWinwordAppModule):
	"""
	BOA's Word AppModule.
	This subclasses NVDA's built-in Word appModule.
	"""
	# Translators: The category name for NVDA gestures belonging to this add-on.
	scriptCategory = _("BOA (Better Office Accessibility)")

	def __init__(self, *args, **kwargs):
		super(AppModule, self).__init__(*args, **kwargs)

	def chooseNVDAObjectOverlayClasses(self, obj, clsList):
		super(AppModule, self).chooseNVDAObjectOverlayClasses(obj, clsList)
		
		from appModules.boa_enhancements import boa_config
		from appModules.boa_enhancements.word_enhancements.list_navigator import BOAWordDocumentOverlay
		from appModules.boa_enhancements.word_enhancements.notes_and_comments import BOAWordNotesCommentsOverlay
		className = getattr(obj, "windowClassName", "")
		
		if className in ("RichEdit20W", "RichEdit50W") and boa_config.get_feature_state("word", "safe_rich_edit"):
			clsList.insert(0, SafeRichEdit)
			
		if className in ("_WwG", "OpusApp") or getattr(obj, "role", None) == controlTypes.Role.DOCUMENT:
			clsList.insert(0, BOAWordDocumentOverlay)
			clsList.insert(0, BOAWordNotesCommentsOverlay)

	def _clear_command_bindings(self):
		if getattr(self, "_armedPrefixTimer", None):
			try:
				self._armedPrefixTimer.stop()
			except Exception:
				pass
			self._armedPrefixTimer = None
		self._armedPrefixKey = None
		try:
			self.removeGestureBinding("kb:escape")
			self.removeGestureBinding("kb:backspace")
			self.removeGestureBinding("kb:\\")
			for char in "abcdefghijklmnopqrstuvwxyz0123456789":
				self.removeGestureBinding(f"kb:{char}")
			for char in "abcdefghijklmnopqrstuvwxyz":
				self.removeGestureBinding(f"kb:shift+{char}")
			for i in range(1, 10):
				self.removeGestureBinding(f"kb:shift+{i}")
		except Exception:
			pass

	def _disarm_prefix(self):
		self._clear_command_bindings()

	def _arm_single_key(self, key):
		try:
			self.removeGestureBinding("kb:backspace")
			self.removeGestureBinding("kb:\\")
			for char in "abcdefghijklmnopqrstuvwxyz0123456789":
				if f"kb:{char}" != f"kb:{key}":
					self.removeGestureBinding(f"kb:{char}")
			for char in "abcdefghijklmnopqrstuvwxyz":
				if f"kb:shift+{char}" != f"kb:{key}":
					self.removeGestureBinding(f"kb:shift+{char}")
			for i in range(1, 10):
				self.removeGestureBinding(f"kb:shift+{i}")
		except Exception:
			pass

	def script_triggerCommandPrefix(self, gesture):
		import tones
		tones.beep(800, 50)
		
		self.bindGesture("kb:escape", "cancelCommandPrefix")
		self.bindGesture("kb:backspace", "handleCommandKey")
		self.bindGesture("kb:\\", "handleCommandKey")
		for char in "abcdefghijklmnopqrstuvwxyz0123456789":
			self.bindGesture(f"kb:{char}", "handleCommandKey")
		for char in "abcdefghijklmnopqrstuvwxyz":
			self.bindGesture(f"kb:shift+{char}", "handleCommandKey")
		for i in range(1, 10):
			self.bindGesture(f"kb:shift+{i}", "handleCommandKey")
	
	# Translators: Describes the script that triggers the BOA command prefix for Word.
	script_triggerCommandPrefix.__doc__ = _("Triggers the BOA command prefix. Press this, followed by a specific command key.")

	def script_cancelCommandPrefix(self, gesture):
		import tones
		tones.beep(300, 50)
		self._clear_command_bindings()
		
	def script_handleCommandKey(self, gesture):
		import tones
		try:
			kb_id = list(gesture.identifiers)[-1]
			key = kb_id.split(":", 1)[1].lower() if ":" in kb_id else gesture.displayName.lower()
		except Exception:
			key = gesture.displayName.lower()
			
		obj = api.getFocusObject()

		# Check if this key was already armed for a double-tap
		armedKey = getattr(self, "_armedPrefixKey", None)
		if armedKey == key:
			self._clear_command_bindings()
			handled = word_manager.handle_prefix_command(key, obj, isDoubleTap=True)
			if not handled:
				tones.beep(150, 50)
			return

		# First tap of an inspection key (n, shift+n, c) - arm for 500ms
		if key in ("n", "shift+n", "c"):
			handled = word_manager.handle_prefix_command(key, obj, isDoubleTap=False)
			if handled:
				from core import callLater
				self._armedPrefixKey = key
				self._arm_single_key(key)
				if getattr(self, "_armedPrefixTimer", None):
					try:
						self._armedPrefixTimer.stop()
					except Exception:
						pass
				self._armedPrefixTimer = callLater(500, self._disarm_prefix)
				return

		# Standard single-tap command
		self._clear_command_bindings()
		handled = word_manager.handle_prefix_command(key, obj, isDoubleTap=False)
		if not handled:
			tones.beep(150, 50)

	def script_analyzeDocument(self, gesture):
		from appModules.boa_enhancements import boa_config
		if boa_config.get_feature_state("word", "document_analyzer"):
			obj = api.getFocusObject()
			from appModules.boa_enhancements.word_enhancements.document_analyzer import WordDocumentAnalyzer
			WordDocumentAnalyzer.analyze(obj)
		
	# Translators: Description for the Input Gestures dialog.
	script_analyzeDocument.__doc__ = _("Analyzes the current Word document and displays a comprehensive layout and health report.")

	def script_formatAuditor(self, gesture):
		from appModules.boa_enhancements import boa_config
		if boa_config.get_feature_state("word", "format_auditor"):
			obj = api.getFocusObject()
			from appModules.boa_enhancements.word_enhancements.format_auditor import WordFormatAuditor
			WordFormatAuditor.audit(obj)
			
	# Translators: Description for the Format Auditor Input Gestures dialog.
	script_formatAuditor.__doc__ = _("Audits the current Word document for visual formatting inconsistencies.")

	def script_elementDissector(self, gesture):
		from appModules.boa_enhancements import boa_config
		if boa_config.get_feature_state("word", "elements_dissector"):
			obj = api.getFocusObject()
			from appModules.boa_enhancements.word_enhancements.elements_dissector import WordElementsDissector
			WordElementsDissector.show(obj)

	# Translators: Description for Element Dissector Input Gestures dialog.
	script_elementDissector.__doc__ = _("Helps surgically inspect, navigate, and modify document elements (comments, revisions, footnotes, tables, equations, citations, bookmarks, etc.) in Word.")

	# Backward compatibility alias for custom gesture mappings
	script_elementsOrganizer = script_elementDissector

	def script_readOrEditFootnote(self, gesture):
		from appModules.boa_enhancements import boa_config
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			import time
			obj = api.getFocusObject()
			now = time.time()
			last = getattr(self, "_lastFnDirectTap", 0.0)
			isDouble = (now - last < 0.50)
			self._lastFnDirectTap = now
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import handleFootnoteInspection
			handleFootnoteInspection(obj, isDoubleTap=isDouble)

	# Translators: Description for the Read or Edit Footnote script in Input Gestures dialog.
	script_readOrEditFootnote.__doc__ = _("Reads the footnote at the cursor. Double-tap opens the footnote editor dialog.")

	def script_readOrEditEndnote(self, gesture):
		from appModules.boa_enhancements import boa_config
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			import time
			obj = api.getFocusObject()
			now = time.time()
			last = getattr(self, "_lastEnDirectTap", 0.0)
			isDouble = (now - last < 0.50)
			self._lastEnDirectTap = now
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import handleEndnoteInspection
			handleEndnoteInspection(obj, isDoubleTap=isDouble)

	# Translators: Description for the Read or Edit Endnote script in Input Gestures dialog.
	script_readOrEditEndnote.__doc__ = _("Reads the endnote at the cursor. Double-tap opens the endnote editor dialog.")

	def script_readOrEditComment(self, gesture):
		from appModules.boa_enhancements import boa_config
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			import time
			obj = api.getFocusObject()
			now = time.time()
			last = getattr(self, "_lastCmDirectTap", 0.0)
			isDouble = (now - last < 0.50)
			self._lastCmDirectTap = now
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import handleCommentInspection
			handleCommentInspection(obj, isDoubleTap=isDouble)

	# Translators: Description for the Read or Edit Comment script in Input Gestures dialog.
	script_readOrEditComment.__doc__ = _("Reads the comment and author at the cursor. Double-tap opens the comment editor dialog.")

	def script_jumpBackFromNotePane(self, gesture):
		from appModules.boa_enhancements import boa_config
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			obj = api.getFocusObject()
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import jumpBackFromNotePane
			jumpBackFromNotePane(obj)

	# Translators: Description for the Jump Back from Note Pane script in Input Gestures dialog.
	script_jumpBackFromNotePane.__doc__ = _("Returns from editing a footnote or endnote in Word back to the saved main-document cursor position.")

	__gestures = {
		"kb:NVDA+e": "triggerCommandPrefix"
	}
