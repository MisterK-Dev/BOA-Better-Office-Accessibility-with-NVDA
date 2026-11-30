# -*- coding: UTF-8 -*-
# Copyright (C) 2026 KIRAN G T {MisterK} and Antigravity 2
# This file is covered by the GNU General Public License (GPL), version 2.
# See the file COPYING.txt for more details.

import addonHandler
addonHandler.initTranslation()

"""
Word Enhancement Manager

This module acts as the central dispatcher for all Microsoft Word-specific accessibility enhancements.
Architectural Intent:
Provides an identical modular dispatch structure as Excel and PowerPoint.
Currently, it only injects SafeRichEdit for standard edit fields, but is future-proofed for more.
This strictly adheres to `rules.mdc` modular isolation constraints.
"""

from appModules.boa_enhancements import boa_config  # noqa: E402
from appModules.boa_enhancements.safe_rich_edit import SafeRichEdit  # noqa: E402
from logHandler import log  # noqa: E402
from appModules.boa_enhancements.word_enhancements.document_analyzer import WordDocumentAnalyzer
from appModules.boa_enhancements.word_enhancements.elements_dissector import WordElementsDissector  # noqa: E402

def inject_word_safe_rich_edit(clsList):
	"""
	Injects the globally shared SafeRichEdit class for Word Edit boxes.
	Architectural Why: Just like in Excel and PowerPoint, certain dialog boxes in Word 
	use legacy RichEdit controls that crash NVDA when it attempts to query their COM interfaces.
	By prepending SafeRichEdit to the NVDA class list (MRO), we intercept these calls and 
	enforce safe plain-text fallback behavior.
	"""
	# Check the user's configuration to ensure this safety hook hasn't been disabled
	if boa_config.get_feature_state("word", "safe_rich_edit"):
		log.info("BOA: injecting SafeRichEdit for Word!")
		# Insert at the very front of the Method Resolution Order (MRO) to guarantee our overrides hit first
		clsList.insert(0, SafeRichEdit)

def handle_prefix_command(command_key, obj, isDoubleTap=False):
	"""
	Routes a secondary key (pressed after NVDA+E) to the appropriate Word feature.
	Architectural Why: This maintains a uniform API contract across all three Office apps 
	(Excel, PowerPoint, Word) called by office_bridge.py.
	Returns True if handled, False if invalid.
	"""
	if command_key == "d":
		if boa_config.get_feature_state("word", "document_analyzer"):
			WordDocumentAnalyzer.analyze(obj)
		return True
	elif command_key == "f":
		if boa_config.get_feature_state("word", "format_auditor"):
			from appModules.boa_enhancements.word_enhancements.format_auditor import WordFormatAuditor
			WordFormatAuditor.audit(obj)
		return True
	elif command_key == "e":
		if boa_config.get_feature_state("word", "elements_dissector"):
			WordElementsDissector.show(obj)
		return True
	elif command_key == "n":
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import handleFootnoteInspection
			handleFootnoteInspection(obj, isDoubleTap=isDoubleTap)
		return True
	elif command_key == "shift+n":
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import handleEndnoteInspection
			handleEndnoteInspection(obj, isDoubleTap=isDoubleTap)
		return True
	elif command_key == "c":
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import handleCommentInspection
			handleCommentInspection(obj, isDoubleTap=isDoubleTap)
		return True
	elif command_key == "\\":
		if boa_config.get_feature_state("word", "on_demand_notes_inspection"):
			from appModules.boa_enhancements.word_enhancements.notes_and_comments import jumpBackFromNotePane
			jumpBackFromNotePane(obj)
		return True
	return False

