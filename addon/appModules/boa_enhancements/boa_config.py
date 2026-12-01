# -*- coding: UTF-8 -*-
# Copyright (C) 2026 KIRAN G T {MisterK} and Antigravity 2
# This file is covered by the GNU General Public License (GPL), version 2.
# See the file COPYING.txt for more details.

import addonHandler
addonHandler.initTranslation()

"""
BOA Configuration Manager

This module handles loading, saving, and verifying user preferences for the BOA Addon.
WHY THIS EXISTS (Architecture intent): 
We explicitly bypass NVDA's built-in config module (nvda.ini) for our feature toggles. 
Modifying nvda.ini directly from an addon carries a high risk of config corruption during NVDA upgrades 
or unexpected crashes. By using our own isolated JSON file (boa_settings.json) stored safely inside 
the globalConfig directory, we ensure 100% safety and modularity without risking the user's core NVDA settings.
"""
import json  # noqa: E402
import os  # noqa: E402
import globalVars  # noqa: E402
from logHandler import log  # noqa: E402

# The path to the config file within the user's NVDA configuration directory.
CONFIG_FILE = os.path.join(globalVars.appArgs.configPath, "boa_settings.json")

# Default schema: True means the feature is enabled.
# Grouped by application.
DEFAULT_CONFIG = {
	"excel": {
		"grid_mover": True,
		"sheet_rename": True,
		"safe_rich_edit": True,
		"unselect_tracking": True,
		"hidden_row_skip": True,
		"sheet_layout_analyzer": True,
		"auto_announce_first_block": "one_time",
		"conditional_formatting": True,
		"cell_monitor": True,
		"end_of_data_radar": "counta",
		"formula_auditing_announcements": True,
		"merged_cell_tracking": True
	},
	"powerpoint": {
		"standard_color_grid": True,
		"hex_edit": True,
		"rgb_edit": True,
		"safe_rich_edit": True,
		"bulk_slide_organizer": True,
		"slide_layout_analyzer": True,
		"document_analyzer": True,
		"canvas_audio_mode": "default"
	},
	"word": {
		"safe_rich_edit": True,
		"fix_list_double_read": True,
		"document_analyzer": True,
		"format_auditor": True,
		"elements_dissector": True,
		"footnote_reading_mode": "inline",
		"endnote_reading_mode": "native",
		"comment_reading_mode": "native",
		"sayall_reading_mode": "off",
		"sayall_read_footnotes": True,
		"sayall_read_endnotes": True,
		"sayall_read_comments": False,
		"sayall_ignore_resolved": True,
		"on_demand_notes_inspection": True,
		"dissector_view_mode": "list",
		"note_editor_view_mode": "list",
		"comment_editor_view_mode": "list"
	}
}

_current_config = None

def load_config():
	"""
	Load configuration from disk, filling in missing defaults.
	Architectural Why: By doing a deep copy of defaults and then selectively overriding
	with saved values, we ensure that if a user upgrades the BOA add-on and new features
	are added, those new features are seamlessly enabled without crashing due to missing JSON keys.
	"""
	global _current_config
	_current_config = {}
	
	# Deep copy defaults
	for app, features in DEFAULT_CONFIG.items():
		_current_config[app] = features.copy()
		
	if os.path.exists(CONFIG_FILE):
		try:
			# Open the JSON file in read mode with explicit UTF-8 encoding to prevent locale issues
			with open(CONFIG_FILE, "r", encoding="utf-8") as f:
				saved_config = json.load(f)
				# Iterate through our predefined defaults to safely overlay saved user settings
				for app in _current_config:
					# Only proceed if the application category exists and is properly formatted as a dict
					if app in saved_config and isinstance(saved_config[app], dict):
						for feature in _current_config[app]:
							# If the user had a saved preference for this feature, apply it
							if feature in saved_config[app]:
								val = saved_config[app][feature]
								if feature in [
									"auto_announce_first_block",
									"end_of_data_radar",
									"canvas_audio_mode",
									"footnote_reading_mode",
									"endnote_reading_mode",
									"comment_reading_mode",
									"sayall_reading_mode"
								]:
									if feature == "auto_announce_first_block":
										if val is True:
											val = "one_time"
										elif val is False:
											val = "off"
									elif feature == "end_of_data_radar":
										# Cleanup of any old boolean states
										if val is True:
											val = "counta"
										elif val is False or val == "False":
											val = "off"
									elif feature == "canvas_audio_mode":
										if val not in ["default", "default_sound", "canvas", "canvas_sound"]:
											val = "default"
									elif feature in ["footnote_reading_mode", "endnote_reading_mode", "comment_reading_mode"]:
										if val in (True, "inline"):
											val = "inline"
										elif val == "inline_beeps":
											val = "inline_beeps"
										elif val in (False, "native", "off"):
											val = "native"
										else:
											val = "inline" if feature == "footnote_reading_mode" else "native"
									elif feature == "sayall_reading_mode":
										if val not in ["off", "speech", "earcons"]:
											val = "off"
									_current_config[app][feature] = str(val)
								else:
									_current_config[app][feature] = bool(val)

						# Migrate legacy elements_organizer key to elements_dissector
						if app == "word" and "elements_dissector" not in saved_config[app] and "elements_organizer" in saved_config[app]:
							_current_config[app]["elements_dissector"] = bool(saved_config[app]["elements_organizer"])

						# Migrate legacy read_word_notes_inline key
						if app == "word" and "read_word_notes_inline" in saved_config[app]:
							legacy_notes_val = saved_config[app]["read_word_notes_inline"]
							if "footnote_reading_mode" not in saved_config[app]:
								if legacy_notes_val in (True, "inline"):
									_current_config[app]["footnote_reading_mode"] = "inline"
								elif legacy_notes_val == "inline_beeps":
									_current_config[app]["footnote_reading_mode"] = "inline_beeps"
								else:
									_current_config[app]["footnote_reading_mode"] = "native"

						# Migrate legacy inline_read_* keys
						if app == "word":
							if "inline_read_footnotes" in saved_config[app] and "footnote_reading_mode" not in saved_config[app]:
								_current_config[app]["footnote_reading_mode"] = "inline" if saved_config[app]["inline_read_footnotes"] else "native"
							if "inline_read_endnotes" in saved_config[app] and "endnote_reading_mode" not in saved_config[app]:
								_current_config[app]["endnote_reading_mode"] = "inline" if saved_config[app]["inline_read_endnotes"] else "native"
							if "inline_read_comments" in saved_config[app] and "comment_reading_mode" not in saved_config[app]:
								_current_config[app]["comment_reading_mode"] = "inline" if saved_config[app]["inline_read_comments"] else "native"
		except Exception as e:
			log.error(f"BOA Config: Failed to load config from {CONFIG_FILE}: {e}")

def save_config():
	"""
	Save the current configuration to disk.
	Architectural Why: Serializes the in-memory state back to the JSON file. We use
	indent=4 to ensure the file remains human-readable in case a user needs to manually edit it.
	"""
	global _current_config
	if _current_config is None:
		return
		
	try:
		with open(CONFIG_FILE, "w", encoding="utf-8") as f:
			json.dump(_current_config, f, indent=4)
	except Exception as e:
		log.error(f"BOA Config: Failed to save config to {CONFIG_FILE}: {e}")

def get_feature_state(app, feature):
	"""
	Check if a specific feature is enabled.
	Architectural Why: This is the primary lookup method called by all application-specific managers
	during NVDA events. It lazy-loads the config if it hasn't been initialized yet, ensuring
	we never hit a NullReference exception during high-frequency UI events.
	"""
	if _current_config is None:
		load_config()
	if app == "word":
		if feature == "elements_organizer":
			feature = "elements_dissector"
		elif feature == "read_word_notes_inline":
			return _current_config.get(app, {}).get("footnote_reading_mode", "inline")
		elif feature == "inline_read_footnotes":
			return _current_config.get(app, {}).get("footnote_reading_mode", "inline") in ("inline", "inline_beeps")
		elif feature == "inline_read_endnotes":
			return _current_config.get(app, {}).get("endnote_reading_mode", "native") in ("inline", "inline_beeps")
		elif feature == "inline_read_comments":
			return _current_config.get(app, {}).get("comment_reading_mode", "native") in ("inline", "inline_beeps")
	return _current_config.get(app, {}).get(feature, True)

def set_feature_state(app, feature, state):
	"""
	Set the state of a specific feature in memory.
	Architectural Why: Acts as a setter for the GUI panel. Changes are kept in memory until
	save_config is explicitly called, matching the native apply/cancel flow of NVDA settings.
	"""
	if _current_config is None:
		load_config()
	if app in _current_config and feature in _current_config[app]:
		if feature in [
			"auto_announce_first_block",
			"end_of_data_radar",
			"canvas_audio_mode",
			"footnote_reading_mode",
			"endnote_reading_mode",
			"comment_reading_mode",
			"sayall_reading_mode",
			"dissector_view_mode",
			"note_editor_view_mode",
			"comment_editor_view_mode"
		]:
			_current_config[app][feature] = str(state)
		else:
			_current_config[app][feature] = bool(state)

def get_all_config():
	"""
	Get the entire configuration dictionary.
	Architectural Why: Used primarily by the settings GUI to rapidly paint all checkboxes
	at once rather than making individual calls for every feature, minimizing overhead.
	"""
	if _current_config is None:
		load_config()
	return _current_config
