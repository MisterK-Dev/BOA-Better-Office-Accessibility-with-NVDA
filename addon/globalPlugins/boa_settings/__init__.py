# -*- coding: UTF-8 -*-
# Copyright (C) 2026 KIRAN G T {MisterK} and Antigravity 2
# This file is covered by the GNU General Public License (GPL), version 2.
# See the file COPYING.txt for more details.

import globalPluginHandler
from logHandler import log
import addonHandler
import gui.settingsDialogs
from . import boa_gui

# Initialize gettext translation for the addon domain
addonHandler.initTranslation()


def _cleanCategoryClasses() -> None:
	"""
	Safely remove any existing BOASettingsPanel references from NVDASettingsDialog.categoryClasses.

	Prevents duplicate entries across global plugin reloads (NVDA+Control+F3)
	by comparing both class titles and class names rather than identity pointers.
	"""
	try:
		gui.settingsDialogs.NVDASettingsDialog.categoryClasses = [
			cls for cls in gui.settingsDialogs.NVDASettingsDialog.categoryClasses
			if getattr(cls, "title", None) != boa_gui.BOASettingsPanel.title
			and getattr(cls, "__name__", None) != "BOASettingsPanel"
		]
	except Exception as e:
		log.error(f"BOA: Failed to clean category classes: {e}")


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
	"""
	Registers the BOA Settings Panel into the NVDA native settings dialog.
	This is kept as a lightweight global plugin because settings must be accessible globally,
	even when Microsoft Office is not currently open.
	"""

	def __init__(self, *args, **kwargs) -> None:
		super(GlobalPlugin, self).__init__(*args, **kwargs)
		try:
			_cleanCategoryClasses()
			gui.settingsDialogs.NVDASettingsDialog.categoryClasses.append(boa_gui.BOASettingsPanel)
			log.info("BOA SettingsPanel registered via boa_settings GlobalPlugin.")
		except Exception as e:
			log.error(f"BOA: Failed to register settings panel: {e}")

	def terminate(self) -> None:
		super(GlobalPlugin, self).terminate()
		try:
			_cleanCategoryClasses()
			log.info("BOA SettingsPanel unregistered.")
		except Exception as e:
			log.error(f"BOA: Failed to unregister settings panel: {e}")
