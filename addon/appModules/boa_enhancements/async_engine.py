# -*- coding: UTF-8 -*-
# Copyright (C) 2026 KIRAN G T {MisterK} and Antigravity 2
# This file is covered by the GNU General Public License (GPL), version 2.

import core
import ui
import tones
import winUser
import addonHandler
from logHandler import log

addonHandler.initTranslation()

class AsyncCOMTask:
	"""
	A reusable engine for running heavy COM loops safely in the background.
	Uses the Generator Pattern to yield control back to NVDA's main thread,
	preventing freezes, playing progress beeps, and allowing Escape to cancel.
	
	Architectural Why: Word and Excel COM interop is notoriously slow. Massive 
	for-loops block NVDA's single thread, causing a 'Freeze Death'. This class 
	solves that by executing small chunks of a generator, checking for user 
	cancellation via winUser (avoiding complex input gesture hooking), and 
	scheduling the next chunk safely via core.callLater.
	"""
	
	def __init__(
		self,
		generator,
		on_complete=None,
		max_tick_time=0.05,
		silent=False,
		cancel_on_escape=True,
		tick_delay=10,
		on_chunk=None,
	):
		"""
		Initializes a cooperative time-sliced COM background task.

		:param generator: Iterator/generator yielding periodically between COM units of work.
		:param on_complete: Optional callback receiving the generator's return value upon completion.
		:param max_tick_time: Maximum seconds per main-thread slice before yielding back to NVDA.
		:param silent: True to suppress progress/completion/error audio cues and speech announcements.
		:param cancel_on_escape: True to poll VK_ESCAPE globally for user cancellation.
		:param tick_delay: Milliseconds to pause between ticks before scheduling the next slice.
		:param on_chunk: Optional callback receiving a list of non-None items yielded in the tick.
		"""
		self.generator = generator
		self.on_complete = on_complete
		self.max_tick_time = max_tick_time
		self.silent = bool(silent)
		self.cancel_on_escape = bool(cancel_on_escape)
		self.tick_delay = max(1, int(tick_delay))
		self.on_chunk = on_chunk
		self.is_running = False
		
	def start(self):
		"""Starts processing chunks asynchronously via core.callLater."""
		if self.is_running:
			return
		self.is_running = True
		core.callLater(self.tick_delay, self._process_chunk)

	def cancel(self):
		"""Stops the background task immediately and clears pending callbacks."""
		self.is_running = False
		self.on_complete = None
		self.on_chunk = None
		
	def _process_chunk(self):
		if not self.is_running:
			return
			
		# Check for Escape key cancellation (0x1B = VK_ESCAPE)
		# We use getKeyState because it operates directly at the OS level, 
		# completely bypassing NVDA's input routing which might be slightly delayed.
		if self.cancel_on_escape and (winUser.getKeyState(winUser.VK_ESCAPE) & 32768):
			self.is_running = False
			if not self.silent:
				tones.beep(300, 100)
				# Translators: Message spoken when an async background task is cancelled.
				ui.message(_("Analysis cancelled."))
			return
			
		import time
		
		# We use time.perf_counter() instead of time.time() because it is a high-resolution 
		# clock specifically designed for benchmarking short durations. It is immune to 
		# background system clock updates (like NTP syncs or Daylight Savings Time).
		start_time = time.perf_counter()
		chunk_items = []
		collect_chunks = self.on_chunk is not None
		
		try:
			# Dynamic Time-Based Processing:
			# Instead of processing a fixed number of items (which might take 1ms if empty, 
			# or 200ms if massive), we use a while loop to process as many items as physically 
			# possible until exactly `max_tick_time` (e.g. 50ms) has passed. This guarantees 
			# 100% CPU utilization during the tick without ever causing NVDA to freeze.
			while self.is_running and (time.perf_counter() - start_time < self.max_tick_time):
				val = next(self.generator)
				if collect_chunks and val is not None:
					chunk_items.append(val)
		except StopIteration as e:
			if collect_chunks and chunk_items and self.is_running and self.on_chunk is not None:
				try:
					self.on_chunk(chunk_items)
				except Exception as chunk_err:
					log.error(f"BOA AsyncCOMTask chunk callback error: {chunk_err}", exc_info=True)
			# Finished successfully
			was_running = self.is_running
			self.is_running = False
			if not was_running:
				return
			if not self.silent:
				tones.beep(800, 50)
			if self.on_complete:
				# Pass the final result if the generator returned one
				result = getattr(e, 'value', None)
				self.on_complete(result)
			return
		except Exception as err:
			self.is_running = False
			log.error(f"BOA AsyncCOMTask Error: {err}", exc_info=True)
			if not self.silent:
				# Translators: Message spoken when an async background task fails.
				ui.message(_("An error occurred during analysis."))
			return

		if collect_chunks and chunk_items and self.is_running and self.on_chunk is not None:
			try:
				self.on_chunk(chunk_items)
			except Exception as chunk_err:
				log.error(f"BOA AsyncCOMTask chunk callback error: {chunk_err}", exc_info=True)

		if not self.is_running:
			return

		# Play a tiny progress beep for interactive foreground tasks
		if not self.silent:
			tones.beep(500, 20)
		# Schedule the next chunk to give NVDA time to speak/breathe
		core.callLater(self.tick_delay, self._process_chunk)
