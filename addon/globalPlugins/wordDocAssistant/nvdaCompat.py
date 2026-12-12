# Word Document Assistant for NVDA
# The few NVDA features that changed between NVDA versions, in one place.
# Copyright (C) 2026 Peera Pilarit
# This file is covered by the GNU General Public License version 2.

"""Version-aware wrappers around NVDA's API.

The add-on supports NVDA 2026.1 and later and uses only NVDA's public API (no names starting with an
underscore). Where newer NVDA versions offer a better way, it is used when present and the older way
otherwise, so a future NVDA change means editing this module only:

* Modal dialogs are shown through gui.message.displayDialogAsModal when it exists: NVDA then knows a
  modal dialog is open, warns about blocked actions and does not exit underneath it.
* Log messages that may hold an API key are logged with redactSecrets=True (NVDA 2026.2 and later).
* Scripts are marked speakOnDemand, and answers to the user's commands are spoken with say(), so the
  add-on still talks in NVDA's "on-demand" speech mode.
"""

from __future__ import annotations

import inspect
from collections.abc import Callable
from typing import Any

import wx
from logHandler import log


def showModal(dialog: wx.Dialog) -> int:
	"""Show a dialog modally the way NVDA expects, and return its result code.

	The caller creates the dialog with gui.mainFrame as parent and destroys it afterwards.
	"""
	import gui

	# Only a dialog of NVDA's main frame needs NVDA's window brought forward; a dialog opened from
	# another dialog (such as the settings) already is in front.
	topLevel = dialog.GetParent() is gui.mainFrame
	if topLevel:
		gui.mainFrame.prePopup()
	try:
		message = getattr(gui, "message", None)
		displayDialogAsModal: Callable[[wx.Dialog], Any] | None = getattr(
			message,
			"displayDialogAsModal",
			None,
		)
		if callable(displayDialogAsModal):
			return int(displayDialogAsModal(dialog))
		return dialog.ShowModal()
	finally:
		if topLevel:
			gui.mainFrame.postPopup()


def _acceptsRedactSecrets(function: Callable[..., Any]) -> bool:
	try:
		return "redactSecrets" in inspect.signature(function).parameters
	except (TypeError, ValueError):
		return False


def logSensitive(message: str, exc_info: Any = False, level: str = "debugWarning") -> None:
	"""Log a message that may contain an API key or another secret.

	NVDA 2026.2 and later mask detected secrets when asked to; older versions log it as before, and the
	add-on never puts a key in the message itself.
	"""
	function = getattr(log, level, None) or log.debugWarning
	if _acceptsRedactSecrets(function):
		function(message, exc_info=exc_info, redactSecrets=True)
	else:
		function(message, exc_info=exc_info)


def speakOnDemand(function: Callable[..., Any]) -> Callable[..., Any]:
	"""Mark a script that is not made with the script decorator as speaking in on-demand speech mode."""
	function.speakOnDemand = True  # type: ignore[attr-defined]
	return function


def say(text: str) -> None:
	"""Speak and braille the answer to the user's own command, also in on-demand speech mode.

	In on-demand mode NVDA only speaks while a script marked speakOnDemand is running. Many answers of the
	add-on arrive after the command returned: items collected in the background, an AI answer, the item
	chosen in a list, the result of an action. They are still answers the user asked for, so speech is
	allowed for this one message and the user's speech mode is restored at once. Speech mode off and beeps
	are always respected.
	"""
	import speech
	import ui

	try:
		mode = speech.getState().speechMode
		onDemand = speech.SpeechMode.onDemand
		talk = speech.SpeechMode.talk
	except AttributeError:
		ui.message(text)
		return
	if mode != onDemand:
		ui.message(text)
		return
	speech.setSpeechMode(talk)
	try:
		ui.message(text)
	finally:
		speech.setSpeechMode(mode)
