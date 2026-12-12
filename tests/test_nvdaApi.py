"""The add-on keeps to NVDA's current public API, so it works with new NVDA versions.

These checks read the source: NVDA itself cannot run in the tests.
"""

import ast
import pathlib
import re

ADDON = pathlib.Path(__file__).resolve().parent.parent / "addon" / "globalPlugins" / "wordDocAssistant"
SOURCES = {path.name: path.read_text(encoding="utf-8") for path in ADDON.glob("*.py")}

#: NVDA names removed or deprecated (with the version), which the add-on must not use.
REMOVED_OR_DEPRECATED = {
	"gui.messageBox": "deprecated in 2025.1, use gui.message.MessageDialog",
	"messageBox(": "deprecated in 2025.1, use gui.message.MessageDialog",
	"typing_extensions": "removed in 2026.1",
	"versionInfo.url": "moved to buildVersion in 2026.1",
	"versionInfo.copyrightYears": "moved to buildVersion in 2026.1",
	"TabbableScrolledPanel": "removed in 2026.1",
	"IDT_TONE_DURATION": "removed in 2026.1",
	"GhostWindowFromHungWindow": "removed in 2026.1",
	'["reportSpellingErrors"]': "removed in 2026.1, use reportSpellingErrors2",
	"winUser.INPUT_": "deprecated in 2026.1, use winBindings.user32",
	"KEYEVENTF_": "deprecated in 2026.1, use winBindings.user32",
	"ENTRY_TYPE_": "deprecated in 2026.2, use speechDictHandler.types.EntryType",
	"speechDictHandler.dictionaries": "deprecated in 2026.2",
	"URL_MK_UNIFORM": "deprecated in 2026.3",
	"HTMLDLG_": "deprecated in 2026.3, use gui.message.HtmlMessageDialog",
	"ui.DIALOG_OPTIONS": "deprecated in 2026.3",
	"isInMessageBox": "replaced by gui.message.isModalMessageBoxActive",
}

#: NVDA modules whose names starting with an underscore are private, not part of the add-on API.
NVDA_MODULES = (
	"api",
	"braille",
	"config",
	"controlTypes",
	"core",
	"globalPluginHandler",
	"globalVars",
	"gui",
	"inputCore",
	"keyboardHandler",
	"nvwave",
	"oleacc",
	"scriptHandler",
	"speech",
	"ui",
	"winUser",
	"windowUtils",
	"wx",
)


def test_no_removed_or_deprecated_nvda_names():
	found = [
		f"{name}: {needle} ({why})"
		for name, text in SOURCES.items()
		for needle, why in REMOVED_OR_DEPRECATED.items()
		if needle in text
	]
	assert not found


def test_no_private_nvda_names():
	pattern = re.compile(rf"\b({'|'.join(NVDA_MODULES)})\._[A-Za-z]")
	found = [
		f"{name}: {match.group(0)}" for name, text in SOURCES.items() for match in pattern.finditer(text)
	]
	assert not found


def test_modal_dialogs_go_through_nvda():
	"""ShowModal only in nvdaCompat, so NVDA always knows a modal dialog is open."""
	assert [name for name, text in SOURCES.items() if ".ShowModal(" in text] == ["nvdaCompat.py"]


def test_shared_windows_libraries_are_not_changed():
	"""Setting argtypes on ctypes.windll functions would change them for NVDA and other add-ons."""
	assert not [name for name, text in SOURCES.items() if "ctypes.windll" in text or "windll." in text]


def test_scripts_speak_in_on_demand_speech_mode():
	tree = ast.parse(SOURCES["__init__.py"])
	plugin = next(
		node for node in tree.body if isinstance(node, ast.ClassDef) and node.name == "GlobalPlugin"
	)
	scripts = [
		node for node in plugin.body if isinstance(node, ast.FunctionDef) and node.name.startswith("script_")
	]
	assert scripts
	for function in scripts:
		source = ast.unparse(function.decorator_list) if function.decorator_list else ""
		assert "speakOnDemand" in source, function.name


def test_manifest_versions():
	text = (ADDON.parent.parent.parent / "buildVars.py").read_text(encoding="utf-8")
	minimum = re.search(r'addon_minimumNVDAVersion="([\d.]+)"', text).group(1)
	tested = re.search(r'addon_lastTestedNVDAVersion="([\d.]+)"', text).group(1)

	def parse(version):
		return tuple(int(part) for part in (version.split(".") + ["0", "0"])[:3])

	assert parse(minimum) == (2026, 1, 0)
	assert parse(tested) >= parse(minimum)


def test_modal_helper_and_secret_logging(monkeypatch):
	import nvdaStubs  # noqa: F401
	from wordDocAssistant import nvdaCompat

	calls = []

	class Dialog:
		def __init__(self, parent):
			self.parent = parent

		def GetParent(self):
			return self.parent

		def ShowModal(self):
			calls.append("ShowModal")
			return 5100

	import gui

	gui.mainFrame = type(
		"Frame",
		(),
		{"prePopup": lambda self: calls.append("pre"), "postPopup": lambda self: calls.append("post")},
	)()
	assert nvdaCompat.showModal(Dialog(gui.mainFrame)) == 5100
	assert calls == ["pre", "ShowModal", "post"]
	calls.clear()
	gui.message = type(
		"message", (), {"displayDialogAsModal": staticmethod(lambda dialog: calls.append("nvda") or 5101)},
	)
	try:
		assert nvdaCompat.showModal(Dialog(object())) == 5101
		assert calls == ["nvda"]  # a dialog of another dialog: no prePopup
	finally:
		del gui.message

	logged = []

	def newLog(message, exc_info=False, redactSecrets=False):
		logged.append((message, redactSecrets))

	def oldLog(message, exc_info=False):
		logged.append((message, None))

	monkeypatch.setattr(nvdaCompat.log, "debugWarning", newLog, raising=False)
	nvdaCompat.logSensitive("key AQ.x")
	monkeypatch.setattr(nvdaCompat.log, "debugWarning", oldLog, raising=False)
	nvdaCompat.logSensitive("key AQ.y")
	assert logged == [("key AQ.x", True), ("key AQ.y", None)]


def test_answers_speak_in_on_demand_speech_mode(monkeypatch):
	"""NVDA only speaks in on-demand mode while a speakOnDemand script runs; answers that arrive later
	(background collections, AI, the item chosen in a list) are allowed for that one message."""
	import enum
	import types

	import nvdaStubs
	import speech
	from wordDocAssistant import nvdaCompat

	class SpeechMode(enum.IntEnum):
		off = 0
		beeps = 1
		talk = 2
		onDemand = 3

	state = types.SimpleNamespace(speechMode=SpeechMode.onDemand)
	modesWhileSpeaking = []
	monkeypatch.setattr(speech, "SpeechMode", SpeechMode, raising=False)
	monkeypatch.setattr(
		speech, "getState", lambda: types.SimpleNamespace(speechMode=state.speechMode), raising=False,
	)
	monkeypatch.setattr(
		speech, "setSpeechMode", lambda mode: setattr(state, "speechMode", mode), raising=False,
	)
	import ui

	original = ui.message
	monkeypatch.setattr(
		ui, "message", lambda text: modesWhileSpeaking.append(state.speechMode) or original(text),
	)
	nvdaCompat.say("Level 1: Chapter 1")
	assert modesWhileSpeaking == [SpeechMode.talk]
	assert state.speechMode == SpeechMode.onDemand  # the user's mode is back at once
	assert nvdaStubs.spoken[-1] == "Level 1: Chapter 1"
	state.speechMode = SpeechMode.off
	nvdaCompat.say("hidden")
	assert modesWhileSpeaking[-1] == SpeechMode.off  # speech off is respected


def test_messages_go_through_say():
	"""Answers to commands use nvdaCompat.say; plain ui.message is left for unasked notices."""
	allowed = {"nvdaCompat.py", "wordListUpdates.py"}
	assert not [name for name, text in SOURCES.items() if "ui.message" in text and name not in allowed]
