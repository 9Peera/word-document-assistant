"""Long documents: few calls into Word, and slow collections in the background so NVDA never freezes."""

import nvdaStubs
from fakeword import Context, Doc, Find, Range
from nvdaStubs import KeyboardInputGesture as Key

import wordDocAssistant as plugin
from wordDocAssistant import elements, structure, wordCom

F8 = 0x77
DOWN = 0x28


def press(instance, vk, modifiers=(), extended=False):
	gesture = Key(vk, modifiers, extended)
	script = instance.getScript(gesture)
	if script is not None:
		script(gesture)


def bookDoc(chapters=60, sections=4, paragraphs=10):
	"""A long document: chapters (level 1) with runs of section headings (level 2) and body text."""
	texts, levels = [], {}
	for chapter in range(chapters):
		levels[len(texts)] = 1
		texts.append(f"Chapter {chapter + 1}")
		for section in range(sections):
			levels[len(texts)] = 2
			texts.append(f"Section {chapter + 1}.{section + 1}")
		texts += [f"Body text {chapter}-{n}" for n in range(paragraphs)]
	doc = Doc(texts)
	for index, level in levels.items():
		doc.setLevel(index, level)
	return doc, levels


def test_headings_are_read_in_runs_with_few_word_objects():
	doc, levels = bookDoc()
	ctx = Context(doc)
	before = Range.created
	data, total = structure.Headings().collectData(ctx, 10000)
	made = Range.created - before
	assert total == len(levels) == 300
	assert [level for _s, _e, level, _t in data] == [levels[i] for i in sorted(levels)]
	assert data[1][3] == "Section 1.1"
	# Positions come from the runs, not from one Word object per heading.
	paragraphs = doc.paragraphs()
	assert [(s, e) for s, e, _l, _t in data] == [
		(paragraphs[i].start, paragraphs[i].end) for i in sorted(levels)
	]
	assert made < 20


def test_heading_items_make_word_objects_only_when_used():
	doc, _levels = bookDoc(chapters=3)
	ctx = Context(doc)
	kind = structure.Headings()
	items, _total = kind.collect(ctx, 100)
	before = Range.created
	summaries = [kind.summary(ctx, item) for item in items]
	rows = [kind.row(ctx, item) for item in items]
	assert Range.created == before  # speaking and listing headings needs no call into Word
	assert summaries[0] == "Level 1: Chapter 1" and rows[1] == ["2", "  Section 1.1"]
	kind.moveTo(ctx, items[2])
	assert doc.selection.Start == items[2].start
	assert items[2].obj.OutlineLevel == 2


def test_headings_fall_back_to_heading_styles(monkeypatch):
	monkeypatch.setattr(Find, "outlineSearch", False)
	doc, levels = bookDoc(chapters=2)
	data, _total = structure.Headings().collectData(Context(doc), 100)
	assert len(data) == len(levels)


def test_headings_when_word_ignores_the_outline_level(monkeypatch):
	monkeypatch.setattr(Find, "outlineSearch", "ignored")
	doc, levels = bookDoc(chapters=2)
	data, _total = structure.Headings().collectData(Context(doc), 100)
	assert [level for _s, _e, level, _t in data] == [levels[i] for i in sorted(levels)]


def test_spelling_word_and_context_come_with_the_collection():
	doc = Doc(["One helo two", "three wrld four"])
	for word in ("helo", "wrld"):
		start, end = doc.find(word)
		doc.spelling.append((start, end))
	ctx = Context(doc)
	kind = elements.SpellingErrors()
	items, _total = kind.collect(ctx, 100)
	before = Range.created
	assert [kind.row(ctx, item) for item in items] == [
		["helo", "One helo two three wrld four"],
		["wrld", "One helo two three wrld four"],
	]
	assert Range.created == before


class Runner:
	"""Stands in for the background thread: keeps the job until the test runs it."""

	def __init__(self):
		self.jobs = []

	def __call__(self, hwnd, job, done):
		self.jobs.append((job, done))

	def finish(self, doc):
		job, done = self.jobs.pop(0)
		done(job(Context(doc)), None)


def startMode(monkeypatch, doc):
	runner = Runner()
	monkeypatch.setattr(wordCom, "runInBackground", runner)

	def fromFocus(cls):
		ctx = Context(doc)
		ctx.hwnd = 1234
		return ctx

	monkeypatch.setattr(plugin.WordContext, "fromFocus", classmethod(fromFocus))
	instance = plugin.GlobalPlugin()
	press(instance, F8, ["NVDA", "shift"])
	return instance, runner


def test_headings_start_collecting_when_the_mode_starts(monkeypatch):
	doc, _levels = bookDoc(chapters=2)
	instance, runner = startMode(monkeypatch, doc)
	assert len(runner.jobs) == 1  # headings, prefetched
	runner.finish(doc)
	press(instance, ord("O"))
	assert nvdaStubs.spoken[-1].startswith("Level 1: Chapter 1")
	assert not runner.jobs


def test_a_key_waits_for_the_background_collection_without_freezing(monkeypatch):
	doc, _levels = bookDoc(chapters=2)
	instance, runner = startMode(monkeypatch, doc)
	press(instance, ord("O"))
	press(instance, ord("O"))
	assert nvdaStubs.spoken[-1] == "Collecting Headings..."
	assert len(runner.jobs) == 1  # pressing again does not start a second collection
	runner.finish(doc)
	# The waiting key runs once the headings arrive.
	assert nvdaStubs.spoken[-1].startswith("Level 1: Chapter 1")
	press(instance, DOWN, extended=True)
	assert nvdaStubs.spoken[-1].startswith("Level 2: Section 1.1")


def test_results_of_an_old_collection_are_ignored(monkeypatch):
	doc, _levels = bookDoc(chapters=2)
	instance, runner = startMode(monkeypatch, doc)
	instance.modified()
	runner.finish(doc)
	assert "headings" not in instance._items


def test_a_failed_background_collection_falls_back(monkeypatch):
	doc, _levels = bookDoc(chapters=2)
	instance, runner = startMode(monkeypatch, doc)
	press(instance, ord("O"))
	job, done = runner.jobs.pop(0)
	done(None, OSError("no Word"))
	# The waiting key ran again and collected the normal way.
	assert nvdaStubs.spoken[-1].startswith("Level 1: Chapter 1")
	assert "headings" in instance._noBackground


def test_background_thread_hands_plain_results_to_the_main_thread(monkeypatch):
	results = []
	monkeypatch.setattr(wordCom, "_runJob", lambda hwnd, job: job(None))
	thread = wordCom.runInBackground(
		1, lambda ctx: [1, "two"], lambda result, error: results.append((result, error)),
	)
	thread.join(5)
	assert results == [([1, "two"], None)]

	def failing(ctx):
		raise ValueError("Word is gone")

	thread = wordCom.runInBackground(1, failing, lambda result, error: results.append((result, error)))
	thread.join(5)
	result, error = results[-1]
	assert result is None and isinstance(error, RuntimeError) and "Word is gone" in str(error)
