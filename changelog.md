# Changelog

## 1.1.3

* Fixed: navigation mode was silent in NVDA's on-demand speech mode (reported by the owner on NVDA 2026.3). In that mode NVDA speaks only while a command marked speakOnDemand is running, but many answers of the add-on are spoken a moment after the command returns: items collected in the background, the item chosen in the list, AI answers, the result of an action. Answers to the user's own commands now go through one function that allows speech for that message and restores the speech mode at once. Speech mode off and beeps are respected.
* The script decorator is now the outermost decorator of the add-on's commands, as in NVDA itself.

## 1.1.2

Compatibility with current and future NVDA versions (checked against NVDA 2026.1, 2026.2 and 2026.3).

* The add-on uses no NVDA name that NVDA 2026.1 removed or that 2026.2 and 2026.3 deprecated, and no private NVDA name. A test now checks this on every change.
* Speech on-demand mode: the navigation mode keys, the mode toggle and the AI setup command speak their result in NVDA's on-demand speech mode too.
* Dialogs are shown with NVDA's modal dialog helper when it is available, so NVDA knows a dialog is open: it warns about actions blocked by the dialog and does not exit underneath it.
* NVDA+Control+Shift+F8 (AI setup) is blocked on secure screens and while an NVDA dialog is open; NVDA+Shift+F8 is blocked on secure screens.
* AI error messages written to the NVDA log are logged with NVDA's secret masking (NVDA 2026.2 and later).
* API key encryption uses its own handles to the Windows libraries instead of changing the shared ones that NVDA and other add-ons use. Stored keys are never rewritten on secure screens.
* NVDA features that differ between versions are in one module (nvdaCompat), so a future NVDA change needs only one place updated.
* Last tested NVDA version: 2026.3.

## 1.1.1

Smooth navigation in long documents, especially headings.

* Why it was slow: every call from NVDA into Word goes between programs and waits until Word is free, and Word is often busy with a long document (pagination, spelling). Headings asked every style of the document and then every heading paragraph for its details, several calls each, all on NVDA's main thread, so NVDA and Word froze on the first move.
* Headings are now found with Word's search by outline level (levels 1 to 9). Each match is a run of headings next to each other, and their positions and text are read from the match in one go, so there are a handful of calls instead of thousands. If Word cannot search by outline level, the heading styles are searched instead.
* Headings, spelling errors, grammar issues and the word list check are collected in a background thread with its own connection to Word. NVDA keeps speaking and reading keys; the key you pressed runs as soon as the list is ready, and pressing it again does not start a second search.
* Headings start collecting as soon as navigation mode starts, so they are usually ready when you press O.
* Items keep the text read while collecting: speaking an item and opening the list (Space) no longer ask Word for each item. Word objects are only made for the item you move to.
* Spelling and grammar errors take their word and context from the text already read, instead of one extra call each.

## 1.1.0

Support for documents in any language, following the NVDA Add-on Store review.

* Documentation: a "Language support" section at the start of both readmes and the Store description says what works with any language and which extras are for Thai users. New sections on translating the add-on and on working with other Office add-ons.
* Language check (L): finds text marked with the language of another writing system for Latin, Thai, Lao, Khmer, Burmese, Arabic, Hebrew, Cyrillic, Greek, Devanagari, Bengali, Gurmukhi, Gujarati, Tamil, Telugu, Kannada, Malayalam, Sinhala, Georgian, Armenian and Ethiopic. Fixing gives each word the language of its script. New setting "Languages I write in" chooses the language for each script (for example Ukrainian or Persian).
* Numbers and dates (Y, was Thai tools): change 0-9 to and from Thai, Lao, Khmer, Burmese, Arabic-Indic, Persian, Devanagari, Bengali, Gurmukhi, Gujarati, Tamil, Telugu, Kannada and Malayalam digits. The menu only offers what the text needs. Buddhist era years stay for Thai.
* Word list check (Z, was Thai word check): commonly misspelled words in any language. A starter English list is bundled next to the Thai one; whole words only for languages written with spaces, and capitalised forms are found. New action to edit my own list, which is reloaded as soon as it changes. The Thai word list part and its update question only appear for documents with Thai.
* AI: answers in the language of the text, or in a language chosen in the settings (more than 50). Translation to NVDA's language, English or any other language. Proofreading, formal rewriting and the consistency check are no longer limited to Thai and English.
* Formats (J): new APA 7, MLA 9 and Harvard formats, with italic headings where the style asks for them and the paper size kept. Thai fonts and Thai justification are only used when the text has Thai, so fonts for Arabic, Hebrew or Hindi are not replaced.
* More unclear link texts in French, German, Spanish and Italian.

## 1.0.2

* Long documents no longer freeze NVDA. Every search for items stops at a time limit (setting "Longest search time in seconds", 10 by default) and reports how many it found so far.
* Spelling and grammar errors are asked from Word part by part (about 20,000 characters at a time) instead of for the whole document at once.
* Language problems, empty paragraphs used for spacing and skipped heading levels are found with Word's own search instead of reading every paragraph.
* The Thai word check reads the text in large parts instead of paragraph by paragraph.
* Comments, notes, tracked changes, tables, links, bookmarks, fields and pictures are read with the collection's enumerator, which stays fast in long collections.
* Left and right arrows only say the number of items when Word can count them quickly; spelling, grammar and other slow types are searched when you move to an item.

## 1.0.1

* Headings (O) are collected with Word's search by heading style, which is much faster in long documents. Before, Word could stop responding and the add-on reported "Word did not respond, please try again".
* Custom paragraph styles with an outline level are found as headings too. Looking for headings never takes more than a few seconds.

## 1.0.0

* First public release, for the NVDA Add-on Store.
* The weekly check for new Thai word lists is off until the user allows it; the add-on asks once, the first time the Thai word check (Z) is used.
* Newest PyThaiNLP word list; project and source addresses; privacy section in the documentation.

## 0.10.0 (internal)

* Offline Thai word check (Z): commonly misspelled words with the right form, and words not in the word list with suggestions or the completed word.
* Open word lists: PyThaiNLP (CC0, included) and the LibreOffice NECTEC dictionary (LGPL, optional download); my words, my misspellings and an organization list from a web address.
* Weekly check for new word lists with a notice, NVDA Tools menu item, optional automatic download; downloads are checked before use.
* Look up a word on the Royal Institute dictionary website.

## 0.9.0 (internal)

Stability (0.6)
* API keys are encrypted with Windows DPAPI for the current user; keys saved by earlier versions are encrypted on start.
* Modern comments in Microsoft 365: when Word refuses a reply or an edit, the text is copied and the comment is opened in Word.
* "Collecting..." is spoken while long lists such as spelling errors are gathered.
* Unit tests (pytest, 50+ tests with a fake Word object model) run on GitHub Actions.

Structure (0.7)
* New element types: headings (O), tables (U), links (K), bookmarks (B), fields (D), cross-references (X) and citations (I), each with actions.
* Insert cross-references and citations, add sources, insert or update the bibliography, change the citation style.

Accessibility (0.8)
* Accessibility checker (A) with a fix for each problem.
* Pictures (M): edit alternative text, let AI describe the picture, mark as decorative.
* Language problems (L): find and fix Thai and English text marked with the wrong language.
* AI services accept pictures (Gemini, Claude, OpenAI, OpenAI compatible and Ollama vision models).

Tools (0.9)
* AI tools (V): summaries, rewriting, translation, comment summary, consistency check, shown next to the original.
* Thai tools (Y): Thai and Arabic digits, Buddhist and Christian era years.

## 0.5.1 (internal)

* Author changed to Peera Pilarit.
* Full list of main features in the add-on description shown in the Add-on Store and the installation dialog.

## 0.5.0 (internal)

* Format the document with AI (J in navigation mode): 10 formats including Thai official letter, memo,
  announcement, business and general letters, report, article, academic paper, meeting minutes and an accessible format.
  AI recommends a format and decides the role of each paragraph; the words are not changed.
  A preview lets you correct every role before formatting, and Control+Z undoes it in one step.

## 0.4.0 (internal)

* Paid AI services: Anthropic Claude and OpenAI, besides Google Gemini (free or paid), OpenAI compatible services and Ollama.
* Every service can choose its model automatically, with a Find models button to pick one, and moves to another model when one is busy.
* Each service keeps its own API key.

## 0.3.3 (internal)

* When the AI service is busy (error 500, 502, 503, 504) the request is tried again after 2 and 5 seconds.
* With automatic model choice, a busy or out-of-quota Gemini model is replaced by the next best model the key can use.

## 0.3.2 (internal)

* Fixed error 404 with Google Gemini: when the model field is empty, the add-on asks Google which models the key can use and picks the newest Flash model. It chooses again if that model is retired.
* Works with the new Google keys that start with AQ. A clear message is given if Google does not accept that kind of key for the account.

## 0.3.1 (internal)

* Fixed: "Paste key from clipboard and test" now tests the key typed in the field when the clipboard has no key.
* API keys are no longer required to start with AIza; spaces, line breaks and quotes copied with a key are removed.

## 0.3.0 (internal)

* AI setup dialog (NVDA+Control+Shift+F8, also in the settings): opens the free Google AI Studio key page,
  picks up the copied key from the clipboard, tests and saves it. Opens by itself when the key is missing or rejected.
* Ollama discovery: finds Ollama on this computer and lists its installed models.

## 0.2.1 (internal)

* Fixed: NVDA+Shift+F8 reported "Move the focus to the document text first" in Word documents.
  The Word document window is now found reliably.

## 0.2.0 (internal)

* Navigation mode key changed to NVDA+Shift+F8.
* Optional AI suggestions (Google Gemini free tier, OpenAI compatible services, or Ollama offline):
  W checks the current paragraph, Shift+W the text selected before the mode started,
  AI suggestions for a misspelled word, and AI drafts of comment replies.
  Nothing changes until the user chooses a suggestion.

## 0.1.0 (internal)

* Document navigation mode on NVDA+Shift+F8 for Microsoft Word.
* Spelling errors, grammar issues, comments, footnotes, endnotes and tracked changes:
  move with letters (Shift for previous), arrows, Home and End.
* Item list with separate detail fields and copy buttons.
* Actions: replace misspelled words, reply to, edit, resolve and delete comments,
  edit, insert, delete and convert notes, accept and reject revisions.
* Track Changes status and toggle, note at caret, position and document summary.
* Thai translation.
