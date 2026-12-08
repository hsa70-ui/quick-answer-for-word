# Development notes and test results

These are the author's working notes from building and testing Quick Answer on one Windows PC in December 2026. "This PC" below means that development PC. For setup and everyday use, read the main [README](../README.md); for how the pieces work and what was learned, read on.

## Status

| Part | State |
|---|---|
| Answer helper (local server) | Built. 77 automated tests pass. Real answers returned through the Pro sign-in on this PC. |
| Sources folder (part of the helper) | Built and checked with a real Word file, a real PDF and a text file. See "Your sources folder". |
| Document cleaner (part of the helper) | Built and checked end to end with Word on this PC. Removes the add-in's hidden reference from a document once Word has closed it. |
| Bottom-right indicator | Built and tested on this PC. It never took focus away from Word in testing. |
| Word add-in | Runs in Word on this PC. See "Test results" for what has and has not been checked. |

### Test results (real Word, 2026-12-07)

Checked and working:

- Right-click → **Answer this question** on ordinary text.
- The **Answer** button on the Home tab, on ordinary text, a heading, a numbered item, a bulleted item and table cells, including as the very first action after opening a document and three questions in quick succession.
- Question in a table cell: the answer goes under the question in the same cell, whether the question is the only text in the cell or has text after it. Neighbouring cells are untouched.
- Answer under a heading question uses the body font, not the heading font.
- Tables inside answers have borders and a bold header row, with no stray blank line after them.
- Paragraph spacing: every answer paragraph, including ones that start with bold text, is in the document's Normal style with the same spacing as the surrounding text.
- Nothing visible in the document while waiting, and no hidden markers left behind afterwards.
- Two or three questions at once; a repeat click on a question that is still being answered is ignored.
- Question deleted before the answer arrives: nothing is inserted.
- Failed request: the document is left untouched.
- Answers took 9 to 15 seconds.
- Permanent install: the Answer button and menu item are there when Word is opened the ordinary way, after a full Word restart.

Not working or not settled:

- **A document still holds a hidden add-in reference while it is open in Word.** The helper removes it only after you close the document (see "Hidden reference in saved documents"). A copy sent while the document is still open, or a document opened straight from OneDrive or SharePoint, keeps the reference.
- **The add-in cannot have its own keyboard shortcut in this setup.** Word registered nothing from the add-in's shortcut file (the add-in asked Word and got an empty list), and refused a shortcut set from the add-in itself. The shortcut file has been removed. The working keyboard route is Word's own Quick Access Toolbar shortcut, **Alt+5** (see "How to use it").

## How to use it

1. Start the helper (see below). It must be running whenever you want answers.
2. In Word, select a question, or just put the cursor in it.
3. Press **Alt+5**, or right-click and choose **Answer this question**, or click **Answer** at the right-hand end of the Home tab.
4. Keep working. A small blue dot appears in the bottom-right corner of the screen while the answer is being written. The answer then appears under the question in the question's font.

You can trigger several questions one after another; each answer lands under its own question. If a request fails, the dot turns red for about six seconds and the document is left unchanged. Right-click the question to try again.

**Alt+5.** The Answer button is on Word's Quick Access Toolbar (the small icons in the title bar), where Word gives each icon an Alt+number shortcut by position. It is the fifth icon, after AutoSave, Save, Undo and Redo, so it is Alt+5. Press Alt on its own to see the numbers. It works on headings, list items and table cells, and as the first action after opening a document. Checked on this PC, including after restarting Word.

- In a narrow Word window the toolbar hides the icons that do not fit, and Alt+5 does nothing until the window is wider.
- If you add or remove toolbar icons, the number changes. Press Alt to see the new one.
- If the icon is ever missing: right-click the Answer button on the Home tab and choose "Add to Quick Access Toolbar".

**Giving context (case studies, passages, data).** The add-in sends only what you select, or the paragraph the cursor is in if nothing is selected. It does not read the rest of the document. To have a case study used, select the case study and the question together, then trigger the answer. The answer goes under the last line of the selection. If the selection contains several questions they are answered in order in one block. A selection can be up to 40,000 characters (roughly 6,000 words).

**Headings, lists and tables.** Word does not show add-in items on the right-click menu of a heading, a numbered or bulleted item, or a table cell. This is a Word limitation. Use the **Answer** button on the Home tab for those.

## Hidden reference in saved documents

When the add-in has been used in a document and the document is saved, Word writes a hidden add-in entry into the file. It holds the add-in's id and the catalog folder path on this PC, which includes the Windows user name. Nothing is visible in the document and the entry does not mention Claude.

**The helper removes it automatically.** The add-in tells the helper which document it was used in. Once Word has closed that file, the helper removes the entry, within a few seconds. The log (`data\helper.log`) gets the line `[cleaner] removed the add-in reference from <file>`.

- It removes exactly what Word's own Inspect Document removes, and only Quick Answer's entry. Everything else in the file stays byte-for-byte the same. The file's modified time is kept; its created time changes to the time of cleaning.
- It never touches a file Word still has open, and only ever touches documents the add-in was used in.
- **Send a document only after closing it in Word**, with the helper running. If the helper was not running when you closed it, the document is cleaned the next time the helper starts.
- Documents opened straight from OneDrive or SharePoint (a web address, not a file on this PC) cannot be cleaned this way.
- If Word crashed while a document was open, Word's leftover lock file (`~$name.docx`) makes the helper treat it as still open. Open and close the document once in Word.
- To turn the cleaner off, set `DOC_CLEANER=0` in `.env`.

To remove the entry by hand while a document is open: File → Info → Check for Issues → Inspect Document → Inspect, then next to **Task Pane Add-ins** choose Remove All, and save. Using the add-in in that document again puts it back.

## Starting the helper

On this PC the helper starts by itself when you sign in to Windows, with no window. A shortcut named "Quick Answer helper" in your Startup folder does this. If the helper stops with an error it is started again, up to ten times.

Everything the helper reports goes to `data\helper.log`. The first lines after each start say whether your sign-in is working. 

Run these from the project folder:

| Command | What it does |
|---|---|
| `npm run helper:status` | Says whether it is running and whether it starts at sign-in |
| `npm run helper:start` | Starts it now, hidden |
| `npm run helper:stop` | Stops it |
| `npm run autostart` | Makes it start at sign-in (already done) |
| `npm run autostart:remove` | Removes the sign-in shortcut |
| `npm start` | Runs it in a visible window instead. Stop the hidden one first, or this fails because the port is in use. |

Restart it (`helper:stop`, then `helper:start`) after changing `.env`. Subject files need no restart.

## One-time setup on a PC

Already done on this PC on 2026-12-07, except where noted.

1. `npm install`
2. `npm run certs` creates a security certificate for `https://localhost` and adds it to this PC's trusted certificates. Word refuses to load add-ins without it.
3. Install the add-in in Word:
   - `npm run catalog` copies the manifest into the `catalog` folder.
   - That folder is registered as a trusted add-in catalog for your Windows account: a key under `HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs` whose `Url` is `\\localhost\C$\Users\<you>\Downloads\New Feature\catalog`. This goes through Windows' built-in `C$` share, so no new shared folder was created. Do not move or rename the project folder, or Word will lose the add-in.
   - In Word: Home → Add-ins → More Add-ins → SHARED FOLDER → Quick Answer → Add. This is needed once.

   From then on the Answer button is there however Word is opened.
4. Sign-in: the helper uses the Claude Code sign-in stored on this PC. If the helper says you are not signed in, or the sign-in has expired, run the command it prints. It looks like this:

   ```powershell
   & ".\node_modules\@anthropic-ai\claude-agent-sdk-win32-x64\claude.exe" auth login
   ```

To remove the add-in from Word: delete the key under `TrustedCatalogs` that points at the `catalog` folder, then restart Word.

`npm run sideload` and `npm run unsideload` are for development only. They load the add-in for a single Word session, straight from `addin/manifest.xml`.

**After changing `addin/manifest.xml`:** raise the `<Version>` number and run `npm run catalog`. Word notices the new version within a start or two, and when it does it removes the Answer button (the status bar may show "Error loading add-ins"). Add it again from SHARED FOLDER; the Alt+5 toolbar icon comes back with it. Changes to `commands.js` need no reinstall; reopen the document.

## Your sources folder

The `sources` folder in the project is the source of truth for answers. Put any material there that answers should be based on.

- **What you can drop in:** PDF, Word (`.docx`), PowerPoint (`.pptx`), Excel (`.xlsx`), text (`.txt`, `.md`, `.csv`) and web pages (`.html`). Sub-folders are fine. Nothing needs converting.
- **When it takes effect:** a new, changed or removed file is picked up before the next answer. The helper checks the folder every two seconds and once more when a question arrives. No restart.
- **How it is used:** the files are sent with every question, whatever the subject. The model is told to look there first, to follow the files' facts, figures, definitions, names and wording even where they differ from the standard version or from a subject's `knowledge/` notes, and to use general knowledge only for what the files do not cover.
- **Size:** up to about 60,000 tokens (roughly 45,000 words) is sent in full. Beyond that, each answer gets only the passages that best match the question's words. More material means more of your Pro allowance used per answer; `tokens_in` in `data\helper.log` shows it.
- **What is not read:** old Office formats (`.doc`, `.ppt`, `.xls`), pictures, and scanned PDFs (pages that are images). Save those as a PDF with selectable text or as `.docx`. The log says so when it skips a file.
- **Known gaps in what is extracted:** Word headers, footers, footnotes and list numbers; PowerPoint speaker notes and chart text; Excel dates (they come out as serial numbers). PDFs with columns or complex tables can come out jumbled.
- **Checking it:** `data\helper.log` has a `[sources]` line whenever a file is added, updated, removed or skipped, and each answer's line shows `sources=used/total`.
- **Checked on this PC with:** a Word-made `.docx` (including a table), a Word-made PDF and a text file. Each was used by an answer asked immediately after it was dropped in, an edit was picked up, and removing the files stopped them being used. PowerPoint, Excel and web-page files have only been tested with hand-built test files, and large files have not been tried.
- To turn it off, set `SOURCES=0` in `.env`. To change the size limit, set `SOURCES_BUDGET_TOKENS`.

## Training the answers

Answers are shaped by plain files in `subjects/`. Edits take effect within about a second; no restart is needed.

```
subjects/
  _default/
    subject.json        name and description
    instructions.md     how answers should read
  example-economics/
    subject.json
    instructions.md
    knowledge/          reference material (.md or .txt)
```

- **`instructions.md`** controls length, structure, tone and vocabulary. Be specific: word counts, required headings, phrases to use or avoid.
- **`knowledge/`** holds the material answers should be grounded in. Add one file per topic. Only `.md` and `.txt` files are read; For PDFs, Word files and anything you want used for every subject, use the `sources` folder instead (see "Your sources folder"). Every file in the chosen subject's folder is sent in full with every question (there is no search step), with the instruction to prefer its definitions, terms and examples over general knowledge and to fall back on general knowledge only where the material does not cover the question. To make a subject answer strictly from its material, say so in `instructions.md`.
- **`subject.json`** has a `description` the helper uses to decide which subject a question belongs to.
- To add a subject, copy `example-economics`, rename the folder, and edit the three parts.

When more than one subject exists, the helper spends about two extra seconds per question deciding which one applies. If you only work in one subject, delete `example-economics` and put everything in `_default`.

## Settings

Copy `.env.example` to `.env` and edit. The ones most likely to matter:

| Setting | Default | Meaning |
|---|---|---|
| `SUBSCRIPTION_MODEL` | `sonnet` | Model used for answers |
| `INDICATOR` | `1` | `0` turns the corner dot off |
| `MAX_PARALLEL` | `3` | Answers generated at the same time |
| `ANSWER_TIMEOUT_MS` | `90000` | Give up on an answer after this long |
| `DOC_CLEANER` | `1` | `0` stops the helper removing the hidden add-in reference from closed documents |
| `SOURCES` | `1` | `0` stops the helper using the `sources` folder |
| `SOURCES_BUDGET_TOKENS` | `60000` | How much source material is sent with one question before only the best-matching passages are used |
| `PROVIDER` | `subscription` | `api` uses an Anthropic API key instead; `mock` returns a canned answer for testing |

## Things to know

- **Usage limits.** Answers count against your Pro plan's limits, shared with your normal Claude use. When a limit is hit, requests fail (red dot) until it resets.
- **Where it shows up.** Each answer is a one-off request made through the Claude Code sign-in on this PC. It is not saved as a chat, so nothing appears in your claude.ai conversation list or in Claude Code's session history. The overall effect is visible in claude.ai under Settings → Usage, as part of your plan's usage. Per answer, `data\helper.log` has a line with `tokens_in` and `tokens_out`; reference material in `knowledge/` is sent with every question and counts towards `tokens_in`. The small extra request that picks the subject is not counted in that line.
- **Speed.** Answers took 7 to 14 seconds in Word, including about 2 seconds to pick the subject.
- **Maths** is written as plain text with Unicode symbols, not as Word equations.
- **Certificate.** The localhost certificate expires after a limited period. If Word stops loading the add-in, run `npm run certs` again.
- **API-key mode** exists in the code but has never been run against the real API.

## Troubleshooting

| Symptom | Likely cause |
|---|---|
| No **Answer this question** in the right-click menu on ordinary text | The add-in is not installed in Word. See the Home-tab row below. |
| "This add-in is no longer available" in a side pane | Word cannot find the add-in's manifest. Check the `catalog` folder still exists, then restart Word. |
| Nothing happens after clicking, no dot | The helper is not running. Run `npm run helper:start`, then check `data\helper.log`. |
| Red dot | Hover it for the reason. Common ones: sign-in expired, usage limit reached, timeout. |
| No **Answer this question** on a heading, list item or table cell | Word limitation. Use the **Answer** button on the Home tab. |
| No **Answer** button on the Home tab | Home → Add-ins → More Add-ins → SHARED FOLDER → Quick Answer → Add. If SHARED FOLDER is missing, the project folder was moved or the catalog key was removed. |
| Answer appears with odd formatting | Note the question's formatting (heading, list, table) and what the answer contained. |
| Need to see what the add-in did | `data\helper.log` has a line starting `[addin]` for each step. These lines never contain the question or the answer. |

## Layout

```
addin/      the Word add-in (manifest, commands.js)
catalog/    the copy of the manifest that Word installs from
sources/    drop your source files here; they come first for every answer
tools/      hidden launcher and start/stop/auto-start script for the helper
data/       the helper's log, the cleaner's list of documents, and converted copies of your source files
server/     the helper: routes, prompt building, providers, indicator
subjects/   your instructions and knowledge
test/       scratch Word document for manual testing
```

Run the automated tests with `npm test`, and the add-in's logic checks with `node addin/tools/test-commands.cjs`.
