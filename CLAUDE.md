# Instructions for Claude Code

This repository is **Quick Answer for Word**: a Word add-in plus a small local helper. The person puts the cursor in a question in Word, triggers the add-in, and the answer is written below the question. Answers are generated through the Claude Code sign-in on this PC.

The person who cloned this is usually not a developer. When they say "set this up", "install this" or similar, do the whole job below and ask them only for the things marked **needs the person**. When they ask to test it, use the checklist under "End-to-end test" and report results in the table format given there.

Windows only. Use PowerShell for the commands here, not Git Bash: `curl` in Git Bash rejects the localhost certificate, PowerShell's `Invoke-WebRequest` accepts it.

## How it fits together

```
Word (desktop)                         this PC only
  add-in: addin/commands.js   --->   helper: server/  (https://localhost:3000)
  ribbon button, right-click,          picks a subject, adds source files,
  Quick Access Toolbar shortcut        asks Claude through the Claude Code sign-in
          ^                                      |
          +----------- answer as HTML -----------+
```

- `addin/` — the add-in. `manifest.xml` declares the Home-tab button and the right-click item; `commands.js` reads the question, marks the place with a hidden bookmark, calls the helper, writes the answer and removes the bookmark.
- `server/` — the helper (Node, Express, ESM). `app.js` routes, `prompt.js` prompt, `providers/subscription.js` calls Claude through `@anthropic-ai/claude-agent-sdk` using the machine's Claude Code sign-in, `sources.js` reads the `sources` folder, `docCleaner.js` strips the add-in's hidden reference from closed documents, `indicator/` draws the corner dot.
- `subjects/` — style instructions and notes per subject. `sources/` — the person's own source files (PDF, Word, text...).
- `catalog/` — a copy of the manifest that Word installs from (created by setup).
- `tools/` — hidden launcher and start/stop/auto-start script. `data/` — log and caches (not in Git).
- `docs/NOTES.md` — the author's detailed notes and test results. Read it when something behaves oddly.

## Setting it up

### 1. Run the setup script

```powershell
powershell -NoProfile -ExecutionPolicy RemoteSigned -File setup.ps1
```

It is idempotent. It checks Node (20.12+) and Word, runs `npm install`, installs the localhost certificate, registers the catalog with Word, checks the Claude sign-in, installs the sign-in shortcut and starts the helper. Exit code 0 means everything it can do is done; 2 means it printed problems to fix.

Things in that run that **need the person**:

- **Certificate prompt.** Windows shows "Do you want to install this certificate?" for *Developer CA for Microsoft Office Add-ins*. They must click Yes. Tell them before you run the script. Do not try to click it for them.
- **Node.js missing.** Ask them to install the LTS version from https://nodejs.org, then rerun.
- **Claude sign-in.** If the script says they are not signed in, give them the command it prints (`...\claude.exe auth login`). It opens their browser; they sign in with their own Claude account. Never ask for, type or handle their password or any token. Rerun the script afterwards.

If the script reports that the catalog address is not reachable, their Windows account is not an administrator. The fix is in the script's message (share the `catalog` folder and set `QA_CATALOG_UNC`); creating a share needs the person's approval.

### 2. Check the helper without Word

```powershell
(Invoke-WebRequest https://localhost:3000/api/health -UseBasicParsing).Content
$body = @{ question = 'What is opportunity cost? One sentence.'; subject = $null; requestId = [guid]::NewGuid().ToString() } | ConvertTo-Json
(Invoke-WebRequest https://localhost:3000/api/answer -Method Post -ContentType 'application/json' -Body $body -UseBasicParsing -TimeoutSec 120).Content
Get-Content data\helper.log -Tail 15
```

A real answer in the second response means the Claude sign-in works. The log line for it looks like `[answer] ... outcome=ok sources=0/0 tokens_in=... tokens_out=...`.

### 3. The steps in Word (**need the person**, or computer use if you have it)

1. Close every Word window, then open Word. Word reads the catalog list only at start.
2. Home tab → Add-ins → More Add-ins → SHARED FOLDER → Quick Answer → Add. An **Answer** button appears at the right of the Home tab.
3. Right-click the Answer button → Add to Quick Access Toolbar. Press Alt: the number shown on the new icon, with Alt, is the keyboard shortcut (Alt+5 on a default toolbar).
4. Open `test\sample-questions.docx`, put the cursor in a question, click Answer.

If you drive Word yourself with computer use: only ever work in `test\sample-questions.docx` or a copy of it, never in the person's own documents; never close Word while a document of theirs is open; and check that another window is not covering the point you click (see "Things that will bite you").

### 4. Confirm

- `npm run helper:status` → "Running." and "Starts automatically at sign-in: yes".
- `data\helper.log` shows `[addin] Quick Answer: runtime loaded ...` and `#1 invoked ... outcome=answered:...` after the first use in Word.

## End-to-end test

Run through this when asked to test, and report each line as pass / fail / not tried, with what you saw.

| # | Check | How | Expected |
|---|---|---|---|
| 1 | Setup from a clean clone | `setup.ps1` | exit code 0, or only problems that need the person |
| 2 | Helper alone | the `/api/answer` request above | real answer, `outcome=ok` in the log |
| 3 | Button appears | Word steps 1–2 | Answer button on the Home tab |
| 4 | Plain question | cursor in a normal paragraph → Answer | answer directly below, in the body font |
| 5 | Heading question | the heading in the sample file | answer below in body font, not heading style |
| 6 | Table cell | each question cell in the sample table | answer under the question **in the same cell**; neighbouring cells unchanged |
| 7 | Table-style answer | "Compare ... in a table" question | bordered table, no stray blank line after it |
| 8 | Right-click | right-click plain text | "Answer this question" is in the menu (not offered on headings, lists, tables: Word limitation) |
| 9 | Shortcut | Alt+number after adding to the Quick Access Toolbar | same as clicking Answer, including as the first action after opening a document |
| 10 | Several at once | trigger three questions quickly | each answer under its own question |
| 11 | Selection with context | select a short case study plus its question | answer uses the case's details |
| 12 | Sources folder | drop a PDF or `.docx` with a made-up fact into `sources`, ask about it straight away | answer states the fact; log shows `[sources] added ...` and `sources=1/1` |
| 13 | Source removed | delete the file, ask again | answer no longer knows the fact |
| 14 | No traces while open | look at the document during and after an answer | no placeholder, no leftover marks |
| 15 | Hidden reference cleaned | answer something in a saved document, save, close it; wait 10 s | log shows `[cleaner] removed the add-in reference from ...`; the `.docx` (a zip) has no `word/webextensions/` entries |
| 16 | Failure is quiet | stop the helper, click Answer | nothing is written into the document |
| 17 | Auto-start | sign out of Windows and back in | `npm run helper:status` says Running without starting it |
| 18 | Automated tests | `npm test` and `node addin/tools/test-commands.cjs` | all pass |

For 15, inspect the file with PowerShell:

```powershell
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead('C:\path\to\file.docx'); @($z.Entries | Where-Object FullName -match 'webextension').Count; $z.Dispose()
```

## Things that will bite you

These were all found the hard way. `docs/NOTES.md` has the details.

- **Word only shows the add-in after it is added from SHARED FOLDER once**, and only reads the catalog list at start. Registry registration alone is not enough.
- **Changing `<Version>` in `addin/manifest.xml` makes Word remove the Answer button** (status bar may say "Error loading add-ins"). After any manifest change: bump the version, `npm run catalog`, restart Word, add it again from SHARED FOLDER. Avoid manifest changes unless they are needed. Changes to `commands.js` need no reinstall; reopen the document.
- **The add-in cannot have its own keyboard shortcut here.** Word registered nothing from an Office shortcuts file for this add-in and rejected `Office.actions.replaceShortcuts`. The Quick Access Toolbar's Alt+number is the keyboard route. In a narrow window the toolbar hides icons and the shortcut does nothing.
- **Right-click items appear on plain text only.** Word offers add-ins just one context menu (`ContextMenuText`).
- **A question that is the last paragraph of a table cell** needs the special handling in `createSlot` / `removeSentinel` in `commands.js`. A content control on a cell's last paragraph takes over the whole cell and would wipe the question. Do not simplify that code without testing in real Word.
- **Answer paragraphs are inserted as `<p class="MsoNormal" style="margin-...">`** so Word imports them as the document's Normal style. A bare `<p>` becomes "Normal (Web)" with different spacing.
- **Word writes a hidden add-in reference** (`word/webextensions/...`, containing this folder's path) into saved documents the add-in ran in. `server/docCleaner.js` removes it after Word closes the file. It never touches a file that is open.
- **The helper listens on 127.0.0.1 and ::1 only**, port 3000. The port is fixed in `addin/manifest.xml`; changing it means editing every URL there and reinstalling the add-in.
- **Do not move or rename the project folder after setup.** The catalog path in the registry and the Startup shortcut point at it. To move it: `uninstall.ps1`, move, `setup.ps1`, add again in Word.
- **If you use computer use on this PC:** the Claude desktop app's own window can sit on top of part of the screen and does not appear in your screenshots, so clicks there never reach Word. If a click on Word's ribbon does nothing, move the Word window to the left half of the screen and try again. Also check no other tool is driving the same Word window.
- **`AppData\Local` writes from a packaged app can be redirected** to a private copy that other programs cannot see. Keep project files in the project folder.

## Working on the code

- Tests: `npm test` (helper, 77 tests) and `node addin/tools/test-commands.cjs` (add-in logic, 25 checks). Both must pass before you call a change done. They do not replace trying it in Word: several real bugs were only visible there.
- The add-in has no console you can see. It posts one-line diagnostics to the helper, which writes them to `data\helper.log` with the prefix `[addin]`. They never include question or answer text; keep it that way.
- Do not log question text, answer text or full file paths anywhere.
- No assistant or vendor names in files under `addin/` or in anything inserted into a document: a check enforces this. The person's document must show nothing but the answer.
- To restart the helper after changing server code or `.env`: `npm run helper:stop`, then `npm run helper:start`. Subject and source files need no restart.
- To try the Word side without using a Claude plan: put `MOCK=1` in `.env` and restart the helper; it returns a canned answer.

## What must not be done

- Do not enter, request or store the person's Claude password, tokens or API keys. Sign-in happens in their browser.
- Do not edit, close or save the person's own Word documents. Use `test\sample-questions.docx`.
- Do not change the helper to listen beyond this computer, and do not expose it through a tunnel: anyone who can reach it can spend the person's Claude usage.
- Do not publish or pass on documents that still contain the hidden add-in reference; close them in Word first so the cleaner runs.
- This tool runs on the person's own Claude subscription for their own use. Do not turn it into a shared or hosted service on subscription sign-ins; Anthropic's terms do not allow that. A multi-user version must use the API-key provider (`PROVIDER=api`).
