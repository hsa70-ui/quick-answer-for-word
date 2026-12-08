# Quick Answer for Word

Put the cursor in a question in a Word document, press a shortcut, and the answer is written directly below it. No side pane, no chat window, no copy and paste. Answers come from Claude, through the Claude Code sign-in on your own PC.

- Works on plain text, headings, list items and table cells.
- Nothing appears in the document while it works; a small dot in the corner of the screen shows progress.
- Answers follow your own source files (drop PDFs, Word files and notes into the `sources` folder) and your own style instructions.

Windows and desktop Word only.

## What you need

- Windows 10 or 11, with a Windows account that is an administrator (the usual case on a personal PC).
- Desktop Word from Microsoft 365. Tested on version 16.0.20625.
- [Node.js](https://nodejs.org) 20.12 or newer.
- A Claude subscription (Pro or Max) that you can sign in to through Claude Code.

## Install

**Get the files.** Either clone the repository:

```powershell
git clone https://github.com/hsa70-ui/quick-answer-for-word.git
```

or use GitHub's green Code button → Download ZIP and unzip it. Put the folder somewhere it can stay (for example `Documents`), because it must not be moved after setup.

**Easiest: let Claude Code do the rest.** Open the folder in Claude Code and say:

> Set this up for me.

[CLAUDE.md](CLAUDE.md) tells it exactly what to do, what to check and which few clicks it needs from you.

**Or run the setup script yourself**, from this folder in PowerShell:

```powershell
powershell -NoProfile -ExecutionPolicy RemoteSigned -File setup.ps1
```

The script is safe to run again. It installs the packages, creates and trusts a certificate for `https://localhost` (Windows asks once; choose Yes), registers the add-in with Word, checks your Claude sign-in, and starts the helper. If you are not signed in to Claude, it prints the command to run; that opens your browser so you can sign in with your own account.

**Then four steps in Word**, which cannot be scripted:

1. Close every Word window and open Word again.
2. Home tab → Add-ins → More Add-ins → SHARED FOLDER → Quick Answer → Add. An **Answer** button appears on the Home tab.
3. Right-click the Answer button → Add to Quick Access Toolbar. Press Alt to see its number. Alt plus that number is your shortcut (Alt+5 on a default toolbar).
4. Type a question, leave the cursor in it, and click Answer. The answer appears in about 10 seconds.

## Using it

- **Trigger:** the Alt+number shortcut, the Answer button on the Home tab, or right-click → Answer this question (ordinary text only; Word does not show add-in items on the right-click menu of headings, lists or tables).
- **What is sent:** the selected text, or the paragraph the cursor is in if nothing is selected. It does not read the rest of the document.
- **Case studies and passages:** select the passage and its question together. Several questions in one selection are answered in order.
- **Several at once:** you can trigger a few questions one after another; each answer lands under its own question.
- **If it fails:** the corner dot turns red for a few seconds and the document is left unchanged.

## Your sources folder

Whatever is in the `sources` folder is the source of truth for answers.

- Drop in PDF, Word (`.docx`), PowerPoint (`.pptx`), Excel (`.xlsx`), text (`.txt`, `.md`, `.csv`) or web page files. Sub-folders are fine.
- A new, changed or removed file takes effect on the next question. Nothing to convert or restart.
- Where the files cover a question, the answer follows them, including their definitions and wording. General knowledge is used only for what they do not cover.
- Up to roughly 45,000 words is sent in full. Beyond that, each answer gets the passages that best match the question.
- Not read: old `.doc`/`.ppt`/`.xls` files, pictures and scanned PDFs.

## Shaping the answers

Each folder under `subjects` is a subject with `instructions.md` (length, structure, tone), an optional `knowledge` folder of `.md`/`.txt` notes, and `subject.json` (a description used to pick the subject for a question). Edits apply within a second. `_default` is used when no other subject fits. Copy `example-economics` to make your own, or delete it if you only need one style.

## What it puts on your PC

| What | Where | Why |
|---|---|---|
| A helper program | This folder; listens on `https://localhost:3000`, this computer only | Receives the question from Word and asks Claude |
| A certificate for `https://localhost` | Your Windows account's trusted certificates | Word refuses add-ins that are not served over trusted HTTPS |
| A catalog entry for Word | `HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs` | Tells Word where the add-in is |
| A Startup shortcut | Your Startup folder | Starts the helper when you sign in |
| A log | `data\helper.log` | Shows what happened; never contains question or answer text |

To remove all of it: `powershell -NoProfile -ExecutionPolicy RemoteSigned -File uninstall.ps1`, then delete the folder.

## Things to know before you rely on it

- **It uses your Claude plan.** Every answer counts against your subscription's usage limits, shared with your normal Claude use. Source files are sent with every question, so large sources use more. Each answer's token counts are in `data\helper.log`. No chat is saved in your Claude history.
- **Your own account only.** This is a personal tool that runs on your own Claude sign-in. Anthropic's terms do not allow offering Claude subscription sign-ins as part of a product for other people. If you want to provide this to others as a service, use the API-key mode (`PROVIDER=api` in `.env`), which has not been run against the live API yet.
- **What leaves your PC:** the question text and your source and subject files go to Anthropic through your Claude account, as they would if you pasted them into Claude. Nothing else is sent anywhere.
- **Hidden reference in saved documents.** Word writes a hidden add-in entry into any document the add-in was used in. It contains this folder's path, which includes your Windows user name. The helper removes it automatically a few seconds after you close the document in Word. Close a document before you send it to anyone.
- **Do not move or rename this folder** after setup. Word finds the add-in by its path. If you must move it, run `uninstall.ps1` first and `setup.ps1` again afterwards.
- **Narrow Word windows** hide Quick Access Toolbar icons that do not fit, and the Alt+number shortcut stops working until the window is wider.
- **Maths** is written as plain text with Unicode symbols, not as Word equations.

## When something is wrong

| Symptom | What to do |
|---|---|
| No Answer button | Home → Add-ins → More Add-ins → SHARED FOLDER → Quick Answer → Add. If there is no SHARED FOLDER tab, restart Word; if still none, run `setup.ps1` again. |
| Nothing happens, no dot | The helper is not running: `npm run helper:start`, then look at `data\helper.log`. |
| Red dot | Hover it for the reason. Usually the Claude sign-in has expired or a usage limit was reached. |
| "Error loading add-ins" after an update | Word removes the button when the add-in's manifest version changes. Add it again from SHARED FOLDER. |
| Answer in the wrong style | Edit `subjects\_default\instructions.md`. |

Useful commands, run from this folder:

| Command | What it does |
|---|---|
| `npm run helper:status` | Is the helper running, and does it start at sign-in |
| `npm run helper:start` / `npm run helper:stop` | Start or stop it |
| `npm test` | Run the helper's automated tests |

More detail, including everything that was tested and what was not, is in [docs/NOTES.md](docs/NOTES.md).
