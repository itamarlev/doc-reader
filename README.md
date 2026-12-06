# Doc Reader

A small, fast viewer and simple editor for Microsoft Word documents on Windows. Open a document, read it, select and copy text (Ctrl+C), and make simple edits. The clipboard gets both plain text and formatted HTML, with images included, and keeps them after the viewer is closed.

**Runs on:** Windows 10 or 11. Built with Python 3.12 and Qt (PySide6). The interface is in English or Hebrew.

## Supported files

| Extension | What you get |
|---|---|
| `.docx` `.docm` `.dotx` `.dotm` | Headings, bold/italic/underline, lists, tables, images, links; right-to-left paragraphs and tables shown as Word shows them |
| `.doc` `.dot` (Word 6.0/95 and 97–2003) | Text only, no formatting (Hebrew and other code pages supported) |
| `.rtf` | Text only, no formatting |

The app checks what a file actually contains, so an RTF or web page saved as `.doc` still opens. Password-protected documents get a clear message.

**Limits:** the viewer shows the document's content, not an exact page layout. Fonts, colours, page headers/footers, text boxes and some alignments aren't shown. A yellow bar at the top says when something was skipped.

## Features

- Open with **Ctrl+O**, drag and drop, *Open Recent*, or double-click a Word file once it's registered
- **Ctrl+C** copies the selection, **Ctrl+A** selects everything, and *Edit → Copy All Text* copies everything as plain text
- **Ctrl+F** finds text; F3 and Shift+F3 jump to the next and previous match
- **Ctrl +/−** or Ctrl+mouse wheel zooms, and **Ctrl+0** resets the zoom
- **Ctrl+P** prints, **F5** reloads the file
- Hebrew and Arabic paragraphs are laid out right-to-left automatically

## Editing

- **Ctrl+N** starts a new document. **Ctrl+E** (*File → Edit Document*) edits the open one.
- The formatting toolbar has: paragraph style (Normal, Heading 1–3), **bold / italic / underline** (Ctrl+B/I/U), font size, text colour, align left / centre / right / justify, right-to-left or left-to-right paragraph, bulleted and numbered lists.
- **Ctrl+S** saves, **Ctrl+Shift+S** saves a copy elsewhere. *File → Done Editing* goes back to reading. Closing or opening another file asks about unsaved changes.

**What saving changes:** only the paragraphs you changed are rewritten. Everything else in the file (other paragraphs, headers and footers, comments, page setup, images, macros) is kept byte for byte. Saving with no changes leaves the file exactly as it was.

**What can't be edited:** paragraphs with tracked changes, or fields that span several paragraphs (such as a table of contents), are shaded grey. They are kept exactly as they are, and saving refuses if one of them was changed. Images, equations, fields and similar objects show as pictures or grey labels: you can move or delete them, but not change them.

**Safety:** the file is written to a temporary file first and checked before it replaces the original. The first time you save over a file in a session, the previous version is copied to `%LOCALAPPDATA%\DocReader\backups` (*File → Open Backups Folder*). If another program changed the file since you opened it, you are asked before it is replaced. If Word has the file open, saving tells you to close it there or use Save As.

**Older formats:** `.doc`, `.rtf` and other text-only files are edited as a new `.docx` made from their text. The original is never changed.

## Hebrew

- **Interface language:** English is the default. The button at the right end of the menu bar (labelled *English* or *עברית*) or *Settings → Language / שפה* switches between English and עברית (menus, buttons, messages, right-to-left window). The app asks to restart to apply it. The menu item is labelled in both languages, so you can always switch back.
- **Keyboard button:** the far end of the editing toolbar shows the current keyboard language. Click it to switch to the next one (like Alt+Shift), or use its arrow to pick one. It only appears when Windows has more than one keyboard language installed.
- **Spell check:** misspelled Hebrew and English words get a red wavy underline while editing. Right-click one for suggestions, *Add to Dictionary* or *Ignore All*. Turn it on or off with the **abc✓** toolbar button or *Edit → Check Spelling While Typing*. It uses the spell checkers built into Windows; a language whose Windows spell checker isn't installed is skipped. *Add to Dictionary* goes into your Windows dictionary, which other apps share. The underlines are never saved into the document.

## Build & install

You need Windows and [Python 3.12](https://www.python.org/downloads/). Get the code and set up the packages once:

```powershell
git clone https://github.com/itamarlev/doc-reader.git
```

```powershell
cd doc-reader
```

```powershell
py -3.12 -m venv .venv
```

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
```

Then build and install:

```powershell
.\build.ps1
```

This builds `DocReader.exe` and installs it to `%LOCALAPPDATA%\Programs\DocReader`. It also adds a Start-menu shortcut and registers the app (for your user only, no admin needed) for all the extensions above. Run it again after pulling changes to update the installed copy; it closes a running Doc Reader first. `.\build.ps1 -NoInstall` only builds, into `dist\DocReader`.

### Make it the default for Word files

Windows doesn't let programs make themselves the default, so you do this step once:

- **Settings → Apps → Default apps → Doc Reader**: click each extension and choose Doc Reader. *Settings → Make Doc Reader open Word files…* in the app opens this page for you.
- **Or** right-click a `.docx` file → *Open with* → *Choose another app* → **Doc Reader** → **Always**. Repeat for `.doc` and the other types.

To undo the registration, choose *Settings → Stop opening Word files with Doc Reader*, or run `DocReader.exe --unregister`.

## Development

```powershell
.\.venv\Scripts\python.exe main.py [file]
```

```powershell
.\.venv\Scripts\python.exe tests\make_samples.py
```

```powershell
.\.venv\Scripts\python.exe tests\check_loaders.py
```

Code layout:

- `docreader/loaders.py` detects a file's format and converts it to HTML.
- `docreader/doc_binary.py` extracts text from Word 97–2003 files (follows the [MS-DOC] spec).
- `docreader/registration.py` handles the file-type registration (HKCU).
- `docreader/ooxml.py` reads Word styles and numbering (what formatting a paragraph or run really has).
- `docreader/docx_edit.py` maps a `.docx` to editable paragraphs and saves edits back, rewriting only changed paragraphs.
- `docreader/editor.py` is the editing widget and formatting toolbar.
- `docreader/safe_save.py` writes files safely (temporary file, check, backup, replace).
- `docreader/app.py` is the main window (PySide6).
- `docreader/i18n.py` has the interface texts: `tr()` and the Hebrew translations.
- `docreader/spellcheck.py` is spell checking through the Windows spell checker (COM, via `comtypes`).
- `docreader/keyboard.py` is the keyboard-language button (Windows keyboard layouts).

Packages: `requirements.txt` lists what the app needs (PySide6-Essentials, mammoth, olefile, striprtf, lxml, comtypes). `requirements-dev.txt` adds python-docx for the tests and PyInstaller for building.

Editing tests:

```powershell
.\.venv\Scripts\python.exe tests\ui_flow_check.py
```

```powershell
.\.venv\Scripts\python.exe tests\edit_features_check.py
```

```powershell
.\.venv\Scripts\python.exe tests\roundtrip_check.py tests\samples
```

Language and spelling tests (they also run the two editing tests in the Hebrew interface):

```powershell
.\.venv\Scripts\python.exe tests\language_spell_check.py
```
