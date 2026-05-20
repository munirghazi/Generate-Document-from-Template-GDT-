# Generate Document from Template (GDT)

[![Build & Release](https://github.com/munirghazi/Generate-Document-from-Template-GDT-/actions/workflows/build-and-release.yml/badge.svg)](https://github.com/munirghazi/Generate-Document-from-Template-GDT-/actions/workflows/build-and-release.yml)
[![Latest release](https://img.shields.io/github/v/release/munirghazi/Generate-Document-from-Template-GDT-?include_prereleases&sort=semver)](https://github.com/munirghazi/Generate-Document-from-Template-GDT-/releases/latest)
[![Downloads](https://img.shields.io/github/downloads/munirghazi/Generate-Document-from-Template-GDT-/total)](https://github.com/munirghazi/Generate-Document-from-Template-GDT-/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

A small Windows tool that takes a **template Word document** (containing your
letterhead + logo) and applies it to a **batch of ~200 Word documents** at once,
producing branded `.docx` files (and optionally `.pdf`s).

The tool drives Microsoft Word in the background (via COM), so the output is
visually identical to what Word itself produces – images, fonts, headers,
footers and page setup are all preserved.

---

## Requirements

- Windows 10 / 11
- Microsoft Word installed (any modern version, 2016+)
- Python 3.10 or newer ([python.org](https://www.python.org/downloads/) — make
  sure to tick *"Add python.exe to PATH"* during install)

That's it. The launcher will create a local virtual environment and install
everything else for you.

---

## Quick start

1. Double-click **`run.bat`**.
   The first run will:
   - create a `.venv` folder next to the script,
   - install `pywin32`,
   - then launch the GUI.

2. In the GUI:
   1. **Template** — pick the `.docx` that contains your letterhead and logo
      (typically as a Word *Header* / *Footer*).
   2. **Source documents** — *Add files…* or *Add folder…* to queue all the
      documents you want branded.
   3. **Output folder** — where the new files will be written.
      (Defaults to `GDT_Output` next to the template.)
   4. Tick **Also export PDF** if you want PDFs as well.
   5. Click **Run**.

The status bar, progress bar and log area show progress per document. A success
or summary dialog appears when finished.

---

## Two merge modes

The **Mode** option in the *Options* section lets you choose how the template
is applied:

### 1. Header / Footer mode  *(default — recommended for letterheads)*

- Keeps **the source document's body content** completely intact.
- Replaces each source document's **Word header and footer** with the
  template's header and footer (this is where the logo and letterhead live in
  most corporate templates).
- Optionally also copies the **page margins, page size, and orientation** from
  the template (controlled by the *Apply page margins from template* checkbox).

Use this when your template looks like:

```
┌──────────────────────────────────┐
│ [LOGO]   Company Name Header     │  <-- in Word Header (top margin)
├──────────────────────────────────┤
│                                  │
│        (body is empty)           │
│                                  │
├──────────────────────────────────┤
│  Address | Phone | Web           │  <-- in Word Footer
└──────────────────────────────────┘
```

### 2. Body mode

- Opens the **template as the base document**.
- Inserts the source document's content **after the template's body content**.
- Useful if your letterhead is sitting at the **top of page 1's body** (not in
  the Word Header area).

> **Tip:** the cleanest, most reliable result is achieved by putting your
> letterhead and logo in the Word *Header* / *Footer* and using *Header/Footer
> mode*. That way the branding appears on **every page** of every output
> document automatically.

---

## Other options

| Option                              | What it does                                                                                                            |
| ----------------------------------- | ----------------------------------------------------------------------------------------------------------------------- |
| **Apply page margins from template** | Copies top/bottom/left/right margins, header/footer distance, page size and orientation from the template.             |
| **Also export PDF**                  | After saving the `.docx`, also exports a `.pdf` next to it.                                                             |
| **Overwrite existing files**         | If unticked, any source whose output already exists is skipped (reported in the log).                                  |
| **Filename suffix**                  | Appended to each output filename. e.g. with suffix `_branded`, `report.docx` becomes `report_branded.docx`.            |

---

## Output

For each source document `report.docx`, you get:

- `<output>/report.docx`             — branded Word file
- `<output>/report.pdf`              — PDF version (only if *Also export PDF*)

If you set a suffix (e.g. `_branded`) the names become `report_branded.docx`
and `report_branded.pdf`.

---

## Manual install (without `run.bat`)

```powershell
cd "C:\Users\asus\Generate Document from Template(GDT)"
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python gdt.py
```

---

## Build a standalone `.exe` (no Python needed on target PC)

If you want to give the tool to someone who does **not** have Python
installed, you can package everything into a single `GDT.exe` file:

1. Double-click **`build_exe.bat`**.
2. Wait 1–2 minutes while PyInstaller bundles Python + dependencies.
3. The result lives in **`dist\GDT.exe`** — copy it anywhere.

> Microsoft Word still needs to be installed on whatever machine runs the
> `.exe` — the tool drives Word in the background to produce identical
> output.

The first launch of `GDT.exe` may take a few seconds while it extracts
itself to a temp folder. Subsequent launches are fast.

---

## Troubleshooting

- **"Word not installed" / COM errors** — Microsoft Word must be installed and
  activated. Word Online / Office for the web is not enough.
- **`pywin32` import errors right after install** — close the GUI and run
  `python -m pywin32_postinstall -install` once from inside the virtual
  environment.
- **A document fails with a permissions error** — make sure the file is not
  open in Word, and that the output folder is writable.
- **My letterhead is in the body, not the header** — switch to *Body mode* in
  the Options section.

---

## Project files

| File              | Purpose                                                                                |
| ----------------- | -------------------------------------------------------------------------------------- |
| `gdt.py`          | Tkinter GUI – pick template, documents, output folder, options, run, view progress.   |
| `merger.py`       | Core batch logic that drives Word via COM (header/footer copy, body insert, PDF export). |
| `requirements.txt`| Python dependencies (`pywin32`).                                                       |
| `run.bat`         | One-click Windows launcher: creates venv, installs deps, starts GUI.                   |
| `build_exe.bat`   | Packages everything into a single `dist\GDT.exe` (PyInstaller, onefile).               |
| `README.md`       | This file.                                                                             |
