# QCAA Word Count Tool

A Microsoft Word add-in that applies QCAA inclusion and exclusion rules to a
student response and reports an adjusted word count, then offers optional
verification copies showing exactly what was excluded and why.

Made by **Edward Carroll and DeepSeek AI**

Windows only - Word for Mac and Word Online are not supported (no `.bat`
installer, and the update check uses Windows networking components).

## For teachers: install

1. Download `QCAA Word Count Tool.zip` from
   [Releases](../../releases/latest).
2. Unzip it (keep the `.bat` and the `.dotm` together).
3. Close Word completely.
4. Double-click `Install QCAA Word Count Tool.bat`.
5. Start Word - a **QCAA** tab appears with **QCAA Word Count** and
   **Check for updates**.

Full instructions, including installing from the `.dotm` alone and
troubleshooting, are in [dist/README.txt](dist/README.txt).

## What it does

- Counts body text, headings, tables, quotations, footnotes, abbreviations,
  units and chemical formulas.
- Excludes title pages, contents pages, abstracts, captions and other visual
  element labels, raw data in tables, numbers/symbols/equations, bibliographies,
  appendices, page numbers and in-text citations.
- Shows the document's own stated word count beside the detected one, Word's
  standard count, and a "worst case" count that adds back the arguable items.
- Produces highlighted, deleted-log, combined and excess-word copies for
  moderation or appeals.

The accepted count/exclusion table is in [dist/README.txt](dist/README.txt);
that file is the reference for every rule change.

## Updates

**QCAA > Check for updates** compares the installed template with
`version.json` in this repository and offers the download page if a newer
version exists. Nothing is installed automatically. Releasing a new version
means raising `QCAA_TOOL_VERSION` in `src/QCAA_Word_Count.bas` and `version` in
`version.json` to the same number - see [GITHUB_SETUP.md](GITHUB_SETUP.md).

## Repository layout

| Path | Contents |
|---|---|
| `dist/` | Ready-to-use template, installer and teacher README |
| `src/` | The two VBA modules that make up the add-in |
| `scripts/` | Build: import modules, save as `.dotm`, inject the ribbon |
| `tests/` | Regression cases, edge-case documents, probes, lint |
| `version.json` | Version number and download URL read by the update check |

## Building from source

Requires Word and PowerShell.

```powershell
powershell -ExecutionPolicy Bypass -File scripts\build_dotm.ps1
python scripts\package_dotm.py
```

The first script imports both modules into a blank document and saves it as a
macro-enabled template; the second injects `customUI/customUI.xml` (the QCAA
ribbon tab) and repacks the file. Copy the result over
`%APPDATA%\Microsoft\Word\STARTUP\QCAA Word Count Tool.dotm` with Word closed.

Tests: `python tests\lint_bas.py` for style, `tests\run_cases.ps1` for the ten
regression cases.
