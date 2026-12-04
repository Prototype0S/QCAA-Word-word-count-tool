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
`version.json` on the `main` branch and offers the download page if a newer
version exists. Nothing is installed automatically.

The check reads the file through GitHub's contents API, which is fresh within
about a minute, rather than `raw.githubusercontent.com`, which caches for five.
`version.json` is deliberately read from the branch and not from the release,
so **pushing that file is what tells every installed copy an update exists**.

## Releasing a new version

Three numbers have to agree, and one of them is not a file you can see in the
editor: the number the *template inside the release zip* reports about itself.
A release named 1.2.5 once shipped a zip containing the 1.2.4 build, so every
teacher "updated" to the version they already had and was told about 1.2.5
again on the next check. The scripts below exist to make that impossible.

Close Word first — every step needs the template unloaded.

1. Raise `QCAA_TOOL_VERSION` in `src/QCAA_Word_Count.bas` and `version` in
   `version.json` to the same number. Commit both.
2. Build, package, and check the result:

   ```powershell
   powershell -ExecutionPolicy Bypass -File scripts\release.ps1
   ```

   It refuses to run unless `src` and `version.json` are committed, then opens
   the built template in Word and verifies it reports the number in
   `version.json`, then verifies the zip contains that same template.
3. Create the release on GitHub for that version, attach
   `_build\release\QCAA Word Count Tool.zip`, and publish it. Do not push a
   `version.json` bump that teachers would act on yet.
4. Check what is actually published:

   ```powershell
   powershell -ExecutionPolicy Bypass -File scripts\verify_published.ps1
   ```

   It downloads the asset from the latest release, opens the template inside
   it, and fails unless that template reports the number in `version.json`. It
   also reports what `version.json` on `main` currently says, so you can see
   whether teachers have been told yet. A draft release is invisible to
   `releases/latest`, so it will fail — publish it properly.
5. Only when step 4 passes: commit `dist\`, push. Install the published zip
   yourself and confirm **Check for updates** says up to date.

A rebuild is not byte-identical to the previous build, even from unchanged
sources — Word stamps the file. So the zip you publish must be the one step 2
produced; rebuilding and uploading the second result can report the same
version with different contents. `verify_published.ps1` warns when the
published template differs from `dist\`.

See also [GITHUB_SETUP.md](GITHUB_SETUP.md).

## Repository layout

| Path | Contents |
|---|---|
| `dist/` | Ready-to-use template, installer and teacher README |
| `src/` | The two VBA modules that make up the add-in |
| `scripts/` | Build (`build_dotm.ps1`, `package_dotm.py`), release (`release.ps1`), publish check (`verify_published.ps1`) |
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

To build *and* verify a release zip in one step, use `scripts\release.ps1`
instead — see [Releasing a new version](#releasing-a-new-version).

Tests: `python tests\lint_bas.py` for style, `tests\run_cases.ps1` for the ten
regression cases.
