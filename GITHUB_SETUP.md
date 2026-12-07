# Publishing the QCAA Word Count Tool on GitHub

## 1. Create the repository

- github.com > New repository.
- Name: `QCAA-Word-word-count-tool`. Visibility: **Public** (the update check runs
  unauthenticated; a private repo would need a token inside the template).
- Tick "Add a README" if you want; either way you will replace it below.
- Branch name `main` (the template assumes `main`; if yours is `master`, change
  `QCAA_UPDATE_BRANCH` in `src/QCAA_Word_Count.bas`).

## 2. Suggested repository layout

```
README.md                 <- use dist/README.txt content, plus a screenshot
version.json              <- the update check reads this
dist/
  QCAA Word Count Tool.dotm
  Install QCAA Word Count Tool.bat
  README.txt
src/
  QCAA_Word_Count.bas
  QCAA_Word_Count_Rules.bas
scripts/
  build_dotm.ps1
  package_dotm.py
tests/
  ...
GITHUB_SETUP.md           <- this file
```

Pushing the source and scripts is optional, but it makes the project a real
"made this myself" artefact for interviews and for marking, and it lets someone
else rebuild the template.

## 3. Point the template at the repository

In `src/QCAA_Word_Count.bas`:

```vba
Public Const QCAA_TOOL_VERSION As String = "1.0.0"
Public Const QCAA_UPDATE_OWNER As String = "<your-github-username>"
Public Const QCAA_UPDATE_REPO As String = "QCAA-Word-word-count-tool"
Public Const QCAA_UPDATE_BRANCH As String = "main"
```

Until `REPLACE_OWNER` / `REPLACE_REPO` are replaced, the button reports that the
tool is not pointed at a download site yet.

Then in `version.json` at the repository root:

```json
{
  "version": "1.0.0",
  "url": "https://github.com/<owner>/QCAA-Word-word-count-tool/releases/latest",
  "notes": ""
}
```

`QCAA_TOOL_VERSION` and `version.json` must always be the **same number**. If the
published number is higher than the baked-in one, teachers are told an update
exists; if you forget to raise one of them you either nag forever or never
update.

## 4. Rebuild and publish

```powershell
powershell -ExecutionPolicy Bypass -File scripts\release.ps1
```

That one command runs the version check, builds the template, injects the
ribbon, copies it into `dist/`, zips the folder and prints the three numbers
that must agree: the version, the `.dotm` hash and the zip hash. It refuses to
run while Word is open.

Close Word first, because the STARTUP copy cannot be replaced while it is
loaded. Then copy the new `.dotm` into `%APPDATA%\Microsoft\Word\STARTUP` and
build the zip from `dist/`.

`build_dotm.ps1` runs `scripts/check_version.py` before importing anything: it
fails if `version.json` and `QCAA_TOOL_VERSION` disagree, which is the mistake
that makes teachers either update forever or never be told at all.

## 5. Create the release

- Releases > Draft a new release.
- Tag `v1.0.0`, title "1.0.0", short notes (these can also go in `version.json`
  under `notes`; they are shown in the update message).
- Attach `QCAA Word Count Tool.zip` as the release asset.
- Publish. `releases/latest` now points at it.

## 6. Shipping an update later

1. Edit the code.
2. Raise `QCAA_TOOL_VERSION` in `src/QCAA_Word_Count.bas`.
3. Raise `version` in `version.json` to the same string.
4. Commit both, with Word closed.
5. `powershell -ExecutionPolicy Bypass -File scripts\release.ps1` - builds,
   refuses if either number is uncommitted or the built template reports the
   wrong version, verifies the template inside the zip, and writes
   `release-manifest.json`.
6. Commit `dist\` and `release-manifest.json`.
7. `git tag v1.3.1` then `git push origin main --tags`. The tag starts
   `.github/workflows/release.yml`, which packages `dist\`, checks the tag
   against the compiled number, `version.json` and the manifest, and publishes
   the release with the zip attached.

Publishing the release is the trigger. The template reads the tag of the latest
published release, so the number and the download appear together and cannot
disagree; there is no separate file to push afterwards.

Teachers click **Check for updates**; if the published number is higher they are
offered the download page. Nothing installs itself, so a bad release cannot be
pushed into 300 machines at once.

## How the check behaves

| Situation | What the teacher sees |
|---|---|
| Published version is higher | "A newer version is available", installed vs latest, optional notes, and a Yes/No offer to open the download page |
| Same version | "This copy is up to date" |
| Local copy is higher | "This copy is newer than the published version" |
| No internet / blocked | "Could not reach the update server", plus the download page URL to open manually |
| Not configured | "not pointed at a download site yet" |

Network details: prefers `MSXML2.ServerXMLHTTP` with 3 s connect and 5 s receive
timeouts so a dead school proxy cannot freeze Word, then falls back to
`MSXML2.XMLHTTP`, which honours the system/WinINet proxy. The version number is
the tag of the latest published release
(`api.github.com/.../releases/latest`), which changes the moment a release is
published; if that is refused (rate limit or offline) it falls back to
`version.json` through the contents API and then `raw.githubusercontent.com`.
The tag is what matters: `version.json` only serves releases whose tag is not a
plain number.

The check only runs when the button is pressed. It never runs at Word startup,
adds nothing to the count popup, and no other behaviour of the word count
changed.

## Release checklist

Four things have to agree, and each one has been missed at least once:

| Step | Check |
|---|---|
| `QCAA_TOOL_VERSION` raised in `src/QCAA_Word_Count.bas` | `release.ps1` refuses to build otherwise |
| `version` raised to the same number in `version.json` | same check |
| the tag matches that number | `release.yml` refuses otherwise |
| `dist\` is the template `release.ps1` verified | `release-manifest.json` records its hash; `release.yml` compares |

Safety nets now in place: `scripts/check_version.py` runs before every build,
`release.ps1` refuses to build from uncommitted sources and verifies both the
template it built and the template inside the zip, `verify_published.ps1` reads
the version out of the published release asset, the GitHub workflow in
`.github/workflows/ci.yml` runs the lint and the version check on every push,
and the installer keeps the version it replaced as
`QCAA Word Count Tool.dotm.bak` - run the same `.bat` with `rollback` to put it
back.

