# Publishing the QCAA Word Count Tool on GitHub

## 1. Create the repository

- github.com > New repository.
- Name: `QCAA-Word-Count-Tool`. Visibility: **Public** (the update check runs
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
Public Const QCAA_UPDATE_REPO As String = "QCAA-Word-Count-Tool"
Public Const QCAA_UPDATE_BRANCH As String = "main"
```

Until `REPLACE_OWNER` / `REPLACE_REPO` are replaced, the button reports that the
tool is not pointed at a download site yet.

Then in `version.json` at the repository root:

```json
{
  "version": "1.0.0",
  "url": "https://github.com/<owner>/QCAA-Word-Count-Tool/releases/latest",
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
   wrong version, and verifies the template inside the zip.
6. Publish a release, attaching `_build\release\QCAA Word Count Tool.zip`.
7. `powershell -ExecutionPolicy Bypass -File scripts\verify_published.ps1` -
   downloads the published asset, opens the template in it and fails unless it
   reports the number in `version.json`.
8. Only then commit `dist\` and push. Pushing `version.json` is what tells
   installed copies that an update exists, so this has to come last.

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
read from the GitHub contents API (`api.github.com/.../contents/version.json`),
which is fresh within about a minute; if that is refused (rate limit or offline)
it falls back to `raw.githubusercontent.com`, which is CDN-served and not subject
to the API's 60 requests/hour limit but is cached for five minutes. That five
minute cache is why a `version.json` edit can appear not to take effect straight
away - wait, or check the API URL in a browser.

The check only runs when the button is pressed. It never runs at Word startup,
adds nothing to the count popup, and no other behaviour of the word count
changed.

## Release checklist

Four things have to agree, and each one has been missed at least once:

| Step | Check |
|---|---|
| `QCAA_TOOL_VERSION` raised in `src/QCAA_Word_Count.bas` | `release.ps1` refuses to build otherwise |
| `version` raised to the same number in `version.json` | same check |
| the built template reports the raised number | `release.ps1` opens it and compares |
| the zip attached to the release contains that template | `verify_published.ps1` downloads the asset and reads the template inside it |

Safety nets now in place: `scripts/check_version.py` runs before every build,
`release.ps1` refuses to build from uncommitted sources and verifies both the
template it built and the template inside the zip, `verify_published.ps1` reads
the version out of the published release asset, the GitHub workflow in
`.github/workflows/ci.yml` runs the lint and the version check on every push,
and the installer keeps the version it replaced as
`QCAA Word Count Tool.dotm.bak` - run the same `.bat` with `rollback` to put it
back.

