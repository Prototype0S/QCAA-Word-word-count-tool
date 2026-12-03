"""Fail the build when version.json and QCAA_TOOL_VERSION disagree.

The template reports its own hard-coded version; the update check compares
that report against version.json in the repository. If the two ever drift,
teachers are either told to update forever or never told at all.

Usage:  python scripts/check_version.py     (exit 1 on mismatch)
"""

import json
import pathlib
import re
import sys

repo = pathlib.Path(__file__).resolve().parent.parent
source = repo / "src" / "QCAA_Word_Count.bas"
manifest = repo / "version.json"


def normalise(text):
    parts = []
    for piece in str(text).strip().lstrip("vV").split("."):
        digits = re.match(r"\d+", piece)
        parts.append(int(digits.group()) if digits else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts[:3])


def main():
    if not source.exists():
        print(f"check_version: missing source file {source}")
        return 1
    if not manifest.exists():
        print(f"check_version: missing version manifest {manifest}")
        return 1

    text = source.read_text(encoding="utf-8", errors="replace")
    found = re.search(
        r'Public Const QCAA_TOOL_VERSION As String = "([^"]*)"', text
    )
    if not found:
        print("check_version: QCAA_TOOL_VERSION not found in QCAA_Word_Count.bas")
        return 1
    tool_version = found.group(1)

    try:
        published = json.loads(manifest.read_text(encoding="utf-8")).get("version", "")
    except json.JSONDecodeError as error:
        print(f"check_version: version.json is not valid JSON ({error})")
        return 1

    print(f"  version.json       {published}")
    print(f"  QCAA_TOOL_VERSION  {tool_version}")
    if normalise(published) != normalise(tool_version):
        print("check_version: MISMATCH - set both to the same number before building.")
        print("  too low in the template  -> teachers are told to update forever")
        print("  too high in the template -> teachers are never told about updates")
        return 1
    print("  version check: OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
