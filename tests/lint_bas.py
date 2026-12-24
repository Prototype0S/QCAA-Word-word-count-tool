"""Structural lint for the VBA modules.

Word does not compile a project when a module is imported, and a compile error
inside VBProject raises a modal dialog that hangs an automated test run. This
catches unbalanced blocks (Sub/Function, If, For, Do, With, Select) first.

Usage: python lint_bas.py <file.bas> [...]
"""
import re
import sys

OPENERS = [
    (re.compile(r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?Sub\s+\w+", re.I), "End Sub"),
    (re.compile(r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?Function\s+\w+", re.I), "End Function"),
    (re.compile(r"^\s*With\s+\S", re.I), "End With"),
    (re.compile(r"^\s*Select\s+Case\b", re.I), "End Select"),
]

BLOCKS = ["End Sub", "End Function", "End With", "End Select"]

# Members that exist in other Office applications but not in Word VBA. VBA
# compiles on demand, so a call to one of these stays hidden until the procedure
# is first reached - which is how "Application.FollowHyperlink" reached a
# teacher clicking the update button, and how "Screen.MousePointer" reached one
# clicking the count button.
FORBIDDEN = [
    (re.compile(r"\bScreen\."), "Screen is an Excel object; Word uses System.Cursor"),
    (re.compile(r"Application\.FollowHyperlink\b"), "Word has no Application.FollowHyperlink; use Shell.Application.ShellExecute"),
    (re.compile(r"\bWorksheetFunction\b"), "Excel-only member"),
    (re.compile(r"\bActiveWorkbook\b"), "Excel-only member"),
    (re.compile(r"\bThisWorkbook\b"), "Excel-only member"),
    (re.compile(r"\bActiveSheet\b"), "Excel-only member"),
    (re.compile(r'\bShell\s+"'), "Unquoted Shell command; use Shell.Application.ShellExecute with a validated URL"),
    (re.compile(r'CreateObject\s*\(\s*"WScript\.Shell"'), "Avoid WScript.Shell command execution from an add-in"),
]


def strip_strings(line: str) -> str:
    out, in_str = [], False
    for ch in line:
        if ch == '"':
            in_str = not in_str
            out.append('"')
        elif not in_str:
            out.append(ch)
    return "".join(out)


def lint(path: str) -> list[str]:
    raw = open(path, encoding="utf-8-sig").read().replace("\r\n", "\n").split("\n")
    problems: list[str] = []
    # A continuation marker must be the last thing on the line. One that sits
    # mid-line silently breaks the statement ("Sub or Function not defined"
    # reported at the caller).
    for number, line in enumerate(raw, 1):
        trimmed = line.rstrip()
        if "'" in trimmed:
            continue
        if re.search(r"\s_\s+\S", trimmed):
            problems.append(f"{number}: line-continuation '_' is not at end of line")
    # Members from other Office applications never compile in Word, and VBA
    # reports them only when the procedure is first run.
    for number, line in enumerate(raw, 1):
        code = strip_strings(line)
        if code.lstrip().startswith("'"):
            continue
        for pattern, message in FORBIDDEN:
            if pattern.search(code):
                problems.append(f"{number}: {message}")
    # Join continuation lines so a statement is one logical line.
    lines, buf = [], ""
    for line in raw:
        stripped = line.rstrip()
        if stripped.endswith(" _") or stripped.endswith("\t_"):
            buf += stripped[:-2] + " "
            continue
        lines.append(buf + stripped)
        buf = ""
    if buf:
        lines.append(buf)

    depth: list[tuple[str, int, str]] = []
    in_type = False
    for number, line in enumerate(lines, 1):
        code = strip_strings(line)
        if re.match(r"^\s*'", code):
            continue
        trimmed = code.strip()

        # Type ... End Type holds field declarations only.
        if re.match(r"^(?:Public|Private)\s+Type\b", trimmed, re.I):
            in_type = True
            continue
        if re.match(r"^End\s+Type\b", trimmed, re.I):
            in_type = False
            continue
        if in_type:
            continue

        # Block closers first.
        closed = False
        for closer in BLOCKS:
            if re.match(r"^" + closer + r"\b", trimmed, re.I):
                want = None
                if closer == "End Sub":
                    want = "Sub"
                elif closer == "End Function":
                    want = "Function"
                elif closer == "End With":
                    want = "With"
                elif closer == "End Select":
                    want = "Select"
                if not depth:
                    problems.append(f"{number}: unexpected {closer}")
                elif depth[-1][0] != want:
                    problems.append(f"{number}: {closer} closes {depth[-1][0]} opened at line {depth[-1][1]}")
                    depth.pop()
                else:
                    depth.pop()
                closed = True
                break
        if closed:
            continue

        opened = False
        for pattern, closer in OPENERS:
            if pattern.match(trimmed):
                kind = {"End Sub": "Sub", "End Function": "Function", "End With": "With", "End Select": "Select"}[closer]
                depth.append((kind, number, closer))
                opened = True
                break
        if opened:
            continue

        # Single-line If ... Then <statement> does not open a block.
        if re.match(r"^If\b", trimmed, re.I):
            if re.search(r"\bThen\b", trimmed, re.I):
                after = re.split(r"\bThen\b", trimmed, maxsplit=1, flags=re.I)[1].strip()
                if after and not after.startswith("'"):
                    continue
            depth.append(("If", number, "End If"))
            continue
        if re.match(r"^End\s+If\b", trimmed, re.I):
            if not depth or depth[-1][0] != "If":
                problems.append(f"{number}: End If without If")
            else:
                depth.pop()
            continue
        if re.match(r"^(?:For|For\s+Each)\b", trimmed, re.I):
            depth.append(("For", number, "Next"))
            continue
        if re.match(r"^Next\b", trimmed, re.I):
            if not depth or depth[-1][0] != "For":
                problems.append(f"{number}: Next without For")
            else:
                depth.pop()
            continue
        if re.match(r"^Do\b", trimmed, re.I):
            depth.append(("Do", number, "Loop"))
            continue
        if re.match(r"^Loop\b", trimmed, re.I):
            if not depth or depth[-1][0] != "Do":
                problems.append(f"{number}: Loop without Do")
            else:
                depth.pop()
            continue

    for kind, number, closer in depth:
        problems.append(f"{number}: {kind} never closed with {closer}")
    return problems


failed = False
for path in sys.argv[1:]:
    problems = lint(path)
    if problems:
        failed = True
        print(f"FAIL {path}")
        for problem in problems:
            print("  " + problem)
    else:
        print(f"ok   {path}")
sys.exit(1 if failed else 0)
