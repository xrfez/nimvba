#!/usr/bin/env python3
"""A partial compile check of a VBA module.

It reports undeclared names, argument counts, statement-call form, block balance,
duplicate Dims, labels and Exit kind. It is not a VBA compiler.
"""

import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
BAS = HERE / "Probe_Checks.bas"

TOK = re.compile(
    r'"(?:[^"]|"")*"|&H[0-9A-Fa-f]+&?|\d+\.\d+|\d+|'
    r"[A-Za-z_][A-Za-z0-9_]*[$&%#!]?|:=|<>|<=|>=|"
    r"[-+*/\\^&=<>(),.:#]|'.*$|\S"
)
KW = set("""
dim as long string variant double boolean longptr worksheet range private public
const function sub end if then else elseif for to step next each in do loop while
exit on error goto resume set and or not like is nothing true false empty byval
byref redim declare ptrsafe lib alias option explicit attribute mod call with
select case wend new integer
""".split())
BUILTIN = set("""
application thisworkbook err timer msgbox vbcritical vbdirectory xlerrna
xlcalculationmanual xlcalculationautomatic vblet vbget vbnullstring cstr clng
ccur cverr len left$ right$ mid$ lcase$ instr instrrev split lbound ubound iif
typename isobject chrw chr environ dateserial format$ strptr callbyname filecopy
array win64
""".split())
HEADER = re.compile(
    r"^\s*(?:(?:Public|Private)\s+)?(?:Declare\s+PtrSafe\s+)?"
    r"(Function|Sub)\s+(\w+)(?:\s+Lib\s+\"[^\"]*\")?(?:\s+Alias\s+\"[^\"]*\")?"
    r"\s*\((.*)\)(?:\s+As\s+(\w+))?\s*$",
    re.I,
)


def tokens(line):
    return [tok for tok in TOK.findall(line) if not tok.startswith("'")]


def logical_lines(src):
    lines = []
    buf = ""
    start = 0
    for number, line in enumerate(src.replace("\r\n", "\n").split("\n"), 1):
        if not buf:
            start = number
        if line.rstrip().endswith(" _"):
            buf += line.rstrip()[:-1]
            continue
        lines.append((start, buf + line))
        buf = ""
    return lines


def split_params(raw):
    out = []
    for part in [item.strip() for item in raw.split(",") if item.strip()]:
        match = re.match(
            r"(?:(ByVal|ByRef)\s+)?(\w+)(\(\))?\s+As\s+(\w+)", part, re.I)
        out.append((match.group(2).lower(), match.group(4).lower(),
                    (match.group(1) or "ByRef").lower()))
    return out


def split_args(parts):
    depth = 0
    count = 1 if parts else 0
    for tok in parts:
        if tok == "(":
            depth += 1
        elif tok == ")":
            depth -= 1
        elif tok == "," and depth == 0:
            count += 1
    return count


def problems(src):
    """The compile problems in this module text. Empty means this checker is satisfied."""
    found = []

    def say(number, msg):
        found.append(f"line {number}: {msg}")

    module = {}
    procs = []
    current = None
    for number, line in logical_lines(src):
        match = HEADER.match(line)
        if match:
            kind = "declare" if re.search(r"\bDeclare\b", line, re.I) else match.group(1).lower()
            key = match.group(2).lower()
            if key in module:
                say(number, f"duplicate module name {match.group(2)}")
            module[key] = (kind, split_params(match.group(3)), match.group(1).lower())
            if kind != "declare":
                current = {
                    "name": key,
                    "kind": kind,
                    "params": split_params(match.group(3)),
                    "body": [],
                }
                procs.append(current)
            continue
        if current is not None:
            end = re.match(r"^\s*End\s+(Sub|Function)\s*$", line, re.I)
            if end:
                if end.group(1).lower() != current["kind"]:
                    say(number, f"End {end.group(1)} closes a {current['kind']}")
                current = None
            else:
                current["body"].append((number, line))
            continue
        var = re.match(r"^\s*(?:Public|Private)\s+(?:Const\s+)?(\w+)\s+As\s+(\w+)", line, re.I)
        if var:
            module[var.group(1).lower()] = ("var", None, None)

    for proc in procs:
        local = {name for name, _, _ in proc["params"]} | {proc["name"]}
        labels = set()
        used = []
        stack = []
        for number, line in proc["body"]:
            label = re.match(r"^\s*(\w+):\s*$", line)
            if label:
                # guard: label. A second label of the same name does not compile.
                if label.group(1).lower() in labels:
                    say(number, f"duplicate label {label.group(1)}")
                labels.add(label.group(1).lower())
            for dim in re.finditer(r"\bDim\s+(.*)$", line, re.I):
                for part in dim.group(1).split(","):
                    name = re.match(r"\s*(\w+)", part).group(1).lower()
                    # guard: duplicate-dim. Two Dims of one name do not compile.
                    if name in local:
                        say(number, f"duplicate declaration {name}")
                    if not re.search(r"\bAs\s+\w+", part, re.I):
                        say(number, f"Dim {name} has no type (Variant by default)")
                    local.add(name)
        for number, line in proc["body"]:
            if re.match(r"^\s*(\w+):\s*$", line) or re.match(r"^\s*#", line):
                continue
            raw = tokens(line)
            if not raw:
                continue
            low = [tok.lower() for tok in raw]
            if low[0] == "if" and low[-1] == "then":
                stack.append(("if", number))
            elif low[:2] == ["end", "if"]:
                # guard: block. End If without If does not compile.
                if not stack or stack.pop()[0] != "if":
                    say(number, "End If without If")
            elif low[0] == "for":
                stack.append(("for", number))
            elif low[0] == "next":
                # guard: block. Next without For does not compile.
                if not stack or stack.pop()[0] != "for":
                    say(number, "Next without For")
            elif low[0] == "do":
                stack.append(("do", number))
            elif low[0] == "loop":
                # guard: block. Loop without Do does not compile.
                if not stack or stack.pop()[0] != "do":
                    say(number, "Loop without Do")
            elif low[0] in ("else", "elseif") and (not stack or stack[-1][0] != "if"):
                say(number, "Else without If")
            # guard: exit-kind. Exit Sub in a Function does not compile.
            if low[0] == "exit" and low[1] in ("sub", "function") and low[1] != proc["kind"]:
                say(number, f"Exit {raw[1]} in a {proc['kind']}")
            for index, tok in enumerate(low):
                if tok in ("goto", "resume") and index + 1 < len(low):
                    if re.match(r"[a-z_]\w*$", low[index + 1]) and low[index + 1] != "next":
                        used.append((number, low[index + 1]))
            for index, tok in enumerate(low):
                if not re.match(r"[a-z_][a-z0-9_]*[$]?$", tok):
                    continue
                if index and low[index - 1] == ".":
                    continue
                if index + 1 < len(low) and low[index + 1] == ":=":
                    continue
                if index and low[index - 1] in ("goto", "resume", "as"):
                    continue
                if index and low[index - 1] == "end":
                    continue
                if tok in KW or tok in BUILTIN or tok in local:
                    continue
                if tok in module:
                    kind, params, _ = module[tok]
                    if kind == "var":
                        continue
                    if index + 1 < len(low) and low[index + 1] == "(":
                        depth = 0
                        end = index + 1
                        while end < len(low):
                            if low[end] == "(":
                                depth += 1
                            elif low[end] == ")":
                                depth -= 1
                                if depth == 0:
                                    break
                            end += 1
                        got = split_args(low[index + 2:end])
                        # guard: call-form. A parenthesised statement call is a different meaning.
                        if index == 0 and end == len(low) - 1 and got > 1:
                            say(number, f"statement call {raw[index]}(...) with parentheses "
                                f"and {got} arguments")
                        if index == 0 and end < len(low) - 1 and low[end + 1] == ",":
                            say(number, f"statement call {raw[index]} starts with a "
                                "parenthesised argument")
                    elif index == 0:
                        got = split_args(low[1:])
                    else:
                        got = 0
                        if kind == "sub":
                            say(number, f"Sub {raw[index]} used as a value")
                    if kind == "sub" and index != 0 and not (index == 1 and low[0] == "call"):
                        say(number, f"Sub {raw[index]} used in an expression")
                    # guard: arity. The wrong argument count does not compile.
                    if got != len(params):
                        say(number, f"{raw[index]} called with {got} arguments, takes {len(params)}")
                    continue
                # guard: unknown-name. A name nothing declares does not compile.
                say(number, f"unknown name {raw[index]}")
        for number, label in used:
            # guard: label. GoTo a missing label does not compile.
            if label not in labels:
                say(number, f"label {label} is not defined in {proc['name']}")
        for kind, number in stack:
            # guard: block. An unclosed If, For or Do does not compile.
            say(number, f"unclosed {kind}")
    return found


PLANTED = [
    ("Private Sub S()\n    x = MissingName\nEnd Sub", "unknown name"),
    ("Private Sub S(ByVal a As Long)\nEnd Sub\nPrivate Sub T()\n    S\nEnd Sub",
     "called with 0 arguments, takes 1"),
    ("Private Sub S(ByVal a As Long, ByVal b As Long)\nEnd Sub\n"
     "Private Sub T()\n    S (1, 2)\nEnd Sub", "statement call"),
    ("Private Sub S()\n    If True Then\nEnd Sub", "unclosed if"),
    ("Private Sub S()\n    Dim a As Long\n    Dim a As Long\nEnd Sub",
     "duplicate declaration"),
    ("Private Sub S()\n    GoTo Missing\nEnd Sub", "label missing is not defined"),
    ("Private Function F() As Long\n    Exit Sub\nEnd Function", "Exit Sub in a function"),
]


def self_test():
    failed = []
    for snippet, want in PLANTED:
        got = problems(snippet)
        if not any(want in problem for problem in got):
            failed.append(f"self-test: did not report '{want}', got {got}")
    return failed


def main():
    failed = self_test()
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else BAS
    if not path.is_file():
        failed.append(f"{path} is missing")
    else:
        failed.extend(problems(path.read_text(encoding="ascii")))
    for problem in failed:
        print("FAIL", problem)
    if failed:
        print("FAILED", len(failed))
        return 1
    print("ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
