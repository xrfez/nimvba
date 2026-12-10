#!/usr/bin/env python3
"""Check Probe_Checks.bas against NimProbe.dll exports and probe.nim signatures.

Nothing here compiles VBA, so the module's names are also checked against the language's
rules, and each such check is first run on a planted defect.
"""

import re
import struct
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
BAS = ROOT / "Probe_Checks.bas"
NIM = ROOT / "probe.nim"
DLL = ROOT / "NimProbe.dll"
NEXT = ROOT / "NimProbeNext.dll"
VBANAMES = ROOT.parent.parent / "src" / "nimvba" / "vbanames.nim"

fails = 0


def fail(msg):
    global fails
    print("FAIL", msg)
    fails += 1


def split_top(text):
    parts = []
    buf = ""
    depth = 0
    for ch in text:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch == "," and depth == 0:
            parts.append(buf.strip())
            buf = ""
        else:
            buf += ch
    if buf.strip():
        parts.append(buf.strip())
    return parts


# Reserved identifiers of the VBA language specification (MS-VBAL 3.3.5.2).
RESERVED = {word.lower() for word in """
Call Case Close Const Declare DefBool DefByte DefCur DefDate DefDbl DefInt DefLng DefLngLng
DefLngPtr DefObj DefSng DefStr DefVar Dim Do Else ElseIf End EndIf Enum Erase Event Exit For
Friend Function Get Global GoSub GoTo If Implements Input Let Lock Loop LSet Next On Open Option
Print Private Public Put RaiseEvent ReDim Resume Return RSet Seek Select Set Static Stop Sub Type
Unlock Wend While With Write Rem Any As ByRef ByVal Each In New Shared Until WithEvents Optional
ParamArray Preserve Spc Tab Then To AddressOf And Eqv Imp Is Like Mod Not Or TypeOf Xor Abs CBool
CByte CCur CDate CDbl CDec CInt CLng CLngLng CLngPtr CSng CStr CVar CVErr Date Debug DoEvents Fix
Int Len LenB Me PSet Scale Sgn String Array Circle InputB LBound UBound Boolean Byte Currency
Double Integer Long LongLong LongPtr Single Variant True False Nothing Empty Null Attribute
LINEINPUT VB_Base VB_Control VB_Creatable VB_Customizable VB_Description VB_Exposed VB_Ext_KEY
VB_GlobalNameSpace VB_HelpID VB_Invoke_Func VB_Invoke_Property VB_Invoke_PropertyPut
VB_Invoke_PropertyPutRef VB_MemberFlags VB_Name VB_PredeclaredId VB_ProcData VB_TemplateDerived
VB_UserMemId VB_VarDescription VB_VarHelpID VB_VarMemberFlags VB_VarProcData VB_VarUserMemId
CDecl Decimal DefDec
Error Step Mid Object Property MidB Lib
""".split()}


def library_keywords():
    """The reserved words nimvba refuses as names: `Keywords` of vbanames.nim."""
    block = re.search(r"^  Keywords = \[(.*?)\]", VBANAMES.read_text(), re.S | re.M)
    return set(re.findall(r'"(\w+)"', block.group(1)))


KEYWORDS = library_keywords()

SCOPE = r"(?:(?:public|private|friend|global)\s+)?"


def logical_lines(text):
    """(line number, code) with continuations joined, strings emptied and comments cut."""
    out = []
    pending, first = "", 0
    for line_no, line in enumerate(text.splitlines(), 1):
        code = re.sub(r'"(?:[^"]|"")*"', '""', line).split("'", 1)[0].strip()
        first = first or line_no
        if code == "_" or code.endswith(" _"):
            pending += code[:-1]
            continue
        out.append((first, (pending + code).strip()))
        pending, first = "", 0
    return out


def declared_names(text):
    """Every (kind, name, line) the module declares."""
    found = []
    module = re.search(r'^Attribute VB_Name = "(\w+)"', text, re.M)
    if module:
        found.append(("module name", module.group(1), 1))
    inside = False

    def params(raw, line_no):
        for part in split_top(raw or ""):
            m = re.match(r"(?:(?:optional|byref|byval|paramarray)\s+)*(\w+)", part, re.I)
            if m:
                found.append(("parameter", m.group(1), line_no))

    for line_no, code in logical_lines(text):
        m = re.match(SCOPE + r'declare\s+(?:ptrsafe\s+)?(?:sub|function)\s+(\w+)\s+lib\s+""'
                     r'(?:\s+alias\s+"")?\s*\((.*)\)', code, re.I)
        if m:
            found.append(("Declare", m.group(1), line_no))
            params(m.group(2), line_no)
            continue
        m = re.match(SCOPE + r"(?:static\s+)?(sub|function|property\s+\w+)\s+(\w+)"
                     r"\s*(?:\((.*)\))?", code, re.I)
        if m:
            found.append(("procedure", m.group(2), line_no))
            params(m.group(3), line_no)
            inside = True
            continue
        if re.match(r"end\s+(sub|function|property)\b", code, re.I):
            inside = False
            continue
        m = re.match(SCOPE + r"const\s+(.*)", code, re.I)
        if m:
            kind, rest = ("local" if inside else "Const"), m.group(1)
        else:
            m = re.match(r"(?:dim|static|public|private|global)\s+(.*)", code, re.I)
            if not m:
                label = re.match(r"(\w+):(?!=)", code)
                if label:
                    found.append(("label", label.group(1), line_no))
                continue
            kind, rest = ("local" if inside else "module variable"), m.group(1)
        for part in split_top(rest):
            name = re.match(r"(?:withevents\s+)?(\w+)", part, re.I)
            if name:
                found.append((kind, name.group(1), line_no))
    return found


def name_problems(text):
    problems = []
    names = declared_names(text)
    unique = ("module name", "Declare", "procedure", "Const", "module variable")
    first = {}
    for kind, name, line_no in names:
        low = name.lower()
        # guard: reserved. A reserved word as any identifier does not compile.
        if low in RESERVED:
            problems.append(f"line {line_no} {kind} {name} is a VBA reserved word")
        # guard: keyword. The library's own list; it holds words the specification lacks.
        elif low in KEYWORDS:
            problems.append(f"line {line_no} {kind} {name} is a nimvba keyword")
        # guard: duplicate. VBA names ignore case.
        if kind in unique:
            if low in first:
                other = first[low]
                problems.append(f"line {line_no} {kind} {name} is the same name as "
                                f"{other[0]} {other[1]} on line {other[2]}")
            else:
                first[low] = (kind, name, line_no)
    procedures = {name.lower() for kind, name, _ in names if kind in ("procedure", "Declare")}
    for kind, name, line_no in names:
        # guard: shadow. A parameter or local hides the procedure of the same name.
        if kind in ("parameter", "local") and name.lower() in procedures:
            problems.append(f"line {line_no} {kind} {name} shadows a procedure of the module")
    return problems



def procedures(text):
    """Each procedure's body as logical lines."""
    body = None
    for line_no, code in logical_lines(text):
        if re.match(SCOPE + r"(?:static\s+)?(?:sub|function|property)\b", code, re.I):
            body = []
        elif re.match(r"end\s+(?:sub|function|property)\b", code, re.I):
            if body is not None:
                yield body
            body = None
        elif body is not None:
            body.append((line_no, code.lower()))


def handler_problems(text):
    """`On Error` reachable from a handler label before a Resume or Exit.

    VBA does not trap a second error while a handler is active.
    """
    problems = set()
    for body in procedures(text):
        labels, depths, depth = {}, [], 0
        for i, (_, code) in enumerate(body):
            label = re.match(r"(\w+):(?!=)", code)
            if label:
                labels[label.group(1)] = i
            if re.match(r"(end if|next\b|loop\b|wend\b|end select|end with)", code):
                depth -= 1
            depths.append(depth)
            if re.match(r"(if\b.*\bthen$|for\b|do\b|while\b|select case\b|with\b)", code):
                depth += 1
        todo = [labels[m.group(1)] for _, code in body
                for m in re.finditer(r"on error goto (\w+)", code) if m.group(1) in labels]
        seen = set()
        while todo:
            i = todo.pop()
            if i in seen or i >= len(body):
                continue
            seen.add(i)
            line_no, code = body[i]
            # guard: active-handler. Re-arming inside a handler does not trap.
            if re.search(r"\bon error\b", code):
                problems.add(f"line {line_no} On Error inside an active handler")
            if depths[i] == 0 and re.match(r"(resume\b|exit (sub|function|property)$)", code):
                continue
            jumps = [labels[m] for m in re.findall(r"\bgoto (\w+)", code) if m in labels]
            if depths[i] == 0 and code.startswith("goto "):
                todo += jumps
            else:
                todo += jumps + [i + 1]
    return sorted(problems)


def strptr_problems(text):
    """StrPtr of anything but a variable points into a temporary."""
    constants = {name.lower() for kind, name, _ in declared_names(text) if kind == "Const"}
    problems = []
    for line_no, code in logical_lines(text):
        for m in re.finditer(r"\bstrptr\(((?:[^()]|\([^()]*\))*)\)", code, re.I):
            arg = m.group(1).strip().lower()
            if arg == "vbnullstring":
                continue
            # guard: strptr. An expression or a Const is copied into a temporary.
            if not re.fullmatch(r"\w+", arg) or arg in constants:
                problems.append(f"line {line_no} StrPtr of a temporary: {m.group(0)}")
    return problems


def row_problems(text):
    """The rows listed up front are exactly the rows the module writes."""
    body = re.search(r"Function RowNames\(\) As String(.*?)End Function", text, re.S)
    if not body:
        return ["RowNames is missing"]
    listed = [name for name in "".join(re.findall(r'"([^"]*)"', body.group(1))).split("|") if name]
    written = set(re.findall(
        r'\b(?:Note|ProbeTextRow|ProbeVarRow|ProbeSpecialCell \d,)\s+"([^"]+)"', text))
    problems = [f"row {name} is listed twice" for name in set(listed) if listed.count(name) > 1]
    for name in sorted(written):
        # guard: unlisted-row. A row not listed up front could go missing unseen.
        if name not in listed:
            problems.append(f"row {name} is written but not listed")
    for name in listed:
        # guard: unwritten-row. A listed row nothing writes always reads NOT RUN.
        if name not in written:
            problems.append(f"row {name} is listed but never written")
    return problems


def fact_problems(text):
    """Facts the cut kit still has to record, checked as source so a deletion shows."""
    problems = []
    # guard: empty-path. An unsaved workbook has no folder, so every DLL row is error 53.
    if "Len(ThisWorkbook.Path) = 0" not in text:
        problems.append("does not stop when ThisWorkbook.Path is empty")
    # guard: calculate. Manual calculation can leave the formula cells unread.
    if 'Range("L2:N8").Calculate' not in text:
        problems.append("formula cells are read without Calculate")
    # guard: calc-mode. The detail has to say which calculation mode was in force.
    if "Application.Calculation" not in text:
        problems.append("calculation mode is not recorded")
    assign = re.search(r'Note "F zero-row-assign".{0,500}', text, re.S)
    # guard: zero-cell. The assign row has to record what H51 holds after the write.
    if assign is None or "CellText" not in assign.group(0) or "H51" not in assign.group(0):
        problems.append("F zero-row-assign does not record what H51 holds")
    return problems


def j_problems(text):
    """Group J unloads, swaps, then calls. A call in between proves nothing."""
    problems = []
    # guard: fresh-declare. The first call after the swap must be a Declare never used before.
    if 'Function probePingFresh Lib "NimProbe.dll" Alias "probePing"' not in text:
        problems.append("probePingFresh is not a second Declare of probePing")
    unload = text.find('Note "J unload"')
    swap = text.find('Note "J swap"')
    # guard: unload-before-swap. The file is copied only after FreeLibrary has run.
    if unload < 0 or swap < 0 or unload > swap:
        problems.append("J unload is not written before J swap")
    else:
        between = text[unload:swap]
        # guard: no-call-between. A call here cannot tell a stale pointer from a new load.
        if re.search(r"\bprobePing(Fresh)?\b", between):
            problems.append("a ping call sits between unload and swap")
    phrase = "about to call; if this is still here, the call ended Excel"
    for row in ("J call-fresh", "J call-cached"):
        noted = re.search(rf'Note "{row}"(.*?)(?:\n\s*Note |\Z)', text, re.S)
        # guard: about-to-call. The saved row is the fact if that call ends Excel.
        if noted is None or phrase not in noted.group(0):
            problems.append(f"{row} is not saved as an about-to-call row")
    return problems


def pong_block(row, call):
    """The nine lines of one pong-next check as ReloadAndCall writes them, lower-cased."""
    tag = row.lower()
    lines = [
        "slot = Empty",
        call,
        "If ReturnedPongNext(status, slot) Then",
        'detail = "result=" & CStr(slot) & "; status=" & CStr(status) & _',
        '" (pong-next is the swapped file, pong the old one)"',
        f'Note "{tag}", "ok", detail',
        "Else",
        f'Note "{tag}", "stale or wrong", PingDetail(status, slot)',
        "End If",
    ]
    return [line.lower() for line in lines]


# The three checks in the order ReloadAndCall runs them: fresh, cached on the main path, cached
# at CallCached. Each is compared line for line, so an extra branch or a swapped Note fails.
PONG_CHECKS = [
    ("J call-fresh", pong_block("J call-fresh", "status = probePingFresh(slot)")),
    ("J call-cached", pong_block("J call-cached", "status = probePing(slot)")),
    ("J call-cached", pong_block("J call-cached", "status = probePing(slot)")),
]


def reset_problems(text):
    """Group J clears the result before each call and writes ok only for a pong-next result.

    A stale jump returns with the slot the last call left, so a call that is not preceded by
    `slot = Empty` can read as a success. Each of the three checks must match its expected
    block line for line, so an ok outside its own `If ReturnedPongNext` cannot pass.
    Its rules catch the listed edits only; any other edit is caught by the digest in
    check_kit.py.
    """
    problems = []
    body = re.search(r"^Private Sub ReloadAndCall\b.*?^End Sub", text, re.S | re.M)
    if body is None:
        return ["ReloadAndCall is missing"]
    raw = [line.strip() for line in body.group(0).splitlines()]
    lower = [line.lower() for line in raw]
    for i, line in enumerate(lower):
        if line in ("status = probepingfresh(slot)", "status = probeping(slot)"):
            # guard: reset. The call must come straight after slot = Empty.
            if i == 0 or lower[i - 1] != "slot = empty":
                problems.append(f"{raw[i]} is not preceded by slot = Empty")
    resets = [i for i, line in enumerate(lower) if line == "slot = empty"]
    # guard: block-count. Each pong-next check starts at its own slot = Empty line.
    if len(resets) != len(PONG_CHECKS):
        problems.append(f"ReloadAndCall has {len(resets)} slot = Empty lines, "
                        f"not {len(PONG_CHECKS)}")
    else:
        for n, (i, (row, want)) in enumerate(zip(resets, PONG_CHECKS), 1):
            # guard: exact-block. The lines from the reset to its End If match line for line.
            if lower[i:i + len(want)] != want:
                problems.append(f"{row} pong-next check {n} is not the expected block")
    helper = re.search(r"^Private Function ReturnedPongNext\b.*?^End Function", text,
                       re.S | re.M)
    if helper is None:
        problems.append("ReturnedPongNext is missing")
    else:
        code = helper.group(0).lower()
        for need in ("status <> 0", 'typename(slot) <> "string"', '"pong-next"'):
            # guard: status-zero, text-only and pong-next. ok needs all three to hold.
            if need not in code:
                problems.append(f"ReturnedPongNext does not test {need}")
    return problems


# The two lines the module writes before each ok Note, which record the result.
DETAIL = (
    '        detail = "result=" & CStr(slot) & "; status=" & CStr(status) & _\n'
    '            " (pong-next is the swapped file, pong the old one)"\n'
)

# Group J as the fixed module writes it, cut to the parts the check reads.
J_SUB = (
    'Private Function ReturnedPongNext(ByVal status As Long, ByVal slot As Variant) As Boolean\n'
    '    If status <> 0 Then Exit Function\n'
    '    If TypeName(slot) <> "String" Then Exit Function\n'
    '    ReturnedPongNext = (CStr(slot) = "pong-next")\n'
    'End Function\n'
    'Private Sub ReloadAndCall(ByVal base As LongPtr)\n'
    '    Dim slot As Variant\n'
    '    Dim status As Long\n'
    '    On Error GoTo FreshBoom\n'
    '    slot = Empty\n'
    '    status = probePingFresh(slot)\n'
    '    If ReturnedPongNext(status, slot) Then\n'
    + DETAIL + '        Note "J call-fresh", "ok", detail\n'
    '    Else\n'
    '        Note "J call-fresh", "stale or wrong", PingDetail(status, slot)\n'
    '    End If\n'
    '    SaveWorkbook\n'
    '    On Error GoTo CachedBoom\n'
    '    slot = Empty\n'
    '    status = probePing(slot)\n'
    '    If ReturnedPongNext(status, slot) Then\n'
    + DETAIL + '        Note "J call-cached", "ok", detail\n'
    '    Else\n'
    '        Note "J call-cached", "stale or wrong", PingDetail(status, slot)\n'
    '    End If\n'
    '    Exit Sub\n'
    'CallCached:\n'
    '    On Error GoTo CachedBoom\n'
    '    slot = Empty\n'
    '    status = probePing(slot)\n'
    '    If ReturnedPongNext(status, slot) Then\n'
    + DETAIL + '        Note "J call-cached", "ok", detail\n'
    '    Else\n'
    '        Note "J call-cached", "stale or wrong", PingDetail(status, slot)\n'
    '    End If\n'
    'CachedBoom:\n'
    'End Sub\n'
)


J_OK = (
    'Function probePingFresh Lib "NimProbe.dll" Alias "probePing"\n'
    'Note "J unload", "ok", ""\n'
    'Note "J swap", "ok", ""\n'
    'Note "J call-fresh", "about to call", '
    '"about to call; if this is still here, the call ended Excel"\n'
    'Note "J call-cached", "about to call", '
    '"about to call; if this is still here, the call ended Excel"\n'
)


FACTS = (
    'If Len(ThisWorkbook.Path) = 0 Then\n'
    'report.Range("L2:N8").Calculate\n'
    "mode = Application.Calculation\n"
    'Note "F zero-row-assign", "ok", CellText(report.Range("H51"))\n'
)


def active_problems(text):
    """The table belongs to this workbook, whichever one the user is looking at."""
    problems = []
    for line_no, code in logical_lines(text):
        found = re.search(r"\bactive(sheet|workbook|cell)\b", code, re.I)
        # guard: active. An active sheet can belong to another, unsaved workbook.
        if found:
            problems.append(f"line {line_no} uses {found.group(0)}")
    return problems


# Planted defects: each checker must report the text beside its snippet.
PLANTED = [
    (name_problems, "Private Sub ProbeX()\nEnd Sub\nPrivate Declare PtrSafe Function probeX "
     'Lib "a" (ByRef r As Variant) As Long', "is the same name as"),
    (name_problems, 'Attribute VB_Name = "Probe"\nPrivate probe As Long', "is the same name as"),
    (name_problems, "Private Const Total As Long = 1\nPublic Function total()\nEnd Function",
     "is the same name as"),
    (name_problems, 'Private Declare PtrSafe Function f Lib "a" (ByRef input As Variant) '
     "As Long", "parameter input is a VBA reserved word"),
    (name_problems, "Private Sub S()\n    Dim a As Long, Len As Long\nEnd Sub",
     "local Len is a VBA reserved word"),
    (name_problems, "Private Sub Note()\nEnd Sub\nPrivate Sub S(ByVal note As String)\nEnd Sub",
     "parameter note shadows"),
    (handler_problems, "Sub S()\n    On Error GoTo A\n    f\n    Exit Sub\nA:\n    On Error GoTo B\n"
     "    f\n    Exit Sub\nB:\n    f\nEnd Sub", "line 6 On Error inside an active handler"),
    (handler_problems, "Sub S()\n    On Error GoTo A\n    f\n    Exit Sub\nA:\n    GoTo C\nC:\n"
     "    On Error Resume Next\nEnd Sub", "line 8 On Error inside an active handler"),
    (strptr_problems, "x = f(StrPtr(CStr(v)))", "StrPtr of a temporary"),
    (strptr_problems, 'Const Dll As String = "a"\nx = f(StrPtr(Dll))', "StrPtr of a temporary"),
    (row_problems, 'Function RowNames() As String\n    RowNames = "a"\nEnd Function\n'
     'Note "a", "", ""\nNote "b", "", ""', "row b is written but not listed"),
    (row_problems, 'Function RowNames() As String\n    RowNames = "a|c"\nEnd Function\n'
     'Note "a", "", ""', "row c is listed but never written"),
    (active_problems, "Set report = ActiveSheet", "uses ActiveSheet"),
    # Broke: with only RESERVED, `Dim local` passed.
    (name_problems, "Private Sub S()\n    Dim local As Variant\nEnd Sub",
     "local local is a nimvba keyword"),
    (name_problems, "Private Sub Error()\nEnd Sub", "Error is a VBA reserved word"),
    (name_problems, "Private Sub S(ByRef Lib As LongPtr)\nEnd Sub",
     "parameter Lib is a VBA reserved word"),
    (fact_problems, FACTS.replace("Len(ThisWorkbook.Path) = 0", "Len(folder) = 0"),
     "does not stop when ThisWorkbook.Path is empty"),
    (fact_problems, FACTS.replace('Range("L2:N8").Calculate', 'Range("L2:N8").Select'),
     "formula cells are read without Calculate"),
    (fact_problems, FACTS.replace("Application.Calculation", "Application.Version"),
     "calculation mode is not recorded"),
    (fact_problems, FACTS.replace('CellText(report.Range("H51"))', "dest.Address"),
     "does not record what H51 holds"),
    (j_problems, J_OK.replace("probePingFresh", "probePingOld"),
     "probePingFresh is not a second Declare of probePing"),
    (j_problems, J_OK.replace('Note "J unload"', 'Note "J done"'),
     "J unload is not written before J swap"),
    (j_problems, J_OK.replace('Note "J swap"', "probePing slot\n" 'Note "J swap"'),
     "a ping call sits between unload and swap"),
    (j_problems, J_OK.replace(
        "about to call; if this is still here, the call ended Excel", "calling", 1),
     "J call-fresh is not saved as an about-to-call row"),
    (reset_problems, J_SUB.replace("    slot = Empty\n    status = probePingFresh(slot)",
                                   "    status = probePingFresh(slot)"),
     "status = probePingFresh(slot) is not preceded by slot = Empty"),
    # Broke: a stray slot = Empty before the fresh call makes four resets for three checks.
    (reset_problems, J_SUB.replace(
        "    On Error GoTo FreshBoom\n", "    slot = Empty\n    On Error GoTo FreshBoom\n"),
     "ReloadAndCall has 4 slot = Empty lines, not 3"),
    (reset_problems, J_SUB.replace("SaveWorkbook\n    On Error GoTo CachedBoom\n    slot = Empty\n",
                                   "SaveWorkbook\n    On Error GoTo CachedBoom\n"),
     "status = probePing(slot) is not preceded by slot = Empty"),
    (reset_problems, J_SUB.replace(
        '    If ReturnedPongNext(status, slot) Then\n'
        + DETAIL + '        Note "J call-fresh", "ok", detail\n'
        '    Else\n        Note "J call-fresh", "stale or wrong", PingDetail(status, slot)\n    End If',
        '    Note "J call-fresh", "ok", "pong-next"'),
     "J call-fresh pong-next check 1 is not the expected block"),
    # Broke: the fresh check gets an ElseIf with its own ok Note.
    (reset_problems, J_SUB.replace(
        '    Else\n'
        '        Note "J call-fresh", "stale or wrong", PingDetail(status, slot)\n',
        '    ElseIf status = 0 Then\n'
        '        Note "J call-fresh", "ok", "pong-next"\n'
        '    Else\n'
        '        Note "J call-fresh", "stale or wrong", PingDetail(status, slot)\n'),
     "J call-fresh pong-next check 1 is not the expected block"),
    # Broke: cached ok is unconditional; the fresh call's If ReturnedPongNext remains and has ended.
    (reset_problems, J_SUB.replace(
        '    If ReturnedPongNext(status, slot) Then\n'
        + DETAIL + '        Note "J call-cached", "ok", detail\n'
        '    Else\n'
        '        Note "J call-cached", "stale or wrong", PingDetail(status, slot)\n'
        '    End If\n'
        '    Exit Sub\n'
        'CallCached:',
        '    Note "J call-cached", "ok", "pong-next"\n'
        '    Exit Sub\n'
        'CallCached:'),
     "J call-cached pong-next check 2 is not the expected block"),
    # Broke: CallCached ok is unconditional; the main-path If ReturnedPongNext has ended.
    (reset_problems, J_SUB.replace(
        '    If ReturnedPongNext(status, slot) Then\n'
        + DETAIL + '        Note "J call-cached", "ok", detail\n'
        '    Else\n'
        '        Note "J call-cached", "stale or wrong", PingDetail(status, slot)\n'
        '    End If\n'
        'CachedBoom:',
        '    Note "J call-cached", "ok", "pong-next"\n'
        'CachedBoom:'),
     "J call-cached pong-next check 3 is not the expected block"),
    # Broke: the two Notes of the CallCached check are swapped, so the ok sits under Else.
    (reset_problems, J_SUB.replace(
        '    If ReturnedPongNext(status, slot) Then\n'
        + DETAIL + '        Note "J call-cached", "ok", detail\n'
        '    Else\n'
        '        Note "J call-cached", "stale or wrong", PingDetail(status, slot)\n'
        '    End If\n'
        'CachedBoom:',
        '    If ReturnedPongNext(status, slot) Then\n'
        '        Note "J call-cached", "stale or wrong", PingDetail(status, slot)\n'
        '    Else\n'
        + DETAIL + '        Note "J call-cached", "ok", detail\n'
        '    End If\n'
        'CachedBoom:'),
     "J call-cached pong-next check 3 is not the expected block"),
    (reset_problems, J_SUB.replace("    If status <> 0 Then Exit Function\n", ""),
     "ReturnedPongNext does not test status <> 0"),
    (reset_problems, J_SUB.replace("Private Function ReturnedPongNext", "Private Function Other"),
     "ReturnedPongNext is missing"),
    (reset_problems, J_SUB.replace('Note "J call-fresh", "ok", detail',
                                   'Note "J call-fresh", "stale or wrong", "x"'),
     "J call-fresh pong-next check 1 is not the expected block"),
    (reset_problems, J_SUB.replace('    If TypeName(slot) <> "String" Then Exit Function\n', ""),
     'ReturnedPongNext does not test typename(slot) <> "string"'),
    (reset_problems, J_SUB.replace('    ReturnedPongNext = (CStr(slot) = "pong-next")\n',
                                   '    ReturnedPongNext = (CStr(slot) <> "")\n'),
     'ReturnedPongNext does not test "pong-next"'),
]


def self_test():
    for check, snippet, want in PLANTED:
        got = check(snippet)
        if not any(want in problem for problem in got):
            fail(f"self-test: {check.__name__} did not report '{want}', got {got}")
    for problem in reset_problems(J_SUB):
        fail(f"self-test: the fixed group J reported {problem}")


def nim_exports(text):
    found = {}
    for match in re.finditer(r"exportc:\s*\"(\w+)\"", text):
        name = match.group(1)
        before = text[:match.start()]
        proc = before.rfind("\nproc ")
        if proc < 0:
            proc = before.rfind("proc ")
        sig = before[proc:match.start()]
        params = re.search(r"proc\s+\w+\((.*)\)\s*:", sig, re.S)
        if not params:
            fail(f"could not parse signature for {name}")
            continue
        raw = params.group(1)
        typed = []
        pending = []
        for part in split_top(raw):
            if ":" in part:
                name_part, typ = part.split(":", 1)
                pending.append(name_part.strip())
                for item in pending:
                    typed.append(typ.strip())
                pending = []
            else:
                pending.append(part)
        if pending:
            fail(f"untyped Nim params on {name}: {pending}")
        found[name] = typed
    return found


def expect_vba(nim_type):
    if nim_type == "ptr VARIANT":
        return ("ByRef", "Variant")
    if nim_type == "ptr uint16":
        return ("ByVal", "LongPtr")
    if nim_type == "float64":
        return ("ByVal", "Double")
    if nim_type == "int32":
        return ("ByVal", "Long")
    fail(f"no VBA mapping for Nim type {nim_type}")
    return None


def dll_exports(path):
    data = path.read_bytes()
    pe = struct.unpack_from("<I", data, 0x3C)[0]
    magic = struct.unpack_from("<H", data, pe + 24)[0]
    if magic != 0x20B:
        fail(f"DLL is not PE32+ ({hex(magic)})")
        return set()
    nsect = struct.unpack_from("<H", data, pe + 6)[0]
    opt = struct.unpack_from("<H", data, pe + 20)[0]
    sect = pe + 24 + opt
    sections = []
    for i in range(nsect):
        off = sect + i * 40
        vsize, va, rawsize, raw = struct.unpack_from("<IIII", data, off + 8)
        sections.append((va, max(vsize, rawsize), raw))

    def rva_off(rva):
        for va, size, raw in sections:
            if va <= rva < va + size:
                return raw + (rva - va)
        raise ValueError(hex(rva))

    export_rva = struct.unpack_from("<I", data, pe + 24 + 112)[0]
    eo = rva_off(export_rva)
    nnames = struct.unpack_from("<I", data, eo + 24)[0]
    names_rva = struct.unpack_from("<I", data, eo + 32)[0]
    no = rva_off(names_rva)
    names = set()
    for i in range(nnames):
        nr = struct.unpack_from("<I", data, no + i * 4)[0]
        names.add(data[rva_off(nr):].split(b"\0", 1)[0].decode())
    return names


def machine(path):
    """The machine word of a PE file: 0x8664 is x64, 0x14C is x86."""
    data = path.read_bytes()
    return struct.unpack_from("<H", data, struct.unpack_from("<I", data, 0x3C)[0] + 4)[0]


def vba_declares(text):
    found = []
    for line_no, line in enumerate(text.splitlines(), 1):
        stripped = line.strip()
        if not stripped.lower().startswith("private declare"):
            continue
        if " PtrSafe " not in f" {stripped} ":
            fail(f"line {line_no} Declare is not PtrSafe")
        match = re.match(
            r"Private Declare PtrSafe Function (\w+) Lib \"([^\"]+)\"(?: Alias \"(\w+)\")?"
            r" \((.*)\) As (\w+)",
            stripped,
        )
        if not match:
            fail(f"line {line_no} Declare is not a one-line PtrSafe Function")
            continue
        name, lib, alias, params, ret = match.groups()
        # Alias is the export. probePingFresh is a second Declare of probePing.
        name = alias or name
        parsed = []
        for part in split_top(params):
            pm = re.match(r"(ByRef|ByVal)\s+(\w+)\s+As\s+(\w+)", part, re.I)
            if not pm:
                fail(f"line {line_no} bad parameter '{part}'")
                continue
            parsed.append((pm.group(1), pm.group(2), pm.group(3)))
        found.append((line_no, name, lib, parsed, ret))
    return found


def main():
    self_test()
    raw = BAS.read_bytes()
    if any(b > 127 for b in raw):
        fail("bas file is not ASCII")
    if b"\r\n" not in raw or raw.replace(b"\r\n", b"").find(b"\n") != -1:
        fail("bas file is not CRLF")
    text = raw.decode("ascii")
    for line_no, line in enumerate(text.splitlines(), 1):
        if len(line) >= 1000:
            fail(f"line {line_no} is {len(line)} characters")
    if "Option Explicit" not in text.splitlines()[:5]:
        fail("Option Explicit is missing")
    if "Public Sub RunProbes(" not in text:
        fail("Public Sub RunProbes is missing")
    for check in (name_problems, handler_problems, strptr_problems, row_problems,
                  active_problems, fact_problems, j_problems, reset_problems):
        for problem in check(text):
            fail(problem)
    if not NIM.is_file() or not DLL.is_file():
        fail("probe.nim or NimProbe.dll is missing; build the DLL first")
        print("FAILED", fails)
        return 1
    for path, want in ((DLL, 0x8664), (NEXT, 0x8664)):
        if not path.is_file():
            fail(f"{path.name} is missing; build the DLLs first")
        # guard: machine. Excel session 1 is 64-bit, so both DLLs must be x64.
        elif machine(path) != want:
            fail(f"{path.name} is machine {machine(path):#x}, not {want:#x}")
        if f'"{path.name}"' not in text:
            fail(f"bas does not name {path.name}")
    signatures = nim_exports(NIM.read_text())
    exports = dll_exports(DLL)
    for name in signatures:
        if name not in exports:
            fail(f"{name} is in probe.nim but not in the DLL")
    declares = vba_declares(text)
    seen = set()
    for line_no, name, lib, params, ret in declares:
        if lib == "kernel32":
            if any(typ != "LongPtr" for _, _, typ in params):
                fail(f"line {line_no} {name} handle or pointer is not LongPtr")
            continue
        if lib != "NimProbe.dll":
            fail(f"line {line_no} unexpected Lib {lib}")
            continue
        seen.add(name)
        if name not in exports:
            fail(f"line {line_no} calls missing export {name}")
            continue
        nim_types = signatures.get(name)
        if nim_types is None:
            fail(f"{name} is exported but has no probe.nim signature")
            continue
        if len(params) != len(nim_types):
            fail(f"{name} has {len(params)} VBA args and {len(nim_types)} Nim args")
            continue
        for (passing, _, typ), nim_type in zip(params, nim_types):
            expected = expect_vba(nim_type)
            if expected and (passing, typ) != expected:
                fail(f"{name} param {passing} {typ} does not match {nim_type}")
    for name in signatures:
        if name not in seen:
            fail(f"bas does not declare {name}")
    if fails:
        print("FAILED", fails)
        return 1
    print("ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
