Attribute VB_Name = "Acceptance"
Option Explicit
' z-freed frees Accept.dll behind its module's back.
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal name As LongPtr) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal dll As LongPtr) As Long
Private got As Variant
' Late bound: a property an older Excel lacks fails one row, not the whole compile.
Private work As Object
Private v As Variant
Private res As Variant
Private dd() As Double
Private ll() As Long
Private bigBook As Workbook
Private bigSheet As Worksheet
Private bigData As Variant
Private mark As Double
Private k As Long
Private unknownCount As Long
Private unknownNames As String
Private xlmRefused As Long
Private xlmFree As Long
Private xlmNames As String
Private xlmStep As String
Private xlmAccepted As Long
Private xlmShown As String
Private xlmCode As Long
Private dllName As String
Private handle As LongPtr
Private frees As Long
Private Const RowIds As String = "a-place|b-add|b-overflow|b-scale|b-summarize|b-greet|b-greet-empty|b-twice|b-normalize|b-areas|b-words|c-add|c-scale|c-summarize|c-greet|c-twice|c-build|d-list|d-cell|d-double|d-long|d-long-kept|d-same|d-same-typed|e-list|e-one-row|e-empty-list|e-zero-rows|e-untouched|f-text|g-special|g-err|h-selfcheck|i-missing|i-missing-again|i-32bit|i-stale|i-still|j-time-vba|j-time-formula|j-names|z-special|z-make|z-put|z-read|z-return|z-twice|z-writeback|z-close|z-cost|z-loop|z-swap-first|z-swap-cell|z-freed|z-swap|j-xlm"
Private Const RowCount As Long = 56
Private Const FirstRisky As Long = 41

Public Sub RunAcceptance()
    If ThisWorkbook.Path = "" Then
        MsgBox "Save the workbook before running."
        Exit Sub
    End If
    Dim table As Worksheet, i As Long, started As Double, ids As Variant, pair As Variant
    Set table = ThisWorkbook.Worksheets(1)
    If ThisWorkbook.Worksheets.Count < 2 Then
        ThisWorkbook.Worksheets.Add After:=ThisWorkbook.Worksheets(1)
    End If
    Set work = ThisWorkbook.Worksheets(2)
    work.Cells.Clear
    Application.Calculation = xlCalculationAutomatic
    table.Range("A1").Value2 = "Row"
    table.Range("B1").Value2 = "Result"
    table.Range("C1").Value2 = "Detail"
    ids = Split(RowIds, "|")
    For i = 1 To RowCount
        table.Cells(i + 1, 1).Value2 = ids(i - 1)
        table.Cells(i + 1, 2).Value2 = "NOT RUN"
        table.Cells(i + 1, 3).Value2 = "not reached"
    Next
    For i = 1 To RowCount
        If i >= FirstRisky Then
            table.Cells(i + 1, 2).Value2 = "about to run"
            table.Cells(i + 1, 3).Value2 = "if this is still here, this row ended or hung Excel"
            ThisWorkbook.Save
        End If
        got = Empty
        mark = 0
        started = Timer
        RunRow i, got
        pair = Judge(CStr(ids(i - 1)), got, Timer - started, mark)
        table.Cells(i + 1, 2).Resize(1, 2).Value2 = pair
    Next
    ThisWorkbook.Save
End Sub

Private Sub RunRow(i As Long, ByRef got As Variant)
    On Error GoTo Failed
    Select Case i
        Case 1
            got = Array(Application.Version, Application.OperatingSystem, ThisWorkbook.Path, Accept.where(), Accept.kit(), Accept.version())
        Case 2
            got = MyLib.addInts(3, 4)
        Case 3
            got = MyLib.addInts(2147483647, 1)
        Case 4
            work.Range("A1:D10").Value2 = Accept.sample()
            got = MyLib.scaleBy(work.Range("A1:D10").Value2, 3)
        Case 5
            got = MyLib.summarize(work.Range("A1:D10").Value2)
        Case 6
            got = MyLib.greet("J" & ChrW(246) & "rg " & ChrW(&HD83D) & ChrW(&HDE00))
        Case 7
            got = MyLib.greet("")
        Case 8
            got = MyLib.twice(work.Range("A1:D10").Value2)
        Case 9
            v = work.Range("A1:D10").Value2
            MyLib.normalizeRows v
            got = v
        Case 10
            got = MyLib.summarize(Union(work.Range("A1"), work.Range("C3")))
        Case 11
            got = Array(Accept.alias(1), Accept.error(1), Accept.lib(1), Accept.ptrsafe(1), Accept.step(1))
        Case 12
            work.Range("F1").Formula2 = "=addInts(A1,B1)"
            got = work.Range("F1").Value2
        Case 13
            work.Range("F3").Formula2 = "=scaleBy(A1:D10,3)"
            got = work.Range("F3").Resize(10, 4).Value2
        Case 14
            work.Range("K1").Formula2 = "=summarize(A1:D10)"
            got = work.Range("K1").Resize(2, 2).Value2
        Case 15
            work.Range("A12").Value2 = "J" & ChrW(246) & "rg"
            work.Range("F14").Formula2 = "=greet(A12)"
            got = work.Range("F14").Value2
        Case 16
            work.Range("K5").Formula2 = "=twice(A1:D10)"
            got = work.Range("K5").Resize(10, 4).Value2
        Case 17
            work.Range("AA1").Formula2 = "=build()"
            got = work.Range("AA1").Value2
        Case 18
            v = Array(1#, 3#)
            MyLib.normalizeRows v
            got = Array(TypeName(v), v(1, 1), v(1, 2))
        Case 19
            v = 4#
            MyLib.normalizeRows v
            got = v
        Case 20
            ReDim dd(1 To 2, 1 To 2)
            dd(1, 1) = 1
            dd(1, 2) = 3
            dd(2, 1) = 2
            dd(2, 2) = 2
            MyLib.normalizeRows dd
            got = Array(TypeName(dd), dd(1, 1), dd(1, 2), dd(2, 1), dd(2, 2))
        Case 21
            ReDim ll(1 To 1, 1 To 2)
            ll(1, 1) = 1
            ll(1, 2) = 3
            MyLib.normalizeRows ll
        Case 22
            got = Array(TypeName(ll), ll(1, 1), ll(1, 2))
        Case 23
            v = work.Range("A1:B2").Value2
            Accept.pair v, v
            got = v
        Case 24
            ReDim dd(1 To 2, 1 To 2)
            dd(1, 1) = 1
            dd(1, 2) = 2
            dd(2, 1) = 3
            dd(2, 2) = 4
            Accept.pair dd, dd
            got = Array(TypeName(dd), dd(1, 1), dd(1, 2), dd(2, 1), dd(2, 2))
        Case 25
            MyLib_Put work.Range("P1"), Array(1, 2, 3)
            got = work.Range("P1:R2").Value2
        Case 26
            MyLib_Put work.Range("P4"), Accept.oneRow()
            got = work.Range("P4:R5").Value2
        Case 27
            MyLib_Put work.Range("P8"), Array()
        Case 28
            MyLib_Put work.Range("P8"), Accept.zeroRows()
        Case 29
            got = work.Range("P8:R10").Value2
        Case 30
            work.Range("S1:S14").NumberFormat = "@"
            work.Range("S1:S14").Value2 = Accept.texts()
            work.Range("T1:T14").Formula2 = "=S1*2"
            work.Range("U1").Formula2 = "=acceptTwice(S1:S14)"
            got = work.Range("S1:U14").Value2
        Case 31
            work.Range("W3").Value2 = 1E+308
            work.Range("X3").Formula2 = "=acceptTwice(W3)"
            got = work.Range("W1:Y3").Value2
        Case 32
            k = 0
            On Error Resume Next
            v = 1 / k
            v = Accept.addLongs(1, 2)
            got = Err.Number
            Err.Clear
            On Error GoTo Failed
        Case 33
            got = MyLib_SelfCheck()
        Case 34
            got = Gone.ping()
        Case 35
            got = Gone.ping()
        Case 36
            got = Bits.ping()
        Case 37
            got = Stale.ping(1)
        Case 38
            got = MyLib.addInts(1, 2)
        Case 39
            mark = Timer
            For k = 1 To 100000
            v = Accept.addLongs(k, 1)
            Next
            mark = Timer - mark
            got = v
        Case 40
            mark = Timer
            For k = 1 To 100000
            v = MyLib.addInts(k, 1)
            Next
            mark = Timer - mark
            got = v
        Case 41
            v = Accept.excelNames()
            unknownCount = 0
            unknownNames = ""
            On Error Resume Next
            For k = LBound(v) To UBound(v)
            work.Range("Z1").ClearContents
            res = ""
            work.Range("Z1").Formula2 = "=" & v(k) & "()"
            res = CStr(work.Range("Z1").Value2)
            If res = "Error 2029" Then
            unknownCount = unknownCount + 1
            unknownNames = unknownNames & " " & v(k)
            End If
            Next
            On Error GoTo Failed
            work.Range("Z1").ClearContents
            got = Array(unknownCount, UBound(v) - LBound(v) + 1, unknownNames)
        Case 42
            MyLib_Put work.Range("W1"), Accept.specials()
            work.Range("W2").Formula2 = "=specials()"
            got = work.Range("W1:Y2").Value2
        Case 43
            Set bigBook = Workbooks.Add
            Set bigSheet = bigBook.Worksheets(1)
            bigData = Accept.big(200000, 96)
            got = Array(UBound(bigData, 1), UBound(bigData, 2))
        Case 44
            mark = Timer
            MyLib_Put bigSheet.Range("A1"), bigData
            mark = Timer - mark
            bigData = Empty
            got = Array(bigSheet.Range("A1").Value2, bigSheet.Range("CR200000").Value2, bigSheet.Range("A200001").Value2)
        Case 45
            mark = Timer
            v = bigSheet.Range("A1:CR200000").Value2
            mark = Timer - mark
            got = Accept.digest("z-read", v)
        Case 46
            mark = Timer
            res = MyLib.scaleBy(v, 3)
            mark = Timer - mark
            got = Accept.digest("z-return", res)
        Case 47
            mark = Timer
            res = MyLib.twice(v)
            mark = Timer - mark
            got = Accept.digest("z-twice", res)
        Case 48
            mark = Timer
            MyLib.normalizeRows v
            mark = Timer - mark
            got = Accept.digest("z-writeback", v)
        Case 49
            bigBook.Close False
            Set bigSheet = Nothing
            Set bigBook = Nothing
            v = Empty
            res = Empty
            got = "closed"
        Case 50
            got = Accept.cost(20000, 96)
        Case 51
            got = MeasureScale()
        Case 52
            Accept_Unload
            FileCopy ThisWorkbook.Path & "\AcceptNext.dll", ThisWorkbook.Path & "\Accept.dll"
            got = Accept.version()
        Case 53
            v = work.Range("AA1").Value2
            Application.CalculateFull
            got = Array(v, work.Range("AA1").Value2)
        Case 54
            dllName = "Accept.dll"
            frees = 0
            For k = 1 To 1000
            handle = GetModuleHandleW(StrPtr(dllName))
            If handle <> 0 Then
            If FreeLibrary(handle) <> 0 Then
            frees = frees + 1
            End If
            End If
            Next
            handle = GetModuleHandleW(StrPtr(dllName))
            v = Accept.version()
            got = Array(frees, handle = 0, v)
        Case 55
            got = Accept.version()
        Case 56
            v = Accept.xlmNames()
            xlmRefused = 0
            xlmAccepted = 0
            xlmFree = 0
            xlmNames = ""
            xlmShown = ""
            xlmStep = "absent"
            On Error Resume Next
            For k = LBound(v) To UBound(v)
            work.Range("Z1").ClearContents
            res = ""
            work.Range("Z1").Formula2 = "=" & v(k) & "()"
            xlmCode = Err.Number
            Err.Clear
            If xlmCode <> 0 Then
            res = "refused"
            xlmRefused = xlmRefused + 1
            xlmNames = xlmNames & " " & v(k) & "(" & xlmCode & ")"
            End If
            If xlmCode = 0 Then
            res = CStr(work.Range("Z1").Value2)
            Err.Clear
            If res = "Error 2029" Then
            xlmFree = xlmFree + 1
            End If
            If res <> "Error 2029" Then
            xlmAccepted = xlmAccepted + 1
            xlmShown = xlmShown & " " & v(k) & "(" & Left(res, 20) & ")"
            End If
            End If
            If v(k) = "step" Then
            xlmStep = Left(res, 20)
            End If
            Next
            work.Range("Z1").ClearContents
            res = ""
            work.Range("Z1").Formula2 = "=" & "nimvbaprobe" & "()"
            xlmCode = Err.Number
            Err.Clear
            If xlmCode <> 0 Then
            res = "refused"
            End If
            If xlmCode = 0 Then
            res = CStr(work.Range("Z1").Value2)
            End If
            On Error GoTo Failed
            work.Range("Z1").ClearContents
            got = Array(xlmRefused, xlmFree, xlmNames, xlmStep, res, xlmShown, UBound(v) - LBound(v) + 1, xlmAccepted)
    End Select
    Exit Sub
Failed:
    got = "ERROR " & Err.Number & " " & Err.Source & ": " & Err.Description
End Sub

Private Function Judge(id As String, got As Variant, rowSeconds As Double, _
        markSeconds As Double) As Variant
    Dim failure As String
    On Error GoTo Failed
    Judge = Accept.check(id, got, ThisWorkbook.Path, rowSeconds, markSeconds)
    Exit Function
Failed:
    ' Err first: Shown handles errors of its own, which clears it.
    failure = "ERROR " & Err.Number & " " & Err.Source & ": " & Err.Description
    Judge = Array("NO VERDICT", failure & "; got " & Shown(got))
End Function
Private Function MeasureScale() As String
    Const rows As Long = 20000, columns As Long = 96, cellRows As Long = 2000
    Dim scratch As Workbook, target As Range, seed As Variant, data As Variant
    Dim vbaScaled() As Double, dllScaled As Variant
    Dim vbaMedians() As Double, dllMedians As Variant
    Dim sorted(1 To columns) As Double, report As String
    Dim r As Long, c As Long, k As Long, passes As Long
    Dim value As Double, started As Double, elapsed As Double
    Dim updating As Boolean, calculation As XlCalculation
    updating = Application.ScreenUpdating
    calculation = Application.Calculation
    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Set scratch = Workbooks.Add(xlWBATWorksheet)
    Set target = scratch.Worksheets(1).Range("A1").Resize(rows, columns)
    value = Rnd(-1)
    Randomize 1
    ReDim seed(1 To rows, 1 To columns)
    For r = 1 To rows
        For c = 1 To columns
            seed(r, c) = CDbl(Int(Rnd * 1000000#))
        Next c
    Next r
    target.Value2 = seed

    passes = 0
    started = Timer
    Do
        data = target.Value2
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    report = "seconds: " & ScalePart("read 20000 x 96", elapsed, passes)

    passes = 0
    started = Timer
    Do
        ReDim vbaScaled(1 To rows, 1 To columns)
        For r = 1 To rows
            For c = 1 To columns
                value = data(r, c)
                vbaScaled(r, c) = value * 3#
            Next c
        Next r
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    report = report & ", " & ScalePart("times 3 VBA 20000 x 96", elapsed, passes)

    passes = 0
    started = Timer
    Do
        dllScaled = MyLib.scaleBy(data, 3#)
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    report = report & ", " & ScalePart("times 3 DLL 20000 x 96", elapsed, passes)

    If UBound(dllScaled, 1) <> rows Or UBound(dllScaled, 2) <> columns Then
        MeasureScale = "FAIL: times 3: the DLL result has the wrong size"
        GoTo Cleanup
    End If
    For r = 1 To rows
        For c = 1 To columns
            If dllScaled(r, c) <> vbaScaled(r, c) Then
                MeasureScale = "FAIL: times 3 differs at row " & r & ", column " & c
                GoTo Cleanup
            End If
        Next c
    Next r

    passes = 0
    started = Timer
    Do
        target.Value2 = dllScaled
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    report = report & ", " & ScalePart("write 20000 x 96", elapsed, passes)

    passes = 0
    started = Timer
    Do
        ReDim vbaMedians(1 To rows, 1 To 1)
        For r = 1 To rows
            For c = 1 To columns
                value = data(r, c)
                k = c - 1
                Do While k >= 1
                    If sorted(k) <= value Then
                        Exit Do
                    End If
                    sorted(k + 1) = sorted(k)
                    k = k - 1
                Loop
                sorted(k + 1) = value
            Next c
            vbaMedians(r, 1) = (sorted(columns \ 2) + sorted(columns \ 2 + 1)) / 2#
        Next r
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    report = report & ", " & ScalePart("median VBA 20000 x 96", elapsed, passes)

    passes = 0
    started = Timer
    Do
        dllMedians = Accept.rowMedians(data)
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    report = report & ", " & ScalePart("median DLL 20000 x 96", elapsed, passes)

    If UBound(dllMedians, 1) <> rows Or UBound(dllMedians, 2) <> 1 Then
        MeasureScale = "FAIL: median: the DLL result has the wrong size"
        GoTo Cleanup
    End If
    For r = 1 To rows
        If dllMedians(r, 1) <> vbaMedians(r, 1) Then
            MeasureScale = "FAIL: median differs at row " & r
            GoTo Cleanup
        End If
    Next r

    passes = 0
    started = Timer
    Do
        target.Offset(0, columns).Resize(rows, 1).Value2 = dllMedians
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    report = report & ", " & ScalePart("write 20000 x 1", elapsed, passes)

    target.Value2 = seed
    passes = 0
    started = Timer
    Do
        For r = 1 To cellRows
            For c = 1 To columns
                value = target.Cells(r, c).Value2
                target.Cells(r, c).Value2 = value * 3#
            Next c
        Next r
        passes = passes + 1
        elapsed = ScaleElapsed(started)
    Loop While elapsed < 0.5
    MeasureScale = report & ", " & ScalePart("cell by cell 2000 x 96", elapsed, passes)
Cleanup:
    On Error Resume Next
    If Not scratch Is Nothing Then
        scratch.Close False
    End If
    Application.Calculation = calculation
    Application.ScreenUpdating = updating
    Exit Function
Failed:
    MeasureScale = "ERROR " & Err.Number & " " & Err.Source & ": " & Err.Description
    Resume Cleanup
End Function

' One measurement: the seconds of one pass, and how many passes were timed.
Private Function ScalePart(label As String, elapsed As Double, passes As Long) As String
    ScalePart = label & "=" & Trim$(Str$(elapsed / passes)) & ", passes=" & passes
End Function

Private Function ScaleElapsed(started As Double) As Double
    ScaleElapsed = Timer - started
    If ScaleElapsed < 0 Then
        ScaleElapsed = ScaleElapsed + 86400#
    End If
End Function


' What value holds as one line: a value, a list or a table, cut at 200 characters.
Private Function Shown(value As Variant) As String
    Dim s As String, r As Long, c As Long
    On Error GoTo Unshown
    If Not IsArray(value) Then
        s = Piece(value)
    ElseIf IsTable(value) Then
        For r = LBound(value, 1) To UBound(value, 1)
            If r > LBound(value, 1) Then
                s = s & "; "
            End If
            For c = LBound(value, 2) To UBound(value, 2)
                If c > LBound(value, 2) Then
                    s = s & ", "
                End If
                s = s & Piece(value(r, c))
                If Len(s) > 200 Then
                    Exit For
                End If
            Next
            If Len(s) > 200 Then
                Exit For
            End If
        Next
    Else
        For r = LBound(value) To UBound(value)
            If r > LBound(value) Then
                s = s & ", "
            End If
            s = s & Piece(value(r))
            If Len(s) > 200 Then
                Exit For
            End If
        Next
    End If
    If Len(s) > 200 Then
        s = Left$(s, 197) & "..."
    End If
    Shown = s
    Exit Function
Unshown:
    Shown = Left$(s, 150) & " (cannot show the rest: error " & Err.Number & ")"
End Function

' One element: text in quotes, Empty, Null, an error, the type of an object or array, or as CStr.
Private Function Piece(x As Variant) As String
    If IsObject(x) Or IsArray(x) Then
        Piece = "<" & TypeName(x) & ">"
    ElseIf IsNull(x) Then
        Piece = "Null"
    ElseIf IsEmpty(x) Then
        Piece = "Empty"
    ElseIf VarType(x) = vbString Then
        Piece = """" & Replace(Replace(x, vbCr, " "), vbLf, " ") & """"
    ElseIf IsError(x) Then
        Piece = ErrorText(x)
    Else
        Piece = CStr(x)
    End If
End Function

' An Excel error value as "<Error N>", or "<Error>" when the number will not convert.
Private Function ErrorText(x As Variant) As String
    On Error Resume Next
    ErrorText = "<Error " & CLng(x) & ">"
    If Err.Number <> 0 Then
        ErrorText = "<Error>"
    End If
End Function

' Whether value is an array of two dimensions or more.
Private Function IsTable(value As Variant) As Boolean
    Dim upper As Long
    On Error Resume Next
    upper = UBound(value, 2)
    IsTable = Err.Number = 0
End Function
