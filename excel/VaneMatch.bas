Attribute VB_Name = "VaneMatch"
Option Explicit
' Orders turbine vanes around a ring so the flow areas are as equal as possible.
' Same method as vane_match.py:
'   area(k) = cc of the vane in slot k + cv of the vane in slot k+1 (wrapping)

Private Const SEARCH_SECONDS As Double = 5
Private Const ERR_INPUT As Long = -2147220991   ' vbObjectError + 513

' Ribbon button.
Public Sub VaneMatch_Ribbon(control As Object)
    MatchVanes
End Sub

' Also available from the macro list (Alt+F8, type MatchVanes).
Public Sub MatchVanes()
    Dim src As Range, suggested As String, ws As Worksheet, msg As String
    If ActiveWorkbook Is Nothing Then
        MsgBox "Open the workbook with your vane list first.", vbExclamation, "Match Vanes"
        Exit Sub
    End If
    If TypeName(Selection) = "Range" Then
        If Selection.Rows.Count = 1 And Selection.Columns.Count = 1 Then
            suggested = Selection.CurrentRegion.Address
        Else
            suggested = Selection.Address
        End If
    End If
    On Error Resume Next    ' Cancel returns False, which cannot be Set
    Set src = Application.InputBox("Select the vane list: columns id, cc, cv." & vbLf & _
        "A header row is optional.", "Match Vanes", suggested, Type:=8)
    On Error GoTo 0
    If src Is Nothing Then Exit Sub

    On Error GoTo Failed
    Application.StatusBar = "Matching vanes..."
    Set ws = MatchRange(src, SEARCH_SECONDS)
    Application.StatusBar = False
    ws.Activate
    Exit Sub
Failed:
    msg = Err.Description
    Application.StatusBar = False
    MsgBox msg, vbExclamation, "Match Vanes"
End Sub

' Matches the vanes listed in src and returns the new results sheet.
Public Function MatchRange(src As Range, seconds As Double) As Worksheet
    Dim ids() As Variant, cc() As Double, cv() As Double, n As Long
    Dim ring() As Long, limStd As Double, limSpread As Double, proven As Boolean
    ReadVanes src, ids, cc, cv, n
    Solve cc, cv, n, seconds, ring, limStd, limSpread, proven
    Set MatchRange = WriteResults(src.Worksheet, ids, cc, cv, n, ring, limStd, limSpread, proven)
End Function

Private Sub ReadVanes(src As Range, ids() As Variant, cc() As Double, cv() As Double, n As Long)
    Dim rng As Range, data As Variant, r As Long, c As Long, k As Long, first As Long
    Dim cId As Long, cCc As Long, cCv As Long, nId As Long, nCc As Long, nCv As Long
    Dim where As String

    If src.Areas.Count > 1 Then Err.Raise ERR_INPUT, , "Select one block of cells."
    Set rng = Application.Intersect(src, src.Worksheet.UsedRange)
    If rng Is Nothing Then Err.Raise ERR_INPUT, , "The selection is empty."
    If rng.Columns.Count < 3 Then Err.Raise ERR_INPUT, , "Select three columns: id, cc, cv."
    If rng.Rows.Count < 2 Then Err.Raise ERR_INPUT, , "Need at least 2 vanes."
    data = rng.Value2

    ' Use the header names if all three are there, otherwise the first 3 columns.
    cId = 1: cCc = 2: cCv = 3: first = 1
    For c = 1 To UBound(data, 2)
        If VarType(data(1, c)) = vbString Then
            Select Case LCase(Trim(data(1, c)))
                Case "id": nId = c
                Case "cc": nCc = c
                Case "cv": nCv = c
            End Select
        End If
    Next c
    If nId > 0 And nCc > 0 And nCv > 0 Then
        cId = nId: cCc = nCc: cCv = nCv: first = 2
    ElseIf VarType(data(1, 2)) = vbString And VarType(data(1, 3)) = vbString Then
        first = 2
    End If

    ReDim ids(0 To UBound(data, 1)), cc(0 To UBound(data, 1)), cv(0 To UBound(data, 1))
    n = 0
    For r = first To UBound(data, 1)
        If Not (IsEmpty(data(r, cId)) And IsEmpty(data(r, cCc)) And IsEmpty(data(r, cCv))) Then
            where = " in row " & (rng.Row + r - 1) & "."
            If IsError(data(r, cId)) Then Err.Raise ERR_INPUT, , "Bad vane id" & where
            If Trim(CStr(data(r, cId))) = "" Then Err.Raise ERR_INPUT, , "Missing vane id" & where
            If VarType(data(r, cCc)) <> vbDouble Then Err.Raise ERR_INPUT, , "cc is not a number" & where
            If VarType(data(r, cCv)) <> vbDouble Then Err.Raise ERR_INPUT, , "cv is not a number" & where
            For k = 0 To n - 1
                If Trim(CStr(ids(k))) = Trim(CStr(data(r, cId))) Then
                    Err.Raise ERR_INPUT, , "Duplicate vane id " & CStr(ids(k)) & where
                End If
            Next k
            ids(n) = data(r, cId): cc(n) = data(r, cCc): cv(n) = data(r, cCv)
            n = n + 1
        End If
    Next r
    If n < 2 Then Err.Raise ERR_INPUT, , "Need at least 2 vanes."
End Sub

Private Function WriteResults(src As Worksheet, ids() As Variant, cc() As Double, cv() As Double, _
        n As Long, ring() As Long, limStd As Double, limSpread As Double, proven As Boolean) As Worksheet
    Dim ws As Worksheet, k As Long, v As Long, nxt As Long, areas As String
    Set ws = src.Parent.Worksheets.Add(After:=src)
    ws.Name = FreeName(src.Parent)
    ws.Range("A1:E1").Value = Array("Slot", "Vane id", "cc", "cv", "Area to next")
    For k = 0 To n - 1
        v = ring(k)
        ws.Cells(k + 2, 1).Value = k + 1
        If VarType(ids(v)) = vbString Then ws.Cells(k + 2, 2).NumberFormat = "@"
        ws.Cells(k + 2, 2).Value = ids(v)
        ws.Cells(k + 2, 3).Value = cc(v)
        ws.Cells(k + 2, 4).Value = cv(v)
        nxt = (k + 1) Mod n + 2
        ws.Cells(k + 2, 5).Formula = "=C" & (k + 2) & "+D" & nxt
    Next k
    areas = "E2:E" & (n + 1)
    ws.Range("G1:I1").Value = Array("Summary", "Result", "Theoretical limit")
    ws.Range("G2").Value = "Mean area"
    ws.Range("H2").Formula = "=AVERAGE(" & areas & ")"
    ws.Range("G3").Value = "Standard deviation"
    ws.Range("H3").Formula = "=STDEVP(" & areas & ")"
    ws.Range("I3").Value = limStd
    ws.Range("G4").Value = "Max - min"
    ws.Range("H4").Formula = "=MAX(" & areas & ")-MIN(" & areas & ")"
    ws.Range("I4").Value = limSpread
    ws.Range("G5").Value = "Std dev proven optimal"
    ws.Range("H5").Value = IIf(proven, "Yes", "No, compare with limit")
    ws.Range("E2:E" & (n + 1)).NumberFormat = "0.0000"
    ws.Range("H2:I4").NumberFormat = "0.00000"
    ws.Range("A1:I1").Font.Bold = True
    ws.Columns("A:I").AutoFit
    Set WriteResults = ws
End Function

Private Function FreeName(wb As Workbook) As String
    Dim k As Long, candidate As String, sh As Object, taken As Boolean
    Do
        k = k + 1
        candidate = "Vane Order" & IIf(k > 1, " " & k, "")
        taken = False
        For Each sh In wb.Sheets
            If LCase(sh.Name) = LCase(candidate) Then taken = True
        Next sh
    Loop While taken
    FreeName = candidate
End Function

Private Sub Solve(cc() As Double, cv() As Double, n As Long, seconds As Double, ring() As Long, _
        limStd As Double, limSpread As Double, proven As Boolean)
    Dim c() As Double, v() As Double, succ() As Long, byC() As Long, byV() As Long
    Dim cur() As Long, trial() As Long, curCost As Double, bestCost As Double, t As Double
    Dim mc As Double, mv As Double, scaleSq As Double, bound As Double, d As Double
    Dim hi As Double, lo As Double, sumSq As Double, started As Double
    Dim i As Long, j As Long, k As Long, tmp As Long

    started = Timer
    For i = 0 To n - 1
        mc = mc + cc(i) / n: mv = mv + cv(i) / n
    Next i
    ' Centred values: sum of squares = constant + 2 * sum(c(i) * v(next)).
    ReDim c(0 To n - 1), v(0 To n - 1), succ(0 To n - 1)
    For i = 0 To n - 1
        c(i) = cc(i) - mc: v(i) = cv(i) - mv
        scaleSq = scaleSq + c(i) * c(i) + v(i) * v(i)
    Next i

    ' Ideal pairing: smallest cc with largest cv, and so on. Gives the limits.
    SortIndex c, n, byC
    SortIndex v, n, byV
    For i = 0 To n - 1
        succ(byC(i)) = byV(n - 1 - i)
        d = c(byC(i)) + v(byV(n - 1 - i))
        bound = bound + c(byC(i)) * v(byV(n - 1 - i))
        sumSq = sumSq + d * d
        If i = 0 Or d > hi Then hi = d
        If i = 0 Or d < lo Then lo = d
    Next i
    limStd = Sqr(sumSq / n)
    limSpread = hi - lo

    MergeLoops c, v, n, succ, ring
    Descend ring, c, v, n, 0.000000000001 * scaleSq, started, seconds
    bestCost = RingCost(ring, c, v, n)
    CopyRing ring, cur, n
    curCost = bestCost
    Rnd -1
    Randomize 1
    Do While n > 3 And bestCost > bound + 0.000000001 * scaleSq And Elapsed(started) < seconds
        CopyRing cur, trial, n
        For k = 1 To 1 + Int(Rnd * 3)
            i = Int(Rnd * n)
            j = (i + 1 + Int(Rnd * (n - 1))) Mod n
            tmp = trial(i): trial(i) = trial(j): trial(j) = tmp
        Next k
        Descend trial, c, v, n, 0.000000000001 * scaleSq, started, seconds
        t = RingCost(trial, c, v, n)
        If t < bestCost Then
            CopyRing trial, ring, n
            bestCost = t
        End If
        ' Occasionally accept a worse ring to escape local optima.
        If t <= curCost Or Rnd < 0.05 Then
            CopyRing trial, cur, n
            curCost = t
        End If
    Loop
    proven = bestCost <= bound + 0.000000001 * scaleSq
End Sub

' Join the loops of succ into one ring using the cheapest successor swaps.
Private Sub MergeLoops(c() As Double, v() As Double, n As Long, succ() As Long, ring() As Long)
    Dim label() As Long, loops As Long, i As Long, j As Long, s As Long
    Dim bi As Long, bj As Long, d As Double, best As Double
    ReDim label(0 To n - 1)
    Do
        For i = 0 To n - 1: label(i) = 0: Next i
        loops = 0
        For s = 0 To n - 1
            If label(s) = 0 Then
                loops = loops + 1
                i = s
                Do While label(i) = 0
                    label(i) = loops
                    i = succ(i)
                Loop
            End If
        Next s
        If loops = 1 Then Exit Do
        bi = -1
        For i = 1 To n - 1
            For j = 0 To i - 1
                If label(i) <> label(j) Then
                    d = (c(i) - c(j)) * (v(succ(j)) - v(succ(i)))
                    If bi < 0 Or d < best Then best = d: bi = i: bj = j
                End If
            Next j
        Next i
        s = succ(bi): succ(bi) = succ(bj): succ(bj) = s
    Loop
    ReDim ring(0 To n - 1)
    For i = 1 To n - 1
        ring(i) = succ(ring(i - 1))
    Next i
End Sub

' Exchange neighbouring segments until no exchange helps.
Private Sub Descend(ring() As Long, c() As Double, v() As Double, n As Long, eps As Double, _
        started As Double, seconds As Double)
    Dim a() As Double, b() As Double, old() As Long, i As Long, j As Long, k As Long, p As Long
    Dim mi As Long, mj As Long, mk As Long, best As Double, d As Double, fixedPart As Double
    ReDim a(0 To n - 1), b(0 To n - 1)
    Do
        For k = 0 To n - 1
            a(k) = c(ring(k)): b(k) = v(ring((k + 1) Mod n))
        Next k
        best = -eps: mi = -1
        For i = 0 To n - 3
            If Elapsed(started) >= seconds Then Exit For
            For j = i + 1 To n - 2
                fixedPart = a(i) * (b(j) - b(i)) - a(j) * b(j)
                For k = j + 1 To n - 1
                    d = fixedPart + a(j) * b(k) + a(k) * (b(i) - b(k))
                    If d < best Then best = d: mi = i: mj = j: mk = k
                Next k
            Next j
        Next i
        If mi < 0 Then Exit Do
        CopyRing ring, old, n
        p = mi + 1
        For k = mj + 1 To mk: ring(p) = old(k): p = p + 1: Next k
        For k = mi + 1 To mj: ring(p) = old(k): p = p + 1: Next k
    Loop While Elapsed(started) < seconds
End Sub

Private Function RingCost(ring() As Long, c() As Double, v() As Double, n As Long) As Double
    Dim k As Long, total As Double
    For k = 0 To n - 1
        total = total + c(ring(k)) * v(ring((k + 1) Mod n))
    Next k
    RingCost = total
End Function

Private Sub CopyRing(src() As Long, dst() As Long, n As Long)
    Dim k As Long
    ReDim dst(0 To n - 1)
    For k = 0 To n - 1: dst(k) = src(k): Next k
End Sub

' idx lists the positions of x from smallest to largest value.
Private Sub SortIndex(x() As Double, n As Long, idx() As Long)
    Dim i As Long, j As Long
    ReDim idx(0 To n - 1)
    For i = 1 To n - 1
        j = i
        Do While j > 0
            If x(idx(j - 1)) <= x(i) Then Exit Do
            idx(j) = idx(j - 1)
            j = j - 1
        Loop
        idx(j) = i
    Next i
End Sub

Private Function Elapsed(started As Double) As Double
    Elapsed = Timer - started
    If Elapsed < 0 Then Elapsed = Elapsed + 86400   ' passed midnight
End Function
