Attribute VB_Name = "PFDTools"
'============================================================================
' PFD / PFMEA / Control Plan tools  (ribbon tab "PFD Tools")
'
'  Add Row     - PFMEA / Control Plan: new row below the selected row, inside
'                the same process step (formats, merges, RPN formula, SL #).
'  Delete Row  - removes the selected row from its step.
'  Add Step    - new process step below the selected one. On the PFD sheet the
'                step is also added to the PFMEA and CONTROL PLAN sheets.
'  Delete Step - removes the selected step (on the PFD: from all three sheets).
'  New Control Plan - a new sheet in the Control Plan format (same as the
'                "+" sheet tab).
'
' Source of vbaProject.bin: edit this file, then run build_vba.ps1.
'============================================================================
Option Explicit

Private Const NEW_STEP_ROWS As Long = 3
Private Const PFD_NAME As String = "PFD"
Private Const PFMEA_NAME As String = "PFMEA"
Private Const CP_NAME As String = "CONTROL PLAN"
Public Const TEMPLATE_NAME As String = "CP_TEMPLATE"

' True skips the Yes/No questions (used for automated testing only).
Public Silent As Boolean
Public LastError As String

' ------------------------------------------------------------ ribbon buttons
Public Sub Rb_AddRow(control As Object)
    AddRow
End Sub
Public Sub Rb_DeleteRow(control As Object)
    DeleteRow
End Sub
Public Sub Rb_AddStep(control As Object)
    AddStep
End Sub
Public Sub Rb_DeleteStep(control As Object)
    DeleteStep
End Sub
Public Sub Rb_NewControlPlan(control As Object)
    NewControlPlan
End Sub

' ------------------------------------------------------------ public macros
Public Sub AddRow()
    Dim ws As Worksheet
    If Not ActiveTarget(ws) Then Exit Sub
    On Error GoTo Fail
    BeginWork
    AddRowAt ws, ActiveCell.Row
    FixPrintAreas
    EndWork
    Exit Sub
Fail:
    EndWork
    ShowError "Could not add the row: " & Err.Description
End Sub

Public Sub DeleteRow()
    Dim ws As Worksheet
    If Not ActiveTarget(ws) Then Exit Sub
    On Error GoTo Fail
    BeginWork
    DeleteRowAt ws, ActiveCell.Row
    FixPrintAreas
    EndWork
    Exit Sub
Fail:
    EndWork
    ShowError "Could not delete the row: " & Err.Description
End Sub

Public Sub AddStep()
    Dim ws As Worksheet
    If Not ActiveTarget(ws) Then Exit Sub
    On Error GoTo Fail
    BeginWork
    AddStepAt ws, ActiveCell.Row
    FixPrintAreas
    EndWork
    Exit Sub
Fail:
    EndWork
    ShowError "Could not add the step: " & Err.Description
End Sub

Public Sub DeleteStep()
    Dim ws As Worksheet
    If Not ActiveTarget(ws) Then Exit Sub
    On Error GoTo Fail
    BeginWork
    DeleteStepAt ws, ActiveCell.Row
    FixPrintAreas
    EndWork
    Exit Sub
Fail:
    EndWork
    ShowError "Could not delete the step: " & Err.Description
End Sub

' New sheet in the Control Plan format, always added as the last tab.
Public Function NewControlPlan(Optional ByVal blankSheet As Object = Nothing) As Worksheet
    Dim wb As Workbook, t As Worksheet, ns As Worksheet, prevEvents As Boolean, lastSh As Object
    Set wb = ThisWorkbook
    On Error Resume Next
    Set t = wb.Worksheets(TEMPLATE_NAME)
    On Error GoTo 0
    If t Is Nothing Then
        MsgBox "The Control Plan template sheet is missing from this workbook.", vbExclamation, "PFD Tools"
        Exit Function
    End If
    ' Always add the new Control Plan as the last tab, whichever tab was
    ' active (the blank sheet Excel just inserted is ignored).
    Set lastSh = LastVisibleSheet(wb, blankSheet)
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    t.Visible = xlSheetVisible
    t.Copy after:=lastSh
    Set ns = wb.Sheets(lastSh.Index + 1)
    t.Visible = xlSheetVeryHidden
    ns.Name = UniqueName(wb, CP_NAME)
    ns.Activate
    ns.Range("C4").Select
    Application.ScreenUpdating = True
    Application.EnableEvents = prevEvents
    Set NewControlPlan = ns
End Function

Private Function LastVisibleSheet(wb As Workbook, skip As Object) As Object
    Dim i As Long
    For i = wb.Sheets.Count To 1 Step -1
        If wb.Sheets(i).Visible = xlSheetVisible Then
            If skip Is Nothing Then
                Set LastVisibleSheet = wb.Sheets(i): Exit Function
            ElseIf Not wb.Sheets(i) Is skip Then
                Set LastVisibleSheet = wb.Sheets(i): Exit Function
            End If
        End If
    Next i
    Set LastVisibleSheet = wb.Sheets(wb.Sheets.Count)
End Function

' ------------------------------------------------------------ row actions
Public Sub AddRowAt(ws As Worksheet, ByVal r As Long)
    Dim k As String, n As Long, i As Long, s() As Long, e() As Long, hadNums As Boolean
    k = Kind(ws)
    If k = "PFD" Then
        MsgBox "On the PFD each step is one process row plus one ""Moving to"" row." & vbCrLf & _
               "Use Add Step for a new step, or make the row taller for more text.", vbInformation, "PFD Tools"
        Exit Sub
    End If
    Dim hf As Long, hl As Long, hh As Long
    If HistoryRows(ws, k, hf, hl, hh) Then
        If r >= hf And r <= hl Then AddHistoryRow ws, k, r, hl, hh: Exit Sub
    End If
    n = GetBlocks(ws, k, s, e)
    i = FindBlock(r, s, e, n)
    If i = 0 Then NotInBody: Exit Sub
    hadNums = HasSerials(ws, k, s(i), e(i))
    InsertRowsBelow ws, k, s(i), r, e(i), 1
    If hadNums Then Renumber ws, k, s(i), e(i) + 1
    ws.Cells(r + 1, IIf(k = "PFMEA", 4, 6)).Select
End Sub

Public Sub DeleteRowAt(ws As Worksheet, ByVal r As Long)
    Dim k As String, n As Long, i As Long, s() As Long, e() As Long, hadNums As Boolean
    k = Kind(ws)
    If k = "PFD" Then
        MsgBox "On the PFD use Delete Step to remove a whole step.", vbInformation, "PFD Tools"
        Exit Sub
    End If
    Dim hf As Long, hl As Long, hh As Long
    If HistoryRows(ws, k, hf, hl, hh) Then
        If r >= hf And r <= hl Then
            If hf = hl Then
                MsgBox "This is the only row of the table, so it cannot be deleted.", vbInformation, "PFD Tools"
            ElseIf Confirm("Delete row " & r & " and everything typed in it?") Then
                ws.Rows(r).Delete
            End If
            Exit Sub
        End If
    End If
    n = GetBlocks(ws, k, s, e)
    i = FindBlock(r, s, e, n)
    If i = 0 Then NotInBody: Exit Sub
    If s(i) = e(i) Then
        MsgBox "This is the only row of the step. Use Delete Step to remove the whole step.", vbInformation, "PFD Tools"
        Exit Sub
    End If
    If Not Confirm("Delete row " & r & " and everything typed in it?") Then Exit Sub
    hadNums = HasSerials(ws, k, s(i), e(i))
    DeleteRowKeepTop ws, k, s(i), r, e(i)
    If hadNums Then Renumber ws, k, s(i), e(i) - 1
End Sub

' Rows of the PFMEA revision table / Control Plan amendment history:
' hf..hl, below the table title row hh.
Private Function HistoryRows(ws As Worksheet, k As String, hf As Long, hl As Long, hh As Long) As Boolean
    Dim mergedCols As Long
    Select Case k
        Case "PFMEA"
            hh = RowOfText(ws, 10, "REVISION NO.")
            hf = hh + 1
            mergedCols = 2   ' C:D
        Case "CP"
            hh = RowOfText(ws, 10, "AMENDMENT HISTORY")
            hf = hh + 2
            mergedCols = 3   ' C:E
        Case Else
            Exit Function
    End Select
    If ws.Range("C" & hf).MergeArea.Columns.count <> mergedCols Then Exit Function
    hl = hf
    Do While ws.Range("C" & (hl + 1)).MergeArea.Columns.count = mergedCols And hl < hf + 5000
        hl = hl + 1
    Loop
    HistoryRows = True
End Function

Private Sub AddHistoryRow(ws As Worksheet, k As String, ByVal r As Long, ByVal hl As Long, ByVal hh As Long)
    Dim prev As Boolean
    ws.Rows(r + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    ws.Rows(r + 1).RowHeight = ws.Rows(r).RowHeight
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    If k = "PFMEA" Then
        ws.Range("C" & (r + 1) & ":D" & (r + 1)).Merge
        ws.Range("E" & (r + 1) & ":U" & (r + 1)).Merge
    Else
        ws.Range("C" & (r + 1) & ":E" & (r + 1)).Merge
        ' keep the blank block to the right of the amendment table in one piece
        ws.Range("I" & hh & ":P" & (hl + 1)).Merge
    End If
    Application.DisplayAlerts = prev
    ws.Range("B" & (r + 1)).Select
End Sub

' ------------------------------------------------------------ step actions
Public Sub AddStepAt(ws As Worksheet, ByVal r As Long)
    Dim k As String, n As Long, i As Long, s() As Long, e() As Long
    k = Kind(ws)
    n = GetBlocks(ws, k, s, e)
    i = FindBlock(r, s, e, n)
    If i = 0 Then NotInBody: Exit Sub

    If k <> "PFD" Then
        InsertStepAfter ws, k, i, NEW_STEP_ROWS, 0
        Exit Sub
    End If

    ' --- PFD: copy the step's two rows below it, then empty them
    Dim ns As Long, ne As Long, v As Variant, nv As Variant
    v = ws.Cells(s(i), 2).Value
    ws.Rows(s(i) & ":" & e(i)).Copy
    ws.Rows(e(i) + 1).Insert Shift:=xlDown
    Application.CutCopyMode = False
    ns = e(i) + 1: ne = ns + (e(i) - s(i))
    DeleteShapesIn ws, ns, ne
    ClearInputs ws, k, ns, ne
    If i = n Then
        ' the copied step was the last one: its bottom edge is no longer the table edge
        ws.Range("B" & e(i) & ":P" & e(i)).Borders(xlEdgeBottom).Weight = xlThin
    End If
    ' Step number: previous + 10, or halfway (e.g. 25 between 20 and 30).
    If IsNumeric(v) And Not IsEmpty(v) Then
        Dim pv As Double
        pv = v
        v = pv + 10
        If i < n Then
            nv = ws.Cells(ne + 1, 2).Value
            If IsNumeric(nv) And Not IsEmpty(nv) Then
                If nv <= v Then
                    If nv > pv + 1 And Int((pv + nv) / 2) > pv Then v = Int((pv + nv) / 2) Else v = Empty
                End If
            End If
        End If
        If Not IsEmpty(v) Then ws.Cells(ns, 2).Value = v
    End If

    ' --- keep the PFMEA and Control Plan in step with the PFD
    Dim other As Worksheet
    If ws.Name = PFD_NAME Then
        Set other = SheetNamed(PFMEA_NAME)
        If Not other Is Nothing Then
            If Kind(other) = "PFMEA" Then InsertStepAfter other, "PFMEA", i, NEW_STEP_ROWS, ns
        End If
        Set other = SheetNamed(CP_NAME)
        If Not other Is Nothing Then
            If Kind(other) = "CP" Then InsertStepAfter other, "CP", i, NEW_STEP_ROWS, ns
        End If
    End If
    ws.Cells(ns, 3).Select
End Sub

Public Sub DeleteStepAt(ws As Worksheet, ByVal r As Long)
    Dim k As String, n As Long, i As Long, s() As Long, e() As Long, msg As String
    k = Kind(ws)
    n = GetBlocks(ws, k, s, e)
    i = FindBlock(r, s, e, n)
    If i = 0 Then NotInBody: Exit Sub
    If n = 1 Then
        MsgBox "This is the only step on the sheet, so it cannot be deleted.", vbInformation, "PFD Tools"
        Exit Sub
    End If
    msg = "Delete step " & i & " (rows " & s(i) & "-" & e(i) & ") and everything typed in it?"
    If k = "PFD" And ws.Name = PFD_NAME Then
        msg = msg & vbCrLf & vbCrLf & "Step " & i & " is also deleted from the PFMEA and CONTROL PLAN sheets."
    End If
    If Not Confirm(msg) Then Exit Sub

    If k = "PFD" And ws.Name = PFD_NAME Then
        Dim other As Worksheet
        Set other = SheetNamed(PFMEA_NAME)
        If Not other Is Nothing Then
            If Kind(other) = "PFMEA" Then DeleteBlock other, "PFMEA", i
        End If
        Set other = SheetNamed(CP_NAME)
        If Not other Is Nothing Then
            If Kind(other) = "CP" Then DeleteBlock other, "CP", i
        End If
    End If
    DeleteBlock ws, k, i
End Sub

' ------------------------------------------------------------ building blocks
' Copies step `idx` (or the last step) below itself, sizes it to nRows rows and
' empties it. pfdRow > 0 links the new step to that PFD row; 0 leaves it blank.
Private Sub InsertStepAfter(ws As Worksheet, k As String, ByVal idx As Long, ByVal nRows As Long, ByVal pfdRow As Long)
    Dim n As Long, s() As Long, e() As Long, s0 As Long, e0 As Long, ns As Long, ne As Long
    Dim hadNums As Boolean, linked As Boolean
    n = GetBlocks(ws, k, s, e)
    If n = 0 Then Exit Sub
    If idx > n Then idx = n
    s0 = s(idx): e0 = e(idx)
    hadNums = HasSerials(ws, k, s0, e0)
    linked = ws.Cells(s0, 2).HasFormula

    ws.Rows(s0 & ":" & e0).Copy
    ws.Rows(e0 + 1).Insert Shift:=xlDown
    Application.CutCopyMode = False
    ns = e0 + 1: ne = ns + (e0 - s0)
    DeleteShapesIn ws, ns, ne

    If ne - ns + 1 > nRows Then
        ws.Rows((ns + nRows) & ":" & ne).Delete
        ne = ns + nRows - 1
    ElseIf ne - ns + 1 < nRows Then
        InsertRowsBelow ws, k, ns, ne, ne, nRows - (ne - ns + 1)
        ne = ns + nRows - 1
    End If

    ClearInputs ws, k, ns, ne
    Dim c As Variant
    For Each c In LinkCols(k)
        If linked And pfdRow > 0 Then
            ws.Range(c & ns).Formula = LinkFormula(k, CStr(c), pfdRow)
        Else
            ws.Range(c & ns).MergeArea.ClearContents
        End If
    Next c
    If hadNums Then Renumber ws, k, ns, ne
End Sub

' Inserts `count` rows below row `r` inside the step first..last.
Private Sub InsertRowsBelow(ws As Worksheet, k As String, ByVal first As Long, ByVal r As Long, ByVal last As Long, ByVal count As Long)
    Dim j As Long, c As Variant
    For j = 1 To count
        ws.Rows(r + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
        ws.Rows(r + 1).RowHeight = ws.Rows(r).RowHeight
        For Each c In FormulaCols(k)
            If ws.Range(c & r).HasFormula Then ws.Range(c & (r + 1)).FormulaR1C1 = ws.Range(c & r).FormulaR1C1
        Next c
        last = last + 1
        Remerge ws, k, first, last
        r = r + 1
    Next j
End Sub

' Deletes row r of the step first..last, keeping the merged step cells' contents.
Private Sub DeleteRowKeepTop(ws As Worksheet, k As String, ByVal first As Long, ByVal r As Long, ByVal last As Long)
    Dim g As Variant, saved() As String, j As Long, groups As Variant
    groups = MergeGroups(k)
    ReDim saved(LBound(groups) To UBound(groups))
    For j = LBound(groups) To UBound(groups)
        saved(j) = ws.Range(Split(groups(j), ":")(0) & first).Formula
    Next j
    ws.Rows(r).Delete
    Remerge ws, k, first, last - 1
    If r = first Then
        For j = LBound(groups) To UBound(groups)
            ws.Range(Split(groups(j), ":")(0) & first).Formula = saved(j)
        Next j
    End If
End Sub

Private Sub DeleteBlock(ws As Worksheet, k As String, ByVal idx As Long)
    Dim n As Long, s() As Long, e() As Long, wasLast As Boolean, bottom As XlBorderWeight
    n = GetBlocks(ws, k, s, e)
    If idx > n Or n < 2 Then Exit Sub
    wasLast = (idx = n)
    bottom = ws.Range("B" & e(idx)).Borders(xlEdgeBottom).Weight
    ws.Rows(s(idx) & ":" & e(idx)).Delete
    If wasLast And k = "PFD" Then
        ws.Range("B" & e(idx - 1) & ":P" & e(idx - 1)).Borders(xlEdgeBottom).Weight = bottom
    End If
End Sub

' Makes every merged step column span first..last again.
Private Sub Remerge(ws As Worksheet, k As String, ByVal first As Long, ByVal last As Long)
    Dim g As Variant, rg As Range, prev As Boolean
    prev = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For Each g In MergeGroups(k)
        Set rg = ws.Range(Split(g, ":")(0) & first & ":" & Split(g, ":")(1) & last)
        If rg.Cells(1, 1).MergeArea.Address <> rg.Address Then
            If rg.Cells.count > 1 Then rg.Merge
        End If
    Next g
    Application.DisplayAlerts = prev
End Sub

' Empties typed values in rows r1..r2 (formulas stay).
Private Sub ClearInputs(ws As Worksheet, k As String, ByVal r1 As Long, ByVal r2 As Long)
    Dim cell As Range
    For Each cell In ws.Range("B" & r1 & ":" & LastCol(k) & r2).Cells
        If cell.MergeArea.Cells(1, 1).Address = cell.Address Then
            If Not cell.HasFormula And Not IsEmpty(cell.Value) Then cell.MergeArea.ClearContents
        End If
    Next cell
End Sub

Private Sub DeleteShapesIn(ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim j As Long, rr As Long
    For j = ws.Shapes.count To 1 Step -1
        rr = ws.Shapes(j).TopLeftCell.Row
        If rr >= r1 And rr <= r2 Then ws.Shapes(j).Delete
    Next j
End Sub

' SL # column holds plain numbers in this step?
Private Function HasSerials(ws As Worksheet, k As String, ByVal r1 As Long, ByVal r2 As Long) As Boolean
    Dim r As Long, v As Variant, col As String, found As Boolean
    col = SerialCol(k)
    If col = "" Then Exit Function
    For r = r1 To r2
        v = ws.Range(col & r).Value
        If Not IsEmpty(v) Then
            If Not IsNumeric(v) Or ws.Range(col & r).HasFormula Then Exit Function
            found = True
        End If
    Next r
    HasSerials = found
End Function

Private Sub Renumber(ws As Worksheet, k As String, ByVal r1 As Long, ByVal r2 As Long)
    Dim r As Long, col As String
    col = SerialCol(k)
    If col = "" Then Exit Sub
    For r = r1 To r2
        ws.Range(col & r).Value = r - r1 + 1
    Next r
End Sub

' ------------------------------------------------------------ sheet layout
' "PFD", "PFMEA", "CP" or "" from the sheet title.
Public Function Kind(ws As Worksheet) As String
    Dim t As String
    On Error Resume Next
    t = UCase$(ws.Range("E2").MergeArea.Cells(1, 1).Text)
    If InStr(t, "PROCESS FLOW") > 0 Then Kind = "PFD": Exit Function
    If InStr(t, "FAILURE") > 0 Then Kind = "PFMEA": Exit Function
    t = UCase$(ws.Range("D2").MergeArea.Cells(1, 1).Text)
    If InStr(t, "CONTROL PLAN") > 0 Then Kind = "CP": Exit Function
    Kind = ""
End Function

' Step blocks of the table body: s(i)..e(i), i = 1..n (column B is merged per step).
Private Function GetBlocks(ws As Worksheet, k As String, s() As Long, e() As Long) As Long
    Dim r As Long, last As Long, n As Long, ma As Range
    Select Case k
        Case "PFD"
            r = 12
            last = 0
        Case "PFMEA"
            r = 10
            last = RowOfText(ws, r, "REVISION NO.") - 1
        Case "CP"
            r = 10
            last = RowOfText(ws, r, "AMENDMENT HISTORY") - 2
        Case Else
            Exit Function
    End Select
    Do
        Set ma = ws.Cells(r, 2).MergeArea
        If k = "PFD" Then
            If ma.Rows.count < 2 Then Exit Do
        ElseIf r > last Then
            Exit Do
        End If
        n = n + 1
        ReDim Preserve s(1 To n)
        ReDim Preserve e(1 To n)
        s(n) = ma.Row
        e(n) = ma.Row + ma.Rows.count - 1
        r = e(n) + 1
        If n > 5000 Then Exit Do
    Loop
    GetBlocks = n
End Function

Private Function FindBlock(ByVal r As Long, s() As Long, e() As Long, ByVal n As Long) As Long
    Dim i As Long
    For i = 1 To n
        If r >= s(i) And r <= e(i) Then FindBlock = i: Exit Function
    Next i
End Function

Private Function RowOfText(ws As Worksheet, ByVal fromRow As Long, ByVal txt As String) As Long
    Dim r As Long, last As Long
    last = ws.UsedRange.Row + ws.UsedRange.Rows.count + 5
    For r = fromRow To last
        If UCase$(Trim$(ws.Cells(r, 2).Text)) = txt Then RowOfText = r: Exit Function
    Next r
    RowOfText = last + 2
End Function

Private Function MergeGroups(k As String) As Variant
    Select Case k
        Case "PFD": MergeGroups = Array("B:B", "N:O", "P:P")
        Case "PFMEA": MergeGroups = Array("B:B")
        Case "CP": MergeGroups = Array("B:B", "C:C", "D:D", "K:L", "N:N", "O:O", "P:P")
    End Select
End Function

Private Function FormulaCols(k As String) As Variant
    If k = "PFMEA" Then FormulaCols = Array("N", "U") Else FormulaCols = Array()
End Function

Private Function LinkCols(k As String) As Variant
    Select Case k
        Case "PFMEA": LinkCols = Array("B")
        Case "CP": LinkCols = Array("B", "C", "D")
        Case Else: LinkCols = Array()
    End Select
End Function

Private Function SerialCol(k As String) As String
    Select Case k
        Case "PFMEA": SerialCol = "C"
        Case "CP": SerialCol = "E"
    End Select
End Function

Private Function LastCol(k As String) As String
    If k = "PFMEA" Then LastCol = "U" Else LastCol = "P"
End Function

Private Function LinkFormula(k As String, col As String, ByVal r As Long) As String
    Dim p As String, b As String, c As String
    p = "'" & PFD_NAME & "'!"
    If k = "PFMEA" Then
        b = p & "B" & r: c = p & "C" & r
        LinkFormula = "=IF(" & c & "="""",IF(" & b & "="""",""""," & b & "&""""),IF(" & b & "=""""," & c & "," & b & "&"" - ""&" & c & "))"
    Else
        b = p & col & r
        LinkFormula = "=IF(" & b & "="""",""""," & b & ")"
    End If
End Function

' ------------------------------------------------------------ helpers
Private Function ActiveTarget(ws As Worksheet) As Boolean
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Function
    Set ws = ActiveSheet
    If Kind(ws) = "" Then
        MsgBox "These buttons work on the PFD, PFMEA and Control Plan sheets.", vbInformation, "PFD Tools"
        Exit Function
    End If
    ActiveTarget = True
End Function

Private Sub NotInBody()
    MsgBox "Click a cell inside a process step of the table (or a row of the revision / amendment table) first.", vbInformation, "PFD Tools"
End Sub

Private Function SheetNamed(nm As String) As Worksheet
    On Error Resume Next
    Set SheetNamed = ThisWorkbook.Worksheets(nm)
End Function

Private Function UniqueName(wb As Workbook, base As String) As String
    Dim j As Long, nm As String, sh As Object, taken As Boolean
    For j = 2 To 999
        nm = base & " " & j
        taken = False
        For Each sh In wb.Sheets
            If StrComp(sh.Name, nm, vbTextCompare) = 0 Then taken = True: Exit For
        Next sh
        If Not taken Then UniqueName = nm: Exit Function
    Next j
    UniqueName = base & " " & Format(Now, "hhmmss")
End Function

Public Sub SetSilent(ByVal v As Boolean)
    Silent = v
End Sub

Private Sub ShowError(ByVal msg As String)
    LastError = msg
    If Not Silent Then MsgBox msg, vbExclamation, "PFD Tools"
End Sub

Public Function GetLastError() As String
    GetLastError = LastError
End Function

Private Function Confirm(ByVal msg As String) As Boolean
    If Silent Then Confirm = True: Exit Function
    Confirm = (MsgBox(msg, vbYesNo + vbQuestion, "PFD Tools") = vbYes)
End Function

' Keeps each sheet's print area (and so its page numbers in Page Break
' Preview) covering the whole table after rows were added or deleted.
Public Sub FixPrintAreas()
    Dim ws As Worksheet, k As String, last As Long, area As String
    Dim n As Long, s() As Long, e() As Long, hf As Long, hl As Long, hh As Long
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        k = Kind(ws)
        last = 0
        Select Case k
            Case "PFD"
                n = GetBlocks(ws, k, s, e)
                If n > 0 Then last = e(n): area = "$B$2:$P$"
            Case "PFMEA"
                If HistoryRows(ws, k, hf, hl, hh) Then last = hl: area = "$B$2:$U$"
            Case "CP"
                If HistoryRows(ws, k, hf, hl, hh) Then last = hl + 1: area = "$B$1:$P$"
        End Select
        If last > 0 Then SetPrintArea ws, area & last
    Next ws
End Sub

' Updates the sheet's print area only when it actually changed.
Private Sub SetPrintArea(ws As Worksheet, ByVal addr As String)
    If StrComp(Replace(ws.PageSetup.PrintArea, "$", ""), Replace(addr, "$", ""), vbTextCompare) <> 0 Then
        ws.PageSetup.PrintArea = addr
    End If
End Sub

Private Sub BeginWork()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
End Sub

Private Sub EndWork()
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
