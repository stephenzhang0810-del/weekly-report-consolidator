Attribute VB_Name = "modConsolidate"
Option Explicit

' Weekly Report Consolidator
' Pulls every source workbook in a folder into one clean table, even when
' each person names or orders their columns differently, then builds a
' summary and a list of anything that needs a human to look at it.

Private Const MASTER_SHEET As String = "Master"
Private Const ISSUES_SHEET As String = "Issues"
Private Const SUMMARY_SHEET As String = "Summary"

' The fields the report needs, in output order
Private Function Fields() As Variant
    Fields = Array("Period", "Plan", "Category", "Employees", "Cost")
End Function

' Every header name people actually used for each field
Private Function FieldAliases() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    d("Period") = Array("period", "month", "week ending", "date")
    d("Plan") = Array("plan", "benefit plan", "plan name")
    d("Category") = Array("category", "benefit type", "type")
    d("Employees") = Array("employees", "headcount", "enrolled", "# enrolled")
    d("Cost") = Array("cost", "amount", "monthly cost ($)", "total cost", "cost ($)")
    Set FieldAliases = d
End Function

Public Sub ConsolidateWeekly()
    Dim folder As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Pick the folder with this week's source files"
        If .Show <> -1 Then Exit Sub
        folder = .SelectedItems(1)
    End With
    If Right(folder, 1) <> Application.PathSeparator Then folder = folder & Application.PathSeparator

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim wsM As Worksheet, wsI As Worksheet
    Set wsM = ResetSheet(MASTER_SHEET)
    Set wsI = ResetSheet(ISSUES_SHEET)
    wsM.Range("A1:F1").Value = Array("Period", "Plan", "Category", "Employees", "Cost", "Source file")
    wsI.Range("A1:C1").Value = Array("Source file", "Row", "Issue")

    Dim aliases As Object
    Set aliases = FieldAliases()

    Dim counts As Object
    Set counts = CreateObject("Scripting.Dictionary")

    Dim outRow As Long, issueRow As Long, f As String
    outRow = 2
    issueRow = 2

    f = Dir(folder & "*.xls*")
    Do While Len(f) > 0
        If f <> ThisWorkbook.Name And Left(f, 2) <> "~$" Then
            ProcessFile folder & f, f, wsM, wsI, aliases, outRow, issueRow, counts
        End If
        f = Dir()
    Loop

    BuildSummary wsM, outRow - 1, counts

    wsM.Columns("A:F").AutoFit
    wsI.Columns("A:C").AutoFit
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox counts.Count & " file(s), " & (outRow - 2) & " row(s) consolidated, " & _
           (issueRow - 2) & " issue(s) to check.", vbInformation, "Done"
End Sub

Private Sub ProcessFile(ByVal path As String, ByVal fname As String, wsM As Worksheet, wsI As Worksheet, _
                        aliases As Object, ByRef outRow As Long, ByRef issueRow As Long, counts As Object)
    Dim wb As Workbook, ws As Worksheet
    Set wb = Workbooks.Open(path, UpdateLinks:=0, ReadOnly:=True)
    Set ws = wb.Worksheets(1)

    Dim headerRow As Long
    headerRow = FindHeaderRow(ws, aliases)
    If headerRow = 0 Then
        LogIssue wsI, issueRow, fname, 0, "Couldn't find a header row"
        wb.Close SaveChanges:=False
        Exit Sub
    End If

    Dim colMap As Object, flds As Variant, i As Long
    Set colMap = MapColumns(ws, headerRow, aliases)
    flds = Fields()
    For i = LBound(flds) To UBound(flds)
        If Not colMap.Exists(flds(i)) Then LogIssue wsI, issueRow, fname, headerRow, "Missing column: " & flds(i)
    Next i

    ' Without a plan and a cost there's nothing usable in the file
    If Not colMap.Exists("Plan") Or Not colMap.Exists("Cost") Then
        wb.Close SaveChanges:=False
        Exit Sub
    End If

    Dim lastRow As Long, r As Long, planVal As String, pulled As Long
    lastRow = ws.Cells(ws.Rows.Count, colMap("Plan")).End(xlUp).Row

    For r = headerRow + 1 To lastRow
        planVal = Trim(CStr(ws.Cells(r, colMap("Plan")).Value))
        If Len(planVal) > 0 And InStr(1, planVal, "total", vbTextCompare) = 0 Then
            For i = LBound(flds) To UBound(flds)
                If colMap.Exists(flds(i)) Then
                    wsM.Cells(outRow, i + 1).Value = CleanValue(CStr(flds(i)), ws.Cells(r, colMap(flds(i))).Value)
                End If
            Next i
            wsM.Cells(outRow, 1).NumberFormat = "yyyy-mm-dd"
            wsM.Cells(outRow, 5).NumberFormat = "#,##0.00"
            wsM.Cells(outRow, 6).Value = fname

            If IsEmpty(wsM.Cells(outRow, 5).Value) Then LogIssue wsI, issueRow, fname, r, "Cost missing or not a number"
            If colMap.Exists("Employees") Then
                If IsEmpty(wsM.Cells(outRow, 4).Value) Then LogIssue wsI, issueRow, fname, r, "Employees missing"
            End If

            outRow = outRow + 1
            pulled = pulled + 1
        End If
    Next r

    counts(fname) = pulled
    wb.Close SaveChanges:=False
End Sub

' First row in the top 15 where at least two cells look like known headers
Private Function FindHeaderRow(ws As Worksheet, aliases As Object) As Long
    Dim r As Long, c As Long, hits As Long, lastCol As Long
    For r = 1 To 15
        hits = 0
        lastCol = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastCol
            If Len(FieldFor(ws.Cells(r, c).Value, aliases)) > 0 Then hits = hits + 1
        Next c
        If hits >= 2 Then
            FindHeaderRow = r
            Exit Function
        End If
    Next r
    FindHeaderRow = 0
End Function

' Field name -> column number, using the first match for each field
Private Function MapColumns(ws As Worksheet, ByVal headerRow As Long, aliases As Object) As Object
    Dim m As Object, c As Long, lastCol As Long, fld As String
    Set m = CreateObject("Scripting.Dictionary")
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        fld = FieldFor(ws.Cells(headerRow, c).Value, aliases)
        If Len(fld) > 0 Then
            If Not m.Exists(fld) Then m(fld) = c
        End If
    Next c
    Set MapColumns = m
End Function

Private Function FieldFor(ByVal headerText As Variant, aliases As Object) As String
    Dim k As Variant, a As Variant, s As String
    s = LCase(Trim(CStr(headerText)))
    If Len(s) = 0 Then Exit Function
    For Each k In aliases.Keys
        For Each a In aliases(k)
            If s = a Then
                FieldFor = CStr(k)
                Exit Function
            End If
        Next a
    Next k
End Function

' Turns "$14,376.00" into 14376, text dates into dates, and tidies plan names
Private Function CleanValue(ByVal fld As String, ByVal v As Variant) As Variant
    Dim s As String
    Select Case fld
        Case "Cost", "Employees"
            If IsEmpty(v) Then
                CleanValue = Empty
            ElseIf VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong Then
                CleanValue = CDbl(v)
            Else
                s = Replace(Replace(Replace(Trim(CStr(v)), "$", ""), ",", ""), " ", "")
                If Len(s) > 0 And IsNumeric(s) Then CleanValue = CDbl(s) Else CleanValue = Empty
            End If
        Case "Period"
            If IsDate(v) Then CleanValue = CDate(v) Else CleanValue = Trim(CStr(v))
        Case "Plan"
            s = Trim(CStr(v))
            s = Replace(s, " - ", "-")
            s = Replace(s, "-", " - ")       ' "Dental-Ortho" and "Dental - Ortho" become the same plan
            Do While InStr(s, "  ") > 0
                s = Replace(s, "  ", " ")
            Loop
            CleanValue = s
        Case Else
            CleanValue = Trim(CStr(v))
    End Select
End Function

Private Sub BuildSummary(wsM As Worksheet, ByVal lastRow As Long, counts As Object)
    Dim ws As Worksheet, cats As Object, r As Long, k As Variant, outRow As Long, startRow As Long
    Set ws = ResetSheet(SUMMARY_SHEET)
    Set cats = CreateObject("Scripting.Dictionary")

    For r = 2 To lastRow
        If Len(CStr(wsM.Cells(r, 3).Value)) > 0 Then cats(CStr(wsM.Cells(r, 3).Value)) = True
    Next r

    ws.Range("A1").Value = "Weekly Benefits Cost Report"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A3:D3").Value = Array("Category", "Employees", "Cost ($)", "Share of cost")
    ws.Range("A3:D3").Font.Bold = True

    startRow = 4
    outRow = startRow
    For Each k In cats.Keys
        ws.Cells(outRow, 1).Value = k
        ws.Cells(outRow, 2).Formula = "=SUMIFS(Master!D:D,Master!C:C,A" & outRow & ")"
        ws.Cells(outRow, 3).Formula = "=SUMIFS(Master!E:E,Master!C:C,A" & outRow & ")"
        ws.Cells(outRow, 3).NumberFormat = "#,##0.00"
        outRow = outRow + 1
    Next k

    ws.Cells(outRow, 1).Value = "Total"
    ws.Cells(outRow, 2).Formula = "=SUM(B" & startRow & ":B" & (outRow - 1) & ")"
    ws.Cells(outRow, 3).Formula = "=SUM(C" & startRow & ":C" & (outRow - 1) & ")"
    ws.Cells(outRow, 3).NumberFormat = "#,##0.00"
    ws.Rows(outRow).Font.Bold = True

    For r = startRow To outRow - 1
        ws.Cells(r, 4).Formula = "=IFERROR(C" & r & "/C$" & outRow & ",0)"
        ws.Cells(r, 4).NumberFormat = "0.0%"
    Next r

    outRow = outRow + 2
    ws.Cells(outRow, 1).Value = "Source file"
    ws.Cells(outRow, 2).Value = "Rows pulled"
    ws.Rows(outRow).Font.Bold = True
    For Each k In counts.Keys
        outRow = outRow + 1
        ws.Cells(outRow, 1).Value = k
        ws.Cells(outRow, 2).Value = counts(k)
    Next k

    outRow = outRow + 2
    ws.Cells(outRow, 1).Value = "Open issues"
    ws.Cells(outRow, 2).Formula = "=COUNTA(Issues!A:A)-1"
    ws.Cells(outRow, 1).Font.Bold = True

    ws.Columns("A:D").AutoFit
    ws.Activate
End Sub

Private Sub LogIssue(wsI As Worksheet, ByRef issueRow As Long, ByVal fname As String, ByVal r As Long, ByVal msg As String)
    wsI.Cells(issueRow, 1).Value = fname
    wsI.Cells(issueRow, 2).Value = r
    wsI.Cells(issueRow, 3).Value = msg
    issueRow = issueRow + 1
End Sub

Private Function ResetSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    Else
        ws.Cells.Clear
    End If
    Set ResetSheet = ws
End Function
