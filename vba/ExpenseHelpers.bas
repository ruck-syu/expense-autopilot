Attribute VB_Name = "ExpenseHelpers"
Option Explicit

' ============================================================================
' Expense Autopilot VBA Helpers
' Compatible with BOTH macOS Excel and Windows Excel (pure VBA Collection &
' arrays only - avoids Windows-only COM dictionary or ActiveX objects).
' ============================================================================

Private Const SOFT_RED_RGB As Long = 13551615       ' RGB(255, 199, 206)
Private Const DARK_RED_RGB As Long = 393372         ' RGB(156, 0, 6)
Private Const NAVY_HEADER_RGB As Long = 6567967     ' RGB(31, 56, 100)
Private Const SECTION_FILL_RGB As Long = 15917529   ' RGB(217, 225, 242)
Private Const TOTAL_FILL_RGB As Long = 16051689     ' RGB(233, 237, 244)
Private Const WHITE_RGB As Long = 16777215          ' RGB(255, 255, 255)
Private Const BLACK_RGB As Long = 0                 ' RGB(0, 0, 0)

' ----------------------------------------------------------------------------
' Public Macro 1: ValidateRows
' Validates Clean sheet rows for date, amount, receipt_id, and category.
' ----------------------------------------------------------------------------
Public Sub ValidateRows()
    Dim ws As Worksheet
    Set ws = FindWorksheet("Clean")
    If ws Is Nothing Then
        MsgBox "Worksheet 'Clean' was not found.", vbExclamation, "Expense Autopilot"
        Exit Sub
    End If

    Dim colDate As Long
    Dim colAmount As Long
    Dim colReceipt As Long
    Dim colCategory As Long

    colDate = FindHeaderColumn(ws, 1, "date")
    colAmount = FindHeaderColumn(ws, 1, "amount_base")
    If colAmount = 0 Then
        colAmount = FindHeaderColumn(ws, 1, "amount_original")
    End If
    colReceipt = FindHeaderColumn(ws, 1, "receipt_id")
    colCategory = FindHeaderColumn(ws, 1, "category")

    If colDate = 0 Or colAmount = 0 Or colReceipt = 0 Or colCategory = 0 Then
        MsgBox "Could not locate all required columns (date, amount_base/amount_original, receipt_id, category) on 'Clean'.", _
               vbExclamation, "Expense Autopilot"
        Exit Sub
    End If

    Dim lastRow As Long
    Dim lastCol As Long
    lastRow = GetLastDataRow(ws)
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Then
        MsgBox "No expense rows found on 'Clean'.", vbInformation, "Validate Rows"
        Exit Sub
    End If

    ' Clear previous validation highlights on data rows
    ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol)).Interior.ColorIndex = xlNone
    ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol)).Font.Color = BLACK_RGB

    Dim invalidRowCount As Long
    Dim badDateCount As Long
    Dim badAmountCount As Long
    Dim badReceiptCount As Long
    Dim badCategoryCount As Long

    Dim r As Long
    Dim rowHasIssue As Boolean
    Dim valDate As Variant
    Dim valAmount As Variant
    Dim valReceipt As String
    Dim valCategory As String

    For r = 2 To lastRow
        rowHasIssue = False

        valDate = ws.Cells(r, colDate).Value
        If IsEmpty(valDate) Or Trim$(CStr(valDate)) = "" Or Not IsDate(valDate) Then
            HighlightCell ws.Cells(r, colDate)
            badDateCount = badDateCount + 1
            rowHasIssue = True
        End If

        valAmount = ws.Cells(r, colAmount).Value
        If IsEmpty(valAmount) Or Not IsNumeric(valAmount) Then
            HighlightCell ws.Cells(r, colAmount)
            badAmountCount = badAmountCount + 1
            rowHasIssue = True
        ElseIf CDbl(valAmount) <= 0# Then
            HighlightCell ws.Cells(r, colAmount)
            badAmountCount = badAmountCount + 1
            rowHasIssue = True
        End If

        valReceipt = UCase$(Trim$(CStr(ws.Cells(r, colReceipt).Value)))
        If valReceipt = "" Or valReceipt = "N/A" Or valReceipt = "NA" Or valReceipt = "NONE" Or valReceipt = "-" Then
            HighlightCell ws.Cells(r, colReceipt)
            badReceiptCount = badReceiptCount + 1
            rowHasIssue = True
        End If

        valCategory = Trim$(CStr(ws.Cells(r, colCategory).Value))
        If valCategory = "" Then
            HighlightCell ws.Cells(r, colCategory)
            badCategoryCount = badCategoryCount + 1
            rowHasIssue = True
        End If

        If rowHasIssue Then
            invalidRowCount = invalidRowCount + 1
        End If
    Next r

    If invalidRowCount = 0 Then
        MsgBox "Validation complete: All " & (lastRow - 1) & " rows passed.", vbInformation, "Validate Rows"
    Else
        MsgBox "Validation found " & invalidRowCount & " row(s) with issues:" & vbCrLf & _
               "  - Invalid/missing date: " & badDateCount & vbCrLf & _
               "  - Missing or <= 0 amount: " & badAmountCount & vbCrLf & _
               "  - Missing/invalid receipt ID: " & badReceiptCount & vbCrLf & _
               "  - Missing category: " & badCategoryCount, _
               vbExclamation, "Validate Rows"
    End If
End Sub

' ----------------------------------------------------------------------------
' Public Macro 2: RefreshSummary
' Rebuilds Category x Month and Spend by Person tables on Summary from Clean
' using pure VBA Collections/arrays and live =SUM(...) formulas.
' ----------------------------------------------------------------------------
Public Sub RefreshSummary()
    Dim wsClean As Worksheet
    Dim wsSummary As Worksheet
    Set wsClean = FindWorksheet("Clean")
    Set wsSummary = FindWorksheet("Summary")

    If wsClean Is Nothing Or wsSummary Is Nothing Then
        MsgBox "Both 'Clean' and 'Summary' worksheets are required.", vbExclamation, "Refresh Summary"
        Exit Sub
    End If

    Dim colCat As Long
    Dim colMonth As Long
    Dim colEmp As Long
    Dim colAmt As Long
    Dim colAnom As Long

    colCat = FindHeaderColumn(wsClean, 1, "category")
    colMonth = FindHeaderColumn(wsClean, 1, "month")
    colEmp = FindHeaderColumn(wsClean, 1, "employee")
    colAmt = FindHeaderColumn(wsClean, 1, "amount_base")
    colAnom = FindHeaderColumn(wsClean, 1, "anomaly_count")

    If colCat = 0 Or colMonth = 0 Or colEmp = 0 Or colAmt = 0 Or colAnom = 0 Then
        MsgBox "Missing required columns (category, month, employee, amount_base, anomaly_count) on 'Clean'.", _
               vbExclamation, "Refresh Summary"
        Exit Sub
    End If

    Dim colDup As Long
    Dim colOver As Long
    Dim colWeekend As Long
    Dim colMissingRcpt As Long
    colDup = FindHeaderColumn(wsClean, 1, "flag_duplicate")
    colOver = FindHeaderColumn(wsClean, 1, "flag_over_limit")
    colWeekend = FindHeaderColumn(wsClean, 1, "flag_weekend")
    colMissingRcpt = FindHeaderColumn(wsClean, 1, "flag_missing_receipt")

    Dim lastRow As Long
    lastRow = GetLastDataRow(wsClean)

    Dim cats As New Collection
    Dim months As New Collection
    Dim emps As New Collection

    Dim r As Long
    Dim sCat As String
    Dim sMonth As String
    Dim sEmp As String

    If lastRow >= 2 Then
        For r = 2 To lastRow
            sCat = Trim$(CStr(wsClean.Cells(r, colCat).Value))
            If sCat = "" Then sCat = "Uncategorised"
            AddUniqueString cats, sCat

            sMonth = Trim$(CStr(wsClean.Cells(r, colMonth).Value))
            If sMonth = "" Then sMonth = "All"
            AddUniqueString months, sMonth

            sEmp = Trim$(CStr(wsClean.Cells(r, colEmp).Value))
            If sEmp = "" Then sEmp = "Unknown"
            AddUniqueString emps, sEmp
        Next r
    End If

    If cats.Count = 0 Then AddUniqueString cats, "Uncategorised"
    If months.Count = 0 Then AddUniqueString months, "All"
    If emps.Count = 0 Then AddUniqueString emps, "(No data)"

    Dim catArr() As String
    Dim monthArr() As String
    Dim empArr() As String
    catArr = CollectionToArray(cats)
    monthArr = CollectionToArray(months)
    empArr = CollectionToArray(emps)
    SortStringArray catArr
    SortStringArray monthArr
    SortStringArray empArr

    Dim numCats As Long
    Dim numMonths As Long
    Dim numEmps As Long
    numCats = UBound(catArr) - LBound(catArr) + 1
    numMonths = UBound(monthArr) - LBound(monthArr) + 1
    numEmps = UBound(empArr) - LBound(empArr) + 1

    Dim catMonthAmt() As Double
    ReDim catMonthAmt(0 To numCats - 1, 0 To numMonths - 1)

    Dim empTxns() As Long
    Dim empAmt() As Double
    Dim empFlagged() As Long
    ReDim empTxns(0 To numEmps - 1)
    ReDim empAmt(0 To numEmps - 1)
    ReDim empFlagged(0 To numEmps - 1)

    Dim anomCounts(0 To 3) As Long
    Dim anomImpact(0 To 3) As Double

    Dim idxCat As Long
    Dim idxMonth As Long
    Dim idxEmp As Long
    Dim amt As Double
    Dim anomCnt As Long

    If lastRow >= 2 Then
        For r = 2 To lastRow
            sCat = Trim$(CStr(wsClean.Cells(r, colCat).Value))
            If sCat = "" Then sCat = "Uncategorised"
            sMonth = Trim$(CStr(wsClean.Cells(r, colMonth).Value))
            If sMonth = "" Then sMonth = "All"
            sEmp = Trim$(CStr(wsClean.Cells(r, colEmp).Value))
            If sEmp = "" Then sEmp = "Unknown"

            If IsNumeric(wsClean.Cells(r, colAmt).Value) Then
                amt = CDbl(wsClean.Cells(r, colAmt).Value)
            Else
                amt = 0#
            End If

            If IsNumeric(wsClean.Cells(r, colAnom).Value) Then
                anomCnt = CLng(wsClean.Cells(r, colAnom).Value)
            Else
                anomCnt = 0
            End If

            idxCat = FindInArray(catArr, sCat)
            idxMonth = FindInArray(monthArr, sMonth)
            idxEmp = FindInArray(empArr, sEmp)

            If idxCat >= 0 And idxMonth >= 0 Then
                catMonthAmt(idxCat, idxMonth) = catMonthAmt(idxCat, idxMonth) + amt
            End If

            If idxEmp >= 0 Then
                empTxns(idxEmp) = empTxns(idxEmp) + 1
                empAmt(idxEmp) = empAmt(idxEmp) + amt
                If anomCnt > 0 Then
                    empFlagged(idxEmp) = empFlagged(idxEmp) + 1
                End If
            End If

            If colDup > 0 Then
                If IsTruthy(wsClean.Cells(r, colDup).Value) Then
                    anomCounts(0) = anomCounts(0) + 1
                    anomImpact(0) = anomImpact(0) + amt
                End If
            End If
            If colOver > 0 Then
                If IsTruthy(wsClean.Cells(r, colOver).Value) Then
                    anomCounts(1) = anomCounts(1) + 1
                    anomImpact(1) = anomImpact(1) + amt
                End If
            End If
            If colWeekend > 0 Then
                If IsTruthy(wsClean.Cells(r, colWeekend).Value) Then
                    anomCounts(2) = anomCounts(2) + 1
                    anomImpact(2) = anomImpact(2) + amt
                End If
            End If
            If colMissingRcpt > 0 Then
                If IsTruthy(wsClean.Cells(r, colMissingRcpt).Value) Then
                    anomCounts(3) = anomCounts(3) + 1
                    anomImpact(3) = anomImpact(3) + amt
                End If
            End If
        Next r
    End If

    ' Sort employees descending by spend
    SortEmployeesDescending empArr, empTxns, empAmt, empFlagged

    ' Locate Table A start row on Summary (default row 9)
    Dim startRow As Long
    startRow = FindSectionRow(wsSummary, "Spend by Category")
    If startRow = 0 Then startRow = 9

    Dim clearEndRow As Long
    clearEndRow = wsSummary.Cells(wsSummary.Rows.Count, 1).End(xlUp).Row
    If clearEndRow < startRow + 30 Then clearEndRow = startRow + 30
    wsSummary.Range(wsSummary.Cells(startRow, 1), wsSummary.Cells(clearEndRow, 20)).Clear

    ' --- Rebuild Table A: Spend by Category x Month ---
    Dim rowCur As Long
    rowCur = startRow
    Dim tableACols As Long
    tableACols = numMonths + 3

    StyleSectionTitle wsSummary, rowCur, tableACols, "Spend by Category " & ChrW(215) & " Month"
    rowCur = rowCur + 1

    Dim headerRowA As Long
    headerRowA = rowCur
    wsSummary.Cells(headerRowA, 1).Value = "Category"
    Dim mIdx As Long
    For mIdx = 0 To numMonths - 1
        wsSummary.Cells(headerRowA, 2 + mIdx).Value = monthArr(mIdx)
    Next mIdx
    wsSummary.Cells(headerRowA, 2 + numMonths).Value = "Total"
    wsSummary.Cells(headerRowA, 3 + numMonths).Value = "% of Total"
    StyleHeaderRange wsSummary, headerRowA, tableACols

    Dim firstDataA As Long
    Dim lastDataA As Long
    Dim totalRowA As Long
    firstDataA = headerRowA + 1
    lastDataA = firstDataA + numCats - 1
    totalRowA = lastDataA + 1

    Dim firstMonthCol As String
    Dim lastMonthCol As String
    Dim totalColA As String
    Dim pctColA As String
    firstMonthCol = ColumnLetter(2)
    lastMonthCol = ColumnLetter(1 + numMonths)
    totalColA = ColumnLetter(2 + numMonths)
    pctColA = ColumnLetter(3 + numMonths)

    Dim cIdx As Long
    For cIdx = 0 To numCats - 1
        r = firstDataA + cIdx
        wsSummary.Cells(r, 1).Value = catArr(cIdx)
        wsSummary.Cells(r, 1).HorizontalAlignment = xlLeft

        For mIdx = 0 To numMonths - 1
            wsSummary.Cells(r, 2 + mIdx).Value = Round(catMonthAmt(cIdx, mIdx), 2)
            wsSummary.Cells(r, 2 + mIdx).NumberFormat = "#,##0.00"
        Next mIdx

        wsSummary.Cells(r, 2 + numMonths).Formula = "=SUM(" & firstMonthCol & r & ":" & lastMonthCol & r & ")"
        wsSummary.Cells(r, 2 + numMonths).NumberFormat = "#,##0.00"
        wsSummary.Cells(r, 2 + numMonths).Font.Bold = True

        wsSummary.Cells(r, 3 + numMonths).Formula = "=IF(" & totalColA & totalRowA & "=0,0," & totalColA & r & "/" & totalColA & totalRowA & ")"
        wsSummary.Cells(r, 3 + numMonths).NumberFormat = "0.0%"
    Next cIdx

    ' Grand Total row for Table A
    wsSummary.Cells(totalRowA, 1).Value = "Grand Total"
    For mIdx = 0 To numMonths - 1
        Dim mColLtr As String
        mColLtr = ColumnLetter(2 + mIdx)
        wsSummary.Cells(totalRowA, 2 + mIdx).Formula = "=SUM(" & mColLtr & firstDataA & ":" & mColLtr & lastDataA & ")"
        wsSummary.Cells(totalRowA, 2 + mIdx).NumberFormat = "#,##0.00"
    Next mIdx
    wsSummary.Cells(totalRowA, 2 + numMonths).Formula = "=SUM(" & totalColA & firstDataA & ":" & totalColA & lastDataA & ")"
    wsSummary.Cells(totalRowA, 2 + numMonths).NumberFormat = "#,##0.00"
    wsSummary.Cells(totalRowA, 3 + numMonths).Formula = "=SUM(" & pctColA & firstDataA & ":" & pctColA & lastDataA & ")"
    wsSummary.Cells(totalRowA, 3 + numMonths).NumberFormat = "0.0%"
    StyleTotalRow wsSummary, totalRowA, tableACols

    ' --- Rebuild Table B: Spend by Person ---
    rowCur = totalRowA + 3
    StyleSectionTitle wsSummary, rowCur, 5, "Spend by Person"
    rowCur = rowCur + 1

    Dim headerRowB As Long
    headerRowB = rowCur
    wsSummary.Cells(headerRowB, 1).Value = "Employee"
    wsSummary.Cells(headerRowB, 2).Value = "Transactions"
    wsSummary.Cells(headerRowB, 3).Value = "Total Spend"
    wsSummary.Cells(headerRowB, 4).Value = "Flagged Count"
    wsSummary.Cells(headerRowB, 5).Value = "% of Total"
    StyleHeaderRange wsSummary, headerRowB, 5

    Dim firstDataB As Long
    Dim lastDataB As Long
    Dim totalRowB As Long
    firstDataB = headerRowB + 1
    lastDataB = firstDataB + numEmps - 1
    totalRowB = lastDataB + 1

    Dim eIdx As Long
    For eIdx = 0 To numEmps - 1
        r = firstDataB + eIdx
        wsSummary.Cells(r, 1).Value = empArr(eIdx)
        wsSummary.Cells(r, 2).Value = empTxns(eIdx)
        wsSummary.Cells(r, 2).NumberFormat = "#,##0"
        wsSummary.Cells(r, 3).Value = Round(empAmt(eIdx), 2)
        wsSummary.Cells(r, 3).NumberFormat = "#,##0.00"
        wsSummary.Cells(r, 4).Value = empFlagged(eIdx)
        wsSummary.Cells(r, 4).NumberFormat = "#,##0"
        wsSummary.Cells(r, 5).Formula = "=IF(C" & totalRowB & "=0,0,C" & r & "/C" & totalRowB & ")"
        wsSummary.Cells(r, 5).NumberFormat = "0.0%"
    Next eIdx

    wsSummary.Cells(totalRowB, 1).Value = "Total"
    wsSummary.Cells(totalRowB, 2).Formula = "=SUM(B" & firstDataB & ":B" & lastDataB & ")"
    wsSummary.Cells(totalRowB, 2).NumberFormat = "#,##0"
    wsSummary.Cells(totalRowB, 3).Formula = "=SUM(C" & firstDataB & ":C" & lastDataB & ")"
    wsSummary.Cells(totalRowB, 3).NumberFormat = "#,##0.00"
    wsSummary.Cells(totalRowB, 4).Formula = "=SUM(D" & firstDataB & ":D" & lastDataB & ")"
    wsSummary.Cells(totalRowB, 4).NumberFormat = "#,##0"
    wsSummary.Cells(totalRowB, 5).Formula = "=SUM(E" & firstDataB & ":E" & lastDataB & ")"
    wsSummary.Cells(totalRowB, 5).NumberFormat = "0.0%"
    StyleTotalRow wsSummary, totalRowB, 5

    ' --- Rebuild Table C: Anomaly Breakdown ---
    rowCur = totalRowB + 3
    StyleSectionTitle wsSummary, rowCur, 3, "Anomaly Breakdown"
    rowCur = rowCur + 1

    Dim headerRowC As Long
    headerRowC = rowCur
    wsSummary.Cells(headerRowC, 1).Value = "Anomaly Type"
    wsSummary.Cells(headerRowC, 2).Value = "Flagged Count"
    wsSummary.Cells(headerRowC, 3).Value = "Total Spend Impact"
    StyleHeaderRange wsSummary, headerRowC, 3

    Dim anomNames(0 To 3) As String
    anomNames(0) = "DUPLICATE"
    anomNames(1) = "OVER_LIMIT"
    anomNames(2) = "WEEKEND"
    anomNames(3) = "MISSING_RECEIPT"

    Dim firstDataC As Long
    Dim lastDataC As Long
    Dim totalRowC As Long
    firstDataC = headerRowC + 1
    lastDataC = firstDataC + 3
    totalRowC = lastDataC + 1

    Dim aIdx As Long
    For aIdx = 0 To 3
        r = firstDataC + aIdx
        wsSummary.Cells(r, 1).Value = anomNames(aIdx)
        wsSummary.Cells(r, 2).Value = anomCounts(aIdx)
        wsSummary.Cells(r, 2).NumberFormat = "#,##0"
        wsSummary.Cells(r, 3).Value = Round(anomImpact(aIdx), 2)
        wsSummary.Cells(r, 3).NumberFormat = "#,##0.00"
    Next aIdx

    wsSummary.Cells(totalRowC, 1).Value = "Total"
    wsSummary.Cells(totalRowC, 2).Formula = "=SUM(B" & firstDataC & ":B" & lastDataC & ")"
    wsSummary.Cells(totalRowC, 2).NumberFormat = "#,##0"
    wsSummary.Cells(totalRowC, 3).Formula = "=SUM(C" & firstDataC & ":C" & lastDataC & ")"
    wsSummary.Cells(totalRowC, 3).NumberFormat = "#,##0.00"
    StyleTotalRow wsSummary, totalRowC, 3

    ' Update timestamp
    wsSummary.Range("A3").Value = "Last Refreshed: " & Format(Now, "yyyy-mm-dd hh:nn:ss")

    MsgBox "Summary refreshed successfully from 'Clean' (" & IIf(lastRow >= 2, lastRow - 1, 0) & " rows).", _
           vbInformation, "Refresh Summary"
End Sub

' ----------------------------------------------------------------------------
' Public Macro 3: AddSummaryButtons
' Idempotently places Form Control buttons on Summary for Refresh & Validate.
' ----------------------------------------------------------------------------
Public Sub AddSummaryButtons()
    Dim wsSummary As Worksheet
    Set wsSummary = FindWorksheet("Summary")
    If wsSummary Is Nothing Then
        MsgBox "Worksheet 'Summary' was not found.", vbExclamation, "Expense Autopilot"
        Exit Sub
    End If

    RemoveExistingButton wsSummary, "btnRefreshSummary"
    RemoveExistingButton wsSummary, "btnValidateRows"

    Dim rngTop As Range
    Dim rngBottom As Range
    Set rngTop = wsSummary.Range("G1:I2")
    Set rngBottom = wsSummary.Range("G3:I4")

    Dim btnRefresh As Button
    Set btnRefresh = wsSummary.Buttons.Add( _
        rngTop.Left + 4, rngTop.Top + 4, _
        rngTop.Width - 8, rngTop.Height - 8)
    btnRefresh.Name = "btnRefreshSummary"
    btnRefresh.Caption = "Refresh Summary"
    btnRefresh.OnAction = "RefreshSummary"

    Dim btnValidate As Button
    Set btnValidate = wsSummary.Buttons.Add( _
        rngBottom.Left + 4, rngBottom.Top + 4, _
        rngBottom.Width - 8, rngBottom.Height - 8)
    btnValidate.Name = "btnValidateRows"
    btnValidate.Caption = "Validate Rows"
    btnValidate.OnAction = "ValidateRows"

    MsgBox "Added 'Refresh Summary' and 'Validate Rows' buttons to 'Summary'.", _
           vbInformation, "Expense Autopilot"
End Sub

' ============================================================================
' Private Helpers (Cross-platform macOS & Windows VBA)
' ============================================================================

Private Function FindWorksheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
            Set FindWorksheet = ws
            Exit Function
        End If
    Next ws
    Set FindWorksheet = Nothing
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal headerName As String) As Long
    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    Dim c As Long
    For c = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(headerRow, c).Value)), headerName, vbTextCompare) = 0 Then
            FindHeaderColumn = c
            Exit Function
        End If
    Next c
    FindHeaderColumn = 0
End Function

Private Function GetLastDataRow(ByVal ws As Worksheet) As Long
    Dim lastCell As Range
    Set lastCell = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlValues, _
                                 LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then
        GetLastDataRow = 1
    Else
        GetLastDataRow = lastCell.Row
    End If
End Function

Private Sub HighlightCell(ByVal target As Range)
    target.Interior.Color = SOFT_RED_RGB
    target.Font.Color = DARK_RED_RGB
End Sub

Private Sub AddUniqueString(ByVal col As Collection, ByVal valueStr As String)
    Dim key As String
    key = "K_" & LCase$(valueStr)
    On Error Resume Next
    col.Add valueStr, key
    On Error GoTo 0
End Sub

Private Function CollectionToArray(ByVal col As Collection) As String()
    Dim arr() As String
    ReDim arr(0 To col.Count - 1)
    Dim i As Long
    For i = 1 To col.Count
        arr(i - 1) = CStr(col(i))
    Next i
    CollectionToArray = arr
End Function

Private Sub SortStringArray(ByRef arr() As String)
    Dim i As Long
    Dim j As Long
    Dim tmp As String
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If StrComp(arr(i), arr(j), vbTextCompare) > 0 Then
                tmp = arr(i)
                arr(i) = arr(j)
                arr(j) = tmp
            End If
        Next j
    Next i
End Sub

Private Function FindInArray(ByRef arr() As String, ByVal target As String) As Long
    Dim i As Long
    For i = LBound(arr) To UBound(arr)
        If StrComp(arr(i), target, vbTextCompare) = 0 Then
            FindInArray = i
            Exit Function
        End If
    Next i
    FindInArray = -1
End Function

Private Sub SortEmployeesDescending(ByRef names() As String, ByRef txns() As Long, ByRef amts() As Double, ByRef flagged() As Long)
    Dim i As Long
    Dim j As Long
    Dim tmpStr As String
    Dim tmpLng As Long
    Dim tmpDbl As Double

    For i = LBound(names) To UBound(names) - 1
        For j = i + 1 To UBound(names)
            If amts(j) > amts(i) Then
                tmpStr = names(i): names(i) = names(j): names(j) = tmpStr
                tmpLng = txns(i): txns(i) = txns(j): txns(j) = tmpLng
                tmpDbl = amts(i): amts(i) = amts(j): amts(j) = tmpDbl
                tmpLng = flagged(i): flagged(i) = flagged(j): flagged(j) = tmpLng
            End If
        Next j
    Next i
End Sub

Private Function IsTruthy(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then
        IsTruthy = False
    ElseIf VarType(v) = vbBoolean Then
        IsTruthy = CBool(v)
    Else
        IsTruthy = (UCase$(Trim$(CStr(v))) = "TRUE" Or Trim$(CStr(v)) = "1")
    End If
End Function

Private Function FindSectionRow(ByVal ws As Worksheet, ByVal prefixText As String) As Long
    Dim lastRow As Long
    lastRow = GetLastDataRow(ws)
    Dim r As Long
    For r = 1 To lastRow
        If InStr(1, CStr(ws.Cells(r, 1).Value), prefixText, vbTextCompare) > 0 Then
            FindSectionRow = r
            Exit Function
        End If
    Next r
    FindSectionRow = 0
End Function

Private Function ColumnLetter(ByVal colNum As Long) As String
    Dim n As Long
    Dim modulo As Long
    Dim result As String
    n = colNum
    result = ""
    Do While n > 0
        modulo = (n - 1) Mod 26
        result = Chr$(65 + modulo) & result
        n = (n - modulo) \ 26
    Loop
    ColumnLetter = result
End Function

Private Sub StyleSectionTitle(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal numCols As Long, ByVal title As String)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, numCols))
    rng.Interior.Color = SECTION_FILL_RGB
    rng.Font.Bold = True
    rng.Font.Color = NAVY_HEADER_RGB
    ws.Cells(rowIdx, 1).Value = title
End Sub

Private Sub StyleHeaderRange(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal numCols As Long)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, numCols))
    rng.Interior.Color = NAVY_HEADER_RGB
    rng.Font.Bold = True
    rng.Font.Color = WHITE_RGB
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    ws.Rows(rowIdx).RowHeight = 28
End Sub

Private Sub StyleTotalRow(ByVal ws As Worksheet, ByVal rowIdx As Long, ByVal numCols As Long)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, numCols))
    rng.Interior.Color = TOTAL_FILL_RGB
    rng.Font.Bold = True
End Sub

Private Sub RemoveExistingButton(ByVal ws As Worksheet, ByVal btnName As String)
    On Error Resume Next
    ws.Buttons(btnName).Delete
    ws.Shapes(btnName).Delete
    On Error GoTo 0
End Sub
