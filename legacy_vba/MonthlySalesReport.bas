Attribute VB_Name = "MonthlySalesReport"
Option Explicit

'------------------------------------------------------------------------------
' MonthlySalesReport
'
' Builds a monthly sales report from a raw export sheet. Typical use:
'   1. Open the workbook that contains a sheet named "SalesExport".
'   2. Confirm the header row is:
'        Date | Region | Rep | Product | Units | Unit Price
'   3. Run GenerateMonthlySalesReport.
'   4. Collect the dated workbook saved next to the source file.
'
' The macro is self-contained and was written for desktop Excel. It depends on
' the active workbook, a fixed sheet name, and a fixed column order. Date
' parsing follows the workstation locale, and there is no automated check that
' the saved totals match the source rows.
'------------------------------------------------------------------------------

Private Const SOURCE_SHEET As String = "SalesExport"
Private Const HEADER_ROW As Long = 1
Private Const FIRST_DATA_ROW As Long = 2

' Column positions on SalesExport. Inserting a column in the export breaks this.
Private Const COL_DATE As Long = 1
Private Const COL_REGION As Long = 2
Private Const COL_REP As Long = 3
Private Const COL_PRODUCT As Long = 4
Private Const COL_UNITS As Long = 5
Private Const COL_PRICE As Long = 6

Public Sub GenerateMonthlySalesReport()
    Dim sourceSheet As Worksheet
    Dim reportBook As Workbook
    Dim cleanedSheet As Worksheet
    Dim summarySheet As Worksheet
    Dim lastRow As Long
    Dim cleanedCount As Long
    Dim outputPath As String

    On Error GoTo CleanFail

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' --- Step 1: locate the source sheet on the active workbook ---
    If ActiveWorkbook Is Nothing Then
        Err.Raise vbObjectError + 1, "MonthlySalesReport", "Open the sales export workbook first."
    End If

    Set sourceSheet = FindSheet(ActiveWorkbook, SOURCE_SHEET)
    If sourceSheet Is Nothing Then
        Err.Raise vbObjectError + 2, "MonthlySalesReport", _
            "Sheet '" & SOURCE_SHEET & "' was not found."
    End If

    lastRow = sourceSheet.Cells(sourceSheet.Rows.Count, COL_DATE).End(xlUp).Row
    If lastRow < FIRST_DATA_ROW Then
        Err.Raise vbObjectError + 3, "MonthlySalesReport", "The sales export has no data rows."
    End If

    ' --- Step 2: create the output workbook and sheets ---
    Set reportBook = Workbooks.Add
    Set cleanedSheet = reportBook.Worksheets(1)
    cleanedSheet.Name = "Cleaned Data"
    Set summarySheet = reportBook.Worksheets.Add(After:=cleanedSheet)
    summarySheet.Name = "Summary"

    ' --- Step 3: clean each source row onto Cleaned Data ---
    cleanedCount = CleanSalesRows(sourceSheet, lastRow, cleanedSheet)

    ' --- Step 4: summarise by region and product, then add totals ---
    BuildSummarySheet summarySheet, cleanedSheet, cleanedCount

    ' --- Step 5: format both sheets ---
    FormatCleanedSheet cleanedSheet, cleanedCount
    FormatSummarySheet summarySheet

    ' --- Step 6: save a dated workbook beside the source file ---
    outputPath = ActiveWorkbook.Path & Application.PathSeparator & _
                 "monthly_sales_report_" & Format(Date, "yyyymmdd") & ".xlsx"
    reportBook.SaveAs Filename:=outputPath, FileFormat:=xlOpenXMLWorkbook
    reportBook.Close SaveChanges:=False

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Report saved to:" & vbCrLf & outputPath, vbInformation, "Monthly Sales Report"
    Exit Sub

CleanFail:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "The monthly sales report could not be built." & vbCrLf & vbCrLf & _
           Err.Description, vbCritical, "Monthly Sales Report"
End Sub

' Copy valid rows from SalesExport to Cleaned Data.
' Cleaning rules, applied in this order:
'   - Trim Region, Rep, and Product
'   - Skip rows with a blank required field
'   - Convert the date; skip values Excel cannot read as a date
'   - Require numeric Units and Unit Price
'   - Skip a row that matches an earlier cleaned row on every field
'   - Write Revenue = Units * Unit Price
Private Function CleanSalesRows(ByVal sourceSheet As Worksheet, _
                                ByVal lastRow As Long, _
                                ByVal cleanedSheet As Worksheet) As Long
    Dim rowIndex As Long
    Dim outRow As Long
    Dim saleDate As Variant
    Dim region As String
    Dim repName As String
    Dim product As String
    Dim units As Double
    Dim unitPrice As Double
    Dim seen As Object

    WriteCleanedHeaders cleanedSheet
    Set seen = CreateObject("Scripting.Dictionary")
    outRow = 2

    For rowIndex = FIRST_DATA_ROW To lastRow
        region = Trim$(CStr(sourceSheet.Cells(rowIndex, COL_REGION).Value & ""))
        repName = Trim$(CStr(sourceSheet.Cells(rowIndex, COL_REP).Value & ""))
        product = Trim$(CStr(sourceSheet.Cells(rowIndex, COL_PRODUCT).Value & ""))

        If IsBlankRow(sourceSheet, rowIndex, region, repName, product) Then
            GoTo NextSourceRow
        End If

        ' CDate follows the workstation locale. A US date such as 01/18/2026
        ' can be rejected, or swapped, on a machine configured for day/month.
        If Not TryReadDate(sourceSheet.Cells(rowIndex, COL_DATE).Value, saleDate) Then
            GoTo NextSourceRow
        End If

        If Not IsNumeric(sourceSheet.Cells(rowIndex, COL_UNITS).Value) Then
            GoTo NextSourceRow
        End If
        If Not IsNumeric(sourceSheet.Cells(rowIndex, COL_PRICE).Value) Then
            GoTo NextSourceRow
        End If

        units = CDbl(sourceSheet.Cells(rowIndex, COL_UNITS).Value)
        unitPrice = CDbl(sourceSheet.Cells(rowIndex, COL_PRICE).Value)
        If units <= 0 Or unitPrice < 0 Then
            GoTo NextSourceRow
        End If

        If IsDuplicateSale(seen, saleDate, region, repName, product, units, unitPrice) Then
            GoTo NextSourceRow
        End If

        cleanedSheet.Cells(outRow, 1).Value = saleDate
        cleanedSheet.Cells(outRow, 2).Value = region
        cleanedSheet.Cells(outRow, 3).Value = repName
        cleanedSheet.Cells(outRow, 4).Value = product
        cleanedSheet.Cells(outRow, 5).Value = units
        cleanedSheet.Cells(outRow, 6).Value = unitPrice
        cleanedSheet.Cells(outRow, 7).Value = units * unitPrice
        outRow = outRow + 1

NextSourceRow:
    Next rowIndex

    CleanSalesRows = outRow - 2
End Function

Private Function IsBlankRow(ByVal sourceSheet As Worksheet, _
                            ByVal rowIndex As Long, _
                            ByVal region As String, _
                            ByVal repName As String, _
                            ByVal product As String) As Boolean
    If Len(Trim$(CStr(sourceSheet.Cells(rowIndex, COL_DATE).Value & ""))) = 0 Then
        IsBlankRow = True
        Exit Function
    End If
    If Len(region) = 0 Or Len(repName) = 0 Or Len(product) = 0 Then
        IsBlankRow = True
        Exit Function
    End If
    If Len(Trim$(CStr(sourceSheet.Cells(rowIndex, COL_UNITS).Value & ""))) = 0 Then
        IsBlankRow = True
        Exit Function
    End If
    If Len(Trim$(CStr(sourceSheet.Cells(rowIndex, COL_PRICE).Value & ""))) = 0 Then
        IsBlankRow = True
        Exit Function
    End If
    IsBlankRow = False
End Function

Private Function TryReadDate(ByVal rawValue As Variant, ByRef saleDate As Variant) As Boolean
    On Error GoTo DateFail

    If IsDate(rawValue) Then
        saleDate = DateValue(CDate(rawValue))
        TryReadDate = True
        Exit Function
    End If

    ' Serial numbers sometimes arrive as plain numbers after a CSV round-trip.
    If IsNumeric(rawValue) Then
        saleDate = DateValue(CDate(CDbl(rawValue)))
        TryReadDate = True
        Exit Function
    End If

DateFail:
    TryReadDate = False
End Function

Private Function IsDuplicateSale(ByVal seen As Object, _
                                 ByVal saleDate As Variant, _
                                 ByVal region As String, _
                                 ByVal repName As String, _
                                 ByVal product As String, _
                                 ByVal units As Double, _
                                 ByVal unitPrice As Double) As Boolean
    Dim key As String
    key = Format(saleDate, "yyyy-mm-dd") & "|" & region & "|" & repName & "|" & _
          product & "|" & CStr(units) & "|" & CStr(unitPrice)
    If seen.Exists(key) Then
        IsDuplicateSale = True
    Else
        seen.Add key, True
        IsDuplicateSale = False
    End If
End Function

Private Sub WriteCleanedHeaders(ByVal cleanedSheet As Worksheet)
    cleanedSheet.Cells(1, 1).Value = "Date"
    cleanedSheet.Cells(1, 2).Value = "Region"
    cleanedSheet.Cells(1, 3).Value = "Rep"
    cleanedSheet.Cells(1, 4).Value = "Product"
    cleanedSheet.Cells(1, 5).Value = "Units"
    cleanedSheet.Cells(1, 6).Value = "Unit Price"
    cleanedSheet.Cells(1, 7).Value = "Revenue"
End Sub

' Aggregate cleaned rows by Region and Product using a dictionary, then sort.
Private Sub BuildSummarySheet(ByVal summarySheet As Worksheet, _
                              ByVal cleanedSheet As Worksheet, _
                              ByVal cleanedCount As Long)
    Dim totals As Object
    Dim rowIndex As Long
    Dim key As String
    Dim bucket As Variant
    Dim keys() As String
    Dim i As Long
    Dim outRow As Long
    Dim totalUnits As Double
    Dim totalRevenue As Double

    Set totals = CreateObject("Scripting.Dictionary")

    For rowIndex = 2 To cleanedCount + 1
        key = CStr(cleanedSheet.Cells(rowIndex, 2).Value) & "|" & _
              CStr(cleanedSheet.Cells(rowIndex, 4).Value)
        If totals.Exists(key) Then
            bucket = totals(key)
            bucket(0) = bucket(0) + CDbl(cleanedSheet.Cells(rowIndex, 5).Value)
            bucket(1) = bucket(1) + CDbl(cleanedSheet.Cells(rowIndex, 7).Value)
            totals(key) = bucket
        Else
            totals.Add key, Array(CDbl(cleanedSheet.Cells(rowIndex, 5).Value), _
                                  CDbl(cleanedSheet.Cells(rowIndex, 7).Value))
        End If
    Next rowIndex

    summarySheet.Range("A1").Value = "Monthly Sales Report"
    summarySheet.Range("A2").Value = "Report date: " & Format(Date, "yyyy-mm-dd")
    summarySheet.Range("A4").Value = "Region"
    summarySheet.Range("B4").Value = "Product"
    summarySheet.Range("C4").Value = "Units"
    summarySheet.Range("D4").Value = "Revenue"

    If totals.Count = 0 Then
        summarySheet.Range("A5").Value = "Total"
        Exit Sub
    End If

    keys = SortedKeys(totals)
    outRow = 5
    For i = LBound(keys) To UBound(keys)
        bucket = totals(keys(i))
        summarySheet.Cells(outRow, 1).Value = Split(keys(i), "|")(0)
        summarySheet.Cells(outRow, 2).Value = Split(keys(i), "|")(1)
        summarySheet.Cells(outRow, 3).Value = bucket(0)
        summarySheet.Cells(outRow, 4).Value = bucket(1)
        totalUnits = totalUnits + bucket(0)
        totalRevenue = totalRevenue + bucket(1)
        outRow = outRow + 1
    Next i

    summarySheet.Cells(outRow, 1).Value = "Total"
    summarySheet.Cells(outRow, 3).Value = totalUnits
    summarySheet.Cells(outRow, 4).Value = totalRevenue
End Sub

Private Function SortedKeys(ByVal totals As Object) As String()
    Dim keys() As String
    Dim i As Long
    Dim j As Long
    Dim tmp As String
    Dim rawKeys As Variant

    rawKeys = totals.Keys
    ReDim keys(LBound(rawKeys) To UBound(rawKeys))
    For i = LBound(rawKeys) To UBound(rawKeys)
        keys(i) = CStr(rawKeys(i))
    Next i

    ' Simple bubble sort: Region, then Product. Fine for a monthly sheet,
    ' slow if the export grows into tens of thousands of groups.
    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If StrComp(keys(j), keys(i), vbTextCompare) < 0 Then
                tmp = keys(i)
                keys(i) = keys(j)
                keys(j) = tmp
            End If
        Next j
    Next i

    SortedKeys = keys
End Function

Private Sub FormatCleanedSheet(ByVal cleanedSheet As Worksheet, ByVal cleanedCount As Long)
    Dim lastRow As Long
    lastRow = cleanedCount + 1

    With cleanedSheet.Range("A1:G1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With

    If cleanedCount > 0 Then
        cleanedSheet.Range("A2:A" & lastRow).NumberFormat = "yyyy-mm-dd"
        cleanedSheet.Range("E2:E" & lastRow).NumberFormat = "#,##0"
        cleanedSheet.Range("F2:G" & lastRow).NumberFormat = "$#,##0.00"
    End If

    cleanedSheet.Columns("A").ColumnWidth = 14
    cleanedSheet.Columns("B").ColumnWidth = 12
    cleanedSheet.Columns("C").ColumnWidth = 14
    cleanedSheet.Columns("D").ColumnWidth = 12
    cleanedSheet.Columns("E").ColumnWidth = 10
    cleanedSheet.Columns("F").ColumnWidth = 12
    cleanedSheet.Columns("G").ColumnWidth = 12
    cleanedSheet.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Sub FormatSummarySheet(ByVal summarySheet As Worksheet)
    Dim lastRow As Long
    lastRow = summarySheet.Cells(summarySheet.Rows.Count, 1).End(xlUp).Row

    summarySheet.Range("A1").Font.Bold = True
    summarySheet.Range("A1").Font.Size = 16
    summarySheet.Range("A1").Font.Color = RGB(31, 78, 121)
    summarySheet.Range("A2").Font.Italic = True
    summarySheet.Range("A2").Font.Color = RGB(89, 89, 89)

    With summarySheet.Range("A4:D4")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With

    If lastRow >= 5 Then
        summarySheet.Range("C5:C" & lastRow).NumberFormat = "#,##0"
        summarySheet.Range("D5:D" & lastRow).NumberFormat = "$#,##0.00"
        summarySheet.Range("A" & lastRow & ":D" & lastRow).Font.Bold = True
        summarySheet.Range("A" & lastRow & ":D" & lastRow).Interior.Color = RGB(214, 220, 228)
    End If

    summarySheet.Columns("A").ColumnWidth = 16
    summarySheet.Columns("B").ColumnWidth = 14
    summarySheet.Columns("C").ColumnWidth = 12
    summarySheet.Columns("D").ColumnWidth = 14
    summarySheet.Range("A5").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Function FindSheet(ByVal workbook As Workbook, ByVal sheetName As String) As Worksheet
    Dim sheet As Worksheet
    For Each sheet In workbook.Worksheets
        If StrComp(sheet.Name, sheetName, vbTextCompare) = 0 Then
            Set FindSheet = sheet
            Exit Function
        End If
    Next sheet
End Function
