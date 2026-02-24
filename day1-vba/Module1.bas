Option Explicit

'=============================================================
' MAIN — Run this to execute the full ETL pipeline
'
' Prerequisites:
'   1. Import 20100008.csv into a sheet named "RawData"
'   2. Create sheets named "Cleaned" and "Summary"
'   3. Paste this code into Module1
'   4. Run: Alt+F8 (Windows) or Opt+F8 (Mac) → RunRetailTradeETL
'=============================================================
Sub RunRetailTradeETL()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim startTime As Double
    startTime = Timer

    Call ProcessWithArrays
    Call FormatCleaned
    Call FormatSummary

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "ETL Pipeline Complete!" & vbCrLf & _
           "Execution time: " & Format(Timer - startTime, "0.00") & " seconds" & vbCrLf & _
           "Check the 'Summary' sheet for results.", _
           vbInformation, "ETL Complete"
End Sub

'=============================================================
' COMBINED: Clean + Filter + Transform + Aggregate
'
' - Reads entire sheet into VBA array (one read operation)
' - Processes entirely in memory (no row deletions)
' - Uses parallel arrays for aggregation (Mac compatible,
'   no Scripting.Dictionary dependency)
' - Writes cleaned rows to the "Cleaned" sheet (intermediate output)
' - Writes aggregated results to the "Summary" sheet
'
' Filters applied:
'   - VALUE must be non-empty and numeric
'   - GEO must be Ontario, Quebec, British Columbia, or Alberta
'   - NAICS must contain "44-45" (aggregate retail trade)
'   - Adjustments must be "Unadjusted" (avoid double-counting
'     with seasonally adjusted values)
'=============================================================
Sub ProcessWithArrays()

    Dim wsRaw As Worksheet, wsCleaned As Worksheet, wsSummary As Worksheet
    Set wsRaw = ThisWorkbook.Sheets("RawData")
    Set wsCleaned = ThisWorkbook.Sheets("Cleaned")
    Set wsSummary = ThisWorkbook.Sheets("Summary")

    wsCleaned.Cells.Clear
    wsSummary.Cells.Clear

    ' --- Read entire RawData into memory (ONE read operation) ---
    Dim lastRow As Long, lastCol As Long
    lastRow = wsRaw.Cells(wsRaw.Rows.Count, 1).End(xlUp).Row
    lastCol = wsRaw.Cells(1, wsRaw.Columns.Count).End(xlToLeft).Column

    Dim rawData As Variant
    rawData = wsRaw.Range(wsRaw.Cells(1, 1), wsRaw.Cells(lastRow, lastCol)).Value

    ' --- Find column positions from header row ---
    Dim dateCol As Long, geoCol As Long, naicsCol As Long
    Dim adjCol As Long, valueCol As Long
    Dim c As Long
    For c = 1 To lastCol
        Dim header As String
        header = UCase(Trim(CStr(rawData(1, c))))
        If header = "REF_DATE" Then dateCol = c
        If header = "GEO" Then geoCol = c
        If InStr(header, "NAICS") > 0 Then naicsCol = c
        If header = "ADJUSTMENTS" Then adjCol = c
        If header = "VALUE" Then valueCol = c
    Next c

    If dateCol = 0 Or geoCol = 0 Or naicsCol = 0 Or adjCol = 0 Or valueCol = 0 Then
        MsgBox "Missing columns! dateCol=" & dateCol & _
               " geoCol=" & geoCol & " naicsCol=" & naicsCol & _
               " adjCol=" & adjCol & " valueCol=" & valueCol, vbCritical
        Exit Sub
    End If

    ' --- Single pass: Clean + Filter + Aggregate ---
    ' Using parallel arrays instead of Scripting.Dictionary (Mac compatible)
    Dim maxGroups As Long
    maxGroups = 200  ' 4 provinces x 50 years = 200 max groups

    Dim keys() As String
    ReDim keys(1 To maxGroups)
    Dim sums() As Double
    ReDim sums(1 To maxGroups)
    Dim counts() As Long
    ReDim counts(1 To maxGroups)
    Dim groupCount As Long
    groupCount = 0

    ' Cleaned data array — collects rows that pass all filters
    ' Columns: REF_DATE, GEO, NAICS, VALUE, YEAR, MONTH
    Dim cleanedData() As Variant
    ReDim cleanedData(1 To lastRow, 1 To 6)  ' worst case = all rows pass
    Dim cleanedCount As Long
    cleanedCount = 0

    Dim allowedProvinces As String
    allowedProvinces = "|ONTARIO|QUEBEC|BRITISH COLUMBIA|ALBERTA|"

    Dim i As Long
    For i = 2 To lastRow

        ' CLEAN: Skip if VALUE is empty or not numeric
        Dim valStr As String
        valStr = Trim(CStr(rawData(i, valueCol)))
        If valStr = "" Or Not IsNumeric(valStr) Then GoTo NextRow

        ' FILTER 1: Province must be one of the 4 target provinces
        Dim geoVal As String
        geoVal = UCase(Trim(CStr(rawData(i, geoCol))))
        If InStr(allowedProvinces, "|" & geoVal & "|") = 0 Then GoTo NextRow

        ' FILTER 2: NAICS must contain "44-45" (aggregate retail trade)
        Dim naicsVal As String
        naicsVal = CStr(rawData(i, naicsCol))
        If InStr(naicsVal, "44-45") = 0 Then GoTo NextRow

        ' FILTER 3: Keep only "Unadjusted" rows
        Dim adjVal As String
        adjVal = Trim(CStr(rawData(i, adjCol)))
        If UCase(adjVal) <> "UNADJUSTED" Then GoTo NextRow

        ' TRANSFORM: Extract year from REF_DATE (format: "YYYY-MM")
        Dim dateStr As String
        dateStr = Trim(CStr(rawData(i, dateCol)))
        If Len(dateStr) < 7 Then GoTo NextRow

        Dim yearVal As String
        yearVal = Left(dateStr, 4)

        Dim geoClean As String
        geoClean = Trim(CStr(rawData(i, geoCol)))  ' Keep original case for output

        Dim key As String
        key = geoClean & "|" & yearVal

        Dim monthVal As String
        monthVal = Mid(dateStr, 6, 2)

        Dim numVal As Double
        numVal = CDbl(valStr)

        ' COLLECT: Save this row to the Cleaned output
        cleanedCount = cleanedCount + 1
        cleanedData(cleanedCount, 1) = dateStr                          ' REF_DATE
        cleanedData(cleanedCount, 2) = geoClean                         ' GEO
        cleanedData(cleanedCount, 3) = Trim(CStr(rawData(i, naicsCol))) ' NAICS
        cleanedData(cleanedCount, 4) = numVal                           ' VALUE
        cleanedData(cleanedCount, 5) = CLng(yearVal)                    ' YEAR
        cleanedData(cleanedCount, 6) = CLng(monthVal)                   ' MONTH

        ' AGGREGATE: Linear search through groups (fine for ~128 groups)
        Dim found As Boolean
        found = False
        Dim j As Long
        For j = 1 To groupCount
            If keys(j) = key Then
                sums(j) = sums(j) + numVal
                counts(j) = counts(j) + 1
                found = True
                Exit For
            End If
        Next j

        If Not found Then
            groupCount = groupCount + 1
            keys(groupCount) = key
            sums(groupCount) = numVal
            counts(groupCount) = 1
        End If

NextRow:
    Next i

    ' --- Write Cleaned sheet (intermediate output) ---
    wsCleaned.Cells(1, 1).Value = "REF_DATE"
    wsCleaned.Cells(1, 2).Value = "GEO"
    wsCleaned.Cells(1, 3).Value = "NAICS"
    wsCleaned.Cells(1, 4).Value = "VALUE"
    wsCleaned.Cells(1, 5).Value = "YEAR"
    wsCleaned.Cells(1, 6).Value = "MONTH"

    If cleanedCount > 0 Then
        ' Resize the array to actual count before writing
        Dim cleanedOutput() As Variant
        ReDim cleanedOutput(1 To cleanedCount, 1 To 6)
        Dim ci As Long, cj As Long
        For ci = 1 To cleanedCount
            For cj = 1 To 6
                cleanedOutput(ci, cj) = cleanedData(ci, cj)
            Next cj
        Next ci
        wsCleaned.Range("A2").Resize(cleanedCount, 6).Value = cleanedOutput
    End If

    ' --- Write Summary headers ---
    wsSummary.Cells(1, 1).Value = "Province"
    wsSummary.Cells(1, 2).Value = "Year"
    wsSummary.Cells(1, 3).Value = "Annual Total ($000s)"
    wsSummary.Cells(1, 4).Value = "Monthly Average ($000s)"
    wsSummary.Cells(1, 5).Value = "Months Reported"

    ' --- Build results array and write in ONE operation ---
    Dim results() As Variant
    ReDim results(1 To groupCount, 1 To 5)

    For i = 1 To groupCount
        Dim parts() As String
        parts = Split(keys(i), "|")

        results(i, 1) = parts(0)                                    ' Province
        results(i, 2) = CLng(parts(1))                              ' Year
        results(i, 3) = sums(i)                                     ' Annual Total
        results(i, 4) = Round(sums(i) / counts(i), 2)              ' Monthly Avg
        results(i, 5) = counts(i)                                   ' Months Reported
    Next i

    ' Write all results at once (ONE write operation)
    wsSummary.Range("A2").Resize(groupCount, 5).Value = results

    ' --- Sort by Year desc, then Province asc ---
    ' NOTE: Uses .SortFields.Add (not .Add2) for Mac compatibility
    Dim lastSummaryRow As Long
    lastSummaryRow = groupCount + 1

    With wsSummary.Sort
        .SortFields.Clear
        .SortFields.Add key:=wsSummary.Range("B2:B" & lastSummaryRow), _
            SortOn:=xlSortOnValues, Order:=xlDescending
        .SortFields.Add key:=wsSummary.Range("A2:A" & lastSummaryRow), _
            SortOn:=xlSortOnValues, Order:=xlAscending
        .SetRange wsSummary.Range("A1:E" & lastSummaryRow)
        .Header = xlYes
        .Apply
    End With

End Sub

'=============================================================
' FORMAT THE CLEANED SHEET
'=============================================================
Sub FormatCleaned()

    Dim wsCleaned As Worksheet
    Set wsCleaned = ThisWorkbook.Sheets("Cleaned")

    Dim lastRow As Long
    lastRow = wsCleaned.Cells(wsCleaned.Rows.Count, 1).End(xlUp).Row

    ' Bold headers with green background
    ' NOTE: Using Long color values instead of RGB() for Mac compatibility
    With wsCleaned.Range("A1:F1")
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = 3506260   ' RGB(84, 130, 53) — green
        .Font.Color = 16777215      ' RGB(255, 255, 255) — white
    End With

    ' Number formatting
    wsCleaned.Range("D2:D" & lastRow).NumberFormat = "#,##0"

    wsCleaned.Columns("A:F").AutoFit

    ' Borders
    With wsCleaned.Range("A1:F" & lastRow).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With

    ' Title row
    wsCleaned.Rows(1).Insert
    wsCleaned.Range("A1").Value = "Cleaned & Filtered Data (" & (lastRow - 1) & " rows)"
    wsCleaned.Range("A1").Font.Bold = True
    wsCleaned.Range("A1").Font.Size = 14
    wsCleaned.Range("A1:F1").Merge

End Sub

'=============================================================
' FORMAT THE SUMMARY SHEET
'=============================================================
Sub FormatSummary()

    Dim wsSummary As Worksheet
    Set wsSummary = ThisWorkbook.Sheets("Summary")

    Dim lastRow As Long
    lastRow = wsSummary.Cells(wsSummary.Rows.Count, 1).End(xlUp).Row

    ' Bold headers with blue background
    ' NOTE: Using Long color values instead of RGB() for Mac compatibility
    With wsSummary.Range("A1:E1")
        .Font.Bold = True
        .Font.Size = 11
        .Interior.Color = 12874308  ' RGB(68, 114, 196) — blue
        .Font.Color = 16777215      ' RGB(255, 255, 255) — white
    End With

    ' Number formatting
    wsSummary.Range("C2:C" & lastRow).NumberFormat = "#,##0"
    wsSummary.Range("D2:D" & lastRow).NumberFormat = "#,##0.00"

    wsSummary.Columns("A:E").AutoFit

    ' Borders
    With wsSummary.Range("A1:E" & lastRow).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With

    ' Title row
    wsSummary.Rows(1).Insert
    wsSummary.Range("A1").Value = "Retail Trade Summary by Province and Year"
    wsSummary.Range("A1").Font.Bold = True
    wsSummary.Range("A1").Font.Size = 14
    wsSummary.Range("A1:E1").Merge

    ' Source note
    Dim noteRow As Long
    noteRow = lastRow + 2
    wsSummary.Cells(noteRow, 1).Value = "Source: Statistics Canada, Table 20-10-0008-01"
    wsSummary.Cells(noteRow, 1).Font.Italic = True
    wsSummary.Cells(noteRow, 1).Font.Size = 9

End Sub
