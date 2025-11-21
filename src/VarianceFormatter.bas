Attribute VB_Name = "VarianceFormatter"
Option Explicit

' ============================================================================
' VarianceFormatter - VBA module for formatting GL variance reports
' Import this into your workbook or add to PERSONAL.XLSB
'
' Main entry: FormatVarianceReport - runs all formatting steps
' ============================================================================

' Colors
Private Const FAVORABLE_COLOR As Long = 5287936     ' dark green
Private Const UNFAVORABLE_COLOR As Long = 255        ' red
Private Const HEADER_COLOR As Long = 12611584        ' steel blue
Private Const MATERIAL_BG As Long = 13434879         ' light yellow

Sub FormatVarianceReport()
    '
    ' Master formatting routine - call this after importing the PowerShell output
    ' Applies all formatting in sequence
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo CleanUp

    Dim ws As Worksheet

    ' Format each variance sheet
    For Each ws In ThisWorkbook.Worksheets
        If InStr(1, ws.Name, "Variance", vbTextCompare) > 0 Then
            FormatSheet ws
        End If
    Next ws

    ' Apply specific formatting
    If SheetExists("Period Variance") Then
        Set ws = ThisWorkbook.Sheets("Period Variance")
        ApplyConditionalFormatting ws
        HighlightMaterial ws
    End If

    If SheetExists("Material Variances") Then
        Set ws = ThisWorkbook.Sheets("Material Variances")
        ApplyConditionalFormatting ws
        ws.Tab.Color = RGB(255, 192, 0)  ' orange tab
    End If

    If SheetExists("Category Summary") Then
        CreateVarianceChart
    End If

    ' Try sparklines if we have trend data
    If SheetExists("Trend Analysis") Then
        AddSparklines
    End If

    ' Add drill-down links
    AddDrillDown

CleanUp:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    If Err.Number <> 0 Then
        MsgBox "Error during formatting: " & Err.Description, vbExclamation
    Else
        MsgBox "Variance report formatted successfully!", vbInformation
    End If
End Sub


Private Sub FormatSheet(ws As Worksheet)
    '
    ' Basic formatting for any variance sheet
    '
    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then Exit Sub

    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = HEADER_COLOR
        .HorizontalAlignment = xlCenter
    End With

    ' Number formatting for dollar columns
    Dim col As Long
    Dim header As String
    For col = 1 To lastCol
        header = LCase(ws.Cells(1, col).Value)
        If InStr(header, "balance") > 0 Or InStr(header, "variance") > 0 _
           Or InStr(header, "current") > 0 Or InStr(header, "prior") > 0 _
           Or InStr(header, "budget") > 0 Or InStr(header, "total") > 0 Then
            ws.Range(ws.Cells(2, col), ws.Cells(lastRow, col)).NumberFormat = "#,##0"
        End If
    Next col

    ' Autofit with some padding
    ws.Columns.AutoFit

    ' Freeze top row
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub


Sub ApplyConditionalFormatting(ws As Worksheet)
    '
    ' Red for unfavorable, green for favorable
    ' Looks for the Fav/Unfav column and colors accordingly
    '
    Dim lastRow As Long
    Dim favCol As Long
    Dim varCol As Long

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    favCol = FindColumn(ws, "Fav")
    varCol = FindColumn(ws, "$ Variance")
    If varCol = 0 Then varCol = FindColumn(ws, "DollarVariance")

    If favCol = 0 And varCol = 0 Then Exit Sub

    Dim r As Long
    For r = 2 To lastRow
        Dim isFav As Boolean

        If favCol > 0 Then
            isFav = (InStr(1, CStr(ws.Cells(r, favCol).Value), "Favorable", vbTextCompare) > 0 _
                    And InStr(1, CStr(ws.Cells(r, favCol).Value), "Unfavorable", vbTextCompare) = 0)
        ElseIf varCol > 0 Then
            ' fallback - just color based on sign (not always correct without context)
            isFav = (ws.Cells(r, varCol).Value < 0)
        End If

        ' Color the variance amount cell
        If varCol > 0 Then
            If ws.Cells(r, varCol).Value <> 0 Then
                ws.Cells(r, varCol).Font.Color = IIf(isFav, FAVORABLE_COLOR, UNFAVORABLE_COLOR)
                ws.Cells(r, varCol).Font.Bold = True
            End If
        End If

        ' Color the favorability label
        If favCol > 0 Then
            Dim favText As String
            favText = CStr(ws.Cells(r, favCol).Value)
            If favText = "Favorable" Then
                ws.Cells(r, favCol).Font.Color = FAVORABLE_COLOR
            ElseIf favText = "Unfavorable" Then
                ws.Cells(r, favCol).Font.Color = UNFAVORABLE_COLOR
            End If
        End If
    Next r
End Sub


Sub AddSparklines()
    '
    ' Adds trend sparklines for accounts with multi-period data
    ' Expects the "Trend Analysis" sheet with balance columns
    '
    If Not SheetExists("Trend Analysis") Then
        MsgBox "No Trend Analysis sheet found.", vbInformation
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Trend Analysis")

    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If lastCol < 4 Then Exit Sub  ' need at least account, name, and 2 balance columns

    ' Add sparkline column
    Dim sparkCol As Long
    sparkCol = lastCol + 1
    ws.Cells(1, sparkCol).Value = "Trend"
    ws.Cells(1, sparkCol).Font.Bold = True
    ws.Columns(sparkCol).ColumnWidth = 20

    ' Sparklines from column 3 (first balance) to lastCol
    Dim r As Long
    For r = 2 To lastRow
        Dim dataRange As Range
        Set dataRange = ws.Range(ws.Cells(r, 3), ws.Cells(r, lastCol))

        On Error Resume Next
        ws.Range(ws.Cells(r, sparkCol), ws.Cells(r, sparkCol)).SparklineGroups.Add _
            Type:=xlSparkLine, _
            SourceData:=dataRange.Address(External:=True)
        On Error GoTo 0
    Next r
End Sub


Sub CreateVarianceChart()
    '
    ' Waterfall-style chart from category summary
    ' Shows variance bridge by category
    '
    If Not SheetExists("Category Summary") Then
        MsgBox "Category Summary sheet required for chart.", vbInformation
        Exit Sub
    End If

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Category Summary")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    Dim catCol As Long, varCol As Long
    catCol = FindColumn(ws, "Category")
    varCol = FindColumn(ws, "TotalVariance")
    If varCol = 0 Then varCol = FindColumn(ws, "Total Variance")

    If catCol = 0 Or varCol = 0 Then Exit Sub

    ' Create chart on a new sheet
    Dim chtSheet As Worksheet
    If SheetExists("Variance Chart") Then
        Application.DisplayAlerts = False
        ThisWorkbook.Sheets("Variance Chart").Delete
        Application.DisplayAlerts = True
    End If

    Set chtSheet = ThisWorkbook.Sheets.Add(After:=ws)
    chtSheet.Name = "Variance Chart"

    Dim cht As ChartObject
    Set cht = chtSheet.ChartObjects.Add(Left:=20, Top:=20, Width:=600, Height:=400)

    With cht.Chart
        .ChartType = xlColumnClustered

        ' Build the data series from category summary
        Dim categories() As String
        Dim values() As Double
        Dim numCats As Long
        numCats = lastRow - 1
        ReDim categories(1 To numCats)
        ReDim values(1 To numCats)

        Dim i As Long
        For i = 1 To numCats
            categories(i) = CStr(ws.Cells(i + 1, catCol).Value)
            values(i) = CDbl(ws.Cells(i + 1, varCol).Value)
        Next i

        .SeriesCollection.NewSeries
        .SeriesCollection(1).values = values
        .SeriesCollection(1).XValues = categories
        .SeriesCollection(1).Name = "Variance by Category"

        ' Color bars: green for positive (favorable), red for negative
        For i = 1 To numCats
            If values(i) >= 0 Then
                .SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB = RGB(0, 176, 80)
            Else
                .SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB = RGB(255, 0, 0)
            End If
        Next i

        .HasTitle = True
        .ChartTitle.Text = "GL Variance by Category"
        .Axes(xlValue).HasTitle = True
        .Axes(xlValue).AxisTitle.Text = "Variance ($)"
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        .HasLegend = False
    End With
End Sub


Sub AddDrillDown()
    '
    ' Adds hyperlinks from summary/material sheets back to the detail
    '
    If Not SheetExists("Material Variances") Then Exit Sub
    If Not SheetExists("Period Variance") Then Exit Sub

    Dim matWs As Worksheet, detWs As Worksheet
    Set matWs = ThisWorkbook.Sheets("Material Variances")
    Set detWs = ThisWorkbook.Sheets("Period Variance")

    Dim lastRow As Long
    lastRow = matWs.Cells(matWs.Rows.Count, 1).End(xlUp).Row

    Dim detLastRow As Long
    detLastRow = detWs.Cells(detWs.Rows.Count, 1).End(xlUp).Row

    Dim acctCol As Long
    acctCol = FindColumn(matWs, "Account")
    If acctCol = 0 Then acctCol = 1  ' assume first column

    Dim r As Long
    For r = 2 To lastRow
        Dim acctNum As String
        acctNum = CStr(matWs.Cells(r, acctCol).Value)

        ' Find this account in the detail sheet
        Dim detRow As Long
        For detRow = 2 To detLastRow
            If CStr(detWs.Cells(detRow, 1).Value) = acctNum Then
                ' Add hyperlink
                matWs.Hyperlinks.Add _
                    Anchor:=matWs.Cells(r, acctCol), _
                    Address:="", _
                    SubAddress:="'Period Variance'!A" & detRow, _
                    TextToDisplay:=acctNum
                Exit For
            End If
        Next detRow
    Next r
End Sub


Sub HighlightMaterial()
    '
    ' Bold and highlight rows that are material variances
    ' on the main detail sheet
    '
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Period Variance")

    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    ' Check if we have a Material Variances sheet to cross-reference
    If Not SheetExists("Material Variances") Then Exit Sub

    Dim matWs As Worksheet
    Set matWs = ThisWorkbook.Sheets("Material Variances")

    Dim matLastRow As Long
    matLastRow = matWs.Cells(matWs.Rows.Count, 1).End(xlUp).Row

    ' Build a list of material account numbers
    Dim matAccounts As Object
    Set matAccounts = CreateObject("Scripting.Dictionary")

    Dim mr As Long
    For mr = 2 To matLastRow
        Dim acct As String
        acct = CStr(matWs.Cells(mr, 1).Value)
        If Not matAccounts.Exists(acct) Then
            matAccounts.Add acct, True
        End If
    Next mr

    ' Highlight matching rows on detail sheet
    Dim r As Long
    For r = 2 To lastRow
        If matAccounts.Exists(CStr(ws.Cells(r, 1).Value)) Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol)).Interior.Color = MATERIAL_BG
            ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol)).Font.Bold = True
        End If
    Next r
End Sub


' ============================================================================
' Helper functions
' ============================================================================

Function IsFavorable(accountNumber As String, varianceAmount As Double) As Boolean
    '
    ' Determines if a variance is favorable based on account type.
    ' Revenue increase (credit-normal accounts going up) = favorable
    ' Expense increase (debit-normal accounts going up) = unfavorable
    '
    ' Assumes standard COA numbering:
    '   4xxx = Revenue (credit-normal)
    '   5xxx = COGS (debit-normal)
    '   6xxx-7xxx = Operating expense (debit-normal)
    '   2xxx-3xxx = Liabilities & equity (credit-normal)
    '
    Dim prefix As String
    prefix = Left(accountNumber, 1)

    Dim creditNormal As Boolean
    creditNormal = False

    Select Case prefix
        Case "4"    ' revenue
            creditNormal = True
        Case "2", "3"   ' liabilities, equity
            creditNormal = True
        Case Else   ' assets, expenses, COGS
            creditNormal = False
    End Select

    ' For credit-normal: positive variance = favorable (balance went up = good)
    ' For debit-normal: negative variance = favorable (expense went down = good)
    If creditNormal Then
        IsFavorable = (varianceAmount > 0)
    Else
        IsFavorable = (varianceAmount < 0)
    End If
End Function


Private Function FindColumn(ws As Worksheet, searchText As String) As Long
    '
    ' Finds column number by partial header match (case insensitive)
    '
    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim c As Long
    For c = 1 To lastCol
        If InStr(1, CStr(ws.Cells(1, c).Value), searchText, vbTextCompare) > 0 Then
            FindColumn = c
            Exit Function
        End If
    Next c

    FindColumn = 0
End Function


Private Function SheetExists(sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function
