Attribute VB_Name = "modBlotterImport"
Option Explicit

' Imports daily trade blotter, FX market rates, and desk risk limits from CSV files
' located under <WorkbookFolder>\data\, logging invalid or duplicate trades to ExceptionsLog.

Public Sub ImportDailyBlotterAndRates()
    Dim wb As Workbook
    Dim dataDir As String
    Dim prevCalc As XlCalculation

    On Error GoTo ErrHandler

    Set wb = ThisWorkbook
    dataDir = wb.Path & Application.PathSeparator & "data" & Application.PathSeparator

    Application.ScreenUpdating = False
    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    EnsureSheetExists wb, "TradeBlotter"
    EnsureSheetExists wb, "MarketRates"
    EnsureSheetExists wb, "RiskLimits"
    EnsureSheetExists wb, "ExceptionsLog"
    EnsureSheetExists wb, "DeskSummary"

    ImportCsvToSheet wb.Worksheets("MarketRates"), dataDir & "sample_fx_rates.csv"
    ImportCsvToSheet wb.Worksheets("RiskLimits"), dataDir & "risk_limits.csv"
    ImportAndValidateTrades wb, dataDir & "sample_trades.csv"

CleanExit:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    MsgBox "ImportDailyBlotterAndRates failed (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Private Sub EnsureSheetExists(ByVal wb As Workbook, ByVal sheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
End Sub

Private Sub ImportCsvToSheet(ByVal ws As Worksheet, ByVal csvPath As String)
    Dim fNum As Integer
    Dim lineText As String
    Dim fields() As String
    Dim rowIdx As Long
    Dim colIdx As Long

    If Dir(csvPath) = "" Then
        Err.Raise vbObjectError + 1001, "modBlotterImport", "Missing CSV file: " & csvPath
    End If

    ws.Cells.ClearContents
    fNum = FreeFile
    Open csvPath For Input As #fNum

    rowIdx = 1
    Do While Not EOF(fNum)
        Line Input #fNum, lineText
        lineText = Trim$(lineText)
        If Len(lineText) > 0 Then
            fields = Split(lineText, ",")
            For colIdx = LBound(fields) To UBound(fields)
                ws.Cells(rowIdx, colIdx + 1).Value = Trim$(fields(colIdx))
            Next colIdx
            rowIdx = rowIdx + 1
        End If
    Loop
    Close #fNum

    ws.Rows(1).Font.Bold = True
    ws.Columns.AutoFit
End Sub

Private Sub ImportAndValidateTrades(ByVal wb As Workbook, ByVal csvPath As String)
    Dim wsBlotter As Worksheet
    Dim wsRates As Worksheet
    Dim wsExc As Worksheet
    Dim seenIds As Object
    Dim validPairs As Object
    Dim fNum As Integer
    Dim lineText As String
    Dim fields() As String
    Dim rowOut As Long
    Dim excOut As Long
    Dim r As Long
    Dim lastRateRow As Long
    Dim tradeId As String
    Dim side As String
    Dim pairCode As String
    Dim notionalVal As Double
    Dim rateVal As Double
    Dim isHeader As Boolean

    If Dir(csvPath) = "" Then
        Err.Raise vbObjectError + 1002, "modBlotterImport", "Missing trade blotter CSV: " & csvPath
    End If

    Set wsBlotter = wb.Worksheets("TradeBlotter")
    Set wsRates = wb.Worksheets("MarketRates")
    Set wsExc = wb.Worksheets("ExceptionsLog")
    Set seenIds = CreateObject("Scripting.Dictionary")
    Set validPairs = CreateObject("Scripting.Dictionary")

    lastRateRow = wsRates.Cells(wsRates.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastRateRow
        validPairs(UCase$(Trim$(CStr(wsRates.Cells(r, 1).Value)))) = True
    Next r

    wsBlotter.Cells.Clear
    wsBlotter.Range("A1:N1").Value = Array( _
        "trade_id", "trade_date", "book", "pair", "side", "notional_base", "trade_rate", "trader", _
        "mtm_rate", "to_myr_rate", "signed_pos_myr", "mtm_pnl_myr", "stress_1pct_myr", "var_99_1d_myr")
    wsBlotter.Range("A1:N1").Font.Bold = True

    wsExc.Cells.Clear
    wsExc.Range("A1:D1").Value = Array("timestamp", "trade_id", "reason", "raw_row")
    wsExc.Range("A1:D1").Font.Bold = True

    fNum = FreeFile
    Open csvPath For Input As #fNum

    rowOut = 2
    excOut = 2
    isHeader = True

    Do While Not EOF(fNum)
        Line Input #fNum, lineText
        lineText = Trim$(lineText)
        If Len(lineText) > 0 Then
            If isHeader Then
                isHeader = False
            Else
                fields = Split(lineText, ",")
                If UBound(fields) < 7 Then
                    LogException wsExc, excOut, "MALFORMED", "Expected 8 columns", lineText
                Else
                    tradeId = Trim$(fields(0))
                    pairCode = UCase$(Trim$(fields(3)))
                    side = UCase$(Trim$(fields(4)))

                    If seenIds.Exists(tradeId) Then
                        LogException wsExc, excOut, tradeId, "Duplicate trade_id", lineText
                    ElseIf Not validPairs.Exists(pairCode) Then
                        LogException wsExc, excOut, tradeId, "Missing FX rate for pair " & pairCode, lineText
                    ElseIf side <> "BUY" And side <> "SELL" Then
                        LogException wsExc, excOut, tradeId, "Invalid side " & side, lineText
                    ElseIf Not IsNumeric(fields(5)) Or Not IsNumeric(fields(6)) Then
                        LogException wsExc, excOut, tradeId, "Non-numeric notional or rate", lineText
                    Else
                        notionalVal = CDbl(fields(5))
                        rateVal = CDbl(fields(6))
                        If notionalVal <= 0 Or rateVal <= 0 Then
                            LogException wsExc, excOut, tradeId, "Non-positive notional or rate", lineText
                        Else
                            seenIds(tradeId) = True
                            wsBlotter.Cells(rowOut, 1).Value = tradeId
                            wsBlotter.Cells(rowOut, 2).Value = Trim$(fields(1))
                            wsBlotter.Cells(rowOut, 3).Value = Trim$(fields(2))
                            wsBlotter.Cells(rowOut, 4).Value = pairCode
                            wsBlotter.Cells(rowOut, 5).Value = side
                            wsBlotter.Cells(rowOut, 6).Value = notionalVal
                            wsBlotter.Cells(rowOut, 7).Value = rateVal
                            wsBlotter.Cells(rowOut, 8).Value = Trim$(fields(7))
                            rowOut = rowOut + 1
                        End If
                    End If
                End If
            End If
        End If
    Loop
    Close #fNum

    wsBlotter.Columns.AutoFit
    wsExc.Columns.AutoFit
End Sub

Private Sub LogException(ByVal wsExc As Worksheet, ByRef excOut As Long, ByVal tradeId As String, ByVal reason As String, ByVal rawRow As String)
    wsExc.Cells(excOut, 1).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    wsExc.Cells(excOut, 2).Value = tradeId
    wsExc.Cells(excOut, 3).Value = reason
    wsExc.Cells(excOut, 4).Value = rawRow
    excOut = excOut + 1
End Sub
