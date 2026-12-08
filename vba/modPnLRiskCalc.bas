Attribute VB_Name = "modPnLRiskCalc"
Option Explicit

' Populates live Excel formulas on TradeBlotter and builds DeskSummary
' with Net Open Position (MYR), MtM P&L, +/-1% FX shock, 1-day 99% VaR, and limit statuses.

Public Sub RecalculateDeskPnLAndRisk()
    Dim wb As Workbook
    Dim wsBlotter As Worksheet
    Dim wsRates As Worksheet
    Dim wsLimits As Worksheet
    Dim wsSummary As Worksheet
    Dim lastTradeRow As Long
    Dim lastRateRow As Long
    Dim lastLimitRow As Long
    Dim r As Long
    Dim statusVal As String

    On Error GoTo ErrHandler

    Set wb = ThisWorkbook
    Set wsBlotter = wb.Worksheets("TradeBlotter")
    Set wsRates = wb.Worksheets("MarketRates")
    Set wsLimits = wb.Worksheets("RiskLimits")
    Set wsSummary = wb.Worksheets("DeskSummary")

    Application.ScreenUpdating = False

    lastTradeRow = wsBlotter.Cells(wsBlotter.Rows.Count, 1).End(xlUp).Row
    lastRateRow = wsRates.Cells(wsRates.Rows.Count, 1).End(xlUp).Row
    lastLimitRow = wsLimits.Cells(wsLimits.Rows.Count, 1).End(xlUp).Row

    If lastTradeRow >= 2 Then
        For r = 2 To lastTradeRow
            ' Column I: MTM rate lookup
            wsBlotter.Cells(r, 9).Formula = "=INDEX(MarketRates!$B$2:$B$" & lastRateRow & ",MATCH(D" & r & ",MarketRates!$A$2:$A$" & lastRateRow & ",0))"
            ' Column J: Quote-to-MYR conversion rate
            wsBlotter.Cells(r, 10).Formula = "=INDEX(MarketRates!$D$2:$D$" & lastRateRow & ",MATCH(D" & r & ",MarketRates!$A$2:$A$" & lastRateRow & ",0))"
            ' Column K: Signed position in MYR
            wsBlotter.Cells(r, 11).Formula = "=IF(E" & r & "=""BUY"",1,-1)*F" & r & "*I" & r & "*J" & r
            ' Column L: Mark-to-market P&L in MYR
            wsBlotter.Cells(r, 12).Formula = "=IF(E" & r & "=""BUY"",I" & r & "-G" & r & ",G" & r & "-I" & r & ")*F" & r & "*J" & r
            ' Column M: +1% FX shock impact in MYR
            wsBlotter.Cells(r, 13).Formula = "=K" & r & "*0.01"
            ' Column N: Standalone 1-day 99% VaR in MYR
            wsBlotter.Cells(r, 14).Formula = "=ABS(K" & r & ")*INDEX(MarketRates!$C$2:$C$" & lastRateRow & ",MATCH(D" & r & ",MarketRates!$A$2:$A$" & lastRateRow & ",0))*2.3263"
        Next r

        wsBlotter.Range("F2:F" & lastTradeRow).NumberFormat = "#,##0"
        wsBlotter.Range("G2:J" & lastTradeRow).NumberFormat = "0.0000"
        wsBlotter.Range("K2:N" & lastTradeRow).NumberFormat = "#,##0.00"
    End If

    ' Build DeskSummary table
    wsSummary.Cells.Clear
    wsSummary.Range("A1").Value = "Global Markets Daily P&L & Risk Summary"
    wsSummary.Range("A1").Font.Bold = True
    wsSummary.Range("A1").Font.Size = 13
    wsSummary.Range("A2").Value = "Generated: " & Format$(Now, "yyyy-mm-dd hh:nn:ss")

    wsSummary.Range("A4:I4").Value = Array( _
        "Book", "Trade Count", "Net Open Pos (MYR)", "NOP Limit (MYR)", _
        "NOP Util %", "MtM PnL (MYR)", "1% Stress Shock (MYR)", "1D 99% VaR (MYR)", "Risk Status")
    With wsSummary.Range("A4:I4")
        .Font.Bold = True
        .Interior.Color = RGB(30, 58, 95)
        .Font.Color = RGB(255, 255, 255)
    End With

    If lastLimitRow >= 2 Then
        For r = 2 To lastLimitRow
            Dim outRow As Long
            outRow = r + 3
            wsSummary.Cells(outRow, 1).Value = wsLimits.Cells(r, 1).Value
            wsSummary.Cells(outRow, 2).Formula = "=COUNTIF(TradeBlotter!$C$2:$C$" & lastTradeRow & ",A" & outRow & ")"
            wsSummary.Cells(outRow, 3).Formula = "=SUMIFS(TradeBlotter!$K$2:$K$" & lastTradeRow & ",TradeBlotter!$C$2:$C$" & lastTradeRow & ",A" & outRow & ")"
            wsSummary.Cells(outRow, 4).Formula = "=RiskLimits!B" & r
            wsSummary.Cells(outRow, 5).Formula = "=ABS(C" & outRow & ")/D" & outRow
            wsSummary.Cells(outRow, 6).Formula = "=SUMIFS(TradeBlotter!$L$2:$L$" & lastTradeRow & ",TradeBlotter!$C$2:$C$" & lastTradeRow & ",A" & outRow & ")"
            wsSummary.Cells(outRow, 7).Formula = "=SUMIFS(TradeBlotter!$M$2:$M$" & lastTradeRow & ",TradeBlotter!$C$2:$C$" & lastTradeRow & ",A" & outRow & ")"
            wsSummary.Cells(outRow, 8).Formula = "=ABS(SUMIFS(TradeBlotter!$N$2:$N$" & lastTradeRow & ",TradeBlotter!$C$2:$C$" & lastTradeRow & ",A" & outRow & "))"
            wsSummary.Cells(outRow, 9).Formula = "=IF(OR(E" & outRow & ">=1,H" & outRow & ">=RiskLimits!C" & r & ",F" & outRow & "<=RiskLimits!D" & r & "),""BREACH"",IF(OR(E" & outRow & ">=0.8,H" & outRow & ">=RiskLimits!C" & r & "*0.8),""WARNING"",""OK""))"
        Next r

        Dim lastSumRow As Long
        lastSumRow = lastLimitRow + 3
        Dim totRow As Long
        totRow = lastSumRow + 1

        wsSummary.Cells(totRow, 1).Value = "TOTAL DESK"
        wsSummary.Cells(totRow, 2).Formula = "=SUM(B5:B" & lastSumRow & ")"
        wsSummary.Cells(totRow, 3).Formula = "=SUM(C5:C" & lastSumRow & ")"
        wsSummary.Cells(totRow, 4).Formula = "=SUM(D5:D" & lastSumRow & ")"
        wsSummary.Cells(totRow, 5).Formula = "=ABS(C" & totRow & ")/D" & totRow
        wsSummary.Cells(totRow, 6).Formula = "=SUM(F5:F" & lastSumRow & ")"
        wsSummary.Cells(totRow, 7).Formula = "=SUM(G5:G" & lastSumRow & ")"
        wsSummary.Cells(totRow, 8).Formula = "=SUM(H5:H" & lastSumRow & ")"
        wsSummary.Rows(totRow).Font.Bold = True

        wsSummary.Range("C5:D" & totRow).NumberFormat = "#,##0.00"
        wsSummary.Range("E5:E" & totRow).NumberFormat = "0.0%"
        wsSummary.Range("F5:H" & totRow).NumberFormat = "#,##0.00"

        Application.CalculateFull

        For r = 5 To lastSumRow
            statusVal = CStr(wsSummary.Cells(r, 9).Value)
            If statusVal = "BREACH" Then
                wsSummary.Cells(r, 9).Interior.Color = RGB(254, 226, 226)
                wsSummary.Cells(r, 9).Font.Color = RGB(153, 27, 27)
                wsSummary.Cells(r, 9).Font.Bold = True
            ElseIf statusVal = "WARNING" Then
                wsSummary.Cells(r, 9).Interior.Color = RGB(254, 243, 199)
                wsSummary.Cells(r, 9).Font.Color = RGB(146, 64, 14)
                wsSummary.Cells(r, 9).Font.Bold = True
            Else
                wsSummary.Cells(r, 9).Interior.Color = RGB(220, 252, 231)
                wsSummary.Cells(r, 9).Font.Color = RGB(22, 101, 52)
            End If
        Next r
    End If

    wsSummary.Columns.AutoFit
    wsBlotter.Columns.AutoFit
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "RecalculateDeskPnLAndRisk failed (" & Err.Number & "): " & Err.Description, vbCritical
End Sub
