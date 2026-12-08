Attribute VB_Name = "modReportExport"
Option Explicit

' Master daily macro: imports blotter & rates, recalculates P&L/risk formulas,
' formats DeskSummary for landscape printing, and exports a dated PDF risk pack.

Private Const CREATE_OUTLOOK_DRAFT As Boolean = False

Public Sub RunDailyDeskPack()
    Dim wb As Workbook
    Dim wsSummary As Worksheet
    Dim outDir As String
    Dim pdfPath As String

    On Error GoTo ErrHandler

    Set wb = ThisWorkbook
    outDir = wb.Path & Application.PathSeparator & "output"
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    modBlotterImport.ImportDailyBlotterAndRates
    modPnLRiskCalc.RecalculateDeskPnLAndRisk

    Set wsSummary = wb.Worksheets("DeskSummary")
    With wsSummary.PageSetup
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With

    pdfPath = outDir & Application.PathSeparator & "Desk_Risk_Pack_" & Format$(Date, "yyyymmdd") & ".pdf"
    wsSummary.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=pdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    If CREATE_OUTLOOK_DRAFT Then
        DraftDeskEmail pdfPath, wsSummary
    End If

    MsgBox "Daily Desk Risk Pack exported to: " & pdfPath, vbInformation
    Exit Sub

ErrHandler:
    MsgBox "RunDailyDeskPack failed (" & Err.Number & "): " & Err.Description, vbCritical
End Sub

Private Sub DraftDeskEmail(ByVal pdfPath As String, ByVal wsSummary As Worksheet)
    Dim olApp As Object
    Dim olMail As Object

    On Error GoTo EmailErr
    Set olApp = CreateObject("Outlook.Application")
    Set olMail = olApp.CreateItem(0)

    With olMail
        .Subject = "Daily FX & Rates Desk P&L / Risk Summary - " & Format$(Date, "yyyy-mm-dd")
        .Body = "Attached is today's automated Desk P&L & Risk Pack." & vbCrLf & _
                "Total MtM P&L (MYR): " & Format$(wsSummary.Range("F8").Value, "#,##0.00")
        .Attachments.Add pdfPath
        .Display
    End With
    Exit Sub

EmailErr:
    ' Outlook not available in headless runs
End Sub
