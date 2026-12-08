# Imports all .bas modules from vba\ into Desk_PnL_Risk_Pack.xlsx and saves as .xlsm.
# Requires Microsoft Excel installed and "Trust access to the VBA project object model" enabled.

$root = Split-Path -Parent $PSScriptRoot
$xlsxPath = Join-Path $root "output\Desk_PnL_Risk_Pack.xlsx"
$xlsmPath = Join-Path $root "Desk_PnL_Risk_Pack.xlsm"

if (-not (Test-Path $xlsxPath)) {
    python (Join-Path $root "python\run_daily.py")
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($xlsxPath)
    Get-ChildItem (Join-Path $root "vba\*.bas") | ForEach-Object {
        $wb.VBProject.VBComponents.Import($_.FullName) | Out-Null
    }
    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($xlsmPath, 52)
    $wb.Close($false)
    Write-Output "Saved macro-enabled workbook: $xlsmPath"
} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
}
