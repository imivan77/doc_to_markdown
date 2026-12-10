<#
.SYNOPSIS
    Builds DocxToMarkdown.xlsm completely offline using local Windows Excel.

.DESCRIPTION
    Creates a new macro-enabled Excel workbook (.xlsm), imports all VBA class
    and standard modules from src\vba\, executes SetupControlSheet to build
    the Control Panel worksheet, and saves DocxToMarkdown.xlsm in the project root.

.PARAMETER OutputPath
    Optional custom output path for the generated .xlsm workbook.
    Defaults to <repo-root>\DocxToMarkdown.xlsm.
#>
[CmdletBinding()]
param(
    [string]$OutputPath = ""
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$vbaDir = Join-Path $repoRoot "src\vba"

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $repoRoot "DocxToMarkdown.xlsm"
} else {
    $OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
}

$vbaFiles = @(
    "clsStringBuilder.cls",
    "modZipAndFile.bas",
    "modOoxmlMeta.bas",
    "modDocxParser.bas",
    "modDocxEntry.bas"
)

foreach ($file in $vbaFiles) {
    $fullPath = Join-Path $vbaDir $file
    if (-not (Test-Path -LiteralPath $fullPath)) {
        throw "Required VBA source file not found: $fullPath"
    }
}

$excel = $null
$wb = $null

try {
    Write-Host "Starting local Microsoft Excel (offline)..." -ForegroundColor Cyan
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false

    $wb = $excel.Workbooks.Add()

    # Access VBProject to verify Trust Center setting
    try {
        $vbComponents = $wb.VBProject.VBComponents
    } catch {
        Write-Host ""
        Write-Host "ERROR: Excel blocked programmatic VBA import." -ForegroundColor Red
        Write-Host "Either enable the Trust Center setting OR import manually (takes ~30 seconds):" -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Option A - Enable once in Excel:" -ForegroundColor White
        Write-Host "  1. Open Excel -> File -> Options -> Trust Center -> Trust Center Settings"
        Write-Host "  2. Select 'Macro Settings' -> check 'Trust access to the VBA project object model'"
        Write-Host "  3. Re-run Build-Workbook.bat (you may uncheck the setting afterward)"
        Write-Host ""
        Write-Host "Option B - Manual Import (no Trust Center change required):" -ForegroundColor White
        Write-Host "  1. Open a new Excel workbook and save it as DocxToMarkdown.xlsm (.xlsm format)"
        Write-Host "  2. Press Alt+F11 -> File -> Import File... and import all 5 files in src\vba\"
        Write-Host "  3. Press Alt+F8 -> run SetupControlSheet -> Save workbook"
        Write-Host ""
        throw
    }

    foreach ($file in $vbaFiles) {
        $fullPath = Join-Path $vbaDir $file
        Write-Host "  Importing $file ..."
        [void]$vbComponents.Import($fullPath)
    }

    Write-Host "Building 'DOCX to Markdown' Control Panel worksheet..." -ForegroundColor Cyan
    $excel.Run("SetupControlSheet")

    # Remove default empty Sheet1 if another sheet exists
    if ($wb.Worksheets.Count -gt 1) {
        for ($i = $wb.Worksheets.Count; $i -ge 1; $i--) {
            $ws = $wb.Worksheets.Item($i)
            if ($ws.Name -ne "DOCX to Markdown") {
                $ws.Delete()
            }
        }
    }

    if (Test-Path -LiteralPath $OutputPath) {
        Remove-Item -LiteralPath $OutputPath -Force
    }

    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    Write-Host "Saving workbook to $OutputPath ..." -ForegroundColor Cyan
    $wb.SaveAs($OutputPath, 52)
    $wb.Close($false)
    $wb = $null

    Write-Host ""
    Write-Host "SUCCESS! Created: $OutputPath" -ForegroundColor Green
    Write-Host "Open DocxToMarkdown.xlsm in Excel and click 'Enable Content' to use." -ForegroundColor Green
} finally {
    if ($null -ne $wb) {
        try { $wb.Close($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
