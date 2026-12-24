param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputPdf,
    [string]$Orientation = "auto",
    [string]$FitTall = "auto"
)

$ErrorActionPreference = "Stop"
$excel = $null
$wb = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.AskToUpdateLinks = $false
    $excel.AlertBeforeOverwriting = $false
    $excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable

    # Use local virtual PDF printer ("Microsoft Print to PDF on NeXX:") so offline Wi-Fi/network printers never hang ExportAsFixedFormat
    try {
        $devVal = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -ErrorAction SilentlyContinue).'Microsoft Print to PDF'
        if ($devVal -and $devVal -match 'Ne\d+:') {
            $excel.ActivePrinter = "Microsoft Print to PDF on $($Matches[0])"
        }
    } catch {}

    $wb = $excel.Workbooks.Open($InputPath, 0, $true, 5, "", "", $true)
    $configuredSheets = 0
    $summary = @()

    foreach ($ws in $wb.Worksheets) {
        # Find actual last non-empty row and column (ignores trailing empty formatted cells from Google Sheets)
        $lastCellRow = $ws.Cells.Find("*", [Type]::Missing, -4163, 2, 1, 2)  # xlValues, xlPart, xlByRows, xlPrevious
        $lastCellCol = $ws.Cells.Find("*", [Type]::Missing, -4163, 2, 2, 2)  # xlValues, xlPart, xlByColumns, xlPrevious
        if ($null -eq $lastCellRow -or $null -eq $lastCellCol) {
            continue
        }

        $lastRow = [Math]::Max(1, $lastCellRow.Row)
        $lastCol = [Math]::Max(1, $lastCellCol.Column)
        $printRange = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastRow, $lastCol))
        try { [void]$printRange.Columns.AutoFit() } catch {}

        $configuredSheets++
        $ps = $ws.PageSetup
        $ps.PrintArea = $printRange.Address()

        # A4 Paper (xlPaperA4 = 9)
        $ps.PaperSize = 9

        # Crisp full-page A4 margins (~5mm left/right, ~6mm top/bottom)
        $ps.LeftMargin = $excel.InchesToPoints(0.2)
        $ps.RightMargin = $excel.InchesToPoints(0.2)
        $ps.TopMargin = $excel.InchesToPoints(0.25)
        $ps.BottomMargin = $excel.InchesToPoints(0.25)
        $ps.HeaderMargin = $excel.InchesToPoints(0.1)
        $ps.FooterMargin = $excel.InchesToPoints(0.1)

        # Smart Orientation based on actual non-empty columns/width
        $chosenOrient = $Orientation
        if ($Orientation -eq "landscape") {
            $ps.Orientation = 2  # xlLandscape
        } elseif ($Orientation -eq "portrait") {
            $ps.Orientation = 1  # xlPortrait
        } else {
            if ($lastCol -ge 7 -or $printRange.Width -gt 520) {
                $ps.Orientation = 2  # xlLandscape
                $chosenOrient = "auto->landscape"
            } else {
                $ps.Orientation = 1  # xlPortrait
                $chosenOrient = "auto->portrait"
            }
        }

        # Fit all actual columns onto 1 page width; keep height natural unless FitTall=1
        $ps.Zoom = $false
        $ps.FitToPagesWide = 1
        if ($FitTall -eq "1") {
            $ps.FitToPagesTall = 1
        } else {
            $ps.FitToPagesTall = $false
        }

        $ps.CenterHorizontally = $true
        $ps.PrintGridlines = $true
        $summary += "${lastRow}x${lastCol}($chosenOrient)"
    }

    if ($configuredSheets -eq 0) {
        throw "Workbook has no printable data."
    }

    # Export to PDF (xlTypePDF = 0, xlQualityStandard = 0)
    $wb.ExportAsFixedFormat(0, $OutputPdf, 0, $true, $false)
    Write-Output "EXCEL_PDF_OK sheets=$configuredSheets range=$($summary -join ',')"
}
finally {
    if ($null -ne $wb) {
        try { $wb.Close($false) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch {}
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
