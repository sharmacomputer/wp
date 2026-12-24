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
    try { $excel.PrintCommunication = $false } catch {}

    foreach ($ws in $wb.Worksheets) {
        $used = $ws.UsedRange
        if ($null -eq $used) { continue }
        $rows = $used.Rows.Count
        $cols = $used.Columns.Count
        if ($rows -eq 1 -and $cols -eq 1 -and [string]::IsNullOrWhiteSpace([string]$used.Text)) {
            continue
        }

        $configuredSheets++
        $ps = $ws.PageSetup

        # A4 Paper (xlPaperA4 = 9)
        $ps.PaperSize = 9

        # Balanced A4 margins (clean borders + maximum readable width)
        $ps.LeftMargin = $excel.InchesToPoints(0.35)
        $ps.RightMargin = $excel.InchesToPoints(0.35)
        $ps.TopMargin = $excel.InchesToPoints(0.45)
        $ps.BottomMargin = $excel.InchesToPoints(0.45)
        $ps.HeaderMargin = $excel.InchesToPoints(0.2)
        $ps.FooterMargin = $excel.InchesToPoints(0.2)

        # Smart Orientation: explicit command OR auto-detect from column count / width
        if ($Orientation -eq "landscape") {
            $ps.Orientation = 2  # xlLandscape
        } elseif ($Orientation -eq "portrait") {
            $ps.Orientation = 1  # xlPortrait
        } else {
            if ($cols -ge 7 -or $used.Width -gt 500) {
                $ps.Orientation = 2  # xlLandscape
            } else {
                $ps.Orientation = 1  # xlPortrait
            }
        }

        # Fit all columns onto 1 page width; keep height natural unless FitTall=1
        $ps.Zoom = $false
        $ps.FitToPagesWide = 1
        if ($FitTall -eq "1") {
            $ps.FitToPagesTall = 1
        } else {
            $ps.FitToPagesTall = $false
        }

        $ps.CenterHorizontally = $true
        $ps.PrintGridlines = $true
    }

    try { $excel.PrintCommunication = $true } catch {}

    if ($configuredSheets -eq 0) {
        throw "Workbook has no printable data."
    }

    # Export to PDF (xlTypePDF = 0, xlQualityStandard = 0)
    $wb.ExportAsFixedFormat(0, $OutputPdf, 0, $true, $false)
    Write-Output "EXCEL_PDF_OK sheets=$configuredSheets orientation=$Orientation"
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
