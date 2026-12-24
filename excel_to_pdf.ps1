param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [string]$OutputPdf = "",
    [string]$Orientation = "auto",
    [string]$FitTall = "auto",
    [switch]$DirectPrint,
    [string]$PrinterName = "",
    [int]$Copies = 1,
    [string]$Pages = "",
    [string]$Monochrome = "false"
)

$ErrorActionPreference = "Stop"
$excel = $null
$wb = $null

function Set-ExcelPrinterByName($excelApp, $targetName) {
    if ([string]::IsNullOrWhiteSpace($targetName)) { return $false }
    try {
        $devices = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -ErrorAction SilentlyContinue
        if ($devices) {
            $prop = $devices.PSObject.Properties | Where-Object { $_.Name -eq $targetName } | Select-Object -First 1
            if ($prop -and $prop.Value -match 'Ne\d+:') {
                $excelApp.ActivePrinter = "$targetName on $($Matches[0])"
                return $true
            }
        }
    } catch {}
    return $false
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.AskToUpdateLinks = $false
    $excel.AlertBeforeOverwriting = $false
    $excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable

    $activePrinterUsed = "Default"
    if ($DirectPrint) {
        if (-not [string]::IsNullOrWhiteSpace($PrinterName)) {
            if (Set-ExcelPrinterByName $excel $PrinterName) {
                $activePrinterUsed = $PrinterName
            }
        }
    } else {
        # Use local virtual PDF printer ("Microsoft Print to PDF on NeXX:") so offline printers never hang ExportAsFixedFormat
        [void](Set-ExcelPrinterByName $excel "Microsoft Print to PDF")
    }

    $wb = $excel.Workbooks.Open($InputPath, 0, $true, 5, "", "", $true)
    $configuredSheets = 0
    $summary = @()

    foreach ($ws in $wb.Worksheets) {
        # Find actual last non-empty row and column (ignores trailing empty formatted cells)
        $lastCellRow = $ws.Cells.Find("*", [Type]::Missing, -4163, 2, 1, 2)  # xlValues, xlPart, xlByRows, xlPrevious
        $lastCellCol = $ws.Cells.Find("*", [Type]::Missing, -4163, 2, 2, 2)  # xlValues, xlPart, xlByColumns, xlPrevious
        if ($null -eq $lastCellRow -or $null -eq $lastCellCol) {
            continue
        }

        $lastRow = [Math]::Max(1, $lastCellRow.Row)
        $lastCol = [Math]::Max(1, $lastCellCol.Column)
        $printRange = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastRow, $lastCol))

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

        # Smart Orientation based on actual non-empty columns/width or explicit command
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

        # Fit all actual columns onto 1 page width; fit height onto 1 page if FitTall=1 OR sheet is <= 35 rows
        $ps.Zoom = $false
        $ps.FitToPagesWide = 1
        if ($FitTall -eq "1" -or $lastRow -le 35) {
            $ps.FitToPagesTall = 1
            # Proportionally stretch row heights if table is shorter than A4 printable height
            try {
                $isLand = ($ps.Orientation -eq 2)
                $pWidth = if ($isLand) { 813.0 } else { 566.0 }
                $pHeight = if ($isLand) { 559.0 } else { 805.0 }
                $rangeW = [double]$printRange.Width
                $rangeH = [double]$printRange.Height
                if ($rangeW -gt 0 -and $rangeH -gt 0) {
                    $scaleW = [Math]::Min(1.0, $pWidth / $rangeW)
                    $targetH = ($pHeight * 0.92) / $scaleW
                    if ($targetH -gt ($rangeH * 1.05)) {
                        $factor = [Math]::Min(3.0, $targetH / $rangeH)
                        for ($r = 1; $r -le $lastRow; $r++) {
                            $rowObj = $ws.Rows.Item($r)
                            $curH = [double]$rowObj.RowHeight
                            if ($curH -gt 0) {
                                $rowObj.RowHeight = [Math]::Min(409.0, [Math]::Round($curH * $factor, 1))
                            }
                        }
                    }
                }
            } catch {}
        } else {
            $ps.FitToPagesTall = $false
        }

        if ($DirectPrint) {
            $ps.BlackAndWhite = ($Monochrome -eq "true")
        }

        $ps.CenterHorizontally = $true
        $ps.PrintGridlines = $true
        $summary += "${lastRow}x${lastCol}($chosenOrient)"
    }

    if ($configuredSheets -eq 0) {
        throw "Workbook has no printable data."
    }

    if ($DirectPrint) {
        $fromPage = [Type]::Missing
        $toPage = [Type]::Missing
        if ($Pages -match '^(\d+)$') {
            $fromPage = [int]$Matches[1]
            $toPage = [int]$Matches[1]
        } elseif ($Pages -match '^(\d+)-(\d+)$') {
            $fromPage = [int]$Matches[1]
            $toPage = [int]$Matches[2]
        }
        $copyCount = [Math]::Max(1, $Copies)
        $wb.PrintOut($fromPage, $toPage, $copyCount, $false, [Type]::Missing, $false, $true)
        Write-Output "EXCEL_DIRECT_PRINT_OK printer=$activePrinterUsed copies=$copyCount bw=$Monochrome range=$($summary -join ',')"
    } else {
        if ([string]::IsNullOrWhiteSpace($OutputPdf)) {
            throw "OutputPdf is required when not using -DirectPrint."
        }
        $wb.ExportAsFixedFormat(0, $OutputPdf, 0, $true, $false)
        Write-Output "EXCEL_PDF_OK sheets=$configuredSheets range=$($summary -join ',')"
    }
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
