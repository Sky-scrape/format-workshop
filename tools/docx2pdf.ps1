# Export a .docx file to .pdf using whichever local Office suite is installed
# (Microsoft Word or WPS Writer) for local visual preview rendering.
#
# Pure ASCII only (Windows PowerShell 5.1 reads BOM-less .ps1 as ANSI).
# Safe COM lifecycle: never closes the user's open documents and only quits the
# Office instance if this script created an empty one.
#
# Usage:
#   docx2pdf.ps1 -In <in.docx> -Out <out.pdf> [-From 1 -To 2] -ProgId Word.Application
#   docx2pdf.ps1 -BatchIn "<in1>|<in2>" -BatchOut "<out1>|<out2>" [-From 1 -To 2] -ProgId Word.Application
#
# Exit codes:
#   0  exported, all output PDFs exist
#   2  suite present but export failed
#   3  suite not installed / COM ProgId unavailable
param(
    [string]$In = "",
    [string]$Out = "",
    [string]$BatchIn = "",
    [string]$BatchOut = "",
    [int]$From = 0,
    [int]$To = 0,
    [string]$ProgId = "Word.Application"
)

$ErrorActionPreference = "Stop"

$pairs = @()
if ($BatchIn -and $BatchOut) {
    $ins = $BatchIn -split '\|'
    $outs = $BatchOut -split '\|'
    if ($ins.Count -ne $outs.Count -or $ins.Count -eq 0) { exit 2 }
    for ($i = 0; $i -lt $ins.Count; $i++) {
        if ($ins[$i] -and $outs[$i]) {
            $pairs += ,@($ins[$i], $outs[$i])
        }
    }
} elseif ($In -and $Out) {
    $pairs += ,@($In, $Out)
} else {
    exit 2
}

$app = $null
$ownInstance = $false
try {
    $app = New-Object -ComObject $ProgId
    try { $ownInstance = ($app.Documents.Count -eq 0) } catch { $ownInstance = $true }
} catch {
    exit 3
}

function Export-SingleDoc($officeApp, $inPath, $outPath, $fromPage, $toPage) {
    $doc = $null
    try {
        $doc = $officeApp.Documents.Open($inPath, $false, $true, $false)
        $exported = $false
        if ($fromPage -gt 0 -and $toPage -ge $fromPage) {
            # 17 = wdFormatPDF, 0 = wdExportOptimizeForPrint, 3 = wdExportFromTo.
            # WPS Writer versions vary on 7-arg positional support, so always fall back.
            try {
                $doc.ExportAsFixedFormat($outPath, 17, $false, 0, 3, $fromPage, $toPage)
                $exported = (Test-Path -LiteralPath $outPath)
            } catch { }
        }
        if (-not $exported) {
            try {
                $doc.ExportAsFixedFormat($outPath, 17)
                $exported = (Test-Path -LiteralPath $outPath)
            } catch { }
        }
        if (-not $exported) {
            try { $doc.SaveAs2($outPath, 17) } catch { $doc.SaveAs($outPath, 17) }
        }
        return (Test-Path -LiteralPath $outPath)
    } catch {
        return $false
    } finally {
        if ($doc) {
            try { $doc.Saved = $true } catch { }
            try { $doc.Close() } catch { }
        }
    }
}

$origAlerts = $null
try {
    if ($ownInstance) {
        try { $app.Visible = $false } catch { }
    } else {
        try { $origAlerts = $app.DisplayAlerts } catch { }
    }
    try { $app.DisplayAlerts = 0 } catch { }

    $allOk = $true
    foreach ($pair in $pairs) {
        if (-not (Export-SingleDoc $app $pair[0] $pair[1] $From $To)) {
            $allOk = $false
        }
    }
    if (-not $allOk) { exit 2 }
    exit 0
}
catch {
    exit 2
}
finally {
    if ($app) {
        if ($ownInstance) {
            try { $app.Quit() } catch { }
        } elseif ($null -ne $origAlerts) {
            try { $app.DisplayAlerts = $origAlerts } catch { }
        }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
    }
}
