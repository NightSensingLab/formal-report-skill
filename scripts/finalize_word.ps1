<#
.SYNOPSIS
    Updates TOC and all dynamic fields (PAGE, SECTIONPAGES) in a .docx file via
    Microsoft Word COM, saves the updated .docx, and optionally exports a .pdf
    with identical layout and heading bookmarks.

.PARAMETER DocxPath
    Full path to the input/output .docx file (updated in place).

.PARAMETER PdfOut
    Optional full path to export a matching .pdf file.
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$DocxPath,

    [Parameter(Mandatory = $false)]
    [string]$PdfOut = ""
)

$ErrorActionPreference = "Stop"

$resolvedDocx = (Resolve-Path -LiteralPath $DocxPath).Path
$resolvedPdf = ""
if ($PdfOut -ne "") {
    $pdfDir = Split-Path -Parent $PdfOut
    if ($pdfDir -and -not (Test-Path -LiteralPath $pdfDir)) {
        New-Item -ItemType Directory -Path $pdfDir -Force | Out-Null
    }
    $resolvedPdf = [System.IO.Path]::GetFullPath($PdfOut)
}

$word = $null
$doc = $null

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0  # wdAlertsNone
    $word.ScreenUpdating = $false

    $doc = $word.Documents.Open($resolvedDocx, $false, $false, $false)

    # 1. Update TOC first so TOC pagination settles
    foreach ($toc in $doc.TablesOfContents) {
        $toc.Update()
    }

    # 2. Repaginate and update all body + header + footer fields (PAGE / SECTIONPAGES)
    $doc.Repaginate()
    $null = $doc.Fields.Update()
    foreach ($sec in $doc.Sections) {
        foreach ($hdr in $sec.Headers) {
            if ($hdr.Exists) {
                $null = $hdr.Range.Fields.Update()
            }
        }
        foreach ($ftr in $sec.Footers) {
            if ($ftr.Exists) {
                $null = $ftr.Range.Fields.Update()
            }
        }
    }

    # 3. Second pass on TOC to ensure exact final page numbers + uniform pure black SimSun/TNR font
    foreach ($toc in $doc.TablesOfContents) {
        $toc.Update()
        $toc.Range.Font.Color = 0  # wdColorBlack
        $toc.Range.Font.Underline = 0  # wdUnderlineNone
        $toc.Range.Font.NameFarEast = "宋体"
        $toc.Range.Font.NameAscii = "Times New Roman"
        $toc.Range.Font.NameOther = "Times New Roman"
    }
    $doc.Repaginate()

    # 4. Save updated DOCX in place
    $doc.Save()
    Write-Output "OK: Updated TOC & fields -> $resolvedDocx"

    # 5. Export PDF if requested
    if ($resolvedPdf -ne "") {
        # wdExportFormatPDF = 17, wdExportOptimizeForPrint = 0, wdExportAllDocument = 0,
        # wdExportDocumentContent = 0, wdExportCreateHeadingBookmarks = 1
        $doc.ExportAsFixedFormat(
            $resolvedPdf,
            17,
            $false,
            0,
            0,
            1,
            1,
            0,
            $true,
            $true,
            1,
            $true,
            $true,
            $false
        )
        Write-Output "OK: Exported PDF -> $resolvedPdf"
    }
}
finally {
    if ($null -ne $doc) {
        try { $doc.Close($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
    }
    if ($null -ne $word) {
        try { $word.Quit($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
