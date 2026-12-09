<#
.SYNOPSIS
    Open a .docx in Microsoft Word and export it to PDF, for authoritative checks.

.DESCRIPTION
    Word is the only renderer that agrees with what the user will see: LibreOffice-
    backed previews draw frames around inline formulas and lack Cambria Math. This
    script opens the document read-only and invisible, exports a PDF, reports page /
    word / character counts, and always quits Word.

    A failure here means Word refused the package (a repair prompt or a corrupt
    OOXML part), so treat any non-zero exit as a real defect, not a flake.

.EXAMPLE
    pwsh -File verify_with_word.ps1 -Docx .\out.docx -Pdf .\out.pdf
#>
param(
    [Parameter(Mandatory = $true)][string]$Docx,
    [Parameter(Mandatory = $true)][string]$Pdf
)

$ErrorActionPreference = 'Stop'
$docxPath = (Resolve-Path -LiteralPath $Docx).Path
$pdfPath = [System.IO.Path]::GetFullPath($Pdf)
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    # Open(FileName, ConfirmConversions=false, ReadOnly=true)
    $doc = $word.Documents.Open($docxPath, $false, $true)
    # ExportAsFixedFormat(OutputFileName, ExportFormat=17 (wdExportFormatPDF))
    $doc.ExportAsFixedFormat($pdfPath, 17)
    $pages = $doc.ComputeStatistics(2)   # wdStatisticPages
    $words = $doc.ComputeStatistics(0)   # wdStatisticWords
    $chars = $doc.ComputeStatistics(3)   # wdStatisticCharacters
    $doc.Close($false)
    Write-Output "OK pages=$pages words=$words chars=$chars pdf=$pdfPath"
    exit 0
}
catch {
    Write-Error ("Word export failed: " + $_.Exception.Message)
    exit 1
}
finally {
    if ($word -ne $null) {
        try { $word.Quit() } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
}
