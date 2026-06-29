param(
    [string]$InputPath = "",
    [string]$OutputDir = "",
    [switch]$Recurse,
    [switch]$HiddenWord,
    [switch]$KeepWordOpen
)

$ErrorActionPreference = "Stop"

function Resolve-FullPath {
    param([string]$PathValue)
    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $PathValue))
}

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = Join-Path $scriptDir "Converted"
} else {
    $OutputDir = Resolve-FullPath $OutputDir
}

if (-not (Test-Path -LiteralPath $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir | Out-Null
}

$pdfs = @()
if ([string]::IsNullOrWhiteSpace($InputPath)) {
    $pdfs = Get-ChildItem -LiteralPath $scriptDir -Filter "*.pdf" -File
} else {
    $resolvedInput = Resolve-FullPath $InputPath
    if (-not (Test-Path -LiteralPath $resolvedInput)) {
        throw "Input path does not exist: $resolvedInput"
    }
    $item = Get-Item -LiteralPath $resolvedInput
    if ($item.PSIsContainer) {
        $pdfs = Get-ChildItem -LiteralPath $item.FullName -Filter "*.pdf" -File -Recurse:$Recurse
    } elseif ($item.Extension -ieq ".pdf") {
        $pdfs = @($item)
    } else {
        throw "Input file must be a .pdf file: $resolvedInput"
    }
}

if ($pdfs.Count -eq 0) {
    throw "No .pdf files found."
}

$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = -not $HiddenWord
    $word.DisplayAlerts = 0

    foreach ($pdf in $pdfs) {
        $outputPath = Join-Path $OutputDir ($pdf.BaseName + ".docx")
        Write-Host "Converting `"$($pdf.Name)`" to DOCX..."

        $doc = $null
        try {
            $doc = $word.Documents.Open($pdf.FullName, $false, $true, $false)
            $doc.SaveAs2($outputPath, 16)
            Write-Host "Wrote $outputPath"
        } finally {
            if ($doc -ne $null) {
                $doc.Close($false) | Out-Null
            }
        }
    }
} finally {
    if ($word -ne $null -and -not $KeepWordOpen) {
        $word.Quit() | Out-Null
    }
}

Write-Host "Done. DOCX files were written to `"$OutputDir`""
