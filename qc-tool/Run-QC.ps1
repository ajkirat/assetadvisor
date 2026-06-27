param(
    [Parameter(Mandatory)]
    [string]$ReportPath,

    [ValidateSet('UK','US')]
    [string]$Language = 'UK',

    [string]$OutputDir
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$libDir = Join-Path $scriptDir "lib"
$rulesDir = Join-Path $scriptDir "rules"

. (Join-Path $libDir "Extract-Report.ps1")
. (Join-Path $libDir "Test-Rules.ps1")
. (Join-Path $libDir "New-QCReport.ps1")

$resolvedPath = Resolve-Path $ReportPath -ErrorAction Stop
Write-Host "`n=== ED Report QC Tool ===" -ForegroundColor Green
Write-Host "Report:   $resolvedPath"
Write-Host "Language: $Language English`n"

Write-Host "[1/3] Extracting text from document..." -ForegroundColor Cyan
$extracted = Extract-Report -ReportPath $resolvedPath

$totalParas = $extracted.Paragraphs.Count
$textParas = ($extracted.Paragraphs | Where-Object { $_.FullText.Trim().Length -gt 0 }).Count
Write-Host "  Found $totalParas paragraphs ($textParas with text)"

Write-Host "[2/3] Running QC rule checks..." -ForegroundColor Cyan
$rulesPath = Join-Path $rulesDir "qc_rules.json"
$ukUsPath = Join-Path $rulesDir "uk_us_words.json"

$findings = Test-Rules -Paragraphs $extracted.Paragraphs -RulesPath $rulesPath -UkUsPath $ukUsPath -Language $Language

$errorCount = ($findings | Where-Object { $_.Severity -eq 'error' }).Count
$warningCount = ($findings | Where-Object { $_.Severity -eq 'warning' }).Count
$infoCount = ($findings | Where-Object { $_.Severity -eq 'info' }).Count
Write-Host "  Found $($findings.Count) issues: $errorCount errors, $warningCount warnings, $infoCount info"

if (-not $OutputDir) {
    $OutputDir = Split-Path $resolvedPath -Parent
}
if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

$baseName = [System.IO.Path]::GetFileNameWithoutExtension($resolvedPath)
$htmlPath = Join-Path $OutputDir "${baseName}_qc_report.html"

Write-Host "[3/3] Generating interactive QC report..." -ForegroundColor Cyan
$outputFile = New-QCReport -Findings $findings -Paragraphs $extracted.Paragraphs -OutputPath $htmlPath -SourceFile $extracted.SourceFile -Language $Language

Write-Host "`n=== QC Complete ===" -ForegroundColor Green
Write-Host "Report saved to: $outputFile"
Write-Host "`nNext steps:"
Write-Host "  1. Open the HTML report in your browser"
Write-Host "  2. Review findings, Accept or Reject each one"
Write-Host "  3. Click 'Export Accepted Corrections' to download corrections JSON"
Write-Host "  4. Run: .\qc-tool\lib\Apply-Corrections.ps1 -ReportPath `"$resolvedPath`" -CorrectionsPath `"path\to\corrections.json`""

try {
    Start-Process $outputFile
    Write-Host "`nReport opened in default browser." -ForegroundColor Cyan
} catch {
    Write-Host "`nCould not auto-open report. Please open manually: $outputFile" -ForegroundColor Yellow
}

if ($extracted.UnpackDir -and (Test-Path $extracted.UnpackDir)) {
    Remove-Item $extracted.UnpackDir -Recurse -Force -ErrorAction SilentlyContinue
}
