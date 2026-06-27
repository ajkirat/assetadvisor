param(
    [Parameter(Mandatory)]
    [string]$ReportPath,

    [Parameter(Mandatory)]
    [string]$CorrectionsPath
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $ReportPath)) { throw "Report not found: $ReportPath" }
if (-not (Test-Path $CorrectionsPath)) { throw "Corrections file not found: $CorrectionsPath" }

$corrections = (Get-Content $CorrectionsPath -Raw -Encoding UTF8 | ConvertFrom-Json).corrections

if (-not $corrections -or $corrections.Count -eq 0) {
    Write-Host "No corrections to apply." -ForegroundColor Yellow
    return
}

Write-Host "`n=== Applying Corrections ===" -ForegroundColor Green
Write-Host "Report: $ReportPath"
Write-Host "Corrections: $($corrections.Count)"

$baseName = [System.IO.Path]::GetFileNameWithoutExtension($ReportPath)
$dir = Split-Path $ReportPath -Parent
$correctedPath = Join-Path $dir "${baseName}_corrected.docx"

$tempDir = Join-Path $env:TEMP "qc-apply-$(Get-Date -Format 'yyyyMMddHHmmss')-$([guid]::NewGuid().ToString('N').Substring(0,8))"
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

$zipCopy = Join-Path $tempDir "report.zip"
Copy-Item $ReportPath $zipCopy
$unpackDir = Join-Path $tempDir "unpacked"
Expand-Archive -Path $zipCopy -DestinationPath $unpackDir -Force
Remove-Item $zipCopy

$docXmlPath = Join-Path $unpackDir "word\document.xml"
[xml]$docXml = Get-Content $docXmlPath -Raw -Encoding UTF8

$ns = New-Object System.Xml.XmlNamespaceManager($docXml.NameTable)
$ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
$ns.AddNamespace("w14", "http://schemas.microsoft.com/office/word/2010/wordml")

$sorted = $corrections | Sort-Object { $_.paraIndex }, { -($_.charOffset) }

$applied = 0
$skipped = 0

foreach ($corr in $sorted) {
    $paraNode = $null

    foreach ($p in $docXml.SelectNodes("//w:p", $ns)) {
        $pid = $p.GetAttribute("paraId", "http://schemas.microsoft.com/office/word/2010/wordml")
        if ($pid -eq $corr.paraId) {
            $paraNode = $p
            break
        }
    }

    if (-not $paraNode) {
        Write-Warning "Paragraph not found for paraId=$($corr.paraId), skipping: '$($corr.original)' -> '$($corr.replacement)'"
        $skipped++
        continue
    }

    $runs = $paraNode.SelectNodes("w:r", $ns)
    $fullText = ""
    $runMap = @()
    $runIdx = 0

    foreach ($run in $runs) {
        $tNodes = $run.SelectNodes("w:t", $ns)
        $runText = ($tNodes | ForEach-Object { $_.InnerText }) -join ""
        if ($runText.Length -gt 0) {
            $runMap += @{ Start = $fullText.Length; Length = $runText.Length; RunIndex = $runIdx; Node = $run }
            $fullText += $runText
        }
        $runIdx++
    }

    $offset = $corr.charOffset
    $length = $corr.charLength
    $original = $corr.original
    $replacement = $corr.replacement

    $matchText = $fullText.Substring($offset, [Math]::Min($length, $fullText.Length - $offset))
    if ($matchText -ne $original) {
        Write-Warning "Text mismatch at paraId=$($corr.paraId) offset=$offset. Expected='$original', Found='$matchText'. Skipping."
        $skipped++
        continue
    }

    $affectedRuns = @()
    foreach ($rm in $runMap) {
        $runStart = $rm.Start
        $runEnd = $rm.Start + $rm.Length
        $matchEnd = $offset + $length
        if ($runEnd -gt $offset -and $runStart -lt $matchEnd) {
            $affectedRuns += $rm
        }
    }

    if ($affectedRuns.Count -eq 1) {
        $rm = $affectedRuns[0]
        $run = $rm.Node
        $tNode = $run.SelectSingleNode("w:t", $ns)
        if ($tNode) {
            $localOffset = $offset - $rm.Start
            $before = $tNode.InnerText.Substring(0, $localOffset)
            $after = $tNode.InnerText.Substring($localOffset + $length)
            $tNode.InnerText = $before + $replacement + $after
            if ($tNode.InnerText -match '^\s' -or $tNode.InnerText -match '\s$') {
                $tNode.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve")
            }
        }
        $applied++
    }
    elseif ($affectedRuns.Count -gt 1) {
        $firstRm = $affectedRuns[0]
        $firstRun = $firstRm.Node
        $firstT = $firstRun.SelectSingleNode("w:t", $ns)

        if ($firstT) {
            $localOffset = $offset - $firstRm.Start
            $beforeText = $firstT.InnerText.Substring(0, $localOffset)

            $lastRm = $affectedRuns[-1]
            $lastRun = $lastRm.Node
            $lastT = $lastRun.SelectSingleNode("w:t", $ns)
            $matchEndInLast = ($offset + $length) - $lastRm.Start
            $afterText = ""
            if ($lastT -and $matchEndInLast -lt $lastT.InnerText.Length) {
                $afterText = $lastT.InnerText.Substring($matchEndInLast)
            }

            $firstT.InnerText = $beforeText + $replacement + $afterText
            if ($firstT.InnerText -match '^\s' -or $firstT.InnerText -match '\s$') {
                $firstT.SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve")
            }

            for ($i = 1; $i -lt $affectedRuns.Count; $i++) {
                $otherRun = $affectedRuns[$i].Node
                $otherT = $otherRun.SelectSingleNode("w:t", $ns)
                if ($otherT) {
                    if ($i -eq ($affectedRuns.Count - 1)) {
                        $otherT.InnerText = ""
                    } else {
                        $otherT.InnerText = ""
                    }
                }
            }
        }
        $applied++
    }
    else {
        Write-Warning "No matching runs found for correction at paraId=$($corr.paraId). Skipping."
        $skipped++
    }
}

$settings = New-Object System.Xml.XmlWriterSettings
$settings.Encoding = New-Object System.Text.UTF8Encoding($true)
$settings.Indent = $false
$writer = [System.Xml.XmlWriter]::Create($docXmlPath, $settings)
$docXml.Save($writer)
$writer.Close()

if (Test-Path $correctedPath) {
    Remove-Item $correctedPath -Force
}

[System.IO.Compression.ZipFile]::CreateFromDirectory(
    $unpackDir,
    $correctedPath,
    [System.IO.Compression.CompressionLevel]::Optimal,
    $false
)

Remove-Item $tempDir -Recurse -Force -ErrorAction SilentlyContinue

Write-Host "`n=== Corrections Applied ===" -ForegroundColor Green
Write-Host "Applied: $applied corrections"
if ($skipped -gt 0) {
    Write-Host "Skipped: $skipped corrections (see warnings above)" -ForegroundColor Yellow
}
Write-Host "Output:  $correctedPath"
