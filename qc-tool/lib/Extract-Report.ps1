function Extract-Report {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ReportPath
    )

    if (-not (Test-Path $ReportPath)) {
        throw "File not found: $ReportPath"
    }

    $tempDir = Join-Path $env:TEMP "qc-tool-$(Get-Date -Format 'yyyyMMddHHmmss')-$([guid]::NewGuid().ToString('N').Substring(0,8))"
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null

    $zipCopy = Join-Path $tempDir "report.zip"
    Copy-Item $ReportPath $zipCopy
    $unpackDir = Join-Path $tempDir "unpacked"
    Expand-Archive -Path $zipCopy -DestinationPath $unpackDir -Force
    Remove-Item $zipCopy

    $docXmlPath = Join-Path $unpackDir "word\document.xml"
    if (-not (Test-Path $docXmlPath)) {
        throw "Invalid docx: word/document.xml not found"
    }

    [xml]$docXml = Get-Content $docXmlPath -Raw -Encoding UTF8

    $ns = New-Object System.Xml.XmlNamespaceManager($docXml.NameTable)
    $ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
    $ns.AddNamespace("w14", "http://schemas.microsoft.com/office/word/2010/wordml")

    $paragraphs = @()
    $paraNodes = $docXml.SelectNodes("//w:p", $ns)
    $paraIndex = 0

    foreach ($pNode in $paraNodes) {
        $paraId = $pNode.GetAttribute("paraId", "http://schemas.microsoft.com/office/word/2010/wordml")
        if (-not $paraId) { $paraId = "p$paraIndex" }

        $styleNode = $pNode.SelectSingleNode("w:pPr/w:pStyle", $ns)
        $style = if ($styleNode) { $styleNode.GetAttribute("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main") } else { "" }

        $inTable = $null -ne $pNode.SelectSingleNode("ancestor::w:tc", $ns)

        $runs = $pNode.SelectNodes("w:r", $ns)
        $fullText = ""
        $runMap = @()
        $runIdx = 0

        foreach ($run in $runs) {
            $tNodes = $run.SelectNodes("w:t", $ns)
            $runText = ($tNodes | ForEach-Object { $_.InnerText }) -join ""
            if ($runText.Length -gt 0) {
                $runMap += [PSCustomObject]@{
                    Start    = $fullText.Length
                    Length   = $runText.Length
                    RunIndex = $runIdx
                }
                $fullText += $runText
            }
            $runIdx++
        }

        $paragraphs += [PSCustomObject]@{
            ParaId    = $paraId
            ParaIndex = $paraIndex
            FullText  = $fullText
            Style     = $style
            InTable   = $inTable
            RunMap    = $runMap
        }

        $paraIndex++
    }

    $section = ""
    foreach ($p in $paragraphs) {
        if ($p.Style -match "^Heading") {
            $section = $p.FullText.Trim()
        }
        $p | Add-Member -NotePropertyName "Section" -NotePropertyValue $section -Force
    }

    return [PSCustomObject]@{
        Paragraphs  = $paragraphs
        UnpackDir   = $unpackDir
        DocXmlPath  = $docXmlPath
        SourceFile  = (Split-Path $ReportPath -Leaf)
    }
}
