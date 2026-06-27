function Test-Rules {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [array]$Paragraphs,

        [Parameter(Mandatory)]
        [string]$RulesPath,

        [Parameter(Mandatory)]
        [string]$UkUsPath,

        [ValidateSet('UK','US')]
        [string]$Language = 'UK'
    )

    $rules = Get-Content $RulesPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $ukUs = Get-Content $UkUsPath -Raw -Encoding UTF8 | ConvertFrom-Json

    $findings = @()
    $findingId = 0

    foreach ($para in $Paragraphs) {
        $text = $para.FullText
        if (-not $text -or $text.Trim().Length -eq 0) { continue }

        foreach ($categoryName in @("spelling","units","plurals","placeholders","dates","style","informal")) {
            $categoryRules = $rules.$categoryName
            if (-not $categoryRules) { continue }

            foreach ($rule in $categoryRules) {
                $options = [System.Text.RegularExpressions.RegexOptions]::None
                if ($rule.caseSensitive -eq $false) {
                    $options = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
                }

                try {
                    $matches = [regex]::Matches($text, $rule.pattern, $options)
                } catch {
                    Write-Warning "Regex error in rule '$($rule.pattern)': $_"
                    continue
                }

                foreach ($m in $matches) {
                    $runIndex = -1
                    foreach ($rm in $para.RunMap) {
                        if ($m.Index -ge $rm.Start -and $m.Index -lt ($rm.Start + $rm.Length)) {
                            $runIndex = $rm.RunIndex
                            break
                        }
                    }

                    $findings += [PSCustomObject]@{
                        Id           = "F$findingId"
                        ParaId       = $para.ParaId
                        ParaIndex    = $para.ParaIndex
                        RunIndex     = $runIndex
                        CharOffset   = $m.Index
                        CharLength   = $m.Length
                        OriginalText = $m.Value
                        Suggested    = $rule.replacement
                        RuleId       = "$categoryName-$($categoryRules.IndexOf($rule))"
                        Category     = $categoryName
                        Severity     = $rule.severity
                        Description  = $rule.desc
                        Context      = $text
                        Section      = $para.Section
                    }
                    $findingId++
                }
            }
        }

        foreach ($pair in $ukUs.pairs) {
            if ($Language -eq 'UK') {
                $wrongWord = $pair.us
                $correctWord = $pair.uk
            } else {
                $wrongWord = $pair.uk
                $correctWord = $pair.us
            }

            $pattern = "\b$([regex]::Escape($wrongWord))\b"
            try {
                $matches = [regex]::Matches($text, $pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
            } catch {
                continue
            }

            foreach ($m in $matches) {
                $replacement = $correctWord
                if ($m.Value[0] -cmatch '[A-Z]') {
                    $replacement = $correctWord.Substring(0,1).ToUpper() + $correctWord.Substring(1)
                }

                $runIndex = -1
                foreach ($rm in $para.RunMap) {
                    if ($m.Index -ge $rm.Start -and $m.Index -lt ($rm.Start + $rm.Length)) {
                        $runIndex = $rm.RunIndex
                        break
                    }
                }

                $findings += [PSCustomObject]@{
                    Id           = "F$findingId"
                    ParaId       = $para.ParaId
                    ParaIndex    = $para.ParaIndex
                    RunIndex     = $runIndex
                    CharOffset   = $m.Index
                    CharLength   = $m.Length
                    OriginalText = $m.Value
                    Suggested    = $replacement
                    RuleId       = "uk_us-$wrongWord"
                    Category     = "uk_us"
                    Severity     = "warning"
                    Description  = "$Language English: '$($m.Value)' should be '$replacement'"
                    Context      = $text
                    Section      = $para.Section
                }
                $findingId++
            }
        }
    }

    return $findings
}
