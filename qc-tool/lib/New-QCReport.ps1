function New-QCReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [array]$Findings,

        [Parameter(Mandatory)]
        [array]$Paragraphs,

        [Parameter(Mandatory)]
        [string]$OutputPath,

        [string]$SourceFile = "report.docx",

        [ValidateSet('UK','US')]
        [string]$Language = 'UK'
    )

    Add-Type -AssemblyName System.Web

    $errorCount = ($Findings | Where-Object { $_.Severity -eq 'error' }).Count
    $warningCount = ($Findings | Where-Object { $_.Severity -eq 'warning' }).Count
    $infoCount = ($Findings | Where-Object { $_.Severity -eq 'info' }).Count
    $totalCount = $Findings.Count
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

    $categories = @{}
    foreach ($f in $Findings) {
        if (-not $categories.ContainsKey($f.Category)) { $categories[$f.Category] = 0 }
        $categories[$f.Category]++
    }

    $findingsJson = @()
    foreach ($f in $Findings) {
        $prevText = ""
        $nextText = ""
        $pi = $f.ParaIndex
        if ($pi -gt 0) {
            $prev = $Paragraphs | Where-Object { $_.ParaIndex -eq ($pi - 1) }
            if ($prev) { $prevText = $prev.FullText }
        }
        $next = $Paragraphs | Where-Object { $_.ParaIndex -eq ($pi + 1) }
        if ($next) { $nextText = $next.FullText }

        $findingsJson += @{
            id           = $f.Id
            paraId       = $f.ParaId
            paraIndex    = $f.ParaIndex
            runIndex     = $f.RunIndex
            charOffset   = $f.CharOffset
            charLength   = $f.CharLength
            originalText = $f.OriginalText
            suggested    = $f.Suggested
            ruleId       = $f.RuleId
            category     = $f.Category
            severity     = $f.Severity
            description  = $f.Description
            context      = $f.Context
            section      = $f.Section
            prevContext  = $prevText
            nextContext  = $nextText
        }
    }

    $findingsJsonStr = ($findingsJson | ConvertTo-Json -Depth 5 -Compress)
    if ($Findings.Count -eq 1) {
        $findingsJsonStr = "[$findingsJsonStr]"
    }
    if ($Findings.Count -eq 0) {
        $findingsJsonStr = "[]"
    }

    $catCheckboxes = ""
    foreach ($cat in ($categories.Keys | Sort-Object)) {
        $catCheckboxes += "          <label class=`"filter-label`"><input type=`"checkbox`" class=`"cat-filter`" value=`"$cat`" checked> $cat <span class=`"badge badge-cat`">$($categories[$cat])</span></label>`n"
    }

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>QC Report — $([System.Web.HttpUtility]::HtmlEncode($SourceFile))</title>
<style>
:root {
  --bg: #f5f6fa; --card: #fff; --border: #e1e4e8; --text: #24292e; --text-muted: #586069;
  --error: #d73a49; --error-bg: #ffeef0; --warning: #e36209; --warning-bg: #fff8e1;
  --info: #0366d6; --info-bg: #f1f8ff; --success: #28a745; --success-bg: #dcffe4;
  --accent: #3dcd58; --se-green: #3dcd58;
}
* { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Helvetica, Arial, sans-serif; background: var(--bg); color: var(--text); line-height: 1.5; }
.header { background: #24292e; color: #fff; padding: 16px 24px; display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 12px; }
.header h1 { font-size: 18px; font-weight: 600; }
.header .meta { font-size: 13px; color: #959da5; }
.dashboard { display: flex; gap: 12px; padding: 16px 24px; background: #fff; border-bottom: 1px solid var(--border); flex-wrap: wrap; align-items: center; }
.stat { padding: 8px 16px; border-radius: 6px; font-weight: 600; font-size: 14px; }
.stat-error { background: var(--error-bg); color: var(--error); }
.stat-warning { background: var(--warning-bg); color: var(--warning); }
.stat-info { background: var(--info-bg); color: var(--info); }
.stat-total { background: #f0f0f0; color: #333; }
.controls { display: flex; gap: 24px; padding: 12px 24px; background: #fafbfc; border-bottom: 1px solid var(--border); flex-wrap: wrap; align-items: flex-start; }
.filter-group { display: flex; flex-direction: column; gap: 4px; }
.filter-group h3 { font-size: 12px; text-transform: uppercase; color: var(--text-muted); letter-spacing: 0.5px; }
.filter-label { font-size: 13px; cursor: pointer; display: flex; align-items: center; gap: 4px; }
.badge { font-size: 11px; padding: 1px 6px; border-radius: 10px; font-weight: 600; }
.badge-cat { background: #e1e4e8; color: #586069; }
.search-box { padding: 6px 12px; border: 1px solid var(--border); border-radius: 4px; font-size: 13px; width: 220px; }
.bulk-actions { display: flex; gap: 8px; align-items: center; margin-left: auto; }
.btn { padding: 6px 14px; border-radius: 4px; font-size: 13px; cursor: pointer; border: 1px solid var(--border); background: #fff; transition: all 0.15s; }
.btn:hover { background: #f0f0f0; }
.btn-accept { border-color: var(--success); color: var(--success); }
.btn-accept:hover { background: var(--success-bg); }
.btn-reject { border-color: var(--error); color: var(--error); }
.btn-reject:hover { background: var(--error-bg); }
.btn-export { background: var(--se-green); color: #fff; border-color: var(--se-green); font-weight: 600; }
.btn-export:hover { background: #34b74d; }
.findings { padding: 16px 24px; display: flex; flex-direction: column; gap: 12px; }
.finding-card { background: var(--card); border: 1px solid var(--border); border-radius: 8px; overflow: hidden; transition: border-color 0.15s; }
.finding-card.accepted { border-color: var(--success); }
.finding-card.rejected { border-color: #ccc; opacity: 0.6; }
.card-header { display: flex; align-items: center; gap: 8px; padding: 10px 16px; border-bottom: 1px solid var(--border); background: #fafbfc; flex-wrap: wrap; }
.severity-dot { width: 10px; height: 10px; border-radius: 50%; flex-shrink: 0; }
.severity-dot.error { background: var(--error); }
.severity-dot.warning { background: var(--warning); }
.severity-dot.info { background: var(--info); }
.card-category { font-size: 11px; padding: 2px 8px; border-radius: 4px; font-weight: 600; text-transform: uppercase; background: #e1e4e8; color: #586069; }
.card-desc { font-size: 13px; color: var(--text); flex: 1; }
.card-section { font-size: 11px; color: var(--text-muted); margin-left: auto; max-width: 200px; text-align: right; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.card-body { padding: 12px 16px; }
.context-block { font-family: 'Consolas', 'Monaco', monospace; font-size: 12.5px; line-height: 1.7; background: #f8f9fa; border-radius: 4px; padding: 10px 14px; margin-bottom: 10px; white-space: pre-wrap; word-break: break-word; }
.context-prev, .context-next { color: var(--text-muted); }
.context-current { color: var(--text); }
.highlight-error { background: var(--error-bg); color: var(--error); text-decoration: line-through; font-weight: 600; padding: 1px 2px; border-radius: 2px; }
.suggestion-block { display: flex; align-items: flex-start; gap: 8px; margin-bottom: 10px; }
.suggestion-label { font-size: 11px; text-transform: uppercase; font-weight: 600; color: var(--success); padding-top: 2px; white-space: nowrap; }
.suggestion-text { font-family: 'Consolas', 'Monaco', monospace; font-size: 12.5px; background: var(--success-bg); padding: 4px 8px; border-radius: 4px; color: #22863a; }
.no-suggestion { color: var(--text-muted); font-style: italic; font-size: 12px; }
.card-actions { display: flex; gap: 8px; padding: 8px 16px; border-top: 1px solid var(--border); background: #fafbfc; }
.action-btn { padding: 4px 12px; border-radius: 4px; font-size: 12px; cursor: pointer; border: 1px solid var(--border); background: #fff; transition: all 0.15s; }
.action-btn:hover { background: #f0f0f0; }
.action-btn.active-accept { background: var(--success); color: #fff; border-color: var(--success); }
.action-btn.active-reject { background: #6a737d; color: #fff; border-color: #6a737d; }
.export-bar { position: sticky; bottom: 0; background: #24292e; padding: 12px 24px; display: flex; align-items: center; justify-content: space-between; gap: 16px; }
.export-stats { color: #959da5; font-size: 13px; }
.export-stats span { font-weight: 600; color: #fff; }
.empty-state { text-align: center; padding: 60px 24px; color: var(--text-muted); }
.empty-state h2 { color: var(--success); margin-bottom: 8px; }
</style>
</head>
<body>

<div class="header">
  <div>
    <h1>ED Report QC — $([System.Web.HttpUtility]::HtmlEncode($SourceFile))</h1>
    <div class="meta">Scanned: $timestamp | Language: $Language English | Schneider Electric EAA</div>
  </div>
</div>

<div class="dashboard">
  <div class="stat stat-total">Total: $totalCount</div>
  <div class="stat stat-error">Errors: $errorCount</div>
  <div class="stat stat-warning">Warnings: $warningCount</div>
  <div class="stat stat-info">Info: $infoCount</div>
</div>

<div class="controls">
  <div class="filter-group">
    <h3>Categories</h3>
$catCheckboxes
  </div>
  <div class="filter-group">
    <h3>Severity</h3>
    <label class="filter-label"><input type="checkbox" class="sev-filter" value="error" checked> Error</label>
    <label class="filter-label"><input type="checkbox" class="sev-filter" value="warning" checked> Warning</label>
    <label class="filter-label"><input type="checkbox" class="sev-filter" value="info" checked> Info</label>
  </div>
  <div class="filter-group">
    <h3>Search</h3>
    <input type="text" class="search-box" id="searchBox" placeholder="Filter findings...">
  </div>
  <div class="bulk-actions">
    <button class="btn btn-accept" onclick="bulkAction('accept')">Accept All Visible</button>
    <button class="btn btn-reject" onclick="bulkAction('reject')">Reject All Visible</button>
    <button class="btn" onclick="bulkAction('reset')">Reset All</button>
  </div>
</div>

<div class="findings" id="findingsContainer"></div>

<div class="export-bar">
  <div class="export-stats">
    Accepted: <span id="acceptedCount">0</span> |
    Rejected: <span id="rejectedCount">0</span> |
    Pending: <span id="pendingCount">$totalCount</span>
  </div>
  <button class="btn btn-export" onclick="exportCorrections()">Export Accepted Corrections (JSON)</button>
</div>

<script>
const findings = $findingsJsonStr;
const decisions = {};

function escapeHtml(s) {
  if (!s) return '';
  return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

function highlightMatch(text, offset, length) {
  if (offset < 0 || offset >= text.length) return escapeHtml(text);
  const before = text.substring(0, offset);
  const match = text.substring(offset, offset + length);
  const after = text.substring(offset + length);
  return escapeHtml(before) + '<span class="highlight-error">' + escapeHtml(match) + '</span>' + escapeHtml(after);
}

function renderFindings() {
  const container = document.getElementById('findingsContainer');
  const activeCats = Array.from(document.querySelectorAll('.cat-filter:checked')).map(c => c.value);
  const activeSevs = Array.from(document.querySelectorAll('.sev-filter:checked')).map(c => c.value);
  const search = document.getElementById('searchBox').value.toLowerCase();

  let html = '';
  let visibleCount = 0;

  findings.forEach(f => {
    if (!activeCats.includes(f.category)) return;
    if (!activeSevs.includes(f.severity)) return;
    if (search && !(f.originalText.toLowerCase().includes(search) || f.description.toLowerCase().includes(search) || f.context.toLowerCase().includes(search) || (f.suggested && f.suggested.toLowerCase().includes(search)))) return;

    visibleCount++;
    const decision = decisions[f.id] || 'pending';
    const cardClass = decision === 'accept' ? 'accepted' : decision === 'reject' ? 'rejected' : '';
    const acceptActive = decision === 'accept' ? 'active-accept' : '';
    const rejectActive = decision === 'reject' ? 'active-reject' : '';

    const contextHtml = highlightMatch(f.context, f.charOffset, f.charLength);
    const suggestionHtml = f.suggested
      ? '<div class="suggestion-block"><span class="suggestion-label">Suggested:</span><span class="suggestion-text">' + escapeHtml(f.suggested) + '</span></div>'
      : '<div class="suggestion-block"><span class="no-suggestion">Manual review required — no automatic replacement available</span></div>';

    html += '<div class="finding-card ' + cardClass + '" data-id="' + f.id + '">' +
      '<div class="card-header">' +
        '<span class="severity-dot ' + f.severity + '"></span>' +
        '<span class="card-category">' + f.category + '</span>' +
        '<span class="card-desc">' + escapeHtml(f.description) + '</span>' +
        '<span class="card-section">' + escapeHtml(f.section) + '</span>' +
      '</div>' +
      '<div class="card-body">' +
        (f.prevContext ? '<div class="context-block context-prev">' + escapeHtml(f.prevContext) + '</div>' : '') +
        '<div class="context-block context-current">' + contextHtml + '</div>' +
        (f.nextContext ? '<div class="context-block context-next">' + escapeHtml(f.nextContext) + '</div>' : '') +
        suggestionHtml +
      '</div>' +
      '<div class="card-actions">' +
        '<button class="action-btn ' + acceptActive + '" onclick="setDecision(\'' + f.id + '\',\'accept\')">Accept</button>' +
        '<button class="action-btn ' + rejectActive + '" onclick="setDecision(\'' + f.id + '\',\'reject\')">Reject</button>' +
      '</div>' +
    '</div>';
  });

  if (visibleCount === 0 && findings.length > 0) {
    html = '<div class="empty-state"><h2>No findings match filters</h2><p>Try adjusting the category or severity filters.</p></div>';
  } else if (findings.length === 0) {
    html = '<div class="empty-state"><h2>No issues found</h2><p>The document passed all QC checks.</p></div>';
  }

  container.innerHTML = html;
}

function setDecision(id, action) {
  if (decisions[id] === action) {
    delete decisions[id];
  } else {
    decisions[id] = action;
  }
  updateCounts();
  renderFindings();
}

function bulkAction(action) {
  const activeCats = Array.from(document.querySelectorAll('.cat-filter:checked')).map(c => c.value);
  const activeSevs = Array.from(document.querySelectorAll('.sev-filter:checked')).map(c => c.value);
  const search = document.getElementById('searchBox').value.toLowerCase();

  findings.forEach(f => {
    if (!activeCats.includes(f.category) || !activeSevs.includes(f.severity)) return;
    if (search && !(f.originalText.toLowerCase().includes(search) || f.description.toLowerCase().includes(search) || f.context.toLowerCase().includes(search))) return;

    if (action === 'reset') {
      delete decisions[f.id];
    } else {
      decisions[f.id] = action;
    }
  });
  updateCounts();
  renderFindings();
}

function updateCounts() {
  let accepted = 0, rejected = 0;
  Object.values(decisions).forEach(d => { if (d === 'accept') accepted++; else if (d === 'reject') rejected++; });
  document.getElementById('acceptedCount').textContent = accepted;
  document.getElementById('rejectedCount').textContent = rejected;
  document.getElementById('pendingCount').textContent = findings.length - accepted - rejected;
}

function exportCorrections() {
  const accepted = findings.filter(f => decisions[f.id] === 'accept' && f.suggested);
  if (accepted.length === 0) {
    alert('No corrections accepted yet. Accept findings with suggestions to export.');
    return;
  }

  const output = {
    sourceFile: "$([System.Web.HttpUtility]::HtmlEncode($SourceFile))",
    generatedAt: new Date().toISOString(),
    language: "$Language",
    totalFindings: findings.length,
    acceptedCount: accepted.length,
    corrections: accepted.map(f => ({
      id: f.id,
      paraId: f.paraId,
      paraIndex: f.paraIndex,
      runIndex: f.runIndex,
      charOffset: f.charOffset,
      charLength: f.charLength,
      original: f.originalText,
      replacement: f.suggested,
      category: f.category,
      severity: f.severity
    }))
  };

  const blob = new Blob([JSON.stringify(output, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = '$([System.IO.Path]::GetFileNameWithoutExtension($SourceFile))_corrections.json';
  a.click();
  URL.revokeObjectURL(url);
}

document.querySelectorAll('.cat-filter, .sev-filter').forEach(el => el.addEventListener('change', renderFindings));
document.getElementById('searchBox').addEventListener('input', renderFindings);

renderFindings();
</script>
</body>
</html>
"@

    $html | Out-File $OutputPath -Encoding utf8
    return $OutputPath
}
