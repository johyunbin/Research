param([string]$src, [string]$dst)
# Paper32 submission copy: delete empty paragraphs that land at the very top of a page
# (the blank line the builder puts before a heading, when the heading starts a new page).
# The user did this by hand in the first submission copy (2026-09-20). ASCII only: Windows PowerShell 5.1 reads
# script files without BOM as ANSI.
if ($src -ne $dst) { Copy-Item -LiteralPath $src -Destination $dst -Force }
$w = New-Object -ComObject Word.Application; $w.Visible = $false
try {
  $d = $w.Documents.Open($dst, $false, $false)
  $removed = 0
  for ($round = 0; $round -lt 12; $round++) {
    $d.Repaginate()
    $hit = $null
    $n = $d.Paragraphs.Count
    for ($i = 2; $i -le $n; $i++) {
      $p = $d.Paragraphs.Item($i)
      if ($p.Range.Text -ne "`r") { continue }
      if ($p.Range.Information(12)) { continue }
      $prev = $d.Paragraphs.Item($i - 1)
      $pgPrev = $d.Range($prev.Range.End - 1, $prev.Range.End - 1).Information(3)
      $pg = $p.Range.Information(3)
      if ($pg -ne $pgPrev -and $prev.Range.Text -notmatch "`f") {
        $next = if ($i -lt $n) { $d.Paragraphs.Item($i + 1).Range.Text.Trim() } else { "" }
        $hit = $p
        "  removed blank paragraph at top of page $pg (next: " + $next.Substring(0, [math]::Min(45, $next.Length)) + ")"
        break
      }
    }
    if ($hit -ne $null) { $hit.Range.Delete() | Out-Null; $removed++; continue }
    # A heading stranded in the last lines of a page (y > 670 pt on A4 with 72 pt margins = fewer than three body lines below it): start it on a new page,
    # as the user did for section 3.3 in the first submission copy.
    $moved = $false
    for ($i = 2; $i -le $n; $i++) {
      $p = $d.Paragraphs.Item($i)
      if ($p.OutlineLevel -ge 1 -and $p.OutlineLevel -le 3 -and $p.Range.Text.Trim().Length -gt 0 -and -not $p.Format.PageBreakBefore) {
        $y = $p.Range.Information(6)
        if ($y -gt 670) {
          # If a parent heading sits directly above (e.g. "2. Methods" above "2.1 ..."), move the parent so it is not left alone at the page foot.
          $j = $i - 1
          while ($j -ge 2 -and $d.Paragraphs.Item($j).Range.Text.Trim().Length -eq 0) { $j-- }
          $q = $d.Paragraphs.Item($j)
          if ($q.OutlineLevel -ge 1 -and $q.OutlineLevel -le 3 -and $q.Range.Information(3) -eq $p.Range.Information(3) -and -not $q.Format.PageBreakBefore) { $p = $q }
          $t = $p.Range.Text.Trim()
          "  heading moved to a new page (was y=$y): " + $t.Substring(0, [math]::Min(50, $t.Length))
          $p.Format.PageBreakBefore = $true; $moved = $true; break
        }
      }
    }
    if (-not $moved) { break }
  }
  "removed $removed blank paragraph(s); total pages " + $d.ComputeStatistics(2)
  $d.Save(); $d.Close($false)
} finally { $w.Quit() }
