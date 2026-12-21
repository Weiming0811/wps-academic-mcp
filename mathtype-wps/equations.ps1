# WPS can reflow field codes ahead of the selection. Compare object
# ordinals, not stale character offsets, across plugin calls.
function Get-InsertOrdinal([int]$pos) {
  if ($pos -eq 0) { return 1 }
  return 1 + $doc.Range(0,$pos).InlineShapes.Count
}

function Get-NewEquation([int]$index,[int]$previousCount) {
  if ($doc.InlineShapes.Count -ne ($previousCount+1)) { throw 'Expected exactly one new embedded object' }
  $s=$doc.InlineShapes.Item($index)
  if ($s.Type -ne 1 -or $s.OLEFormat.ProgID -ne 'Equation.DSMT4') { throw 'Wrong inserted object type' }
  return $s
}

function Write-Formula($shape,[string]$tex,[switch]$Display) {
  # The MathType language detector rejects short bare TeX such as k,
  # d_i, G_j or N_w with -9999. Supply an explicit, neutral style.
  $tex=$tex.Trim()
  if ($tex -cmatch '^([A-Za-z])((?:[_^](?:[a-zA-Z0-9]|\{[^{}]+\}))*)$') {
    $tex='\mathit{'+$Matches[1]+'}'+$Matches[2]
  } elseif ($tex -notmatch '\\[A-Za-z]+') {
    if ($Display) { $tex='\displaystyle{'+$tex+'}' }
    else { $tex='\textstyle{'+$tex+'}' }
  }
  $fmt=$shape.OLEFormat
  [void]$fmt.DoVerb(0)
  Start-Sleep -Milliseconds 450
  $ob=$fmt.Object
  if ($null -eq $ob) { throw 'WPS did not expose the MathType object.' }
  $ptr=[Runtime.InteropServices.Marshal]::GetIDispatchForObject($ob)
  $closed=$false
  try {
    for ($attempt=0;$attempt -lt 3;$attempt++) {
      $status=[MTProbe]::MTSetEqnFromLangStr($ptr,1,$tex,$tex.Length)
      if ($status -ne -9999) { break }
      Start-Sleep -Milliseconds 400
    }
    if ($status -ne 0) { throw "MathType rejected the expression ($status). Check the TeX and plugin readiness." }
    $close=[MTProbe]::MTCloseOleObject(1,$ptr)
    $closed=$true
    if ($close -ne 0) { throw "MathType could not commit the equation ($close)" }
  } finally {
    if (!$closed) { try { [void][MTProbe]::MTCloseOleObject(0,$ptr) } catch {} }
    [void][Runtime.InteropServices.Marshal]::Release($ptr)
  }
}

function Add-Inline([int]$pos,[string]$tex) {
  $index=Get-InsertOrdinal $pos
  $total=$doc.InlineShapes.Count
  $slot=$doc.Range($pos,$pos)
  [void]$slot.InsertFile($blank,'MTBlankEqn')
  $s=Get-NewEquation $index $total
  Write-Formula $s $tex
  return $s
}

function Start-Commands {
  # WPS may return E_FAIL while the global template is still loading.
  # Only initialization can be retried, never the insertion itself.
  for ($i=0;$i -lt 3;$i++) {
    try { [void]$w.Run('MathTypeCommands.AutoExec.Main'); return }
    catch {
      if ($i -eq 2) { throw "MathType Commands initialization failed. Check the loaded WPS template. $($_.Exception.Message)" }
      Start-Sleep -Milliseconds 750
    }
  }
}

# A WPS-generated contents page can copy hidden MTChap fields from
# headings. Count only actual chapters. Anchor the first body chapter
# after such a copy and leave all following auto-increments dynamic.
function Get-BodyChapters {
  $contents=@(foreach ($toc in $doc.TablesOfContents) { $toc.Range })
  $n=0
  $doubled=$false
  $earliest=$null
  foreach ($f in $doc.Fields) {
    $code=$f.Code.Text
    if ($code -notmatch '^\s*SEQ\s+MTChap\b' -or $code -match '\\c\b') { continue }
    $pos=$f.Code.Start
    $copy=$false
    foreach ($range in $contents) {
      if ($range.Start -le $pos -and $pos -lt $range.End) { $copy=$true; break }
    }
    if ($copy) { $doubled=$true; continue }
    if (!$earliest) { $earliest=$f }
    if ($code -match '\\r\s+(\d+)\b') { $n=[int]$Matches[1] }
    else {
      $n++
      if ($doubled -and $code -match '\\h\b') {
        $f.Code.Text=" SEQ MTChap \r $n \h \* MERGEFORMAT "
      }
    }
    $doubled=$false
  }
  return $earliest
}

function Bind-Existing($op) {
  $name='MTX_'+$op.id
  if ($doc.Bookmarks.Exists($name)) { throw 'Duplicate formula id' }
  $s=$doc.InlineShapes.Item([int]$op.shape_index)
  if ($s.Range.Start -ne $op.expected_start -or $s.Type -ne 1 -or $s.OLEFormat.ProgID -ne 'Equation.DSMT4') {
    throw 'Index/offset mismatch; list equations again before binding.'
  }
  $r=$s.Range.Paragraphs.Item(1).Range
  if ($r.Tables.Count -or $r.InlineShapes.Count -ne 1 -or $r.Revisions.Count -or ($r.Text -replace '[\x00-\x20]','')) {
    throw 'Only dedicated equations can be bound.'
  }
  $num=@($r.Fields | Where-Object {$_.Code.Text -match '^\s*MACROBUTTON MTPlaceRef\b'})
  if ($num.Count -ne 1 -or !($r.Fields | Where-Object {$_.Code.Text -match '^\s*SEQ MTEqn\s+\\c\b'})) {
    throw 'Missing native MathType number.'
  }
  if ($r.Bookmarks.Count) { throw 'Equation already contains bookmarks.' }
  [void]$doc.Bookmarks.Add($name,$doc.Range(($num[0].Code.Start-1),($num[0].Result.End+1)))
}
