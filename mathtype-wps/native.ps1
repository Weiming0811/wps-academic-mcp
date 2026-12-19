param([ValidateSet('native','list','insert','right','replace')][string]$Action)
[Console]::InputEncoding=[Text.Encoding]::UTF8
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)

$ErrorActionPreference='Stop'
$pf86=[Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFilesX86); if(-not $pf86){$pf86='C:\Program Files (x86)'}; $mt=Join-Path $pf86 'MathType'
$wll=Join-Path $mt 'MathPage\64\MathPage.wll'
$blank=Join-Path $mt 'Office Support\BlankEqn.doc'
$cs=@"
using System;
using System.Runtime.InteropServices;
public static class MTProbe {
 [DllImport(@"$wll")] public static extern int MTInitAPI(short options,short timeout);
 [DllImport(@"$wll")] public static extern int MTTermAPI();
 [DllImport(@"$wll")] public static extern int MTIsFullFunctionality();
 [DllImport(@"$wll", CharSet=CharSet.Unicode)] public static extern int MTSetEqnFromLangStr(IntPtr p,int kind,[MarshalAs(UnmanagedType.LPWStr)] string tex,int len);
 [DllImport(@"$wll")] public static extern int MTCloseOleObject(int opt,IntPtr p);
}
"@
if($Action -ne "list"){ Add-Type -TypeDefinition $cs }

$p=[Console]::In.ReadToEnd()|ConvertFrom-Json
$w=$null;$doc=$null;$fresh=$false;$initialized=$false
function Get-Eqs($d) {
  for($i=1;$i -le $d.InlineShapes.Count;$i++){
    $s=$d.InlineShapes.Item($i)
    $prog=$null
    if([int]$s.Type -eq 1){try{$prog=$s.OLEFormat.ProgID}catch{}}
    if($prog -eq 'Equation.DSMT4'){
      [pscustomobject]@{ index=$i; start=[int]$s.Range.Start; end=[int]$s.Range.End; progId=$prog }
    }
  }
}
function Find-Marker($range,[string]$marker) {
  $f=$range.Find
  [void]$f.ClearFormatting()
  if($f.Execute($marker,$true,$false,$false,$false,$false,$true,0,$false,'',0) -and $range.Text -ceq $marker){return $range}
}
try {
  $w=New-Object -ComObject KWPS.Application
  if($w.Visible -or $w.Documents.Count){throw 'WPS session is not isolated'}
  $fresh=$true
  $documentPath=if($Action -eq 'list'){[string]$p.input_path}else{[string]$p.output_path}
  for($j=1;$j -le $w.Documents.Count;$j++){
    if([string]$w.Documents.Item($j).FullName -ieq $documentPath){throw 'Target already open in WPS; close that copy and retry.'}
  }
  $doc=$w.Documents.Open($documentPath,$false,($Action -eq 'list'))
  if($Action -eq 'native'){
$w.Run('MathTypeCommands.AutoExec.Main')
$init=[MTProbe]::MTInitAPI(0,30)
if($init -lt 0){throw "MathType init failed: $init"}
$initialized=$true
if([MTProbe]::MTIsFullFunctionality() -ne 1){throw 'MathType unavailable'}
function Resolve-Point($op){
 $rr=Find-Marker ($doc.Content.Duplicate) $op.marker
 if(!$rr -or (Find-Marker ($doc.Range($rr.End,$doc.Content.End)) $op.marker)){throw "Expected unique marker $($op.marker)"}
 if($rr.Fields.Count -or $rr.Bookmarks.Count -or $rr.Tables.Count -or $rr.ContentControls.Count){throw 'Protected or complex marker'}
 if($op.kind -ne 'ref' -and $rr.Paragraphs.Item(1).Range.Text.Trim() -cne $op.marker){throw 'Use one marker per empty paragraph'}
 $n=[int]$rr.Start
 $rr.Text=''
 $w.Selection.SetRange($n,$n)
 return $n
}
function Write-Formula($shape,$latex){

  $f=$shape.OLEFormat
  [void]$f.DoVerb(0)
  $ob=$f.Object
  if($null -eq $ob){throw 'WPS did not expose the MathType object.'}
  $ptr=[Runtime.InteropServices.Marshal]::GetIDispatchForObject($ob)
  try {
    $tex=[string]$latex
    if($tex -notmatch '[\\^_]'){$tex='\displaystyle{'+$tex+'}'}
    $set=[MTProbe]::MTSetEqnFromLangStr($ptr,1,$tex,$tex.Length)
    if($set -ne 0){try{[void][MTProbe]::MTCloseOleObject(0,$ptr)}catch{};throw "MathType rejected TeX: $set"}
    $close=[MTProbe]::MTCloseOleObject(1,$ptr)
    if($close -ne 0){throw "MathType did not save the object: $close"}
  } finally {[void][Runtime.InteropServices.Marshal]::Release($ptr)}

}
foreach($op in $p.operations){
 $name='MTX_'+$op.id
 if($op.kind -eq 'delete'){
  if(!$doc.Bookmarks.Exists($name)){throw 'Unknown equation'}
  foreach($ff in $doc.Fields){if($ff.Code.Text -match ('^\s*REF\s+'+$name+'\b')){throw 'Equation still referenced; retarget references first'}}
  $line=$doc.Bookmarks.Item($name).Range.Paragraphs.Item(1).Range
  if($line.Fields.Count -lt 4 -or $line.Text -replace '[\x00-\x20]',''){throw 'Cannot delete a mixed paragraph'}
  if($line.InlineShapes.Count -ne 1 -or $line.Text -match '[\p{L}\p{N}]' -or $line.Tables.Count){throw 'Not a dedicated formula'}
  [void]$line.Delete()
  continue
 }
 if($op.kind -eq 'retarget'){
  $old='MTX_'+$op.from
  if(!$doc.Bookmarks.Exists($name)){throw 'Unknown reference target'}
  $count=0
  foreach($ff in $doc.Fields){if($ff.Code.Text -match ('^\s*REF\s+'+$old+'\b')){$ff.Code.Text=" REF $name \h ";$count++}}
  if(!$count){throw 'No matching references'}
  continue
 }
 if($op.kind -eq 'insert' -and $op.before_id){
  $anchor='MTX_'+$op.before_id
  if(!$doc.Bookmarks.Exists($anchor)){throw 'Unknown anchor'}
  $pos=[int]$doc.Bookmarks.Item($anchor).Range.Paragraphs.Item(1).Range.Start
  $doc.Range($pos,$pos).Text="`r"
  $w.Selection.SetRange($pos,$pos)
 }else{$pos=Resolve-Point $op}
 if($op.kind -eq 'ref'){
  if(!$doc.Bookmarks.Exists($name)){throw 'Add referenced equation first'}
  [void]$doc.Fields.Add($doc.Range($pos,$pos),-1," REF $name \h ",$false)
 }elseif($op.kind -eq 'chapter'){
  $w.Run('MathTypeCommands.UILib.MTCommand_InsertNextChapter')
  $ch=@($doc.Range($pos,$doc.Content.End).Paragraphs.Item(1).Range.Fields|Where-Object {$_.Code.Text -match '^\s*SEQ MTChap\b'})
  if($ch.Count -ne 1){throw 'Chapter break missing'}
  $ch[0].Code.Text=" SEQ MTChap \r $($op.chapter) \h \* MERGEFORMAT "
 }elseif($op.kind -eq 'insert'){
  if($doc.Bookmarks.Exists($name)){throw 'Duplicate formula id'}
  if(!(@($doc.Range(0,$pos).Fields|Where-Object {$_.Code.Text -match '^\s*SEQ MTChap\s+(?!\\c)'}).Count)){throw 'Add a chapter break before the formula'}
  $oldCount=$doc.InlineShapes.Count
  $w.Run('MathTypeCommands.UILib.MTCommand_InsertRightNumberedDispEqn')
  if($doc.InlineShapes.Count -ne ($oldCount+1)){throw 'Native insertion failed'}
  $shape=$doc.Range($pos,$doc.Content.End).InlineShapes.Item(1)
  if($shape.Range.Start -gt ($pos+4) -or $shape.OLEFormat.ProgID -ne 'Equation.DSMT4'){throw 'Unexpected insertion point'}
  Write-Formula $shape $op.latex
  $line=$shape.Range.Paragraphs.Item(1).Range
  $fields=@($line.Fields)
  $outer=$fields|Where-Object {$_.Code.Text -match '^\s*MACROBUTTON MTPlaceRef\b'}|Select-Object -First 1
  $seq=@($fields|Where-Object {$_.Code.Text -match '^\s*SEQ (MTChap|MTSec|MTEqn)\s+\\c\b'})
  if(!$outer -or $seq.Count -ne 2){throw 'Expected chapter/section and equation fields'}
  $doc.Range(($seq[0].Result.End+1),($seq[1].Code.Start-1)).Text='-'
  $seq[0].Code.Text=' SEQ MTChap \c \* Arabic \* MERGEFORMAT '
  [void]$doc.Bookmarks.Add($name,$doc.Range(($outer.Code.Start-1),($outer.Result.End+1)))
 }
}
$w.Run('MathTypeCommands.UILib.MTCommand_UpdateEqns')
foreach($ff in $doc.Fields){
 if($ff.Code.Text -match '^\s*REF\s+(MTX_\w+)'){
  if(!$doc.Bookmarks.Exists($Matches[1])){throw 'Broken reference'}
  [void]$ff.Update()
 }
}
$doc.Save()
[pscustomobject]@{output_path=$documentPath;action='native';equations=@(Get-Eqs $doc)}|ConvertTo-Json -Depth 5 -Compress
return

  }
  $eqs=@(Get-Eqs $doc)
  if($Action -eq 'list'){
    [pscustomobject]@{equations=$eqs; storage='MathType OLE (inline only)'}|ConvertTo-Json -Depth 5 -Compress
    return
  }
  if($doc.ReadOnly -or $doc.TrackRevisions -or [int]$doc.ProtectionType -ne -1){throw 'Read-only, protected, or Track Changes-enabled document; no edit performed.'}
  if($Action -ne 'replace'){
    $r=Find-Marker ($doc.Content.Duplicate) $p.marker
    if($null -eq $r){throw 'Exact marker not found.'}
    $another=Find-Marker ($doc.Range([int]$r.End,[int]$doc.Content.End)) $p.marker
    if($null -ne $another){throw 'Marker is not unique.'}
    if([int]$r.Fields.Count -gt 0 -or [int]$r.Bookmarks.Count -gt 0 -or [int]$r.InlineShapes.Count -gt 0 -or [int]$r.ContentControls.Count -gt 0 -or [int]$r.Revisions.Count -gt 0){throw 'Marker crosses protected document structure.'}
    $start=[int]$r.Start
  } else {
    $selected=@($eqs|Where-Object {$_.index -eq [int]$p.shape_index -and $_.start -eq [int]$p.expected_start})
    if($selected.Count -ne 1){throw 'Index/offset mismatch; list equations again before replacing.'}
    $shape=$doc.InlineShapes.Item([int]$p.shape_index)
    $start=[int]$shape.Range.Start
    if([int]$shape.Range.Revisions.Count -gt 0){throw 'Target equation is in an unresolved tracked edit.'}
  }
  $right=$false
  $target=if($Action -eq 'replace'){$shape.Range}else{$r}
  $para=$target.Paragraphs.Item(1).Range
  $prefix=[string]$doc.Range([int]$para.Start,$start).Text
  $suffix=[string]$doc.Range([int]$target.End,([int]$para.End-1)).Text
  $numbered=($prefix -match '^[ \t]*$' -and $suffix -match '^[ \t]*[（(]\d+(?:[.-]\d+)*[）)]\s*$')
  if($Action -eq 'right' -or $numbered){
    if($prefix -notmatch '^[ \t]*$' -or $para.Tables.Count -or $para.InlineShapes.Count -gt 1){throw 'A dedicated non-table equation paragraph is required.'}
    if($Action -eq 'right' -and $suffix.Trim() -and $suffix.Trim() -ne $p.number){throw 'Existing label or text conflicts with requested number.'}
    $right=$true
    $pos=[int]$target.End
    if(!$suffix.Trim()){$doc.Range($pos,$pos).Text="`t"+$p.number}
    elseif(!$suffix.StartsWith("`t")){$doc.Range($pos,$pos).Text="`t"}
    if($prefix -ne "`t"){$doc.Range([int]$para.Start,$start).Text="`t"}
    $start=[int]$para.Start+1
  }
  $init=[MTProbe]::MTInitAPI(0,30)
  if($init -lt 0){throw "MathType API init failed: $init"}
  $initialized=$true
  if([MTProbe]::MTIsFullFunctionality() -ne 1){throw 'MathType full functionality is unavailable.'}
  if($Action -eq 'replace'){
    $shape=$doc.InlineShapes.Item([int]$p.shape_index)
    if($shape.Range.Start -ne $start){throw 'Unexpected equation position'}
    [void]$shape.Delete()
  } else {
    $doc.Range($start,($start+$p.marker.Length)).Text=''
  }
    $slot=$doc.Range($start,$start)
    [void]$slot.InsertFile($blank,'MTBlankEqn')
    $found=@(Get-Eqs $doc | Where-Object {$_.start -eq $start})
    if($found.Count -ne 1){throw 'MathType template did not yield one inline object.'}
    $shape=$doc.InlineShapes.Item($found[0].index)
  $f=$shape.OLEFormat
  [void]$f.DoVerb(0)
  $ob=$f.Object
  if($null -eq $ob){throw 'WPS did not expose the MathType object.'}
  $ptr=[Runtime.InteropServices.Marshal]::GetIDispatchForObject($ob)
  try {
    $tex=[string]$p.latex
    $set=[MTProbe]::MTSetEqnFromLangStr($ptr,1,$tex,$tex.Length)
    if($set -ne 0){try{[void][MTProbe]::MTCloseOleObject(0,$ptr)}catch{};throw "MathType rejected TeX: $set"}
    $close=[MTProbe]::MTCloseOleObject(1,$ptr)
    if($close -ne 0){throw "MathType did not save the object: $close"}
  } finally {[void][Runtime.InteropServices.Marshal]::Release($ptr)}
  $after=@(Get-Eqs $doc)
  $expected=$eqs.Count + [int]($Action -ne 'replace')
  if($after.Count -ne $expected -or @($after|Where-Object {$_.start -eq $start}).Count -ne 1){throw 'Unexpected equation count or location; not saving.'}
  if($right){
    $line=$shape.Range.Paragraphs.Item(1)
    $page=$line.Range.Sections.Item(1).PageSetup
    $width=[double]$page.PageWidth-$page.LeftMargin-$page.RightMargin-$page.Gutter
    if($width -lt 100 -or $page.TextColumns.Count -gt 1){throw 'Unsupported page layout'}
    $fmt=$line.Range.ParagraphFormat
    $fmt.Alignment=0
    $fmt.LeftIndent=0;$fmt.RightIndent=0;$fmt.FirstLineIndent=0
    $fmt.LineSpacingRule=0
    $fmt.TabStops.ClearAll()
    [void]$fmt.TabStops.Add(($width/2),1,0)
    [void]$fmt.TabStops.Add($width,2,0)
    if($line.Range.ComputeStatistics(1) -gt 1){throw 'Equation does not fit the line'}
  }
  $doc.Save()
  [pscustomobject]@{output_path=$documentPath; action=$Action; equations=$after; edited_start=$start;right_numbered=$right}|ConvertTo-Json -Depth 5 -Compress
} finally {
  if($doc){try{$doc.Close(0)}catch{}}
  if($initialized){try{[void][MTProbe]::MTTermAPI()}catch{}}
  if($fresh -and $w){try{if($w.Documents.Count -eq 0){$w.Quit()}}catch{}}
}


