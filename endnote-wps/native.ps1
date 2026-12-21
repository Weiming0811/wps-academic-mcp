param([Parameter(Mandatory=$true)][string]$Job,[Parameter(Mandatory=$true)][string]$Python)
$ErrorActionPreference='Stop'
$ProgressPreference='SilentlyContinue'
$jobdir=(Resolve-Path -LiteralPath $Job).Path
$tpl=Join-Path $env:ProgramFiles 'Common Files\ResearchSoft\Cwyw\21\EndNote Cwyw.dotm'
if(!(Test-Path -LiteralPath $tpl -PathType Leaf)){throw 'EndNote 21 CWYW template missing'}
$inputData=Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $jobdir 'input.json')|ConvertFrom-Json
$w=$null
$d=$null
$owned=$false
try{
 $w=New-Object -ComObject KWPS.Application
 if($w.Visible -or $w.Documents.Count){throw 'WPS instance is not isolated'}
 $owned=$true
 $d=$w.Documents.Add()
 if(!$w.COMAddIns.Item('EndNote.WordAddin.Connect').Connect){throw 'EndNote CWYW disconnected'}
 $prev=$d.AttachedTemplate.FullName
 $d.Content.Text=$inputData.text
 $layout=$inputData.layout
 try{$v=$d.Variables.Item('EN.Layout');$v.Value=$layout}catch{[void]$d.Variables.Add('EN.Layout',$layout)}
 $dest=Join-Path $jobdir 'format.docx'
 if(Test-Path -LiteralPath $dest){throw 'Unexpected scratch file'}
 $d.SaveAs2($dest,12)
 $d.AttachedTemplate=$tpl
 if($w.Documents.Count -ne 1 -or $w.Visible -or $w.ActiveDocument.FullName -ne $dest -or $d.AttachedTemplate.FullName -ne $tpl){throw 'Document isolation check failed'}
 $handle=$w.Hwnd
 if(!$handle){$handle=$d.ActiveWindow.Hwnd}
 if($handle){[IO.File]::WriteAllText((Join-Path $jobdir 'hwnd.txt'),[string]$handle)}
 [void]$w.Run('Project.EndNoteMacros.ENFormatBibliography')
 if($d.Fields.Count -lt 2){throw 'No native bibliography produced'}
 # Use WPS ranges only inside the native bibliography result. Patching
 # from the end keeps all prior offsets valid, including across runs.
 $fields=@($d.Fields | Where-Object {$_.Code.Text.Trim() -eq 'ADDIN EN.REFLIST'})
 if($fields.Count -ne 1){throw 'Expected a single EndNote reference list'}
 $range=$fields[0].Result
 $start=$range.Start
 [IO.File]::WriteAllText((Join-Path $jobdir 'display.txt'),[string]$range.Text,[Text.UTF8Encoding]::new($false))
 & $Python -I -B -X utf8 (Join-Path $PSScriptRoot 'language.py') $jobdir
 if($LASTEXITCODE -ne 0){throw 'Bibliography language check failed'}
 $edits=Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $jobdir 'edits.json')|ConvertFrom-Json
 foreach($edit in $edits){
  $left=$start+[int]$edit.start
  $right=$left+$edit.old.Length
  if($left -lt $start -or $right -gt $fields[0].Result.End){throw 'Edit outside bibliography result'}
  $part=$d.Range($left,$right)
  if($part.Text -cne $edit.old){throw 'Unexpected bibliography text at target'}
  # WPS can include the enclosing EN.REFLIST when querying a subrange.
  foreach($field in $part.Fields){
   if($field.Code.Start -ne $fields[0].Code.Start){throw 'Nested field in bibliography text'}
  }
  $style=$d.Range($left,($left+1)).Font.Duplicate
  $part.Text=$edit.new
  $d.Range($left,($left+$edit.new.Length)).Font=$style
 }
 $d.AttachedTemplate=$prev
 $d.Save()
}finally{
 if($d){$d.Close(0)}
 if($owned -and !$w.Visible -and !$w.Documents.Count){$w.Quit()}
}
