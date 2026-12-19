param([Parameter(Mandatory=$true)][string]$Job)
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
 [void]$w.Run('Project.EndNoteMacros.ENFormatBibliography')
 if($d.Fields.Count -lt 2){throw 'No native bibliography produced'}
 $d.AttachedTemplate=$prev
 $d.Save()
}finally{
 if($d){$d.Close(0)}
 if($owned -and !$w.Visible -and !$w.Documents.Count){$w.Quit()}
}
