param([string]$Target,[string]$Source)
$ErrorActionPreference='Stop'
if(Test-Path -LiteralPath $Target){ throw 'Test output already exists' }
$w=New-Object -ComObject KWPS.Application
if($w.Visible -or $w.Documents.Count){throw 'WPS session is not isolated'}
try {
  if (!$Source) {
    $d=$w.Documents.Add()
    $d.Content.Text=@(
      'Regression test','[[MT:c2]]','[[MT:first]]',
      'Inline [[MT:k]], [[MT:di]], [[MT:gj]] and [[MT:nw]].',
      'See [[MT:ref1]] and [[MT:ref2]].','[[MT:c3]]','[[MT:second]]',
      '[[MT:fixed]]','[[MT:dup]] [[MT:dup]]','END'
    ) -join ([char]13)
    $d.SaveAs2($Target,12)
  } else {
    # Simulate a document created manually, including hidden chapter
    # fields duplicated in the contents when heading styles are used.
    Copy-Item -LiteralPath $Source -Destination $Target
    $d=$w.Documents.Open($Target)
    $d.Bookmarks.Item('MTX_a').Delete()
    $d.Fields | Where-Object {$_.Code.Text -match '^\s*REF\s+MTX_a'} | ForEach-Object {$_.Delete()}
    $seq=@($d.Fields|Where-Object {$_.Code.Text -match '^\s*SEQ MTChap\s+\\r'})
    for($i=$seq.Count-1;$i -ge 0;$i--){
      $seq[$i].Code.Text=' SEQ MTChap \h \* MERGEFORMAT '
      $para=$seq[$i].Code.Paragraphs.Item(1).Range
      $para.Style=-2
      $d.Range($para.Start,$para.Start).Text="Section $($i+1)"
    }
    $toc=$d.TablesOfContents.Add($d.Range(0,0),$true,1,1)
    $toc.Update()
    if (!($toc.Range.Fields | Where-Object {$_.Code.Text -match '^\s*SEQ MTChap'})) {
      throw 'Fixture does not reproduce duplicate MTChap fields'
    }
    $d.Save()
  }
} finally {
  if($d){$d.Close(0)}
  if(!$w.Documents.Count){$w.Quit()}
}
