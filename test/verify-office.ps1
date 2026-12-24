# 用 Office 開啟測試輸出的檔案，確認能開啟且內容正確；只關閉自己啟動的執行個體
param([string]$Dir, [string]$What)
$ErrorActionPreference = 'Stop'; $Dir = (Resolve-Path $Dir).Path
if ($What -eq 'w') {
  $a = New-Object -ComObject Word.Application; $a.DisplayAlerts = 0
  try { foreach ($f in 'edited.docx','new.docx','fallback.docx','fb-x.docx','fb-p.docx') { $p = Join-Path $Dir $f; if (Test-Path $p) { $d = $a.Documents.Open($p, $false, $true, $false); "$f pages=$($d.ComputeStatistics(2)) tables=$($d.Tables.Count) pics=$($d.InlineShapes.Count + $d.Shapes.Count) text=" + ($d.Content.Text -replace '[\r\a\n\f]', '|').Substring(0, [Math]::Min(230, $d.Content.Text.Length)); $d.Close(0) } } } finally { $a.Quit() }
} elseif ($What -eq 'x') {
  $a = New-Object -ComObject Excel.Application; $a.DisplayAlerts = $false
  try { foreach ($f in 'edited.xlsx','new.xlsx') { $b = $a.Workbooks.Open((Join-Path $Dir $f), 0, $true); foreach ($s in $b.Worksheets) { "$f [$($s.Name)] charts=$($s.ChartObjects().Count) shapes=$($s.Shapes.Count) used=$($s.UsedRange.Address())"; foreach ($c in $s.UsedRange.Cells) { if ($c.HasFormula) { $app = $c.Text; $c.Calculate(); "  $($c.Address($false,$false)) $($c.Formula) saved=$app recalc=$($c.Text)" } } }; $b.Close($false) } } finally { $a.Quit() }
} else {
  $a = New-Object -ComObject PowerPoint.Application; $n = $a.Presentations.Count
  try { foreach ($f in 'edited.pptx','new.pptx') { $d = $a.Presentations.Open((Join-Path $Dir $f), -1, 0, 0); foreach ($s in $d.Slides) { "$f #$($s.SlideIndex) " + (($s.Shapes | ForEach-Object { "$($_.Name)=" + $(if ($_.HasTextFrame) { $_.TextFrame.TextRange.Text -replace "`r", '/' }) }) -join '; '); $s.Export((Join-Path $Dir "off-$($f.Split('.')[0])-$($s.SlideIndex).png"), 'PNG', 960, 540) }; $d.Close() } } finally { if ($n -eq 0) { $a.Quit() } }
}
