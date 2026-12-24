param($Dir, $What)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$img = "$Dir\pic-$What.png"; $b = New-Object Drawing.Bitmap 240,140; $g=[Drawing.Graphics]::FromImage($b); $g.Clear([Drawing.Color]::SteelBlue); $g.FillEllipse([Drawing.Brushes]::Gold,60,20,110,100); $b.Save($img); $g.Dispose(); $b.Dispose()
if ($What -eq 'w') {
  $a = New-Object -ComObject Word.Application; $a.DisplayAlerts=0
  $d = $a.Documents.Add(); $s=$a.Selection
  $s.Style='標題 1' 2>$null; $s.Style=$d.Styles.Item(-2); $s.TypeText('年度營運報告'); $s.TypeParagraph(); $s.Style=$d.Styles.Item(-1)
  $s.TypeText('本季營收較去年同期成長 12%，主要來自海外市場。This paragraph mixes English words with Chinese so that line wrapping can be checked across both scripts in the editor and the converter.'); $s.TypeParagraph()
  $s.Font.Bold=1; $s.TypeText('粗體重點'); $s.Font.Bold=0; $s.TypeText(' 與一般文字。'); $s.TypeParagraph()
  $s.Range.ListFormat.ApplyBulletDefault(); $s.TypeText('第一項'); $s.TypeParagraph(); $s.TypeText('第二項'); $s.TypeParagraph(); $s.Range.ListFormat.RemoveNumbers()
  $t=$d.Tables.Add($s.Range,3,3); $t.Borders.Enable=1; $i=1; foreach($c in $t.Range.Cells){ $c.Range.Text="格 $i"; $i++ }
  [void]$s.EndKey(6); $s.TypeParagraph(); [void]$s.InlineShapes.AddPicture($img); $s.TypeParagraph(); $s.InsertBreak(7); $s.TypeText('第二頁內容。')
  $d.Sections.Item(1).Headers.Item(1).Range.Text='頁首文字'
  $d.SaveAs2("$Dir\sample.docx",16); $d.ExportAsFixedFormat("$Dir\sample.pdf",17); $d.SaveAs2("$Dir\legacy.doc",0); $d.Close(0); $a.Quit()
}
if ($What -eq 'x') {
  $a = New-Object -ComObject Excel.Application; $a.DisplayAlerts=$false
  $w=$a.Workbooks.Add(); $s=$w.Worksheets.Item(1); $s.Name='銷售'
  $s.Range('A1').Value2='2026 年銷售表'; $s.Range('A1:E1').Merge(); $s.Range('A1').HorizontalAlignment=-4108; $s.Range('A1').Font.Size=16; $s.Range('A1').Font.Bold=$true
  $h='月份','數量','單價','金額','日期'; for($i=0;$i -lt 5;$i++){ $s.Cells.Item(3,$i+1).Value2=$h[$i]; $s.Cells.Item(3,$i+1).Interior.Color=0x468A1D; $s.Cells.Item(3,$i+1).Font.Color=0xFFFFFF }
  for($r=1;$r -le 6;$r++){ $s.Cells.Item(3+$r,1).Value2="$r 月"; $s.Cells.Item(3+$r,2).Value2=[double](10*$r+($r%3)*7); $s.Cells.Item(3+$r,3).Value2=120.5; $s.Cells.Item(3+$r,5).Value2=[double](46023+$r) }
  $s.Range('D4:D9').Formula='=B4*C4'; $s.Range('E4:E9').NumberFormat='yyyy/mm/dd'; $s.Range('C4:D10').NumberFormat='#,##0.00'; $s.Range('A10').Value2='合計'; $s.Range('B10').Formula='=SUM(B4:B9)'; $s.Range('D10').Formula='=SUM(D4:D9)'
  $s.Range('A3:E10').Borders.LineStyle=1; $s.Columns.Item(5).ColumnWidth=14
  [void]$s.Range('B4:B9').FormatConditions.AddDatabar(); $w.Names.Add('總額','=銷售!$D$10') | Out-Null
  $c=$s.ChartObjects().Add(360,40,360,220); $c.Chart.ChartType=51; $c.Chart.SetSourceData($s.Range('A3:B9')); [void]$s.Shapes.AddPicture($img,0,-1,360,280,120,70)
  $s2=$w.Worksheets.Add([Type]::Missing,$s); $s2.Name='摘要 1'; $s2.Range('A1').Value2='總額'; $s2.Range('B1').Formula='=總額'; $s2.Range('A2').Value2='平均數量'; $s2.Range('B2').Formula='=AVERAGE(銷售!B4:B9)'; $s2.Range('B3').Formula='=XLOOKUP("3 月",銷售!A4:A9,銷售!B4:B9)'
  $s.Activate(); $s.Range('A4').Select() | Out-Null; $a.ActiveWindow.FreezePanes=$true
  $w.SaveAs("$Dir\sample.xlsx",51); $w.Close($false); $a.Quit()
}
if ($What -eq 'p') {
  $a = New-Object -ComObject PowerPoint.Application; $d=$a.Presentations.Add(0)
  $s=$d.Slides.Add(1,1); $s.Shapes.Item(1).TextFrame.TextRange.Text='產品發表會'; $s.Shapes.Item(2).TextFrame.TextRange.Text='2026 年第四季'
  $s=$d.Slides.Add(2,2); $s.Shapes.Item(1).TextFrame.TextRange.Text='重點摘要'; $s.Shapes.Item(2).TextFrame.TextRange.Text="營收成長`r海外市場`r新產品線"; $s.Shapes.Item(2).TextFrame.TextRange.Paragraphs(2).IndentLevel=2; $s.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text='講者備忘'
  $s=$d.Slides.Add(3,11); $s.Shapes.Item(1).TextFrame.TextRange.Text='圖形與表格'
  $x=$s.Shapes.AddShape(5,40,140,180,90); $x.TextFrame.TextRange.Text='圓角矩形'; $x=$s.Shapes.AddShape(33,240,140,160,90); $x.Fill.ForeColor.RGB=0x2B6CD4; $x.Rotation=15; $x=$s.Shapes.AddShape(9,420,140,120,90); $x.Fill.TwoColorGradient(1,1)
  $l=$s.Shapes.AddConnector(1,40,260,300,320); $l.Line.EndArrowheadStyle=2; $l.Line.Weight=3; [void]$s.Shapes.AddPicture($img,0,-1,580,140,160,94)
  $t=$s.Shapes.AddTable(3,3,340,270,400,120); for($r=1;$r -le 3;$r++){for($c=1;$c -le 3;$c++){ $t.Table.Cell($r,$c).Shape.TextFrame.TextRange.Text="R$r C$c" }}
  $d.SaveAs("$Dir\sample.pptx",24); $d.Export("$Dir\ref",'PNG',960,540); $d.Close(); if($a.Presentations.Count -eq 0){$a.Quit()}
}
