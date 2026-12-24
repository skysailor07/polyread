# Converts documents with an installed Microsoft Office.  Usage: office.ps1 <source> <target>
param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string]$Target)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = [IO.Path]::GetExtension($Source).ToLower()
$t = [IO.Path]::GetExtension($Target).ToLower()
$app = $null; $doc = $null; $quit = $true; $code = 0
# A wrong password makes protected files fail instead of showing a hidden prompt.
$pw = 'polyread-no-password'
try {
  if ('.doc','.docx','.docm','.rtf','.odt','.txt','.pdf' -contains $s) {
    # Report which Word belongs to this conversion, so a hung one can be closed without touching the user's own.
    $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
    $app = New-Object -ComObject Word.Application
    $new = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })
    if ($new.Count -eq 1) { "PID $($new[0].Id)" }
    # Word shows a notice before it converts a PDF and waits for an answer, so it has to be visible.
    $app.Visible = ($s -eq '.pdf')
    $app.DisplayAlerts = 0; $app.AutomationSecurity = 3
    $doc = $app.Documents.Open($Source, $false, $true, $false, $pw)
    if ($t -eq '.pdf') { $doc.ExportAsFixedFormat($Target, 17) }
    else {
      $f = @{ '.docx' = 16; '.doc' = 0; '.rtf' = 6 }[$t]
      if ($null -eq $f) { throw "Unsupported target $t" }
      $doc.SaveAs2($Target, $f)
    }
    $doc.Close(0)
  }
  elseif ('.xls','.xlsx','.xlsm','.xlsb','.ods','.csv' -contains $s) {
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false; $app.DisplayAlerts = $false; $app.AutomationSecurity = 3
    $doc = $app.Workbooks.Open($Source, 0, $true, [Type]::Missing, $pw)
    if ($t -eq '.pdf') { $doc.ExportAsFixedFormat(0, $Target) }
    else {
      $f = @{ '.xlsx' = 51; '.xls' = 56 }[$t]
      if ($null -eq $f) { throw "Unsupported target $t" }
      $doc.SaveAs($Target, $f)
    }
    $doc.Close($false)
  }
  elseif ('.ppt','.pptx','.pptm','.pps','.ppsx','.odp' -contains $s) {
    # PowerPoint is single-instance: never quit one the user already has open.
    $quit = -not (Get-Process POWERPNT -ErrorAction SilentlyContinue)
    $app = New-Object -ComObject PowerPoint.Application
    $app.AutomationSecurity = 3
    $doc = $app.Presentations.Open($Source, -1, 0, 0)
    $f = @{ '.pptx' = 24; '.ppt' = 1; '.pdf' = 32 }[$t]
    if ($null -eq $f) { throw "Unsupported target $t" }
    $doc.SaveAs($Target, $f)
    $doc.Close()
  }
  else { throw "Unsupported source $s" }
} catch {
  [Console]::Error.WriteLine($_.Exception.Message); $code = 1
} finally {
  if ($app -and $quit) { try { $app.Quit() } catch {} }
  if ($doc) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
  if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
}
exit $code
