# Updates the table of contents and exports a PDF with Microsoft Word.  Usage: powershell -File to_pdf.ps1 file.docx
param([string]$f)
$f=(Resolve-Path $f).Path; $w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
try { $d=$w.Documents.Open($f); foreach($t in $d.TablesOfContents){$t.Update()}; $d.Repaginate(); $d.Save(); $d.ExportAsFixedFormat(($f -replace 'docx$','pdf'),17,$false,0,0,1,1,0,$true,$true,1); "pages: " + $d.ComputeStatistics(2); $d.Close(0) } finally { $w.Quit() }
