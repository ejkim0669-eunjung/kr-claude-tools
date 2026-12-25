$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false; $x.AutomationSecurity=3
try {
  $wb=$x.Workbooks.Open($env:F,0,$true)
  $i=0
  foreach ($ws in $wb.Worksheets) {
    $i++; $ps=$ws.PageSetup
    if ($i -eq 1) { $ps.PrintArea='$A$1:$AV$33' }   # 옆·아래 빈 칸 뺌
    if ($i -eq 2) { $ps.PrintArea='$A$1:$I$20' }
    $ps.Zoom=$false; $ps.FitToPagesWide=1; $ps.FitToPagesTall=1; $ps.PaperSize=9
    $ps.LeftMargin=20; $ps.RightMargin=20; $ps.TopMargin=25; $ps.BottomMargin=25
    "$i $($ps.PrintArea) $($ps.Pages.Count)"
  }
  $wb.ExportAsFixedFormat(0,$env:O)
} finally { if ($wb) { $wb.Close($false) }; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
