$ErrorActionPreference='Stop'
$x=New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false; $x.AutomationSecurity=3
try {
  $wb=$x.Workbooks.Open($env:F,0,$true)
  foreach ($i in 1,2) {
    $ws=$wb.Worksheets.Item($i); $ps=$ws.PageSetup
    $ps.PrintArea=($env:A -split ',')[$i-1]
    $ps.Orientation=2; $ps.Zoom=$false; $ps.FitToPagesWide=1; $ps.FitToPagesTall=1; $ps.PaperSize=9
    $ps.LeftMargin=20; $ps.RightMargin=20; $ps.TopMargin=25; $ps.BottomMargin=25
    $ws.ExportAsFixedFormat(0,"$($env:O)_$i.pdf")
    "$i $($ps.PrintArea) $($ps.Pages.Count)"
  }
} finally { if ($wb) { $wb.Close($false) }; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
