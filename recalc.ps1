$p=(Resolve-Path "Flipkart_turnaround_model.xlsx").Path
$x=New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
$w=$x.Workbooks.Open($p); $x.CalculateFull(); $w.Save(); $w.Close($false); $x.Quit()
