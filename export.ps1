$d=(Get-Location).Path; $a=New-Object -ComObject PowerPoint.Application
$p=$a.Presentations.Open("$d\ICC27_Flipkart_Solution.pptx",-1,0,0); $p.SaveAs("$d\ICC27_Flipkart_Solution.pdf",32); $p.Close(); if($a.Presentations.Count -eq 0){$a.Quit()}
