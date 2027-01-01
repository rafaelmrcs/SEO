$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$data=Get-Content work.json -Raw -Encoding UTF8 | ConvertFrom-Json
$edits=Get-Content edits.json -Raw -Encoding UTF8 | ConvertFrom-Json
$draft=$data.'Draft copy'
$draft[17][2]='Dropshipping Suppliers for Australian Stores | Dropship Australia'
$draft[17][3]='Compare dropshipping suppliers for Australian stores'
$draft[17][5]=$edits[17][2]
$draft[18][2]='Dog Food Subscriptions in Australia – Is It Worth It?'
$draft[18][4]='Compare dog food subscriptions in Australia by cost per meal, delivery schedule and portion size. See when a one-off box could suit your dog better.'
$draft[18][5]=$edits[18][2]
$draft[14][5]='Add a decision-focused section before the call link. Confirm the appointment page offers the stated duration.'
$x=New-Object -ComObject Excel.Application
$x.Visible=$false
$x.DisplayAlerts=$false
$w=$x.Workbooks.Open((Resolve-Path ../January-2027-SEO-reviewed.xlsx).Path,0,$true)
try{
$s=$w.Worksheets.Item('Draft copy')
foreach($i in 14,17,18){
 $r=$i+2
 foreach($j in 2..5){$s.Cells.Item($r,($j+1)).Value2=[string]$draft[$i][$j]}
 $s.Range("G$r").Formula="=LEN(C$r)"
 $s.Range("H$r").Formula="=LEN(E$r)"
}
$s.UsedRange.Rows.AutoFit()|Out-Null
$w.Worksheets.Item('Report review').Activate()
$m=$w.Worksheets.Add()
$m.Name='CMS edits'
$widths=42,30,68,49,16,31
$headers='Page','Placement','HTML fragment · review before use','Checks before release','Status','Evidence'
for($j=1;$j -le 6;$j++){$m.Columns.Item($j).ColumnWidth=$widths[$j-1];$m.Cells.Item(1,$j).Value2=$headers[$j-1]}
$r=1
foreach($i in 17,16,15,10,12,11,1,0,2,3,4,18,5,6,7,8,9,13,14){
 $r++
 $m.Cells.Item($r,1).Value2=[string]$draft[$i][0]
 $m.Cells.Item($r,2).Value2=[string]$edits[$i][0]
 $m.Cells.Item($r,3).Value2=[string]$edits[$i][1]
 $check=if($edits[$i].Count -gt 2){$edits[$i][2]}else{$draft[$i][5]}
 $m.Cells.Item($r,4).Value2=[string]$check
 $m.Cells.Item($r,5).Value2='Draft'
}
$t=$m.ListObjects.Add(1,$m.Range('A1:F20'),$null,1)
$t.TableStyle='TableStyleMedium2'
$m.UsedRange.WrapText=$true
$m.UsedRange.VerticalAlignment=-4160
$m.UsedRange.Rows.AutoFit()|Out-Null
$x.ActiveWindow.SplitRow=1
$x.ActiveWindow.SplitColumn=1
$x.ActiveWindow.FreezePanes=$true
$x.ActiveWindow.Zoom=80
$w.SaveAs((Join-Path (Split-Path $PSScriptRoot) 'January-2027-SEO-implementation.xlsx'),51)
$m.Range('C2').Text
$s.Range('C19').Text
}finally{$w.Close($false);$x.Quit()}
$data | ConvertTo-Json -Depth 6 -Compress | Set-Content final.json -Encoding UTF8
