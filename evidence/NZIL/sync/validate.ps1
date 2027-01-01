$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Read-Part($path){$e=$z.GetEntry($path);if(!$e){return};$r=[IO.StreamReader]::new($e.Open());$x=[xml]$r.ReadToEnd();$r.Close();$x}
function Cell-Text($c){if($c.t -eq 's'){$ss[[int]$c.v].InnerText}elseif($c.t -eq 'b'){if($c.v -eq '1'){'TRUE'}else{'FALSE'}}else{$c.InnerText}}
$rows=Import-Csv NZIL-migration-tracker.csv -Encoding UTF8
$old=Get-Content "$PSScriptRoot/original.tsv" -Encoding UTF8|ForEach-Object {$_.TrimEnd()}|ConvertFrom-Csv -Delimiter "`t"
$cols=$rows[0].PSObject.Properties.Name
foreach($i in 0..88){foreach($col in $cols[14..25]){if($rows[$i].$col -ne $old[$i].$col){throw "$i $col"}}}
foreach($f in Get-Item NZIL*.xlsx,../NZIL/GHL/Previews/*tracker.xlsx){
$z=[IO.Compression.ZipFile]::OpenRead($f.FullName)
$ss=(Read-Part 'xl/sharedStrings.xml').sst.si
$i=0;$errors=0
$tabs=(Read-Part 'xl/workbook.xml').workbook.sheets.sheet
if($tabs[0].name -ne 'Current status'){throw $f.Name}
foreach($sh in $tabs){$i++
if($sh.name -notin 'Migration tracker','Current status','Verified 1 Jan','Start here','Read first','Consolidated SEO','All 87 pages'){continue}
$x=(Read-Part "xl/worksheets/sheet$i.xml").worksheet
if($sh.name -eq 'Migration tracker'){
foreach($rr in $x.sheetData.row|Select-Object -Skip 1 -First 89){$n=[int]$rr.r-2;foreach($c in $rr.c){$letter=$c.r -replace '[0-9]','';if($letter.Length -gt 1 -and $letter -ne 'AA'){continue};$j=if($letter -eq 'AA'){26}else{[int][char]$letter-65};$v=Cell-Text $c;if($v -ne $rows[$n].($cols[$j])){if($errors -lt 2){"$n $letter $v"};$errors++}}}
}
if($sh.name -in 'Verified 1 Jan','Read first','Start here' -and $f.Name -notmatch 'reconciled|with-backlinks|87-page'){$sh.name;foreach($rr in $x.sheetData.row){$line=($rr.c|ForEach-Object {Cell-Text $_}) -join '|';$line.Substring(0,[Math]::Min(57,$line.Length))}}
}
$z.Dispose();$f.Name+" mismatches $errors"
}
