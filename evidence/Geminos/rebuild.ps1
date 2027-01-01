$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$old=Import-Csv ../audit.csv -Encoding UTF8
$new=Import-Csv recheck/crawl.csv -Encoding UTF8
$matches=@{0=95;1=88;5=89;12=94;13=90}
$perf=@{0=@(72,1,20.67);13=@(54,0,46);12=@(7,0,21);15=@(2,0,22.5)}
$work=@();$delta=@();$tracking=@();$tech=@()
$guide=@{};$instructions=@()
foreach($row in Get-Content steps.txt -Encoding UTF8){$k=$row.Split('|');$guide[$k[0]]=$k[1..($k.Count-1)]}
$items=foreach($line in Get-Content actions.txt -Encoding UTF8){
$f=$line.Split('|');$id=[int]$f[0];$s=$new[$id];$o=$null;$ot='';$metric=$perf[$id]
if($matches.ContainsKey($id)){
$o=$old[$matches[$id]];$ot=($o.title -split ' / ')[0]
$delta+=,@($s.URL,$ot,$s.Title,$o.h1,$s.H1,$o.description,$s.Description)
}
$work+=,@($f[1],$f[2],$s.URL,$f[3],$f[4],$f[5],$f[6],$f[7],$f[8],$f[9],'Open')
$a=$guide[[string]$id]
if(!$a){throw $id}
$instructions+=,@($f[1],$f[2],$a[0],$a[1],$f[4],$a[2],$a[3],$(if($a.Count -gt 5){$a[4]}),$(if($a.Count -gt 6){$a[5]}),$f[7],$f[9],$s.URL)
$mr=@($s.URL)
if($metric){$mr+=@([double]$metric[0],[double]$metric[1],[double]$metric[2])}
$tracking+=,$mr
$tech+=,@($s.URL,$s.Status,$s.Title,$s.H1,$s.Description,$s.Canonical,$s.Robots,$s.Author,$s.Byline,$s.Sources,$s.Internal,$s.Schema)
[pscustomobject]@{id=$id;level=$f[1];page=$f[2];url=$s.URL;issue=$f[3];find=$f[4];evidence=$f[5];fix=$f[6];copy=$f[7];owner=$f[8];test=$f[9];title=$s.Title;head=$s.H1;desc=$s.Description;oldTitle=$ot;oldHead=$o.h1;oldDesc=$o.description;author=$s.Author;sources=$s.Sources;metric=$metric;status=$s.Status}
}
$basis=@()
foreach($l in (Get-Content baseline.txt -Encoding UTF8)){$basis+=,@($l.Split('|'))}
$rows=@()
foreach($l in (Get-Content refs.txt -Encoding UTF8)){$rows+=,@($l.Split('|'))}
$items|Export-Csv page-actions.csv -NoTypeInformation -Encoding UTF8
$j=ConvertTo-Json -InputObject $items -Depth 5 -Compress
$how=(Get-Content how.js -Raw -Encoding UTF8).Replace('__GUIDE__',(ConvertTo-Json -InputObject $guide -Compress -Depth 6))
((Get-Content design.html -Raw -Encoding UTF8).Replace('__HOW__',$how).Replace('__ITEMS__',$j.Replace('<','\u003c')).Replace('__REFS__',(ConvertTo-Json -InputObject $rows -Compress)))|Set-Content ../../Geminos-YMYL-review.html -Encoding UTF8
$src=Get-Content ../NZIL/workbook.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function AddGrid'),$src.IndexOf("try{")-$src.IndexOf('function AddGrid'))))
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false
$w=$x.Workbooks.Add(-4167)
try{
AddGrid 'References' 'Source|Use|URL' @(38,68,86) $rows
AddGrid 'Technical' 'URL|HTTP|Title|H1|Description|Canonical|Robots meta|Schema author|Name in article|External main links|Internal main links|Schema types' @(49,12,40,37,55,49,14,23,14,46,62,32) $tech
AddGrid 'December changes' 'Page|31 Dec title|1 Jan title|31 Dec H1|1 Jan H1|31 Dec description|1 Jan description' @(47,38,38,38,38,50,50) $delta
AddGrid 'Measure' 'Page|PDF impressions|PDF clicks|PDF position|Live date|Review after|Pre impressions|Pre clicks|Pre CTR|Pre position|Post impressions|Post clicks|Post CTR|Post position|Clicks gained|Position gain|GSC inspection|Evidence link' @(48,13,12,12,15,15,14,12,13,13,14,12,13,13,13,13,32,40) $tracking
$s=$w.ActiveSheet
$s.Range('E2:F18').NumberFormat='dd mmm yyyy'
$s.Range('F2:F18').FormulaR1C1='=IF(ISNUMBER(RC[-1]),RC[-1]+28,"")'
foreach($l in 'I','M'){$rng=$s.Range($l+'2:'+$l+'18');$rng.NumberFormat='0.00%';$rng.FormulaR1C1='=IF(COUNT(RC[-2]:RC[-1])=2,IFERROR(RC[-1]/RC[-2],""),"")'}
$s.Range('O2:O18').FormulaR1C1='=IF(COUNT(RC[-7],RC[-3])=2,RC[-3]-RC[-7],"")'
$s.Range('P2:P18').FormulaR1C1='=IF(COUNT(RC[-6],RC[-2])=2,RC[-6]-RC[-2],"")'
AddGrid 'Shopify actions' 'Priority|Page|URL|Finding|Search for|Live evidence|Change|Draft wording for review|Owner|Acceptance test|Status|Evidence' @(12,24,42,32,35,51,66,57,22,55,14,32) $work
AddGrid 'Step by step' 'Priority|Page|Shopify location|Section or block|Find|Step 1|Step 2|Step 3|Step 4|Draft for review|Verify|URL' @(12,23,44,38,30,48,48,48,47,49,50,49) $instructions
AddGrid 'Read first' 'Geminos • 1 Jan 2027|Evidence|Decision' @(28,58,75) $basis
$w.Worksheets.Item(8).Delete()
$w.SaveAs((Resolve-Path ../..).Path+'\Geminos-December-follow-up.xlsx',51)
}finally{$w.Close($false);$x.Quit()}

