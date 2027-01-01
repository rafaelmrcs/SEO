$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$src=Get-Content workbook.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function AddGrid'),$src.IndexOf("try{")-$src.IndexOf('function AddGrid'))))
$a=Import-Csv "$HOME\Downloads\nzil.co.nz-Latest links-2026-12-31.csv" -Encoding UTF8
$b=Import-Csv "$HOME\Downloads\nzil.co.nz-More sample links-2026-12-31.csv" -Encoding UTF8
$urls=[System.Collections.Generic.HashSet[string]]::new([string[]]$a.'Linking page')
if(!$urls.SetEquals([string[]]$b.'Linking page')){throw 'Different URL sets'}
$source=foreach($url in $urls){
$x1=@($a|Where-Object { $_.'Linking page' -ceq $url })
$x2=@($b|Where-Object { $_.'Linking page' -ceq $url })
$dates=$x1.'Last crawled' |Sort-Object -Descending
[pscustomobject]@{HostName=([uri]$url).DnsSafeHost -replace '^www\.','';URL=$url;Latest=($dates|Select-Object -First 1);Dates=($dates -join ', ');LatestRows=$x1.Count;SampleRows=$x2.Count}
}
$links=@();$hosts=@()
foreach($v in ($source|Sort-Object Latest -Descending)){
$links+=,@($v.HostName,$v.URL,$v.Latest,$v.Dates,[double]$v.LatestRows,[double]$v.SampleRows,'Unknown')
}
foreach($g in ($source|Group-Object HostName|Sort-Object Count -Descending)){
$hosts+=,@($g.Name,[double]$g.Count,($g.Group.Latest|Sort-Object -Descending|Select-Object -First 1),[double]($g.Group|Where-Object {$_.Latest -like '2026-*'}).Count)
}
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false;$x.AutomationSecurity=3
$w=$x.Workbooks.Open((Resolve-Path ../../NZIL-master-reconciled.xlsx).Path,0,$true)
try{
$w.Worksheets.Item('Analytics exceptions').Activate()
AddGrid 'Linking pages' 'Source host|Linking page|Last crawled|All crawl dates in Latest|Latest rows|Sample rows|NZIL target|Target evidence|Migration ID' @(29,80,17,28,13,13,39,30,16) $links
AddGrid 'Linking hosts' 'Source host without www|Unique source URLs|Most recent crawl|Last crawled in 2026' @(43,24,24,24) $hosts
$s=$w.Worksheets.Item('Read first')
$s.Activate()
$s.Range('B9').Value2='Source inventory collected. Both GSC exports contain 397 rows and the same 395 unique linking pages across 80 hosts.'
$s.Range('C9').Value2='See Linking pages and Linking hosts. Exact URL duplicates retained as row counts. Only www is stripped for host grouping. Neither export identifies NZIL targets. Use External links > Top linked pages to prioritise destinations before redirect sign-off.'
$s.Range('B10').Value2='Latest pasted tracker, Screaming Frog, GHL gallery, Search Console performance, GA4 landing pages, story redirects and both GSC linking-page exports dated 31 Dec 2026.'
$s.UsedRange.Rows.AutoFit()|Out-Null
$s.Rows.Item(1).RowHeight=38
$path=(Resolve-Path ../..).Path+'\NZIL-master-with-backlinks.xlsx'
$w.SaveAs($path,51)
}finally{$w.Close($false);$x.Quit()}
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z=[IO.Compression.ZipFile]::OpenRead($path)
try{foreach($e in $z.Entries|Where-Object FullName -like 'xl/worksheets/sheet*.xml'){$t=([IO.StreamReader]::new($e.Open())).ReadToEnd();[regex]::Match($t,'<dimension ref="[^"]+"').Value}}finally{$z.Dispose()}
