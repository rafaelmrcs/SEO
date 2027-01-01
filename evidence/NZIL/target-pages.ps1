$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$src=Get-Content workbook.ps1 -Raw -Encoding UTF8
. ([scriptblock]::Create($src.Substring($src.IndexOf('function AddGrid'),$src.IndexOf("try{")-$src.IndexOf('function AddGrid'))))
$targets=Import-Csv "$HOME\Downloads\nzil.co.nz-Top target pages-2027-01-01.csv" -Encoding UTF8
$codes=Get-Content targets-http.txt
$x=New-Object -ComObject Excel.Application
$x.Visible=$false;$x.DisplayAlerts=$false;$x.ScreenUpdating=$false;$x.AutomationSecurity=3
$w=$x.Workbooks.Open((Resolve-Path ../../NZIL-master-with-backlinks.xlsx).Path,0,$true)
try{
$s=$w.Worksheets.Item('Consolidated SEO')
$a=$s.UsedRange.Value2
$red=$w.Worksheets.Item('Redirect review').UsedRange.Value2
$rows=@();$lookup=@{}
foreach($v in $targets){
$url=$v.'Target page'
$i=@(2..90|Where-Object {$a[$_,5] -ceq $url})
if($i.Count -ne 1 -or "200 $url" -cnotin $codes){throw $url}
$k=$i[0]
if($a[$k,6] -cne $url -or (2..19|Where-Object {$red[$_,2] -ceq $url})){throw "Review redirect $url"}
$action=switch($a[$k,1]){
'VIS-011'{'Resolve shared preview with VIS-012. Confirm the Business Investor content and self-canonical.'}
'STA-001'{'Check www and non-www routing, homepage content, main service links and consultation CTA.'}
'STA-004'{'Verify all six old menu fragments and new category links.'}
'STA-006'{'Preserve /resources and access to guides, podcasts, stories and webinars.'}
'STA-002'{'Test calendar and booking attribution.'}
'STA-003'{'Test contact form delivery and phone links.'}
default{'Keep path and subject. Verify relevant written content, links and self-canonical.'}}
$lookup[$k]=$v
$rows+=,@($a[$k,1],$a[$k,2],[double]$v.'Incoming links',[double]$v.'Linking sites',$url,'200','Keep URL',$action,'Pending')
}
$s.Activate()
AddGrid 'Backlink targets' 'ID|Page|Incoming links|Linking sites|Current and proposed URL|HTTP 1 Jan|Plan|Launch test|Post-launch HTTP|Evidence' @(14,32,13,13,51,12,15,53,16,26) $rows
$s.ListObjects.Item(1).Resize($s.Range('A1:AA90'))
$s.Range('Z1').Value2='Incoming links'
$s.Range('AA1').Value2='Linking sites'
$s.Range('Z1:AA90').ColumnWidth=16
foreach($k in $lookup.Keys){$s.Cells.Item($k,26).Value2=[double]$lookup[$k].'Incoming links';$s.Cells.Item($k,27).Value2=[double]$lookup[$k].'Linking sites'}
$s=$w.Worksheets.Item('Read first')
$s.Activate()
$s.Range('A2').Value2='1 January 2027'
$s.Range('B9').Value2='Collected. GSC reports 447 incoming links to 19 NZIL URLs. All 19 returned 200 on 1 January. All keep their paths in the proposed map. None overlaps the 18 planned redirects.'
$s.Range('C9').Value2='Retest Backlink targets at launch. Blanks in the final two Consolidated SEO columns mean absent from this export. The two source samples contain 395 distinct URLs across 80 hosts. These reports do not pair sources with targets. Linking sites may repeat across rows.'
$s.Range('B10').Value2='Pasted tracker, Screaming Frog, GHL gallery, GSC performance, GA4, story redirects, both 31 Dec 2026 linking-page exports and 1 Jan 2027 Top target pages.'
$s.UsedRange.Rows.AutoFit()|Out-Null
$s.Rows.Item(1).RowHeight=38
$path=(Resolve-Path ../..).Path+'\NZIL-master-2027-01-01.xlsx'
$w.SaveAs($path,51)
}finally{$w.Close($false);$x.Quit()}
