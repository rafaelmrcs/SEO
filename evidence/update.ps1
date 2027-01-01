$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$inputFile=(Resolve-Path ../January-2027-SEO.xlsx).Path
$outFile=Join-Path (Split-Path $inputFile) 'January-2027-SEO-reviewed.xlsx'
$base=(Get-Content build.ps1 -Raw -Encoding UTF8).Replace('$r.Value2=$data','for($ii=0;$ii -lt $n;$ii++){for($jj=0;$jj -lt $m;$jj++){$s.Cells.Item(($ii+1),($jj+1)).Value2=[string]$data[$ii,$jj]}}')
. ([scriptblock]::Create($base.Substring($base.IndexOf('function Sheet'),$base.IndexOf("try{")-$base.IndexOf('function Sheet'))))
$sites=@()
$pages=@()
$decisions=@(
'Prioritise homepage and supplier guide. Compare GA4 scope before attributing the decline. 7 engaged sessions out of 695 would be 1.01%, while the card says 22.58%.',
'Only the homepage received a click. Improve the hydration article and verify claims before publication. Avoid reading a trend into a two-click loss.',
'All 8 reported clicks went to the homepage. Strengthen /seo discovery and enquiry flow. Two impressions on /seo are too few for a title test.',
'Protect the homepage, visas hub, visitor visa and Aaron Martin paths. Check both host variants and retain redirects through launch.',
'Test the subscription article first. Preserve the hoodie and projector URLs. Reported CTR of 2.4% differs from 148 / 9,286. Engaged sessions exceed sessions.',
'Repair video and test appointment flow. Homepage and coaching have one click each. Avoid a broad rewrite on three clicks.')
$i=0
foreach($f in 'dropship_au','geminos','Storyworld','nzil','fetched','darryl (1)'){
 $a=(& 'C:\Program Files\Git\ucrt64\bin\pdftotext.exe' -raw "$HOME\Downloads\$f.pdf" -) -join ' '
 $t=[regex]::Match($a,'Grand total ([\d,]+) (\d+) ([\d.]+%) ([\d.]+)').Groups
 $g=[regex]::Match($a,'GSC Performance.{0,150}').Value
 $c=[regex]::Match($g,'Clicks [\d.]+ ([-\d.]+%)').Groups[1].Value
 $im=[regex]::Match($g,'Impressions [\d.]+K? ([-\d.]+%)').Groups[1].Value
 $card=[regex]::Match($g,'CTR ([\d.]+%)').Groups[1].Value
 $ga=(Get-Content "$f-report.txt" -Encoding UTF8 | Select-String '^\s*New users\s+Engagement rate' -Context 0,9).Context.PostContext
 $line=($ga|Where-Object {$_ -match '^\s*[\d,]+\s+[\d.]+%'}|Select-Object -First 1).Trim() -split '\s+'
 $eng=([regex]::Match(($ga -join ' '),'\d\d:\d\d:\d\d\s+([\d,]+)')).Groups[1].Value
 $sites+=,@("$f.pdf",$t[1].Value,$im,$t[2].Value,$c,$t[3].Value,$t[4].Value,$decisions[$i],$card,$line[2],$eng,$line[1])
 $part=[regex]::Match($a,'Landing Page Impressions.*?Grand total').Value
 foreach($m in [regex]::Matches($part,'(https://.*?)(?= [\d,]+ \d+ [\d.]+% [\d.]+) ([\d,]+) (\d+) ([\d.]+%) ([\d.]+)')){
 $u=$m.Groups[1].Value.Replace(' ','')
 if($u -notmatch '\.com$|storyworldcommerceco$|geminos\.$|dependent-on$|dependenton$|white-label-vs|^https://fetchedc/$'){
 $pages+=,@($u,$m.Groups[2].Value,$m.Groups[3].Value,$m.Groups[4].Value,$m.Groups[5].Value,"$f.pdf")
 }
 }
 $i++
}
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$false
$excel.DisplayAlerts=$false
$book=$excel.Workbooks.Open($inputFile,0,$true)
try{
$j=$book.Worksheets.Item('January 2027')
$j.Range('E2').Value2='PDFs reviewed'
$j.Range('F2').Value2='Use the six 28-day reports as the planning baseline. Confirm exact date filters before comparing periods.'
$j.Range('G2').Value2='See Report review and Page results for GSC and GA4 evidence.'
$j.Range('E3').Value2='Domain confirmed'
$j.Range('F3').Value2='Verify AU destination IDs and live events on www.dropship.net.au. Reconcile 695 sessions against 7 engaged sessions and 22.58% engagement.'
$j.Range('E5').Value2='Initial review done'
$j.Range('F5').Value2='Homepage received all eight reported clicks. Prioritise /seo links, service copy and enquiry flow. Inspect /seo in GSC when available.'
$j.Range('F10').Value2='Test subscription article snippet. Protect the two accessory pages with 111 combined clicks. Fix shop redirect and repeated brand. Reconcile GA4 filters.'
$j.Range('B18').Value2='www.dropship.net.au confirmed. All six PDFs reviewed. No live edits or tracking tests performed.'
$j.Range('B19').Value2='Page results are historical. Measure is reserved for actual 28-day windows either side of deployment.'
$j.Range('A2:J14').Rows.AutoFit()|Out-Null
$v=$book.Worksheets.Item('Verification')
$v.Range('C2').Value2='www.dropship.net.au confirmed by owner and report.'
$v.Range('D2').Value2='Check expected GA4, GTM, Ads and Meta IDs against the AU accounts.'
$v.Range('C3').Value2='GTM-TDQW2XBV in all three public page sources. Destination still needs verification.'
$v.Range('C5').Value2='Report shows 695 sessions and 20 in the landing table. Check filters and data sources before interpretation.'
$draft=$book.Worksheets.Item('Draft copy')
foreach($idx in 17..19){$cell=$draft.Range("F$idx");$cell.Value2=$cell.Text.Replace('Candidate only. ','')}
$article='https://fetchedco.com.au/blogs/news/dog-food-subscription-australia-is-it-worth-it'
$draft.ListObjects.Item(1).ListRows.Add()|Out-Null
$vals=@($article,'dog food subscription Australia','Dog Food Subscriptions Australia – Costs and Delivery','Is a dog food subscription worth it in Australia?','Compare the cost per meal, delivery schedules and portion sizes of dog food subscriptions in Australia. See when a one-off box may suit you better.','Add a worked cost per meal using verified current prices and serving sizes before testing this snippet. Link to /pages/subscribe-page and the one-off box. Keep the same URL. Compare similar positions after 28 days.')
for($k=0;$k -lt 6;$k++){$draft.Cells.Item(20,($k+1)).Value2=$vals[$k]}
$draft.Range('G20').Formula='=LEN(C20)'
$draft.Range('H20').Formula='=LEN(E20)'
$draft.Range('A20:H20').Rows.AutoFit()|Out-Null
$b=$book.Worksheets.Item('Before')
$b.ListObjects.Item(1).ListRows.Add()|Out-Null
$b.Range('A20').Value2=$article
$b.Range('B20').Value2='Dog Food Subscription Australia: Is It Worth It? – Fetched Co.'
$b.Range('C20').Value2='Is a dog food subscription worth it in Australia? Compare costs, delivery, freshness, portion sizes and flexibility to find the right service for your dog.'
$b.Range('D20').Value2='Dog Food Subscription Australia: Is It Worth It?'
$b.Range('A20:D20').Rows.AutoFit()|Out-Null
$measure=$book.Worksheets.Item('Measure')
$measure.ListObjects.Item(1).ListRows.Add()|Out-Null
$measure.Range('A21').Value2=$article
$measure.Range('B21').Value2='Draft'
$measure.Range('A21:P21').Rows.AutoFit()|Out-Null
$j.Activate()
Sheet 'Page results' 'Reported landing page|Impressions|Clicks|URL CTR|Avg position|PDF · page performance' @(80,18,14,14,16,28) $pages
Sheet 'Report review' 'Source · last 28 days|GSC impressions|Change|GSC clicks|Change in clicks|Query total CTR|Avg position|January priority and data checks|CTR card|GA4 sessions|Engaged sessions|Engagement rate' @(22,16,13,12,14,13,12,65,12,13,14,15) $sites
$s=$book.ActiveSheet
$notes=@('Reporting dates are unspecified. Changes follow the PDF comparisons. These are historical figures, separate from post-edit measurements.','GSC uses Query Performance totals. Page results use URL rows and can differ from site totals. Truncated URLs were omitted.','GA4 figures are displayed cards. Organic-only scope is unconfirmed. Check chart filters and date ranges before drawing conclusions.','Use January 2027 for scheduling, Draft copy for proposed edits, and Measure for verified before and after periods.')
foreach($i in 0..3){$row=9+$i;$s.Range("A$row"+":L$row").Merge();$s.Range("A$row").Value2=$notes[$i];$s.Rows.Item($row).RowHeight=24}
if($pages.Count -ne 26){throw "URL count"}; $book.SaveAs($outFile,51); $book.Worksheets.Item("Page results").UsedRange.Rows.Count
}finally{$book.Close($false);$excel.Quit()}



