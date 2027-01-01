$ErrorActionPreference='Stop'
$dir='evidence/NZIL/jan-check/verify'
$prev='../NZIL/GHL/Previews'
$h=Get-Content "$dir/directory.html" -Raw -Encoding UTF8
$h=$h.Replace('Open any page to compare the Webflow copy with its GHL draft.','Shorter copy is expected. Check search intent once recordings are ready.').Replace('<div class="cards">','<p><a href="NZIL-migration-tracker.xlsx">Open migration tracker</a> · 89 records · 88 marked complete for design, SEO and device QA. STA-010 is outstanding. See all 89 records in the tracker and 87 local drafts below.</p><div class="cards">')
$h=$h.Replace('<details><summary>Pending · Video production',@'
<details open><summary>Video-first content review · 89 sign-offs pending</summary>
<p><b>Shorter text is expected.</b> Keep clear headings, key facts, credentials, sources and the next action visible. Preserve the approved layout.</p>
<p><b>When videos arrive</b>, check each original search question against the page, video and accessible transcript. Record where the answer appears. Update existing copy only for missing or outdated answers.</p>
<p><b>Before launch</b>, verify captions, mobile playback and keyboard controls. The tracker still has no pages approved or published. Editorial sign-off is separate from browser checks.</p></details>
<details><summary>Pending · Video production
'@)
$h|Set-Content "$dir/directory.html" -Encoding UTF8
$j=Get-Content "$dir/directory.js" -Raw -Encoding UTF8
$j=$j.Replace("['Search wording',","['Search intent','Compare important queries with the final recording, transcript and written summary. Shorter copy is expected.','Review pages →','All pages'],['Search wording',")
$j|Set-Content "$dir/directory.js" -Encoding UTF8
$g=Get-Content GHL-page-previews.html -Raw -Encoding UTF8
$g=$g.Replace('<span>No tracker ID</span><strong>Customer Success Stories','<span>STA-012</span><strong>Customer Success Stories')
$g=$g.Replace('87 cards · 86 distinct snapshot IDs. Preview URLs are inferred from the thumbnails. Business Investor Visa and Entrepreneur Visa share an ID. Check both in GHL.','87 drafts · 85 usable preview links. Both visa previews were reported fixed. Updated links are pending. Shorter text is expected. Review search intent alongside the finished videos.')
$g=$g.Replace('href="https://visas.nzil.co.nz/preview/1iyTmvamBXpxrkemTAjp?notrack=true" target="_blank" rel="noopener">Shared ID · Check in GHL</a>','aria-disabled="true">New preview link pending</a>')
$g=$g.Replace('<h1>GHL page previews</h1>','<h1>GHL page previews</h1><p><a href="NZIL-migration-tracker.xlsx">Migration tracker · 89 records</a></p>')
$g|Set-Content GHL-page-previews.html -Encoding UTF8
$g|Set-Content "$prev/GHL-page-previews.html" -Encoding UTF8
$brief=Get-Content NZIL-migration-brief.html -Raw -Encoding UTF8
$brief=$brief.Replace('31 December 2026','1 January 2027').Replace('87 flags in the saved copy. Confirmation and Details Form are unchecked. A confirmation file exists.','88 desktop, tablet and mobile QA flags. Only the Consultation Details Form (STA-010) is outstanding.').Replace('0 marked “SEO migrated” locally. Draft metadata matched 67 records. Confirm status definitions and the latest sheet.','88 marked complete. Of 87 local drafts, 67 have metadata pairs. Check the remaining 20 in GHL.').Replace('Missing old URLs','Recovered URLs').Replace('Confirm retention before updating the master.','Proposed retention is recorded.').Replace('86 local GHL files matched. All 89 need editorial sign-off.','87 drafts matched. Review intent alongside finished videos. No approval or publication flags.')
$brief=$brief -replace '<p>The Customer Success Stories preview.*?</p>','<p>STA-012 is the new hub for 18 stories. Partner links and the Special directions link are reported fixed in GHL. Check both at launch.</p>'
$brief=$brief.Replace('Reported totals available. Obtain the row-level export to check exclusions, status, links, canonicals and indexability.','119 crawl records, including 118 HTML pages and one script. 118 responses were HTTP 200.').Replace('Saved tracker, GHL source files and 87 preview links. The homepage preview returned an access challenge. Rendered staging QA remains open.','89 tracker rows, 87 draft pages and 85 distinct preview links. GHL blocked automated access.').Replace('Pending. Reconcile externally linked URLs before retiring any path.','447 incoming links across 19 destinations. All 19 returned HTTP 200. Retest after launch.')
$brief=$brief -replace '<p><b>Reported technical baseline.*?</p>','<p><b>Indexability</b> &nbsp; The crawl includes 105 indexable records, of which 104 are HTML. An indexable URL still needs verification in Search Console.</p>'
$brief=$brief -replace '<p>In 66 of 86 comparisons.*?</p>','<p><b>Shorter written copy is expected.</b> Keep the design. Review the combined page and recording against important search questions. Add concise text for gaps and make key facts and next steps easy to find.</p>'
$brief=$brief -replace '<p>For the 51 files.*?</p>','<p>WEB-003 and three Resources videos await production. Check the two temporary employer films, captions, keyboard controls, transcripts and mobile playback when approved recordings arrive.</p>'
$brief=$brief.Replace('Obtain the full crawl and backlink destinations before approving removals.','Use the collected crawl and backlink data before retiring URLs.').Replace('All six visa fragment IDs changed locally.','Seven old bookmarks cover six visa categories.').Replace('No redirects deployed','18 redirects await live testing')
$brief|Set-Content NZIL-migration-brief.html -Encoding UTF8
$side=Get-Content NZIL-side-by-side.html -Raw -Encoding UTF8
$side=$side.Replace('<main><details','<main><p style="padding:12px"><b>Video-first review</b> · Shorter copy is expected. Check each answer across the written page, final video and transcript. The 90 comparisons include the 89 tracker rows plus the legacy Webinars route. <a href="NZIL-migration-tracker.xlsx">Tracker</a></p><details')
$side=$side -replace "'VIS-011':'This GHL link[^']*','VIS-012':'This GHL link[^']*',",''
$start=$side.IndexOf('const pages=[')+'const pages='.Length
$end=$side.IndexOf(', $=s=>document.querySelector',$start)
if($end -lt 0){throw 'Side format'}
$data=$side.Substring($start,$end-$start)|ConvertFrom-Json
if($data.Count -ne 90){throw 'Rows'}
$rows=Import-Csv NZIL-migration-tracker.csv -Encoding UTF8
foreach($p in $data){
$r=$rows|Where-Object 'Page ID' -eq $p.id
if(!$r){continue}
if($p.id -in 'VIS-011','VIS-012','VIS-021','STA-006','WEB-003','STA-012','STA-004','STA-010','STA-007','EMP-001','STA-005' -or $p.id -like 'PTR-*'){$p.action=$r.Notes}
$p.preview=$r.'GHL staging URL'
if($p.id -like 'PTR-*' -and $p.id -ne 'PTR-006'){$p.newHtml=$p.newHtml.Replace('href="/our-partners"','href="/about#nzil-partners"')}
if($p.id -eq 'VIS-021'){$p.newHtml=$p.newHtml.Replace('https://www.immigration.govt.nz/opsmanual/30955.htm">Official guidance','https://www.immigration.govt.nz/about-us/immigration-policy-and-law/special-directions/">Special directions')}
}
$side=$side.Substring(0,$start)+(ConvertTo-Json -InputObject @($data|ForEach-Object {$_}) -Depth 8 -Compress).Replace('<','\u003c')+$side.Substring($end)
$side|Set-Content NZIL-side-by-side.html -Encoding UTF8
Copy-Item NZIL-side-by-side.html "$prev/NZIL-side-by-side.html" -Force
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$dir/build-directory.ps1"
if($LASTEXITCODE -ne 0){throw 'Directory test'}
powershell.exe -NoProfile -ExecutionPolicy Bypass -File evidence/NZIL/print.ps1
