$ErrorActionPreference='Stop'
$prev='../NZIL/GHL/Previews'
$rows=Get-Content "$PSScriptRoot/original.tsv" -Encoding UTF8|ForEach-Object {$_.TrimEnd()}|ConvertFrom-Csv -Delimiter "`t"
$records=Import-Csv evidence/NZIL/records.csv -Encoding UTF8
$audit=Import-Csv evidence/NZIL/jan-check/audit.csv -Encoding UTF8
$gallery=Import-Csv "$prev/GHL-preview-links.csv" -Encoding UTF8
if($rows.Count -ne 89 -or ($rows.'Page ID'|Sort-Object -Unique).Count -ne 89){throw 'Inventory'}
$fixed=@('PTR-001','PTR-002','PTR-003','PTR-004','PTR-005','PTR-007','PTR-008')
$visa=@('VIS-011','VIS-012')
foreach($g in $gallery){
if($g.'GHL page name' -eq 'Customer Success Stories'){$g.'Page ID'='STA-012';$g.'Match status'='Matched by name'}
if($g.'Page ID' -in $visa){$g.'GHL preview URL'='';$g.'Thumbnail URL'='';$g.'Match status'='Reported fixed in GHL. Awaiting refreshed link.'}
}
$gallery|Export-Csv "$prev/GHL-preview-links.csv" -NoTypeInformation -Encoding UTF8
foreach($r in $rows){
$id=$r.'Page ID';$a=$audit|Where-Object id -eq $id;$rec=$records|Where-Object ID -eq $id
$note=''
if(!$r.'Existing URL'){
if(!$rec.Existing){throw $id}
$r.'Existing URL'=$rec.Existing;$r.'Proposed live URL'=$rec.Existing;$r.'Inventory evidence'='Recovered from Webflow crawl';$r.'Scope decision'='Retain (proposed)';$note='Recovered URL. Confirm retention. '
}
if($id -eq 'STA-012'){$r.'GHL design template'='Customer success stories hub';$r.'Inventory evidence'='New hub matched to gallery by name. Webflow returned 404.';$r.'Scope decision'='New hub (proposed)'}
$g=$gallery|Where-Object 'Page ID' -eq $id
if($g.'GHL preview URL'){$r.'GHL staging URL'=$g.'GHL preview URL'}
$check=if($id -eq 'STA-010'){'Not started. Confirm the Details Form destination, design and metadata. Test booking through to CRM and analytics.'}
elseif($id -eq 'EMP-003'){'Tracker marks design and SEO complete. No local match. Confirm the destination for Recruitment Services and test the current homepage redirect.'}
elseif($id -eq 'STA-012'){'New hub. Publish together with the 18 stories and test each direct redirect.'}
elseif($id -in $fixed){'All partners link reported fixed in GHL and verified locally. Test /about#nzil-partners after cutover. No video required.'}
elseif($id -eq 'PTR-006'){'Check the About return link and partner contact details. No video required.'}
elseif($id -eq 'VIS-021'){'Special directions link reported fixed in GHL. Local destination returned 200. Test after cutover.'}
elseif($id -in $visa){'Preview issue reported fixed in GHL. Old shared ID excluded. Verify the published canonical and distinct page content.'}
elseif($id -eq 'WEB-003'){'New webinar awaiting production. Check approved recording, key questions, captions, playback and booking link.'}
elseif($id -eq 'STA-006'){'Three guide videos awaiting production. Keep article links. Check coverage, captions and playback when ready.'}
elseif($id -in 'STA-005','EMP-001'){'Temporary brand film. Confirm approved replacement and check visitor questions against the final recording and page.'}
elseif($id -eq 'STA-004'){'Check 21 visa paths and seven old bookmarks across six categories. Test the mobile menu.'}
elseif($id -eq 'STA-007'){'Check team and partner links. Confirm #nzil-partners scrolls to the partner list at launch.'}
elseif($id -eq 'STA-001'){'Check services, credentials and booking links. Review the final video alongside the copy. Social profiles await approval.'}
elseif($r.'Existing URL' -ne $r.'Proposed live URL'){'Story move proposed. Preserve the client outcome, verify a direct 301 to the matching page and update internal links.'}
elseif($id -like 'TEAM-*'){'Confirm name, role, qualifications and booking links. Review any introduction video alongside the profile.'}
elseif($id -like 'VIS-*'){'Verify purpose, eligibility, evidence and next steps across the written summary and any video. Check current official sources.'}
elseif($id -like 'WEB-*'){'Check recording relevance, captions, accessible alternative and consultation link.'}
elseif($id -like 'INF-*'){'Verify the main search question, supporting details, sources and next step in the article and any media.'}
else{'Review visitor questions and next steps across copy and any video. Test links and forms before release.'}
if($r.Notes -match 'ppi-guide'){$note+='Upload ppi-guide.mp4. '}
if($r.'Google Doc link'){$note+='Review linked document. '}
$r.Notes=$note+$check
}
$rows|Export-Csv NZIL-migration-tracker.csv -Encoding UTF8 -NoTypeInformation
$rows|ConvertTo-Csv -Delimiter "`t" -NoTypeInformation|ForEach-Object {($_ -replace '^"|"$','') -replace '"\t"',"`t"}|Set-Content NZIL-migration-tracker.tsv -Encoding UTF8
foreach($n in 'NZIL-migration-tracker','NZIL-migration-tracker-with-previews','NZIL-migration-tracker-GSheets'){Copy-Item NZIL-migration-tracker.csv "$prev/$n.csv" -Force}
$rows|Group-Object 'Status'|Select-Object Name,Count
($rows|Where-Object 'GHL staging URL').Count
($rows|Where-Object {$_.'Existing URL' -ne $_.'Proposed live URL'}).Count
($rows|Where-Object 'GHL staging URL'|Group-Object 'GHL staging URL'|Where-Object Count -gt 1).Count
Get-Content NZIL-migration-tracker.tsv -First 2
