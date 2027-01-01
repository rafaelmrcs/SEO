$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$root="$HOME\OneDrive\Documents\NZIL\GHL"
$pg="$root\Nonhome\Pages"
$master=Import-Csv 'Migration tracker.csv' -Encoding UTF8
$old=Import-Csv ..\audit.csv -Encoding UTF8
$seo=@{}
foreach($f in Get-ChildItem "$pg\*-seo.csv"){foreach($s in Import-Csv $f -Encoding UTF8){$seo[$s.Path]=$s}}
$info=@{}
foreach($s in Import-Csv 'Information SEO.csv' -Encoding UTF8){$info[$s.'Page ID']=$s}
$pr=@{}
foreach($s in Import-Csv "$root\Previews\GHL-preview-links.csv" -Encoding UTF8){$pr[$s.'Page ID']=$s.'GHL preview URL'}
$gsc=Import-Csv Pages.csv -Encoding UTF8
$daily=Import-Csv Chart.csv
$ga=Get-Content "$HOME\Downloads\Landing_page.csv" -Encoding UTF8
$i=[array]::IndexOf($ga,'# Organic traffic')
$all=$ga[9..($i-2)]|ConvertFrom-Csv
$org=$ga[($i+3)..($ga.Count-1)]|ConvertFrom-Csv
$rd=Import-Csv "$root\Previews\story-redirects.csv"
$missing=@{'TEAM-004'=51;'TEAM-005'=53;'TEAM-006'=54;'VIS-003'=35;'VIS-012'=27}
$files=@{'STA-003'='contact';'STA-004'='visa-directory';'STA-006'='information';'STA-009'='consultation-confirmation';'STA-011'='terms-of-engagement'}
function stripTags($text){([net.webutility]::HtmlDecode(($text -replace '(?is)<!--.*?-->|<(script|style|svg|noscript)\b.*?</\1>',' ' -replace '<[^>]+>',' ')) -replace '\s+',' ').Trim()}
function heads($text,$level){([regex]::Matches($text,"(?is)<h$level\b[^>]*>(.*?)</h$level>")|ForEach-Object {stripTags $_.Groups[1].Value}) -join ' / '}
function number($obj,$key){if($null -ne $obj){[double]$obj.$key}}
$records=foreach($m in $master){
$id=$m.'Page ID'
$u=$m.'Existing URL'
if(!$u){$u=$old[$missing[$id]].url}
$path=([uri]$u).AbsolutePath
$new=$m.'Proposed live URL'
if(!$new){$new=$u}
$to=([uri]$new).AbsolutePath
$o=$old|Where-Object {$_.url.TrimEnd('/') -eq $u.TrimEnd('/')}|Select-Object -First 1
$g=$gsc|Where-Object {$_.'Top pages' -ceq $u}|Select-Object -First 1
$al=$all|Where-Object {$_.'Landing page' -ceq $path}|Select-Object -First 1
$or=$org|Where-Object {$_.'Landing page' -ceq $path}|Select-Object -First 1
$slug=$path.Split('/')[-1]
if($files[$id]){$slug=$files[$id]}
if($id -like 'WEB-*'){$slug+='-webinar'}
$source="$pg\$slug.html"
$raw='';$live=''
if($id -eq 'STA-001'){$raw=(Get-Content "$root\Home\1.html","$root\Home\2.html" -Raw -Encoding UTF8) -join ' ';$slug='Home/1 + 2'}
elseif(Test-Path $source){$raw=Get-Content $source -Raw -Encoding UTF8}
if($o){$live=Get-Content "../$($o.id).html" -Raw -Encoding UTF8}
$live=$live -replace '(?is)^.*?(?=<h1\b)','' -replace '(?is)<(?:section|div) class="(?:footer-cta|footer)".*$',''
$st=$seo[$to];$title=$st.Title;$desc=$st.Description
if($info[$id]){$title=$info[$id].'SEO title';$desc=$info[$id].'Meta description'}
$clicks=number $g 'Clicks';$impr=number $g 'Impressions';$organic=number $or 'Sessions';$ss=number $al 'Sessions';$ke=number $al 'Key events'
$risk='Standard'
if($id -match '^(VIS|EMP|TEAM|WEB)' -or $clicks -ge 5 -or $impr -ge 1000 -or $organic -ge 10 -or $id -like 'STA-*' -or $path -ne $to){$risk='High'}
if($clicks -ge 30 -or $impr -ge 20000 -or $organic -ge 100 -or $ke -gt 0 -or !$raw -or !$m.'Existing URL' -or $id -in 'STA-009','STA-011','STA-003'){$risk='Critical'}
$action=switch -Regex ($id){
'^VIS' {'Keep purpose, eligibility, documents, application steps, common questions and links to related visas. Verify official guidance and review date.'}
'^TEAM' {'Keep full name, current role, verified credentials, experience, services and a working contact or booking route.'}
'^PTR' {'Preserve partner expertise, relationship to NZIL and current destination link. Verify contact details.'}
'^EMP' {'Keep employer audience, process, evidence checklist, service scope and enquiry link. Verify current requirements.'}
'^WEB' {'Keep topic, speaker credentials, recording date, summary, transcript and current guidance links. Label archived advice.'}
'^INF' {if($path -ne $to){'Preserve case context, problem, steps, outcome and consent. Link to relevant services. Test the old URL.'}else{'Retain the question answered, source links, dated guidance, author and relevant service links. Summarise audio in text.'}}
'^STA' {'Keep intent, route to services, calls to action and key text. Test navigation on mobile.'}}
$custom=@{'STA-001'='Preserve firm name, lawyer and adviser credentials, visa and employer pathways, FAQs, trust evidence and consultation links.';'STA-002'='Test calendar, available slots, time zone, confirmation and GA4 referral continuity from a landing page.';'STA-003'='Keep address, phone, contact form, labelled errors and confirmation. Test mobile tap links and lead delivery.';'STA-004'='Keep visa categories, descriptive links and six menu fragment IDs. Check visitor, family and residence paths.';'STA-006'='Confirm Information replaces Resources. Retain access to guides, podcasts, cases and webinars.';'STA-008'='No dedicated preview matched. Verify whether webinars remain a hub or merge into Information. Preserve recording links.';'STA-009'='Test confirmation after a booking, prevent duplicate events on reload and review indexing.';'STA-010'='Locate the form destination. Verify required fields, privacy, error handling and progression to confirmation.';'STA-011'='Retain approved terms and acceptance flow. Verify version and accessible links.';'EMP-003'='Currently redirects to home. Confirm retirement or equivalent service. Do not restore or redirect without approval.';'INF-021'='Keep examples of relationship evidence, how to organise it, FAQs and links to partnership services. Request legal review.'}
if($custom[$id]){$action=$custom[$id]}
if($path -like '*/general-visitor-visa'){$action='Check application steps, supporting evidence, FAQs, related guides, lawyer contact and current official source against the new video and text.'}
$status=if(!$m.'Existing URL'){'Recovered from sitemap'}elseif($id -eq 'EMP-003'){'301 to home'}elseif($path -ne $to){'Proposed 301'}else{'Retain'}
[pscustomobject]@{ID=$id;Name=$m.'Page name';Risk=$risk;Decision=$status;Existing=$u;Target=$new;Path=$path;To=$to;Preview=$pr[$id];Clicks=$clicks;Impressions=$impr;CTR=$g.CTR;Position=number $g 'Position';Organic=$organic;Sessions=$ss;Events=$ke;Action=$action;OldTitle=$o.title;OldDescription=$o.description;Canonical=$o.canonical;OldH1=$o.h1;OldH2=$o.h2;NewTitle=$title;NewDescription=$desc;NewH1=heads $raw 1;NewH2=heads $raw 2;File=if($raw){$slug+'.html'};Video=if($raw){[bool]($raw -match 'vimeo|youtube|<video\b')};Transcript=if($raw){[bool]($raw -match 'transcript')};RedirectMatch=if($path -ne $to){[bool]($rd|Where-Object {$_.'Old path' -eq $path -and $_.'New path' -eq $to})};OldWords=if($live){(stripTags $live).Split(' ').Count};NewWords=if($raw){(stripTags $raw).Split(' ').Count};Source=$st.OfficialSource;Original=$m.'Existing URL'}
}
$records|Export-Csv records.csv -Encoding UTF8 -NoTypeInformation
$all|Export-Csv all.csv -Encoding UTF8 -NoTypeInformation
$org|Export-Csv org.csv -Encoding UTF8 -NoTypeInformation
$records|Group-Object Risk,Decision|Select-Object Count,Name
$records|Where-Object {!$_.File -or !$_.Preview -or $_.RedirectMatch -eq $false -or !$_.NewH1}|Select-Object ID,Name,File,NewH1|Format-Table
$records|Sort-Object Clicks -Descending|Select-Object -First 9 ID,Clicks,Organic,OldWords,NewWords,NewH1|Format-Table
$records|Where-Object {$_.Video}|Measure-Object|Select-Object Count
$records|Where-Object {$_.Transcript}|Measure-Object|Select-Object Count
