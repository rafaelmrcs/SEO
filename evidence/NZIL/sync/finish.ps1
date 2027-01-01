Add-Type -AssemblyName System.IO.Compression
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
$prev='../NZIL/GHL/Previews'
foreach($f in Get-Item NZIL-87-page-audit.xlsx,NZIL-verification.xlsx,NZIL-master-2027-01-01.xlsx,NZIL-migration-review.xlsx){
$z=[IO.Compression.ZipFile]::Open($f.FullName,[IO.Compression.ZipArchiveMode]::Update)
try{
$e=$z.GetEntry('xl/sharedStrings.xml')
$r=[IO.StreamReader]::new($e.Open());$s=$r.ReadToEnd();$r.Close()
$s=$s.Replace('https://visas.nzil.co.nz/preview/1iyTmvamBXpxrkemTAjp?notrack=true','Updated preview link pending').Replace('Resolve shared preview with VIS-012. Confirm the Business Investor content and self-canonical.','Preview reported fixed. Confirm the published Business Investor content and canonical.').Replace('No Vimeo ID detected. Check intended media.','No Vimeo ID in this draft. Check only if a film is planned.')
$s=$s -replace 'NZIL [^<]{1,5} 1 Jan 2027','NZIL • 1 Jan 2027'
$null=[xml]$s;$stream=$e.Open();$stream.SetLength(0);$writer=[IO.StreamWriter]::new($stream,[Text.UTF8Encoding]::new($false));$writer.Write($s);$writer.Close()
}finally{$z.Dispose()}
}
$rows=Import-Csv NZIL-migration-tracker.csv -Encoding UTF8
$redirects=Import-Csv NZIL-redirect-review.csv -Encoding UTF8
$story=Import-Csv "$prev/story-redirects.csv" -Encoding UTF8
foreach($m in $redirects){
$r=$rows|Where-Object 'Page ID' -eq $m.'Page ID'
if(([uri]$r.'Existing URL').AbsolutePath -ne $m.'Old path' -or ([uri]$r.'Proposed live URL').AbsolutePath -ne $m.'Proposed destination'){throw $r.'Page ID'}
if(!($story|Where-Object {$_.'New path' -eq $m.'Proposed destination' -and $_.'Old path' -eq $m.'Old path'})){throw 'story mismatch'}
$m|Add-Member -NotePropertyName 'Live verification' -NotePropertyValue 'Pending. Test one 301 to the matching 200 story after deployment.'
}
$redirects|Export-Csv NZIL-redirect-review.csv -NoTypeInformation -Encoding UTF8
$links=Import-Csv NZIL-link-fixes.csv -Encoding UTF8
$links=@($links|Where-Object {$_.Reason -notmatch 'Reported fixed|Second visitor bookmark'})
$links+=[pscustomobject]@{Source='https://www.nzil.co.nz/visas';Existing='/visas#visitor-visa-pages';Proposed='/visas#visitor-visa-pages';Reason='Second visitor bookmark. Ensure it opens the visitor category after migration.'}
foreach($r in $rows|Where-Object {$_.'Page ID' -eq 'VIS-021' -or ($_.'Page ID' -like 'PTR-*' -and $_.'Page ID' -ne 'PTR-006')}){
$vis=$r.'Page ID' -eq 'VIS-021'
$links+=[pscustomobject]@{Source=$r.'Proposed live URL';Existing=if($vis){'https://www.immigration.govt.nz/opsmanual/30955.htm'}else{'/our-partners'};Proposed=if($vis){'https://www.immigration.govt.nz/about-us/immigration-policy-and-law/special-directions/'}else{'/about#nzil-partners'};Reason='Reported fixed in GHL and checked in local files. Retest at launch.'}
}
$links|Export-Csv NZIL-link-fixes.csv -NoTypeInformation -Encoding UTF8
$path="$HOME/.codex/attachments/fbb480d2-aa54-4c84-8047-2653a1e0d69c/Pasted text.txt"
if((Get-FileHash $path).Hash -eq (Get-FileHash "$PSScriptRoot/original.tsv").Hash){Copy-Item NZIL-migration-tracker.tsv -Destination $path -Force}
if((Get-FileHash $path).Hash -ne (Get-FileHash NZIL-migration-tracker.tsv).Hash){throw 'Source has changed'}
$zip=[IO.Compression.ZipFile]::OpenRead((Resolve-Path NZIL-GHL-link-updates.zip).Path)
foreach($e in $zip.Entries){$r=[IO.StreamReader]::new($e.Open());$t=$r.ReadToEnd();$r.Close();if($t -ne [IO.File]::ReadAllText((Resolve-Path "../NZIL/GHL/Nonhome/Pages/$($e.Name)").Path)){throw $e.Name}}
$zip.Dispose()
Compress-Archive -Path NZIL-design-review.html,NZIL-side-by-side.html,GHL-page-previews.html,NZIL-verification.xlsx,NZIL-migration-tracker.xlsx -DestinationPath NZIL-comparison-kit.zip -Force
$targets=@(Get-ChildItem -File -Filter 'NZIL-*'|Where-Object Name -notin 'NZIL-migration-package.zip','NZIL-comparison-kit.zip')+@(Get-Item GHL-page-previews.html,"$prev/GHL-preview-links.csv","$prev/story-redirects.csv")
Compress-Archive -LiteralPath $targets.FullName -DestinationPath NZIL-migration-package.zip -Force
$zip=[IO.Compression.ZipFile]::OpenRead((Resolve-Path NZIL-migration-package.zip).Path)
$zip.Entries.FullName;$zip.Dispose()

