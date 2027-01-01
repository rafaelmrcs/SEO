$browser='C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
$u=([uri](Resolve-Path NZIL-migration-brief.html).Path).AbsoluteUri
$profile=Join-Path $env:TEMP ('nzil-'+[guid]::NewGuid())
$proc=Start-Process -FilePath $browser -WindowStyle Hidden -ArgumentList @('--headless','--disable-gpu','--no-first-run','--disable-background-networking',"--user-data-dir=$profile",'--no-pdf-header-footer',"--print-to-pdf=$pwd\NZIL-migration-brief.pdf",$u) -RedirectStandardError 'evidence/NZIL/edge-log.txt' -PassThru
$proc.WaitForExit(10000)
& 'C:\Program Files\Git\ucrt64\bin\pdftotext.exe' -layout NZIL-migration-brief.pdf evidence/NZIL/brief.txt
(Get-Content evidence/NZIL/brief.txt -Raw -Encoding UTF8).Split([char]12)|ForEach-Object { $_.Length; ($_.Trim() -split '\n')|Select-Object -Last 3 }
Get-ChildItem NZIL-* |Select-Object Name,Length
