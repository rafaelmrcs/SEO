$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
if(!(Test-Path recheck/previous.html)){
Copy-Item ../../Geminos-YMYL-review.html recheck/previous.html
Copy-Item ../../Geminos-December-follow-up.xlsx recheck/previous.xlsx
}
function WriteFile($path,$value){[IO.File]::WriteAllText((Join-Path $PSScriptRoot $path),$value,[Text.UTF8Encoding]::new($true))}
$extra=@'
Shopify • Blog posts|Edit a post, set the author and write an excerpt.|https://help.shopify.com/en/manual/online-store/blogs/writing-blogs/working-with-blog-posts
Shopify • Sections and blocks|Locate, hide and preview theme sections.|https://help.shopify.com/en/manual/online-store/themes/theme-structure/sections-and-blocks
Shopify • Menus|Edit a menu label and destination.|https://help.shopify.com/en/manual/online-store/menus-and-links/editing-menus
Shopify • Theme templates|Check template assignments and create separate layouts.|https://help.shopify.com/en/manual/online-store/themes/theme-structure/templates
Google • URL Inspection|Check indexing and test live access.|https://support.google.com/webmasters/answer/9012289
'@
$refs=Get-Content refs.txt -Raw -Encoding UTF8
if(!$refs.Contains('Shopify • Blog posts')){WriteFile 'refs.txt' ($refs.TrimEnd()+"`r`n"+$extra)}
$steps=Get-Content steps.txt -Raw -Encoding UTF8
$steps=$steps.Replace('Replace the opening explanation with the reviewed answer below, avoiding a second identical summary.','Keep the current opening if accurate. Only use the optional rewrite below if it clarifies the evidence after review.').Replace('Suggested headline: How to Evaluate Next-Day Recovery Claims.','Consider “How to Evaluate Next-Day Recovery Claims”.')
WriteFile 'steps.txt' $steps
$h=Get-Content design.html -Raw -Encoding UTF8
if(!$h.Contains('id="saveMsg"')){
$h=$h.Replace('</style>',@'
.path{border-radius:8px;background:#eff3f2;padding:14px;margin:12px 0;font-size:15px}
#tasks label{display:flex;gap:12px;align-items:flex-start;padding:12px 0;border-bottom:1px solid #e2e9e4;cursor:pointer}
#tasks input{flex:0 0 19px;height:19px;width:19px;accent-color:#116559}
#tasks label:has(:checked){background:#f0f8f3}
.draft p{white-space:pre-line}
#nextPage,[data-start]{background:#105b51;color:white}
#card{scroll-margin-top:12px}
#saveMsg{font-size:14px;color:#536360}
@media(max-width:740px){.grid{grid-template-columns:1fr}#card{margin-top:14px}#list{max-height:190px}#tasks label{font-size:15px}}
</style>
'@)
$h=$h.Replace('December SEO follow-up','Shopify SEO action guide').Replace('December report · 28 days','December Search Console baseline · 28 days')
$h=$h.Replace('<main><p><strong>More appearances, fewer clicks.</strong>',@'
<main><h2>Start with the six priority pages</h2>
<p>Rechecked 1 January 2027 · All six issues remain in the public HTML. The numbers above come from the earlier December report. New rankings are unverified.</p>
<div class="bar"><button data-start="1">1 · Product directions</button><button data-start="5">2 · Research</button><button data-start="0">3 · Homepage</button><button data-start="15">4 · Hangover pills</button><button data-start="13">5 · Electrolytes</button><button data-start="14">6 · Next-day recovery</button></div>
<p id="saveMsg">Select a page, follow the numbered steps and check your work. Ticks and status save in this browser only. Copy the full checklist to share it.</p>
<details><summary>Before you edit Shopify</summary>
<p>Save the original text and duplicate the current theme before editing sections. Changes to products, articles and menus can affect the live store even while you preview a theme. Prepare copy and approvals before saving those changes.</p>
<p>Use the theme editor’s page selector to choose the right product or page. Click the relevant block in the preview. Section IDs come from the captured HTML and may differ from the names shown in the editor. Check shared templates, linked metafields and app blocks if a field is missing.</p>
<p>Do not guess a dose, reviewer identity or study result. Check the actual product label and evidence with a qualified reviewer. Verify desktop and mobile in a signed-out browser after publishing, then save the release date and evidence in the workbook.</p></details>
<p><strong>More appearances, fewer clicks.</strong>
'@)
$h=$h.Replace('evidence/Geminos/crawl.csv','evidence/Geminos/recheck/crawl.csv')
$h=$h.Replace("el('search').oninput=el('filter').onchange=draw;draw()","__HOW__`nel('search').oninput=el('filter').onchange=draw;draw()")
$h=$h.Replace("if(el('copy'))el('copy').onclick", "how(p)`nif(false)el('copy').onclick")
$h=$h -replace '(?m)^if\(false\)el.*$',''
$h=$h.Replace("el('status').value=state","el('status').value=state")
WriteFile 'design.html' $h
}
$ps=Get-Content pack.ps1 -Raw -Encoding UTF8
$ps=$ps.Replace('Import-Csv crawl.csv','Import-Csv recheck/crawl.csv')
$ps=$ps.Replace('$items=foreach',@'
$guide=@{};$instructions=@()
foreach($row in Get-Content steps.txt -Encoding UTF8){$k=$row.Split('|');$guide[$k[0]]=$k[1..($k.Count-1)]}
$items=foreach
'@)
$ps=$ps.Replace('$mr=@($s.URL)',@'
$a=$guide[[string]$id]
if(!$a){throw $id}
$instructions+=,@($f[1],$f[2],$a[0],$a[1],$f[4],$a[2],$a[3],$(if($a.Count -gt 5){$a[4]}),$(if($a.Count -gt 6){$a[5]}),$f[7],$f[9],$s.URL)
$mr=@($s.URL)
'@)
$ps=$ps.Replace('((Get-Content design.html -Raw -Encoding UTF8).Replace',@'
$how=(Get-Content how.js -Raw -Encoding UTF8).Replace('__GUIDE__',(ConvertTo-Json -InputObject $guide -Compress -Depth 6))
((Get-Content design.html -Raw -Encoding UTF8).Replace('__HOW__',$how).Replace
'@)
$ps=$ps.Replace("AddGrid 'Read first'",@'
AddGrid 'Step by step' 'Priority|Page|Shopify location|Section or block|Find|Step 1|Step 2|Step 3|Step 4|Draft for review|Verify|URL' @(12,23,44,38,30,48,48,48,47,49,50,49) $instructions
AddGrid 'Read first'
'@).Replace('Worksheets.Item(7)','Worksheets.Item(8)')
WriteFile 'rebuild.ps1' $ps
& ./rebuild.ps1
