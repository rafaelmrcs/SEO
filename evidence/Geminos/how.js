const guide=__GUIDE__
const marked=JSON.parse((()=>{try{return localStorage.getItem('geminosTasksV2')||'{}'}catch{return '{}'}})())
const evidenceRows=[
 [
  1,
  "Collapsed page text",
  "Open “SereniQ Supplement Benefits”. Look below “Premium Science-Led Formula” and above “Quality You Can Trust”. Compare the next accordion, “How to Take SereniQ?”.",
  [
   [
    4951,
    "SereniQ Supplement Benefits"
   ],
   [
    4968,
    "Convenient Before You Drink"
   ],
   [
    4968,
    "Simply take SereniQ before your night out as part of your routine—no mixing or preparation required."
   ],
   [
    4995,
    "How to Take SereniQ?"
   ],
   [
    5012,
    "preferably after socialising or overindulgence"
   ],
   [
    5012,
    "5 capsules once daily"
   ],
   [
    5368,
    "One Bottle. Six Better Mornings."
   ],
   [
    7876,
    "Took 3 capsules before bed"
   ]
  ]
 ],
 [
  5,
  "Menu, page text and chart",
  "Header menu → research page → “Observed under controlled conditions”. See the chart description and formulation partner credit.",
  [
   [
    2645,
    "Our Clinical Trial"
   ],
   [
    3285,
    "Built on Science. Made for the Morning After."
   ],
   [
    5366,
    "blood ethanol levels"
   ],
   [
    5419,
    "Observed under controlled conditions"
   ],
   [
    5800,
    "Crux Pharmacueticals"
   ]
  ]
 ],
 [
  0,
  "Page text",
  "Announcement bar → scrolling benefits banner → featured customer reviews.",
  [
   [
    1999,
    "Science-Led Recovery Formula"
   ],
   [
    4628,
    "Wake Up Ready"
   ],
   [
    4634,
    "Designed to help you feel refreshed the next morning."
   ],
   [
    8474,
    "Took 3 capsules before bed"
   ]
  ]
 ],
 [
  15,
  "Article text",
  "Under “Where Does SereniQ Fit?” before “Choosing Responsible Recovery Support”.",
  [
   [
    3725,
    "Where Does SereniQ Fit?"
   ],
   [
    3726,
    "SereniQ can be positioned as"
   ],
   [
    3756,
    "The product page should be the primary commercial destination"
   ],
   [
    3757,
    "If applicable, readers can also review the SereniQ Clinical Trial"
   ]
  ]
 ],
 [
  13,
  "Article text and link",
  "Product paragraph immediately before “Frequently Asked Questions”. The link goes to the Geminos research page.",
  [
   [
    3422,
    "How to Support Recovery After Drinking"
   ],
   [
    3423,
    "backed by our clinical trial results"
   ]
  ]
 ],
 [
  14,
  "Article text and link",
  "Under “Where Does SereniQ Fit?” before “For further reading”.",
  [
   [
    3395,
    "Where Does SereniQ Fit?"
   ],
   [
    3396,
    "SereniQ can be presented as"
   ],
   [
    3399,
    "clinical trial results behind it"
   ]
  ]
 ],
 [
  4,
  "Crawled HTML",
  "Compare the browser title with the main heading in the initial HTML. An app may replace this content after loading.",
  [
   [
    20,
    "Manage Subscription"
   ],
   [
    4542,
    "What we know about the SereniQ"
   ],
   [
    5432,
    "Observed under controlled conditions"
   ]
  ]
 ],
 [
  12,
  "Article text and link audit",
  "See “When Should You Get Medical Help?” and check the links in the article body.",
  [
   [
    3372,
    "When Should You Get Medical Help?"
   ]
  ]
 ],
 [
  16,
  "Article text and link audit",
  "Near the end, under “Sources and Further Reading”. The citations appear as plain text.",
  [
   [
    3428,
    "Sources and Further Reading"
   ],
   [
    3434,
    "Gardiner et al."
   ]
  ]
 ],
 [
  2,
  "Page text",
  "See “Quality Assured” and the formulation partner credit. Compare the spelling on the research page.",
  [
   [
    4320,
    "Quality Assured"
   ],
   [
    4338,
    "Manufactured in a GMP-certified facility to rigorous quality standards."
   ],
   [
    4954,
    "Crux Pharmaceuticals"
   ]
  ]
 ],
 [
  3,
  "Page text",
  "Directly above the contact form. The correction prompt is a suggestion.",
  [
   [
    3274,
    "Complete the form below and our support team will follow up shortly."
   ]
  ]
 ],
 [
  8,
  "Crawled HTML",
  "Blog cards and the eight article bodies. The HTML contains long excerpts that may be shortened on screen.",
  [
   [
    3165,
    "Geminos Wellness and Recovery Blog"
   ],
   [
    3857,
    "The product page should be the primary commercial destination"
   ]
  ]
 ],
 [
  9,
  "Page code · JSON-LD",
  "View page source → search for “Dropship Australia” → Article → author.name. This is a code field, not a visible byline.",
  [
   [
    3432,
    "\"name\":\"Dropship Australia\""
   ]
  ]
 ],
 [
  10,
  "Page code · JSON-LD",
  "View page source → search for “Dropship Australia” → Article → author.name. This is a code field, not a visible byline.",
  [
   [
    3424,
    "\"name\":\"Dropship Australia\""
   ]
  ]
 ],
 [
  11,
  "Page code · JSON-LD",
  "View page source → search for “Dropship Australia” → Article → author.name. This is a code field, not a visible byline.",
  [
   [
    3433,
    "\"name\":\"Dropship Australia\""
   ]
  ]
 ],
 [
  6,
  "Crawl response",
  "HTTP response header from the collection request. No page text was available.",
  [
   [
    1,
    "HTTP/1.1 429 Too Many Requests"
   ]
  ]
 ],
 [
  7,
  "Crawl response",
  "HTTP response header from the collection request. No page text was available.",
  [
   [
    1,
    "HTTP/1.1 429 Too Many Requests"
   ]
  ]
 ]
]

function sourcePanel(p,first){
 const [id,type,where,rows]=evidenceRows.find(r=>r[0]===p.id)
 const name=id+([6,7].includes(id)?'.headers':'.html')
 const source=document.createElement('div')
 source.className='trace'
 const open=id===1?' open':''
 const excerpt=rows.map(([line,value])=>'<li><span>Line '+line+'</span> <q>'+esc(value)+'</q></li>').join('')
 source.innerHTML='<b>Where to find it</b> <small>'+esc(type)+'</small><p>'+esc(where)+'</p>'+
 (id===1?'<p>The benefits panel starts closed. Expand it before searching. The heading appears in the storefront accordion and is absent from the public product description feed. Check the theme block or its connected field first.</p>':'')+
 '<details'+open+'><summary>Original excerpts · '+esc(name)+'</summary><ol>'+excerpt+'</ol><p>Source from 1 January 2027. Lines refer to the saved response with line breaks normalised. Formatting and spacing are simplified. Current line numbers may differ.</p></details>'
 first.before(source)
}


function how(p){
const a=guide[p.id],c=el('card'),steps=a.slice(2,-1),links=a.at(-1).split(',').map(n=>refs[+n])
let first=c.querySelector('section')
first.insertAdjacentHTML('beforebegin','<div class="path"><strong>'+esc(a[0])+'</strong><br>'+esc(a[1])+'</div>')
sourcePanel(p,first)
if(p.level==='P2')first.querySelector('b').textContent='Observed response · HTTP 429'
else first.insertAdjacentHTML('beforeend','<button id="findCopy">Copy search phrase</button>')
const cp=(b,t)=>{if(b)b.onclick=async()=>{let old=b.textContent;try{await navigator.clipboard.writeText(t);b.textContent='Copied';setTimeout(()=>b.textContent=old,1300)}catch{window.prompt('Copy this text',t)}}}
cp(el('findCopy'),p.find)
let h=first.nextElementSibling,body=h.nextSibling
body.remove();h.remove()
first.insertAdjacentHTML('afterend','<h3>Follow these steps</h3><div id="tasks"></div><details><summary>Why this change matters</summary><p>'+esc(p.fix)+'</p></details>')
steps.forEach((text,i)=>{
let item=document.createElement('label'),key=p.id+'-'+i
item.innerHTML='<input type="checkbox"><span><strong>'+(i+1)+'. </strong>'+esc(text)+'</span>'
let input=item.firstChild
input.checked=!!marked[key]
input.onchange=()=>{marked[key]=input.checked;try{localStorage.setItem('geminosTasksV2',JSON.stringify(marked))}catch{el('saveMsg').textContent='Browser storage unavailable. Use the workbook to save progress.'}}
el('tasks').append(item)
})
if(p.copy){
let draft=c.querySelector('.draft'),str=p.copy.replace(' · ','\n\n')
draft.querySelector('h3').textContent=p.id===13?'Optional opening · Review before use':'Suggested wording · Review before use'
draft.querySelector('p').textContent=str;cp(el('copy'),str)
}else{
first.parentElement.querySelector('#tasks').nextElementSibling.insertAdjacentHTML('afterend','<p class="path">'+(p.level==='P2'?'Check access first. No copy or URL change recommended.':'Use the verified author’s name. Do not invent a writer, medical reviewer or qualification.')+'</p>')
}
const sources=document.createElement('div')
sources.innerHTML='<h3>Sources and instructions</h3>'+links.map(([name,use,url])=>'<a href="'+esc(url)+'" target="_blank" rel="noopener">'+esc(name)+' ↗</a>').join(' &nbsp; · &nbsp; ')
c.append(sources)
let n=document.createElement('div');n.className='bar'
n.innerHTML='<button id="workCopy">Copy full checklist</button><button id="nextPage">Next page →</button>'
c.append(n)
cp(el('workCopy'),[p.page,p.url,evidenceRows.find(r=>r[0]===p.id).slice(1,3).join(' · '),a[0],a[1],'Find “'+p.find+'”',...steps.map((t,i)=>(i+1)+'. '+t),p.copy?'Draft for review\n'+p.copy.replace(' · ','\n\n'):'','Verify\n'+p.test,...links.map(r=>r[2])].filter(Boolean).join('\n\n'))
el('nextPage').onclick=()=>{let buttons=Array.from(el('list').children);buttons[(buttons.findIndex(b=>b.classList.contains('chosen'))+1)%buttons.length].click();c.scrollIntoView({block:'start'})}
}
document.querySelectorAll('[data-start]').forEach(b=>b.onclick=()=>{el('search').value='';el('filter').value='P0';active=pages.find(p=>p.id===+b.dataset.start);draw();el('card').scrollIntoView()})

