const evidenceRows=__EVIDENCE__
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

