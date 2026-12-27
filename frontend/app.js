window.addEventListener('dragover',e=>e.preventDefault());
window.addEventListener('drop',e=>e.preventDefault());
const $=s=>document.querySelector(s), view=$('#view');
const api=async(u,o={})=>{const r=await fetch(u,o);const d=await r.json().catch(()=>({}));if(!r.ok)throw new Error(d.detail||d.error||r.status);return d};
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const status=t=>{$('#status').textContent=t;setTimeout(()=>{if($('#status').textContent===t)$('#status').textContent=''},5000)};
const NAV=[['dashboard','🏠 Dashboard'],['create','➕ Create New Catalogue'],['library','📚 Catalogue Library'],
['products','🧰 Product Library'],['references','📖 Reference Catalogues'],['templates','🎨 Catalogue Templates'],
['images','🖼️ Image Library'],['ai','🤖 AI Learning & Knowledge'],['office','🛠️ Office Tools'],
['workspace','📄 Visual Page Workspace'],['history','🕘 Project History'],['settings','⚙️ Settings']];
let current='dashboard';
$('#nav').innerHTML=NAV.map(([k,l])=>`<button data-k="${k}">${l}</button>`).join('');
document.querySelectorAll('#nav button').forEach(b=>b.onclick=()=>go(b.dataset.k));
function go(k){current=k;document.querySelectorAll('#nav button').forEach(b=>b.classList.toggle('active',b.dataset.k===k));
 $('#pageTitle').textContent=NAV.find(n=>n[0]===k)[1].replace(/^\S+\s/,'');VIEWS[k]();}
function modal(html){$('#modalBox').innerHTML=html+'<p><button class="btn alt" onclick="closeModal()">Close</button></p>';$('#modal').classList.remove('hidden')}
function closeModal(){$('#modal').classList.add('hidden')}
const fmtBytes=b=>b>1048576?(b/1048576).toFixed(1)+' MB':Math.round(b/1024)+' KB';

const VIEWS={};
VIEWS.dashboard=async()=>{const d=await api('/api/dashboard');
 view.innerHTML=`<div class="hero"><h2>Office Studio</h2>
 <p>File upload koro → preview dekho → confirm koro → download.</p>
 <button class="btn" onclick="go('create')">➕ New Catalogue</button>
 <button class="btn alt" onclick="go('workspace')">📄 Visual Workspace</button>
 <button class="btn alt" onclick="go('office')">🛠️ Office Tools</button></div>
 <div class="cards">
 ${[['Reference catalogues',d.references],['Unique products',d.products],['Catalogue projects',d.projects],
    ['Generated documents',d.generated],['Product images',d.images],['Pending reviews',d.pending_review],
    ['Storage used',fmtBytes(d.storage_bytes)]].map(([l,n])=>`<div class="card"><div class="num">${n}</div><div class="lbl">${l}</div></div>`).join('')}
 </div>
 <div class="panel"><h3>Quick start</h3>
 <p class="muted">1) Upload a reference catalogue so the app learns your format & products. 2) Upload an Excel item list. 3) Review matches. 4) Generate the Word catalogue.</p>
 <button class="btn" onclick="go('references')">Upload reference catalogue</button>
 <button class="btn" onclick="go('create')">Create new catalogue</button>
 <button class="btn alt" onclick="sampleData()">Load sample medical products</button></div>
 <div class="grid2"><div class="panel"><h3>Recent projects</h3>${d.recent_projects.map(p=>`<p><b>${esc(p.name)}</b> <span class="muted">${p.status} · ${p.created_at.slice(0,10)}</span></p>`).join('')||'<p class="muted">None yet</p>'}</div>
 <div class="panel"><h3>Recently added products</h3>${d.recent_products.map(p=>`<p>${esc(p.name)} <span class="muted">${esc(p.category)}</span></p>`).join('')||'<p class="muted">None yet</p>'}</div></div>`};
async function sampleData(){await api('/api/sample-data',{method:'POST'});status('Sample products added');VIEWS.dashboard()}

VIEWS.references=async()=>{const refs=await api('/api/references');
 view.innerHTML=`<div class="panel"><h3>Teach the app from existing catalogues</h3>
 <p class="muted">DOCX, DOC, PDF, scanned PDF, JPG, PNG. Formatting, structure, products, specs and images are extracted into a reusable style profile + the Product Library. Originals are preserved.</p>
 <div class="drop" id="drop">📂 Drag & drop catalogue files here, or click to choose<input type="file" id="refFiles" multiple hidden accept=".docx,.doc,.pdf,.jpg,.jpeg,.png,.txt"></div>
 <div id="refResult"></div></div>
 <div class="panel"><h3>Saved reference catalogues (${refs.length})</h3>
 ${refs.map(r=>`<p><b>${esc(r.name)}</b> <span class="muted">${r.file_type} · ${r.product_count} products learned · font ${esc(r.style_profile.font||'')} · layout ${esc(r.style_profile.layout||'')}</span>
 <button class="btn small danger" onclick="delRef('${r.id}')">Delete profile</button></p>`).join('')||'<p class="muted">None yet</p>'}</div>`;
 const drop=$('#drop'),inp=$('#refFiles');
 drop.onclick=()=>inp.click();
 drop.ondragover=e=>{e.preventDefault();drop.classList.add('over')};
 drop.ondragleave=()=>drop.classList.remove('over');
 drop.ondrop=e=>{e.preventDefault();uploadRefs(e.dataTransfer.files)};
 inp.onchange=()=>uploadRefs(inp.files);};
async function uploadRefs(files){const list=[...files];
 if(!list.length)return;
 const out=list.map(f=>({file:f.name,pending:true}));
 const render=()=>{$('#refResult').innerHTML=out.map(r=>r.pending?
   `<p>⏳ <b>${esc(r.file)}</b> — process hochhe, opekkha koro…</p>`:
   r.error?`<p class="warn">⚠️ ${esc(r.file)}: ${esc(r.error)}</p>`:
   `<p class="ok">✅ <b>${esc(r.file)}</b> — learned ${r.products_detected} product(s)</p>`).join('')};
 render();
 for(let i=0;i<list.length;i++){status('Uploading: '+list[i].name);
  try{let job=null;
   for(let attempt=0;attempt<12&&!job;attempt++){
    try{const fd=new FormData();fd.append('files',list[i]);
     const d=await api('/api/references/upload',{method:'POST',body:fd});
     job=d.jobs[0]}catch(e){
     out[i]={file:list[i].name,pending:true};render();
     status('⚠️ Server busy, abar chesta hochhe… ('+(attempt+1)+')');
     await new Promise(r=>setTimeout(r,8000))}}
   if(!job)throw new Error('Server-e pouchano jachhe na, pore abar try koro');
   if(job.status==='error'){out[i]=job.result;render();continue}
   while(true){await new Promise(r=>setTimeout(r,3000));
    try{const j=await api('/api/jobs/'+job.id);
     if(j.status==='done'||j.status==='error'){out[i]=j.result;break}}
    catch(e){/* server busy/restarting — keep waiting */}}
  }catch(e){out[i]={file:list[i].name,error:e.message}}
  render();autoBackup()}
 status('Shob catalogue upload complete');autoBackup();setTimeout(VIEWS.references,3000)}
async function delRef(id){if(confirm('Delete this reference profile? Learned products stay.')){await api('/api/references/'+id,{method:'DELETE'});VIEWS.references()}}

let excelState=null;
VIEWS.create=async()=>{const t=await api('/api/templates');
 view.innerHTML=`<div class="panel"><h3>1 · Catalogue details</h3>
 <label>Catalogue name</label><input id="catName" placeholder="e.g. Hospital Equipment Catalogue 2026">
 <label>Design</label><select id="catTemplate">${t.builtin.map(x=>`<option value="${x.id}">${esc(x.name)}</option>`).join('')}</select>
 <label>Or follow a reference catalogue style</label><select id="catRef"><option value="">— none —</option>
 ${t.references.map(r=>`<option value="${r.id}">${esc(r.name)}</option>`).join('')}</select></div>
 <div class="panel"><h3>2 · Upload Excel item list (.xlsx)</h3>
 <p class="muted">Any column arrangement — you'll map columns next. Or skip Excel and add items manually after creating.</p>
 <div class="drop" id="xlDrop">📂 Excel file drag & drop koro (multiple-o hobe), ba click kore choose koro<input type="file" id="xlFile" multiple hidden accept=".xlsx,.xls,.csv"></div><div id="xlArea"></div>
 <button class="btn" id="createBtn">Create project & match products</button></div>`;
 const xlDrop=$('#xlDrop');xlDrop.onclick=()=>$('#xlFile').click();
 xlDrop.ondragover=e=>{e.preventDefault();xlDrop.classList.add('over')};
 xlDrop.ondragleave=()=>xlDrop.classList.remove('over');
 xlDrop.ondrop=e=>{e.preventDefault();xlDrop.classList.remove('over');handleExcelFiles(e.dataTransfer.files)};
 $('#xlFile').onchange=e=>handleExcelFiles(e.target.files);
 async function handleExcelFiles(fileList){const files=[...fileList];if(!files.length)return;
  window._extraExcels=[];window._excelSources=[];
  for(let i=1;i<files.length;i++){const fd=new FormData();fd.append('file',files[i]);
   try{const pv=await api('/api/excel/preview',{method:'POST',body:fd});
    Object.keys(pv.sheets).forEach(sn=>window._excelSources.push(
     {excel_path:pv.excel_path,sheet:sn,mapping:pv.sheets[sn].suggested_mapping,
      label:files[i].name+' › '+sn,rows:pv.sheets[sn].total_rows}))}catch(e){}}
  const fd=new FormData();fd.append('file',files[0]);
  status('Reading Excel…');excelState=await api('/api/excel/preview',{method:'POST',body:fd});
  const sheetNames=Object.keys(excelState.sheets),sh=excelState.sheets[sheetNames[0]];
  excelState.sheet=sheetNames[0];
  const fields=['name','quantity','unit','specs','brand','model','category','origin'];
  $('#xlArea').innerHTML=`<p class="ok">✅ ${files.length} ta Excel file neya hoyeche${files.length>1?' — shob file-er item ek catalogue-e asbe':''}</p><p>Sheet: <select id="sheetSel">${sheetNames.map(s=>`<option>${esc(s)}</option>`).join('')}</select>
   · ${sh.total_rows} item rows detected</p><h4>Column mapping</h4>
   ${fields.map(f=>`<label>${f}</label><select data-field="${f}"><option value="">— not present —</option>
     ${sh.headers.map((h,i)=>`<option value="${i}" ${sh.suggested_mapping[f]===i?'selected':''}>${esc(h||('Column '+(i+1)))}</option>`).join('')}</select>`).join('')}
   <h4>Preview</h4><div style="overflow:auto"><table><tr>${sh.headers.map(h=>`<th>${esc(h)}</th>`).join('')}</tr>
   ${sh.rows.slice(0,8).map(r=>`<tr>${r.map(c=>`<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</table></div>`;
  Object.keys(excelState.sheets).forEach(sn=>window._excelSources.unshift(
   {excel_path:excelState.excel_path,sheet:sn,mapping:excelState.sheets[sn].suggested_mapping,
    label:files[0].name+' › '+sn,rows:excelState.sheets[sn].total_rows}));
  $('#xlArea').innerHTML+=`<h4>Sheet group select koro</h4>
   ${window._excelSources.map((src,i)=>`<label style="display:block">
    <input type="checkbox" class="sheetChk" value="${i}" checked style="width:auto">
    📑 ${esc(src.label)} <span class="muted">(${src.rows} item)</span></label>`).join('')}
   <label style="display:block;margin-top:8px"><input type="radio" name="sheetMode" value="group" checked style="width:auto">
    Ek catalogue, sheet onujayi <b>group</b> kore</label>
   <label style="display:block"><input type="radio" name="sheetMode" value="separate" style="width:auto">
    Prottek sheet-er jonno <b>alada catalogue</b></label>`;
  $('#sheetSel').onchange=ev=>{excelState.sheet=ev.target.value}};
 $('#createBtn').onclick=async()=>{const name=$('#catName').value.trim()||'Untitled Catalogue';
  const checked=[...document.querySelectorAll('.sheetChk:checked')].map(c=>window._excelSources[+c.value]);
  const mode=document.querySelector('input[name=sheetMode]:checked')?.value||'group';
  if(checked.length&&mode==='separate'){
   status(checked.length+' ta catalogue banachhi (sheet onujayi)…');let first=null;
   for(const src of checked){
    const p=await api('/api/projects',{method:'POST',headers:{'Content-Type':'application/json'},
     body:JSON.stringify({name:name+' — '+src.sheet,excel_path:src.excel_path,filename:src.label,
      sheet:src.sheet,mapping:src.mapping,extra_excels:[],
      reference_id:$('#catRef').value,template:$('#catTemplate').value})});
    if(!first)first=p}
   status(checked.length+' ta catalogue toiri — Catalogue Library-te shob ache');
   openProject(first.id);return}
  if(checked.length){
   window._extraExcels=checked.slice(1).map(src=>({...src,group:true}));
   excelState.excel_path=checked[0].excel_path;excelState.sheet=checked[0].sheet;
   excelState.filename=checked[0].label;
   window._groupFirst=true}
  let mapping={};document.querySelectorAll('[data-field]').forEach(s=>{if(s.value!=='')mapping[s.dataset.field]=+s.value});
  if(checked.length) mapping=checked[0].mapping;
  status('Identifying products & searching saved knowledge…');
  const p=await api('/api/projects',{method:'POST',headers:{'Content-Type':'application/json'},
   body:JSON.stringify({name,excel_path:excelState?.excel_path||'',filename:excelState?.filename||'',
    sheet:excelState?.sheet||'',mapping,extra_excels:window._extraExcels||[],group_by_sheet:!!window._groupFirst,reference_id:$('#catRef').value,template:$('#catTemplate').value})});
  openProject(p.id)};};

async function openProject(pid){const p=await api('/api/projects/'+pid);window._proj=p;
 $('#pageTitle').textContent=p.name;
 view.innerHTML=`<div class="panel"><h3>Review items (${p.items.length})</h3>
 <p class="muted">Match levels show how confidently each item was found in your saved knowledge. Edit anything, replace images, then generate. Project edits don't change the master Product Library until you save them there.</p>
 <div class="toolbar"><button class="btn" onclick="genCat('${p.id}')">⚙️ Generate Word catalogue</button>
 <button class="btn alt" onclick="saveLib('${p.id}')">💾 Save approved products to library</button>
 <button class="btn alt" onclick="addItem('${p.id}')">➕ Add item</button>
 <button class="btn alt" onclick="go('library')">← Catalogue Library</button></div>
 <div id="genResult">${p.documents.map(d=>`<p>📄 <a href="/api/documents/${d.id}/download">${esc(d.filename)}</a> <span class="muted">${d.created_at.slice(0,16)} · QA: ${d.qa.products_expected} products, ${d.qa.images_embedded} images, missing: ${(d.qa.missing_products||[]).join(', ')||'none'}</span></p>`).join('')}</div></div>
 ${(setTimeout(()=>restoreAutosave(p.id),50),'')}${p.items.map((it,i)=>`<div class="panel" id="item-${it.id}">
  <b>${i+1}. ${esc(it.name)}</b> <span class="badge b-${it.match_level}">${it.match_level} ${it.match_score?Math.round(it.match_score*100)+'%':''}</span>
  ${it.needs_review?'<span class="warn">needs review</span>':''}
  <div class="grid2"><div>
  <label>Name</label><input id="n-${it.id}" value="${esc(it.name)}">
  <label>Category</label><input id="c-${it.id}" value="${esc(it.category)}">
  <label>Brand / Model</label><input id="b-${it.id}" value="${esc(it.brand)}" placeholder="Brand"><input id="m-${it.id}" value="${esc(it.model)}" placeholder="Model">
  <label>Quantity / Unit</label><input id="q-${it.id}" value="${esc(it.quantity)}"><input id="u-${it.id}" value="${esc(it.unit)}">
  </div><div>
  <label>Description</label><textarea id="d-${it.id}" rows="5">${esc(it.description)}</textarea>
  <label>Specifications (one per line: Key: Value)</label>
  <textarea id="s-${it.id}" rows="5">${esc(it.specs.map(s=>s.key+': '+s.value).join('\n'))}</textarea>
  ${it.image_id?`<img src="/api/images/${it.image_id}/file" style="height:90px;object-fit:contain">`:'<p class="muted">No image matched</p>'}
  </div></div>
  <button class="btn small" onclick="saveItem('${p.id}','${it.id}')">Save item</button>
  <button class="btn small alt" onclick="describeItem('${p.id}','${it.id}')">🤖 Draft description</button>
  <button class="btn small alt" onclick="aiImprove('${p.id}','${it.id}')">✨ AI diye sajao</button>
  <button class="btn small alt" onclick="moveItem('${p.id}','${it.id}',-1)">↑</button>
  <button class="btn small alt" onclick="moveItem('${p.id}','${it.id}',1)">↓</button>
  <button class="btn small alt" onclick="onlineSearch('${p.id}','${it.id}')">🌐 Online khujo</button>
  <button class="btn small danger" onclick="delItem('${p.id}','${it.id}')">Remove</button>
  <div id="online-${it.id}"></div></div>`).join('')}`;}
/*restore hook*/
async function saveItem(pid,iid){const specs=$('#s-'+iid).value.split('\n').filter(Boolean).map(l=>{const[i,...r]=l.split(':');return{key:i.trim(),value:r.join(':').trim()}});
 await api(`/api/projects/${pid}/items/${iid}`,{method:'PUT',headers:{'Content-Type':'application/json'},
 body:JSON.stringify({name:$('#n-'+iid).value,category:$('#c-'+iid).value,brand:$('#b-'+iid).value,model:$('#m-'+iid).value,
 quantity:$('#q-'+iid).value,unit:$('#u-'+iid).value,description:$('#d-'+iid).value,specs})});status('Item saved')}
async function describeItem(pid,iid){status('AI description likhche…');
 try{const t=await aiBrowser('Write a professional 2-3 sentence catalogue description. Never invent specs, brands or models. Product: '+
  $('#n-'+iid).value+'\nSpecs:\n'+$('#s-'+iid).value);
  $('#d-'+iid).value=t;await saveItem(pid,iid);status('🤖 AI description save hoyeche');return}catch(e){}
 const d=await api(`/api/projects/${pid}/items/${iid}/describe`,{method:'POST'});
 $('#d-'+iid).value=d.description;status('Draft ready — '+d.source)}
async function delItem(pid,iid){await api(`/api/projects/${pid}/items/${iid}`,{method:'DELETE'});openProject(pid)}
async function addItem(pid){const name=prompt('Product name');if(!name)return;
 await api(`/api/projects/${pid}/items`,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name})});openProject(pid)}
async function moveItem(pid,iid,dir){const ids=window._proj.items.map(i=>i.id),i=ids.indexOf(iid),j=i+dir;
 if(j<0||j>=ids.length)return;[ids[i],ids[j]]=[ids[j],ids[i]];
 await api(`/api/projects/${pid}/reorder`,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({item_ids:ids})});openProject(pid)}
async function genCat(pid){status('Building Word document & checking formatting…');
 const d=await api(`/api/projects/${pid}/generate`,{method:'POST'});
 $('#genResult').innerHTML=`<p class="ok">✅ Generated <a href="${d.download}"><b>${esc(d.filename)}</b></a> — QA: ${d.qa.products_expected} products, ${d.qa.tables} tables, ${d.qa.images_embedded} images embedded, missing: ${d.qa.missing_products.join(', ')||'none'}, ${fmtBytes(d.qa.file_size)}</p>`;
 status('Catalogue generated')}
async function saveLib(pid){const d=await api(`/api/projects/${pid}/save-to-library`,{method:'POST'});
 status(`Saved ${d.count} products to the permanent library`)}

VIEWS.library=async()=>{const ps=await api('/api/projects');const gens=await api('/api/generated');window._gens=gens;
 view.innerHTML=`<div class="panel"><h3>✅ Final Catalogues — Complete (${gens.length})</h3>
 ${gens.map(g=>`<p><b>${esc(g.filename)}</b> <span class="badge b-exact">✅ Complete</span>
 <span class="muted">${esc(g.project_name||'')} · ${g.created_at.slice(0,16)}</span>
 <a class="btn small" href="/api/documents/${g.id}/download">⬇ Download</a></p>`).join('')||'<p class="muted">No final catalogue yet — generate one and it will appear here.</p>'}</div>
 <div class="panel"><h3>Catalogue Library (${ps.length})</h3>
 ${ps.map(p=>`<p><b>${esc(p.name)}</b> <span class="muted">${p.item_count} items · ${p.status} · ${p.created_at.slice(0,10)}</span>
 <button class="btn small" onclick="openProject('${p.id}')">Open / edit</button>
 ${p.documents[0]?`<a class="btn small alt" href="/api/documents/${p.documents[0].id}/download">Download DOCX</a>`:''}
 <button class="btn small alt" onclick="dupProj('${p.id}')">Duplicate</button>
 <button class="btn small alt" onclick="renameProj('${p.id}','${esc(p.name)}')">Rename</button>
 <button class="btn small danger" onclick="delProj('${p.id}')">Delete</button></p>`).join('')||'<p class="muted">No catalogues yet — create your first.</p>'}</div>`};
async function dupProj(id){await api(`/api/projects/${id}/duplicate`,{method:'POST'});VIEWS.library()}
async function delProj(id){if(confirm('Delete this catalogue project? Library products are kept.')){await api('/api/projects/'+id,{method:'DELETE'});VIEWS.library()}}
async function renameProj(id,old){const name=prompt('New name',old);if(name){await api('/api/projects/'+id,{method:'PUT',headers:{'Content-Type':'application/json'},body:JSON.stringify({name})});VIEWS.library()}}

VIEWS.products=async()=>{view.innerHTML=`<div class="panel"><input id="pq" placeholder="🔍 Search products, e.g. monitor">
 <button class="btn" onclick="loadProducts()">Search</button> <button class="btn alt" onclick="newProduct()">➕ Add product</button>
 <div id="plist"></div></div>`;loadProducts()};
async function loadProducts(){const q=$('#pq')?.value||'';const ps=await api('/api/products?q='+encodeURIComponent(q));
 $('#plist').innerHTML=ps.map(p=>`<div class="panel"><b>${esc(p.name)}</b> ${p.verified?'<span class="badge b-exact">verified</span>':'<span class="badge b-possible">unverified</span>'}
 <span class="muted">${esc(p.category)} ${esc(p.brand)} ${esc(p.model)}</span>
 <p>${esc(p.description)}</p>
 ${p.specs.length?`<table>${p.specs.map(s=>`<tr><td><b>${esc(s.key)}</b></td><td>${esc(s.value)}</td></tr>`).join('')}</table>`:''}
 <p class="muted">Aliases: ${esc(p.aliases.join(', ')||'—')} · In catalogues: ${esc(p.catalogues.map(c=>c.name).join(', ')||'—')} · Source: ${esc(p.source)}</p>
 ${p.images.map(im=>`<img src="/api/images/${im.id}/file" style="height:80px;object-fit:contain">`).join('')}
 <p><button class="btn small alt" onclick="productVersions('${p.id}')">Version history</button>
 <button class="btn small alt" onclick="verifyProduct('${p.id}')">Mark verified</button>
 <button class="btn small danger" onclick="delProduct('${p.id}')">Delete</button></p></div>`).join('')||'<p class="muted">No products found.</p>'}
async function newProduct(){const name=prompt('Product name');if(!name)return;
 const description=prompt('Description (optional)')||'';
 await api('/api/products',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name,description,verified:1})});loadProducts()}
async function delProduct(id){if(confirm('Delete product from library?')){await api('/api/products/'+id,{method:'DELETE'});loadProducts()}}
async function verifyProduct(id){const ps=await api('/api/products');const p=ps.find(x=>x.id===id);
 await api('/api/products/'+id,{method:'PUT',headers:{'Content-Type':'application/json'},body:JSON.stringify({...p,verified:1})});loadProducts()}
async function productVersions(id){const v=await api(`/api/products/${id}/versions`);
 modal('<h3>Version history</h3>'+v.map(x=>`<p><b>v${x.version}</b> ${esc(x.note)} <span class="muted">${x.created_at}</span></p>`).join(''))}

VIEWS.templates=async()=>{const t=await api('/api/templates');
 view.innerHTML=`<div class="hero"><h2>Office Studio</h2>
 <p>File upload koro → preview dekho → confirm koro → download.</p>
 <button class="btn" onclick="go('create')">➕ New Catalogue</button>
 <button class="btn alt" onclick="go('workspace')">📄 Visual Workspace</button>
 <button class="btn alt" onclick="go('office')">🛠️ Office Tools</button></div>
 <div class="cards">${t.builtin.map(x=>`<div class="card"><b>${esc(x.name)}</b><p class="muted">Layout: ${x.layout}<br>Font: ${x.font}<br>Orientation: ${x.orientation}</p></div>`).join('')}
 ${t.references.map(r=>`<div class="card"><b>${esc(r.name)}</b><p class="muted">Learned style profile<br>Font: ${esc(r.profile.font||'')} · Layout: ${esc(r.profile.layout||'')}<br>${r.profile.products_detected||0} products learned</p></div>`).join('')}</div>
 <p class="muted">Choose a design or reference style when creating a catalogue. Reference styles reuse the learned fonts, margins, colours and layout.</p>`};

VIEWS.images=async()=>{const imgs=await api('/api/images');
 view.innerHTML=`<div class="panel"><h3>Image Library (${imgs.length})</h3>
 <input type="file" id="imgUp" accept="image/*"><div class="img-grid">
 ${imgs.map(im=>`<div class="card"><img src="/api/images/${im.id}/file"><p><b>${esc(im.filename)}</b><br>
 <span class="muted">${im.width}×${im.height} · ${esc(im.product_name||'unassigned')} · ${esc(im.source||'')}</span></p>
 <button class="btn small danger" onclick="delImage('${im.id}')">Remove</button></div>`).join('')}</div></div>`;
 $('#imgUp').onchange=async e=>{const fd=new FormData();fd.append('file',e.target.files[0]);
  await api('/api/images/upload',{method:'POST',body:fd});VIEWS.images()}};
async function delImage(id){await api('/api/images/'+id,{method:'DELETE'});VIEWS.images()}

VIEWS.ai=async()=>{const cfg=await api('/api/ai');const d=await api('/api/dashboard');
 view.innerHTML=`<div class="panel"><h3>Knowledge base</h3><p>${d.products} products · ${d.references} reference catalogues · ${d.pending_review} awaiting verification. The more approved catalogues you save, the more the app reuses automatically.</p></div>
 <div class="panel"><h3>🤖 AI (free, key lagbe na)</h3>
 <p class="muted">AI description apnar browser thekei free LLM diye chole — kono key bosate hobe na, kichu set korte hobe na. AI kokhono spec/brand/model baniye bosabe na. Kaj autosave hoye thake.</p>
 <button class="btn" onclick="testAI()">AI test koro</button> <span id="aiMsg"></span></div>`};
async function saveAI(){await api('/api/ai',{method:'PUT',headers:{'Content-Type':'application/json'},
 body:JSON.stringify({provider:$('#aiProv').value,base_url:$('#aiUrl').value,model:$('#aiModel').value,
 api_key:$('#aiKey').value,enabled:$('#aiOn').checked?1:0})});status('AI settings saved')}
async function testAI(){$('#aiMsg').textContent='Testing…';
 try{const t=await aiBrowser('Reply with exactly: AI ready');$('#aiMsg').textContent='✅ '+t.slice(0,60)}
 catch(e){$('#aiMsg').textContent='⚠️ Free LLM ekhon busy, ektu pore abar try korun'}}

VIEWS.history=async()=>{const h=await api('/api/history');const ps=await api('/api/projects');
 view.innerHTML=`<div class="panel"><h3>Projects</h3>${ps.map(p=>`<p><b>${esc(p.name)}</b> <span class="muted">${p.status} · created ${p.created_at.slice(0,16)} · Excel: ${esc(p.excel_filename||'manual')}</span> <button class="btn small" onclick="openProject('${p.id}')">Reopen</button></p>`).join('')||'<p class="muted">None</p>'}</div>
 <div class="panel"><h3>Activity</h3>${h.map(x=>`<p><span class="muted">${x.created_at.slice(0,16)}</span> ${esc(x.action)} — ${esc(x.detail)}</p>`).join('')}</div>`};

VIEWS.settings=async()=>{view.innerHTML=`<div class="panel"><h3>Settings & data</h3>
 <p class="muted">Database and files are stored locally in the app's <b>data</b> folder. Back up regularly.</p>
 <a class="btn" href="/api/backup" style="text-decoration:none">⬇️ Download full backup (ZIP)</a>
 <p class="muted">Restore: unzip the backup into the data folder while the app is stopped. Upload limit 100 MB per file. Macros in uploaded documents are never executed.</p></div>
 <div class="panel"><h3>Honest capability notes</h3><ul>
 <li>DOCX/PDF reference learning extracts real formatting, products, specs and images; layout recreation is close, not pixel-identical.</li>
 <li>Specifications are never invented — unknown specs are marked "to be confirmed".</li>
 <li>Bangla OCR needs Tesseract with the <b>ben</b> language pack; English OCR works out of the box.</li>
 <li>Word page reordering is done on the rendered PDF (Word pages flow); originals are always preserved.</li></ul></div>`};

/* ---------- Office Tools ---------- */
VIEWS.office=async()=>{const tools=await api('/api/office/tools');window._tools=tools;
 const cats=[...new Set(tools.map(t=>t.category))];
 view.innerHTML=`<div class="panel"><h3>🛠️ Office Tools (${tools.length} tools)</h3>
 <p class="muted">Upload files, pick a tool — or drop a file below and we'll suggest compatible tools. Multiple files = batch processing; failures are reported, never skipped silently.</p>
 <input id="toolSearch" placeholder="🔍 Search tools, e.g. pdf to word, ocr, compress">
 <div class="toolbar" id="toolTabs">${['All','Organize','Convert','Edit','Security','AI','Image','Excel','Word','Create']
   .map((c,i)=>`<button class="btn small ${i?'alt':''}" onclick="filterTools('${c}',this)">${c}</button>`).join('')}</div>
 <h4>⭐ Popular tools</h4><div class="tool-grid">
 ${['Split PDF','Merge PDFs','Compress PDF','PDF to Word','Word to PDF','OCR PDF to Text','Sign PDF','Redact / Blacken PDF']
   .filter(n=>tools.some(t=>t.name===n)).map(n=>{const t=tools.find(x=>x.name===n);
   return `<div class="tool" onclick="openTool('${esc(t.name)}')"><b>${toolIcon(t)} ${esc(t.name)}</b><small>${esc(t.description)}</small></div>`}).join('')}
 </div></div>
 <div id="toolList">${cats.map(c=>`<h3 class="cat-title">${c}</h3><div class="tool-grid">
  ${tools.filter(t=>t.category===c).map(t=>`<div class="tool" onclick="openTool('${esc(t.name)}')"><b>${toolIcon(t)} ${esc(t.name)}</b><small>${esc(t.description)}</small></div>`).join('')}</div>`).join('')}</div>`;
 $('#toolSearch').oninput=e=>{const q=e.target.value.toLowerCase();
  document.querySelectorAll('.tool').forEach(el=>el.style.display=el.textContent.toLowerCase().includes(q)?'':'none')}};
const MANUAL_TOOLS=['Split PDF','Merge PDFs','Rotate PDF Pages','Delete PDF Pages','Extract PDF Pages','Reorder PDF Pages'];
function openTool(name){const t=window._tools.find(x=>x.name===name);
 modal(`<h3>${esc(t.name)}</h3><p class="muted">${esc(t.description)}</p>
 ${MANUAL_TOOLS.includes(t.name)?`<div class="panel" style="background:#fff7e6"><b>✋ Manual mode recommended:</b>
  ei kajta Visual Page Workspace-e page dekhe dekhe select/drag/rotate kore kora jay — direct split hobe na.
  <button class="btn small" onclick="closeModal();go('workspace')">📄 Manual Workspace khulo</button></div>`:''}
 <h4>Step 1 · File upload kore age dekho</h4>
 <label>Files (multiple = batch)</label><input type="file" id="toolFiles" multiple ${t.accept?`accept="${t.accept}"`:''}>
 <div id="toolPreview"><p class="muted">File select korlei ekhane preview dekhabe — process shuru hobe na.</p></div>
 <h4>Step 2 · Option thik koro</h4>
 ${t.options.map(o=>`<label>${esc(o)}</label><input data-opt="${esc(o)}">`).join('')||'<p class="muted">Kono option nai</p>'}
 <h4>Step 3 · Confirm kore process koro</h4>
 <label><input type="checkbox" id="toolConfirm" style="width:auto"> Ami preview dekhechi, ekhon process koro</label><br>
 <button class="btn" id="toolRunBtn" disabled onclick="runTool('${esc(t.name)}')">▶ Confirm & Process</button>
 <div id="toolResult"></div>`);
 const inp=$('#toolFiles'),chk=$('#toolConfirm'),btn=$('#toolRunBtn');
 chk.onchange=()=>{btn.disabled=!chk.checked};
 inp.onchange=()=>previewToolFiles(inp.files)}
async function previewToolFiles(files){const box=$('#toolPreview');if(!files.length)return;
 box.innerHTML='<p>👀 Preview toiri hochhe…</p>';let html='';
 for(const f of files){const ext=f.name.split('.').pop().toLowerCase();
  if(['jpg','jpeg','png','webp','bmp','gif'].includes(ext)){
   html+=`<div class="card"><img src="${URL.createObjectURL(f)}" style="max-width:100%;max-height:320px;object-fit:contain">
   <p><b>${esc(f.name)}</b> <span class="muted">${fmtBytes(f.size)}</span></p></div>`;}
  else if(['pdf','docx','doc','xlsx','xls','pptx'].includes(ext)){
   try{const fd=new FormData();fd.append('files',f);
    const d=await api('/api/workspace/upload',{method:'POST',body:fd});const up=d.files[0];
    if(up.error)html+=`<p class="warn">${esc(f.name)}: ${esc(up.error)}</p>`;
    else html+=`<p><b>${esc(f.name)}</b> — ${up.pages.length} page. Niche shob page dekho, tarpor confirm koro:</p>
     <div class="thumbs">${up.pages.map(pg=>`<div class="thumb"><img src="${pg.thumb}">
     <small>Page ${pg.page} · ${pg.orientation}</small></div>`).join('')}</div>`;
   }catch(e){html+=`<p class="warn">Preview hoyni: ${esc(e.message)}</p>`}}
  else if(['txt','csv','md'].includes(ext)){
   const text=(await f.text()).slice(0,3000);
   html+=`<p><b>${esc(f.name)}</b></p><pre>${esc(text)}</pre>`;}
  else html+=`<p>📄 <b>${esc(f.name)}</b> <span class="muted">${fmtBytes(f.size)} — ei format-er visual preview nai, tobu confirm chara process hobe na.</span></p>`;}
 box.innerHTML=html}
async function runTool(name){const fd=new FormData();fd.append('tool',name);
 const opts={};document.querySelectorAll('[data-opt]').forEach(i=>{if(i.value)opts[i.dataset.opt]=i.value});
 fd.append('options',JSON.stringify(opts));
 [...$('#toolFiles').files].forEach(f=>fd.append('files',f));
 $('#toolResult').innerHTML='<p>⏳ Processing…</p>';
 if(name==='AI Summarizer'||name==='AI Translate'){
  try{let text=opts.text||'';
   if(!text&&$('#toolFiles').files.length){const fd2=new FormData();
    fd2.append('tool','PDF to Text');fd2.append('options','{}');
    [...$('#toolFiles').files].forEach(f=>fd2.append('files',f));
    const ex=await api('/api/office/run',{method:'POST',body:fd2});text=ex.text||''}
   if(!text)throw new Error('File ba text dao');
   const prompt=name==='AI Summarizer'
    ?'Summarize in clear bullet points, keep key numbers/names:\n\n'+text.slice(0,1500)
    :'Translate to '+(opts.language||'Bangla')+', keep numbers/formatting:\n\n'+text.slice(0,1500);
   const out=await aiBrowser(prompt);
   const blob=new Blob([out],{type:'text/plain'});
   $('#toolResult').innerHTML=`<p class="ok">✅ AI done (free, browser theke)</p>
    <p>⬇️ <a href="${URL.createObjectURL(blob)}" download="${name}.txt">${name}.txt</a></p><pre>${esc(out)}</pre>`;
   return}catch(e){$('#toolResult').innerHTML=`<p class="warn">⚠️ ${esc(e.message)}</p>`;return}}
 try{const d=await api('/api/office/run',{method:'POST',body:fd});
  $('#toolResult').innerHTML=`<p class="ok">✅ ${esc(d.message)}</p>
  ${d.outputs.map(o=>`<p>⬇️ <a href="${o.download}">${esc(o.filename)}</a>
   ${/\.(pdf|jpg|jpeg|png)$/i.test(o.filename)?`<button class="btn small alt" onclick="previewOutput('${o.download}','${esc(o.filename)}')">👀 Result dekho</button>`:''}</p>`).join('')}
  <div id="outPreview"></div>
  ${d.text?`<pre>${esc(d.text)}</pre>`:''}`;
 }catch(e){$('#toolResult').innerHTML=`<p class="warn">⚠️ ${esc(e.message)}</p>`}}

/* ---------- Visual Page Workspace ---------- */
let WS={pages:[],selected:new Set(),undo:[],redo:[],zoom:1,current:0};
function wsSnapshot(){WS.undo.push(JSON.stringify(WS.pages));WS.redo=[]}
VIEWS.workspace=async()=>{
 view.innerHTML=`<div class="panel"><h3>📄 Visual Page Workspace</h3>
 <p class="muted">Upload PDF(s), Word/Excel/PowerPoint (rendered to pages), or images. See every real page, select, drag to reorder, rotate, delete, duplicate, extract, split into named groups, merge across documents — then export exactly what you see. Originals are preserved.</p>
 <div class="drop" id="wsDrop">📂 Drop documents here or click<input type="file" id="wsFiles" multiple hidden accept=".pdf,.docx,.doc,.xlsx,.pptx,.jpg,.jpeg,.png,.webp,.bmp"></div>
 <div id="wsMsg"></div></div><div id="wsArea"></div>`;
 const drop=$('#wsDrop'),inp=$('#wsFiles');drop.onclick=()=>inp.click();
 drop.ondragover=e=>{e.preventDefault();drop.classList.add('over')};drop.ondragleave=()=>drop.classList.remove('over');
 drop.ondrop=e=>{e.preventDefault();wsUpload(e.dataTransfer.files)};inp.onchange=()=>wsUpload(inp.files)};
async function wsUpload(files){status('Rendering page thumbnails…');const fd=new FormData();
 [...files].forEach(f=>fd.append('files',f));
 const d=await api('/api/workspace/upload',{method:'POST',body:fd});
 WS.pages=[];WS.selected.clear();WS.undo=[];WS.redo=[];
 $('#wsMsg').innerHTML=d.files.map(f=>f.error?`<p class="warn">⚠️ ${esc(f.file)}: ${esc(f.error)}</p>`
   :`<p class="ok">✅ ${esc(f.file)} — ${f.pages.length} pages ${esc(f.note||'')}</p>`).join('');
 d.files.filter(f=>!f.error).forEach(f=>f.pages.forEach(p=>WS.pages.push(
   {file_id:f.file_id,file:f.file,page:p.page,thumb:p.thumb,preview:p.preview,
    orientation:p.orientation,rotation:0,key:f.file_id+'-'+p.page+'-'+Math.random()})));
 wsRender()}
function wsRender(){const area=$('#wsArea');if(!area)return;setTimeout(()=>{if(window.wsSplitPreview)wsSplitPreview();if(window.initEditor)initEditor()},50);
 const sel=[...WS.selected];
 area.innerHTML=`<div class="panel"><div class="toolbar">
 <button class="btn small alt" onclick="wsSelectAll(true)">Select all</button>
 <button class="btn small alt" onclick="wsSelectAll(false)">Deselect</button>
 <button class="btn small alt" onclick="wsRotate(90)">⟳ Rotate selected 90°</button>
 <button class="btn small alt" onclick="wsRotate(180)">Rotate 180°</button>
 <button class="btn small alt" onclick="wsDuplicate()">Duplicate selected</button>
 <button class="btn small danger" onclick="wsDelete()">Delete selected</button>
 <button class="btn small alt" onclick="wsUndo()">↩ Undo</button>
 <button class="btn small alt" onclick="wsRedo()">↪ Redo</button>
 <button class="btn small alt" onclick="WS.zoom=Math.min(2,WS.zoom+0.2);wsRender()">Zoom +</button>
 <button class="btn small alt" onclick="WS.zoom=Math.max(0.5,WS.zoom-0.2);wsRender()">Zoom −</button></div>
 <p><b>${WS.pages.length} pages</b> · selected: ${sel.length?sel.map(k=>WS.pages.findIndex(p=>p.key===k)+1).join(', '):'none'}
 · order: ${WS.pages.map(p=>p.page).join(', ')}</p>
 <div class="ws-layout"><div class="thumbs" style="grid-template-columns:repeat(auto-fill,minmax(${Math.round(130*WS.zoom)}px,1fr))">
 ${WS.pages.map((p,i)=>`<div class="thumb ${WS.selected.has(p.key)?'sel':''}" draggable="true"
   onclick="wsClick(event,'${p.key}',${i})" ondragstart="wsDrag(event,${i})" ondragover="event.preventDefault()" ondrop="wsDropPage(event,${i})">
   <img src="${p.thumb}" style="transform:rotate(${p.rotation}deg)">
   <small>Page ${i+1} (orig ${p.page}) · ${p.orientation}${p.rotation?' · '+p.rotation+'°':''}<br>${esc(p.file)}</small>
   <button class="btn small alt" onclick="event.stopPropagation();wsPreview(${i})">Preview</button></div>`).join('')}
 </div><div><h4>Preview</h4><div id="wsPreview">${WS.pages[WS.current]?
   `<div style="position:relative"><img id="editImg" class="preview-img" src="${WS.pages[WS.current].preview}">
    <canvas id="editCanvas" style="position:absolute;inset:0;width:100%;height:100%;cursor:crosshair;touch-action:none"></canvas></div>
    <p>Page ${WS.current+1} of ${WS.pages.length}
    <button class="btn small alt" onclick="wsPreview(${WS.current-1})">← Prev</button>
    <button class="btn small alt" onclick="wsPreview(${WS.current+1})">Next →</button>
    <button class="btn small alt" onclick="document.getElementById('wsPreview').requestFullscreen()">Full screen</button></p>`:'<p class="muted">No pages</p>'}
 </div>
 <h4>✏️ PDF Editor — page-er upor direct edit</h4>
 <div class="toolbar">
  ${[['text','T Text'],['draw','✏️ Draw'],['highlight','🖍 Highlight'],['rect','▭ Box'],['circle','◯ Circle'],
    ['line','╱ Line'],['arrow','➜ Arrow'],['sign','✍️ Sign'],['stamp','🔖 Stamp'],['image','🖼 Image'],['whiteout','⬜ Whiteout']]
    .map(([k,l])=>`<button class="btn small ${window._editTool===k?'':'alt'}" onclick="window._editTool='${k}';wsRender()">${l}</button>`).join('')}
  <input type="color" id="editColor" value="#ff0000" style="width:52px;padding:2px">
  <input type="number" id="editSize" value="16" style="width:70px" title="Text/line size">
 </div>
 <p class="muted">Tool select kore uporer preview page-e click/drag koro. Text tool-e click korle lekha chaibe.</p>
 <p id="annCount" class="muted"></p>
 <button class="btn small alt" onclick="undoAnn()">↩ Last edit undo</button>
 <button class="btn small alt" onclick="clearAnn()">Shob edit muche felo</button>
 <button class="btn" onclick="saveEdited()">💾 Edited PDF save koro</button>
 <div id="editResult"></div>
 <h4>Export</h4>
 <label>Output filename</label><input id="wsName" value="output.pdf">
 <button class="btn" onclick="wsExport(false)">Export all pages as shown</button>
 <button class="btn alt" onclick="wsExport(true)">Extract selected only</button>
 <h4>✂️ Split — kivabe split hobe select koro</h4>
 <label><input type="radio" name="splitMode" value="each1" style="width:auto" onchange="wsSplitPreview()"> Proti <b>1 page</b> alada PDF</label><br>
 <label><input type="radio" name="splitMode" value="everyN" style="width:auto" onchange="wsSplitPreview()"> Proti
  <input id="splitN" type="number" value="3" min="1" style="width:70px;display:inline" oninput="wsSplitPreview()"> page por por ekta PDF</label><br>
 <label><input type="radio" name="splitMode" value="selectedOne" style="width:auto" onchange="wsSplitPreview()"> Select kora page gula <b>ekta</b> PDF-e</label><br>
 <label><input type="radio" name="splitMode" value="selectedEach" style="width:auto" onchange="wsSplitPreview()"> Select kora page gula <b>protteke alada</b> PDF</label><br>
 <label><input type="radio" name="splitMode" value="afterSelected" style="width:auto" onchange="wsSplitPreview()"> Select kora page-er <b>pore</b> split (2 vag)</label><br>
 <label><input type="radio" name="splitMode" value="evenOdd" style="width:auto" onchange="wsSplitPreview()"> <b>Even / Odd</b> page alada alada (PDF24 style)</label><br>
 <label><input type="radio" name="splitMode" value="groups" checked style="width:auto" onchange="wsSplitPreview()"> Nijer group baniye split</label>
 <textarea id="wsGroups" rows="3" placeholder="Part 1: 1-3&#10;Part 2: 4-8" oninput="wsSplitPreview()"></textarea>
 <div id="splitPreview" class="panel" style="background:#f0f7ff"></div>
 <label><input type="checkbox" id="splitConfirm" style="width:auto" onchange="document.getElementById('splitBtn').disabled=!this.checked">
  Output preview dekhechi, ekhon split koro</label><br>
 <button class="btn" id="splitBtn" disabled onclick="wsSplit()">✂️ Confirm & Split</button>
 <div id="wsResult"></div></div></div></div>`}
function wsClick(e,key,i){WS.current=i;
 if(WS.selected.has(key))WS.selected.delete(key);else WS.selected.add(key);wsRender()}
function wsSelectAll(on){WS.selected=on?new Set(WS.pages.map(p=>p.key)):new Set();wsRender()}
let dragIdx=null;function wsDrag(e,i){dragIdx=i}
function wsDropPage(e,i){e.preventDefault();if(dragIdx===null||dragIdx===i)return;wsSnapshot();
 const[m]=WS.pages.splice(dragIdx,1);WS.pages.splice(i,0,m);dragIdx=null;wsRender()}
function wsRotate(deg){wsSnapshot();WS.pages.forEach(p=>{if(WS.selected.has(p.key))p.rotation=(p.rotation+deg)%360});wsRender()}
function wsDelete(){wsSnapshot();WS.pages=WS.pages.filter(p=>!WS.selected.has(p.key));WS.selected.clear();WS.current=0;wsRender()}
function wsDuplicate(){wsSnapshot();const out=[];
 WS.pages.forEach(p=>{out.push(p);if(WS.selected.has(p.key))out.push({...p,key:p.key+'-copy-'+Math.random()})});
 WS.pages=out;wsRender()}
function wsUndo(){if(!WS.undo.length)return;WS.redo.push(JSON.stringify(WS.pages));WS.pages=JSON.parse(WS.undo.pop());wsRender()}
function wsRedo(){if(!WS.redo.length)return;WS.undo.push(JSON.stringify(WS.pages));WS.pages=JSON.parse(WS.redo.pop());wsRender()}
function wsPreview(i){if(i<0||i>=WS.pages.length)return;WS.current=i;wsRender()}
async function wsExport(selectedOnly){const pages=(selectedOnly?WS.pages.filter(p=>WS.selected.has(p.key)):WS.pages)
  .map(p=>({file_id:p.file_id,page:p.page,rotation:p.rotation}));
 if(!pages.length){alert('No pages selected');return}
 status('Exporting PDF in displayed order…');
 const d=await api('/api/workspace/export',{method:'POST',headers:{'Content-Type':'application/json'},
  body:JSON.stringify({name:$('#wsName').value,pages})});
 $('#wsResult').innerHTML=`<p class="ok">✅ Exported ${d.pages} pages (verified: ${d.verified}) — <a href="${d.download}">${esc(d.filename)}</a></p>`}
function wsSplitGroups(){const mode=document.querySelector('input[name=splitMode]:checked')?.value||'groups';
 const P=i=>WS.pages[i]; const mk=(name,idxs)=>({name,pages:idxs.filter(i=>P(i)).map(i=>P(i))});
 if(mode==='each1')return WS.pages.map((p,i)=>mk('page-'+(i+1)+'.pdf',[i]));
 if(mode==='everyN'){const n=Math.max(1,+document.getElementById('splitN').value||1);const g=[];
  for(let i=0;i<WS.pages.length;i+=n)g.push(mk(`part-${g.length+1}_pages-${i+1}-${Math.min(i+n,WS.pages.length)}.pdf`,
   Array.from({length:Math.min(n,WS.pages.length-i)},(_,k)=>i+k)));return g}
 if(mode==='selectedOne'){const idx=WS.pages.map((p,i)=>WS.selected.has(p.key)?i:-1).filter(i=>i>=0);
  return idx.length?[mk('selected-pages.pdf',idx)]:[]}
 if(mode==='selectedEach')return WS.pages.map((p,i)=>WS.selected.has(p.key)?mk('page-'+(i+1)+'.pdf',[i]):null).filter(Boolean);
 if(mode==='afterSelected'){const idx=WS.pages.findIndex(p=>WS.selected.has(p.key));
  if(idx<0)return[];return[mk('part-1.pdf',Array.from({length:idx+1},(_,i)=>i)),
   mk('part-2.pdf',Array.from({length:WS.pages.length-idx-1},(_,i)=>idx+1+i))].filter(g=>g.pages.length)}
 if(mode==='evenOdd')return[mk('odd-pages.pdf',WS.pages.map((_,i)=>i).filter(i=>i%2===0)),
  mk('even-pages.pdf',WS.pages.map((_,i)=>i).filter(i=>i%2===1))].filter(g=>g.pages.length);
 const groups=[];
 for(const ln of document.getElementById('wsGroups').value.split('\n').filter(Boolean)){
  const[name,range]=ln.split(':');const idxs=[];
  (range||'').split(',').forEach(part=>{part=part.trim();
   if(part.includes('-')){const[a,b]=part.split('-').map(Number);
    for(let i=a;i<=b;i++)idxs.push(i-1)}else if(part)idxs.push(+part-1)});
  groups.push(mk((name||'part').trim()+'.pdf',idxs))}
 return groups.filter(g=>g.pages.length)}
function wsSplitPreview(){const box=document.getElementById('splitPreview');if(!box)return;
 const g=wsSplitGroups();
 box.innerHTML='<b>Output preview — '+g.length+' ta PDF hobe:</b>'+
  (g.length?g.map(x=>`<p>📄 <b>${esc(x.name)}</b> — ${x.pages.length} page (displayed page ${x.pages.map(p=>WS.pages.indexOf(p)+1).join(', ')})</p>`).join('')
  :'<p class="warn">Age page select koro ba group lekho.</p>')}
async function wsSplit(){const groups=wsSplitGroups().map(g=>({name:g.name,
  pages:g.pages.map(p=>({file_id:p.file_id,page:p.page,rotation:p.rotation}))}));
 if(!groups.length){alert('Age split option select koro');return}
 const d=await api('/api/workspace/split',{method:'POST',headers:{'Content-Type':'application/json'},
  body:JSON.stringify({groups})});
 document.getElementById('wsResult').innerHTML=d.outputs.map(o=>
  `<p class="ok">✅ <a href="${o.download}">${esc(o.filename)}</a> — ${o.pages} page</p>`).join('')}

go('dashboard');

async function onlineSearch(pid,iid){const name=$('#n-'+iid).value;
 const box=$('#online-'+iid);box.innerHTML='<p>🌐 Online khujchi…</p>';
 try{const d=await api('/api/online/search?q='+encodeURIComponent(name));
  box.innerHTML=`<div class="panel"><b>Online results: ${esc(name)}</b><p class="muted">${esc(d.note)}</p>
  ${d.summaries.map((s,i)=>`<p><b>${esc(s.title)}</b> — ${esc(s.text)}
   <br><a href="${esc(s.source)}" target="_blank">Source</a>
   <button class="btn small alt" onclick="useOnlineDesc('${iid}',${i})">Use as description draft</button></p>`).join('')||'<p class="muted">No summary found online.</p>'}
  <div class="img-grid">${d.images.map(im=>`<div class="card"><img src="${esc(im.url)}">
   <small>${esc(im.title)}<br>Licence: ${esc(im.license)} · <a href="${esc(im.source)}" target="_blank">source</a></small>
   <button class="btn small" onclick="useOnlineImage('${pid}','${iid}','${esc(im.url)}')">Use this image</button></div>`).join('')}</div>
  ${d.links.map(l=>`<p>🔗 <a href="${esc(l.url)}" target="_blank">${esc(l.title)}</a></p>`).join('')}</div>`;
  window['_online_'+iid]=d;
 }catch(e){box.innerHTML='<p class="warn">Online search failed: '+esc(e.message)+'</p>'}}
function useOnlineDesc(iid,i){const d=window['_online_'+iid];
 $('#d-'+iid).value=d.summaries[i].text;status('Description draft bosano hoyeche — review kore Save korun')}
async function useOnlineImage(pid,iid,url){status('Image download kore library-te rakhchi…');
 const img=await api('/api/online/save-image',{method:'POST',headers:{'Content-Type':'application/json'},
  body:JSON.stringify({url})});
 const it=window._proj.items.find(x=>x.id===iid);
 await api(`/api/projects/${pid}/items/${iid}`,{method:'PUT',headers:{'Content-Type':'application/json'},
  body:JSON.stringify({name:$('#n-'+iid).value,category:$('#c-'+iid).value,brand:$('#b-'+iid).value,
   model:$('#m-'+iid).value,quantity:$('#q-'+iid).value,unit:$('#u-'+iid).value,
   description:$('#d-'+iid).value,specs:it.specs,image_id:img.id})});
 openProject(pid);status('Online image item-e bosano hoyeche')}

function previewOutput(url,name){const box=$('#outPreview');
 box.innerHTML=/\.pdf$/i.test(name)
  ?`<iframe src="${url}" style="width:100%;height:480px;border:1px solid #c6d4e4;border-radius:10px"></iframe>`
  :`<img src="${url}" style="max-width:100%;border-radius:10px">`}

function toolIcon(t){const n=t.name.toLowerCase();
 if(n.includes('split')||n.includes('extract'))return'✂️';if(n.includes('merge'))return'🧩';
 if(n.includes('compress'))return'🗜️';if(n.includes('sign'))return'✍️';if(n.includes('redact'))return'⬛';
 if(n.includes('ocr'))return'🔎';if(n.includes('image')||n.includes('jpg')||n.includes('png'))return'🖼️';
 if(n.includes('excel')||n.includes('csv'))return'📗';if(n.includes('word'))return'📘';
 if(n.includes('pdf'))return'📕';if(n.includes('zip'))return'🗂️';if(n.includes('qr'))return'🔳';
 if(n.includes('password')||n.includes('protect'))return'🔐';if(n.includes('compare'))return'⚖️';
 return'🛠️'}

async function aiImprove(pid,iid){status('LLM diye sajachhi…');
 try{const prompt='You write product catalogue text. Never invent specs, brands, models or certifications. '+
  'Reply ONLY JSON {"description":"...","category":"..."} with a professional 2-3 sentence description and a short category.\n'+
  'Product: '+$('#n-'+iid).value+'\nBrand: '+$('#b-'+iid).value+' Model: '+$('#m-'+iid).value+
  '\nSpecs:\n'+$('#s-'+iid).value+'\nCurrent description: '+$('#d-'+iid).value;
  const t=await aiBrowser(prompt);const j=JSON.parse(t.match(/\{[\s\S]*\}/)[0]);
  $('#d-'+iid).value=j.description;if(j.category)$('#c-'+iid).value=j.category;
  await saveItem(pid,iid);status('✨ AI sajiye save koreche — review korun');return}catch(e){}
 const d=await api(`/api/projects/${pid}/items/${iid}/ai-improve`,{method:'POST'});
 $('#d-'+iid).value=d.description;$('#c-'+iid).value=d.category;await saveItem(pid,iid);
 status('AI sajano hoyeche ('+d.source+') — save hoyeche')}
function aiPreset(kind){const P={
 free:['free-built-in','https://text.pollinations.ai/openai','openai'],
 gemini:['gemini','https://generativelanguage.googleapis.com/v1beta/openai','gemini-2.0-flash'],
 openrouter:['openrouter','https://openrouter.ai/api/v1','google/gemini-2.0-flash-exp:free'],
 groq:['groq','https://api.groq.com/openai/v1','llama-3.3-70b-versatile'],
 openai:['openai','https://api.openai.com/v1','gpt-4o-mini'],
 ollama:['ollama-local','http://localhost:11434/v1','llama3.1']}[kind];
 $('#aiProv').value=P[0];$('#aiUrl').value=P[1];$('#aiModel').value=P[2];$('#aiOn').checked=true;
 status(kind==='free'?'Free built-in LLM select hoyeche — key lagbe na, Save korun':'Preset bosano hoyeche — ekhon API key diye Save korun')}

window._editTool='text';window._ann=window._ann||[];
function annCount(){const e=document.getElementById('annCount');
 if(e)e.textContent=window._ann.length?window._ann.length+' ta edit kora hoyeche (save korle PDF-e bosbe)':'Ekhono edit nai'}
function undoAnn(){window._ann.pop();drawAnn();annCount()}
function clearAnn(){window._ann=[];drawAnn();annCount()}
function drawAnn(){const cv=document.getElementById('editCanvas');if(!cv)return;
 const img=document.getElementById('editImg');cv.width=img.clientWidth;cv.height=img.clientHeight;
 const ctx=cv.getContext('2d');ctx.clearRect(0,0,cv.width,cv.height);
 const page=WS.pages[WS.current];
 for(const a of window._ann){if(!page||a.page!==page.page||a.file_id!==page.file_id)continue;
  const x=a.x*cv.width,y=a.y*cv.height,w=(a.w||0)*cv.width,h=(a.h||0)*cv.height;
  if(a.type==='text'){ctx.fillStyle=a.color;ctx.font=`bold ${a.size}px sans-serif`;ctx.fillText(a.text,x,y)}
  else if(a.type==='highlight'){ctx.fillStyle='rgba(255,230,0,.45)';ctx.fillRect(x,y,w,h)}
  else if(a.type==='whiteout'){ctx.fillStyle='#fff';ctx.fillRect(x,y,w,h);ctx.strokeStyle='#ccc';ctx.strokeRect(x,y,w,h)}
  else if(a.type==='rect'){ctx.strokeStyle=a.color;ctx.lineWidth=2;ctx.strokeRect(x,y,w,h)}
  else if(a.type==='circle'){ctx.strokeStyle=a.color;ctx.lineWidth=2;ctx.beginPath();
   ctx.ellipse(x+w/2,y+h/2,Math.abs(w/2),Math.abs(h/2),0,0,7);ctx.stroke()}
  else if(a.type==='line'||a.type==='arrow'){ctx.strokeStyle=a.color;ctx.lineWidth=2;ctx.beginPath();
   ctx.moveTo(x,y);ctx.lineTo(x+w,y+h);ctx.stroke()}
  else if(a.type==='stamp'){ctx.strokeStyle=a.color;ctx.lineWidth=2.5;ctx.strokeRect(x,y,w,h);
   ctx.fillStyle=a.color;ctx.font='bold 15px sans-serif';ctx.textAlign='center';
   a.text.split('\n').forEach((ln,i)=>ctx.fillText(ln,x+w/2,y+20+i*16));ctx.textAlign='left'}
  else if(a.type==='image'){ctx.strokeStyle='#2e75b6';ctx.setLineDash([5,4]);ctx.strokeRect(x,y,w,h);
   ctx.fillStyle='#2e75b6';ctx.fillText('🖼 image',x+6,y+18);ctx.setLineDash([])}
  else if(a.type==='draw'){ctx.strokeStyle=a.color;ctx.lineWidth=a.size||2;ctx.beginPath();
   a.points.forEach(([px,py],i)=>i?ctx.lineTo(px*cv.width,py*cv.height):ctx.moveTo(px*cv.width,py*cv.height));ctx.stroke()}}
 annCount()}
function initEditor(){const cv=document.getElementById('editCanvas');if(!cv||cv._init)return;cv._init=true;
 let start=null,pts=[];
 const pos=e=>{const r=cv.getBoundingClientRect();
  return[(e.clientX-r.left)/r.width,(e.clientY-r.top)/r.height]};
 cv.onpointerdown=e=>{start=pos(e);pts=[start];cv.setPointerCapture(e.pointerId)};
 cv.onpointermove=e=>{if(!start)return;pts.push(pos(e))};
 cv.onpointerup=e=>{if(!start)return;const end=pos(e);const page=WS.pages[WS.current];if(!page)return;
  const tool=window._editTool||'text';
  const color=document.getElementById('editColor')?.value||'#ff0000';
  const size=+document.getElementById('editSize')?.value||16;
  const base={file_id:page.file_id,page:page.page,color,size};
  if(tool==='sign'){openSignPad(start,base);return}
  else if(tool==='stamp'){const presets=['APPROVED','PAID','RECEIVED','CONFIDENTIAL','URGENT','COPY'];
   const t=prompt('Stamp lekho (ba number dao):\n'+presets.map((p,i)=>(i+1)+'. '+p).join('\n'));
   if(t){const txt=presets[parseInt(t)-1]||t.toUpperCase();
    window._ann.push({...base,type:'stamp',x:start[0],y:start[1],w:0.30,h:0.075,
     text:txt+'\n'+new Date().toLocaleDateString('en-GB')});drawAnn();annCount()}}
  else if(tool==='text'){const text=prompt('Ki likhben?');if(text)
   window._ann.push({...base,type:'text',x:start[0],y:start[1],text,size})}
  else if(tool==='image'){const inp=document.createElement('input');inp.type='file';inp.accept='image/*';
   inp.onchange=()=>{const r=new FileReader();r.onload=()=>{
    window._ann.push({...base,type:'image',x:start[0],y:start[1],w:0.28,h:0.2,image_data:r.result});drawAnn()};
    r.readAsDataURL(inp.files[0])};inp.click()}
  else if(tool==='draw')window._ann.push({...base,type:'draw',size:Math.max(1,size/6),points:pts});
  else window._ann.push({...base,type:tool,x:Math.min(start[0],end[0]),y:Math.min(start[1],end[1]),
   w:Math.abs(end[0]-start[0]),h:Math.abs(end[1]-start[1])});
  start=null;drawAnn()};drawAnn()}
async function saveEdited(){const page=WS.pages[WS.current];if(!page)return;
 if(!window._ann.length){alert('Age kichu edit koro');return}
 status('Edited PDF banachhi…');
 const d=await api('/api/workspace/edit',{method:'POST',headers:{'Content-Type':'application/json'},
  body:JSON.stringify({name:'edited.pdf',file_id:page.file_id,annotations:window._ann})});
 document.getElementById('editResult').innerHTML=
  `<p class="ok">✅ ${d.annotations} ta edit shoho PDF ready — <a href="${d.download}">${esc(d.filename)}</a></p>
   <iframe src="${d.download}" style="width:100%;height:420px;border:1px solid #c6d4e4;border-radius:10px"></iframe>`}

function toolGroup(t){const n=(t.name+' '+t.category).toLowerCase();
 if(/summar|translate|ocr|ai /.test(n))return'AI';
 if(/protect|unlock|password|redact|metadata/.test(n))return'Security';
 if(/sign|edit|watermark|page number|highlight|crop|form|flatten|grayscale/.test(n))return'Edit';
 if(/merge|split|rotate|delete|extract|reorder|reverse|organize/.test(n))return'Organize';
 if(t.category.includes('Image'))return'Image';
 if(t.category.includes('Excel'))return'Excel';
 if(t.category.includes('Word'))return'Word';
 if(t.category.includes('Creation'))return'Create';
 return'Convert'}
function filterTools(group,btn){document.querySelectorAll('#toolTabs button').forEach(b=>b.classList.add('alt'));
 btn.classList.remove('alt');
 document.querySelectorAll('#toolList .tool').forEach(el=>{
  const t=window._tools.find(x=>el.textContent.includes(x.name));
  el.style.display=(group==='All'||(t&&toolGroup(t)===group))?'':'none'});
 document.querySelectorAll('#toolList .cat-title').forEach(h=>h.style.display=group==='All'?'':'none')}

/* Free LLM from the user's own browser (no key, own network limit) */
async function aiBrowser(prompt){
 const url='https://text.pollinations.ai/'+encodeURIComponent(prompt.slice(0,1800))+'?model=openai';
 const r=await fetch(url); const t=(await r.text()).trim();
 if(!r.ok||!t||/free limit|payment required/i.test(t)) throw new Error('free LLM busy');
 return t}
/* Autosave: review edits survive reload / server restart */
document.addEventListener('input',e=>{
 if(!window._proj||!e.target.id||!/^[ncbmqsu d]-/.test(e.target.id))return;
 const data={pid:window._proj.id,at:Date.now(),fields:{}};
 document.querySelectorAll('#view input[id],#view textarea[id]').forEach(el=>data.fields[el.id]=el.value);
 try{localStorage.setItem('os_autosave',JSON.stringify(data));
  status('💾 Autosaved '+new Date().toLocaleTimeString())}catch(_){}});
function restoreAutosave(pid){
 try{const d=JSON.parse(localStorage.getItem('os_autosave')||'null');
  if(!d||d.pid!==pid)return;
  let n=0;Object.entries(d.fields).forEach(([id,v])=>{const el=document.getElementById(id);
   if(el&&el.value!==v){el.value=v;n++}});
  if(n)status('💾 Autosave theke '+n+' ta edit restore hoyeche')}catch(_){}}

function openSignPad(start,base){
 const saved=JSON.parse(localStorage.getItem('os_signs')||'[]');
 modal(`<h3>✍️ Sign</h3>
 ${saved.length?`<p class="muted">Save kora sign — click korlei bosbe:</p>
 <div style="display:flex;gap:8px;flex-wrap:wrap">${saved.map((sg,i)=>
  `<span style="border:1px solid #cbd5e1;border-radius:8px;padding:4px;background:#fff">
   <img src="${sg}" style="height:44px;cursor:pointer" onclick="placeSignImg(JSON.parse(localStorage.getItem('os_signs'))[${i}])">
   <button class="btn small danger" onclick="delSign(${i})">✕</button></span>`).join('')}</div>`:''}
 <p class="muted">1) Haate eke sign koro, ba 2) nam type koro, ba 3) sign-er chhobi upload koro.</p>
 <canvas id="signPad" width="520" height="170" style="border:2px dashed #94a3b8;border-radius:10px;background:#fff;width:100%;touch-action:none"></canvas>
 <p><button class="btn small alt" onclick="document.getElementById('signPad').getContext('2d').clearRect(0,0,520,170)">Muche felo</button>
 <button class="btn small" onclick="placeSignDraw()">Ei sign bosao</button></p>
 <label>Ba nam type koro</label><input id="signName" placeholder="Your name">
 <p><button class="btn small" onclick="placeSignType()">Type kora sign bosao</button>
 <label class="btn small alt" style="display:inline-block">Sign-er chhobi upload<input type="file" accept="image/*" style="display:none" onchange="placeSignUpload(this)"></label></p>`);
 window._signAt={start,base};
 const cv=document.getElementById('signPad'),ctx=cv.getContext('2d');
 ctx.lineWidth=2.5;ctx.lineCap='round';ctx.strokeStyle='#1a2a6c';let dn=false;
 const pos=e=>{const r=cv.getBoundingClientRect();
  return[(e.clientX-r.left)*520/r.width,(e.clientY-r.top)*170/r.height]};
 cv.onpointerdown=e=>{dn=true;const[x,y]=pos(e);ctx.beginPath();ctx.moveTo(x,y)};
 cv.onpointermove=e=>{if(!dn)return;const[x,y]=pos(e);ctx.lineTo(x,y);ctx.stroke()};
 cv.onpointerup=()=>dn=false}
function delSign(i){const a=JSON.parse(localStorage.getItem('os_signs')||'[]');a.splice(i,1);
 localStorage.setItem('os_signs',JSON.stringify(a));openSignPad(window._signAt.start,window._signAt.base)}
function placeSignImg(dataUrl){const{start,base}=window._signAt;
 try{const a=JSON.parse(localStorage.getItem('os_signs')||'[]');
  if(!a.includes(dataUrl)){a.unshift(dataUrl);localStorage.setItem('os_signs',JSON.stringify(a.slice(0,6)))}}catch(e){}
 window._ann.push({...base,type:'image',x:start[0],y:start[1],w:0.30,h:0.11,image_data:dataUrl});
 closeModal();drawAnn();annCount();status('✍️ Sign bosano hoyeche — Save Edited PDF dile bosbe')}
function placeSignDraw(){placeSignImg(document.getElementById('signPad').toDataURL('image/png'))}
function placeSignType(){const name=document.getElementById('signName').value.trim();if(!name)return;
 const cv=document.createElement('canvas');cv.width=520;cv.height=150;const ctx=cv.getContext('2d');
 ctx.font='italic bold 54px "Segoe Script","Brush Script MT",cursive';ctx.fillStyle='#1a2a6c';
 ctx.fillText(name,20,90);placeSignImg(cv.toDataURL('image/png'))}
function placeSignUpload(inp){const r=new FileReader();
 r.onload=()=>placeSignImg(r.result);r.readAsDataURL(inp.files[0])}

/* Auto-backup library to browser (Render free disk is ephemeral) */
function idb(){return new Promise((res,rej)=>{const r=indexedDB.open('office-studio',1);
 r.onupgradeneeded=()=>r.result.createObjectStore('kv');
 r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)})}
async function idbSet(k,v){const db=await idb();return new Promise(res=>{
 const tx=db.transaction('kv','readwrite');tx.objectStore('kv').put(v,k);tx.oncomplete=res})}
async function idbGet(k){const db=await idb();return new Promise(res=>{
 const rq=db.transaction('kv').objectStore('kv').get(k);
 rq.onsuccess=()=>res(rq.result);rq.onerror=()=>res(null)})}
/* Guards added 2026-12-27 after uploads kept wiping the library:
   1) NEVER overwrite a bigger browser backup with a smaller server library
      (a wiped/restarted server used to replace the good backup).
   2) Check the cheap dashboard counts first; only run the heavy full
      export (every image, base64) when counts actually changed, instead
      of every 60s — that export itself could OOM the free server. */
let _restoreDone=false,_lastBackupKey='';
async function autoBackup(force){try{
 if(!_restoreDone&&!force)return;
 const dash=await api('/api/dashboard');
 const key=dash.products+'/'+dash.images;
 if(!force&&key===_lastBackupKey)return;
 const existing=await idbGet('library');
 if(existing?.products?.length&&dash.products<existing.products.length)return;
 const d=await api('/api/export-library');
 if(d.products.length&&(!existing?.products?.length||d.products.length>=existing.products.length)){
  await idbSet('library',d);_lastBackupKey=key}
}catch(e){}}
async function autoRestore(){try{
 const backup=await idbGet('library');
 if(backup?.products?.length){
  const dash=await api('/api/dashboard');
  if(dash.products<backup.products.length){
   status('💾 Browser backup theke item/chhobi restore hochhe…');
   await api('/api/import-library',{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify(backup)});
   status('✅ '+backup.products.length+' item + '+backup.images.length+' chhobi restore hoyeche — cloud-e save hochhe…');
   (async()=>{for(let i=0;i<20;i++){try{const r=await api('/api/cloud-push',{method:'POST'});
     if(!r.pushed_images){status('☁️ Cloud-e save complete — ekhon update holeo muchbe na');break}
     status('☁️ Cloud-e save hochhe: '+r.cloud_images+' chhobi…')}
     catch(e){await new Promise(x=>setTimeout(x,5000))}}})();
   if(current==='dashboard')VIEWS.dashboard()}}
}catch(e){}finally{_restoreDone=true}}
setTimeout(autoRestore,1500);
setInterval(autoBackup,60000);
