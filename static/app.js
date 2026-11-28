const $ = s => document.querySelector(s);
const messages = $('#messages');
const input = $('#messageInput');
const toast = $('#toast');
const dropzone = $('#dropzone');
const fileInput = $('#fileInput');

let documents = [];
let activeId = null;
let uploadBusy = false;
let previewAvailable = true;

function applyTheme(theme){
  const root=document.documentElement;
  root.dataset.theme=theme;
  const dark=theme==='dark';
  const icon=$('#themeIcon');
  const label=$('#themeLabel');
  if(icon) icon.textContent=dark?'☀':'☾';
  if(label) label.textContent=dark?'Light mode':'Dark mode';
  const meta=$('#themeColorMeta');
  if(meta) meta.content=dark?'#090808':'#f6ead6';
  localStorage.setItem('ed-theme',theme);
}

(function initTheme(){
  const saved=localStorage.getItem('ed-theme');
  const theme=saved==='dark' || saved==='light' ? saved : 'light';
  applyTheme(theme);
})();

$('#themeToggle').onclick=()=>{
  applyTheme(document.documentElement.dataset.theme==='dark'?'light':'dark');
};

/* ================= Layout: resize and reorder panels ================= */
const LAYOUT_KEY='prj2-layout';
function saveLayout(){
  const cs=getComputedStyle(document.documentElement);
  try{
    localStorage.setItem(LAYOUT_KEY,JSON.stringify({
      sidebarW:parseInt(cs.getPropertyValue('--sidebar-w'),10)||292,
      chatW:parseInt(cs.getPropertyValue('--chat-w'),10)||380,
      order:$('.workspace').dataset.order||'preview-first',
      side:$('.app-shell').dataset.side||'left'
    }));
  }catch(e){}
}
function loadLayout(){
  try{
    const saved=JSON.parse(localStorage.getItem(LAYOUT_KEY)||'{}');
    if(saved.sidebarW) document.documentElement.style.setProperty('--sidebar-w',saved.sidebarW+'px');
    if(saved.chatW) document.documentElement.style.setProperty('--chat-w',saved.chatW+'px');
    if(saved.order==='chat-first') $('.workspace').dataset.order='chat-first';
    if(saved.side==='right') $('.app-shell').dataset.side='right';
    $('#moveSidebar').textContent=saved.side==='right'?'⇤':'⇥';
  }catch(e){}
}
loadLayout();

function wireResizer(element,onMove){
  if(!element) return;
  element.addEventListener('pointerdown',event=>{
    event.preventDefault();
    element.setPointerCapture(event.pointerId);
    element.classList.add('dragging');
    const move=ev=>onMove(ev);
    const stop=()=>{
      element.classList.remove('dragging');
      element.removeEventListener('pointermove',move);
      element.removeEventListener('pointerup',stop);
      element.removeEventListener('pointercancel',stop);
      saveLayout();
    };
    element.addEventListener('pointermove',move);
    element.addEventListener('pointerup',stop);
    element.addEventListener('pointercancel',stop);
  });
}
wireResizer($('#sidebarResizer'),event=>{
  const rect=$('.app-shell').getBoundingClientRect();
  const onRight=$('.app-shell').dataset.side==='right';
  const width=onRight ? rect.right-event.clientX : event.clientX-rect.left;
  document.documentElement.style.setProperty(
    '--sidebar-w',Math.max(220,Math.min(460,Math.round(width)))+'px'
  );
});
wireResizer($('#panelResizer'),event=>{
  const rect=$('.workspace').getBoundingClientRect();
  const chatFirst=$('.workspace').dataset.order==='chat-first';
  const width=chatFirst ? event.clientX-rect.left : rect.right-event.clientX;
  document.documentElement.style.setProperty(
    '--chat-w',Math.max(280,Math.min(620,Math.round(width)))+'px'
  );
});
$('#swapPanels').onclick=()=>{
  const workspace=$('.workspace');
  workspace.dataset.order=workspace.dataset.order==='chat-first'?'preview-first':'chat-first';
  saveLayout();
};
$('#moveSidebar').onclick=()=>{
  const shell=$('.app-shell');
  shell.dataset.side=shell.dataset.side==='right'?'left':'right';
  $('#moveSidebar').textContent=shell.dataset.side==='right'?'⇤':'⇥';
  saveLayout();
};

function showToast(text){
  toast.textContent = text;
  toast.classList.add('show');
  clearTimeout(window._toast);
  window._toast = setTimeout(() => toast.classList.remove('show'), 3200);
}
function setStatus(text){ $('#statusText').textContent = text; }

function escapeHtml(value){
  return String(value||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}
function renderMarkdown(text){
  let s=escapeHtml(text);
  const blocks=[];
  s=s.replace(/```[a-z]*\n?([\s\S]*?)```/g,(_,code)=>{
    blocks.push(`<pre><code>${code.trim()}</code></pre>`);
    return `\u0000${blocks.length-1}\u0000`;
  });
  s=s.replace(/`([^`]+)`/g,(_,code)=>`<code>${code}</code>`);
  s=s.replace(/\*\*([^*]+)\*\*/g,'<strong>$1</strong>');
  s=s.split('\n').map(line=>/^\s*#{1,3}\s/.test(line)
    ? `<strong>${line.replace(/^\s*#{1,3}\s/,'')}</strong>` : line).join('<br>');
  return s.replace(/\u0000(\d+)\u0000/g,(_,i)=>blocks[Number(i)]||'');
}
function addMessage(role,text){
  const wrap=document.createElement('div');
  wrap.className=`message ${role}`;
  const bubble=document.createElement('div');
  bubble.className='bubble';
  if(role==='assistant') bubble.innerHTML=renderMarkdown(text);
  else bubble.textContent=text;
  wrap.appendChild(bubble);
  messages.appendChild(wrap);
  messages.scrollTop=messages.scrollHeight;
  return wrap;
}
function addNotice(text){
  const wrap=addMessage('assistant',text);
  wrap.classList.add('notice');
  const close=document.createElement('button');
  close.type='button';
  close.className='notice-close';
  close.textContent='✕';
  close.title='Dismiss';
  close.onclick=()=>wrap.remove();
  wrap.appendChild(close);
  return wrap;
}
function addTyping(){
  const wrap=document.createElement('div');
  wrap.className='message assistant typing';
  wrap.innerHTML='<div class="bubble"><span class="typing-dots"><span></span><span></span><span></span></span></div>';
  messages.appendChild(wrap);
  messages.scrollTop=messages.scrollHeight;
  return wrap;
}

function renderDocuments(list){
  documents=list || [];
  const box=$('#documentList');
  $('#fileCount').textContent=documents.length;
  box.innerHTML='';
  if(!documents.length){
    box.innerHTML='<div class="list-empty">No documents loaded yet.</div>';
    return;
  }
  documents.forEach(doc=>{
    const button=document.createElement('button');
    button.type='button';
    button.className='document-item'+(doc.active?' active':'');
    const ext=(doc.name.split('.').pop()||'DOCX').toUpperCase();
    button.innerHTML=`<span class="file-badge">${ext==='DOCX'?'W':ext.slice(0,3)}</span><span class="file-copy"><strong></strong><small></small></span>${doc.active?'<span class="active-check">●</span>':''}`;
    button.querySelector('strong').textContent=doc.name;
    const st=doc.stats||{};
    button.querySelector('small').textContent=`${st.paragraphs||0} paragraphs · ${st.tables||0} tables`;
    button.onclick=()=>selectDocument(doc.id);
    const remove=document.createElement('button');
    remove.type='button';remove.className='doc-remove';remove.textContent='✕';
    remove.title='Remove this document';
    remove.onclick=e=>{e.stopPropagation();deleteDocument(doc.id)};
    button.appendChild(remove);
    box.appendChild(button);
  });
}

async function deleteDocument(id){
  setStatus('Removing document…');
  try{
    const r=await fetch('/api/delete',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({id})});
    const d=await readJsonSafe(r);if(!r.ok)throw new Error(d.error||'Could not remove document');
    activeId=d.active||null;
    updateView(d);
    if(!d.active) resetWelcome();
    showToast('Document removed');setStatus('Ready');
  }catch(e){showToast(e.message);setStatus('Ready');}
}

$('#clearBtn').onclick=async()=>{
  if(!documents.length){showToast('Workspace is already empty');return}
  if(!confirm('Remove all documents from this workspace?')) return;
  setStatus('Clearing workspace…');
  try{
    const r=await fetch('/api/clear',{method:'POST',credentials:'same-origin'});
    const d=await readJsonSafe(r);if(!r.ok)throw new Error(d.error||'Could not clear workspace');
    activeId=null;updateView(d);resetWelcome();
    showToast('Workspace cleared');setStatus('Ready');
  }catch(e){showToast(e.message);setStatus('Ready');}
};

function updateView(data){
  if(data.documents) renderDocuments(data.documents);
  activeId=data.active||null;
  const stats=data.stats;
  if(stats){
    $('#workspaceTitle').textContent=stats.name||'Your documents';
    $('#activeMeta').textContent=`${stats.paragraphs||0} paragraphs · ${stats.tables||0} tables · ${stats.sections||0} sections`;
    $('#previewStats').textContent=`${stats.paragraphs||0} paragraphs · ${stats.tables||0} tables · ${stats.images||0} images`;
  }else{
    $('#workspaceTitle').textContent='Your documents';
    $('#activeMeta').textContent='No active document';
    $('#previewStats').textContent='—';
  }
  const undoBtn=$('[data-action="undo"]'), redoBtn=$('[data-action="redo"]');
  if(undoBtn) undoBtn.disabled=!data.can_undo;
  if(redoBtn) redoBtn.disabled=!data.can_redo;

  if(previewAvailable && data.preview_url){
    $('#documentEmpty').hidden=true;
    $('#pdfViewer').hidden=false;
    const frame=$('#documentFrame');
    const url=data.preview_url;
    frame.title=`LibreOffice preview — ${stats?.name||'Document preview'}`;
    if(frame.src !== new URL(url,window.location.href).href) frame.src=url;
  }else if(stats && !previewAvailable){
    $('#documentEmpty').hidden=false;
    $('#pdfViewer').hidden=true;
    $('#documentFrame').src='about:blank';
    const empty=$('#documentEmpty');
    const span=empty.querySelector('span');
    if(span) span.textContent='PDF preview needs LibreOffice (soffice) on the server PATH. You can still edit and export the DOCX.';
    const title=empty.querySelector('strong');
    if(title) title.textContent='Preview unavailable';
  }else if(data.loaded===false || !stats){
    $('#documentEmpty').hidden=false;
    $('#pdfViewer').hidden=true;
    $('#documentFrame').src='about:blank';
  }
}

function resetWelcome(){
    messages.innerHTML=`<div class="welcome"><div class="welcome-mark"><img src="/static/assets/prj2-mark.svg" alt="prj2"></div><h2>Micro-project report, done right</h2><p>Generate a full MSBTE report — code and real program output included — then refine it here with chat commands. Ask to rewrite a named section or run the code again.</p><div class="suggestions"><button data-fill="summarize">Summarize this report</button><button data-fill='rewrite the rationale in simpler language'>Simplify the rationale</button><button data-fill='expand the literature review with more sources'>Expand the literature review</button><button data-fill='improve formatting'>Improve the overall formatting</button><button data-fill='change "Micro-Project" to "Micro Project"'>Fix wording everywhere</button></div></div>`;
  wireSuggestionButtons();
}

function wireSuggestionButtons(){
  messages.querySelectorAll('.suggestions button').forEach(b=>{
    b.onclick=()=>{
      input.value=b.dataset.fill||b.textContent;
      input.focus();
    };
  });
}
wireSuggestionButtons();

async function uploadOne(file){
  const fd=new FormData();
  fd.append('files',file,file.name);
  const r=await fetch('/api/upload',{method:'POST',body:fd,credentials:'same-origin'});
  const d=await readJsonSafe(r);
  if(!r.ok) throw new Error(d.error||`Upload failed (${r.status})`);
  return d;
}

async function uploadFiles(fileList){
  if(uploadBusy)return;
  const files=[...fileList];
  if(!files.length)return;
  const allowed=['.docx','.pdf','.png','.jpg','.jpeg','.webp','.bmp'];
  const valid=files.filter(f=>allowed.includes(f.name.slice(f.name.lastIndexOf('.')).toLowerCase()));
  const skipped=files.filter(f=>!valid.includes(f));
  if(!valid.length){showToast('Supported: DOCX, PDF and image files.');return}

  uploadBusy=true;
  dropzone.classList.add('loading');
  let loaded=0, auxiliary=0, errors=[];
  try{
    for(let i=0;i<valid.length;i++){
      const file=valid[i];
      setStatus(`Uploading ${i+1} of ${valid.length}: ${file.name}`);
      try{
        const d=await uploadOne(file);
        loaded += (d.added||[]).length;
        auxiliary += (d.auxiliary||[]).length;
        (d.errors||[]).forEach(e=>errors.push(e));
        // Every response contains the complete workspace state. Refresh after
        // each file so one bad/large file cannot prevent the others appearing.
        updateView(d);
      }catch(err){
        errors.push(`${file.name}: ${err.message}`);
      }
    }
    skipped.forEach(f=>errors.push(`${f.name}: unsupported file type`));

    const state=await fetch('/api/state',{credentials:'same-origin'}).then(async r=>{
      const d=await r.json();
      if(!r.ok) throw new Error(d.error||'Could not refresh workspace');
      return d;
    });
    activeId=state.active;
    updateView(state);

    if(loaded || auxiliary){
      resetWelcome();
      let msg=`${loaded} document${loaded===1?'':'s'} loaded`;
      if(auxiliary) msg += ` · ${auxiliary} auxiliary file${auxiliary===1?'':'s'}`;
      if(errors.length) msg += ` · ${errors.length} skipped/failed`;
      addMessage('assistant',msg+'. Select a document on the left or use --all for batch edits.');
      showToast(errors.length ? `${loaded} loaded · ${errors.length} issue${errors.length===1?'':'s'}` : `${loaded} document${loaded===1?'':'s'} loaded`);
    }else{
      showToast(errors[0]||'No supported documents were uploaded.');
    }
    if(errors.length) console.warn('Upload issues:',errors);
    setStatus('Workspace ready');
  }finally{
    uploadBusy=false;
    dropzone.classList.remove('loading');
    input.focus();
  }
}

async function selectDocument(id){
  if(id===activeId)return;
  setStatus('Opening…');
  try{
    const r=await fetch('/api/select',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({id})});
    const d=await readJsonSafe(r);
    if(!r.ok)throw new Error(d.error||'Could not open document');
    activeId=id; updateView(d); setStatus('Ready');
  }catch(e){showToast(e.message);setStatus('Ready');}
}

$('#chooseBtn').onclick=(e)=>{e.stopPropagation();fileInput.click()};
fileInput.onchange=e=>{const files=[...e.target.files];e.target.value='';uploadFiles(files)};
dropzone.ondragover=e=>{e.preventDefault();e.dataTransfer.dropEffect='copy';dropzone.classList.add('drag')};
dropzone.ondragleave=e=>{if(!dropzone.contains(e.relatedTarget))dropzone.classList.remove('drag')};
dropzone.ondrop=e=>{e.preventDefault();dropzone.classList.remove('drag');uploadFiles(e.dataTransfer.files)};

document.addEventListener('dragover',e=>e.preventDefault());

async function readJsonSafe(r){
  const type=r.headers.get('content-type')||'';
  if(type.includes('application/json')) return r.json();
  const text=await r.text();
  throw new Error(text.slice(0,300)||`Server returned an unexpected response (${r.status})`);
}

async function sendMessage(text){
  addMessage('user',text); input.value=''; setStatus('Working…'); $('#chatForm').classList.add('loading');
  const typing=addTyping();
  try{
    const r=await fetch('/api/chat',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({message:text})});
    const d=await readJsonSafe(r);
    if(!r.ok)throw new Error(d.error||'Request failed');
    typing.remove(); addMessage('assistant',d.message||'Completed.'); updateView(d); addFileLinks(d.files);
    setStatus(d.changed?'Changes applied':'Ready'); if(d.changed)showToast('Document updated');
  }catch(err){typing.remove();addMessage('assistant',err.message);setStatus('Ready');}
  finally{$('#chatForm').classList.remove('loading');input.focus();}
}
$('#chatForm').onsubmit=e=>{e.preventDefault();const text=input.value.trim();if(text)sendMessage(text)};

document.querySelectorAll('.suggestions button').forEach(b=>b.onclick=()=>{input.value=b.dataset.fill||b.textContent;input.focus()});
function addFileLinks(files){
  if(!files||!files.length)return;
  const box=document.createElement('div');box.className='command-files';
  files.slice(0,10).forEach(f=>{const a=document.createElement('a');a.href=f.url;a.textContent=`Download ${f.name}`;a.className='download-link';a.target='_blank';box.appendChild(a)});
  messages.appendChild(box);messages.scrollTop=messages.scrollHeight;
}
async function action(name){
  setStatus('Working…');const typing=addTyping();
  try{
    const r=await fetch('/api/action',{method:'POST',headers:{'Content-Type':'application/json'},credentials:'same-origin',body:JSON.stringify({action:name})});
    const d=await readJsonSafe(r);if(!r.ok)throw new Error(d.error||'Action failed');
    typing.remove();addMessage('assistant',d.message||'Action completed.');updateView(d);setStatus(d.changed?'Changes applied':'Ready');
  }catch(e){typing.remove();addMessage('assistant',e.message);setStatus('Ready');}
}
document.querySelectorAll('.side-action').forEach(b=>b.onclick=()=>action(b.dataset.action));
$('#resetBtn').onclick=()=>action('reset');
$('#pdfBtn').onclick=async()=>{
  setStatus('Preparing PDF…');
  try{
    const r=await fetch('/api/export/pdf',{credentials:'same-origin'});
    if(!r.ok){const d=await r.json().catch(()=>({}));throw new Error(d.error||'Could not export PDF');}
    const blob=await r.blob(),url=URL.createObjectURL(blob),a=document.createElement('a');
    const name=r.headers.get('content-disposition')?.match(/filename="?([^";]+)"?/i)?.[1]||'report.pdf';
    a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),1000);setStatus('PDF ready');showToast('PDF downloaded');
  }catch(e){showToast(e.message);setStatus('Ready');}
};
$('#doneBtn').onclick=async()=>{
  setStatus('Preparing export…');
  try{
    const r=await fetch('/api/export',{credentials:'same-origin'});
    if(!r.ok){const d=await r.json().catch(()=>({}));throw new Error(d.error||'Nothing to export');}
    const blob=await r.blob(),url=URL.createObjectURL(blob),a=document.createElement('a');
    a.href=url;a.download=documents.length>1?'edited-documents.zip':(documents[0]?.name||'edited-document.docx');document.body.appendChild(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),1000);setStatus('Export ready');showToast('Export downloaded');
  }catch(e){showToast(e.message);setStatus('Ready');}
};
input.addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.shiftKey){e.preventDefault();$('#chatForm').requestSubmit()}});

async function bootstrap(){
  let r=await fetch('/api/state',{credentials:'same-origin'});
  if(r.status===401){
    const token=prompt('This workspace requires the app token:');
    if(token){
      await fetch('/api/login',{
        method:'POST',headers:{'Content-Type':'application/json'},
        body:JSON.stringify({token}),credentials:'same-origin'
      });
      r=await fetch('/api/state',{credentials:'same-origin'});
    }
  }
  const d=await readJsonSafe(r);
  if(!r.ok)throw new Error(d.error||'Could not load workspace');
  activeId=d.active;
  updateView(d);
  if(!(d.documents||[]).length) openWizard();
  try{
    const ps=await (await fetch('/api/preview-status',{credentials:'same-origin'})).json();
    previewAvailable=!!ps.available;
    updateView(d);
  }catch(e){ /* keep the default preview path */ }
}
bootstrap().catch(err=>console.warn(err));

/* ================= Report wizard ================= */
const wizardOverlay=$('#wizardOverlay');
const wizardForm=$('#wizardForm');
const DRAFT_FIELDS=['wTopic','wSubject','wSubjectCode','wDepartment','wSemester','wYear','wGuide','wCollege','wDescription'];
const STEP_NAMES=['Topic & subject','Syllabus & aim','Team','Review'];
let wizardStep=1;
let memberCounter=0;
let draftLoaded=false;

function saveDraft(){
  const draft={};
  DRAFT_FIELDS.forEach(id=>{draft[id]=document.getElementById(id)?.value||''});
  draft.auto_code=$('#wAutoCode').checked;
  draft.flowchart=$('#wFlowchart').checked;
  draft.members=collectMembers();
  try{
    localStorage.setItem('prj2-wizard-draft',JSON.stringify(draft));
    const status=$('#draftStatus');
    if(status){status.textContent='Draft saved locally';status.classList.remove('flash');void status.offsetWidth;status.classList.add('flash')}
  }catch(e){}
}
function loadDraft(){
  try{
    const raw=localStorage.getItem('prj2-wizard-draft');
    if(!raw)return;
    const draft=JSON.parse(raw);
    DRAFT_FIELDS.forEach(id=>{
      const el=document.getElementById(id);
      if(el&&draft[id]) el.value=draft[id];
    });
    if(typeof draft.auto_code==='boolean') $('#wAutoCode').checked=draft.auto_code;
    if(typeof draft.flowchart==='boolean') $('#wFlowchart').checked=draft.flowchart;
    if((draft.members||[]).length){
      $('#memberRows').innerHTML='';
      draft.members.forEach(m=>addMemberRow(m));
    }
  }catch(e){ /* a stale draft is harmless */ }
}
wizardForm.addEventListener('input',saveDraft);
wizardForm.addEventListener('change',saveDraft);

function openWizard(){
  wizardOverlay.hidden=false;
  if(!draftLoaded){loadDraft();draftLoaded=true}
  if(!document.querySelector('#memberRows .member-row')) addMemberRow();
  else renumberMembers();
  if(!$('#wYear').value) $('#wYear').value=new Date().getFullYear()+'-'+(new Date().getFullYear()+1);
  updateDescriptionCount();
  updateSyllabusLabel();
  setWizardStep(1);
  document.body.style.overflow='hidden';
}
function closeWizard(){
  wizardOverlay.hidden=true;
  hideGenerationProgress();
  document.body.style.overflow='';
}
function setWizardStep(n){
  wizardStep=n;
  document.querySelectorAll('.wizard-panel').forEach(p=>p.classList.toggle('active',Number(p.dataset.panel)===n));
  document.querySelectorAll('.wizard-step').forEach(s=>{
    const step=Number(s.dataset.step);
    s.classList.toggle('active',step===n);
    s.classList.toggle('done',step<n);
  });
  const fill=$('#wizardProgressFill');
  if(fill) fill.style.width=(n/4*100)+'%';
  const counter=$('#stepCounter');
  if(counter) counter.textContent=`Step ${n} of 4 · ${STEP_NAMES[n-1]}`;
  $('#wizardBack').hidden=n===1;
  $('#wizardNext').hidden=n===4;
  $('#wizardGenerate').hidden=n!==4;
  $('#wizardError').hidden=true;
  $('#topicError').hidden=true;
  $('#memberError').hidden=true;
  hideGenerationProgress();
  if(n===4) renderReview();
  const active=$('.wizard-panel.active .field input');
  if(active && active.type!=='file') active.focus();
}

function validateStep(n){
  if(n===1){
    const topic=$('#wTopic');
    if(!topic.value.trim()){
      $('#topicError').hidden=false;
      topic.classList.add('invalid');
      topic.focus();
      return false;
    }
    topic.classList.remove('invalid');
  }
  if(n===3 && !collectMembers().length){
    $('#memberError').hidden=false;
    const first=$('#memberRows .m-name');
    if(first) first.focus();
    return false;
  }
  return true;
}

function renumberMembers(){
  const rows=[...document.querySelectorAll('#memberRows .member-row')];
  rows.forEach((row,i)=>{const badge=row.querySelector('.m-index');if(badge) badge.textContent=String(i+1).padStart(2,'0')});
  const count=$('#memberCount');
  if(count) count.textContent=rows.length;
}
function addMemberRow(data){
  memberCounter++;
  const row=document.createElement('div');
  row.className='member-row';
  row.innerHTML=`
    <span class="m-index"></span>
    <input type="text" class="m-name" placeholder="Full name *" required>
    <input type="text" class="m-roll" placeholder="Roll no">
    <input type="text" class="m-enrol" placeholder="Enrolment no">
    <input type="text" class="m-seat" placeholder="Seat no">
    <button type="button" class="ghost m-remove" title="Remove member" aria-label="Remove member">✕</button>`;
  if(data){
    row.querySelector('.m-name').value=data.name||'';
    row.querySelector('.m-roll').value=data.roll_no||'';
    row.querySelector('.m-enrol').value=data.enrolment_no||'';
    row.querySelector('.m-seat').value=data.seat_no||'';
  }
  row.querySelector('.m-remove').onclick=()=>{
    if(document.querySelectorAll('#memberRows .member-row').length>1){
      row.remove();renumberMembers();saveDraft();
    }else showToast('At least one team member is required.');
  };
  $('#memberRows').appendChild(row);
  renumberMembers();
  row.querySelector('.m-name').focus();
}

function collectMembers(){
  return [...document.querySelectorAll('#memberRows .member-row')].map(row=>({
    name: row.querySelector('.m-name').value.trim(),
    roll_no: row.querySelector('.m-roll').value.trim(),
    enrolment_no: row.querySelector('.m-enrol').value.trim(),
    seat_no: row.querySelector('.m-seat').value.trim(),
  })).filter(m=>m.name);
}

function memberGrid(){
  return [...document.querySelectorAll('#memberRows .member-row')]
    .map(row=>[...row.querySelectorAll('input')]);
}
$('#memberRows').addEventListener('keydown',event=>{
  const cell=event.target;
  if(!cell.matches('input')) return;
  const grid=memberGrid();
  const row=grid.findIndex(cells=>cells.includes(cell));
  const col=grid[row].indexOf(cell);
  const next=grid[row][col+1];

  if(event.key==='ArrowDown'||event.key==='ArrowUp'){
    event.preventDefault();
    const target=Math.max(0,Math.min(grid.length-1,row+(event.key==='ArrowDown'?1:-1)));
    if(grid[target][col]) grid[target][col].focus();
    return;
  }
  const forward=event.key==='ArrowRight'||(event.key==='Tab'&&!event.shiftKey)||event.key==='Enter';
  const backward=event.key==='ArrowLeft'||(event.key==='Tab'&&event.shiftKey);
  if(!forward&&!backward) return;
  event.preventDefault();

  if(forward&&col===grid[row].length-1&&row===grid.length-1){
    addMemberRow();
    return;
  }
  let targetRow=row,targetCol=col+(forward?1:-1);
  if(targetCol>=grid[row].length){targetRow=Math.min(grid.length-1,row+1);targetCol=0}
  if(targetCol<0){targetRow=Math.max(0,row-1);targetCol=grid[targetRow].length-1}
  const focus=grid[targetRow][targetCol];
  if(focus){focus.focus();focus.select()}
});
$('#memberRows').addEventListener('paste',event=>{
  const text=(event.clipboardData||window.clipboardData)?.getData('text')||'';
  if(!text.includes('\t')&&!text.includes('\n')) return;
  const cell=event.target;
  if(!cell.matches('input')) return;
  event.preventDefault();
  const grid=memberGrid();
  const row=grid.findIndex(cells=>cells.includes(cell));
  const col=grid[row].indexOf(cell);
  const lines=text.replace(/\r/g,'').split('\n').filter(line=>line.trim());
  lines.forEach((line,offset)=>{
    const values=line.split('\t');
    while(memberGrid().length<=row+offset) addMemberRow();
    const current=memberGrid();
    values.forEach((value,index)=>{
      const input=current[row+offset]?.[col+index];
      if(input) input.value=value.trim();
    });
  });
  memberGrid().flat().forEach(input=>{input.dispatchEvent(new Event('input',{bubbles:true}))});
  saveDraft();
  showToast(`Pasted ${lines.length} team member${lines.length>1?'s':''}`);
});

function renderReview(){
  const members=collectMembers();
  const syllabus=$('#wSyllabus').files[0];
  const description=$('#wDescription').value.trim();
  const rows=[
    ['Topic', $('#wTopic').value.trim()||'—',1],
    ['Subject', [$('#wSubject').value.trim(), $('#wSubjectCode').value.trim()&&`(${$('#wSubjectCode').value.trim()})`].filter(Boolean).join(' ')||'—',1],
    ['Department', $('#wDepartment').value.trim()||'—',1],
    ['Semester / Year', [$('#wSemester').value.trim(), $('#wYear').value.trim()].filter(Boolean).join(' · ')||'—',1],
    ['Guide', $('#wGuide').value.trim()||'—',1],
    ['College', $('#wCollege').value.trim()||'Template default',1],
    ['Syllabus', syllabus?syllabus.name:'Not provided (standard COs)',2],
    ['Description', description?description.slice(0,160)+(description.length>160?'…':''):'AI will write it',2],
    ['Team members', members.map(m=>m.name).join(', ')||'—',3],
  ];
  $('#reviewCard').innerHTML=rows.map(([k,v,step])=>
    `<div class="review-row"><span>${escapeHtml(k)}</span><strong>${escapeHtml(v)}</strong><button type="button" class="review-edit" data-goto="${step}" title="Edit ${escapeHtml(k)}">Edit</button></div>`
  ).join('');
  $('#reviewCard').querySelectorAll('.review-edit').forEach(b=>{
    b.onclick=()=>setWizardStep(Number(b.dataset.goto));
  });
}

$('#newReportBtn').onclick=openWizard;
$('#wizardClose').onclick=closeWizard;
$('#addMemberBtn').onclick=()=>addMemberRow();
$('#wizardBack').onclick=()=>{if(wizardStep>1)setWizardStep(wizardStep-1)};
$('#wizardNext').onclick=()=>{
  if(!validateStep(wizardStep))return;
  setWizardStep(Math.min(4,wizardStep+1));
};
$('#wizardSteps').querySelectorAll('.wizard-step').forEach(button=>{
  button.onclick=()=>{
    const target=Number(button.dataset.goto);
    if(target<=wizardStep || validateStep(wizardStep)) setWizardStep(target);
  };
});

function updateDescriptionCount(){
  const text=$('#wDescription').value.trim();
  const el=$('#descCount');
  if(el) el.textContent=`${text.length} characters · ${text.length?text.split(/\s+/).length+' words':'AI writes it if empty'}`;
}
function updateSyllabusLabel(){
  const file=$('#wSyllabus').files[0];
  const name=$('#syllabusName');
  if(file){name.textContent=`${file.name} · ${(file.size/1024).toFixed(0)} KB`;$('#clearSyllabus').hidden=false}
  else{name.textContent='No file selected';$('#clearSyllabus').hidden=true}
}
$('#chooseSyllabus').onclick=()=>$('#wSyllabus').click();
$('#wSyllabus').addEventListener('change',()=>{updateSyllabusLabel();saveDraft()});
$('#clearSyllabus').onclick=()=>{$('#wSyllabus').value='';updateSyllabusLabel();saveDraft()};
$('#clearDescription').onclick=()=>{$('#wDescription').value='';updateDescriptionCount();saveDraft();showToast('prj2 will write the Aim for you')};
$('#wDescription').addEventListener('input',updateDescriptionCount);
document.querySelectorAll('.quick-fills button').forEach(button=>{
  button.onclick=()=>{$('#wSubject').value=button.dataset.subject;saveDraft();button.classList.add('picked');setTimeout(()=>button.classList.remove('picked'),350)};
});
$('#wTopic').addEventListener('input',()=>{
  if($('#wTopic').value.trim()){$('#topicError').hidden=true;$('#wTopic').classList.remove('invalid')}
});
function showWizardError(text){
  const el=$('#wizardError');
  el.textContent=text;
  el.hidden=false;
}

wizardOverlay.onclick=e=>{if(e.target===wizardOverlay)closeWizard()};
document.addEventListener('keydown',e=>{
  if(e.key==='Escape'&&!wizardOverlay.hidden)closeWizard();
});

const STEP_LABELS={
  queued:'Queued…', extracting_cos:'Extracting course outcomes…',
  drafting_description:'Drafting the Aim…', writing_content:'Writing report sections…',
  generating_code:'Writing the program…', running_code:'Running the program…',
  building_document:'Building the Word document…', loading_document:'Opening the report…'
};
const GEN_STAGE_ORDER=[
  'extracting_cos','drafting_description','writing_content','generating_code',
  'running_code','building_document','loading_document'
];
let genTimer=null, genStartedAt=0;

function showGenerationProgress(){
  const panel=$('#genProgress');
  if(!panel)return;
  panel.hidden=false;
  genStartedAt=Date.now();
  $('#genElapsed').textContent='0s';
  $('#genBarFill').style.width='0%';
  const items=[...$('#genStages').querySelectorAll('li')];
  items.forEach((li,i)=>{
    li.classList.remove('done','active');
    li.querySelector('.stage-dot').textContent=String(i+1);
  });
  clearInterval(genTimer);
  genTimer=setInterval(()=>{
    $('#genElapsed').textContent=Math.floor((Date.now()-genStartedAt)/1000)+'s';
  },1000);
}
function hideGenerationProgress(){
  const panel=$('#genProgress');
  if(panel) panel.hidden=true;
  clearInterval(genTimer);
  genTimer=null;
}
function updateGenerationProgress(stage){
  const items=[...$('#genStages').querySelectorAll('li')];
  if(!items.length)return;
  let active=stage==='queued'?-1:GEN_STAGE_ORDER.indexOf(stage);
  if(stage==='done') active=items.length;
  items.forEach((li,i)=>{
    li.classList.toggle('done',i<active);
    li.classList.toggle('active',i===active);
    li.querySelector('.stage-dot').textContent=i<active?'✓':i===active?'●':String(i+1);
  });
  const finished=Math.max(0,Math.min(items.length,active));
  $('#genBarFill').style.width=(finished/items.length*100)+'%';
  if(stage==='done'){
    $('#genElapsed').textContent=Math.floor((Date.now()-genStartedAt)/1000)+'s · done';
  }
}

document.addEventListener('keydown',e=>{
  if((e.ctrlKey||e.metaKey)&&e.key==='Enter'&&!wizardOverlay.hidden&&wizardStep===4){
    e.preventDefault();wizardForm.requestSubmit();
  }
});

wizardForm.onsubmit=async e=>{
  e.preventDefault();
  if(!validateStep(1)){setWizardStep(1);return}
  if(!validateStep(3)){setWizardStep(3);return}
  const btn=$('#wizardGenerate');
  const original=btn.textContent;
  btn.disabled=true;
  setStatus('Generating report…');
  showWizardError('');
  $('#wizardError').hidden=true;
  const typing=addTyping();

  try{
    const fd=new FormData();
    fd.append('topic',$('#wTopic').value.trim());
    fd.append('description',$('#wDescription').value.trim());
    fd.append('subject_name',$('#wSubject').value.trim());
    fd.append('subject_code',$('#wSubjectCode').value.trim());
    fd.append('department',$('#wDepartment').value.trim()||'Computer Engineering');
    fd.append('semester',$('#wSemester').value.trim());
    fd.append('academic_year',$('#wYear').value.trim());
    fd.append('guide_name',$('#wGuide').value.trim());
    fd.append('college_name',$('#wCollege').value.trim());
    fd.append('members',JSON.stringify(collectMembers()));
    fd.append('auto_code',$('#wAutoCode').checked?'1':'0');
    fd.append('flowchart',$('#wFlowchart').checked?'1':'0');
    const syllabus=$('#wSyllabus').files[0];
    if(syllabus) fd.append('syllabus',syllabus,syllabus.name);

    const r=await fetch('/api/generate-report',{method:'POST',body:fd,credentials:'same-origin'});
    const started=await readJsonSafe(r);
    if(!r.ok)throw new Error(started.error||`Generation failed (${r.status})`);
    showGenerationProgress();

    let d;
    for(;;){
      await new Promise(resolve=>setTimeout(resolve,600));
      const pr=await fetch(`/api/jobs/${started.job_id}`,{credentials:'same-origin'});
      const p=await readJsonSafe(pr);
      if(p.status==='done'){updateGenerationProgress('done');d=p.result;break}
      if(p.status==='error')throw new Error(p.error||'Generation failed.');
      updateGenerationProgress(p.step);
      const label=STEP_LABELS[p.step]||'Working…';
      btn.textContent=label;
      setStatus(label);
    }
    typing.remove();
    closeWizard();
    updateView(d);
    activeId=d.active;
    resetWelcome();
    addMessage('assistant',d.message||'Report generated.');
    if((d.errors||[]).length) d.errors.forEach(err=>addNotice('Note: '+err));
    try{localStorage.removeItem('prj2-wizard-draft')}catch(e){}
    draftLoaded=false;
    showToast('Report generated');
    setStatus('Report ready');
  }catch(err){
    typing.remove();
    hideGenerationProgress();
    showWizardError(err.message);
    setStatus('Ready');
  }finally{
    btn.disabled=false;
    btn.textContent=original;
    input.focus();
  }
};
