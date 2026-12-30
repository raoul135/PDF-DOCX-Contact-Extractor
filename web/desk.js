'use strict';
(() => {
  const io = window.adapter;
  const $ = id => document.getElementById(id);
  const all = selector => [...document.querySelectorAll(selector)];
  const labels = {duplicate:'Repeated', conflict:'Conflict', missing:'Missing', review:'Check', ready:'Ready'};
  const columns = ['Full Name','Job Title','Company','Email'];
  const screens = ['home','review','export'];
  let report, choices = {}, filter = 'pending', current, busy = false;
  function add(parent,tag,text='',cls='') {
    const node = document.createElement(tag);
    node.textContent = text; node.className = cls; parent.append(node); return node;
  }
  function button(parent,text,cls,fn) {
    const b = add(parent,'button',text,cls); b.onclick = fn; return b;
  }
  function message(text='') {
    $('message').textContent = text; $('message').hidden = !text;
  }
  function screen(id) {
    screens.forEach((s,i) => {
      $(s).hidden = s !== id;
      const li = all('ol li')[i];
      if (s === id) li.setAttribute('aria-current','step'); else li.removeAttribute('aria-current');
    });
    message(); window.scrollTo(0,0);
    if (id !== 'home') $(id==='review'?'review-title':'out-title').focus({preventScroll:true});
  }
  function state(item) {
    const decision = choices[item.id];
    if (decision) return decision === 'approve' ? 'approved' : 'held';
    return item.status === 'ready' ? 'approved' : 'pending';
  }
  function records(tab) { return report.items.filter(it => state(it)===tab); }
  function summary() {
    const ready = records('approved');
    const repeats = ready.reduce((sum,it) => sum + it.sources.length-1,0);
    const held = records('held').reduce((sum,it) => sum + it.sources.length,0);
    return {ready,repeats,held};
  }
  function warnings() {
    const box = $('warnings'); box.replaceChildren();
    if (report.warnings.length) {
      const details = add(box,'details','','alert'); details.open = true;
      add(details,'summary','Check the input · '+report.warnings.length+' warning(s)');
      for (const msg of report.warnings) add(details,'div',msg);
    }
    $('out-warnings').replaceChildren(...[...box.children].map(c=>c.cloneNode(true)));
  }
  function showSource(parent, source) {
    const box = add(parent,'div','','source');
    add(box,'b',source.file); add(box,'small',source.location); add(box,'pre',source.source);
  }
  function render() {
    const pending = records('pending'), {ready,held,repeats}=summary();
    $('batch').textContent = report.files+' files · '+report.rows+' source records';
    $('finish').disabled = !!pending.length || !report.rows;
    $('finish').title = pending.length?'Resolve the remaining checks first.':'';
    $('summary').textContent = ready.length+' ready · '+held+' held · '+repeats+' repeats removed';
    $('progress').textContent = pending.length ? pending.length+' decisions left' : 'Review complete';
    for (const b of all('[data-tab]')) {
      b.setAttribute('aria-pressed',String(filter===b.dataset.tab));
      b.querySelector('b').textContent = records(b.dataset.tab).length;
    }
    const items = records(filter), list = $('items'), detail = $('detail');
    if (!items.includes(current)) current = items[0];
    const hadScroll = list.scrollTop;
    list.replaceChildren(); detail.replaceChildren();
    for (const item of items) {
      const b = button(list,'','person',() => {
        current = item; render();
        if (window.innerWidth<781) detail.scrollIntoView({block:'start'});
        else list.querySelector('[aria-pressed="true"]').focus({preventScroll:true});
      });
      b.setAttribute('aria-pressed',String(current===item));
      const ident = add(b,'span');
      add(ident,'strong',item.fields['Full Name'] || 'Missing name');
      add(ident,'small',item.fields.Company || item.sources[0].file);
      const mark = filter === 'pending'?item.status:filter;
      add(b,'span',filter === 'pending'?labels[mark]:filter==='held'?'Held':'Ready','badge '+mark);
    }
    list.scrollTop = hadScroll;
    const active = list.querySelector('[aria-pressed="true"]');
    if (active && (active.offsetTop<list.scrollTop || active.offsetTop+active.offsetHeight>list.scrollTop+list.clientHeight)) {
      list.scrollTop = active.offsetTop;
    }
    if (!current) {
      add(list,'p',report.rows?'Nothing in this group.':'No readable contacts.','empty');
      if (!report.rows) {
        add(detail,'h3','No contacts found');
        add(detail,'p','Check the warnings above. Try a labelled PDF or Word file with a name at the start of each record.');
      } else if (pending.length) {
        add(detail,'h3','Some contacts still need a decision.');
        button(detail,'Continue review →','primary',()=>select('pending'));
      } else {
        add(detail,'div','✓','seal');
        add(detail,'h3','Review complete');
        add(detail,'p',ready.length+' contacts will go into the spreadsheet. The decision log covers all '+report.rows+' source records.');
        button(detail,'View export →','primary',toExport);
      }
      return;
    }
    const it=current, f=it.fields, many=it.sources.length>1;
    const related = it.status==='conflict' ? report.items.filter(other => {
      if (other===it || other.status!=='conflict') return false;
      const norm = v=>v.trim().toLowerCase().replace(/\s+/g,' ');
      return ['Full Name','Email'].some(k=>f[k] && norm(f[k])===norm(other.fields[k]));
    }):[];
    const title = {duplicate:'Keep one copy?',missing:'Check the missing field',conflict:'Check the conflicting records',review:'Check the source',ready:'Ready for export'};
    add(detail,'p',title[it.status],'label');
    add(detail,'h3',f['Full Name'] || 'Unnamed record');
    const info = add(detail,'div','','meta');
    add(info,'span',[f['Job Title'],f.Company].filter(Boolean).join(' · '));
    add(info,'strong',f.Email || 'No email address');
    let note = it.issues.join(' ');
    if (it.status==='duplicate') note = 'All four fields match in '+it.sources.length+' records. Approve once to remove extra copies.';
    if (!note) note='Check the original text below. You can hold this record to exclude it from the export.';
    add(detail,'p',note,'explain');
    const sources = add(detail,'div','','sources');
    it.sources.forEach(src => showSource(sources,src));
    for (const match of related) {
      const wrap=add(sources,'div','','related');
      add(wrap,'strong','Compare · '+(state(match)==='held'?'Held':state(match)==='approved'?'Ready':'Needs review'));
      match.sources.forEach(src=>showSource(wrap,src));
    }
    const actions=add(detail,'div','','actions');
    function decide(value) {
      if (value) choices[it.id]=value; else delete choices[it.id];
      if (filter!=='pending' && records('pending').length) filter='pending';
      current=null; render();
      if (window.innerWidth<781) detail.scrollIntoView({block:'start'});
      detail.setAttribute('tabindex','-1'); detail.focus({preventScroll:true});
    }
    const uncertain=['conflict','missing','review'].includes(it.status);
    if (filter!=='held') button(actions,many?'Hold all copies':'Hold this record',uncertain?'primary':'border',()=>decide('hold'));
    if (filter!=='approved') {
      const b = button(actions,many?'Approve one copy ✓':uncertain?'Include as shown':'Approve',uncertain?'border':'primary',()=>decide('approve'));
      if (!uncertain) actions.prepend(b);
    }
    if (choices[it.id]) button(actions,'Undo decision','link',()=>decide(null));
  }
  function select(tab) {filter=tab;current=null;render();}
  function toExport() {
    if (records('pending').length || !report.rows) return;
    const {ready,held,repeats}=summary();
    $('out-label').textContent=report.files+' files · '+report.rows+' source records';
    $('out-title').textContent=ready.length+(ready.length===1?' contact ready':' contacts ready');
    $('stats').textContent=ready.length+' included  ·  '+held+' held  ·  '+repeats+' repeats removed';
    $('export-note').textContent='The spreadsheet contains approved contacts. The log accounts for every source record.';
    $('rows').replaceChildren();
    for(const it of ready) {
      const row = add($('rows'),'tr');
      for(const field of columns) add(row,'td',it.fields[field]);
    }
    for (const b of all('[data-download]')) b.disabled=!ready.length && b.dataset.download!=='log';
    screen('export');
  }
  async function load(files) {
    if (busy) return;
    busy=true; message();
    const label=$('sample').textContent;
    $('sample').disabled=true; $('files').disabled=true; $('sample').textContent='Reading files…';
    try {
      report=await io.read(files); choices={};current=null;
      warnings();screen('review');select(records('pending').length?'pending':'approved');
    } catch (e) {message(e.message);}
    finally {busy=false;$('sample').disabled=false;$('sample').textContent=label;$('files').disabled=false;$('files').value='';}
  }
  if (io.demo) {
    $('mode').textContent='Interactive sample'; $('import').hidden=true;
    $('scope').textContent='Explore a saved Python run. To process your own documents, ';
    add($('scope'),'a','get the local app').href='https://github.com/raoul135/PDF-DOCX-Contact-Extractor';
    $('privacy').textContent='Fictional data only · Decisions stay in this tab';
  }
  $('sample').onclick=()=>load(null);
  $('files').onchange=e=>{if(e.target.files.length) load([...e.target.files]);};
  for (const type of ['dragenter','dragover','drop','dragleave']) {
    window.addEventListener(type,e=>{
      e.preventDefault();
      if (io.demo || !$('review').hidden || !$('export').hidden) return;
      $('drop').classList.toggle('over',type==='dragenter'||type==='dragover');
      if (type==='drop' && e.dataTransfer.files.length) load([...e.dataTransfer.files]);
    });
  }
  for (const b of all('[data-tab]')) b.onclick=()=>select(b.dataset.tab);
  for (const b of all('.restart')) b.onclick=async()=>{
    if(Object.keys(choices).length && !window.confirm('Clear this batch and all its review choices?')) return;
    try{await io.clear(report);}catch(e){message(e.message);return;}
    report=null; choices={};current=null;
    for(const id of ['items','detail','warnings','out-warnings','rows']) $(id).replaceChildren();
    screen('home');
  };
  $('finish').onclick=toExport;
  $('back').onclick=()=>{screen('review');select('approved');};
  for (const b of all('[data-download]')) b.onclick=async()=>{
    const format=b.dataset.download;
    b.disabled=true;message();
    try {
      const blob=await io.download(report,choices,format);
      const a=add(document.body,'a');
      a.href=URL.createObjectURL(blob);
      a.download=format==='log'?'decision-log.csv':'contacts.'+format;
      a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),30000);
      $('export-note').textContent='Prepared '+a.download+' · '+(format==='log'?report.rows+' source records':records('approved').length+' contacts')+'.';
    } catch(e) {message(e.message);}finally{b.disabled=false;}
  };
  screen('home');
})();
