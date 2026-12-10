/* Helios Desk - phone app for Sabhya's email-driven matters.
   Data lives in OneDrive "<FOLDER>/data" (written by Claude's jobs).
   Every action taken here becomes one small JSON file in "<FOLDER>/inbox",
   which Claude's sync (state changes) and brain (action points) pick up.
   Works offline: data is cached and actions queue until the phone is online. */
(function(){
"use strict";
var C = window.HD_CONFIG || {};
var LS = {
  get:function(k,d){ try{ var v=localStorage.getItem('hd_'+k); return v==null?d:JSON.parse(v); }catch(e){ return d; } },
  set:function(k,v){ try{ localStorage.setItem('hd_'+k, JSON.stringify(v)); }catch(e){} }
};
var S = {
  data: LS.get('data', null),          // {generatedAt, tasks:[], team:[]}
  brief: LS.get('brief', null),        // {generatedAt, headline, focus:[], quickWins:[], risks:[], waiting:[]}
  results: LS.get('results', {items:[]}),
  queue: LS.get('queue', []),          // actions not yet uploaded
  log: LS.get('log', []),              // actions taken on this phone (last 300), used as an overlay
  seen: LS.get('seen', {}),            // result ids already looked at
  tab: LS.get('tab', 'today'),
  filter: LS.get('filter', 'mine'),
  person: '', q: '',
  lastLoad: LS.get('lastLoad', null), loading:false, online:navigator.onLine
};
var $ = function(id){ return document.getElementById(id); };
function esc(s){ return String(s==null?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];}); }
function safeUrl(u){ return /^https:\/\//i.test(u||'') ? u : ''; }
function toast(m,ms){ var t=document.createElement('div'); t.className='toast'; t.textContent=m; document.body.appendChild(t); setTimeout(function(){ t.remove(); }, ms||2600); }
function uid(){ return Date.now().toString(36)+Math.random().toString(36).slice(2,7); }
function nowIso(){ return new Date().toISOString(); }
function ago(iso){ if(!iso) return ''; var s=(Date.now()-new Date(iso).getTime())/1000; if(isNaN(s)) return '';
  if(s<90) return 'just now'; if(s<3600) return Math.round(s/60)+' min ago'; if(s<86400) return Math.round(s/3600)+' h ago'; return Math.round(s/86400)+' d ago'; }
function dshort(iso){ if(!iso) return ''; var d=new Date(iso); if(isNaN(d)) return ''; return d.toLocaleDateString('en-IN',{day:'numeric',month:'short'}); }

/* ------------------------------------------------------------------ auth + graph */
var msalApp=null, account=null;
function clientId(){ return C.CLIENT_ID || LS.get('clientId',''); }
function redirectUri(){ return location.origin + location.pathname.replace(/index\.html$/,''); }
function initAuth(){
  if(!window.msal || !clientId()) return Promise.resolve(null);
  msalApp = new msal.PublicClientApplication({
    auth:{ clientId:clientId(), authority:C.AUTHORITY, redirectUri:redirectUri(), navigateToLoginRequestUrl:false },
    cache:{ cacheLocation:'localStorage', storeAuthStateInCookie:false }
  });
  return msalApp.handleRedirectPromise().then(function(r){
    if(r && r.account) account=r.account;
    if(!account){ var a=msalApp.getAllAccounts(); if(a.length) account=a[0]; }
    return account;
  }).catch(function(e){ console.error(e); toast('Sign-in failed: '+(e.errorMessage||e.message||e)); return null; });
}
function signIn(){ if(!msalApp) return; msalApp.loginRedirect({scopes:C.SCOPES, prompt:'select_account'}); }
function token(){
  if(!msalApp || !account) return Promise.reject(new Error('signed_out'));
  return msalApp.acquireTokenSilent({scopes:C.SCOPES, account:account}).then(function(r){ return r.accessToken; })
    .catch(function(e){
      if(e instanceof msal.InteractionRequiredAuthError){ msalApp.acquireTokenRedirect({scopes:C.SCOPES, account:account}); }
      throw e;
    });
}
var G='https://graph.microsoft.com/v1.0/me/drive/root:/';
function gpath(p){ return G + encodeURIComponent(C.FOLDER) + '/' + p.split('/').map(encodeURIComponent).join('/'); }
function gread(p){
  return token().then(function(tk){
    return fetch(gpath(p)+'?select=id,lastModifiedDateTime,@microsoft.graph.downloadUrl',{headers:{Authorization:'Bearer '+tk}});
  }).then(function(r){
    if(r.status===404) return null;
    if(!r.ok) throw new Error('OneDrive '+r.status);
    return r.json().then(function(m){
      var u=m['@microsoft.graph.downloadUrl']; if(!u) throw new Error('no download url');
      return fetch(u,{cache:'no-store'}).then(function(x){ if(!x.ok) throw new Error('download '+x.status); return x.json(); });
    });
  });
}
function gwrite(p,obj){
  return token().then(function(tk){
    return fetch(gpath(p)+':/content?@microsoft.graph.conflictBehavior=replace',{method:'PUT',
      headers:{Authorization:'Bearer '+tk,'Content-Type':'application/json'}, body:JSON.stringify(obj)});
  }).then(function(r){ if(!r.ok) throw new Error('upload '+r.status); return true; });
}

/* ------------------------------------------------------------------ data */
function load(quiet){
  if(S.loading || !account) return Promise.resolve();
  S.loading=true; setSync();
  return Promise.all([gread('data/tasks.json'), gread('data/brief.json').catch(function(){return null;}), gread('data/results.json').catch(function(){return null;})])
  .then(function(r){
    if(r[0] && Array.isArray(r[0].tasks)){ S.data=r[0]; LS.set('data',S.data); }
    if(r[1]){ S.brief=r[1]; LS.set('brief',S.brief); }
    if(r[2] && Array.isArray(r[2].items)){ S.results=r[2]; LS.set('results',S.results); }
    S.lastLoad=nowIso(); LS.set('lastLoad',S.lastLoad);
    trimLog();
  }).catch(function(e){ if(!quiet) toast(e.message==='signed_out'?'Please sign in again':'Could not reach OneDrive: '+e.message); })
  .then(function(){ S.loading=false; flush(); render(); });
}
function trimLog(){
  // keep phone actions newer than the data snapshot (not yet reflected) plus a short tail
  var g=(S.data&&S.data.generatedAt)||'';
  S.log=S.log.filter(function(a){ return a.at>g || (Date.now()-new Date(a.at).getTime())<3*86400000; }).slice(-300);
  LS.set('log',S.log);
}
function flush(){
  if(!S.queue.length || !account || !navigator.onLine) { setSync(); return Promise.resolve(); }
  var a=S.queue[0];
  return gwrite('inbox/act-'+a.at.replace(/[:.]/g,'-')+'-'+a.id+'.json', a).then(function(){
    S.queue.shift(); LS.set('queue',S.queue); setSync();
    return flush();
  }).catch(function(e){ setSync(); });
}
function act(type, taskId, extra){
  var a=Object.assign({id:uid(), type:type, taskId:taskId||null, at:nowIso(), device:'phone'}, extra||{});
  S.queue.push(a); LS.set('queue',S.queue);
  S.log.push(a); LS.set('log',S.log);
  render(); flush();
  return a;
}

/* overlay: the snapshot plus this phone's actions taken after it was generated */
function team(){ return (S.data&&S.data.team)||[]; }
function tasksView(){
  var base=(S.data&&S.data.tasks)||[], g=(S.data&&S.data.generatedAt)||'';
  var reported={}; ((S.results&&S.results.items)||[]).forEach(function(r){ reported[r.id]=1; });
  var by={}, out=base.map(function(t){ var c=Object.assign({},t); c.notes=(t.notes||[]).slice(); c.asks=[]; by[c.id]=c; return c; });
  S.log.forEach(function(a){
    if(a.at<=g && a.type!=='ask') return;
    var t=a.taskId&&by[a.taskId];
    if(a.type==='ask'){ if(t && !reported[a.id]) t.asks.push(a); return; }
    if(!t) return;
    if(a.type==='done'){ t.status='completed'; t.closeKind='you'; t.completedAt=a.at; t._local=true; }
    else if(a.type==='reopen'){ t.status='pending'; t._local=true; }
    else if(a.type==='snooze'){ t.snoozeUntil=a.value; t._local=true; }
    else if(a.type==='assign'){ t.assignee=a.value; t._local=true; }
    else if(a.type==='priority'){ t.priority=a.value; t._local=true; }
    else if(a.type==='note'){ t.notes.push({at:a.at,text:a.text}); }
  });
  return out;
}
function holder(t){ return t.assignee || t.suggested || ''; }
function isOpen(t){ return t.status==='pending' && !t.muted; }
function snoozed(t){ return t.snoozeUntil && t.snoozeUntil > nowIso(); }
function forMe(t){ var h=holder(t); return isOpen(t) && !snoozed(t) && t.lens!=='waiting' && (!h || /^sabhya/i.test(h)); }
var PR={urgent:0,medium:1,low:2};
function rank(a,b){
  var s=function(t){ return (t.priority==='urgent'?0:t.priority==='medium'?10:20) - (t.hardDate?3:0) - (t.lens==='escalation'?4:0) - (t.lens==='revenue'?1:0); };
  return s(a)-s(b) || (b.lastEmailAt||'').localeCompare(a.lastEmailAt||'');
}
function resultsFor(taskId){ return ((S.results&&S.results.items)||[]).filter(function(r){ return r.taskId===taskId; }); }

/* ------------------------------------------------------------------ render */
function setSync(){
  var el=$('sync'); if(!el) return;
  var q=S.queue.length;
  el.innerHTML = S.loading ? 'Syncing…' :
    (!account ? 'Signed out' : ((S.data&&S.data.generatedAt)?'Mail '+esc(ago(S.data.generatedAt)):'No data yet') +
     (q? '<br><b style="color:var(--accent)">'+q+' change'+(q>1?'s':'')+' waiting to upload</b>' : (navigator.onLine?'':'<br>Offline')));
}
function render(){
  setSync();
  document.querySelectorAll('nav.bar [data-tab]').forEach(function(b){ if(b.dataset.tab===S.tab) b.setAttribute('aria-current','page'); else b.removeAttribute('aria-current'); });
  var unseen=((S.results&&S.results.items)||[]).filter(function(r){ return (r.status==='done'||r.status==='needs_you') && !S.seen[r.id]; }).length;
  var bd=$('badge'); bd.hidden=!unseen; bd.textContent=unseen;
  var v=$('view');
  if(!clientId()){ v.innerHTML=setupHtml(); bindSetup(); return; }
  if(!account){ v.innerHTML='<div class="setup"><p class="hello">Sign in with your Helios Global Microsoft account</p><p class="sub">Helios Desk reads the task list Claude keeps in your OneDrive and drops your decisions back there.</p><p style="margin-top:18px"><button class="btn primary block" id="signin">Sign in with Microsoft</button></p></div>'; $('signin').onclick=signIn; return; }
  if(!S.data){ v.innerHTML='<div class="empty"><b>Waiting for the first task list</b>Claude writes it to OneDrive on its next sync (every 10 minutes).</div>'; return; }
  var all=tasksView();
  if(S.tab==='today') v.innerHTML=todayHtml(all);
  else if(S.tab==='tasks') v.innerHTML=tasksHtml(all);
  else if(S.tab==='team') v.innerHTML=teamHtml(all);
  else v.innerHTML=claudeHtml(all);
  bindView();
}
function card(t, extra){
  var h=holder(t), who=h&&!/^sabhya/i.test(h)?'<span class="chip who"'+(t.assignee?'':' style="opacity:.75" title="Named in the email"')+'>'+esc(h.split(' ')[0])+'</span>':'';
  var asks=t.asks&&t.asks.length?'<span class="chip claude">Claude: '+t.asks.length+'</span>':'';
  var res=resultsFor(t.id).filter(function(r){return r.status==='done'||r.status==='needs_you';}).length?'<span class="chip claude">Claude replied</span>':'';
  return '<button class="card" data-open="'+esc(t.id)+'">'+
    '<div class="t">'+esc(t.title)+'</div>'+(extra||'')+
    '<div class="meta">'+(t.priority==='urgent'?'<span class="chip urgent">urgent</span>':t.priority==='low'?'<span class="chip low">low</span>':'')+
      (t.hardDate?'<span class="chip date">dated</span>':'')+who+asks+res+
      (snoozed(t)?'<span class="chip">until '+esc(dshort(t.snoozeUntil))+'</span>':'')+
      (t._local?'<span class="chip pending">updating</span>':'')+
      '<span class="chip">'+esc(t.client||'')+'</span><span class="chip">'+esc(dshort(t.lastEmailAt))+'</span></div></button>';
}
function todayHtml(all){
  var open=all.filter(isOpen), mine=open.filter(forMe);
  var urgent=mine.filter(function(t){return t.priority==='urgent';}).length;
  var dated=mine.filter(function(t){return t.hardDate;}).length;
  var waiting=open.filter(function(t){var h=holder(t); return t.lens==='waiting'||(h&&!/^sabhya/i.test(h));}).length;
  var closed7=all.filter(function(t){ return t.status==='completed' && (Date.now()-new Date(t.completedAt||0).getTime())<7*86400000; }).length;
  var h=new Date().getHours(), greet=h<12?'Good morning':h<17?'Good afternoon':'Good evening';
  var b=S.brief||{}, by={}; all.forEach(function(t){ by[t.id]=t; });
  var focus=(b.focus||[]).filter(function(f){ return by[f.taskId] && isOpen(by[f.taskId]) && !snoozed(by[f.taskId]); });
  var html='<p class="hello">'+greet+', Sabhya.</p><p class="sub">'+esc(b.headline || (mine.length+' matters need you; '+urgent+' are urgent.'))+'</p>'+
    '<div class="stats"><div class="stat"><b>'+mine.length+'</b><span>for you</span></div><div class="stat u"><b>'+urgent+'</b><span>urgent</span></div>'+
    '<div class="stat w"><b>'+waiting+'</b><span>with others</span></div><div class="stat c"><b>'+closed7+'</b><span>closed 7d</span></div></div>'+
    '<button class="btn primary block" id="triage" style="margin-top:10px">Clear my desk by voice</button>';
  if(focus.length){
    html+='<h2>Claude\'s plan for today</h2>'+focus.map(function(f){ return card(by[f.taskId],
      (f.why?'<div class="why">'+esc(f.why)+'</div>':'')+(f.next?'<div class="next">'+esc(f.next)+'</div>':'')); }).join('');
    if(b.generatedAt) html+='<p class="hint">Plan written by Claude '+esc(ago(b.generatedAt))+'.</p>';
  } else {
    html+='<h2>Top of the pile</h2>'+mine.slice().sort(rank).slice(0,8).map(function(t){return card(t);}).join('');
  }
  if(b.risks&&b.risks.length) html+='<h2>Deadlines and risks</h2>'+b.risks.map(function(r){ return by[r.taskId]&&isOpen(by[r.taskId])?card(by[r.taskId],'<div class="why">'+esc(r.note||'')+'</div>'):''; }).join('');
  if(b.quickWins&&b.quickWins.length) html+='<h2>Two-minute wins</h2>'+b.quickWins.map(function(r){ return by[r.taskId]&&isOpen(by[r.taskId])?card(by[r.taskId],'<div class="why">'+esc(r.note||'')+'</div>'):''; }).join('');
  return html;
}
var FILTERS=[['mine','For me'],['urgent','Urgent'],['escalation','Escalations'],['revenue','Money'],['delivery','Client work'],['waiting','With others'],['admin','Admin'],['snoozed','Snoozed'],['closed','Closed']];
function tasksHtml(all){
  var q=S.q.toLowerCase(), f=S.filter;
  var list=all.filter(function(t){
    if(f==='closed') return t.status==='completed';
    if(!isOpen(t)) return false;
    if(f==='snoozed') return snoozed(t);
    if(snoozed(t)) return false;
    if(f==='all') return true;
    if(f==='mine') return forMe(t);
    if(f==='urgent') return t.priority==='urgent';
    if(f==='waiting'){ var h=holder(t); return t.lens==='waiting'||(h&&!/^sabhya/i.test(h)); }
    return t.lens===f;
  }).filter(function(t){
    if(S.person) return holder(t)===S.person;
    return !q || (t.title+' '+t.client+' '+(t.summary||'')+' '+(t.assignee||'')+' '+(t.responsiblePerson||'')).toLowerCase().indexOf(q)>=0;
  });
  list.sort(f==='closed'?function(a,b){return (b.completedAt||'').localeCompare(a.completedAt||'');}:rank);
  return '<input class="search" id="q" type="search" placeholder="Search matters, clients, people" value="'+esc(S.q)+'">'+
    '<div class="rail" role="group" aria-label="Filter">'+FILTERS.map(function(x){ return '<button class="pill" data-filter="'+x[0]+'" aria-pressed="'+(f===x[0]&&!S.person)+'">'+x[1]+'</button>'; }).join('')+'</div>'+
    (S.person?'<p class="sub" style="margin:4px 2px 8px">With <b>'+esc(S.person)+'</b> · <button class="pill" data-person="">Show all</button></p>':'')+
    (list.length? list.slice(0,150).map(function(t){return card(t, f==='closed'&&t.closeReason?'<div class="why">'+esc(t.closeReason)+'</div>':'');}).join('') : '<div class="empty"><b>Nothing here</b>Try another filter.</div>');
}
function teamHtml(all){
  var open=all.filter(function(t){ return isOpen(t)&&!snoozed(t); });
  var counts={}; open.forEach(function(t){ var k=holder(t); counts[k]=(counts[k]||0)+1; });
  var names=team().map(function(m){return m.name;});
  Object.keys(counts).forEach(function(k){ if(k&&names.indexOf(k)<0) names.push(k); });
  names.sort(function(a,b){ return (counts[b]||0)-(counts[a]||0) || a.localeCompare(b); });
  return '<p class="hello">Team</p><p class="sub">Open matters by who holds them. Assign from any matter, or say "give this to Ritu".</p><h2>People</h2>'+
    names.map(function(n){ var u=open.filter(function(t){return holder(t)===n&&t.priority==='urgent';}).length;
      return '<button class="card" data-person="'+esc(n)+'"><div class="t">'+esc(n)+'</div><div class="meta"><span class="chip">'+(counts[n]||0)+' open</span>'+(u?'<span class="chip urgent">'+u+' urgent</span>':'')+'</div></button>'; }).join('')+
    '<button class="card" data-person="__none"><div class="t">Not assigned</div><div class="meta"><span class="chip">'+(counts['']||0)+' open</span></div></button>';
}
function claudeHtml(all){
  var by={}; all.forEach(function(t){ by[t.id]=t; });
  var items=((S.results&&S.results.items)||[]).slice().sort(function(a,b){ return (b.doneAt||b.at||'').localeCompare(a.doneAt||a.at||''); });
  var known={}; items.forEach(function(r){ known[r.id]=1; });
  var pending=S.log.filter(function(a){ return a.type==='ask' && !known[a.id]; }).reverse();
  var lab={queued:'Queued',working:'Claude is on it',done:'Done',needs_you:'Needs you',failed:'Could not finish'};
  var h='<p class="hello">Claude</p><p class="sub">Action points you have handed over. Claude works through them every 20 minutes and reports back here.</p>'+
    '<div class="block"><div class="lab">New action point</div><textarea class="ask" id="newask" placeholder="e.g. Draft the fee reminder to Kering for Rs 40,200 and put a follow-up on my calendar for Monday"></textarea>'+
    '<div class="row" style="margin-top:8px"><button class="btn" data-dictate="newask">Speak</button><button class="btn primary" id="sendnew">Send to Claude</button></div></div>';
  if(pending.length) h+='<h2>On the way</h2>'+pending.map(function(a){ var t=by[a.taskId];
    return '<div class="card"><div class="t">'+esc(a.text)+'</div><div class="meta"><span class="chip pending">'+(S.queue.some(function(q){return q.id===a.id;})?'waiting to upload':'with Claude')+'</span>'+(t?'<span class="chip">'+esc(t.client||'')+'</span>':'')+'</div></div>'; }).join('');
  h+='<h2>Reports</h2>'+(items.length?items.map(function(r){
    var t=by[r.taskId], cls=r.status==='done'?'':r.status==='needs_you'?' q':' wait';
    var links=(r.links||[]).map(function(l){ var u=safeUrl(l.url); return u?'<a href="'+esc(u)+'" target="_blank" rel="noopener">'+esc(l.label||'Open')+'</a>':''; }).join(' · ');
    return '<div class="card" data-result="'+esc(r.id)+'"><div class="t">'+esc(r.text||'')+'</div>'+(t?'<div class="why">'+esc(t.title)+'</div>':'')+
      '<div class="result'+cls+'"><b>'+esc(lab[r.status]||r.status)+'.</b> '+esc(r.summary||'')+(r.question?'<br><b>Question:</b> '+esc(r.question):'')+(links?'<br>'+links:'')+'</div>'+
      (t?'<div class="row" style="margin-top:8px"><button class="btn" data-open="'+esc(t.id)+'">Open matter</button></div>':'')+'</div>';
  }).join(''):'<div class="empty"><b>No reports yet</b>Ask from any matter, or use the mic.</div>');
  setTimeout(function(){ items.forEach(function(r){ if(r.status==='done'||r.status==='needs_you') S.seen[r.id]=1; }); LS.set('seen',S.seen); var bd=$('badge'); bd.hidden=true; },1500);
  return h;
}

/* ------------------------------------------------------------------ task sheet */
function openTask(id){
  var t=tasksView().filter(function(x){return x.id===id;})[0]; if(!t) return;
  var res=resultsFor(id), open=isOpen(t);
  var trail=(t.trail||[]).map(function(e){ var u=safeUrl(e.link);
    return '<div><small>'+esc(dshort(e.at))+' · '+(e.dir==='out'?'you':'in')+'</small> '+esc(e.subject||'')+(e.gist?'<br><span style="color:var(--muted)">'+esc(e.gist)+'</span>':'')+(u?' <a href="'+esc(u)+'" target="_blank" rel="noopener">open</a>':'')+'</div>'; }).join('');
  var ppl=team().map(function(m){ return '<button data-assign="'+esc(m.name)+'"'+(t.assignee===m.name?' style="border-color:var(--ok);color:var(--ok)"':'')+'>'+esc(m.name.split(' ')[0])+'</button>'; }).join('');
  var link=safeUrl(t.webLink);
  var h='<div class="scrim" data-close></div><div class="sheet" role="dialog" aria-modal="true" aria-label="Matter"><div class="grab"></div>'+
    '<h3>'+esc(t.title)+'</h3><div class="meta"><span class="chip">'+esc(t.client||'')+'</span>'+(t.priority==='urgent'?'<span class="chip urgent">urgent</span>':'')+(t.hardDate?'<span class="chip date">dated</span>':'')+(holder(t)?'<span class="chip who">'+esc(holder(t))+(t.assignee?'':' (named in mail)')+'</span>':'')+'<span class="chip">'+(t.emailCount||1)+' mails</span></div>'+
    (open? '<div class="row" style="margin-top:12px"><button class="btn ok" data-do="done">Done</button><button class="btn" data-do="snooze:1">Tomorrow</button><button class="btn" data-do="snooze:3">3 days</button><button class="btn" data-do="snooze:7">Next week</button></div>'
         : '<div class="block"><div class="lab">Closed</div>'+esc(t.closeReason||'')+'<div class="row" style="margin-top:8px"><button class="btn" data-do="reopen">Reopen</button></div></div>')+
    '<div class="block"><div class="lab">Ask Claude to act on this</div><textarea class="ask" id="ask" placeholder="e.g. Reply to Shivani that FAMS users are free up to 3, raise the balance invoice and send me the draft"></textarea>'+
      '<div class="row" style="margin-top:8px"><button class="btn" data-dictate="ask">Speak</button><button class="btn primary" data-do="ask">Send to Claude</button></div>'+
      t.asks.map(function(a){ return '<div class="result wait"><b>Sent '+esc(ago(a.at))+':</b> '+esc(a.text)+'</div>'; }).join('')+
      res.map(function(r){ var links=(r.links||[]).map(function(l){var u=safeUrl(l.url); return u?'<a href="'+esc(u)+'" target="_blank" rel="noopener">'+esc(l.label||'Open')+'</a>':'';}).join(' · ');
        return '<div class="result'+(r.status==='done'?'':r.status==='needs_you'?' q':' wait')+'"><b>'+esc(r.text||'')+'</b><br>'+esc(r.summary||'')+(r.question?'<br><b>Question:</b> '+esc(r.question):'')+(links?'<br>'+links:'')+'</div>'; }).join('')+
    '</div>'+
    (t.summary?'<div class="block"><div class="lab">Where it stands</div>'+esc(t.summary)+'</div>':'')+
    ((t.actionables||[]).length?'<div class="block"><div class="lab">Open points</div><ul>'+t.actionables.map(function(a){return '<li>'+esc(a)+'</li>';}).join('')+'</ul></div>':'')+
    (t.notes.length?'<div class="block"><div class="lab">Your notes</div>'+t.notes.map(function(n){return '<div style="margin:4px 0">'+esc(n.text)+' <small style="color:var(--muted)">'+esc(dshort(n.at))+'</small></div>';}).join('')+'</div>':'')+
    '<div class="block"><div class="lab">Who holds it</div><div class="people">'+ppl+'</div>'+
      '<div class="lab" style="margin-top:12px">Priority</div><div class="people"><button data-prio="urgent">Urgent</button><button data-prio="medium">Medium</button><button data-prio="low">Low</button></div></div>'+
    (trail?'<div class="block"><div class="lab">Email trail</div><div class="trail">'+trail+'</div></div>':'')+
    (link?'<div class="row" style="margin-top:12px"><a class="btn block" href="'+esc(link)+'" target="_blank" rel="noopener">Open latest email in Outlook</a></div>':'')+
    '<div class="row" style="margin-top:8px"><button class="btn block" data-close>Close</button></div></div>';
  var L=$('layer'); L.innerHTML=h;
  L.querySelectorAll('[data-close]').forEach(function(b){ b.onclick=closeLayer; });
  L.querySelectorAll('[data-dictate]').forEach(function(b){ b.onclick=function(){ dictateInto(b.dataset.dictate); }; });
  L.querySelectorAll('[data-assign]').forEach(function(b){ b.onclick=function(){ act('assign',id,{value:b.dataset.assign}); toast('Given to '+b.dataset.assign); openTask(id); }; });
  L.querySelectorAll('[data-prio]').forEach(function(b){ b.onclick=function(){ act('priority',id,{value:b.dataset.prio}); toast('Priority '+b.dataset.prio); openTask(id); }; });
  L.querySelectorAll('[data-do]').forEach(function(b){ b.onclick=function(){
    var d=b.dataset.do;
    if(d==='done'){ act('done',id); toast('Marked done'); closeLayer(); }
    else if(d==='reopen'){ act('reopen',id); toast('Reopened'); openTask(id); }
    else if(d.indexOf('snooze:')===0){ var n=+d.split(':')[1]; act('snooze',id,{value:inDays(n)}); toast('Back on '+dshort(inDays(n))); closeLayer(); }
    else if(d==='ask'){ var v=($('ask').value||'').trim(); if(!v){ toast('Say or type what Claude should do'); return; } act('ask',id,{text:v}); toast('Sent to Claude'); openTask(id); }
  }; });
}
function closeLayer(){ $('layer').innerHTML=''; render(); }
function inDays(n){ var d=new Date(); d.setDate(d.getDate()+n); d.setHours(9,0,0,0); return d.toISOString(); }

/* ------------------------------------------------------------------ voice */
var SR=window.SpeechRecognition||window.webkitSpeechRecognition;
function speak(text){
  return new Promise(function(res){
    if(!('speechSynthesis' in window) || LS.get('mute',false)){ res(); return; }
    try{
      speechSynthesis.cancel();
      var u=new SpeechSynthesisUtterance(text); u.lang=C.SPEECH_LANG||'en-IN'; u.rate=1.05;
      var vs=speechSynthesis.getVoices().filter(function(v){ return /en[-_](IN|GB)/i.test(v.lang); }); if(vs.length) u.voice=vs[0];
      u.onend=res; u.onerror=res; speechSynthesis.speak(u);
      setTimeout(res, Math.min(20000, 1200+text.length*70));
    }catch(e){ res(); }
  });
}
function listen(onPartial){
  return new Promise(function(res,rej){
    if(!SR){ rej(new Error('no_speech')); return; }
    var r=new SR(); r.lang=C.SPEECH_LANG||'en-IN'; r.interimResults=true; r.maxAlternatives=1; r.continuous=false;
    var finalText='', done=false;
    r.onresult=function(e){ var s=''; for(var i=e.resultIndex;i<e.results.length;i++){ if(e.results[i].isFinal) finalText+=e.results[i][0].transcript; else s+=e.results[i][0].transcript; } if(onPartial) onPartial(finalText+s); };
    r.onerror=function(e){ if(!done){ done=true; rej(new Error(e.error||'speech_error')); } };
    r.onend=function(){ if(!done){ done=true; res(finalText.trim()); } };
    try{ r.start(); }catch(e){ rej(e); }
    listen.stop=function(){ try{ r.stop(); }catch(e){} };
  });
}
function dictateInto(id){
  var el=$(id); if(!el) return;
  if(!SR){ el.focus(); toast('Tap the mic on your keyboard to dictate'); return; }
  toast('Listening…',1500);
  listen(function(p){ el.value=p; }).then(function(t){ if(t) el.value=t; }).catch(function(e){ el.focus(); toast(e.message==='not-allowed'?'Allow the microphone for this app in your phone settings':'Did not catch that - try again or type'); });
}

/* parse what was said into actions */
var DAYS=['sunday','monday','tuesday','wednesday','thursday','friday','saturday'];
function whenFrom(s){
  var d=new Date(); d.setHours(9,0,0,0); var m;
  if(/\btoday\b|this evening|tonight/.test(s)){ d.setHours(18); return d.toISOString(); }
  if(/day after tomorrow/.test(s)){ d.setDate(d.getDate()+2); return d.toISOString(); }
  if(/\btomorrow\b/.test(s)){ d.setDate(d.getDate()+1); return d.toISOString(); }
  if(/next week/.test(s)){ d.setDate(d.getDate()+((8-d.getDay())%7||7)); return d.toISOString(); }
  if(/end of (the )?week|weekend/.test(s)){ d.setDate(d.getDate()+((5-d.getDay()+7)%7||7)); return d.toISOString(); }
  if((m=s.match(/in (\d+|a|one|two|three|four|five|six|seven|ten) (day|days|week|weeks)/))){
    var w={a:1,one:1,two:2,three:3,four:4,five:5,six:6,seven:7,ten:10}, n=isNaN(+m[1])?w[m[1]]:+m[1]; d.setDate(d.getDate()+n*(/week/.test(m[2])?7:1)); return d.toISOString(); }
  for(var i=0;i<7;i++){ if(new RegExp('\\b'+DAYS[i]+'\\b').test(s)){ d.setDate(d.getDate()+((i-d.getDay()+7)%7||7)); return d.toISOString(); } }
  d.setDate(d.getDate()+1); return d.toISOString();
}
function person(word){
  word=(word||'').toLowerCase().replace(/[^a-z]/g,''); if(!word || word==='claude' || word==='me') return null;
  var hit=team().filter(function(m){ var p=m.name.toLowerCase().split(' '); return p[0]===word || p.join('')===word || (m.aliases||[]).indexOf(word)>=0; });
  return hit.length===1?hit[0]:null;
}
var ASK_START=/^(?:hey |ok )?claude[,:]?\s+|^(?:please\s+)?(draft|reply|write|send|prepare|raise|create|schedule|set up|book|follow up|chase|check|find|look into|call|invoice|file|share|forward|update|review|compute|calculate|make)\b/;
function parse(utt, t){
  var s=utt.toLowerCase().replace(/[’']/g,"'").trim(), out=[];
  if(!s) return out;
  if(/^(next|skip|pass|move on)\b/.test(s)) return [{k:'next'}];
  if(/^(back|previous|go back)\b/.test(s)) return [{k:'prev'}];
  if(/^(stop|exit|that's all|that is all|finish|end|i'm done for now|done for now|quit)\b/.test(s)) return [{k:'stop'}];
  if(/^(repeat|again|say (it )?again|read (it )?again)\b/.test(s)) return [{k:'repeat'}];
  if(/^(details|more|read (the )?(summary|details)|what's (this|it) about|tell me more)\b/.test(s)) return [{k:'details'}];
  if(/what('s| is) (urgent|pending|due)|how many|what do i have/.test(s)) return [{k:'status'}];
  // keep any instruction for Claude whole; split only what comes before it
  var ai=s.search(/\b(?:hey |ok )?claude\b|\b(?:tell|ask|remind|have)\s+[a-z]+\s+to\b|\b(draft|reply|write|send|prepare|raise|schedule|chase|follow up|invoice|forward)\b/);
  var orig=utt.trim().replace(/[’']/g,"'");
  var head=ai>0?s.slice(0,ai):(ai===0?'':s), tail=ai>=0?orig.slice(ai):'';
  var SPLIT=/\b(?:and then|and also|then|also|and)\b|[.;,]/i;
  var heads=(ai>0?orig.slice(0,ai):(ai===0?'':orig)).split(SPLIT).map(function(x){return (x||'').trim();}).filter(Boolean);
  head.split(SPLIT).map(function(x){return x.trim();}).filter(Boolean).forEach(function(c,ix){
    var m, oc=heads[ix]||c;
    if(/\b(done|close (it|this)|mark (it |this )?(as )?(done|complete|completed)|completed|finished|sorted|handled|resolved|taken care of)\b/.test(c)) out.push({k:'done'});
    else if(/\b(reopen|open (it )?again)\b/.test(c)) out.push({k:'reopen'});
    else if(/\b(snooze|remind me|later|park (it|this)|defer|postpone|push (it|this))\b/.test(c)) out.push({k:'snooze', when:whenFrom(c)});
    else if((m=c.match(/\b(?:assign|give|hand|pass|delegate|send)\s+(?:it|this|that)?\s*(?:over\s+)?to\s+([a-z]+)/)) && person(m[1])) out.push({k:'assign', who:person(m[1]).name});
    else if((m=c.match(/^([a-z]+)\s+(?:will|should|can|to)\s+(?:handle|take|do|look)/)) && person(m[1])) out.push({k:'assign', who:person(m[1]).name});
    else if(/\b(urgent|high priority|top priority|priority one)\b/.test(c)) out.push({k:'priority', v:'urgent'});
    else if(/\b(low priority|not urgent|no rush)\b/.test(c)) out.push({k:'priority', v:'low'});
    else if((m=oc.match(/^(?:note|jot(?: it)? down|remember|add a note)[:,]?\s*(.+)/i))) out.push({k:'note', text:m[1]||oc});
    else out.push({k:'free', text:c});
  });
  if(tail){
    var m2=tail.match(/^(?:tell|ask|remind|have)\s+([A-Za-z]+)\s+to\s+(.+)/i);
    if(m2 && person(m2[1])){ var p=person(m2[1]); out.push({k:'assign', who:p.name}); out.push({k:'ask', text:'Email '+p.name+' asking '+(/^(him|her|them)\b/i.test(m2[2])?'':'them ')+'to '+m2[2]}); }
    else out.push({k:'ask', text:tail.replace(/^(?:hey |ok )?claude[,:]?\s*/i,'')});
  }
  // free text alone on a matter = an instruction for Claude
  var free=out.filter(function(x){return x.k==='free';});
  if(free.length && out.length===free.length) return [{k: t?'ask':'ask', text:utt.trim()}];
  return out.filter(function(x){return x.k!=='free';});
}
function matchTask(utt){
  var stop={the:1,a:1,an:1,on:1,for:1,of:1,to:1,and:1,it:1,this:1,that:1,one:1,mark:1,done:1,matter:1,task:1,is:1,with:1,from:1,please:1,claude:1};
  var w=utt.toLowerCase().replace(/[^a-z0-9 ]/g,' ').split(/\s+/).filter(function(x){return x.length>2&&!stop[x];});
  if(!w.length) return null;
  var best=null, bs=0, second=0;
  tasksView().filter(isOpen).forEach(function(t){
    var hay=(t.client+' '+t.title).toLowerCase(), s=0;
    w.forEach(function(x){ if(hay.indexOf(x)>=0) s+= (t.client||'').toLowerCase().indexOf(x)>=0?2:1; });
    if(s>bs){ second=bs; bs=s; best=t; } else if(s>second) second=s;
  });
  return (bs>=2 && bs>second) ? best : null;
}
/* apply parsed actions; returns the spoken confirmation */
function apply(actions, t, utt){
  var said=[];
  actions.forEach(function(a){
    if(!t && a.k!=='ask' && a.k!=='status') return;
    if(a.k==='done'){ act('done',t.id); said.push('Done'); }
    else if(a.k==='reopen'){ act('reopen',t.id); said.push('Reopened'); }
    else if(a.k==='snooze'){ act('snooze',t.id,{value:a.when}); said.push('Back on '+new Date(a.when).toLocaleDateString('en-IN',{weekday:'long'})); }
    else if(a.k==='assign'){ act('assign',t.id,{value:a.who}); said.push('Given to '+a.who.split(' ')[0]); }
    else if(a.k==='priority'){ act('priority',t.id,{value:a.v}); said.push('Marked '+a.v); }
    else if(a.k==='note'){ act('note',t.id,{text:a.text}); said.push('Noted'); }
    else if(a.k==='ask'){ act('ask',t?t.id:null,{text:a.text, heard:utt}); said.push('Claude will take care of it'); }
    else if(a.k==='status'){ var m=tasksView().filter(forMe); said.push(m.length+' matters need you, '+m.filter(function(x){return x.priority==='urgent';}).length+' urgent'); }
  });
  return said.join('. ');
}

/* voice screens */
var V={on:false, list:[], i:0};
function voiceShell(step, title, ctx){
  $('layer').innerHTML='<div class="voice" role="dialog" aria-modal="true" aria-label="Voice">'+
    '<div class="step">'+esc(step)+'</div><div class="vt" id="vt">'+esc(title)+'</div><div class="vc" id="vc">'+esc(ctx||'')+'</div>'+
    '<div class="heard" id="heard"><em>'+(SR?'Listening…':'Speech recognition is not available in this browser. Type below.')+'</em></div>'+
    (SR?'':'<input class="search" id="vtype" placeholder="Type a command, e.g. done, next, give it to Ritu" style="margin-top:8px">')+
    '<div class="said" id="said"></div>'+
    '<div class="hint">Say: <code>done</code> · <code>next</code> · <code>tomorrow</code> · <code>give it to Ritu</code> · <code>urgent</code> · <code>note …</code> · <code>tell Varun to …</code> · <code>Claude, draft …</code> · <code>stop</code></div>'+
    '<div class="ctrl"><button class="btn" id="vskip">Skip</button><button class="big" id="vmic" aria-label="Speak"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5 11a7 7 0 0 0 14 0M12 18v3"/></svg></button><button class="btn" id="vstop">Stop</button></div></div>';
  $('vstop').onclick=stopVoice; $('vskip').onclick=function(){ if(listen.stop) listen.stop(); V.skip=true; };
  $('vmic').onclick=function(){ turn(); };
  var vt=$('vtype'); if(vt) vt.onkeydown=function(e){ if(e.key==='Enter'){ handleHeard(vt.value); vt.value=''; } };
}
function stopVoice(){ V.on=false; if(listen.stop) listen.stop(); try{ speechSynthesis.cancel(); }catch(e){} $('mic').classList.remove('live'); closeLayer(); }
function current(){ return V.mode==='triage' ? V.list[V.i] : null; }
function present(){
  var t=current();
  if(V.mode==='triage'){
    if(!t){ voiceShell('All clear','That was the last one','Nice work.'); speak('That was the last one. Nice work.'); V.on=false; return Promise.resolve(); }
    voiceShell((V.i+1)+' of '+V.list.length+' · '+(t.client||''), t.title, (t.actionables&&t.actionables[0])||t.summary||'');
    return speak((t.client?t.client+'. ':'')+t.title);
  }
  voiceShell('Listening','What would you like to do?','Name a client or matter, or give Claude an action point.');
  return Promise.resolve();
}
function handleHeard(text){
  var t=current(), heard=$('heard'), said=$('said');
  if(heard) heard.textContent=text||'…';
  if(!text) return Promise.resolve('again');
  var acts=parse(text,t);
  if(acts.length===1 && acts[0].k==='stop'){ stopVoice(); return Promise.resolve('stop'); }
  if(acts.length===1 && acts[0].k==='next'){ V.i++; return Promise.resolve('next'); }
  if(acts.length===1 && acts[0].k==='prev'){ V.i=Math.max(0,V.i-1); return Promise.resolve('next'); }
  if(acts.length===1 && acts[0].k==='repeat'){ return Promise.resolve('repeat'); }
  if(acts.length===1 && acts[0].k==='details'){ var d=t?((t.summary||'')+' '+((t.actionables||[]).join('. '))):''; return speak(d||'No more detail on this one.').then(function(){return 'again';}); }
  if(!t){
    var m=matchTask(text);
    if(m && acts.some(function(a){return a.k!=='ask'&&a.k!=='status';})){ var r=apply(acts,m,text); if(said) said.textContent=r+' · '+m.title; return speak(r+'. '+m.client).then(function(){ return 'stop-soon'; }); }
    if(m && acts.length===1 && acts[0].k==='ask'){ act('ask',m.id,{text:text, heard:text}); if(said) said.textContent='Sent to Claude on: '+m.title; return speak('Sent to Claude, on '+(m.client||'that matter')).then(function(){return 'stop-soon';}); }
  }
  var msg=apply(acts,t,text)||'Sent to Claude';
  if(said) said.textContent=msg;
  return speak(msg).then(function(){
    var moved=acts.some(function(a){return a.k==='done'||a.k==='snooze'||(a.k==='assign');});
    if(V.mode==='triage' && moved){ V.i++; return 'next'; }
    return V.mode==='triage' ? 'again' : 'stop-soon';
  });
}
function turn(){
  if(!V.on) return;
  V.skip=false;
  $('mic').classList.add('live');
  var heard=$('heard');
  return listen(function(p){ if(heard) heard.innerHTML='<em>'+esc(p)+'</em>'; })
  .then(function(text){ $('mic').classList.remove('live'); if(V.skip){ V.i++; return 'next'; } return handleHeard(text); })
  .catch(function(e){ $('mic').classList.remove('live'); if(e.message==='no-speech') return 'again';
    if(e.message==='not-allowed'||e.message==='service-not-allowed'){ toast('Allow the microphone for this app in your phone settings'); return 'stop'; }
    if(e.message==='no_speech') return 'wait'; return 'again'; })
  .then(function(next){
    if(!V.on || next==='stop' || next==='wait') return;
    if(next==='stop-soon'){ setTimeout(stopVoice, 900); return; }
    if(next==='next') return present().then(turn);
    if(next==='repeat') return present().then(turn);
    return turn();
  });
}
function startTriage(){
  var all=tasksView(), by={}; all.forEach(function(t){by[t.id]=t;});
  var focus=((S.brief&&S.brief.focus)||[]).map(function(f){return by[f.taskId];}).filter(function(t){return t&&forMe(t);});
  var rest=all.filter(forMe).sort(rank).filter(function(t){ return focus.indexOf(t)<0; });
  V={on:true, mode:'triage', list:focus.concat(rest), i:0};
  present().then(turn);
}
function startCommand(){ V={on:true, mode:'command', list:[], i:0}; present().then(turn); }

/* ------------------------------------------------------------------ setup */
function setupHtml(){
  return '<div class="setup"><p class="hello">Set up Helios Desk</p><p class="sub">One-time step. Paste the Application (client) ID of the Microsoft Entra app registered for Helios Desk.</p>'+
    '<input id="cid" placeholder="00000000-0000-0000-0000-000000000000" autocomplete="off" spellcheck="false">'+
    '<button class="btn primary block" id="savecid">Save and sign in</button>'+
    '<ol class="ol"><li>Redirect URI to register (type: Single-page application):<br><code style="word-break:break-all">'+esc(redirectUri())+'</code></li><li>API permissions (delegated): User.Read, Files.ReadWrite</li></ol></div>';
}
function bindSetup(){ $('savecid').onclick=function(){ var v=($('cid').value||'').trim(); if(!/^[0-9a-f-]{36}$/i.test(v)){ toast('That does not look like a client ID'); return; } LS.set('clientId',v); location.reload(); }; }

/* ------------------------------------------------------------------ wiring */
function bindView(){
  var v=$('view');
  v.querySelectorAll('[data-open]').forEach(function(b){ b.onclick=function(e){ e.stopPropagation(); openTask(b.dataset.open); }; });
  v.querySelectorAll('[data-filter]').forEach(function(b){ b.onclick=function(){ S.filter=b.dataset.filter; S.person=''; LS.set('filter',S.filter); render(); }; });
  v.querySelectorAll('[data-person]').forEach(function(b){ b.onclick=function(){ var p=b.dataset.person; S.tab='tasks'; S.filter='all'; S.person=p==='__none'?'':p; if(p==='__none'){ S.filter='mine'; } LS.set('tab',S.tab); render(); }; });
  v.querySelectorAll('[data-dictate]').forEach(function(b){ b.onclick=function(){ dictateInto(b.dataset.dictate); }; });
  var q=$('q'); if(q){ q.oninput=function(){ S.q=q.value; var pos=q.selectionStart; render(); var n=$('q'); n.focus(); try{n.setSelectionRange(pos,pos);}catch(e){} }; }
  var tr=$('triage'); if(tr) tr.onclick=startTriage;
  var sn=$('sendnew'); if(sn) sn.onclick=function(){ var v2=($('newask').value||'').trim(); if(!v2){ toast('Say or type the action point first'); return; } var m=matchTask(v2); act('ask', m?m.id:null, {text:v2}); toast(m?'Sent to Claude on '+(m.client||'that matter'):'Sent to Claude'); render(); };
}
document.querySelectorAll('nav.bar [data-tab]').forEach(function(b){ b.onclick=function(){ S.tab=b.dataset.tab; S.person=''; LS.set('tab',S.tab); closeLayer(); window.scrollTo(0,0); }; });
$('mic').onclick=function(){ if(V.on){ stopVoice(); return; } if(!account){ toast('Sign in first'); return; } startCommand(); };
$('refresh').onclick=function(){ load(); };
window.addEventListener('online',function(){ S.online=true; flush(); load(true); });
window.addEventListener('offline',function(){ S.online=false; setSync(); });
document.addEventListener('visibilitychange',function(){ if(!document.hidden){ load(true); } });
setInterval(function(){ if(!document.hidden) load(true); }, (C.POLL_SECONDS||90)*1000);
if('serviceWorker' in navigator){ navigator.serviceWorker.register('sw.js').catch(function(){}); }
if('speechSynthesis' in window){ try{ speechSynthesis.getVoices(); }catch(e){} }
render();
initAuth().then(function(){ render(); if(account) load(); });
window.HD={parse:parse, whenFrom:whenFrom, matchTask:matchTask, S:S, tasksView:tasksView};
})();
