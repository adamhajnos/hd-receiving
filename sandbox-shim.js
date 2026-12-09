/* HD Backstage SANDBOX shim. Runs before the app. The app keeps its real code and screens; this file swaps its
 * backend for a fake one that lives in this browser, and moves its storage to a separate namespace.
 * Nothing here can write to the shop's sheet or Square. The ONLY call that reaches the real server is the
 * "Copy today's data" step, and it is hard-limited to three read actions (trove, kegload, expected). */
(function(){
const NS='sbx:', realLS=window.localStorage, realFetch=window.fetch.bind(window);
const SEED_OK={trove:1,kegload:1,expected:1};
/* 1. separate storage, so the live Backstage on this browser is never touched */
const fake={
  getItem:k=>realLS.getItem(NS+k), setItem:(k,v)=>realLS.setItem(NS+k,v), removeItem:k=>realLS.removeItem(NS+k),
  clear:()=>{ Object.keys(realLS).filter(k=>k.indexOf(NS)===0).forEach(k=>realLS.removeItem(k)); },
  key:i=>Object.keys(realLS).filter(k=>k.indexOf(NS)===0).map(k=>k.slice(NS.length))[i]||null,
  get length(){ return Object.keys(realLS).filter(k=>k.indexOf(NS)===0).length; }
};
Object.defineProperty(window,'localStorage',{value:fake,configurable:true});
const rd=(k,d)=>{ try{ const v=realLS.getItem(NS+k); return v===null?d:JSON.parse(v); }catch(e){ return d; } };
const wr=(k,v)=>realLS.setItem(NS+k,JSON.stringify(v));
const DB=()=>rd('sbx.db',null), SAVE=d=>wr('sbx.db',d);
const SNAP='sbx.snap';
const PINS={'1234':{name:'Adam',role:'manager'},'4321':{name:'Practice Staff',role:'staff'}};
const API_=()=>(window.HD_CONFIG&&window.HD_CONFIG.API_URL)||'';
const json=o=>new Response(JSON.stringify(o),{status:200,headers:{'Content-Type':'application/json'}});
const now=()=>new Date().toISOString(), today=()=>new Date().toLocaleDateString('en-CA');
const uid=p=>p+Date.now().toString(36)+Math.random().toString(36).slice(2,5);

/* 2. the fake server */
function serve(req){
  const a=req.action, db=DB();
  if(a==='login'){ const m=PINS[req.pin]; if(!m) throw new Error('Wrong PIN'); db.who=m.name; return {ok:true,name:m.name,role:m.role}; }
  if(a==='setpin') return {ok:true};
  const role=(PINS[req.pin]||{role:'manager'}).role, mgr=role==='manager';
  if(a==='today'){
    const e=db.log.filter(x=>x.date===today()).map(x=>({ts:x.ts,who:x.who,task:x.task,summary:x.summary}));
    if(!e.some(x=>x.task==='opening')) e.unshift({ts:new Date(Date.now()-3*3600e3).toISOString(),who:'Adam',task:'opening',summary:'Opened (sandbox: opening skipped).'});
    const lc=db.log.filter(x=>x.task==='noteclear').pop(), notes=db.log.filter(x=>x.task==='note'&&(!lc||x.ts>lc.ts)), n=notes[notes.length-1];
    return {ok:true,entries:e,note:n?{ts:n.ts,who:n.who,text:n.summary}:null};
  }
  if(a==='trove') return {ok:true,items:db.trove,covers:db.covers||{}};
  if(a==='kegload') return {ok:true,list:db.kegs};
  if(a==='kegsave'){ db.kegs=req.list||[]; SAVE(db); return {ok:true,saved:db.kegs.length}; }
  if(a==='kegsquare') return {ok:true,name:req.beer||'',tap:req.tap,created:false,archived:[],note:'Sandbox: Square was not touched'};
  if(a==='expected'){ const f=new Date(); f.setDate(f.getDate()+((5-f.getDay()+7)%7||7)); const fs=f.getFullYear()+'-'+('0'+(f.getMonth()+1)).slice(-2)+'-'+('0'+f.getDate()).slice(-2); /* practice only: the first record plays a Friday release */ const L=(db.expected||[]).map((l,i)=>i===0&&!l.rel?Object.assign({},l,{rel:fs}):l); return {ok:true,lines:L,map:db.upcmap||{}}; }
  if(a==='backordered') return {ok:true,lines:[]};
  if(a==='supplystate'){ const s={}; db.log.filter(x=>x.task==='supplies').forEach(x=>{ const d=x.data||{}; if(d.item) s[d.item]=d.state||d.status||''; }); return {ok:true,state:s}; }
  if(a==='registerlog') return {ok:true,counts:db.log.filter(x=>x.task==='cash'&&x.data&&x.data.drawer!==''&&x.data.drawer!=null).map(x=>({ts:x.ts,who:x.who,kind:'Count',amount:parseFloat(x.data.drawer),deposit:'',note:x.data.note||''})).reverse()};
  if(a==='sqprice') return {ok:true,found:false,noToken:true};
  if(a==='learnupc'){ db.upcmap=db.upcmap||{}; if(req.scanned) db.upcmap[req.scanned]=req.to; SAVE(db); return {ok:true,saved:1}; }
  if(a==='coverset'){ db.covers=db.covers||{}; (req.entries||[]).forEach(e=>{ db.covers[e.k]=e.u; }); SAVE(db); return {ok:true,saved:(req.entries||[]).length}; }
  if(a==='shortage') return {ok:true,sent:false,note:'Sandbox: no email was sent'};
  if(a==='scaninvoice'){
    if(req.mode==='order'){ const inv=(db.expected[0]||{}).inv||''; return {ok:true,result:{invoice:inv}}; }
    if(req.mode==='beer') return {ok:true,result:{supplier:'Sandbox Distributing',invoice:'SBX-2',kegs:[{brewery:'Sandbox Brewing',beer:'Practice Pale Ale',size:'1/6 bbl',cost:98}],items:[{product:'Practice Lager',brand:'Sandbox Brewing',type:'Beer',qty:3,unit:'Cases'}]}};
    if(req.mode==='cans'||req.mode==='snacks') return {ok:true,result:{supplier:'Sandbox Distributing',invoice:'SBX-1',items:[{type:req.mode==='snacks'?'Chips':'Beer',name:'Sample item',qty:2,unit:req.mode==='snacks'?'Cases':'Cases',cost:24}]}};
    return {ok:true,result:{supplier:'Sandbox Distributing',invoice:'SBX-1',kegs:[{brewery:'Sandbox Brewing',beer:'Practice Pale Ale',size:'1/6 bbl',cost:98}]}};
  }
  if(a==='trovedel'){ db.trove=db.trove.filter(i=>i.code!==req.code); SAVE(db); return {ok:true,removed:1}; }
  if(a==='troveedit'){ const it=db.trove.find(i=>i.code===req.code); if(it){ ['artist','title','genre'].forEach(f=>{ if(req[f]!=null) it[f]=req[f]; }); if(req.price!=null) it.price=req.price; SAVE(db); } return {ok:true,square:''}; }
  if(a==='trovemove'){ const it=db.trove.find(i=>i.code===req.code); if(it){ it.location=req.location; SAVE(db); } return {ok:true,moved:1}; }
  if(a==='troveresetapply') return {ok:true,kept:(req.codes||[]).length,removed:0,unknown:0};
  if(a==='staffmailinfo') return {ok:true,info:{count:5,missing:['Forrest'],people:[]}};
  if(a==='staffmail') return {ok:true,sent:req.mode==='each'?5:5};
  if(a==='creditlist'){ return {ok:true,list:[{id:'k1',name:'Lena Ortiz',phone:'(919) 555-0155',email:'',bal:90,pts:140,cards:['g1']},{id:'k2',name:'Jamie Cole',phone:'(984) 555-0172',email:'',bal:25,pts:310,cards:['g2']},{id:'card-g3',name:'Card …4821',phone:'',email:'',bal:10,pts:0,cards:['g3']}]}; }
  if(a==='credithist'){ const t=n=>new Date(Date.now()-n*864e5).toISOString(), id=(req.ids||[])[0], H={g1:[{ts:t(30),d:'Store credit issued',a:130},{ts:t(8),d:'Used at the register',a:-40}],g2:[{ts:t(20),d:'Store credit issued',a:65},{ts:t(9),d:'Used at the register',a:-40}],g3:[{ts:t(5),d:'Store credit issued',a:10}]}; return {ok:true,hist:H[id]||[]}; }
  if(a==='droplist'){ if(!db.dropsSeeded2&&(!db.drops.length||db.dropsSeeded)){ const ago=n=>new Date(Date.now()-n*864e5).toISOString(), mk=(n,name,items,pay,left,status,days,more)=>Object.assign({id:'D'+(1000+n),ts:ago(days),who:'Sam',name,items,count:'',pay,left,status,sts:ago(Math.max(0,days-1)),leftDone:false,legacy:false,hasCard:false,hasPhoto:true,shop:'Raleigh',phone:'(919) 555-01'+(10+n),email:name.split(' ')[0].toLowerCase()+'@example.com',offer:'',sent:'',hist:[],photo:'',cardOk:false},more||{});
    db.drops=[mk(1,'Jordan Ellis','About 40 records, mostly 70s rock and soul','Cash','Return','New',0),mk(2,'Priya Nair','2 crates of jazz, some Blue Note','Store credit','Donate','New',1),
      mk(3,'Marcus Webb','Box of punk and hardcore 7 inches','Cash','Donate','Offer made',9,{offer:'85',sent:ago(9)}),mk(4,'Dana Lopez','30 records, hip hop and R&B','Store credit','Return','Offer made',3,{offer:'60',sent:ago(3)}),
      mk(5,'Tom Reyes','Classical box, about 25 LPs','Store credit','Donate','Accepted',4,{offer:'45',sent:ago(5)}),
      mk(6,'Alex Kim','Indie and shoegaze, 50 or so','Cash','Return','Paid',6,{offer:'120',sent:ago(7)}),
      mk(7,'Chris Doyle','Country and folk, 20 records','Cash','Donate','Declined',8,{offer:'30',sent:ago(8)}),
      mk(8,'Sam Patel','Reggae and dub, 15 records','Cash','Return','Done',20,{offer:'55',sent:ago(21),leftDone:true}),mk(9,'Lee Morgan','Mixed box, 35 records','Store credit','Donate','Done',25,{offer:'70',sent:ago(26),leftDone:true,hasCard:true,hasPhoto:false})]; db.dropsSeeded=1; db.dropsSeeded2=1; SAVE(db); }
    return {ok:true,drops:mgr?db.drops:db.drops.map(d=>Object.assign({},d,{phone:'',email:'',offer:'',hist:[],photo:''}))}; }
  if(false) return {ok:true,drops:mgr?db.drops:db.drops.map(d=>Object.assign({},d,{phone:'',email:'',offer:'',hist:[],photo:''}))};
  if(a==='dropphoto'){ const c=document.createElement('canvas'); c.width=600; c.height=600; const x=c.getContext('2d'); x.fillStyle='#c9b08a'; x.fillRect(0,0,600,600); x.fillStyle='#8a6a43'; x.fillRect(40,320,520,240); const cols=['#d2332a','#2f6db5','#e8a317','#2e7d5b','#1d1512','#f1dfbc','#8a5a9e','#0f7c8a']; for(let i=0;i<8;i++){ x.fillStyle=cols[i]; x.fillRect(60+i*62,170+(i%3)*14,52,200); } x.fillStyle='rgba(0,0,0,.55)'; x.font='700 28px sans-serif'; x.fillText('SAMPLE PHOTO',170,120); return {ok:true,photo:c.toDataURL('image/jpeg',0.8).split(',')[1]}; }
  if(a==='dropupdate'){
    const d=db.drops.find(x=>x.id===req.id); if(!d) throw new Error('Drop-off not found');
    const T={offer:'Offer made',accepted:'Accepted',declined:'Declined',paid:'Paid',credit:'Paid'}, op=req.op;
    if(op==='undo'){ d.status=(d.hist||[]).pop()||'New'; }
    else if(op==='leftdone'){ d.leftDone=!d.leftDone; }
    else if(op==='done'){ d.status='Done'; }
    else if(T[op]){ d.hist=(d.hist||[]).concat(d.status); d.status=T[op]; if(op==='offer') d.offer=String(Number(req.amount)||''); }
    d.sts=now(); SAVE(db); return {ok:true,drop:d};
  }
  if(a==='reqlist'){
    let out=db.reqs.slice(); const open={}, key=x=>(x.artist+'|'+x.album).toLowerCase().replace(/[^a-z0-9|]/g,'');
    out.forEach(x=>{ if(['Picked up','Closed'].indexOf(x.status)<0) open[x.shop+'|'+key(x)]=(open[x.shop+'|'+key(x)]||0)+1; });
    out=out.map(x=>Object.assign({},x,{asked:open[x.shop+'|'+key(x)]||0}));
    if(!mgr) out=out.filter(x=>['Ordered','Waiting for pickup'].indexOf(x.status)>=0);
    return {ok:true,requests:out};
  }
  if(a==='requpdate'){
    const MOV={quote:'Quoted',accepted:'Ordered',declined:'Closed',cantget:'Closed',arrived:'Waiting for pickup',pickedup:'Picked up'};
    (req.ids||[]).forEach(id=>{ const x=db.reqs.find(y=>y.id===id); if(!x) return;
      if(req.op==='setstatus') x.status=req.status; else if(MOV[req.op]) x.status=MOV[req.op];
      if(req.op==='quote'){ x.quote=+req.price; x.quoteNote=req.note||''; }
      if(req.op==='arrived') x.holdUntil=new Date(Date.now()+10*864e5).toISOString();
      x.changed=now(); });
    SAVE(db); return {ok:true,updated:(req.ids||[]).length};
  }
  if(a==='log'){
    const d=req.data||{}, e={ts:now(),date:today(),who:db.who||'Adam',task:req.task,summary:req.summary,data:Object.assign({},d,{photo:d.photo?'(photo)':undefined})};
    db.log.push(e); let code='';
    if(req.task==='record'&&/trove/i.test(d.type||'')){
      let max=0; db.trove.forEach(i=>{ const n=parseInt(String(i.code).replace(/\D/g,''),10); if(n>max) max=n; });
      code='TT-'+('0000'+(max+1)).slice(-4);
      db.trove.push({code,artist:d.artist||'',title:d.album||d.title||'',location:d.location||'',price:Number(d.price)||0,cover:'',genre:d.genre||'',status:'Active',listed:d.listed||''});
    }
    if(req.task==='dropoff'){ db.drops.push({id:uid('D'),ts:e.ts,who:e.who,name:d.name||'',items:d.items||d.summary||req.summary||'',pay:d.pay||'Cash',left:d.left||'Return',status:'New',sts:e.ts,leftDone:false,legacy:false,hasCard:false,hasPhoto:false,shop:'Raleigh',phone:d.phone||'',email:d.email||'',offer:'',sent:'',hist:[],photo:'',cardOk:false}); }
    if(req.task==='request'&&Array.isArray(d.items)){ d.items.forEach(it=>db.reqs.push({id:uid('R'),created:e.ts,changed:e.ts,shop:'Raleigh',source:'Store',name:d.name||'',phone:d.phone||'',email:d.email||'',artist:it.artist||'',album:it.album||it.title||'',format:it.format||'Vinyl',notes:it.notes||'',status:'New',quote:null,quoteNote:'',by:e.who,holdUntil:'',reason:''})); }
    if(db.log.length>2000) db.log=db.log.slice(-2000);
    SAVE(db); return {ok:true,code};
  }
  return {ok:true};
}

/* 3. fetch: the app's server calls go to the fake server, everything else (Discogs, covers) passes through */
window.fetch=function(url,opts){
  const u=typeof url==='string'?url:(url&&url.url)||'';
  if(/(^|\/)status\.json/.test(u)) return Promise.resolve(json({paused:false,message:'',v:'sandbox'}));
  if(API_()&&u===API_()){
    try{ const req=JSON.parse((opts&&opts.body)||'{}'); return Promise.resolve(json(serve(req))); }
    catch(e){ return Promise.resolve(json({ok:false,error:e.message||'Sandbox error'})); }
  }
  return realFetch(url,opts);
};

/* resource load hiccups (a font or picture that did not load) are not real errors: keep them from popping a red toast */
window.addEventListener('error',ev=>{ if(!ev.error&&!ev.message) ev.stopImmediatePropagation(); },true);

/* 4. set up the sandbox data once; the page has to be reloaded after copying */
const empty=()=>({trove:[],kegs:[],expected:[],drops:[],reqs:[],log:[],covers:{},upcmap:{},who:'Adam'});
function useSnap(){ const s=rd(SNAP,null); if(!s) return false; const db=Object.assign(empty(),JSON.parse(JSON.stringify(s))); SAVE(db); return true; }
async function copyLive(pin){
  const got={};
  for(const act of ['trove','kegload','expected']){
    if(!SEED_OK[act]) throw new Error('blocked');
    const r=await realFetch(API_(),{method:'POST',body:JSON.stringify({pin,action:act})}); const j=await r.json();
    if(!j.ok) throw new Error(j.error||'The shop server said no');
    got[act]=j;
  }
  wr(SNAP,{trove:got.trove.items||[],covers:got.trove.covers||{},kegs:got.kegload.list||[],expected:got.expected.lines||[],upcmap:got.expected.map||{}});
}
function wipeApp(){ Object.keys(realLS).filter(k=>k.indexOf(NS)===0&&k!==NS+SNAP).forEach(k=>realLS.removeItem(k)); }

function banner(){
  const b=document.createElement('div');
  b.style.cssText='position:fixed;top:0;left:0;right:0;z-index:99999;background:#6B3FD4;color:#fff;font:700 13px/24px sans-serif;text-align:center;letter-spacing:.06em;display:flex;justify-content:center;gap:14px;align-items:center';
  b.innerHTML='<span>SANDBOX · PRACTICE DATA · NOTHING REACHES THE SHOP · PIN 1234 (manager) or 4321 (staff)</span><button id="sbxreset" style="font:700 12px sans-serif;border:1px solid #fff;background:transparent;color:#fff;border-radius:6px;padding:1px 10px">Reset</button><button id="sbxrefresh" style="font:700 12px sans-serif;border:1px solid #fff;background:transparent;color:#fff;border-radius:6px;padding:1px 10px">Re-copy shop data</button>';
  document.addEventListener('DOMContentLoaded',()=>{ document.body.appendChild(b);
    b.querySelector('#sbxreset').onclick=()=>{ if(confirm('Reset the sandbox back to the copied shop data? Your practice changes will be erased.')){ wipeApp(); useSnap(); location.reload(); } };
    b.querySelector('#sbxrefresh').onclick=()=>{ wipeApp(); realLS.removeItem(NS+SNAP); location.reload(); }; });
}
function setupScreen(){
  document.addEventListener('DOMContentLoaded',()=>{
    const w=document.createElement('div');
    w.style.cssText='position:fixed;inset:0;z-index:100000;background:#f4f1ec;display:flex;align-items:center;justify-content:center;font-family:sans-serif';
    w.innerHTML='<div style="max-width:420px;padding:28px;background:#fff;border-radius:16px;box-shadow:0 6px 30px rgba(0,0,0,.15)"><h2 style="margin:0 0 8px">Backstage sandbox</h2><p style="margin:0 0 14px;color:#444;line-height:1.4">A practice copy of Backstage. First, copy today’s Trove, taps and open orders from the shop. This only <b>reads</b>. Everything you do after that stays in this browser.</p><input id="sbxpin" type="password" inputmode="numeric" maxlength="4" placeholder="Your 4-digit PIN" style="font-size:22px;width:100%;box-sizing:border-box;padding:10px;border:1px solid #bbb;border-radius:10px;margin-bottom:10px"><button id="sbxgo" style="font-size:18px;font-weight:700;width:100%;padding:12px;border:0;border-radius:10px;background:#6B3FD4;color:#fff">Copy shop data</button><p id="sbxmsg" style="margin:10px 0 0;color:#b00020;min-height:20px"></p></div>';
    document.body.appendChild(w);
    const go=async()=>{ const m=w.querySelector('#sbxmsg'), pin=w.querySelector('#sbxpin').value.trim(); if(!/^\d{4}$/.test(pin)){ m.textContent='Enter your 4-digit PIN'; return; }
      m.style.color='#444'; m.textContent='Copying…'; try{ await copyLive(pin); wipeApp(); useSnap(); location.reload(); }catch(e){ m.style.color='#b00020'; m.textContent=(e&&e.message)||'Could not copy. Check the wifi.'; } };
    w.querySelector('#sbxgo').onclick=go; w.querySelector('#sbxpin').addEventListener('keydown',e=>{ if(e.key==='Enter') go(); });
  });
}
if(!rd(SNAP,null)){ setupScreen(); window.__sbxHold=true; }
else if(!DB()) useSnap();
banner();
})();
