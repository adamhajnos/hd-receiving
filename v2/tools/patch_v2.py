import sys,re
src,dst=sys.argv[1],sys.argv[2]
s=open(src).read()
def rep(old,new,count=1):
    global s
    assert s.count(old)>=1, ('missing',old[:80])
    s=s.replace(old,new,count)

# head: iPad home-screen app + noindex
rep('<title>HD Backstage sandbox</title>','''<title>Backstage v2 (test)</title>
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="Backstage v2">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<meta name="robots" content="noindex,nofollow">
<link rel="apple-touch-icon" href="../apple-touch-icon.png">
<link rel="icon" type="image/png" href="../icon-512.png">''')
rep('<meta name="viewport" content="width=device-width,initial-scale=1">','<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no,viewport-fit=cover">')

# top bar: test build, not sandbox
rep('<span class="tag">Sandbox</span><span>Demo data, nothing real is sent</span>',
    '<span class="tag">v2 test</span><span id="livemsg">Bar shows real kegs (view only). Everything else is demo data. Nothing is saved.</span>')
rep('''  <button class="sbb" data-a="adv" data-h="3">+3 hrs</button>
  <button class="sbb" data-a="adv" data-h="24">+1 day</button>
  <button class="sbb" data-a="reset" style="border-color:var(--or);color:var(--or2)">Reset</button>''',
'''  <button class="sbb" data-a="reload">Refresh kegs</button>
  <button class="sbb" data-a="reset" style="border-color:var(--or);color:var(--or2)">Reset demo</button>
  <button class="sbb" data-a="signout">Sign out</button>''')

# PIN screen styles
rep('</style>','''#pin{position:fixed;inset:0;z-index:50;background:#141414;color:#F6F6F5;display:none;align-items:center;justify-content:center;padding:20px}
#pin.on{display:flex}
#pin form{width:min(420px,100%);display:flex;flex-direction:column;gap:14px}
#pin h1{font:400 30px/1.05 'Archivo Black';text-transform:uppercase}
#pin input{min-height:64px;border-radius:14px;border:0;padding:0 18px;font-size:28px;letter-spacing:.3em;text-align:center;background:#F6F6F5;color:#141414}
#pin button{min-height:60px;border-radius:14px;border:0;background:var(--or);color:#141414;font-weight:800;font-size:19px}
#pin p{color:#D9D9D6}#pin .err{color:#FF8A4C;font-weight:700;min-height:1.4em}
</style>''')
rep('<div id="stage"></div>','''<div id="stage"></div>
<div id="pin" role="dialog" aria-modal="true" aria-labelledby="pinh"><form id="pinf" autocomplete="off"><h1 id="pinh">Backstage v2 · test</h1><p>Sign in with your Backstage PIN. This test copy only reads the kegs. It doesn't change the sheet or Square.</p><label for="pini" style="font-weight:700">PIN</label><input id="pini" type="password" inputmode="numeric" pattern="[0-9]*" maxlength="8" required><p class="err" id="pine" role="alert"></p><button type="submit">Sign in</button><p style="font-size:14px">The regular Backstage is still at <a href="../backstage.html" style="color:#FF8A4C">backstage.html</a>.</p></form></div>''')

# fresh storage key, clock = now
rep("const KEY='hd-backstage-sandbox-v13';","const KEY='hd-backstage-v2test-1';")
rep("const BASE=new Date(2026,11,11,11,0);","const BASE=new Date();")

# style families: also understand real Untappd-style names like "IPA - New England / Hazy"
rep("const fam=k=>FAM[k.style]||'other';",
r"""const fam=k=>{if(FAM[k.style])return FAM[k.style];const s=String(k.style||'').toLowerCase();const R=[[/cider|perry/,'cider'],[/sour|gose|wild|lambic|berliner/,'sour'],[/stout|porter/,'stout or porter'],[/saison|farmhouse/,'saison'],[/ipa|pale ale/,'IPA'],[/pils|lager|helles|kolsch|kölsch|märzen|marzen|festbier|schwarz|bock/,'pilsner'],[/brown|amber|red|winter|scotch|esb|bitter/,'brown or amber'],[/wheat|wit|hefe|blonde|golden|cream|light/,'light or wheat']];for(const [re,f] of R)if(re.test(s))return f;return 'other'};""")

# live keg loading + PIN, appended before first render
live=r"""
/* ---------- v2 test: real kegs from the HD Ops Log (read only) ---------- */
const API_URL='https://script.google.com/macros/s/AKfycbzlu0sZz66b8t60AaQrIfXmo_UgzG6ZApjbYo3lHthgni2bigzNPYmaro-_uH-qaRrNTA/exec';
const PINK='hd.v2.pin';
async function api(action,payload){const pin=(payload&&payload.pin)||localStorage.getItem(PINK)||'';const r=await fetch(API_URL,{method:'POST',body:JSON.stringify(Object.assign({pin,action},payload||{}))});const j=await r.json();if(!j.ok)throw new Error(j.error||'Server error');return j}
const hrs=ts=>{const t=ts?new Date(ts).getTime():NaN;return isNaN(t)?S.now:S.now+(t-BASE.getTime())/3600e3};
const kSize=v=>{const m=String(v||'').match(/1\s*\/\s*(6|4|2)/);return m?'1/'+m[1]:'1/6'};
function mapKeg(k,i){const st=k.status==='tap'?'tap':k.status==='deck'?'deck':k.status==='empty'?'empty':null;if(!st)return null;
 const at=hrs(k.tappedAt||k.lastTap||k.added||k.received);const pr=+k.price;
 return {id:'L'+(k.key||i),brew:k.brewery||'',name:k.beer||'(no name)',size:kSize(k.size),cost:+k.cost||0,abv:k.abv===''||k.abv==null?'':+k.abv,style:k.style||'',st,tap:st==='tap'?+k.tap||null:null,price:pr>0?pr:0,sq:k.sqid||k.sq?'synced':'none',sqp:pr||0,sup:k.supplier||k.brewery||'',inv:'',at,tapped:at,live:1}}
function setLive(msg){const n=document.getElementById('livemsg');if(n)n.textContent=msg}
async function loadKegs(quiet){try{const j=await api('kegload');const L=(j.list||[]).map(mapKeg).filter(Boolean);S.kegs=L;S.kegsLive=Date.now();save();render();setLive(`Bar shows ${L.filter(k=>k.st==='tap').length} real taps from the Ops Log (view only). Everything else is demo data. Nothing is saved.`);if(!quiet)toast('Kegs refreshed from the Ops Log.')}
 catch(e){if(/PIN/i.test(e.message)){signOut('Your PIN didn’t work. Try again.');return}setLive('Couldn’t load the real kegs (check the wifi). The Bar is showing demo kegs.')}}
function signOut(err){localStorage.removeItem(PINK);document.getElementById('pine').textContent=err||'';document.getElementById('pin').classList.add('on');setTimeout(()=>document.getElementById('pini').focus(),50)}
document.getElementById('pinf').addEventListener('submit',async e=>{e.preventDefault();const p=document.getElementById('pini').value.trim(),er=document.getElementById('pine');er.textContent='Checking…';
 try{const j=await api('login',{pin:p});if(j.first){er.textContent='Set up your PIN in the regular Backstage first.';return}localStorage.setItem(PINK,p);document.getElementById('pini').value='';er.textContent='';document.getElementById('pin').classList.remove('on');
  if(j.name){S.person=j.name;S.pperson=j.name}S.role=j.role==='manager'?'manager':'staff';save();render();loadKegs(true)}
 catch(x){er.textContent=/PIN/i.test(x.message)?'That PIN didn’t work.':'Can’t reach the server. Check the wifi.'}});
A.reload=()=>loadKegs(false);
A.signout=()=>signOut('');
const _reset=A.reset;A.reset=()=>{_reset();if(localStorage.getItem(PINK))loadKegs(true)};
if(localStorage.getItem(PINK))loadKegs(true);else signOut('');
setInterval(()=>{if(localStorage.getItem(PINK)&&!document.querySelector('#modal.on')&&!(document.activeElement&&document.activeElement.matches('input,textarea,select')))loadKegs(true)},120000);
"""
# insert just before the final top-level render(); (last occurrence)
i=s.rfind('\nrender();\n}\n</script>')
assert i>0
s=s[:i]+'\nrender();\n'+live+'}\n</script>'+s[i+len('\nrender();\n}\n</script>'):]

# Bar header note: real data, view only
rep("return header('Bar',`${T.length} on tap","return header('Bar',`${S.kegsLive?'<span class=\"pill ok\">Live from the Ops Log · view only</span> ':''}${T.length} on tap")
open(dst,'w').write(s)
print('ok',len(s))
s=open(dst).read()
def rep2(old,new):
    global s
    assert old in s,('missing',old[:70]); s=s.replace(old,new)
rep2("const sq=k=>!mgr()?'':","const sq=k=>!mgr()||k.live?'':")
rep2("mgr()?`12 oz: ${kmath(k.cost,k.size)}`:''","mgr()&&k.cost>0?`12 oz: ${kmath(k.cost,k.size)}`:''")
rep2("${mgr()?` · 12 oz: ${kmath(k.cost,k.size)}`:''}","${mgr()&&k.cost>0?` · 12 oz: ${kmath(k.cost,k.size)}`:''}")
rep2('<b class="tp">${money(k.price)}</b>','<b class="tp">${k.price?money(k.price):\'–\'}</b>')
rep2("S.kegs=L;S.kegsLive=Date.now();","S.kegs=L;S.sent=[];S.kegsLive=Date.now();")
open(dst,'w').write(s); print('ok2')
# ---------- stage 3: no demo data; real Today ----------
s=open(dst).read()
rep2("const KEY='hd-backstage-v2test-1';","const KEY='hd-backstage-v2-real-1';")
rep2("if(!S||!S.cust)S=seed();","if(!S||!S.cust)S=blank();")
rep2("reset:()=>{const v=S.view;S=seed();S.view=v;UNDO=null;render();toast('Sandbox reset to the starting demo data.')}",
     "reset:()=>{const v=S.view,p=S.person,r=S.role;S=blank();S.view=v;S.person=p;S.pperson=p;S.role=r;UNDO=null;render();toast('Cleared this iPad’s practice changes.')}")
rep2('<button class="sbb" data-a="reset" style="border-color:var(--or);color:var(--or2)">Reset demo</button>','<button class="sbb" data-a="reset" style="border-color:var(--or);color:var(--or2)">Clear practice</button>')
rep2("Bar shows real kegs (view only). Everything else is demo data. Nothing is saved.","Real data only. Bar and Today come from the Ops Log (view only). Other screens start empty. Nothing is saved.")
rep2("setLive(`Bar shows ${L.filter(k=>k.st==='tap').length} real taps from the Ops Log (view only). Everything else is demo data. Nothing is saved.`)",
     "setLive(`Real data only: ${L.filter(k=>k.st==='tap').length} taps and today’s log from the Ops Log (view only). Other screens start empty. Nothing is saved.`)")
rep2("setLive('Couldn’t load the real kegs (check the wifi). The Bar is showing demo kegs.')","setLive('Couldn’t reach the Ops Log (check the wifi). Tap Refresh to try again.')")
rep2('<button class="sbb" data-a="reload">Refresh kegs</button>','<button class="sbb" data-a="reload">Refresh</button>')
rep2("toast('Kegs refreshed from the Ops Log.')","toast('Refreshed from the Ops Log.')")
# opened line from real log
rep2("`Raleigh · ${S.open?'Opened 11:02 AM by Adam':'Closed'}`","`Raleigh · ${S.open?(S.openedAt?'Opened '+new Date(S.openedAt).toLocaleTimeString('en-US',{hour:'numeric',minute:'2-digit'})+(S.openedBy?' by '+esc(S.openedBy):''):'Open'):'Not opened yet today'}`")
# hide fake sample / simulate buttons everywhere
rep2('</style>','''[data-a=simmenu],[data-a=fasamp],[data-a=usamp],[data-a=bksim],[data-a=mrslip],[data-a=mrsimimg],[data-a=scan],[data-a=badscan],[data-a=isold],.sbx{display:none!important}
</style>''')
for t in ['<p style="font-weight:700;margin-top:14px">Sandbox: try a sample cover</p>','<p style="font-weight:700;margin-top:12px">Sandbox: try a sample photo</p>']:
    rep2(t,t.replace('<p ','<p class="sbx" '))
rep2('<p style="color:var(--mut)">Sandbox: use a sample invoice from Craft Central with 3 kegs. Any photo you pick also reads as this sample.</p>','<p style="color:var(--mut)">Type in the kegs from the invoice.</p>')
rep2('Live: offers are read from distributor emails sent to <b>hunkydoryraleigh@gmail.com</b>. Sandbox: sample emails, and nothing is ever sent.','Distributor offers aren’t connected yet in this test copy.')
s=s.replace('Sandbox: nothing printed.','Test copy: nothing printed.').replace('Sandbox: nothing was sent.','Test copy: nothing was sent.').replace('Sandbox: nothing is sent.','Test copy: nothing is sent.').replace('Sandbox: pretend it was sent','Mark as sent (test)')
# empty customer detail guard
rep2("function custDetail(c){","function custDetail(c){if(!S.cust.length||!S.cust.some(x=>x.id===c.id))return `<section class=\"card\" style=\"padding:22px\"><h2 style=\"font-weight:800;font-size:20px\">No customers yet</h2><p style=\"color:var(--mut);margin-top:6px\">Customers aren’t connected in this test copy yet.</p></section>`;")
# blank state + real Today, added with the live block
rep2("A.reload=()=>loadKegs(false);",r"""function blank(){const s=seed();['cust','reqs','holds','drops','trove','labels','sqx','merch','ainv','sent','kegs','notes','done','outbox'].forEach(k=>s[k]=[]);s.sel=null;s.open=false;s.code=0;s.ud=0;s.tb=0;return s}
CAT.length=0;DIST.length=0;OFFERS.length=0;
async function loadToday(){try{const j=await api('today');const E=j.entries||[];const op=E.filter(e=>e.task==='opening').pop(),cl=E.filter(e=>e.task==='closing').pop();
 S.open=!!op&&!(cl&&new Date(cl.ts)>new Date(op.ts));S.openedAt=op?op.ts:null;S.openedBy=op?op.who:'';
 S.done=E.slice().reverse().map(e=>({t:(e.who?e.who+': ':'')+(e.summary||e.task),at:hrs(e.ts)}));
 S.notes=j.note&&j.note.text?[{id:'real-'+(j.note.ts||''),from:j.note.who||'',text:j.note.text,at:hrs(j.note.ts),ack:(S.ackd||[]).includes('real-'+(j.note.ts||''))}]:[];
 save();render()}catch(e){}}
const _ld=loadKegs;loadKegs=async q=>{await Promise.all([_ld(q),loadToday()])};
A.reload=()=>loadKegs(false);""")
rep2("async function loadKegs(quiet)","var loadKegs=async function(quiet)")
open(dst,'w').write(s); print('ok3')
import os
if not os.environ.get('NOBEER'):
    # ---------- stage 4: beer screens save to the real Kegs tab ----------
    s=open(dst).read()
    rep2("return {id:'L'+(k.key||i),","return {rkey:k.key,rst:k.status,roid:k.oid||'',id:'L'+(k.oid||((k.key||i)+'|'+k.status+'|'+(k.tap||''))),")
    rep2("const at=hrs(k.tappedAt||k.lastTap||k.added||k.received);","const at=hrs(st==='tap'?k.tappedAt:(k.arrivedAt||k.kickedAt||k.tappedAt));")
    rep2("const L=(j.list||[]).map(mapKeg).filter(Boolean);S.kegs=L;","S.raw=j.list||[];applyRaw(S.raw);const L=S.kegs;")
    rep2("const tabs=[['taps',`Taps · ${T.length}/${S.taps}`],['queue',`Queue · ${Q.length}`],['empties',`Empties · ${E.length}`],...(mgr()?[",
         "const tabs=[['taps',`Taps · ${T.length}/${S.taps}`],['queue',`Queue · ${Q.length}`],...(S.kegsLive?[['expected',`Expected · ${(S.kexp||[]).length}`]]:[]),['empties',`Empties · ${E.length}`],...(mgr()&&!S.kegsLive?[")
    rep2("if(bt==='order')body=orderTab(T,Q);","if(bt==='order')body=orderTab(T,Q);if(S.kegsLive&&bt==='expected')body=expBody();if(S.kegsLive&&bt==='empties')body=empBody();if(S.kegsLive&&bt==='order')body=expBody();")
    rep2("<span class=\"pill ok\">Live from the Ops Log · view only</span>","<span class=\"pill ok\">Live · saves to the Ops Log</span>")
    rep2("Real data only. Bar and Today come from the Ops Log (view only). Other screens start empty. Nothing is saved.","Real data only. Bar saves to the Ops Log and Square. Today is view only. Other screens start empty.")
    rep2("setLive(`Real data only: ${L.filter(k=>k.st==='tap').length} taps and today’s log from the Ops Log (view only). Other screens start empty. Nothing is saved.`)",
         "setLive(`Real data only. Bar (${L.filter(k=>k.st==='tap').length} on tap) saves to the Ops Log and Square. Today is view only. Other screens start empty.`)")
    rep2("This test copy only reads the kegs. It doesn't change the sheet or Square.","Beer changes here save to the Ops Log and Square, just like the regular Backstage.")
    rep2("const _ld=loadKegs;",open('/home/user/tools/kegs_live.js').read()+"\nconst _ld=loadKegs;")
    open(dst,'w').write(s); print('ok4')
s=open(dst).read()
rep2("ABV and style aren't on invoices, so Backstage looks them up online (Untappd, brewery sites). Check each line against the paper.","Check each line against the paper. If a keg was on Expected, it moves to the Queue with its order details.")
open(dst,'w').write(s); print('ok5')
# ---------- stage 6: Trove from the Ops Log (read only) ----------
s=open(dst).read()
trove=r"""
/* ---------- Trove: real records from the Ops Log Trove tab (view only) ---------- */
async function loadTrove(){try{const j=await api('trove');const L=(j.items||[]).filter(t=>/^(active|backfill|)$/i.test(String(t.status||'').trim()));
 S.trove=L.map(t=>({id:t.code,code:t.code,kind:'Trove',artist:t.artist||'',title:t.title||'',fmt:'LP',cond:'',genre:t.genre||'',price:t.price===''||t.price==null?null:+t.price,where:t.location||'',st:'floor',trst:t.status||'Active',listed:t.listed||'',sq:'none',at:-1e6,by:'',live:1}));S.troveLive=Date.now();save();render()}catch(e){}}
A.iqset=b=>{S.iq=b.dataset.v;S.if='';render()};
const _item=A.item;A.item=b=>{const t=S.trove.find(x=>x.id===b.dataset.id);if(!t||!t.live)return _item(b);
 modal(`<h2>${esc(t.title||t.artist)}</h2><p style="font-size:19px">${esc(t.artist)}</p><dl class="dl"><dt>Code</dt><dd>${esc(t.code)}</dd><dt>Price</dt><dd>${t.price!=null?money(t.price):'No price'}</dd><dt>Where</dt><dd>${esc(t.where)}</dd><dt>Status</dt><dd>${esc(t.trst)}</dd>${t.genre?`<dt>Genre</dt><dd>${esc(t.genre)}</dd>`:''}${t.listed?`<dt>Listed on</dt><dd>${esc(t.listed)}</dd>`:''}</dl><p class="why">From the Trove tab, as of the last scan. Edit, move or remove it in the regular Backstage for now.</p><div class="x"><button class="btn p" data-a="close">Done</button></div>`)};
function troveHome(){const L=S.trove.filter(t=>t.live);if(!L.length)return '';const G={};L.forEach(t=>{(G[t.where]=G[t.where]||[]).push(t)});const tot=L.reduce((a,t)=>a+(t.price||0),0);
 return `<section class="card"><div class="ch"><h2>Trove · ${L.length}</h2><span>${money(tot)} on the tags · from the last full scan</span></div>${Object.keys(G).map(w=>`<button class="row irow" data-a="iqset" data-v="${esc(w)}"><span class="cov" aria-hidden="true" style="background:#E9D9B8">${G[w].length}</span><span class="it"><b>${esc(w)}</b><span class="s">${G[w].length} record${G[w].length>1?'s':''} · ${money(G[w].reduce((a,t)=>a+(t.price||0),0))}</span></span><b>›</b></button>`).join('')}</section>`}
"""
rep2("const _ld=loadKegs;",trove+"\nconst _ld=loadKegs;")
rep2("loadKegs=async q=>{await Promise.all([_ld(q),loadToday()])};","loadKegs=async q=>{await Promise.all([_ld(q),loadToday(),loadTrove()])};")
# manager home: Trove summary first
rep2("<section class=\"card\"><div class=\"ch\"><h2>Waiting on Bell · ${W.length}</h2>","${troveHome()}<section class=\"card\"><div class=\"ch\"><h2>Waiting on Bell · ${W.length}</h2>")
# staff 'recently added' must not list Trove rows with made-up dates
rep2("const R=S.trove.filter(t=>LIVE(t)).sort((a,b)=>b.at-a.at).slice(0,5);","const R=S.trove.filter(t=>LIVE(t)&&!t.live).sort((a,b)=>b.at-a.at).slice(0,5);")
rep2("Bar saves to the Ops Log and Square. Today is view only. Other screens start empty.","Bar saves to the Ops Log and Square. Today and Trove are view only. Other screens start empty.") if "Bar saves to the Ops Log and Square. Today is view only." in s else None
s=s.replace("Today is view only. Other screens start empty.","Today and Trove are view only. Other screens start empty.")
s=s.replace("Real data only. Bar and Today come from the Ops Log (view only). Other screens start empty. Nothing is saved.","Real data only. Bar, Today and Trove come from the Ops Log (view only). Other screens start empty. Nothing is saved.")
s=s.replace("taps and today’s log from the Ops Log (view only). Other screens start empty. Nothing is saved.","taps, today’s log and the Trove from the Ops Log (view only). Other screens start empty. Nothing is saved.")
open(dst,'w').write(s); print('ok6')
# ---------- stage 7: Customers from Square (view only; never saved on the iPad) ----------
s=open(dst).read()
cust=r"""
/* ---------- Customers: Square customer list, view only. Loaded after sign-in, kept in memory only. ---------- */
async function loadCust(){try{const j=await api('customers');S.cust=(j.customers||[]).map(c=>({id:c.id,name:c.name||c.email||c.phone||'Square customer',phone:c.phone||'',email:c.email||'',live:1}));S.custLive=Date.now();render()}catch(e){}}
"""
rep2("const _ld=loadKegs;",cust+"\nconst _ld=loadKegs;")
rep2("loadKegs=async q=>{await Promise.all([_ld(q),loadToday(),loadTrove()])};","loadKegs=async q=>{await Promise.all([_ld(q),loadToday(),loadTrove(),loadCust()])};")
rep2("const save=()=>{try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){}};","const save=()=>{try{localStorage.setItem(KEY,JSON.stringify(Object.assign({},S,{cust:[]})))}catch(e){}};")
rep2("'Mirrored from Square, the same list as rewards. Edits save back to Square.'","(S.custLive?`${S.cust.length} customers from Square · view only`:'Loading from Square…')")
rep2("""<div class="g2" style="margin-top:10px"><div><p style="font-size:14px;color:var(--mut)">eGift balance (store credit)</p>""","""${c.live?'':`<div class="g2" style="margin-top:10px"><div><p style="font-size:14px;color:var(--mut)">eGift balance (store credit)</p>""")
rep2("""<p class="cred">${c.pts||0} pts</p></div></div>""","""<p class="cred">${c.pts||0} pts</p></div></div>`}""")
rep2("""<div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:6px"><button class="btn p" data-a="newreq\"""","""${c.live?'<p class="why" style="margin-top:6px">From Square, view only. Change customer details in Square.</p>':''}<div style="display:${c.live?'none':'flex'};gap:10px;flex-wrap:wrap;margin-top:6px"><button class="btn p" data-a="newreq\"""")
rep2("Customers aren’t connected in this test copy yet.","${S.cust.length?'Pick someone from the list.':S.custLive?'No Square customers found.':'Loading customers from Square…'}")
rep2(">No customers yet</h2>",">${S.cust.length?'Customers':'No customers yet'}</h2>")
rep2("function signOut(err){localStorage.removeItem(PINK);","function signOut(err){localStorage.removeItem(PINK);S.cust=[];S.custLive=0;S.sel=null;")
open(dst,'w').write(s); print('ok7')
# ---------- stage 7b: customers load once (cached on the server), Trove on the staff Inventory screen ----------
s=open(dst).read()
rep2("""async function loadCust(){try{const j=await api('customers');S.cust=(j.customers||[]).map(c=>({id:c.id,name:c.name||c.email||c.phone||'Square customer',phone:c.phone||'',email:c.email||'',live:1}));S.custLive=Date.now();render()}catch(e){}}""",
"""let CUST_AT=0,CUST_BUSY=0;S.custLive=0;S.custErr='';
async function loadCust(force){if(CUST_BUSY||(!force&&CUST_AT&&Date.now()-CUST_AT<4*3600e3&&S.cust.length))return;CUST_BUSY=1;
 try{const j=await api('customers');const R=j.rows||(j.customers||[]).map(c=>[c.id,c.name,c.phone,c.email]);
  S.cust=R.map(r=>({id:r[0],name:r[1]||r[3]||r[2]||'Square customer',phone:r[2]||'',email:r[3]||'',live:1}));S.custLive=CUST_AT=Date.now();S.custErr=''}
 catch(e){S.custErr=/still loading/i.test(e.message)?'Square customers are still loading. Try again in a minute.':'Couldn’t load customers from Square. Tap Refresh to try again.'}
 CUST_BUSY=0;if(S.tab==='customers')render()}""")
rep2("loadKegs=async q=>{await Promise.all([_ld(q),loadToday(),loadTrove(),loadCust()])};","loadKegs=async q=>{loadCust(!q);await Promise.all([_ld(q),loadToday(),loadTrove()])};")
rep2("const save=()=>{try{localStorage.setItem(KEY,JSON.stringify(Object.assign({},S,{cust:[]})))}catch(e){}};","const save=()=>{try{localStorage.setItem(KEY,JSON.stringify(Object.assign({},S,{cust:[],custLive:0,custErr:''})))}catch(e){}};")
rep2("(S.custLive?`${S.cust.length} customers from Square · view only`:'Loading from Square…')","(S.custLive?`${S.cust.length.toLocaleString()} customers from Square · view only`:S.custErr||'Loading from Square…')")
rep2("S.custLive?'No Square customers found.':'Loading customers from Square…'","S.custLive?'No Square customers found.':S.custErr||'Loading customers from Square… The first load can take a minute.'")
rep2("function signOut(err){localStorage.removeItem(PINK);S.cust=[];S.custLive=0;S.sel=null;","function signOut(err){localStorage.removeItem(PINK);S.cust=[];S.custLive=0;S.sel=null;CUST_AT=0;")
# staff Inventory: show the Trove (and a search of it when a section is tapped)
rep2("""  <p class="why" style="text-align:center;margin:10px 0 18px">Pick one. It sets the Square category, then you scan or take a photo.</p>
  <section class="card"><div class="ch"><h2>Recently added</h2>""","""  <p class="why" style="text-align:center;margin:10px 0 18px">Pick one. It sets the Square category, then you scan or take a photo.</p>
  ${S.iq?`<section class="card"><div class="ch"><h2>${esc(S.iq)}</h2><button class="btn" data-a="iqset" data-v="">Back to all Trove</button></div>${S.trove.filter(t=>LIVE(t)&&(t.artist+' '+t.title+' '+t.where+' '+(t.code||'')).toLowerCase().includes(S.iq.toLowerCase())).map(irow).join('')||'<p class="empty">Nothing here.</p>'}</section>`:troveHome()}
  <section class="card"><div class="ch"><h2>Recently added</h2>""")
open(dst,'w').write(s); print('ok7b')
s=open(dst).read()
rep2("function clist(L){return L.map(","function clist(L){const more=L.length-60;return L.slice(0,60).map(")
rep2("""open`:''}</small></button>`}).join('')||'<p class="empty">No one found.</p>'}""","""open`:''}</small></button>`}).join('')+(more>0?`<p class="empty">${more.toLocaleString()} more. Type a name, phone or email to narrow it down.</p>`:'')||'<p class="empty">No one found.</p>'}""")
open(dst,'w').write(s); print('ok7c')
