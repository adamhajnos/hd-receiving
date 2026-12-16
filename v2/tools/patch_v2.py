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
# ---------- stage 8: Adam's 12/15 change queue ----------
s=open(dst).read()
# icons
rep2("const ic=(n,s=22,w=2)=>","I.book='<path d=\"M4 19.5A2.5 2.5 0 0 1 6.5 17H20V3H6.5A2.5 2.5 0 0 0 4 5.5v14z\"/><path d=\"M6.5 17A2.5 2.5 0 0 0 4 19.5 2.5 2.5 0 0 0 6.5 22H20v-5\"/>';I.clip='<rect x=\"8\" y=\"2\" width=\"8\" height=\"4\" rx=\"1\"/><path d=\"M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2\"/>';\nconst ic=(n,s=22,w=2)=>")
# 1. Queue -> On deck
for a,b in [("days in the queue","days on deck"),("'Oldest in the queue.'","'Oldest on deck.'"),("`Queue · ${Q.length}`","`On deck · ${Q.length}`"),(">From queue<",">From on deck<"),("Queue is empty. Receive kegs to fill it.","Nothing on deck. Receive kegs to fill it."),("${Q.length} in the queue","${Q.length} on deck"),("it moves to the Queue","it moves to On deck"),("to the queue</button>","to On deck</button>"),("Tap Add to the queue.","Tap Add to On deck."),("'Bar > Queue.'","'Bar > On deck.'"),("duplicate kegs in the queue","duplicate kegs on deck"),("kegs in the queue</b>","kegs on deck</b>"),("moves the keg to the Queue","moves the keg to On deck")]:
    rep2(a,b)
# 2. the featured "Put on next" keg is not listed again below it; numbers are plain (1, 2, 3)
rep2("""function callout(){
 const T=S.kegs.filter(k=>k.st==='tap'),Q=S.kegs.filter(k=>k.st==='deck').sort((a,b)=>a.at-b.at),c=mix(T),G=gaps(c);
 const pick=G.map(g=>Q.find(k=>fam(k)===g.f)).find(Boolean)||Q[0];""","""function nextPick(){const T=S.kegs.filter(k=>k.st==='tap'),Q=S.kegs.filter(k=>k.st==='deck').sort((a,b)=>a.at-b.at),G=gaps(mix(T));return G.map(g=>Q.find(k=>fam(k)===g.f)).find(Boolean)||Q[0]}
function callout(){
 const T=S.kegs.filter(k=>k.st==='tap'),c=mix(T),G=gaps(c);
 const pick=nextPick();""")
rep2("""if(bt==='queue')body=callout()+(Q.length?`<section class="card taps">${Q.map((k,i)=>brow(k,{t:'Q'+(i+1),cls:'q'}""","""const PK=nextPick(),QL=Q.filter(k=>k!==PK);
 if(bt==='queue')body=callout()+(Q.length?`${QL.length?`<section class="card taps">${QL.map((k,i)=>brow(k,{t:i+2,cls:'q'}""")
rep2("""</button>`)).join('')}</section>${free?'':`<p class="lk nf">All ${S.taps} taps are full.""","""</button>`)).join('')}</section>`:''}${free?'':`<p class="lk nf">All ${S.taps} taps are full.""")
rep2("Oldest first. The suggestion above picks for the flavor gap instead.","The rest, oldest first. The pick above fills a flavor gap, so it can jump the line.")
# 4. Bar: Receive keg is the same tile as on Inventory, left, above the tabs
rep2(""",`<button class="btn p" data-a="recv">Receive kegs</button>`)+
 `<div class="seg" role="tablist\"""",""")+
 `<div class="tiles t4"><button class="tile" data-a="recv"><span class="ti">${ic('keg',40,2)}</span><b>Receive keg</b></button></div><div class="seg" role="tablist\"""")
rep2(".backb{",".tiles.t4{grid-template-columns:repeat(4,minmax(0,1fr))}@media(max-width:700px){.tiles.t4{grid-template-columns:repeat(2,minmax(0,1fr))}}.qtiles{grid-template-columns:repeat(2,minmax(0,1fr))}.qtiles .tile{min-height:116px}.qtiles .tile b{font-size:19px}.qtiles .ti{width:56px;height:56px;border-radius:14px}.supg{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:0 18px;padding:0 16px 8px}@media(max-width:800px){.supg{grid-template-columns:minmax(0,1fr)}}.supr{display:flex;align-items:center;gap:10px;min-height:60px;border-top:1px solid var(--line)}.supr>span{flex:1;min-width:0;display:flex;flex-direction:column}.supr small{font-size:13px;color:var(--mut)}.supr .btn{min-height:44px;font-size:15px}.supr .btn:disabled{opacity:.55}.suph{grid-column:1/-1;padding:14px 0 4px;font-size:13px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--mut)}.pkh{display:flex;align-items:center;gap:12px;flex-wrap:wrap;padding:12px 16px;background:#FAFAF8;border-top:1px solid var(--line)}.pkh:first-child{border-top:0}.pkh>div{flex:1;min-width:0}.pkh small{display:block;font-size:13px;color:var(--mut)}.emtop{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin:0 0 10px}.emtop>span{flex:1;min-width:0;display:flex;flex-direction:column}.emtop b{font-size:17px}.emtop small{font-size:13px;color:var(--mut)}.emlist{padding:0 16px 4px}.emb{padding:12px 0 2px;font-size:13px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--mut)}.emr{display:flex;align-items:center;gap:10px;min-height:48px;border-bottom:1px solid var(--line)}.emr:last-child{border-bottom:0}.emr>span{flex:1;min-width:0;display:flex;align-items:baseline;gap:8px}.emr>span b{font-size:16px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.emr small{font-size:13px;color:var(--mut)}.emr .btn{min-height:40px;font-size:14px;padding:0 12px}.emr .lnk{font-size:14px}.pkall{display:flex;flex-direction:column;gap:10px;max-height:55vh;overflow:auto}.pka{border:1px solid var(--line);border-radius:12px;padding:10px 12px}.pka label{display:flex;align-items:center;gap:8px;min-height:40px}.pka input{width:22px;height:22px}.pka small{color:var(--mut)}.pka summary{font-size:14px;color:var(--mut);cursor:pointer;padding:4px 0}.supq{padding:0 16px 10px}.supq input{width:100%;min-height:52px;border-radius:12px;border:1.5px solid var(--bd,#CFCFCB);padding:0 14px;font:inherit;font-size:17px;background:#fff}.supopen{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin:0 16px 10px;padding:10px 12px;border-radius:12px;background:#FFF4EC}.supopen>b{font-size:13px;text-transform:uppercase;letter-spacing:.06em;margin-right:4px}.supo{display:inline-flex;align-items:center;gap:6px;background:#fff;border-radius:999px;padding:4px 6px 4px 12px;font-weight:700;font-size:14px;min-height:40px}.supo small{color:var(--mut);font-weight:400}.supo .lnk{min-height:36px;font-size:13px}.supcats{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:4px 18px;padding:0 16px 14px}@media(max-width:1000px){.supcats{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:560px){.supcats{grid-template-columns:minmax(0,1fr)}}.supc h3{font-size:13px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--mut);margin:12px 0 6px}.supchips{display:flex;flex-direction:column;gap:6px}.supchip{display:flex;align-items:center;gap:10px;width:100%;min-height:46px;padding:6px 12px;border-radius:12px;border:1.5px solid #141414;background:#fff;font:inherit;font-weight:700;font-size:15px;text-align:left;cursor:pointer}.supchip>span:last-child{display:flex;flex-direction:column;min-width:0}.supchip .plus{display:inline-flex;align-items:center;justify-content:center;width:24px;height:24px;border-radius:999px;background:var(--or);color:#141414;font-weight:800;flex:none}.supchip.on{border-color:transparent;background:#EDEDEA;color:var(--mut);cursor:default}.supchip small{font-weight:400;font-size:12px}.supc[hidden],.supchip[hidden]{display:none}.btn.gl{display:inline-flex;align-items:center;gap:8px}\n.backb{")
# 4/5. Inventory: Beer + Supplies tiles (staff), buttons (manager), supplies section on both
rep2("""return header('Inventory','What are you adding?')+`<div class="tiles">${CATS.map(([k,l,icn])=>`<button class="tile" data-a="addcat" data-v="${k}"><span class="ti">${ic(icn,40,2)}</span><b>${k}</b></button>`).join('')}</div>""","""return header('Inventory','What are you adding?')+`<div class="tiles t4">${CATS.map(([k,l,icn])=>`<button class="tile" data-a="addcat" data-v="${k}"><span class="ti">${ic(icn,40,2)}</span><b>${k}</b></button>`).join('')}<button class="tile" data-a="recv"><span class="ti">${ic('keg',40,2)}</span><b>Beer</b></button><button class="tile" data-a="supgo"><span class="ti">${ic('clip',40,2)}</span><b>Supplies</b></button></div>""")
rep2("Pick one. It sets the Square category, then you scan or take a photo.","Records, CDs, tapes, merch, snacks: pick one, then scan or take a photo. Beer opens Receive keg.")
rep2("""<p class="why" style="margin-top:10px">Looking for something, or need to hold it for a customer? Use <button class="lnk" data-a="go" data-v="find">Find</button>.</p>`}""","""<p class="why" style="margin-top:10px">Looking for something, or need to hold it for a customer? Use <button class="lnk" data-a="go" data-v="find">Find</button>.</p>${supHTML()}`}""")
rep2("""<button class="btn" data-a="ubulk">Bulk add used</button>""","""<button class="btn gl" data-a="recv">${ic('keg',18)}Beer</button><button class="btn gl" data-a="supgo">${ic('clip',18)}Supplies</button><button class="btn" data-a="ubulk">Bulk add used</button>""")
# 6. Help: Full guide stands out
rep2("""<a class="btn" href="https://claude.ai/artifact/UsT5i52u3fuT3LQHNP2V6R" target="_blank" rel="noopener">Full guide</a>""","""<a class="btn p gl" style="color:#fff;min-height:56px;font-size:17px;padding:0 20px" href="https://claude.ai/artifact/UsT5i52u3fuT3LQHNP2V6R" target="_blank" rel="noopener">${ic('book',22,2.2)}Full guide</a>""")
# 7. Today: quick links as tiles; no Waiting on Bell
rep2(""" <div class="g2">
  <button class="qa" data-a="arecvgo"><i>${ic('rec')}</i>Add records</button>
  <button class="qa" data-a="newreq"><i>${ic('msg')}</i>New request</button>
  <button class="qa" data-a="drop"><i>${ic('box')}</i>Log drop-off</button>
  <button class="qa" data-a="shiftnote"><i>${ic('note')}</i>Shift note</button>
 </div>
 ${bellBox()}""",""" <div class="tiles qtiles">
  <button class="tile" data-a="arecvgo"><span class="ti">${ic('rec',30,2)}</span><b>Add records</b></button>
  <button class="tile" data-a="newreq"><span class="ti">${ic('msg',30,2)}</span><b>New request</b></button>
  <button class="tile" data-a="drop"><span class="ti">${ic('box',30,2)}</span><b>Log drop-off</b></button>
  <button class="tile" data-a="shiftnote"><span class="ti">${ic('note',30,2)}</span><b>Shift note</b></button>
 </div>""")
# 3 + 5: data, empties grouped by supplier with Email rep to pick up, office supplies
js=r"""
/* ---------- Office supplies (from v1 Backstage). Anyone can request; Request greys out for 7 days after the last request. ---------- */
var SUPL={General:['Clear tape','Blue tape','Sticky notes','Black markers','Pens','Chalk markers','Paper clips'],Register:['Checks','Cash','Change','Money sleeves','Drop-off sheets','Gift cards','Business cards'],Player:['Needle','Gel'],Bathroom:['Toilet paper','Dispenser paper towels','Room spray','Dispenser soap'],Bar:['Cups','Clean rags','Paper towels','Wipes','Acid solution','Soap'],Cleaning:['Multi-purpose cleaner','Duster sleeves','Swiffer pads','Trash bags','Record cleaner ingredients'],Records:['Bags','Outer sleeves','Inner sleeves','XL sleeves','Genre tabs','Price gun labels','Avery 8161 labels'],Shipping:['Packing tape','Printer paper','Padding material','Printer ink']};
S.supOpen=S.supOpen||{};S.supLast=S.supLast||{};
async function loadSup(){try{const j=await api('supplystate');S.supOpen=j.state||{};S.supLast=j.last||{};if(S.tab==='records')render()}catch(e){}}
var sDate=ts=>new Date(ts).toLocaleDateString('en-US',{month:'short',day:'numeric'});
function supChip(n){const l=(S.supLast||{})[n],ms=l?Date.now()-new Date(l.ts).getTime():1e15,left=Math.ceil((7*864e5-ms)/864e5),grey=left>0;
 return `<button class="supchip${grey?' on':''}" data-a="supreq" data-v="${esc(n)}" data-q="${esc(n.toLowerCase())}" ${grey?'disabled':''} aria-label="${grey?esc(n)+', requested':'Request '+esc(n)}">${grey?ic('check',16):'<span class="plus">+</span>'}<span>${esc(n)}${grey?`<small>Requested ${sDate(l.ts)}${l.who?' by '+esc(l.who):''}</small>`:''}</span></button>`}
function supHTML(){if(!window.SUPL)return '';const O=Object.keys(S.supOpen||{}).sort();
 return `<section class="card" id="supplies" style="margin-top:14px"><div class="ch"><h2>Office supplies</h2><span>Tap an item to request it. Requests go in the evening supplies email.</span></div><div class="supq"><input id="supq" type="search" placeholder="Find a supply, like tape or cups" aria-label="Find a supply" autocomplete="off"></div>${O.length?`<div class="supopen"><b>Requested · ${O.length}</b>${O.map(n=>{const l=(S.supLast||{})[n]||S.supOpen[n]||{};return `<span class="supo">${esc(n)}<small>${l.ts?sDate(l.ts):''}</small>${isMgr()?`<button class="lnk" data-a="supdone" data-v="${esc(n)}">Restocked</button>`:''}</span>`}).join('')}</div>`:''}<div class="supcats">${Object.keys(SUPL).map(c=>`<div class="supc"><h3>${c}</h3><div class="supchips">${SUPL[c].map(supChip).join('')}</div></div>`).join('')}</div><p class="why supnone" hidden style="padding:0 16px 14px">No supply matches that. Try a shorter word.</p></section>`}
if(!window.__supq){window.__supq=1;document.addEventListener('input',e=>{if(!e.target||e.target.id!=='supq')return;const q=e.target.value.trim().toLowerCase();let any=0;
 document.querySelectorAll('#supplies .supc').forEach(c=>{let n=0;c.querySelectorAll('.supchip').forEach(b=>{const m=!q||b.dataset.q.includes(q)||c.querySelector('h3').textContent.toLowerCase().includes(q);b.hidden=!m;if(m)n++});c.hidden=!n;any+=n});
 const z=document.querySelector('#supplies .supnone');z&&(z.hidden=!!any)})}
A.supgo=()=>{if(S.tab!=='records'){S.tab='records';render()}setTimeout(()=>{const e=document.getElementById('supplies');e&&e.scrollIntoView({behavior:'smooth',block:'start'})},30)};
A.supreq=async b=>{const n=b.dataset.v;b.disabled=true;try{await api('log',{who:S.person,task:'supplies',summary:'Restock requested: '+n+'. Included in the evening supplies email.',data:{item:n,request:true}});const ts=new Date().toISOString();S.supOpen[n]={ts};S.supLast[n]={ts,who:S.person||''};render();toast(`<b>${esc(n)}</b> requested.`)}catch(e){b.disabled=false;toast('Couldn’t save. Check the wifi and try again.')}};
A.supdone=async b=>{const n=b.dataset.v;try{await api('log',{who:S.person,task:'supplies',summary:'Restocked: '+n,data:{item:n,cancelled:true}});delete S.supOpen[n];render();toast(`<b>${esc(n)}</b> marked restocked.`)}catch(e){toast('Couldn’t save. Check the wifi and try again.')}};

/* ---------- Empties: Email rep to pick up (shop inbox, CC Adam; once per supplier every 10 days) ---------- */
var pkKey=s=>String(s||'').toLowerCase().replace(/&/g,'and').replace(/\b(brewing|brewery|brewers|beer|beverage|company|co|inc|the|distributing|east|group|wine|and|spirits)\b/g,' ').replace(/[^a-z0-9]/g,'');
var pkSame=(a,b)=>{a=pkKey(a);b=pkKey(b);return !!a&&!!b&&(a===b||a.startsWith(b)||b.startsWith(a))};
S.pk=S.pk||{last:{},who:{}};
async function loadPick(){const E=S.kegs.filter(k=>k.st==='empty'),sups=[...new Set(E.map(pkSup))];if(!sups.length)return;try{const j=await api('pickupstate',{sups});S.pk={last:j.last||{},who:j.who||{}};if(S.tab==='bar')render()}catch(e){}}
function pkSup(k){if(!window.pkKey)return k.sup||k.brew||'Unknown';const n=k.sup||k.brew||'Unknown',f=S.kegs.find(x=>x.st==='empty'&&pkKey(x.sup||x.brew||'Unknown')===pkKey(n));return f?(f.sup||f.brew||'Unknown'):n}
function pkLast(sup){const L=(S.pk||{}).last||{};const k=Object.keys(L).find(x=>pkSame(L[x].supplier||x,sup));return k?L[k]:null}
function pkBtn(sup){const w=((S.pk||{}).who||{})[sup];if(!w)return '<span class="why">Checking…</span>';
 if(w.rule==='wait')return '<span class="why">Takes empties back with the next order</span>';
 if(w.rule!=='email')return '<span class="why">No email on file</span>';
 const l=pkLast(sup),left=l?Math.ceil((10*864e5-(Date.now()-new Date(l.ts).getTime()))/864e5):0;
 return left>0?`<button class="btn gl" disabled>${ic('mail',18)}Emailed ${sDate(l.ts)} · again in ${left} day${left===1?'':'s'}</button>`:`<button class="btn p gl" data-a="pkmail" data-v="${esc(sup)}">${ic('mail',18)}Email rep to pick up</button>${l?`<small>Last emailed ${sDate(l.ts)}</small>`:''}`}
function pkLeft(sup){const l=pkLast(sup);return l?Math.ceil((10*864e5-(Date.now()-new Date(l.ts).getTime()))/864e5):0}
function pkReady(){const W=(S.pk||{}).who||{},E=S.kegs.filter(k=>k.st==='empty');return [...new Set(E.map(pkSup))].filter(s=>W[s]&&W[s].rule==='email'&&pkLeft(s)<=0).sort((a,b)=>a.localeCompare(b))}
function empBody(){const E=S.kegs.filter(k=>k.st==='empty');if(!E.length)return '<p class="empty card">No empties waiting.</p>';
 const cmp=(a,b)=>String(a).localeCompare(String(b),undefined,{sensitivity:'base'}),G={},GK={};E.forEach(k=>{const b0=String(k.brew||'Unknown').trim()||'Unknown',key=b0.toLowerCase(),b=GK[key]||(GK[key]=b0);(G[b]=G[b]||[]).push(k)});
 const W=(S.pk||{}).who||{},loaded=Object.keys(W).length>0,ok=pkReady();
 const stat=!loaded?'Checking which reps can be emailed…':ok.length?'Ready to email: '+ok.map(esc).join(', '):'No reps to email right now';
 return `<div class="emtop"><span><b>${E.length} empt${E.length===1?'y':'ies'}</b><small>${stat}</small></span><button class="btn p gl" data-a="pkall" ${ok.length?'':'disabled'}>${ic('mail',18)}Email all${ok.length?` (${ok.length})`:''}</button></div><section class="card emlist">${Object.keys(G).sort(cmp).map(b=>`<div class="emb">${esc(b)}</div>${G[b].sort((x,y)=>cmp(x.name,y.name)).map(k=>`<div class="emr"><span><b>${esc(k.name)}</b><small>${esc(k.size||'')}</small></span><button class="lnk" data-a="kback" data-id="${k.id}">Undo kick</button><button class="btn kb" data-a="kpicked" data-id="${k.id}">Picked up</button></div>`).join('')}`).join('')}</section><p style="color:var(--mut);font-size:14px">Email all goes from the shop inbox with Adam on CC, one email per supplier, and each supplier can be emailed once every 10 days. Suppliers that take empties back with the next order, or have no email on file, are skipped. Tap Picked up when the driver takes the keg.</p>`}
A.pkall=async b=>{const sups=pkReady();if(!sups.length)return;b.disabled=true;const W=(S.pk||{}).who||{};
 try{const D=[];for(const s of sups){const j=await api('pickupmail',{supplier:s,kegs:pkKegs(s)});D.push({sup:s,d:j.draft})}S.pkAll=D;
  const E=S.kegs.filter(k=>k.st==='empty'),skip=[...new Set(E.map(pkSup))].filter(s=>!sups.includes(s)).sort().map(s=>{const w=W[s]||{};return `${esc(s)} (${w.rule==='wait'?'takes empties with next order':w.rule!=='email'?'no email on file':'emailed '+sDate(pkLast(s).ts)})`});
  modal(`<h2>Email ${D.length} rep${D.length===1?'':'s'} to pick up</h2><p class="why">From the shop inbox, Adam on CC. Untick any you don't want to send.</p><div class="pkall">${D.map((x,i)=>`<div class="pka"><label><input type="checkbox" data-i="${i}" checked> <b>${esc(x.d.supplier)}</b> <small>to ${esc(x.d.to)}</small></label><details><summary>${esc(x.d.subject)}</summary><div class="mailb">${esc(x.d.body)}</div></details></div>`).join('')}</div>${skip.length?`<p class="why" style="margin-top:8px">Skipped: ${skip.join(', ')}</p>`:''}<div class="x"><button class="btn" data-a="close">Cancel</button><button class="btn p" data-a="pkallsend">Send emails</button></div>`,true)}
 catch(e){toast(esc(e.message||'Couldn’t make the emails. Check the wifi.'))}b.disabled=false};
A.pkallsend=async b=>{const D=S.pkAll||[],pick=[...document.querySelectorAll('.pkall input[type=checkbox]')].filter(c=>c.checked).map(c=>D[+c.dataset.i]);if(!pick.length){toast('Nothing ticked.');return}
 b.disabled=true;const sent=[],bad=[];for(const x of pick){b.textContent=`Sending ${sent.length+bad.length+1} of ${pick.length}…`;try{const j=await api('pickupmail',{supplier:x.sup,kegs:pkKegs(x.sup),send:true});S.pk.last[pkKey(x.sup)]={ts:new Date().toISOString(),supplier:x.sup,who:S.person||''};sent.push(x.d.supplier||x.sup)}catch(e){bad.push(x.d.supplier)}}
 close();render();toast(`${sent.length?`<b>Email sent</b> to ${sent.map(esc).join(', ')}.`:''}${bad.length?` Couldn’t send to ${bad.map(esc).join(', ')}. Try again.`:''}`)};
var pkKegs=sup=>S.kegs.filter(k=>k.st==='empty'&&pkSup(k)===sup).map(k=>({beer:k.name,brewery:k.brew,size:k.size}));
A.pkmail=async b=>{const sup=b.dataset.v;b.disabled=true;
 try{const j=await api('pickupmail',{supplier:sup,kegs:pkKegs(sup)});const d=j.draft;S.pkSup=sup;
  modal(`<h2>Email ${esc(d.supplier)} to pick up</h2><dl class="dl"><dt>From</dt><dd>Shop inbox</dd><dt>To</dt><dd>${esc(d.to)}</dd><dt>CC</dt><dd>${esc(d.cc)}</dd><dt>Subject</dt><dd>${esc(d.subject)}</dd></dl><div class="mailb">${esc(d.body)}</div><p class="why" style="margin-top:8px">You can email ${esc(d.supplier)} once every 10 days.</p><div class="x"><button class="btn" data-a="close">Cancel</button><button class="btn p" data-a="pksend">Send email</button></div>`)}
 catch(e){toast(esc(e.message||'Couldn’t make the email. Check the wifi.'));b.disabled=false}};
A.pksend=async b=>{const sup=S.pkSup;b.disabled=true;b.textContent='Sending…';
 try{const j=await api('pickupmail',{supplier:sup,kegs:pkKegs(sup),send:true});close();const d=j.draft;S.pk.last[pkKey(d.supplier)]={ts:new Date().toISOString(),supplier:d.supplier,who:S.person||''};render();toast(`<b>Email sent</b> to ${esc(d.supplier)}.`)}
 catch(e){b.disabled=false;b.textContent='Send email';toast(esc(e.message||'Couldn’t send. Check the wifi and try again.'))}};
"""
rep2("const _ld=loadKegs;",js+"\nconst _ld=loadKegs;")
rep2("loadKegs=async q=>{loadCust(!q);await Promise.all([_ld(q),loadToday(),loadTrove()])};","loadKegs=async q=>{loadCust(!q);await Promise.all([_ld(q),loadToday(),loadTrove(),loadSup()]);loadPick()};")
open(dst,'w').write(s); print('ok8')
s=open(dst).read()
rep2("""aria-pressed="${f===v}">${l}</button>`).join('')}</div><div id="ires">${body}</div>`;""","""aria-pressed="${f===v}">${l}</button>`).join('')}</div><div id="ires">${body}</div>${supHTML()}`;""")
open(dst,'w').write(s); print('ok8b')
# 12/16: Shop screen removed from v2 for now (Adam)
s=open(dst).read()
rep2("['bar','Bar'],['shop','Shop'],['help','Help']]","['bar','Bar'],['help','Help']]")
rep2("['bar','Bar'],['shop','Shop']];","['bar','Bar']];")
rep2("function render(){\n tick();save();","function render(){\n if(S.tab==='shop')S.tab='today';if(S.ptab==='shop')S.ptab='today';tick();save();")
open(dst,'w').write(s); print('ok9')
# 12/16: thousands commas on all numbers shown (Adam): money() and counts go through toLocaleString
s=open(dst).read()
rep2("const money=n=>'$'+(Math.round(n*100)/100).toFixed(n%1?2:0);","const money=n=>{n=Math.round(n*100)/100;const d=n%1?2:0;return '$'+n.toLocaleString('en-US',{minimumFractionDigits:d,maximumFractionDigits:d})};const nf=n=>Number(n||0).toLocaleString('en-US');")
import re as _re
s=_re.sub(r'(?<!value=")\$\{((?:[A-Za-z]+(?:\[[a-z]+\])?\.(?:length|count|qty))|B\.ids\.length\+B\.bins\+1|openOrders\(\)\.length|WAITB\(\)\.length)\}',r'${nf(\1)}',s)
s=s.replace("Price: ${k.name} $${v.toFixed(2)}","Price: ${k.name} ${money(v)}")
open(dst,'w').write(s); print('ok10')
# 12/16: Trove album covers as thumbnails (Adam). Covers come from the shared Covers tab (api 'trove' returns covers, keyed "artist|title" lowercase, filled by v1 iPad lookups); no cover = initials as before.
s=open(dst).read()
rep2("S.trove=L.map(t=>({id:t.code,code:t.code,kind:'Trove',","const CV=j.covers||{};S.trove=L.map(t=>({cover:t.cover||CV[(String(t.artist||'')+'|'+String(t.title||'')).toLowerCase()]||'',id:t.code,code:t.code,kind:'Trove',")
o1="""<span class="cov" aria-hidden="true" style="background:${t.kind==='New'?(catBy(t.upc)||{}).col||'#E8E1D4':t.kind==='Trove'?'#E9D9B8':'#DAD6CE'}">${esc(t.artist.split(' ').map(w=>w[0]).join('').slice(0,2))}</span>"""
rep2(o1,"${t.cover?`<img class=\"cov img\" alt=\"\" loading=\"lazy\" src=\"${esc(t.cover)}\" onerror=\"this.style.visibility='hidden'\">`:`"+o1+"`}")
o2="""<span class="cov" aria-hidden="true" style="background:${x.col||'#CFCBC2'};color:${['#2F5FA8','#C8403A','#C9763A','#5B7FB5'].includes(x.col)?'#fff':'#141414'}">${esc(x.artist.split(' ').map(w=>w[0]).join('').slice(0,2))}</span>"""
rep2(o2,"${x.t&&x.t.cover?`<img class=\"cov img\" alt=\"\" loading=\"lazy\" src=\"${esc(x.t.cover)}\" onerror=\"this.style.visibility='hidden'\">`:`"+o2+"`}")
rep2("modal(`<h2>${esc(t.title||t.artist)}</h2><p style=\"font-size:19px\">${esc(t.artist)}</p>","modal(`${t.cover?`<img alt=\"Cover of ${esc(t.title)}\" src=\"${esc(t.cover)}\" style=\"width:180px;height:180px;object-fit:cover;border-radius:10px;margin-bottom:10px\" onerror=\"this.remove()\">`:''}<h2>${esc(t.title||t.artist)}</h2><p style=\"font-size:19px\">${esc(t.artist)}</p>")
rep2(".btn.gl{","img.cov.img{object-fit:cover;background:#E9D9B8;flex:none}.btn.gl{")
open(dst,'w').write(s); print('ok11')
