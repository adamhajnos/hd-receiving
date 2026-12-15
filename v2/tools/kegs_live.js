/* ---------- v2: beer screens write to the real Kegs tab (same rules as v1 backstage.html) ---------- */
const POUR2={div:20,plus:1,step:0.5},SIZE2={'1/6':1,'1/4':1.5,'1/2':3};
function pourPrice(cost,size){const f=SIZE2[String(size||'1/6').replace(/\s*bbl.*/i,'').trim()];if(!f||!(cost>0))return null;const raw=cost/(POUR2.div*f)+POUR2.plus;return Math.floor(raw/POUR2.step+0.5+1e-9)*POUR2.step}
const bkey=x=>String(x||'').toLowerCase().replace(/&/g,'and').replace(/\(.*?\)/g,' ').replace(/\b(brewing|brewery|brewers|beer|company|co|inc|the)\b/g,' ').replace(/[^a-z0-9]/g,'');
function kegExpected(L,k){const b=bkey(k.beer),w=bkey(k.brewery);return L.find(x=>x.status==='ordered'&&bkey(x.beer)===b&&(!w||!bkey(x.brewery)||bkey(x.brewery).includes(w)||w.includes(bkey(x.brewery))))}
function kegIn(L,o){const e=kegExpected(L,o);if(!e){L.push(o);return o}
 const half=/1\/2|half/i.test(o.size||e.size||''),price=(half&&e.price)?e.price:(o.price||e.price||null);
 const keep={city:e.city,style:e.style,abv:e.abv,ibu:e.ibu,oid:e.oid,eta:e.eta,deposit:e.deposit,orderedAt:e.orderedAt,note:e.note,src:e.src};
 Object.assign(e,o,{price,size:o.size||e.size,cost:o.cost||e.cost,supplier:o.supplier||e.supplier,arrivedAt:Date.now()});
 Object.keys(keep).forEach(f=>{if(keep[f]&&!e[f])e[f]=keep[f];if(f==='oid'||f==='eta'||f==='orderedAt')e[f]=keep[f]});return e}
/* find the sheet keg behind a v2 card, in a freshly loaded list */
function rfind(L,k){if(!k)return null;if(k.roid)return L.find(x=>x.oid===k.roid)||null;return L.find(x=>x.key===k.rkey&&x.status===k.rst&&(k.rst!=='tap'||+x.tap===+k.tap))||L.find(x=>x.key===k.rkey&&x.status===k.rst)||null}
const kid=id=>S.kegs.find(x=>x.id===id)||(S.kexp||[]).find(x=>x.id===id);
let KBUSY=false;
/* load fresh, change, save the whole list, log it: the same path v1 uses, so both apps stay in step */
async function kegAct(change,summary,data){if(KBUSY){toast('One moment, still saving…');return null}KBUSY=true;toast('Saving…');
 try{const j=await api('kegload');const L=j.list||[];const r=change(L);if(r===false)throw new Error('That keg changed on another iPad. Refreshed, try again.');
  await api('kegsave',{list:L});S.raw=L;applyRaw(L);render();toast(summary);api('log',{task:'keg',summary,data:data||{}}).then(()=>loadToday()).catch(()=>{});return r}
 catch(e){toast(/PIN/i.test(e.message)?'Sign in again.':/another iPad/.test(e.message)?e.message:'Couldn’t save. Check the wifi and try again.');loadKegs(true);return null}
 finally{KBUSY=false}}
function applyRaw(L){S.kegs=L.map(mapKeg).filter(Boolean);S.kexp=L.map(mapExp).filter(Boolean).sort((a,b)=>String(a.eta||'9').localeCompare(String(b.eta||'9')));save()}
function mapExp(k,i){if(k.status!=='ordered')return null;return {id:'X'+(k.oid||i),roid:k.oid||'',rkey:k.key,rst:'ordered',name:k.beer||'(no name)',brew:k.brewery||'',size:kSize(k.size),cost:+k.cost||0,deposit:+k.deposit||0,sup:k.supplier||'',eta:k.eta||'',note:k.note||'',src:k.src||'',price:+k.price||0}}
/* Square: same call v1 makes when a keg goes on a tap */
async function kegSquare2(raw,n,pu){if(!raw||!(raw.price>0))return;try{const r=await api('kegsquare',{tap:n,beer:raw.beer,brewery:raw.brewery,key:raw.key,size:raw.size||'',sqid:raw.sqid||'',price:raw.price,at:Date.now(),pu:pu?1:0});
  const msg=pu?'Square price updated: '+r.name+' $'+Number(raw.price).toFixed(2):'Square: '+(r.created?'new item ':'item ')+r.tap+' '+r.name+(r.archived&&r.archived.length?' (archived '+r.archived.join(', ')+')':'')+'. Add it to Favorites.';
  toast(msg);api('log',{task:'keg',summary:msg,data:{action:'square',tap:n,beer:raw.beer}}).catch(()=>{});
  if(r.id&&r.id!==raw.sqid){const j=await api('kegload');const L=j.list||[];const x=L.find(y=>y.key===raw.key&&y.status==='tap'&&+y.tap===+n);if(x){x.sqid=r.id;await api('kegsave',{list:L});S.raw=L;applyRaw(L);render()}}}
 catch(e){const m='Square did not update for tap '+n+': '+String(e.message||e).slice(0,120)+'. Tell Adam.';toast(m);api('log',{task:'keg',summary:m,data:{action:'square-fail',tap:n,beer:raw.beer}}).catch(()=>{})}}
/* kicked */
A.dokick=b=>{close();const k=kid(b.dataset.id);if(!k)return;kegAct(L=>{const x=rfind(L,k);if(!x)return false;const n=x.tap;x.lastTap=n;x.status='empty';x.tap=null;x.days=0;x.kickedAt=Date.now();return x},`Kicked: ${k.name} (tap ${k.tap})`,{beer:k.name,brewery:k.brew,tap:k.tap,action:'kick'})};
/* put on tap: needs a price, Star San ticked, then Square */
A.dopute=b=>{const k=kid(b.dataset.id);if(!k)return;let tp=b.dataset.t;
 if(!b.dataset.ok){if(!document.getElementById('ss').checked)return;tp=SH.querySelector('[name=tp]:checked').value;
  if(!(k.price>0)){A.kprice({dataset:{id:k.id,t:tp}});return}
  if(outR(k.price)){modal(`<h2>Check the price</h2><p><b>${esc(k.name)}</b> is <b>${money(k.price)}</b> a pour, outside the usual ${money(PR().lo)}–${money(PR().hi)}.</p><div class="x"><button class="btn" data-a="close">Cancel</button><button class="btn" data-a="kprice" data-id="${k.id}" data-t="${tp}">Change price</button><button class="btn p" data-a="dopute" data-id="${k.id}" data-t="${tp}" data-ok="1">Put on tap at ${money(k.price)}</button></div>`);return}}
 close();const n=+tp;
 kegAct(L=>{if(L.some(x=>x.status==='tap'&&+x.tap===n))return false;const x=rfind(L,k);if(!x)return false;if(!(x.price>0))x.price=k.price;x.status='tap';x.tap=n;x.days=0;return x},
  `On tap ${n}: ${k.name} (${money(k.price)}). Star San run.`,{beer:k.name,brewery:k.brew,tap:n,price:k.price,action:'place',starSan:true})
 .then(x=>{if(x){S.btab='taps';render();kegSquare2(x,n,false)}})};
/* price: set or change (on tap also updates Square) */
A.kprice=b=>{const k=kid(b.dataset.id);if(!k)return;const sug=pourPrice(k.cost,k.size);
 modal(`<h2>Price for ${esc(k.name)}</h2><p style="color:var(--mut)">12 oz pour.${sug?` From the keg cost: ${money(sug)}.`:''}</p><label class="f">Price ($)<input id="kpr2" type="number" step="0.25" min="0" inputmode="decimal" value="${k.price||sug||''}"></label><div class="x"><button class="btn" data-a="close">Cancel</button><button class="btn p" data-a="ksetprice" data-id="${k.id}" data-t="${b.dataset.t||''}">Save price</button></div>`)};
A.ksetprice=b=>{const v=parseFloat(document.getElementById('kpr2').value);if(!(v>0)){toast('Enter a price, like 6.50');return}const k=kid(b.dataset.id),t=b.dataset.t;close();
 kegAct(L=>{const x=rfind(L,k);if(!x)return false;x.price=v;return x},`Price: ${k.name} $${v.toFixed(2)}`,{beer:k.name,price:v,action:'price'})
 .then(x=>{if(!x)return;if(x.status==='tap'&&x.tap)kegSquare2(x,x.tap,true);else if(t)A.puton({dataset:{id:S.kegs.find(y=>y.rkey===x.key&&y.rst===x.status)?.id||k.id}})})};
/* beer details */
A.ksave=b=>{const k=kid(b.dataset.id),v=document.getElementById('ka').value.replace(/[^0-9.]/g,''),st=k.style;close();
 kegAct(L=>{const x=rfind(L,k);if(!x)return false;x.abv=v;if(st)x.style=st;delete x.infoGuess;return x},`Beer details: ${k.name}${st?' · '+st:''}${v?' · '+v+'%':''}`,{beer:k.name,brewery:k.brew,style:st,abv:v,action:'details'})};
/* empties: undo a kick, picked up */
A.kback=b=>{const k=kid(b.dataset.id);if(!k)return;kegAct(L=>{const x=rfind(L,k);if(!x)return false;const free=x.lastTap&&!L.some(y=>y.status==='tap'&&+y.tap===+x.lastTap);if(free){x.status='tap';x.tap=x.lastTap}else x.status='deck';return x},`Keg restored: ${k.name}`,{beer:k.name,action:'undo'})};
A.kpicked=b=>{const k=kid(b.dataset.id);if(!k)return;kegAct(L=>{const x=rfind(L,k);if(!x)return false;x.status='returned';x.returnedAt=Date.now();return x},`Empty picked up: ${k.name} (${k.brew})`,{beer:k.name,brewery:k.brew,action:'pickedup'})};
/* expected: arrived or cancelled (never delete: the order-email reader would add it back) */
A.xarrive=b=>{const k=kid(b.dataset.id);if(!k)return;kegAct(L=>{const x=rfind(L,k);if(!x)return false;const half=/1\/2/.test(x.size||'');x.price=(half&&x.price)?x.price:(pourPrice(x.cost,x.size)||x.price||null);x.status='deck';x.days=0;x.arrivedAt=Date.now();return x},`Arrived, on deck: ${k.name}`,{beer:k.name,brewery:k.brew,supplier:k.sup,action:'arrived'})};
A.xcancel=b=>{const k=kid(b.dataset.id);if(!k)return;modal(`<h2>Order cancelled?</h2><p><b>${esc(k.name)}</b> from ${esc(k.sup||k.brew)} comes off Expected.</p><div class="x"><button class="btn" data-a="close">Keep it</button><button class="btn p" data-a="xcancel2" data-id="${k.id}">Yes, cancelled</button></div>`)};
A.xcancel2=b=>{close();const k=kid(b.dataset.id);kegAct(L=>{const x=rfind(L,k);if(!x)return false;x.status='cancelled';x.cancelledAt=Date.now();return x},`Order cancelled: ${k.name}`,{beer:k.name,brewery:k.brew,supplier:k.sup,action:'ordercancel'})};
/* receive kegs by hand (invoice photo reading stays in the regular Backstage for now) */
A.recv=()=>{S.rv={manual:true,sup:'',inv:'',lines:[{brew:'',name:'',size:'1/6',cost:'',abv:'',style:''}]};S.view==='phone'?S.ptab='recv':S.tab='recv';render();scrollTo(0,0)};
A.toq=()=>{const r=S.rv;if(toqWhy(r))return;close();const rows=r.lines.map(l=>({beer:l.name.trim(),brewery:l.brew.trim(),size:l.size,cost:+l.cost,abv:l.abv===''?'':String(l.abv),style:l.style||''}));
 kegAct(L=>{rows.forEach(k=>{const price=pourPrice(k.cost,k.size);const o=kegIn(L,{key:k.beer+'|'+k.brewery,beer:k.beer,brewery:k.brewery,size:k.size,style:k.style,abv:k.abv,price,cost:k.cost,status:'deck',tap:null,days:0,lastTap:null,supplier:r.sup.trim()});k.price=price});return true},
  `Kegs received from ${r.sup.trim()||'a distributor'}: ${rows.map(k=>k.beer).join(', ')}`,{supplier:r.sup.trim(),invoice:r.inv.trim(),kegs:rows.map(k=>({beer:k.beer,brewery:k.brewery,cost:k.cost})),byhand:true,from:'v2'})
 .then(ok=>{if(ok){S.rv=null;S.btab='queue';S.tab='bar';if(S.view==='phone')S.ptab='bar';render()}})};
function expBody(){const X=S.kexp||[];if(!X.length)return '<p class="empty card">Nothing expected. Orders show up here from the order emails, or add them in the regular Backstage.</p>';
 const td=new Date().toISOString().slice(0,10);
 return `<section class="card taps">${X.map(k=>`<div class="tr er"><span class="tn q">${ic('box',16)}</span><div class="tb"><b>${esc(k.name)}</b><small><span class="brw">${esc(k.brew)}</span> · ${k.size}${k.sup&&bkey(k.sup)!==bkey(k.brew)?' · from '+esc(k.sup):''}${k.cost?' · '+money(k.cost):''}</small><em ${k.eta&&k.eta<td?'style="color:var(--late);font-weight:700"':''}>${k.eta?(k.eta<td?'Late, was due ':'Due ')+new Date(k.eta+'T12:00').toLocaleDateString('en-US',{weekday:'short',month:'numeric',day:'numeric'}):'No delivery date'}${k.note?' · '+esc(k.note):''}</em></div><span class="acts"><button class="btn" data-a="xcancel" data-id="${k.id}">Cancelled</button><button class="btn p kb" data-a="xarrive" data-id="${k.id}">It’s here</button></span></div>`).join('')}</section><p style="color:var(--mut);font-size:14px">“It’s here” moves the keg to the Queue with its pour price.</p>`}
function empBody(){const E=S.kegs.filter(k=>k.st==='empty');if(!E.length)return '<p class="empty card">No empties waiting.</p>';
 return `<section class="card taps">${E.map(k=>`<div class="tr er"><span class="tn q">${ic('keg',16)}</span><div class="tb"><b>${esc(k.name)}</b><small>${esc(k.brew)}${k.sup&&bkey(k.sup)!==bkey(k.brew)?' · '+esc(k.sup):''} · ${k.size}</small><em>Waiting for pickup</em></div><span class="acts"><button class="btn" data-a="kback" data-id="${k.id}">Undo kick</button><button class="btn p kb" data-a="kpicked" data-id="${k.id}">Picked up</button></span></div>`).join('')}</section><p style="color:var(--mut);font-size:14px">Tap Picked up when the driver takes the keg. Kicked by mistake? Undo puts it back.</p>`}
