/* Backstage v2 TRAINING MODE. Loaded only when the page is opened with ?training.
 * It runs BEFORE the app and swaps the backend for a fake one that lives in this browser:
 *  - every call the app makes to the Apps Script server is answered here, from fake data;
 *  - the app's own storage (PIN, checklists, print queue) moves to a separate "trn:" namespace;
 *  - nothing here can reach the sheet, Square, email or a customer. There is no network call at all.
 * Reset (top bar) throws the fake data away and starts again. Any PIN works.
 * Add &opening to the link to practise the opening checklist (otherwise the shop starts already open).
 * Add &as=bell or &as=staff to practise as Bell (a manager) or as a staff person. PIN 0000 practises a new person's first sign-in.
 * Add &in to skip the sign-in screen, or &first to go straight to a new person's PIN setup.
 * Add &oldserver to see the page as it is before the server that emails Bell about supplies is switched on.
 * Add &printer to practise with a pretend label printer (as in Bluefy on the iPad). Nothing prints. */
(function () {
  'use strict';
  var NS = 'trn:', realLS = window.localStorage, realFetch = window.fetch.bind(window);
  var fake = {
    getItem: function (k) { return realLS.getItem(NS + k); },
    setItem: function (k, v) { return realLS.setItem(NS + k, v); },
    removeItem: function (k) { return realLS.removeItem(NS + k); },
    clear: function () { Object.keys(realLS).filter(function (k) { return k.indexOf(NS) === 0; }).forEach(function (k) { realLS.removeItem(k); }); },
    key: function (i) { return Object.keys(realLS).filter(function (k) { return k.indexOf(NS) === 0; }).map(function (k) { return k.slice(NS.length); })[i] || null; },
    get length() { return Object.keys(realLS).filter(function (k) { return k.indexOf(NS) === 0; }).length; }
  };
  Object.defineProperty(window, 'localStorage', { value: fake, configurable: true });
  try { sessionStorage.removeItem('hd.dev.skip'); } catch (e) {}
  var WANT_OPENING = /[?&]opening\b/.test(location.search);
  if (!WANT_OPENING) window.__hdSkipOpen = 1;
  if (/[?&]in\b/.test(location.search)) fake.setItem('hd.v2.pin', '1234');
  if (/[?&]first\b/.test(location.search)) { fake.removeItem('hd.v2.pin'); window.addEventListener('load', function () { document.getElementById('pini').value = '0000'; document.getElementById('pinf').requestSubmit(); }); }

  /* a pretend JD-268BT over Bluetooth: connects, takes the labels and throws them away */
  if (/[?&]printer\b/.test(location.search)) {
    var PC = { uuid: '00002af1-0000-1000-8000-00805f9b34fb', properties: { write: true, writeWithoutResponse: true }, writeValue: function () { return Promise.resolve(); }, writeValueWithoutResponse: function () { return Promise.resolve(); }, writeValueWithResponse: function () { return Promise.resolve(); } };
    var PS = { uuid: '000018f0-0000-1000-8000-00805f9b34fb', getCharacteristics: function () { return Promise.resolve([PC]); } }; PC.service = PS;
    var PD = { name: 'JD-268BT', addEventListener: function () {}, gatt: { connected: false, connect: function () { PD.gatt.connected = true; return Promise.resolve(PD.gatt); }, disconnect: function () { PD.gatt.connected = false; }, getPrimaryServices: function () { return Promise.resolve([PS]); } } };
    Object.defineProperty(navigator, 'serial', { value: undefined, configurable: true });
    Object.defineProperty(navigator, 'bluetooth', { value: { requestDevice: function () { return Promise.resolve(PD); } }, configurable: true });
  }

  var iso = function (ms) { return new Date(ms).toISOString(); };
  var H = 3600e3, D = 24 * H;
  var AS = (location.search.match(/[?&]as=(\w+)/) || [])[1] || '', ROLE = AS === 'staff' ? 'staff' : 'manager', TD = function () { return window.__hdDay != null ? +window.__hdDay : new Date().getDay(); };
  var uid = function (p) { return p + Math.random().toString(36).slice(2, 9).toUpperCase(); };

  /* ---------- fake data ---------- */
  function seed() {
    var t = Date.now();
    var inv = function (id, date, rows) { return { inv: id, date: date, po: 'PO' + id.slice(-3), lines: rows.map(function (r) { return { upc: r[0], artist: r[1], title: r[2], list: r[3], qty: r[4], got: r[5], carton: '1' }; }) }; };
    var day = function (n) { return new Date(t - n * D).toISOString().slice(0, 10); };
    var trove = [
      ['Miles Davis', 'Kind of Blue', 'Wall trove', 120, 'Jazz'], ['John Coltrane', 'A Love Supreme', 'Wall trove', 95, 'Jazz'], ['Stevie Wonder', 'Innervisions', 'Bar wall', 80, 'Soul/R&B'],
      ['Led Zeppelin', 'IV (original press)', 'Wall trove', 150, 'Rock'], ['Prince', 'Sign o the Times', 'Bar cubbies', 60, 'Soul/R&B'], ['Radiohead', 'OK Computer (first press)', 'Bar wall', 140, 'Indie/Pop'],
      ['Nirvana', 'Nevermind', 'Trove bin: Rock', 70, 'Rock'], ['David Bowie', 'Heroes', 'Trove bin: Rock', 55, 'Rock'], ['Aphex Twin', 'Selected Ambient Works', 'Trove bin: Electronic', 90, 'Electronic'],
      ['Black Flag', 'Damaged', 'Trove bin: Hard Rock/Punk/Metal', 65, 'Hard Rock/Punk'], ['Herbie Hancock', 'Head Hunters', 'Trove bin: Jazz', 45, 'Jazz'], ['Fleetwood Mac', 'Rumours', 'Trove bin: Freshest', 50, 'Rock'],
      ['Joni Mitchell', 'Blue', 'Backfill cubbie', 45, 'Country/Folk'], ['Bob Dylan', 'Blonde on Blonde', 'Backfill cubbie', 75, 'Country/Folk'], ['Talking Heads', 'Remain in Light', 'Backfill cubbie', 55, 'Rock'],
      ['Nina Simone', 'Pastel Blues', 'Trove bin: Jazz', 48, 'Jazz'], ['Daft Punk', 'Discovery', 'Trove bin: Electronic', 85, 'Electronic'], ['Wu-Tang Clan', 'Enter the Wu-Tang', 'Wall trove', 130, 'Hip Hop']
    ].map(function (r, i) { return { code: 'TT-' + ('000' + (i + 1)).slice(-4), artist: r[0], title: r[1], location: r[2], price: r[3], cover: '', genre: r[4], status: /Backfill/.test(r[2]) ? 'Backfill' : 'Active', listed: '' }; });
    var kegs = [
      { key: 'Practice Pale Ale|Training Brewing', beer: 'Practice Pale Ale', brewery: 'Training Brewing', city: 'Raleigh, NC', style: 'Pale Ale - American', abv: '5.4', ibu: '38', price: 6, status: 'tap', tap: 1, days: 3, lastTap: null, tappedAt: '' },
      { key: 'Sample Stout|Training Brewing', beer: 'Sample Stout', brewery: 'Training Brewing', city: 'Raleigh, NC', style: 'Stout - Milk', abv: '6.1', ibu: '25', price: 7, status: 'tap', tap: 2, days: 9, lastTap: null, tappedAt: '' },
      { key: 'Fake Lager|Example Beer Co.', beer: 'Fake Lager', brewery: 'Example Beer Co.', city: 'Durham, NC', style: 'Lager - Pilsner', abv: '4.8', ibu: '22', price: 5.5, status: 'tap', tap: 3, days: 14, lastTap: null, tappedAt: '' },
      { key: 'Test Hazy IPA|Example Beer Co.', beer: 'Test Hazy IPA', brewery: 'Example Beer Co.', city: 'Durham, NC', style: 'IPA - New England', abv: '6.8', ibu: '45', price: 7, status: 'tap', tap: 4, days: 2, lastTap: null, tappedAt: '' },
      { key: 'Demo Saison|Sample Brewing', beer: 'Demo Saison', brewery: 'Sample Brewing', city: 'Asheville, NC', style: 'Saison', abv: '5.9', ibu: '28', price: 6.5, status: 'deck', tap: null, days: 0, lastTap: 5, size: '1/6 bbl', supplier: 'Sample Brewing', eta: day(1), cost: 175, deposit: 30, note: '', arrivedAt: t - 2 * H, src: 'email', oid: 'trn-1' },
      { key: 'Pretend Porter|Sample Brewing', beer: 'Pretend Porter', brewery: 'Sample Brewing', city: 'Asheville, NC', style: 'Porter - Robust', abv: '6.0', ibu: '32', price: 6, status: 'ordered', tap: null, days: 0, lastTap: null, size: '1/6 bbl', supplier: 'Sample Brewing', eta: new Date(t + D).toISOString().slice(0, 10), cost: 165, deposit: 30, note: '', orderedAt: t - 2 * D, src: 'email', oid: 'trn-2' },
      { key: 'Empty Gose|Training Brewing', beer: 'Empty Gose', brewery: 'Training Brewing', city: 'Raleigh, NC', style: 'Gose', abv: '4.5', price: 6, status: 'empty', tap: null, days: 0, lastTap: 6, tappedAt: '' },
      { key: 'Gone Amber|Example Beer Co.', beer: 'Gone Amber', brewery: 'Example Beer Co.', city: 'Durham, NC', style: 'Amber Ale', abv: '5.2', price: 6, status: 'empty', tap: null, days: 0, lastTap: 7, tappedAt: '' },
      { key: 'Done Dunkel|Sample Brewing', beer: 'Done Dunkel', brewery: 'Sample Brewing', city: 'Asheville, NC', style: 'Lager - Dunkel', abv: '5.0', price: 6, status: 'returned', tap: null, days: 0, lastTap: 8, tappedAt: '' }
    ];
    var P = { 'Training Brewing': { rule: 'email', supplier: 'Training Brewing' }, 'Example Beer Co.': { rule: 'noemail', supplier: 'Example Beer Co.' }, 'Sample Brewing': { rule: 'wait', supplier: 'Sample Brewing' } };
    var drops = [
      { id: uid('D'), ts: iso(t - 20 * 60e3), who: 'Kim', name: 'Sam Lee', items: 'One box of mixed rock records', pay: 'Cash', left: 'Donate', status: 'New', leftDone: false, email: 'sam.lee@example.com', phone: '9195550101', count: '30', note: 'Mostly 70s rock', termsAt: iso(t - 20 * 60e3), offer: '', shop: 'Raleigh' },
      { id: uid('D'), ts: iso(t - 2 * H), who: 'Forrest', name: 'Tom Baker', items: 'Two crates, jazz and soul', pay: 'Store credit', left: 'Return', status: 'New', leftDone: false, email: 'tom.baker@example.com', phone: '9195550102', count: '80', note: '', termsAt: iso(t - 2 * H), offer: '', shop: 'Raleigh' },
      { id: uid('D'), ts: iso(t - 1 * D), who: 'Kim', name: 'Priya Natarajan', items: 'Classical and some opera', pay: 'Cash', left: 'Donate', status: 'Offer made', leftDone: false, email: 'priya@example.com', phone: '9195550103', count: '40', note: '', termsAt: iso(t - D), offer: '40', cashOffer: '40', creditOffer: '55', hasLeft: false, shop: 'Raleigh' },
      { id: uid('D'), ts: iso(t - 2 * D), who: 'Adam', name: 'Alexandra Montgomery-Peterson', items: 'Two crates of jazz and soul', pay: 'Cash', left: 'Return', status: 'Accepted', leftDone: false, email: 'alexandra@example.com', phone: '9195550104', count: '120', note: 'Some water damage', termsAt: iso(t - 2 * D), offer: '60', cashOffer: '60', creditOffer: '90', hasLeft: true, shop: 'Raleigh' },
      { id: uid('D'), ts: iso(t - 3 * D), who: 'Kim', name: 'Marcus Ortiz', items: 'Hip hop and R&B', pay: 'Cash', left: 'Return', status: 'Paid', leftDone: false, email: 'marcus@example.com', phone: '9195550105', count: '55', note: '', termsAt: iso(t - 3 * D), offer: '75', cashOffer: '75', hasLeft: true, shop: 'Raleigh' },
      { id: uid('D'), ts: iso(t - 6 * D), who: 'Forrest', name: 'Jen Wu', items: 'Indie and folk', pay: 'Store credit', left: 'Donate', status: 'Done', leftDone: true, email: 'jen@example.com', phone: '9195550106', count: '25', note: '', termsAt: iso(t - 6 * D), offer: '50', hist: ['Paid', 'Donated'], shop: 'Raleigh' }
    ];
    var rq = function (n, o) { return Object.assign({ id: uid('R'), created: iso(t - n), source: 'Store', shop: 'Raleigh', name: '', phone: '', email: '', artist: '', album: '', format: 'Vinyl', notes: '', status: 'New', quote: null, by: 'Kim', asked: 1 }, o); };
    var reqs = [
      rq(30 * 60e3, { name: 'Rae Rivers', email: 'rae@example.com', artist: 'Talking Heads', album: 'Remain in Light', format: 'Vinyl' }),
      rq(4 * H, { name: 'Dev Patel', phone: '9195550107', artist: 'Earth, Wind & Fire', album: 'That’s the Way of the World (Expanded Edition)', format: 'Vinyl', notes: 'Colored vinyl if possible' }),
      rq(1 * D, { name: 'Chris Moon', email: 'chris@example.com', artist: 'Fleetwood Mac', album: 'Tusk', status: 'Quoted', quote: 34, changed: iso(t - 20 * H) }),
      rq(3 * D, { name: 'Alex Kim', email: 'alex@example.com', artist: 'Neil Young', album: 'Harvest Moon', status: 'Ordered', quote: 32, changed: iso(t - 2 * D) }),
      rq(5 * D, { name: 'Sarah Bell', email: 'sarah@example.com', artist: 'Prince', album: 'Purple Rain', status: 'Waiting for pickup', quote: 28, changed: iso(t - 1 * D), holdUntil: iso(t + 9 * D) }),
      rq(9 * D, { name: 'Omar Diaz', email: 'omar@example.com', artist: 'Radiohead', album: 'Kid A', status: 'Closed', quote: 31, changed: iso(t - 4 * D) })
    ];
    var log = [];
    if (!WANT_OPENING) log.push({ ts: iso(t - 3 * H), who: 'Kim', task: 'opening', summary: 'Opened (training)', data: {} });
    log.push({ ts: iso(t - 2 * H), who: 'Kim', task: 'keg', summary: 'Arrived, on deck: Demo Saison', data: {} });
    return {
      v: 3, who: AS === 'staff' ? 'Sam Staff' : AS === 'bell' ? 'Bell' : 'Adam', as: AS, beer: { sent: {}, done: null }, log: log, trove: trove, kegs: kegs, drops: drops, reqs: reqs,
      expected: [
        inv('INV-60418', day(1), [['602547000011', 'Neil Young', 'Harvest Moon', 24.98, 2, 0], ['602547000012', 'Joni Mitchell', 'Blue', 29.98, 1, 0], ['602547000013', 'Prince', '1999', 34.98, 3, 0], ['602547000014', 'Talking Heads', 'Remain in Light', 27.98, 1, 1], ['602547000015', 'Bjork', 'Debut', 25.98, 2, 0]]),
        inv('INV-60377', day(8), [['602547000021', 'Radiohead', 'OK Computer', 32.98, 2, 2], ['602547000022', 'Fleetwood Mac', 'Rumours', 28.98, 2, 2], ['602547000023', 'Nina Simone', 'Pastel Blues', 24.98, 1, 0]])
      ],
      supply: { state: {}, last: {} }, pick: { last: {}, who: P },
      customers: [['c1', 'Rae Rivers', '(919) 555-0110', 'rae@example.com'], ['c2', 'Dev Patel', '(919) 555-0107', 'dev@example.com'], ['c3', 'Chris Moon', '(919) 555-0111', 'chris@example.com'], ['c4', 'Alex Kim', '(919) 555-0112', 'alex@example.com']]
    };
  }
  var DB;
  function load() { try { DB = JSON.parse(realLS.getItem(NS + 'trn.db') || 'null'); } catch (e) { DB = null; } if (!DB || DB.v !== 3 || (DB.as || '') !== AS) { DB = seed(); save(); } }
  function save() { realLS.setItem(NS + 'trn.db', JSON.stringify(DB)); }
  load();

  /* ---------- the fake server ---------- */
  var REQ_MOVES = { quote: [['New', 'Quoted'], 'Quoted'], accepted: [['Quoted'], 'Ordered'], declined: [['Quoted'], 'Closed'], cantget: [['New', 'Quoted', 'Ordered'], 'Closed'], arrived: [['Ordered'], 'Waiting for pickup'], setaside: [['New', 'Quoted', 'Ordered'], 'Waiting for pickup'], pickedup: [['Waiting for pickup'], 'Closed'], released: [['Waiting for pickup'], 'Closed'] };
  var COV = 0;
  function wait(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  async function serve(req) {
    var a = req.action, d = DB, W = d.who || 'Adam';
    if (a === 'login') return String(req.pin) === '0000' ? { ok: true, first: true, role: ROLE, names: ['Sam Staff', 'Nora New'] } : { ok: true, name: W, role: ROLE };
    if (a === 'setpin') { if (!/^\d{4}$/.test(String(req.newpin || ''))) return { ok: false, error: 'Pick a 4-digit PIN' }; if (String(req.newpin) === '0000') return { ok: false, error: 'Pick a PIN that is not the starting PIN' }; d.who = req.name; save(); return { ok: true, name: d.who, role: ROLE }; }
    if (ROLE !== 'manager' && ['registerlog', 'creditlist', 'credithist'].indexOf(a) >= 0) return { ok: false, error: 'Managers only' };
    if (a === 'registerlog') return { ok: true, counts: [[3, 'Open', 200, '', 'Kim'], [3, 'Close', 512.5, 312.5, 'Forrest'], [2, 'Open', 200, '', 'Kim'], [2, 'Close', 430, 230, 'Kim'], [1, 'Open', 195, '', 'Forrest'], [1, 'Close', 388, 193, 'Forrest']].map(function (r) { return { ts: iso(Date.now() - r[0] * D + (r[1] === 'Close' ? 6 * H : 0)), kind: r[1], amount: r[2], deposit: r[3], who: r[4], note: '' }; }) };
    if (a === 'creditlist') return { ok: true, list: [{ id: 'k1', name: 'Rae Rivers', phone: '(919) 555-0110', email: '', bal: 55, pts: 120, cards: ['g1'] }, { id: 'k2', name: 'Dev Patel', phone: '(919) 555-0107', email: '', bal: 12.5, pts: 0, cards: ['g2'] }] };
    if (a === 'credithist') return { ok: true, hist: [{ ts: iso(Date.now() - 9 * D), d: 'Store credit issued', a: 75 }, { ts: iso(Date.now() - 2 * D), d: 'Used at the register', a: -20 }] };
    if (a === 'shortage') return { ok: true, sent: (req.items || []).length };
    if (a === 'beerstate') return { ok: true, state: { can: ROLE === 'manager', day: 3, today: TD(), done: d.beer.done, sent: Object.keys(d.beer.sent).length, lists: 2, test: false } };
    if (/^beer(sups|board|ordermail|orderdone)$/.test(a)) {
      if (ROLE !== 'manager') return { ok: false, error: 'Only Bell and managers order beer' };
      var SP = [{ name: 'Sample Brewing', to: 'rep@example.com', rep: 'Robin', minimum: 0, sent: d.beer.sent['Sample Brewing'] || null }, { name: 'Example Beer Co.', to: 'orders@example.com', rep: 'Casey', minimum: 300, sent: d.beer.sent['Example Beer Co.'] || null }];
      if (a === 'beersups') return { ok: true, sups: SP };
      if (a === 'beerorderdone') { d.beer.done = req.undo ? null : { ts: iso(Date.now()), who: W, skip: !!req.skip }; save(); return { ok: true, done: d.beer.done }; }
      if (a === 'beerboard') return { ok: true, board: { day: 3, today: TD(), test: false, done: d.beer.done, note: '', have: { onTap: 4, onDeck: 1, ordered: 1, ipa: true, lager: true }, lists: SP.map(function (s, n) { return Object.assign({ supplier: s.name, date: iso(Date.now() - D).slice(0, 10), kegs: (n ? [['Test Hazy IPA', 'IPA - New England', 6.8, 185], ['Fake Lager', 'Lager - Pilsner', 4.8, 150]] : [['Demo Saison', 'Saison', 5.9, 175], ['Pretend Porter', 'Porter - Robust', 6, 165]]).map(function (k, i) { return { i: i, beer: k[0], brewery: s.name, style: k[1], abv: k[2], size: '1/6 bbl', price: k[3], pick: i === 0 }; }) }, s); }) } };
      var sp = SP.filter(function (s) { return s.name === req.supplier; })[0]; if (!sp) return { ok: false, error: 'That rep is not in the Suppliers tab.' };
      var dr = { supplier: sp.name, to: sp.to, cc: '', subject: 'Hunky Dory Raleigh keg order', body: 'Hi ' + sp.rep + ',\n\n' + (req.kegs || []).map(function (k) { return '- ' + k.qty + ' x ' + k.beer + ', ' + k.size; }).join('\n') + '\n\n(Training: this email is never sent.)', test: false };
      if (req.send) { d.beer.sent[sp.name] = { ts: iso(Date.now()), who: W }; (req.kegs || []).forEach(function (k) { d.kegs.push({ key: k.beer + '|' + k.brewery, beer: k.beer, brewery: k.brewery, price: null, status: 'ordered', tap: null, days: 0, lastTap: null, size: k.size, supplier: sp.name, eta: '', cost: k.price || 0, deposit: 0, note: '', orderedAt: Date.now(), src: 'email', oid: uid('trn-') }); }); save(); }
      return { ok: true, sent: !!req.send, draft: dr, added: [] };
    }
    if (a === 'reqlist') return { ok: true, requests: ROLE === 'manager' ? d.reqs : d.reqs.filter(function (r) { return ['Ordered', 'Waiting for pickup'].indexOf(r.status) >= 0; }) };
    if (a === 'requpdate') {
      var mv = REQ_MOVES[req.op]; if (!mv) return { ok: false, error: 'Unknown request action' };
      if (req.op === 'quote' && !(+req.price > 0)) return { ok: false, error: 'Enter the quoted price' };
      var n = 0;
      for (var i = 0; i < d.reqs.length; i++) { var r = d.reqs[i]; if ((req.ids || []).indexOf(r.id) < 0) continue;
        if (mv[0].indexOf(r.status) < 0) return { ok: false, error: r.artist + ' is ' + r.status + ', so that step is not allowed' };
        r.status = mv[1]; r.changed = iso(Date.now()); r.by = W;
        if (req.op === 'quote') { r.quote = +req.price; r.quoteNote = req.note || ''; }
        if (req.op === 'arrived' || req.op === 'setaside') r.holdUntil = iso(Date.now() + 10 * D); n++; }
      save(); return { ok: true, updated: n };
    }
    if (a === 'droplist') return { ok: true, drops: d.drops };
    if (a === 'dropupdate') {
      var x = d.drops.filter(function (y) { return y.id === req.id; })[0]; if (!x) return { ok: false, error: 'Drop-off not found' };
      var FROM = { offer: ['New', 'Offer made'], accepted: ['Offer made'], declined: ['Offer made'], paid: ['Accepted'], credit: ['Accepted'], leftdone: ['Paid', 'Declined'], done: ['Paid', 'Declined'] },
        NS_ = { offer: 'Offer made', accepted: 'Accepted', declined: 'Declined', paid: 'Paid', credit: 'Paid', done: 'Done' };
      if (!FROM[req.op]) return { ok: false, error: 'Unknown drop-off action' };
      if (FROM[req.op].indexOf(x.status) < 0) return { ok: false, error: 'This drop-off is ' + x.status + ', so that step is not allowed' };
      if (req.op === 'leftdone') x.leftDone = !x.leftDone;
      else {
        if (req.op === 'done' && x.status === 'Paid' && !x.leftDone) return { ok: false, error: 'Handle the leftover records first' };
        if (req.op === 'offer') {
          if (req.hasLeft !== undefined) x.hasLeft = !!req.hasLeft;
          var c = +req.cash || 0, rr = +req.credit || 0;
          if (req.cash !== undefined || req.credit !== undefined) {
            if (!c && !rr) return { ok: false, error: 'Enter a store credit offer, a cash offer, or both' };
            x.cashOffer = c ? String(c) : ''; x.creditOffer = rr ? String(rr) : '';
            if (c && rr) x.offer = ''; else { x.pay = c ? 'Cash' : 'Store credit'; x.offer = String(c || rr); }
          } else x.offer = String(+req.amount);
        }
        if (req.op === 'accepted') { var c2 = +x.cashOffer || 0, r2 = +x.creditOffer || 0;
          if (c2 && r2) { if (['Cash', 'Store credit'].indexOf(req.choice) < 0) return { ok: false, error: 'Pick cash or store credit' }; x.pay = req.choice; x.offer = String(req.choice === 'Cash' ? c2 : r2); } }
        x.status = NS_[req.op];
        if (['Paid', 'Declined'].indexOf(x.status) >= 0 && (x.hasLeft === false || (x.hasLeft === undefined && x.left === 'Donate'))) { if (x.status === 'Declined') x.hist = (x.hist || []).concat('Declined'); x.status = 'Done'; x.leftDone = true; }
      }
      if (req.op === 'leftdone' && x.leftDone && ['Paid', 'Declined'].indexOf(x.status) >= 0) { x.hist = (x.hist || []).concat(x.status, req.how === 'Donated' ? 'Donated' : 'Picked up'); x.status = 'Done'; }
      if (req.op === 'credit') x.check = { local: true };
      save(); return { ok: true, drop: x };
    }
    if (a === 'dropphoto') return { ok: true, photo: '' };
    if (a === 'troveedit' || a === 'trovemove' || a === 'trovedel') {
      var it = d.trove.filter(function (y) { return y.code === req.code; })[0]; if (!it) return { ok: true, edited: 0 };
      if (a === 'troveedit') { it.artist = req.artist; it.title = req.title; it.price = req.price; it.genre = req.genre; }
      if (a === 'trovemove') { // same order rules as moveTrove_ in Code.gs
        d.trove.splice(d.trove.indexOf(it), 1); it.location = req.location; var to = req.ref ? d.trove.findIndex(function (y) { return y.code === req.ref; }) : -1;
        if (to >= 0) { if (req.after) to++; } else { d.trove.forEach(function (y, n) { if (y.location === req.location) to = n + 1; }); if (to < 0) to = d.trove.length; }
        d.trove.splice(to, 0, it);
      }
      if (a === 'trovedel') d.trove = d.trove.filter(function (y) { return y !== it; });
      save(); return { ok: true, edited: 1, moved: 1, removed: 1, square: 'training' };
    }
    if (a === 'trove') return { ok: true, items: d.trove, covers: {} };
    if (a === 'customers') return { ok: true, rows: d.customers, customers: [] };
    if (a === 'today') {
      var day0 = new Date().toDateString(), E = d.log.filter(function (e) { return new Date(e.ts).toDateString() === day0; });
      var nt = d.log.filter(function (e) { return e.task === 'note' || e.task === 'noteclear'; }).pop();
      return { ok: true, entries: E, note: nt && nt.task === 'note' ? { ts: nt.ts, who: nt.who, text: nt.summary } : null };
    }
    if (a === 'kegload') return { ok: true, list: d.kegs, rev: String(d.krev || 0) };
    if (a === 'kegsave') { if (req.base && req.base !== String(d.krev || 0)) return { ok: false, error: 'The keg list changed on another screen' }; d.kegs = req.list || []; d.krev = (d.krev || 0) + 1; save(); return { ok: true, saved: d.kegs.length }; }
    if (a === 'kegsquare') return { ok: true, name: req.brewery + ' - ' + req.beer, tap: ('0' + req.tap).slice(-2), created: false, archived: [], id: req.sqid || '' };
    if (a === 'supplystate') return { ok: true, state: d.supply.state, last: d.supply.last, mail: !/[?&]oldserver\b/.test(location.search) };
    if (a === 'supplyout') { // same rules as supplyOut_ in Code.gs: one email per supply a day. Nothing is sent in practice.
      if (/[?&]oldserver\b/.test(location.search)) return { ok: false, error: 'Unknown action' };
      await wait(500); var so = d.supply.state[req.item];
      if (so && so.mailed && Date.now() - new Date(so.mailed) < D) return { ok: true, already: true, mailed: true, ts: so.mailed, who: so.who };
      var sn = iso(Date.now()); d.supply.state[req.item] = { need: [], ts: sn, who: W, out: true, mailed: sn }; d.supply.last[req.item] = { ts: sn, who: W };
      d.log.push({ ts: sn, who: W, task: 'supplies', summary: 'Out of ' + req.item + '. Emailed Bell (training: not sent).', data: {} }); save();
      return { ok: true, mailed: true, ts: sn, who: W };
    }
    if (a === 'pickupstate') return { ok: true, last: d.pick.last, who: d.pick.who };
    if (a === 'pickupmail') {
      if (req.send) { d.pick.last[String(req.supplier).toLowerCase()] = { ts: iso(Date.now()), supplier: req.supplier }; save(); return { ok: true, sent: false, local: true, draft: { supplier: req.supplier, to: '(training: not sent)', cc: '', subject: '', body: '' } }; }
      return { ok: true, draft: { supplier: req.supplier, to: 'rep@example.com', cc: 'adam@example.com', subject: 'Empty kegs ready for pickup', body: 'Hi,\n\nWe have empty kegs ready for pickup.\n\n(Training: this email is never sent.)' } };
    }
    if (a === 'labelsearch') { var LQ = String(req.q || '').toLowerCase().split(/\s+/); return { ok: true, items: [['Neil Young: Harvest Moon', 32, '602547000011', 'in', 2], ['Prince: 1999', 36, '602547000013', 'out'], ['Logo tote', 20, '', 'in', 7], ['House chips', 3, '', 'untracked']].filter(function (x) { return LQ.every(function (w) { return (x[0] + ' ' + x[2]).toLowerCase().indexOf(w) >= 0; }); }).map(function (x, i) { return { id: 's' + i, name: x[0], variation: '', price: x[1], upc: x[2], sku: '', stock: x[3], qty: x[4] }; }) }; }
    if (a === 'discogsearch') { if (req.ping) return { ok: true }; await wait(300); var GQ = String(req.q || '').toLowerCase().split(/\s+/).filter(Boolean); return { ok: true, results: [['Fleetwood Mac - Rumours', '1977', 'Warner Bros.', 'Rock', 'Pop Rock'], ['Fleetwood Mac - Tusk', '1979', 'Warner Bros.', 'Rock', 'Pop Rock'], ['Fleetwood Mac - Mirage', '1982', 'Warner Bros.', 'Rock', 'Pop Rock'], ['Miles Davis - Kind Of Blue', '1959', 'Columbia', 'Jazz', 'Modal'], ['Talking Heads - Remain In Light', '1980', 'Sire', 'Rock', 'New Wave'], ['Nina Simone - Pastel Blues', '1965', 'Philips', 'Jazz', 'Soul-Jazz']].filter(function (x) { return GQ.every(function (w) { return x[0].toLowerCase().indexOf(w) >= 0; }); }).map(function (x, i) { return { id: i + 1, title: x[0], year: x[1], label: [x[2]], genre: [x[3]], style: [x[4]], thumb: '', type: 'master' }; }) }; }
    if (a === 'sqprice') return { ok: true, found: false };
    if (a === 'expectedall') return { ok: true, invoices: d.expected };
    if (a === 'coverread') { COV++; await wait(1200); var S2 = [['Talking Heads', 'Remain in Light', 'Rock', 'high'], ['Joni Mitchell', 'Blue', 'Country/Folk', 'high'], ['Stevie Wonder', 'Innervisions', 'Soul/R&B', 'low'], ['', '', '', 'low'], ['Miles Davis', 'Kind of Blue', 'Jazz', 'high']][(COV - 1) % 5]; return { ok: true, result: { artist: S2[0], album: S2[1], genre: S2[2], confidence: S2[3] } }; }
    if (a === 'scaninvoice') { await wait(1200); return { ok: true, result: { supplier: 'Sample Brewing', invoice: 'SB-48213', kegs: [{ brewery: 'Training Brewing', beer: 'Practice Pale Ale', size: '1/6 bbl', cost: 175 }, { brewery: 'Example Beer Co.', beer: 'Test Hazy IPA', size: '1/4 bbl', cost: 150 }] } }; }
    if (a === 'barcodelookup') { await wait(500); var k = String(req.code || ''), L = { 0: null, 1: ['Talking Heads', 'Remain in Light', 'Rock', '1980', 'Sire'], 2: ['Joni Mitchell', 'Blue', 'Country/Folk', '1971', 'Reprise'], 3: ['Prince', 'Purple Rain', 'Soul/R&B', '1984', 'Warner Bros.'] }[Number(k.slice(-1)) % 4]; return { ok: true, result: L ? { artist: L[0], album: L[1], genre: L[2], year: L[3], label: L[4], source: 'TRAINING' } : {} }; }
    if (a === 'log') {
      var tk = req.task, dd = req.data || {};
      if (!tk) return { ok: false, error: 'Unknown task' };
      if (tk === 'expscan') { Object.keys(dd.got || {}).forEach(function (u) { var m = +dd.got[u]; d.expected.slice().reverse().forEach(function (iv) { iv.lines.forEach(function (l) { if (l.upc === u && m > 0 && l.got < l.qty) { var q = Math.min(m, l.qty - l.got); l.got += q; m -= q; } }); }); }); save(); return { ok: true }; }
      if (tk === 'request') {
        if (!dd.name) return { ok: false, error: 'Name is required' }; if (!(dd.phone || dd.email)) return { ok: false, error: 'Phone or email is required' };
        (dd.items || []).forEach(function (it2) { d.reqs.push({ id: uid('R'), created: iso(Date.now()), source: 'Store', shop: 'Raleigh', name: dd.name, phone: dd.phone, email: dd.email, artist: it2.artist, album: it2.album, format: it2.format, notes: it2.notes, status: 'New', quote: null, by: W, asked: 1 }); });
        save(); return { ok: true, code: '', square: null };
      }
      if (tk === 'dropoff') {
        if (!dd.name || !dd.items || ['Cash', 'Store credit'].indexOf(dd.payment) < 0 || ['Donate', 'Return'].indexOf(dd.unwanted) < 0) return { ok: false, error: 'Missing drop-off details' };
        if (String(dd.phone || '').replace(/\D/g, '').length < 10) return { ok: false, error: 'A phone number is required' };
        if (!dd.terms) return { ok: false, error: 'The customer must agree to the terms' };
        d.drops.push({ id: uid('D'), ts: iso(Date.now()), who: W, name: dd.name, items: dd.items, pay: dd.payment, left: dd.unwanted, status: 'New', leftDone: false, email: dd.email, phone: dd.phone, count: dd.count || '', note: dd.note || '', termsAt: iso(Date.now()), offer: '', shop: 'Raleigh' });
        save(); return { ok: true, code: '', square: null };
      }
      d.log.push({ ts: iso(Date.now()), who: W, task: tk, summary: req.summary || '', data: dd });
      if (tk === 'supplies' && dd.item) {
        if (dd.cancelled) delete d.supply.state[dd.item];
        else if (dd.request) { d.supply.state[dd.item] = { need: [], ts: iso(Date.now()), who: W }; d.supply.last[dd.item] = { ts: iso(Date.now()), who: W }; }
      }
      if (tk === 'record') {
        if (!dd.artist || !dd.album || !(+dd.price > 0)) { d.log.pop(); return { ok: false, error: 'Missing record details' }; }
        if (dd.type === 'Trove') { var code; do { code = 'TT-' + Array.from({ length: 4 }, function () { return 'BCDFGHJKMNPQRSTVWXYZ23456789'[Math.floor(Math.random() * 28)]; }).join(''); } while (/^TT-\d/.test(code) || d.trove.some(function (i) { return i.code === code; }));
          d.trove.push({ code: code, artist: dd.artist, title: dd.album, location: dd.location, price: dd.price, cover: '', genre: dd.genre, status: dd.status, listed: dd.listed }); save(); return { ok: true, code: code, square: null }; }
        save(); return { ok: true, code: '', square: { ok: true, local: true } };
      }
      save(); return { ok: true, code: '', square: null };
    }
    return { ok: false, error: '"' + a + '" isn’t part of training mode yet.' };
  }

  var json = function (o) { return new Response(JSON.stringify(o), { status: 200, headers: { 'Content-Type': 'application/json' } }); };
  window.fetch = function (u, o) {
    var url = String(u && u.url || u);
    if (/script\.google\.com\/macros/.test(url)) {
      var req = {}; try { req = JSON.parse(o && o.body || '{}'); } catch (e) {}
      return Promise.resolve().then(function () { return serve(req); }).then(json, function (e) { return json({ ok: false, error: String(e && e.message || e) }); });
    }
    if (/itunes\.apple\.com|api\.discogs\.com/.test(url)) return Promise.resolve(json({ results: [] }));
    return realFetch(u, o);
  };

  /* ---------- the banner + Reset ---------- */
  document.addEventListener('DOMContentLoaded', function () {
    var b = document.createElement('div');
    b.id = 'trnbar';
    b.setAttribute('role', 'status');
    b.style.cssText = 'position:sticky;top:0;z-index:100000;background:#FF6A1F;color:#141414;font:700 15px/1.3 "Public Sans",system-ui,sans-serif;padding:8px 12px;display:flex;gap:10px;align-items:center;flex-wrap:wrap;justify-content:center;text-align:center';
    b.innerHTML = '<span><b>TRAINING MODE</b> · fake data, nothing is saved or sent. Any PIN works.</span>';
    var r = document.createElement('button');
    r.textContent = 'Reset training data';
    r.style.cssText = 'font:inherit;font-weight:700;min-height:36px;padding:0 12px;border-radius:8px;border:2px solid #141414;background:#fff;color:#141414;cursor:pointer';
    r.onclick = function () { if (confirm('Throw away everything you did in training and start again?')) { fake.clear(); location.reload(); } };
    b.appendChild(r);
    document.body.insertBefore(b, document.body.firstChild);
    document.title = 'TRAINING · ' + document.title;
  });
})();
