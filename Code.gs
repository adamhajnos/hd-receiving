/**
 * HD Backstage: back end.
 * Bind this script to the store's Google Sheet (Extensions > Apps Script).
 * Deploy as Web app: Execute as "Me", access "Anyone". See ../README.md.
 *
 * Security model: every request needs a staff PIN listed in the "Staff" tab.
 * The server looks up the name from the PIN and stamps it on every entry.
 * The tablet can only append rows and read a PII-free "today" feed.
 * Customer names and phone numbers are never written to the sheet logs; the only exception is the
 * 'customers' action (Adam, 12/15/2026): Square's customer list, view only, for any signed-in PIN.
 */

// The sheet this script works on. Leave blank when the script is bound to the sheet (Extensions > Apps Script).
// If the script is a standalone project, paste the sheet's ID here (the long part of its URL).
var SHEET_ID = '';
function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }

var TABS = {
  Staff:    ['Name', 'PIN', 'Role', 'Email'],
  Trove:    ['Artist', 'Title', 'Location', 'Price', 'Cover URL', 'Code', 'Genre', 'Status', 'Listed'],
  Log:      ['Timestamp', 'Date', 'Who', 'Task', 'Summary', 'Data (JSON)'],
  Opening:  ['Timestamp', 'Who', 'Amounts', 'Steps done', 'Could not do (step: reason)', 'Register note'],
  Closing:  ['Timestamp', 'Who', 'Amounts', 'Steps done', 'Could not do (step: reason)', 'Register note'],
  Issues:   ['Timestamp', 'Who', 'Type', 'Details', 'Photo', 'Status'],
  Cash:     ['Timestamp', 'Who', 'Drawer count', 'Deposit', 'Note', 'Type', 'Source'],
  Records: ['Timestamp', 'Who', 'Type', 'Artist', 'Album', 'Genre', 'Format', 'Barcode', 'MSRP', 'Price', 'Status', 'Location', 'Listed on', 'Label queued', 'Notes'],
  Expected: ['Invoice', 'Invoice date', 'PO', 'Product #', 'UPC', 'Artist', 'Title', 'MSRP', 'Qty', 'Received', 'Alerted', 'Unit cost', 'Carton'],
  Backordered: ['Invoice', 'Invoice date', 'PO', 'Product #', 'UPC', 'Artist', 'Title', 'MSRP', 'Qty', 'Alerted'],
  UpcMap: ['Scanned', 'Expected UPC', 'Who', 'When'],
  Receiving: ['Timestamp', 'Who', 'Order', 'Expected', 'Scanned', 'Short', 'Over', 'Not on order', 'Packing list'],
  DropOffs: ['Timestamp', 'Who', 'Customer', 'Phone', 'Email', 'What they dropped off', 'Approx. records', 'ID', 'Status', 'Pay', 'Unwanted', 'Offer', 'Offer sent', 'Status changed', 'Last action by', 'Leftovers done', 'History', 'Card', 'Card issued', 'Photo', 'Shop', 'Notes', 'Cash offer', 'Store credit offer', 'Leftovers', 'Terms accepted'],
  Requests: ['ID', 'Created', 'Source', 'Shop', 'Name', 'Phone', 'Email', 'Artist', 'Album', 'Format', 'Notes', 'Status', 'Status changed', 'Quote', 'Quote note', 'Last action by', 'Hold until', 'Closed reason', 'Reminded'],
  Covers: ['Key', 'URL', 'Updated'],
  Kegs: ['Key', 'Beer', 'Brewery', 'City', 'Style', 'ABV', 'IBU', 'Price', 'Status', 'Tap', 'Tapped at', 'Days', 'Supplier', 'JSON'],
  SquareSync: ['Timestamp', 'UPC', 'Artist', 'Title', 'Qty', 'Status', 'Note', 'Key', 'MSRP', 'Product #', 'Unit cost', 'Set price']
};

/** Run once from the editor to create the tabs. */
function setup() {
  var ss = ss_();
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  // Keep PINs as text so a leading zero (0420) is not dropped.
  ss.getSheetByName('Staff').getRange('B:B').setNumberFormat('@');
  Logger.log('Now add one row per person to the Staff tab: Name, and leave PIN empty: they pick their own the first time.');
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (req.action === 'webrequest') return json_(webRequest_(req)); // public website form: no PIN, strict checks inside
    if (req.action === 'login' || req.action === 'setpin') { var fl = firstLogin_(req); if (fl) return json_(fl); }
    var who = authenticate_(req.pin);
    if (req.action === 'login') out = { ok: true, name: who, role: AUTH_ROLE_ };
    else if (req.action === 'reqlist') out = { ok: true, requests: reqList_(req) };
    else if (req.action === 'requpdate') out = { ok: true, updated: reqUpdate_(req, who) };
    else if (req.action === 'trove') { try { troveSoldSync_(false); } catch (e) { /* list still loads; sold check retries next time */ } out = { ok: true, items: troveItems_(), covers: coversMap_() }; }
    else if (req.action === 'kegsave') out = { ok: true, saved: kegSave_(req.list, who, false, req.base) };
    else if (req.action === 'kegsquare') { try { out = kegSquare_(req); } catch (e) { out = { ok: false, note: String(e.message || e).slice(0, 200) }; }
      if (out && out.ok) { try { out.discounts = syncBeerDiscounts_(); } catch (e2) { out.discounts = { ok: false, note: String(e2.message || e2).slice(0, 200) }; } } }
    else if (req.action === 'kegload') { var kl = kegLoad_(); out = { ok: true, list: kl, rev: kegRev_(kl) }; }
    else if (req.action === 'droplist') out = { ok: true, drops: dropList_() };
    else if (req.action === 'staffmailinfo') { if (AUTH_ROLE_ !== 'manager') throw new Error('Managers only'); out = { ok: true, info: staffMailInfo_() }; }
    else if (req.action === 'staffmail') { if (AUTH_ROLE_ !== 'manager') throw new Error('Managers only'); out = { ok: true, sent: staffMail_(req, who) }; }
    else if (req.action === 'creditlist') { if (AUTH_ROLE_ !== 'manager') throw new Error('Managers only'); out = { ok: true, list: creditList_() }; }
    else if (req.action === 'credithist') { if (AUTH_ROLE_ !== 'manager') throw new Error('Managers only'); out = { ok: true, hist: creditHist_(req.ids) }; }
    else if (req.action === 'dropphoto') out = { ok: true, photo: dropPhoto_(req) };
    else if (req.action === 'dropupdate') out = { ok: true, drop: dropUpdate_(req, who) };
    else if (req.action === 'coverset') out = { ok: true, saved: coverSet_(req.entries) };
    else if (req.action === 'registerlog') { if (AUTH_ROLE_ !== 'manager') throw new Error('Managers only'); out = { ok: true, counts: registerLog_() }; }
    else if (req.action === 'supplystate') out = { ok: true, state: supplyState_(), last: supplyLast_(), mail: !!supplyTo_() };
    else if (req.action === 'supplyout') out = supplyOut_(req, who);
    else if (req.action === 'pickupstate') { var pw = {}; (req.sups || []).slice(0, 40).forEach(function (n) { var w = pickupWho_(clean_(n)); pw[n] = { rule: w.rule, supplier: w.supplier }; }); out = { ok: true, last: pickupLast_(), who: pw }; }
    else if (req.action === 'pickupmail') out = pickupMail_(req, who);
    else if (req.action === 'beerstate') { var bs = null; try { boRequire_(who); bs = beerOrderState_(); } catch (e) { bs = { can: false }; } out = { ok: true, state: bs }; }
    else if (req.action === 'beerboard') { boRequire_(who); out = { ok: true, board: beerBoard_(req) }; }
    else if (req.action === 'beersups') { boRequire_(who); out = { ok: true, sups: beerSups_() }; }
    else if (req.action === 'beerordermail') { boRequire_(who); out = beerOrderMail_(req, who); }
    else if (req.action === 'beerweekly') { boRequire_(who); out = { ok: true, weekly: beerWeekly_() }; }
    else if (req.action === 'beerorderdone') { boRequire_(who); out = { ok: true, done: beerOrderDone_(req, who) }; }
    else if (req.action === 'customers') out = { ok: true, rows: squareCustomers_() };
    else if (req.action === 'today') out = { ok: true, entries: todayEntries_(), note: latestNote_() };
    else if (req.action === 'log') { var res = logEntry_(req, who) || {}; out = { ok: true, code: res.code || '', square: res.square || null }; }
    else if (req.action === 'expected') out = { ok: true, lines: expectedLines_(), map: upcMap_() };
    else if (req.action === 'expectedall') out = { ok: true, invoices: expectedAll_() };
    else if (req.action === 'backordered') out = { ok: true, lines: backorderedList_() };
    else if (req.action === 'shortage') out = shortageSend_(req, who);
    else if (req.action === 'sqprice') out = sqPrice_(req);
    else if (req.action === 'labelsearch') out = labelSearch_(req);
    else if (req.action === 'learnupc') out = { ok: true, saved: learnUpc_(req, who) };
    else if (req.action === 'scaninvoice') out = { ok: true, result: scanInvoice_(req) };
    else if (req.action === 'coverread') out = { ok: true, result: scanCover_(req) };
    else if (req.action === 'coverfind') out = coverFind_(req);
    else if (req.action === 'barcodelookup') out = { ok: true, result: lookupBarcode_(req) };
    else if (req.action === 'discogsearch') out = discogSearch_(req);
    else if (req.action === 'beerinfo') out = { ok: true, info: beerInfo_(req) };
    else if (req.action === 'trovedel') out = { ok: true, removed: deleteTrove_(req, who) };
    else if (req.action === 'troveedit') out = editTrove_(req, who);
    else if (req.action === 'trovemove') out = { ok: true, moved: moveTrove_(req, who) };
    else if (req.action === 'troveresetapply') { requireManager_(); out = troveResetApply_(req, who); }
    else throw new Error('Unknown action');
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return json_(out);
}
/** Public, PII-free feed for the tap-list monitor and the website: GET <web app url>?feed=taps */
function doGet(e) {
  var feed = e && e.parameter && e.parameter.feed;
  if (e && e.parameter && e.parameter.drop) return dropReply_(e.parameter); // Accept / Decline link in the offer email
  if (e && e.parameter && (e.parameter.bw === 'approve' || e.parameter.bw === 'skip')) return bwGetPage_(e.parameter); // Bell's weekly beer email
  if (feed === 'taps') return json_({ ok: true, shop: myShop_(), asOf: Date.now(), taps: kegPublic_() });
  return json_({ ok: true });
}

// ---------- Beer inventory (kegs): the iPads save the whole list here so every screen shows the same taps ----------
function kegSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Kegs');
  if (!sh) { sh = ss.insertSheet('Kegs'); sh.getRange(1, 1, 1, TABS.Kegs.length).setValues([TABS.Kegs]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function kegLoad_() {
  var sh = kegSheet_(), n = sh.getLastRow() - 1, out = [];
  if (n < 1) return out;
  sh.getRange(2, TABS.Kegs.length, n, 1).getValues().forEach(function (r) { try { out.push(JSON.parse(r[0])); } catch (e) { /* skip a damaged row */ } });
  return out;
}
/* ---------- Keg on tap -> Square ----------
 * A keg goes on a tap: the item that was on that tap (abbreviation = tap number, in Draft) is archived, and the beer gets its Square item.
 * The same beer keeps ONE Square item all year: if an item with this name already exists (even archived) it is reused, so per-beer sales stay together.
 * New items: "Brewery - Beer", abbreviation = tap number, Draft category, taxes and low-stock alert copied from the item being replaced.
 * Safe to re-run. Staff then drag the new item onto Favorites (Square's API cannot place POS tiles).
 */
var SQK = { cat: 'R75SXLU53C6FCS2WHWHD7LF3', taxes: ['UIFR5UKZEUSS566Z644HZN6D', 'FO6G3IYQWTUVI4U6X2PEGV67'], alert: 8, color: 'FFBF00' };

function sqKegName_(brewery, beer) { return (String(brewery || '').trim() + ' - ' + String(beer || '').trim()).replace(/\s+/g, ' '); }

/** 12oz pours in a fresh keg (about 5% off the paper figure for foam and line loss). 1/6 bbl = 50, 1/4 = 80, 1/2 = 150. */
var KEG_POURS = { '1/6': 50, '1/4': 80, '1/2': 150 };
// Every keg is a 1/6 unless noted (Adam, Dec 12 2026), so a keg with no size counts as a 1/6. A size we don't know returns 0: the caller then turns stock tracking off.
function kegPours_(size) { var z = kSizeKey_(size); if (/^(20|19\.5|19)l$/.test(z)) z = '1/6'; else if (/^(30|29)l$/.test(z)) z = '1/4'; else if (/^(50|58|58\.7)l$/.test(z) || /^half/.test(z)) z = '1/2'; return z ? (KEG_POURS[z] || 0) : KEG_POURS['1/6']; }

function kegSquare_(req) {
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return { ok: false, note: 'Square is not connected yet.' };
  var tapN = Math.floor(Number(req.tap) || 0), beer = String(req.beer || '').trim(), brewery = String(req.brewery || '').trim();
  var cents = Math.round((Number(req.price) || 0) * 100);
  if (tapN < 1 || !beer) return { ok: false, note: 'Missing tap or beer.' };
  if (!(cents > 0)) return { ok: false, note: 'No price, so no Square item.' };
  var tap = ('0' + tapN).slice(-2), name = sqKegName_(brewery, beer), low = name.toLowerCase();
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var items = [], cursor = '';
    do {
      var res = sq_('post', '/v2/catalog/search-catalog-items', { category_ids: [SQK.cat], archived_state: 'ARCHIVED_STATE_ALL', limit: 100, cursor: cursor || undefined });
      (res.items || []).forEach(function (o) { items.push(o); }); cursor = res.cursor || '';
    } while (cursor);
    var mine = null, old = [];
    // 1) The Square item ID saved on the keg wins. 2) Otherwise match by exact name "Brewery - Beer".
    var sqid = String(req.sqid || '').trim();
    if (sqid) {
      items.forEach(function (o) { if (o.id === sqid) mine = o; });
      if (!mine) { try { var got = sq_('get', '/v2/catalog/object/' + sqid).object; if (got && got.type === 'ITEM' && !got.is_deleted) mine = got; } catch (e) { /* ID no longer valid: fall back to name */ } }
    }
    if (!mine) items.forEach(function (o) {
      var d = o.item_data || {};
      if (String(d.name || '').toLowerCase() === low) { if (!mine || (mine.item_data.is_archived && !d.is_archived)) mine = o; }
    });
    items.forEach(function (o) {
      var d = o.item_data || {}; if (d.is_archived || !/^\d\d$/.test(String(d.abbreviation || ''))) return;
      if (String(d.abbreviation) === tap && (!mine || o.id !== mine.id)) old.push(o);
    });
    var note = [], created = false, template = old[0] || null, itemId = null, varId = null, fresh = false;
    if (mine) {
      var d = mine.item_data, v = d.variations[0], changed = false;
      itemId = mine.id; varId = v.id;
      if (d.is_archived) { d.is_archived = false; changed = true; fresh = true; note.push('Restored'); }
      if (d.name !== name) { d.name = name; changed = true; note.push('Renamed to match Backstage'); }
      if (d.abbreviation !== tap) { d.abbreviation = tap; changed = true; }
      if (v.item_variation_data.price_money.amount !== cents) { v.item_variation_data.price_money = { amount: cents, currency: 'USD' }; changed = true; }
      // Starting stock: a new keg (not a price edit) fills the item with this keg's pours when it is restored, empty, or negative.
      var pours = req.pu ? 0 : kegPours_(req.size), cur = sqCount_(varId), ov = (v.item_variation_data.location_overrides || []).filter(function (x) { return x.location_id === SQ.loc; })[0];
      var setStock = pours > 0 && (fresh || cur <= 0);
      if (ov && ov.sold_out && (setStock || cur > 0)) { ov.sold_out = false; changed = true; note.push('Sold-out flag cleared'); }
      if (changed) sq_('post', '/v2/catalog/object', { idempotency_key: 'hd-kegre-' + mine.id + '-' + tap + '-' + cents + '-' + (req.at || ''), object: mine });
      if (setStock) { sqSetCount_(varId, pours, req.at); note.push('Stock set to ' + pours); }
      else if (!req.pu && pours === 0 && cur <= 0) { sqNoTrack_(itemId); note.push('Keg size unknown: stock count turned off so it can be sold'); }
      note.push('Reused existing item');
    } else {
      var td = template ? template.item_data : null, tv = td && td.variations && td.variations[0] ? td.variations[0].item_variation_data : null;
      var thr = tv && tv.location_overrides && tv.location_overrides[0] && tv.location_overrides[0].inventory_alert_threshold || SQK.alert;
      var made = sq_('post', '/v2/catalog/object', { idempotency_key: 'hd-kegnew-' + tap + '-' + Utilities.base64EncodeWebSafe(name).slice(0, 40) + '-' + (req.at || ''), object: { type: 'ITEM', id: '#i', present_at_all_locations: false, present_at_location_ids: [SQ.loc],
        item_data: { name: name, abbreviation: tap, label_color: (td && td.label_color) || SQK.color, is_taxable: true, tax_ids: (td && td.tax_ids && td.tax_ids.length) ? td.tax_ids : SQK.taxes,
          categories: [{ id: SQK.cat }], variations: [{ type: 'ITEM_VARIATION', id: '#v', present_at_all_locations: false, present_at_location_ids: [SQ.loc],
            item_variation_data: { item_id: '#i', name: 'Regular', pricing_type: 'FIXED_PRICING', price_money: { amount: cents, currency: 'USD' }, track_inventory: true,
              location_overrides: [{ location_id: SQ.loc, track_inventory: true, inventory_alert_type: 'LOW_QUANTITY', inventory_alert_threshold: thr }] } }] } } });
      var co = made.catalog_object || {}; itemId = co.id || null;
      varId = co.item_data && co.item_data.variations && co.item_data.variations[0] ? co.item_data.variations[0].id : null;
      created = true; note.push('Created new item');
      var p2 = kegPours_(req.size);
      if (varId && p2 > 0) { sqSetCount_(varId, p2, req.at); note.push('Stock set to ' + p2); }
      else if (itemId) { sqNoTrack_(itemId); note.push('Keg size unknown: stock count turned off so it can be sold'); }
    }
    var arch = [];
    old.forEach(function (o) {
      var full = sq_('get', '/v2/catalog/object/' + o.id).object; full.item_data.is_archived = true;
      full.item_data.abbreviation = ''; // an archived beer must not keep a tap number
      sq_('post', '/v2/catalog/object', { idempotency_key: 'hd-kegarch-' + o.id + '-' + (full.version || ''), object: full });
      arch.push(o.item_data.name);
    });
    return { ok: true, id: itemId, name: name, tap: tap, created: created, archived: arch, note: note.join('. ') };
  } finally { lock.releaseLock(); }
}
/** No known keg size means no starting count: turn off stock tracking (and the sold-out flag) so Square doesn't show the beer as sold out. */
function sqNoTrack_(itemId) {
  var it = sq_('get', '/v2/catalog/object/' + itemId).object, d = it.item_data.variations[0].item_variation_data;
  d.track_inventory = false;
  d.location_overrides = (d.location_overrides || []).map(function (x) { if (x.location_id === SQ.loc) { x.track_inventory = false; delete x.sold_out; } return x; });
  sq_('post', '/v2/catalog/object', { idempotency_key: 'hd-kegnotrack-' + itemId + '-' + (it.version || ''), object: it });
}
/** Current IN_STOCK count for a variation at the shop (0 if none). */
function sqCount_(varId) {
  var r = sq_('post', '/v2/inventory/counts/batch-retrieve', { catalog_object_ids: [varId], location_ids: [SQ.loc], states: ['IN_STOCK'] }), q = 0;
  (r.counts || []).forEach(function (c) { q = Number(c.quantity) || 0; });
  return q;
}
function sqSetCount_(varId, qty, at) {
  sq_('post', '/v2/inventory/changes/batch-create', { idempotency_key: 'hd-kegstock-' + varId + '-' + qty + '-' + (at || Date.now()), ignore_unchanged_counts: false,
    changes: [{ type: 'PHYSICAL_COUNT', physical_count: { catalog_object_id: varId, state: 'IN_STOCK', location_id: SQ.loc, quantity: String(qty), occurred_at: new Date().toISOString() } }] });
}

/** Fingerprint of the keg list. A screen sends back the one it loaded (base); if the list has changed since, the save is refused and the screen redoes its change on the new list. */
function kegRev_(list) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(list), Utilities.Charset.UTF_8)); }
function kegSave_(list, who, raw, base) {
  if (!Array.isArray(list) || list.length > 400) throw new Error('Bad keg list');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    // An iPad saves its whole list. Kegs the script added from order emails (they have an oid) that this iPad has not
    // pulled yet are kept, so a save from an older copy never drops them. Screens never delete a keg with an oid; they change its status.
    var prev = kegLoad_(), seen = {};
    if (base && base !== kegRev_(prev)) throw new Error('The keg list changed on another screen');
    list.forEach(function (k) { if (k && k.oid) seen[k.oid] = 1; });
    var keep = prev.filter(function (k) { return k.oid && !seen[k.oid]; });
    return kegWrite_(list.concat(keep), prev, raw);
  } finally { lock.releaseLock(); }
}
/** Writes the list to the Kegs tab. Call only while holding the script lock. */
function kegWrite_(list, prev, raw) {
  var old = {}, first = prev.length === 0, now = Date.now();
  prev.forEach(function (k) { old[k.key] = k; });
  var rows = list.map(function (k) {
    var n = {}; Object.keys(k || {}).forEach(function (f) { var v = k[f]; n[f] = typeof v === 'string' ? clean_(v) : v; });
    var o = old[n.key];
    if (o) ['city', 'style', 'abv', 'ibu'].forEach(function (f) { if (!n[f] && o[f]) n[f] = o[f]; }); // keep details a screen didn't send
    // "NEW" clock: starts when a keg goes from not-on-tap to on-tap. Moving between taps doesn't restart it.
    if (raw) { /* save tappedAt exactly as given (used by resetNewBadges) */ }
    else if (n.status === 'tap') n.tappedAt = (o && o.status === 'tap') ? (o.tappedAt || '') : (first ? (n.tappedAt || '') : now);
    else if (o && o.tappedAt) n.tappedAt = o.tappedAt;
    return [n.key, n.beer, n.brewery, n.city || '', n.style || '', n.abv || '', n.ibu || '', n.price == null ? '' : n.price, n.status, n.tap || '', n.tappedAt ? new Date(n.tappedAt) : '', n.days || 0, n.supplier || '', JSON.stringify(n)];
  });
  var sh = kegSheet_(), last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, TABS.Kegs.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, TABS.Kegs.length).setValues(rows);
  return rows.length;
}
function kegPublic_() {
  return kegLoad_().filter(function (k) { return k.status === 'tap' && k.tap; }).sort(function (a, b) { return a.tap - b.tap; }).map(function (k) {
    return { tap: k.tap, beer: k.beer, brewery: k.brewery, city: k.city || '', style: k.style || '', abv: k.abv || '', ibu: k.ibu || '', price: k.price, tappedAt: k.tappedAt || null };
  });
}
/** Run once from the editor: fills in city / style / ABV / IBU for the beers on tap on 11/24/2026 (from the Untappd board), only where blank. */
function seedTapDetails() {
  var D = {
    'blackberry lemon creamsicle blender': ['Charlotte, NC', 'Sour - Smoothie / Pastry', '6.5', ''],
    'digging these lights': ['Wilmington, NC', 'Winter Ale', '6', ''],
    'beast life': ['Asheville, NC', 'Schwarzbier', '6.2', ''],
    'folk metal': ['Burlington, VT', 'Stout - Oatmeal', '5.5', ''],
    'fire in the mole': ['Wilmington, NC', 'Pilsner - Italian', '5', ''],
    'congress street': ['Canton, MA', 'IPA - New England / Hazy', '7.2', ''],
    'tropical lightning ipa': ['Wilmington, NC', 'IPA - American', '7.4', '75'],
    'house pilsner': ['Fuquay-Varina, NC', 'Pilsner - German', '4.6', ''],
    'tangie dream': ['Winston-Salem, NC', 'Wheat Beer - Witbier / Blanche', '5.5', ''],
    'pb&j mixtape': ['Knoxville, TN', 'Sour - Fruited', '6.5', ''],
    'green city': ['Brooklyn, NY', 'IPA - New England / Hazy', '7', '65'],
    'sky of the mind': ['Raleigh, NC', 'IPA - New England / Hazy', '7', '15']
  };
  var list = kegLoad_(), hit = 0;
  list.forEach(function (k) { var d = D[String(k.beer || '').toLowerCase()]; if (!d) return; hit++; if (!k.city) k.city = d[0]; if (!k.style) k.style = d[1]; if (!k.abv) k.abv = d[2]; if (!k.ibu && d[3]) k.ibu = d[3]; });
  kegSave_(list, 'seed'); Logger.log(hit + ' kegs updated');
}

/** Run from the editor to clear every NEW badge (e.g. after a bulk change). Kegs tapped from now on get their own NEW. */
function resetNewBadges() {
  var list = kegLoad_(); list.forEach(function (k) { k.tappedAt = ''; });
  kegSave_(list, 'reset', true); Logger.log(list.length + ' kegs cleared');
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/**
 * Reads the FRONT COVER of a record from a photo: returns {artist, album, genre, confidence}. Genre is one of req.genres.
 * Same GEMINI_KEY as the invoice reader. Capped at 400 cover reads a day. Never guesses: an unreadable cover comes back empty.
 */
function scanCover_(req) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) throw new Error('Cover reading is not set up yet');
  var img = String(req.image || '').replace(/^data:image\/\w+;base64,/, '');
  if (!img || img.length > 6000000) throw new Error('Photo missing or too large');
  var cache = CacheService.getScriptCache(), day = 'covers' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyyMMdd');
  var n = Number(cache.get(day) || 0);
  if (n >= 400) throw new Error('Too many covers read today');
  cache.put(day, String(n + 1), 86400);
  var genres = (req.genres || []).map(String).slice(0, 30);
  var prompt = 'This is a photo of the front cover of a record album (vinyl, CD or tape). Read the printed artist name and album title. ' +
    'Return ONLY JSON: {"artist":string,"album":string,"genre":string,"confidence":"high"|"low"}. ' +
    'genre must be exactly one of: ' + JSON.stringify(genres) + ' (pick the closest). ' +
    'If the artist or album title is not clearly printed on the cover and you do not recognise this exact cover with certainty, use empty strings for artist and album and confidence "low". Do not guess. ' +
    'Use "low" if any part was hard to read. Ignore stickers, price tags and store labels.' +
    (req.box ? ' Also add "boxes": up to 2 boxes [ymin,xmin,ymax,xmax] (0 to 1000) around any shop price sticker or handwriting added on top of the cover or its bag, [] if none. ' +
      'Also add "corners": the four corners of the record cover in the photo as [[y,x],[y,x],[y,x],[y,x]] (0 to 1000) in the order top left, top right, bottom right, bottom left, on the edge of the cardboard, not the bag. ' +
      'Also add "text": every word printed as part of the cover artwork itself, copied exactly, "" if there is none. Never put sticker words or handwriting in text, artist or album.' : '');
  var props = PropertiesService.getScriptProperties();
  var model = props.getProperty('GEMINI_MODEL') || 'gemini-2.5-flash';
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: 'image/jpeg', data: img } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 }
    })
  });
  if (res.getResponseCode() !== 200) throw new Error('Reader error ' + res.getResponseCode());
  var cand = (JSON.parse(res.getContentText()).candidates || [])[0] || {};
  var txt = ((cand.content || {}).parts || []).map(function (c) { return c.text || ''; }).join('');
  var m = txt.match(/\{[\s\S]*\}/);
  if (!m) throw new Error('Could not read the cover');
  var o = JSON.parse(m[0]);
  var g = String(o.genre || '');
  return { artist: String(o.artist || '').slice(0, 120), album: String(o.album || '').slice(0, 160), genre: genres.indexOf(g) >= 0 ? g : '', confidence: o.confidence === 'high' ? 'high' : 'low',
    corners: (Array.isArray(o.corners) && o.corners.length === 4 && o.corners.every(function (c) { return Array.isArray(c) && c.length === 2 && isFinite(c[0]) && isFinite(c[1]); })) ? o.corners.map(function (c) { return [Number(c[0]), Number(c[1])]; }) : [],
    text: req.box ? String(o.text || '').slice(0, 600) : undefined, boxes: (Array.isArray(o.boxes) ? o.boxes : []).filter(function (b) { return Array.isArray(b) && b.length === 4 && b.every(function (n) { return n >= 0 && n <= 1000; }); }).slice(0, 2) };
}

/**
 * Finds a record by its PICTURE when the cover has no printed name: {image, crops, format, hint, sharp} -> {rows:[Discogs rows, each with its cover (pic)], stick, names}.
 * Gemini reads any shop sticker and names what the cover could be, every name goes to Discogs, and all those covers go back to the page.
 * The page compares them with the photo itself (cvRank) and a person taps the right one, so nothing here is ever filled in as a guess.
 * sharp: a slower, better reader. The page asks both at once. Capped at 400 calls a day.
 */
function coverFind_(req) {
  var props = PropertiesService.getScriptProperties(), token = props.getProperty('DISCOGS_TOKEN'), t0 = Date.now(), ms = {};
  if (!token) throw new Error('Discogs is not set up on the server');
  var img = String(req.image || '').replace(/^data:image\/\w+;base64,/, '');
  if (!img || img.length > 6000000) throw new Error('Photo missing or too large');
  var cache = CacheService.getScriptCache(), day = 'coverfind' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyyMMdd'), n = Number(cache.get(day) || 0);
  if (n >= 400) throw new Error('Too many covers read today');
  cache.put(day, String(n + 1), 86400);
  var look = [{ inline_data: { mime_type: 'image/jpeg', data: img } }];
  (req.crops || []).slice(0, 2).forEach(function (c) { c = String(c || '').replace(/^data:image\/\w+;base64,/, ''); if (c && c.length < 1500000) look.push({ text: 'Close-up of a sticker or handwriting from the same photo:' }, { inline_data: { mime_type: 'image/jpeg', data: c } }); });
  var ask = 'This photo was taken in a record shop. It shows the front cover of a record (vinyl, CD or tape), often in a plastic bag. The cover probably has no artist or title printed on it, so work out which record it is from the artwork. ' +
    'First, read any shop price sticker or handwriting: shops write a short title or artist there next to the price. Read messy handwriting letter by letter and prefer readings that are real words, titles or artists. ' +
    'The handwriting often runs over the printed date (like 1226), so separate the two. Two or three capital letters near the date or the price are usually the ARTIST INITIALS (like CY or MP): use them to choose between candidates, and list records by artists with those initials whose cover shows this picture. ST can also mean soundtrack. ' +
    'Then think of which album covers show this artwork: the subject, style, colours, era and who made the picture. ' +
    'Give up to 8 real, released records it could be, most likely first. Include ones you are unsure of; the covers are compared afterwards. Never invent a record. ' +
    'Reply with ONLY this JSON and nothing after it: {"sticker":[string],"candidates":[{"artist":string,"album":string}],"searches":[string]}. ' +
    'sticker = up to 3 likely readings of the title or artist words on the sticker, best first, without prices, dates, codes, initials, condition (like MINT) or the vinyl colour; [] if there is no name. Use "Various" as the artist of a compilation. ' +
    'searches = up to 3 short record-database searches (artist or title words only, no descriptions) worth trying.';
  var a = coverGem_([{ text: ask }].concat(look), !!req.sharp);
  ms.look = Date.now() - t0;
  var str = function (x, len) { return String(x || '').replace(/\s+/g, ' ').trim().slice(0, len); };
  var stick = [].concat(a.sticker || []).map(function (x) { return str(x, 80); }).filter(String).slice(0, 3);
  var cands = (a.candidates || []).slice(0, 8).map(function (c) { return { artist: str(c.artist, 100), album: str(c.album, 140) }; }).filter(function (c) { return c.album; });
  var qs = [], add = function (q, take) { q = str(q, 120); if (q.length > 2 && qs.length < 14 && !qs.some(function (x) { return x.q.toLowerCase() === q.toLowerCase(); })) qs.push({ q: q, take: take }); };
  if (stick[0]) { add(stick[0], 60); add(stick[0] + ' soundtrack', 15); }
  cands.forEach(function (c) { add((/^(various|va|unknown|n\/a)/i.test(c.artist) ? '' : c.artist + ' ') + c.album, 5); });
  stick.slice(1).forEach(function (x) { add(x, 10); });
  add(req.hint, 5); // what the quick reader thought it might be, when it wasn't sure
  (a.searches || []).slice(0, 3).forEach(function (q) { add(q, 8); });
  var fmt = /^(Vinyl|CD|Cassette)$/.test(req.format) ? '&format=' + req.format : '', rows = [], seen = {}, ua = 'HunkyDoryBackstage/1.0 (shop inventory)';
  if (qs.length) UrlFetchApp.fetchAll(qs.map(function (x) {
    return { url: 'https://api.discogs.com/database/search?type=release&per_page=100&q=' + encodeURIComponent(x.q) + fmt, muteHttpExceptions: true, headers: { 'User-Agent': ua, 'Authorization': 'Discogs token=' + token } };
  })).forEach(function (r, i) {
    if (r.getResponseCode() !== 200) return;
    var took = 0;
    (JSON.parse(r.getContentText()).results || []).forEach(function (x) {
      var k = x.master_id ? 'm' + x.master_id : String(x.title).toLowerCase();
      if (took >= qs[i].take || seen[k] || !/^https:\/\/i\.discogs\.com\//.test(x.thumb || '')) return;
      seen[k] = 1; took++; rows.push(x);
    });
  });
  rows = rows.slice(0, 120); ms.discogs = Date.now() - t0;
  var pics = rows.length ? UrlFetchApp.fetchAll(rows.map(function (x) { return { url: x.thumb, muteHttpExceptions: true, headers: { 'User-Agent': ua } }; })) : [];
  ms.pics = Date.now() - t0;
  return { ok: true, stick: stick, names: cands, model: CV_USED_, ms: ms, rows: rows.map(function (x, i) {
    var p = pics[i];
    return { type: x.master_id ? 'master' : 'release', id: x.master_id || x.id, title: x.title, year: x.year || '', label: (x.label || []).slice(0, 1), genre: x.genre || [], style: x.style || [], thumb: x.thumb,
      pic: p && p.getResponseCode() === 200 ? 'data:' + (p.getHeaders()['Content-Type'] || 'image/jpeg') + ';base64,' + Utilities.base64Encode(p.getContent()) : '' };
  }) };
}
/** One Gemini call for the cover finder. The free readers are often busy (503) or over their limit (429): go down the list instead of waiting. Returns the JSON it wrote. */
var CV_USED_ = [];
function coverGem_(parts, sharp) {
  var props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');
  if (!key) throw new Error('Cover reading is not set up yet');
  var body = JSON.stringify({ contents: [{ parts: parts }], generationConfig: { responseMimeType: 'application/json', thinkingConfig: { thinkingLevel: 'low' } } });
  var models = sharp ? ['gemini-3.8-flash', 'gemini-3.7-flash', 'gemini-3.6-flash', 'gemini-3.5-flash'] : ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite'], r, c;
  for (var i = 0; i < models.length; i++) {
    r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key }, payload: body });
    c = r.getResponseCode(); CV_USED_.push(models[i].replace('gemini-', '') + ' ' + c);
    if (c === 200) break;
  }
  if (c !== 200) throw new Error('Reader error ' + c + ' (' + CV_USED_.join(', ') + ') ' + r.getContentText().replace(/\s+/g, ' ').slice(0, 200));
  var cand = (JSON.parse(r.getContentText()).candidates || [])[0] || {}, txt = ((cand.content || {}).parts || []).map(function (p) { return p.thought ? '' : p.text || ''; }).join('');
  var m = txt.match(/\{[\s\S]*\}/);
  if (!m) throw new Error('No answer from the reader');
  return JSON.parse(m[0]);
}

/**
 * Looks up a record barcode (UPC/EAN) and returns {artist, album, genre, year, label, source}. The exact pressing is the most reliable match.
 * Discogs first (Script Property DISCOGS_TOKEN: a personal access token from discogs.com/settings/developers, kept here, never in the page),
 * then MusicBrainz (no key) if Discogs has no token or no match. Capped at 500 lookups a day.
 */
function lookupBarcode_(req) {
  var code = String(req.code || '').replace(/\D/g, '');
  if (code.length < 6 || code.length > 14) throw new Error('That barcode looks wrong');
  var cache = CacheService.getScriptCache(), day = 'barcodes' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyyMMdd');
  var n = Number(cache.get(day) || 0);
  if (n >= 500) throw new Error('Too many lookups today');
  cache.put(day, String(n + 1), 86400);
  var hit = cache.get('bc' + code);
  if (hit) return JSON.parse(hit);
  var genres = (req.genres || []).map(String), ua = { 'User-Agent': 'HunkyDoryBackstage/1.0 (shop inventory)' };
  var out = { artist: '', album: '', genre: '', year: '', label: '', source: '' };
  var token = PropertiesService.getScriptProperties().getProperty('DISCOGS_TOKEN');
  if (token) {
    var r = UrlFetchApp.fetch('https://api.discogs.com/database/search?type=release&per_page=5&barcode=' + encodeURIComponent(code) + '&token=' + encodeURIComponent(token), { muteHttpExceptions: true, headers: ua });
    if (r.getResponseCode() === 200) {
      var d = ((JSON.parse(r.getContentText()).results) || [])[0];
      if (d && d.title) {
        var i = d.title.indexOf(' - ');
        out.artist = (i > 0 ? d.title.slice(0, i) : '').replace(/\s*\(\d+\)$/, '').replace(/\*$/, '').trim();
        out.album = (i > 0 ? d.title.slice(i + 3) : d.title).trim();
        out.year = String(d.year || ''); out.label = ((d.label || [])[0] || '').replace(/\s*\(\d+\)$/, '');
        out.genre = mapGenre_((d.style || []).concat(d.genre || []), genres); out.source = 'Discogs';
      }
    }
  }
  if (!out.album) {
    var m = UrlFetchApp.fetch('https://musicbrainz.org/ws/2/release/?fmt=json&limit=3&query=' + encodeURIComponent('barcode:' + code), { muteHttpExceptions: true, headers: ua });
    if (m.getResponseCode() === 200) {
      var rel = ((JSON.parse(m.getContentText()).releases) || [])[0];
      if (rel) {
        out.album = String(rel.title || ''); out.artist = (((rel['artist-credit'] || [])[0]) || {}).name || '';
        out.year = String(rel.date || '').slice(0, 4); out.source = 'MusicBrainz';
      }
    }
  }
  if (out.album) cache.put('bc' + code, JSON.stringify(out), 21600);
  return out;
}
/**
 * Text search for Add records: {q, format} -> {results:[raw Discogs rows, trimmed], loose}. Uses DISCOGS_TOKEN (Script Property), never sent to the page.
 * Albums (masters) first, then single pressings. Nothing found: tries again leaving one word out (loose: true). Capped at 1500 searches a day.
 */
function discogSearch_(req) {
  var token = PropertiesService.getScriptProperties().getProperty('DISCOGS_TOKEN');
  if (!token) throw new Error('Discogs is not set up on the server');
  if (req.ping) return { ok: true };
  var q = clean_(req.q).slice(0, 120).replace(/\s+/g, ' ').trim(), fmt = /^(Vinyl|CD|Cassette)$/.test(req.format) ? req.format : '';
  if (q.length < 3) throw new Error('Type at least 3 letters');
  var cache = CacheService.getScriptCache(), ck = 'dg' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, fmt + '|' + q.toLowerCase(), Utilities.Charset.UTF_8));
  var hit = cache.get(ck);
  if (hit) return JSON.parse(hit);
  var day = 'dgsearch' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyyMMdd'), n = Number(cache.get(day) || 0);
  if (n >= 1500) throw new Error('Too many searches today');
  cache.put(day, String(n + 1), 86400);
  var get = function (list) {
    var out = [], ok = 0;
    UrlFetchApp.fetchAll(list.map(function (p) {
      return { url: 'https://api.discogs.com/database/search?' + p + (fmt ? '&format=' + fmt : ''), muteHttpExceptions: true,
        headers: { 'User-Agent': 'HunkyDoryBackstage/1.0 (shop inventory)', 'Authorization': 'Discogs token=' + token } };
    })).forEach(function (r) { if (r.getResponseCode() === 200) { ok++; out = out.concat(JSON.parse(r.getContentText()).results || []); } });
    if (!ok) throw new Error('Discogs did not answer');
    return out;
  };
  var e = encodeURIComponent, w = q.split(' '), loose = false;
  var rows = get(['type=master&per_page=30&q=' + e(q), 'type=release&per_page=50&q=' + e(q)]);
  if (!rows.length && w.length > 2 && w.length < 7) {
    rows = get(w.map(function (_, i) { return 'type=release&per_page=15&q=' + e(w.filter(function (x, j) { return j !== i; }).join(' ')); })); loose = true;
  }
  var out = { ok: true, loose: loose, results: rows.slice(0, 80).map(function (x) {
    return { type: x.type, id: x.id, title: x.title, year: x.year || '', label: (x.label || []).slice(0, 1), genre: x.genre || [], style: x.style || [], thumb: x.thumb || '' };
  }) };
  var s = JSON.stringify(out); if (s.length < 90000) cache.put(ck, s, 21600);
  return out;
}

/** Maps Discogs styles/genres onto the app's genre list. Returns '' when nothing fits. */
function mapGenre_(tags, genres) {
  var rules = [[/punk|metal|hardcore|grunge/i, 'Hard Rock/Punk'], [/hip hop|rap|trap/i, 'Hip Hop'], [/reggae|dub|ska/i, 'Reggae'], [/soul|funk|r&b|disco|rhythm/i, 'Soul/R&B'],
    [/jazz|bop|swing/i, 'Jazz'], [/classical|opera|baroque/i, 'Classical'], [/country|folk|bluegrass|americana/i, 'Country/Folk'], [/soundtrack|score|stage|screen/i, 'Soundtrack'],
    [/electronic|house|techno|ambient|synth|electro/i, 'Electronic'], [/indie|pop|new wave|alternative/i, 'Indie/Pop'], [/rock|blues/i, 'Rock'], [/latin|world|afro|reggaeton/i, 'World'],
    [/spoken|comedy|non-music/i, 'Spoken Word/Comedy'], [/holiday|christmas/i, 'Holiday']];
  for (var t = 0; t < tags.length; t++) for (var r = 0; r < rules.length; r++) if (rules[r][0].test(tags[t]) && genres.indexOf(rules[r][1]) >= 0) return rules[r][1];
  return '';
}

/**
 * Reads a keg invoice photo with the Google Gemini API (free tier) and returns {supplier, invoice, kegs:[{brewery,beer,size,cost}]}.
 * Script Property needed (Project Settings > Script properties): GEMINI_KEY (optional GEMINI_MODEL, default gemini-2.5-flash).
 * Only a signed-in staff PIN reaches this. Capped at 40 scans a day.
 */
function scanInvoice_(req) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) throw new Error('Invoice reading is not set up yet');
  var img = String(req.image || '').replace(/^data:image\/\w+;base64,/, '');
  if (!img || img.length > 6000000) throw new Error('Photo missing or too large');
  var cache = CacheService.getScriptCache(), day = 'scans' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyyMMdd');
  var n = Number(cache.get(day) || 0);
  if (n >= 40) throw new Error('Too many invoice scans today');
  cache.put(day, String(n + 1), 86400);
  var prompt = 'This is a photo of a beer distributor delivery invoice. Return ONLY JSON: {"supplier":string,"invoice":string,"kegs":[{"brewery":string,"beer":string,"size":string,"cost":number}]}. ' +
    'Include only kegs being delivered: lines with a product and a price that are NOT crossed out or struck through. Exclude lines starting "Empty" (returned kegs), key deposits, deposits, totals. cost is the PRICE column, not the deposit. size like "1/6 bbl". ' +
    'Product text looks like "Brewery-Beer Name 1/6 bbl" and may be cut off at the edge of the photo. If a name is cut off or abbreviated, use the matching entry from this known list (its exact beer and brewery spelling) when one clearly matches; otherwise give what is visible. Known beers (beer | brewery):\n' +
    String(req.known || '').slice(0, 4000);
  if (req.mode === 'cans' || req.mode === 'snacks') prompt = itemsPrompt_(req.mode);
  if (req.mode === 'beer') prompt = 'This is a photo of a beer distributor delivery invoice. It may list kegs, cans or packs, or both. Return ONLY JSON: ' +
    '{"supplier":string,"invoice":string,"kegs":[{"brewery":string,"beer":string,"size":string,"cost":number}],"items":[{"product":string,"brand":string,"type":"Beer"|"HEMP"|"Soda"|"Water"|"Other","qty":number,"unit":"Cases"|"Packs"}]}. ' +
    'kegs: only keg lines (1/6 bbl, 1/4 bbl, 1/2 bbl and similar) that are being delivered, with a price, NOT crossed out or struck through. Exclude lines starting "Empty" (returned kegs), key deposits, deposits, deposit credits, totals. cost is ONLY the keg price (the PRICE column), never a deposit or credit. size like "1/6 bbl". Product text looks like "Brewery-Beer Name 1/6 bbl". ' +
    'items: every other product being delivered, such as cases or packs of cans or bottles, HEMP drinks, soda, water. qty is how many cases or packs shipped (the quantity column, not the price). product is the product name without the pack size. brand is the brewery or maker, else an empty string. unit is "Cases" for case lines and "Packs" for 4-pack, 6-pack or similar. Skip crossed out lines, deposits, fees, taxes, discounts, empties and totals. ' +
    'Use an empty array for kegs or items when the invoice has none. If a keg name is cut off or abbreviated, use the matching entry from this known list (its exact beer and brewery spelling) when one clearly matches. Known beers (beer | brewery):\n' + String(req.known || '').slice(0, 4000);
  if (req.mode === 'order') prompt = 'This is a photo of an Alliance Entertainment invoice. Return ONLY JSON: {"invoice":string}. invoice is the invoice or order number printed near the top, usually PLS followed by digits. Return it exactly as printed.';
  var props = PropertiesService.getScriptProperties();
  var model = props.getProperty('GEMINI_MODEL') || 'gemini-2.5-flash';
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: 'image/jpeg', data: img } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0 }
    })
  });
  if (res.getResponseCode() !== 200) throw new Error('Reader error ' + res.getResponseCode());
  var cand = (JSON.parse(res.getContentText()).candidates || [])[0] || {};
  var txt = ((cand.content || {}).parts || []).map(function (c) { return c.text || ''; }).join('');
  var m = txt.match(/\{[\s\S]*\}/);
  if (!m) throw new Error('Could not read the invoice');
  return JSON.parse(m[0]);
}

/**
 * Beer details come from the "BeerInfo" tab (Beer, Brewery, Style, ABV, IBU, City, Source, Added), which Claude fills from rep emails and order emails.
 * Input req.kegs = [{beer, brewery}]. Returns an array in the same order: {style, abv, ibu, city, sure}. Beers not in the tab come back blank, never guessed.
 */
function beerKey_(s) {
  return String(s || '').toLowerCase().replace(/&/g, 'and').replace(/\(.*?\)/g, ' ').replace(/\b(brewing|brewery|brewers|beer|company|co|inc|the)\b/g, ' ').replace(/[^a-z0-9]/g, '');
}
function beerInfo_(req) {
  var list = (req.kegs || []).slice(0, 40).map(function (k) { return { beer: clean_(k && k.beer).slice(0, 80), brewery: clean_(k && k.brewery).slice(0, 80) }; });
  if (!list.length) return [];
  var sh = ss_().getSheetByName('BeerInfo'), rows = (sh && sh.getLastRow() > 1) ? sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues() : [];
  var idx = {};
  rows.forEach(function (r) { var bk = beerKey_(r[0]); if (bk) (idx[bk] = idx[bk] || []).push({ brew: beerKey_(r[1]), style: r[2], abv: r[3], ibu: r[4], city: r[5] }); });
  return list.map(function (k) {
    var c = idx[beerKey_(k.beer)] || [], bw = beerKey_(k.brewery), hit = null;
    c.forEach(function (x) { if (!hit && (x.brew === bw || (bw && x.brew && (x.brew.indexOf(bw) >= 0 || bw.indexOf(x.brew) >= 0)))) hit = x; });
    if (!hit) return { style: '', abv: '', ibu: '', city: '', sure: false };
    var abv = Number(hit.abv), ibu = Number(hit.ibu);
    return { style: clean_(hit.style).slice(0, 60), abv: abv > 0 && abv < 30 ? abv : '', ibu: ibu > 0 && ibu < 150 ? ibu : '', city: clean_(hit.city).slice(0, 60), sure: true };
  });
}

/** Run once from the editor: fills blank style / ABV / IBU / city for kegs on deck or on tap. Only blanks are filled; unsure matches are flagged (infoGuess) for a check. */
function backfillBeerInfo() {
  var list = kegLoad_(), todo = list.filter(function (k) { return (k.status === 'tap' || k.status === 'deck' || k.status === 'ordered') && (!k.style || !k.abv || !k.city); }), filled = 0;
  for (var i = 0; i < todo.length; i += 40) {
    var chunk = todo.slice(i, i + 40), info = beerInfo_({ kegs: chunk });
    chunk.forEach(function (k, j) {
      var o = info[j]; if (!o) return;
      if (!k.style && o.style) { k.style = o.style; filled++; }
      if (!k.abv && o.abv) k.abv = String(o.abv);
      if (!k.ibu && o.ibu) k.ibu = String(o.ibu);
      if (!k.city && o.city) k.city = o.city;
      if (!o.sure && (o.style || o.abv)) k.infoGuess = true;
    });
  }
  kegSave_(list, 'backfill', true);
  Logger.log(todo.length + ' kegs looked up, ' + filled + ' got a style');
}

/* ---------- Beer orders by email -> "Expected" in the Beer menu ----------
 * Adam's supplier order emails BCC the shop inbox. Every 30 minutes ingestBeerOrders() reads new ones (sent after the
 * Script Property BEER_ORDER_SINCE), asks Gemini which kegs were ordered, and adds them to the Kegs list with status "ordered".
 * Backstage shows them under Beer menu > Expected; receiving the keg moves it to On deck.
 * Each message is read once: the BeerOrderMail tab keeps one row per message (what was added, or why it was skipped).
 * Only emails to an address (or company domain) listed in the Suppliers tab count. Cans, samples, empties and questions are ignored.
 * Setup: run installBeerOrderTrigger() once from the editor (it also loads this week's orders).
 */
var BO = { from: ['adamh@hunkydoryvinyl.com', 'adamhajnos@gmail.com', 'forrest@hunkydoryvinyl.com'],
  head: ['Read at', 'Sent', 'To', 'Subject', 'Supplier', 'Kegs added', 'Note', 'Message ID'] };
function boSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('BeerOrderMail');
  if (!sh) { sh = ss.insertSheet('BeerOrderMail'); sh.getRange(1, 1, 1, BO.head.length).setValues([BO.head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
/** Suppliers tab rows: {name, emails:{}, domains:{}, terms}. Free-mail domains match only by full address. */
function boSuppliers_() {
  var sh = ss_().getSheetByName('Suppliers'); if (!sh || sh.getLastRow() < 2) return [];
  var free = /^(gmail|yahoo|hotmail|outlook|icloud|aol)\./;
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().map(function (r) {
    var o = { name: String(r[0] || '').trim(), emails: {}, domains: {}, terms: String(r[6] || '').slice(0, 600) };
    (String(r[2] || '').toLowerCase().match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]+/g) || []).forEach(function (e) {
      o.emails[e] = 1; var d = e.split('@')[1]; if (!free.test(d) && !/sendinblue|brevosend|ccsend|icontact/.test(d)) o.domains[d] = 1; });
    return o;
  }).filter(function (o) { return o.name; });
}
function boSupplierFor_(to, sups) {
  var addrs = String(to || '').toLowerCase().match(/[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]+/g) || [], hit = null;
  addrs.forEach(function (a) { sups.forEach(function (s) { if (!hit && (s.emails[a] || s.domains[a.split('@')[1]])) hit = s; }); });
  return hit;
}
/** The new part of an email: drops quoted replies and signatures' history. */
function boBody_(txt) {
  var s = String(txt || '').replace(/\r/g, '');
  var cut = s.search(/\n\s*(On .{0,200}wrote:|-{2,} ?Original Message|_{10,}|From: .{0,200}\n\s*Sent: )/);
  if (cut > 0) s = s.slice(0, cut);
  return s.split('\n').filter(function (l) { return !/^\s*>/.test(l); }).join('\n').trim().slice(0, 4000);
}
function geminiText_(prompt) {
  var props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');
  if (!key) throw new Error('GEMINI_KEY is not set');
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + (props.getProperty('GEMINI_MODEL') || 'gemini-2.5-flash') + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { responseMimeType: 'application/json', temperature: 0 } }) });
  if (res.getResponseCode() !== 200) throw new Error('Reader error ' + res.getResponseCode());
  var cand = (JSON.parse(res.getContentText()).candidates || [])[0] || {};
  var m = ((cand.content || {}).parts || []).map(function (c) { return c.text || ''; }).join('').match(/\{[\s\S]*\}/);
  if (!m) throw new Error('No JSON from reader');
  return JSON.parse(m[0]);
}
function boRead_(sup, subject, body, sent) {
  var tz = 'America/New_York', day = Utilities.formatDate(sent, tz, 'EEEE yyyy-MM-dd');
  return geminiText_('This email was sent on ' + day + ' by Adam at Hunky Dory Raleigh (a record shop with a 12-tap beer bar in Raleigh, NC) to a beer supplier, ' + sup.name + '. ' +
    'The supplier\'s known delivery terms: ' + (sup.terms || 'unknown') + '\n\n' +
    'Return ONLY JSON: {"kegs":[{"beer":string,"brewery":string,"size":string,"qty":number,"cost":number,"deposit":number,"note":string}],"cancel":[{"beer":string,"brewery":string}],"delivery":string}. ' +
    'kegs: only kegs Adam is ordering in this email (1/6 bbl or sixtel, 1/4 bbl, 1/2 bbl or half barrel). Leave out cans, cases, packs, bottles, samples, empties being picked up, and beers he only asks about without ordering. ' +
    'beer is the beer name only (no size or style). brewery is the brewery that makes it (for a brewery selling direct, that is the supplier itself; short form, like "Incendiary"). size like "1/6 bbl". qty is how many kegs of it (usually 1). ' +
    'cost is the keg price in dollars only if the email states it, never including a deposit; else 0. deposit is the deposit per keg if stated, else 0. ' +
    'note is under 50 characters and only when the order is conditional, like "If available" or "Else Mind Your Stein"; else "". If he names a fallback beer for when the first is unavailable, list only the first beer and put the fallback in note. ' +
    'cancel: kegs from an earlier order he now says to drop, pass on or cancel. ' +
    'delivery: the expected delivery date as YYYY-MM-DD. Use the day stated in the email (like "Thu/Fri delivery" means the first such day after the send date). If none is stated, use the next delivery day from the supplier terms after the send date. Use "" if it cannot be worked out.\n\n' +
    'Subject: ' + subject + '\n\n' + body);
}
/** Adds ordered kegs (and cancels) to the Kegs list. Returns the names added. */
function boApply_(found, sup, msgId, sent) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var prev = kegLoad_(), list = prev.slice(), added = [], now = Date.now();
    var eta = /^\d{4}-\d{2}-\d{2}$/.test(String(found.delivery || '')) ? found.delivery : '';
    (found.cancel || []).forEach(function (c) {
      var bk = beerKey_(c && c.beer); if (!bk) return;
      list.forEach(function (k) { if (k.status === 'ordered' && beerKey_(k.beer) === bk) { k.status = 'cancelled'; k.cancelledAt = now; added.push('cancelled ' + k.beer); } });
    });
    (found.kegs || []).slice(0, 12).forEach(function (g) {
      var beer = clean_(g && g.beer).slice(0, 80), brewery = clean_(g && g.brewery).slice(0, 80) || sup.name; if (!beer) return;
      var bk = beerKey_(beer), qty = Math.max(1, Math.min(4, Math.round(Number(g.qty) || 1)));
      var open = list.filter(function (k) { return k.status === 'ordered' && beerKey_(k.beer) === bk; });
      open.forEach(function (k) { // already expected: fill in what this email adds
        if (!k.cost && g.cost > 0) k.cost = Number(g.cost); if (!k.deposit && g.deposit > 0) k.deposit = Number(g.deposit); if (eta) k.eta = eta; });
      var past = null; prev.forEach(function (k) { if (beerKey_(k.beer) === bk && k.status !== 'ordered' && k.status !== 'cancelled') past = k; });
      for (var i = open.length; i < qty; i++) {
        var size = clean_(g.size).slice(0, 20) || '1/6 bbl';
        var k = { key: (past ? past.beer : beer) + '|' + (past ? past.brewery : brewery), beer: past ? past.beer : beer, brewery: past ? past.brewery : brewery,
          city: past ? past.city || '' : '', style: past ? past.style || '' : '', abv: past ? past.abv || '' : '', ibu: past ? past.ibu || '' : '',
          price: (past && /1\/2|half/i.test(size)) ? past.price || null : null, status: 'ordered', tap: null, days: 0, lastTap: null,
          size: size, supplier: sup.name, eta: eta, cost: Number(g.cost) > 0 ? Number(g.cost) : 0, deposit: Number(g.deposit) > 0 ? Number(g.deposit) : 0,
          note: clean_(g.note).slice(0, 60), orderedAt: sent.getTime(), src: 'email', msg: msgId, oid: 'o' + msgId.slice(-8) + '-' + bk.slice(0, 12) + '-' + i };
        list.push(k); added.push(beer + (size ? ' ' + size.replace(/\s*bbl/i, '') : ''));
      }
    });
    if (added.length) kegWrite_(list, prev, false);
    return added;
  } finally { lock.releaseLock(); }
}
function ingestBeerOrders() {
  var props = PropertiesService.getScriptProperties(), since = Number(props.getProperty('BEER_ORDER_SINCE') || 0);
  if (!since) return; // not switched on yet: run installBeerOrderTrigger()
  var sh = boSheet_(), seen = {}, sups = boSuppliers_(), ss = ss_();
  if (sh.getLastRow() > 1) sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { seen[r[0]] = 1; });
  var threads = GmailApp.search('from:(' + BO.from.join(' OR ') + ') newer_than:5d', 0, 50), n = 0;
  threads.forEach(function (t) {
    t.getMessages().forEach(function (m) {
      var id = m.getId(); if (seen[id] || n >= 15) return;
      var sent = m.getDate(); if (sent.getTime() < since) return;
      var from = String(m.getFrom()).toLowerCase(); if (!BO.from.some(function (a) { return from.indexOf(a) >= 0; })) return;
      seen[id] = 1; n++;
      var to = m.getTo() + ', ' + m.getCc(), sup = boSupplierFor_(to, sups), row = [new Date(), sent, String(to).slice(0, 200), m.getSubject(), sup ? sup.name : '', '', '', id];
      if (!sup) { row[6] = 'Not to a supplier'; sh.appendRow(row); return; }
      try {
        var added = boApply_(boRead_(sup, m.getSubject(), boBody_(m.getPlainBody()), sent), sup, id, sent);
        row[5] = added.join(', '); row[6] = added.length ? '' : 'No kegs ordered';
        if (added.length) sheet_(ss, 'Log').appendRow([new Date(), Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'), 'Order email', 'keg',
          'Expected from ' + sup.name + ': ' + added.join(', '), JSON.stringify({ action: 'ordered', supplier: sup.name, msg: id })]);
      } catch (e) { row[6] = 'Could not read: ' + String(e.message || e).slice(0, 120); delete seen[id]; sh.appendRow(row); return; }
      sh.appendRow(row);
    });
  });
}
/** Run once from the editor: loads this week's orders (sent before the switch-on), then reads new order emails every 30 minutes. */
function installBeerOrderTrigger() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('BEER_ORDER_SINCE')) props.setProperty('BEER_ORDER_SINCE', String(Date.parse('2026-12-15T19:45:00Z')));
  seedExpectedOrders();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'ingestBeerOrders') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('ingestBeerOrders').timeBased().everyMinutes(30).create();
  ingestBeerOrders();
}
/** Orders emailed 12/13 to 12/15, before the email reader was switched on. Safe to run again: each keg is added once. */
function seedExpectedOrders() {
  var S = [ // beer, brewery, size, supplier, due, cost, deposit, note
    ['Tropical Lightning IPA', 'Wilmington', '1/2 bbl', 'Wilmington Brewing Company', '2026-12-16', 240, 0, ''],
    ['Taco Life', 'Wilmington', '1/6 bbl', 'Wilmington Brewing Company', '2026-12-16', 72, 0, ''],
    ['Life Flows On', 'Divine Barrel', '1/6 bbl', 'Divine Barrel Brewing', '2026-12-16', 0, 0, 'Price not confirmed'],
    ['Beer Flavored Beer', 'Divine Barrel', '1/6 bbl', 'Divine Barrel Brewing', '2026-12-16', 0, 0, 'Price not confirmed'],
    ['Tangie Dream', 'Incendiary', '1/6 bbl', 'Incendiary Brewing', '2026-12-17', 94, 50, ''],
    ['SHIfT', 'Incendiary', '1/6 bbl', 'Incendiary Brewing', '2026-12-17', 107, 50, ''],
    ['Gingersnap Apple Atcha', 'DSSOLVR', '1/6 bbl', 'DSSOLVR', '2026-12-18', 135, 0, ''],
    ['Thank You For Existing', 'DSSOLVR', '1/6 bbl', 'DSSOLVR', '2026-12-18', 135, 0, ''],
    ['Depth of Field', 'Edit Beer', '1/6 bbl', 'Edit Beer Co.', '2026-12-18', 90, 30, ''],
    ['Unusual Frequency #16', 'Fonta Flora', '1/6 bbl', 'Artisan Beverage Group', '2026-12-18', 145, 30, 'Thu or Fri']
  ];
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var prev = kegLoad_(), list = prev.slice(), have = {}, n = 0, at = Date.parse('2026-12-14T17:00:00Z');
    list.forEach(function (k) { if (k.oid) have[k.oid] = 1; });
    S.forEach(function (r, i) {
      var oid = 'seed1215-' + i; if (have[oid]) return;
      var bk = beerKey_(r[0]), past = null; prev.forEach(function (k) { if (beerKey_(k.beer) === bk && k.status !== 'ordered' && k.status !== 'cancelled') past = k; });
      list.push({ key: (past ? past.beer : r[0]) + '|' + (past ? past.brewery : r[1]), beer: past ? past.beer : r[0], brewery: past ? past.brewery : r[1],
        city: past ? past.city || '' : '', style: past ? past.style || '' : '', abv: past ? past.abv || '' : '', ibu: past ? past.ibu || '' : '',
        price: (past && r[2] === '1/2 bbl') ? past.price || null : null, status: 'ordered', tap: null, days: 0, lastTap: null,
        size: r[2], supplier: r[3], eta: r[4], cost: r[5], deposit: r[6], note: r[7], orderedAt: at, src: 'email', oid: oid });
      n++;
    });
    if (n) kegWrite_(list, prev, false);
    Logger.log(n + ' expected kegs added');
  } finally { lock.releaseLock(); }
}

/* ---------- Beer order day: the reps' availability lists -> Backstage's picks -> Bell emails each rep ----------
 * ingestRepLists (hourly trigger) reads the reps' availability / inventory emails that land in this script's inbox (the store inbox),
 * from any address or company domain in the Suppliers tab, and saves the kegs each list offers in the RepLists tab (one row per email).
 * Backstage > Today shows Bell an "Order beer for next week" row on order day (Wednesday). It opens the rep-by-rep order screen:
 * each rep's latest list, Backstage's picks pre-ticked, and an order email Bell can edit. NOTHING is emailed until Bell taps Send.
 * The order goes from the store inbox, cc Adam, and its kegs show as Expected right away. Keg deposits are never in any price.
 * Script properties (blank = default):
 *   BEER_ORDER_DAY      day Bell orders: mon..sun. Default tue (Adam, 12/26: Bell's weekly email goes out Tuesday).
 *   BEER_ORDER_CC       cc on every order email. Default adamh@hunkydoryvinyl.com.
 *   BEER_ORDER_TEST_TO  when set, every order email goes ONLY to this address (no cc) and adds no kegs, and Bell's Today row stays hidden. For testing.
 * Setup: run installRepListTrigger() once from the editor (it also reads the last 8 days of lists).
 */
var RL = { head: ['Read at', 'Received', 'From', 'Subject', 'Supplier', 'Kegs', 'Note', 'Message ID', 'JSON'], days: 8, cc: 'adamh@hunkydoryvinyl.com' };
function rlSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('RepLists');
  if (!sh) { sh = ss.insertSheet('RepLists'); sh.getRange(1, 1, 1, RL.head.length).setValues([RL.head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
var RL_DAYS_ = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'];
function boDay_() { var d = String(PropertiesService.getScriptProperties().getProperty('BEER_ORDER_DAY') || 'tue').toLowerCase().slice(0, 3); return RL_DAYS_.indexOf(d) >= 0 ? d : 'tue'; }
function boToday_() { return RL_DAYS_[Number(Utilities.formatDate(new Date(), 'America/New_York', 'u')) % 7]; }
/** Monday 00:00 (New York) of this week, as a Date. Orders, Done and Skip count per week. */
function boWeekStart_() {
  var tz = 'America/New_York', now = new Date(), u = Number(Utilities.formatDate(now, tz, 'u')); // 1 = Mon .. 7 = Sun
  var ymd = Utilities.formatDate(new Date(now.getTime() - (u - 1) * 864e5), tz, 'yyyy-MM-dd');
  var off = Utilities.formatDate(now, tz, 'XXX'); // like -05:00
  return new Date(ymd + 'T00:00:00' + off);
}
/** Gemini with text plus files (PDF or picture attachments). Returns parsed JSON. */
function geminiParts_(parts) {
  var props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');
  if (!key) throw new Error('GEMINI_KEY is not set');
  var call = function () { return UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + (props.getProperty('GEMINI_MODEL') || 'gemini-2.5-flash') + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ parts: parts }], generationConfig: { responseMimeType: 'application/json', temperature: 0 } }) }); };
  var res = call();
  for (var w = 0; w < 2 && (res.getResponseCode() === 429 || res.getResponseCode() >= 500); w++) { Utilities.sleep(15000 * (w + 1)); res = call(); } // busy: wait and try again
  if (res.getResponseCode() !== 200) throw new Error('Reader error ' + res.getResponseCode());
  var cand = (JSON.parse(res.getContentText()).candidates || [])[0] || {};
  var m = ((cand.content || {}).parts || []).map(function (c) { return c.text || ''; }).join('').match(/\{[\s\S]*\}/);
  if (!m) throw new Error('No JSON from reader');
  return JSON.parse(m[0]);
}
function rlRead_(sup, m) {
  var sent = m.getDate(), day = Utilities.formatDate(sent, 'America/New_York', 'EEEE yyyy-MM-dd');
  var parts = [{ text: 'This email was sent on ' + day + ' to Hunky Dory Raleigh (a record shop with a 12-tap beer bar in Raleigh, NC) by ' + sup.name + ', a beer supplier. ' +
    'It may be an availability / inventory list of beers for sale, or something else (an invoice, a delivery notice, a reply, a newsletter with no list). ' +
    'Return ONLY JSON: {"list":boolean,"kegs":[{"beer":string,"brewery":string,"style":string,"abv":number,"size":string,"price":number,"note":string}],"minimum":number,"orderBy":string,"delivery":string}. ' +
    'list is true only when the email (or its attachment) offers beers to order. kegs: only draft kegs offered (1/6 bbl or sixtel, 1/4 bbl, 1/2 bbl or half barrel; also 20L or 30L or 50L). ' +
    'Leave out cans, cases, bottles, packs, wine, spirits, cider in cans, merch and anything marked sold out or out of stock. One entry per beer and keg size. ' +
    'beer is the beer name only (no size, no style). brewery is the brewery that makes it (short form like "Incendiary"; for a brewery selling its own beer, itself). ' +
    'style is short like "Hazy IPA", "Pilsner", "Porter", "" if not stated. abv as a number if stated, else 0. size like "1/6 bbl", "1/2 bbl", "20L". ' +
    'price is the keg price in dollars as listed, NEVER including a keg deposit; 0 if not stated. note under 40 characters only for limited stock, "new", "last call" or similar; else "". ' +
    'minimum is the order minimum in dollars if the email states one, else 0. orderBy is the order cutoff in a few words if stated (like "Tue 4 PM"), else "". delivery is the delivery days or date in a few words if stated, else "". ' +
    'Up to 80 kegs.\n\nSubject: ' + m.getSubject() + '\n\n' + String(m.getPlainBody() || '').replace(/\r/g, '').replace(/\n{3,}/g, '\n\n').slice(0, 16000) }];
  var files = 0, linked = rlLinkedSheet_(m), sheets = 0;
  if (linked) parts[0].text += '\n\nINVENTORY SHEET LINKED IN THE EMAIL (keg rows; columns separated by " | "):\n' + linked;
  // Spreadsheet attachments (Tryon sends .xlsx): add their keg rows as text.
  m.getAttachments({ includeInlineImages: false }).forEach(function (a) {
    var ct = String(a.getContentType() || ''), nm = String(a.getName() || '');
    if (sheets >= 2 || a.getSize() > 8e6) return;
    var t = '';
    try {
      if (/spreadsheetml|ms-excel/.test(ct) || /\.xlsx$/i.test(nm)) t = rlXlsx_(a.copyBlob());
      else if (/text\/csv/.test(ct) || /\.csv$/i.test(nm)) t = rlKegRows_(Utilities.parseCsv(a.getDataAsString()));
    } catch (e) { t = ''; }
    if (t) { parts[0].text += '\n\nATTACHED SPREADSHEET ' + nm + ' (keg rows; columns separated by " | "):\n' + t.slice(0, 30000); sheets++; }
  });
  // Real attachments first, then inline pictures (some reps paste the list as an image in the body).
  var att = m.getAttachments({ includeInlineImages: true }), real = m.getAttachments({ includeInlineImages: false }).map(function (a) { return a.getName() + ':' + a.getSize(); });
  att.sort(function (x, y) { return (real.indexOf(y.getName() + ':' + y.getSize()) >= 0) - (real.indexOf(x.getName() + ':' + x.getSize()) >= 0); });
  att.forEach(function (a) {
    var ct = String(a.getContentType() || ''), size = a.getSize();
    if (files >= 2 || size > 4e6 || size < 20000 || !/^(application\/pdf|image\/(png|jpeg|webp))$/.test(ct)) return; // under 20 KB is a logo or icon
    parts.push({ inline_data: { mime_type: ct, data: Utilities.base64Encode(a.getBytes()) } }); files++;
  });
  return geminiParts_(parts);
}
/** Keeps the header row and the rows that mention a keg size, as "a | b | c" lines. */
function rlKegRows_(v) {
  if (!v || !v.length) return '';
  var re = /keg|sixtel|1\/6|1\/4|1\/2|half\s*b|bbl|\b(20|30|50)\s?l\b|\b(5\.16|15\.5)\s?gal/i;
  var keep = v.filter(function (r, i) { return i === 0 || re.test(r.join(' ')); });
  return keep.length > 1 ? keep.map(function (r) { return r.join(' | ').replace(/( \| )+$/, ''); }).join('\n') : '';
}
/** Reads an .xlsx attachment (all sheets) into keg rows, without Drive: unzips it and reads the sheet XML. */
function rlXlsx_(blob) {
  blob.setContentType('application/zip');
  var files = Utilities.unzip(blob), shared = [], sheets = [];
  files.forEach(function (f) {
    var n = f.getName();
    if (n === 'xl/sharedStrings.xml') { var x = f.getDataAsString(); (x.match(/<si>[\s\S]*?<\/si>/g) || []).forEach(function (si) { shared.push((si.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || []).map(function (t) { return t.replace(/<[^>]+>/g, ''); }).join('')); }); }
    else if (/^xl\/worksheets\/sheet\d+\.xml$/.test(n)) sheets.push(f);
  });
  var dec = function (t) { return String(t).replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'"); };
  var out = [];
  sheets.slice(0, 6).forEach(function (f) {
    var rows = [];
    (f.getDataAsString().match(/<row[\s\S]*?<\/row>/g) || []).slice(0, 3000).forEach(function (row) {
      var cells = [];
      (row.match(/<c [^>]*?(\/>|>[\s\S]*?<\/c>)/g) || []).forEach(function (c) {
        var ref = (c.match(/ r="([A-Z]+)\d+"/) || [])[1] || '', col = 0;
        for (var i = 0; i < ref.length; i++) col = col * 26 + ref.charCodeAt(i) - 64;
        var v = (c.match(/<v>([\s\S]*?)<\/v>/) || [])[1], t = (c.match(/ t="(\w+)"/) || [])[1];
        var val = t === 's' ? shared[Number(v)] : t === 'inlineStr' ? (c.match(/<t[^>]*>([\s\S]*?)<\/t>/) || [])[1] : v;
        if (col > 0 && col <= 20) cells[col - 1] = dec(val == null ? '' : val).trim();
      });
      for (var k = 0; k < cells.length; k++) if (cells[k] == null) cells[k] = '';
      if (cells.join('')) rows.push(cells);
    });
    var t = rlKegRows_(rows); if (t) out.push(t);
  });
  return out.join('\n\n');
}
/** Some reps (Artisan) keep the full inventory in a Google Sheet linked from the email. Reads that one sheet's keg rows as text, or '' if none or no access. */
function rlLinkedSheet_(m) {
  var html = String(m.getBody() || '') + ' ' + String(m.getPlainBody() || ''), id = (html.match(/https:\/\/docs\.google\.com\/spreadsheets\/d\/([A-Za-z0-9_-]{20,})/) || [])[1];
  if (!id) return '';
  var rows = [];
  try {
    SpreadsheetApp.openById(id).getSheets().slice(0, 6).forEach(function (sh) {
      var n = Math.min(sh.getLastRow(), 600), c = Math.min(sh.getLastColumn(), 14); if (n < 1 || c < 1) return;
      var v = sh.getRange(1, 1, n, c).getDisplayValues(), head = v[0].join(' | ');
      var keep = v.filter(function (r, i) { var t = r.join(' '); return i === 0 || /keg|sixtel|1\/6|1\/4|1\/2|half|bbl|\b(20|30|50)\s?l\b/i.test(t); });
      if (keep.length > 1) rows.push('## ' + sh.getName() + '\n' + keep.map(function (r) { return r.join(' | ').replace(/( \| )+$/, ''); }).join('\n'));
      else if (/keg|sixtel|bbl/i.test(head)) rows.push('## ' + sh.getName() + '\n' + v.slice(0, 300).map(function (r) { return r.join(' | '); }).join('\n'));
    });
  } catch (e) { return ''; }
  return rows.join('\n\n').slice(0, 30000);
}
function rlKeg_(g) {
  var size = clean_(g && g.size).slice(0, 20), price = Number(g && g.price), abv = Number(g && g.abv);
  return { beer: clean_(g && g.beer).slice(0, 80), brewery: clean_(g && g.brewery).slice(0, 60), style: clean_(g && g.style).slice(0, 40),
    abv: abv > 0 && abv < 30 ? abv : '', size: size || '1/6 bbl', price: price > 0 && price < 2000 ? Math.round(price * 100) / 100 : 0, note: clean_(g && g.note).slice(0, 40) };
}
function ingestRepLists() {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(1000)) return; // another run is reading; never read the same email twice
  try { ingestRepLists_(); } finally { lock.releaseLock(); }
}
function ingestRepLists_() {
  var sh = rlSheet_(), sups = boSuppliers_(), seen = {}, n = 0, ours = BO.from.concat([String(Session.getEffectiveUser().getEmail() || '').toLowerCase()]);
  if (!sups.length) return;
  var tries = {}; // a message the reader failed on is tried at most 3 times
  if (sh.getLastRow() > 1) sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
    var v = String(r[0] || ''); if (v.indexOf('retry:') === 0) { v = v.slice(6); tries[v] = (tries[v] || 0) + 1; if (tries[v] >= 3) seen[v] = 1; } else if (v) seen[v] = 1; });
  var terms = {}; sups.forEach(function (sp) { Object.keys(sp.domains).forEach(function (d) { terms[d] = 1; }); Object.keys(sp.emails).forEach(function (e) { if (!sp.domains[e.split('@')[1]]) terms[e] = 1; }); });
  var q = Object.keys(terms); if (!q.length) return;
  var threads = [];
  for (var qi = 0; qi < q.length; qi += 25) threads = threads.concat(GmailApp.search('from:(' + q.slice(qi, qi + 25).join(' OR ') + ') newer_than:' + RL.days + 'd -in:sent -in:chats', 0, 100));
  threads.forEach(function (t) {
    t.getMessages().forEach(function (m) {
      var id = m.getId(); if (seen[id] || n >= 15) return;
      if (Date.now() - m.getDate().getTime() > RL.days * 864e5) return;
      var from = String(m.getFrom()).toLowerCase(); if (ours.some(function (a) { return a && from.indexOf(a) >= 0; })) return;
      var sup = boSupplierFor_(from, sups); if (!sup) return;
      seen[id] = 1; n++;
      var row = [new Date(), m.getDate(), String(m.getFrom()).slice(0, 120), String(m.getSubject()).slice(0, 200), sup.name, 0, '', id, ''];
      try {
        var f = rlRead_(sup, m), kegs = (f.list ? (f.kegs || []) : []).slice(0, 80).map(rlKeg_).filter(function (k) { return k.beer; });
        row[5] = kegs.length; row[6] = kegs.length ? '' : 'No kegs offered';
        row[8] = JSON.stringify({ kegs: kegs, minimum: Number(f.minimum) > 0 ? Math.round(Number(f.minimum)) : 0, orderBy: clean_(f.orderBy).slice(0, 60), delivery: clean_(f.delivery).slice(0, 60) });
      } catch (e) { row[6] = 'Could not read: ' + String(e.message || e).slice(0, 120); row[7] = 'retry:' + id; } // tried again next run, up to 3 times
      sh.appendRow(row);
    });
  });
  if (boToday_() === boDay_() || boToday_() === RL_DAYS_[(RL_DAYS_.indexOf(boDay_()) + 6) % 7]) { try { boPicks_(false); } catch (e) { /* the order screen tries again */ } }
}
/** Run from the editor after the reader improves: forgets lists from the last 8 days that read as 0 kegs, then reads again (15 emails a run). */
function rereadEmptyRepLists() {
  var sh = rlSheet_(), last = sh.getLastRow(), cut = Date.now() - RL.days * 864e5;
  if (last < 2) return;
  var v = sh.getRange(2, 1, last - 1, 6).getValues();
  for (var i = v.length - 1; i >= 0; i--) if (new Date(v[i][1]).getTime() > cut && !(Number(v[i][5]) > 0)) sh.deleteRow(i + 2);
  ingestRepLists();
}
/** Run once from the editor: reads the last 8 days of lists now, then every hour. */
function installRepListTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'ingestRepLists') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('ingestRepLists').timeBased().everyDays(1).atHour(6).create();  // once a day, about 6 AM store time (Adam, 12/26: "every hour is too often")
  ingestRepLists();
}
/** Each supplier's lists from the last 8 days, merged (newest wins): [{supplier, received, subject, from, kegs, minimum, orderBy, delivery, lists}]. */
function rlLatest_() {
  var sh = rlSheet_(), last = sh.getLastRow(), by = {};
  if (last < 2) return [];
  var cut = Date.now() - RL.days * 864e5;
  sh.getRange(2, 1, last - 1, RL.head.length).getValues().forEach(function (r) {
    var t = new Date(r[1]).getTime(); if (!(t > cut) || !(Number(r[5]) > 0)) return;
    var j = {}; try { j = JSON.parse(r[8] || '{}'); } catch (e) { return; }
    var k = pkKey_(r[4]);
    (by[k] = by[k] || []).push({ t: t, supplier: String(r[4]), received: new Date(t).toISOString(), subject: String(r[3]), from: String(r[2]), msg: String(r[7]), kegs: j.kegs || [], minimum: j.minimum || 0, orderBy: j.orderBy || '', delivery: j.delivery || '' });
  });
  // A rep often sends a full list and then smaller "new arrivals" emails: merge the week's lists, newest first, one entry per beer and size.
  return Object.keys(by).map(function (k) {
    var L = by[k].sort(function (a, b) { return b.t - a.t; }), m = Object.assign({}, L[0]), seen = {};
    m.msg = L.map(function (x) { return x.msg; }).join('+'); m.kegs = [];
    L.forEach(function (x) {
      if (!m.minimum && x.minimum) m.minimum = x.minimum; if (!m.orderBy && x.orderBy) m.orderBy = x.orderBy; if (!m.delivery && x.delivery) m.delivery = x.delivery;
      x.kegs.forEach(function (g) { var key = beerKey_(g.beer) + '|' + kSizeKey_(g.size) + '|' + beerKey_(String(g.brewery || '').split(/\s+/)[0]); if (seen[key] || m.kegs.length >= 120) return; seen[key] = 1; m.kegs.push(g); });
    });
    m.lists = L.length; return m;
  }).sort(function (a, b) { return a.supplier.localeCompare(b.supplier); });
}
/** Suppliers tab row by name: {name, to, rep, contacts, how, cadence, terms, deposit, minimum}. */
function boSupInfo_() {
  var sh = ss_().getSheetByName('Suppliers'), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues().forEach(function (r) {
    var name = String(r[0] || '').trim(); if (!name) return;
    var c = String(r[2] || ''), m = c.match(/([^;<>]*)<?\s*([a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]+)/i), rep = m ? String(m[1] || '').replace(/[()]/g, '').trim().split(/\s+/)[0] || '' : '';
    if (/^(sales|orders|info)$/i.test(rep)) rep = '';
    var txt = String(r[5] || '') + ' ' + String(r[6] || ''), mn = txt.match(/\$\s?(\d{2,4})\s*(order\s*)?minimum|minimum(\s*order)?\s*(of|is)?\s*\$\s?(\d{2,4})/i);
    out[pkKey_(name)] = { name: name, to: m ? m[2].toLowerCase() : '', rep: rep, cadence: String(r[5] || '').slice(0, 160), terms: String(r[6] || '').slice(0, 300),
      deposit: String(r[10] || '').slice(0, 60), minimum: mn ? Number(mn[1] || mn[5]) : 0 };
  });
  return out;
}
function boSupFind_(info, name) { var k = pkKey_(name); if (info[k]) return info[k]; var hit = null; Object.keys(info).forEach(function (x) { if (!hit && pkSame_(info[x].name, name)) hit = info[x]; }); return hit; }
/** This week's order log: {sent:{supKey:{ts,who,n}}, done:{ts,who,skip}|null}. */
function boWeekLog_() {
  var sh = sheet_(ss_(), 'Log'), last = sh.getLastRow(), out = { sent: {}, done: null }, since = boWeekStart_().getTime();
  if (last < 2) return out;
  var from = Math.max(2, last - 1999);
  sh.getRange(from, 1, last - from + 1, 6).getValues().forEach(function (r) {
    if (r[3] !== 'beerorder' && r[3] !== 'beerorderdone') return;
    var t = new Date(r[0]).getTime(); if (!(t >= since)) return;
    var d = {}; try { d = JSON.parse(r[5] || '{}'); } catch (e) { return; }
    if (r[3] === 'beerorder' && d.supplier && !d.test) out.sent[pkKey_(d.supplier)] = { ts: new Date(t).toISOString(), who: String(r[2] || ''), n: (d.kegs || []).length };
    if (r[3] === 'beerorderdone') out.done = d.undo ? null : { ts: new Date(t).toISOString(), who: String(r[2] || ''), skip: !!d.skip };
  });
  return out;
}
/** Draft pours per Square item ("Brewery - Beer") over the last 4 weeks. Cached 6 hours. [] if Square isn't connected. */
function draftSales_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('draftSales4w');
  if (hit) try { return JSON.parse(hit); } catch (e) { /* rebuild */ }
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return [];
  var names = {}; kegLoad_().forEach(function (k) { if (k.beer) names[sqKegName_(k.brewery, k.beer).toLowerCase()] = sqKegName_(k.brewery, k.beer); });
  var tot = {}, cursor = null, pages = 0, end = new Date(), start = new Date(end.getTime() - 28 * 864e5);
  do {
    var j = sq_('post', '/v2/orders/search', { location_ids: [SQ.loc], limit: 500, cursor: cursor || undefined, return_entries: false,
      query: { filter: { state_filter: { states: ['COMPLETED'] }, date_time_filter: { closed_at: { start_at: start.toISOString(), end_at: end.toISOString() } } }, sort: { sort_field: 'CLOSED_AT', sort_order: 'DESC' } } });
    (j.orders || []).forEach(function (o) { (o.line_items || []).forEach(function (li) {
      var nm = String(li.name || '').toLowerCase(); if (!names[nm]) return;
      tot[names[nm]] = (tot[names[nm]] || 0) + (Number(li.quantity) || 0);
    }); });
    cursor = j.cursor; pages++;
  } while (cursor && pages < 12);
  var out = Object.keys(tot).map(function (n) { return { name: n, pours: Math.round(tot[n]) }; }).sort(function (a, b) { return b.pours - a.pours; }).slice(0, 40);
  try { cache.put('draftSales4w', JSON.stringify(out), 21600); } catch (e) { /* too big to cache: fine */ }
  return out;
}
/** Backstage's picks for this week's lists: [{supplier, beer, size, why}]. Saved per set of lists, so the screen opens fast. */
function boPicks_(force) {
  var lists = rlLatest_(), props = PropertiesService.getScriptProperties();
  if (!lists.length) return [];
  var sig = boWeekStart_().toISOString().slice(0, 10) + ':' + lists.map(function (l) { return l.msg; }).join(',');
  var saved = {}; try { saved = JSON.parse(props.getProperty('BEER_PICKS') || '{}'); } catch (e) { saved = {}; }
  if (!force && saved.sig === sig && Array.isArray(saved.picks)) return saved.picks.map(boPickClean_);
  var kegs = kegLoad_(), line = function (k) { return '- ' + k.beer + ' (' + (k.brewery || '?') + (k.style ? ', ' + k.style : '') + (k.city ? ', ' + k.city : '') + ')'; };
  var tap = kegs.filter(function (k) { return k.status === 'tap'; }), deck = kegs.filter(function (k) { return k.status === 'deck'; }), exp = kegs.filter(function (k) { return k.status === 'ordered'; });
  var sales = []; try { sales = draftSales_(); } catch (e) { sales = []; }
  var learn = []; var lsh = ss_().getSheetByName('Learnings');
  if (lsh && lsh.getLastRow() > 1) { var lr = lsh.getLastRow(), lf = Math.max(2, lr - 24); learn = lsh.getRange(lf, 1, lr - lf + 1, 3).getValues().map(function (r) { return '- ' + Utilities.formatDate(new Date(r[0]), 'America/New_York', 'yyyy-MM-dd') + ' ' + r[1] + ': ' + String(r[2]).slice(0, 300); }); }
  var info = boSupInfo_();
  var offer = lists.map(function (l) {
    var s = boSupFind_(info, l.supplier) || {};
    return '## ' + l.supplier + ' (list ' + l.received.slice(0, 10) + (l.minimum || s.minimum ? ', $' + (l.minimum || s.minimum) + ' minimum' : '') + (l.orderBy ? ', order by ' + l.orderBy : '') + ')\n' +
      l.kegs.slice(0, 60).map(function (k) { return '- ' + k.beer + ' | ' + k.brewery + ' | ' + (k.style || '') + ' | ' + k.size + ' | ' + (k.price ? '$' + k.price : 'no price'); }).join('\n');
  }).join('\n\n');
  var month = Utilities.formatDate(new Date(), 'America/New_York', 'MMMM');
  var f = geminiText_('You pick this week\'s draft beer order for Hunky Dory Raleigh, a record shop with a 12-tap bar in Raleigh, NC. It is ' + month + '.\n' +
    'ON TAP (' + tap.length + ' of 12):\n' + tap.map(line).join('\n') + '\n\nON DECK (full kegs waiting):\n' + (deck.map(line).join('\n') || '- none') +
    '\n\nALREADY ORDERED, NOT HERE YET:\n' + (exp.map(line).join('\n') || '- none') +
    '\n\nDRAFT POURS, LAST 4 WEEKS (Square):\n' + (sales.map(function (s) { return '- ' + s.name + ': ' + s.pours; }).join('\n') || '- not available') +
    '\n\nNOTES THE SHOP KEEPS (newest last):\n' + (learn.join('\n') || '- none') +
    '\n\nTHIS WEEK\'S REP LISTS:\n' + offer + '\n\n' +
    'Pick 3 to 5 kegs to order, ONLY beers listed in this week\'s rep lists, spelled exactly as listed. Rules: kegs usually last 2+ weeks, so aim to keep the on-deck line at about 3 to 5 kegs counting what is already ordered; ' +
    'if on deck plus ordered is already 5 or more, pick fewer (even 1 or 2). IPA and lager/pilsner must always be on tap or on deck: if either is missing, pick one first. ' +
    'Local NC breweries first; keep a variety of styles across the taps; favor proven sellers and styles that sell here; fit the season; never duplicate a beer on tap, on deck or already ordered. ' +
    'Mostly 1/6 bbl kegs; never a 1/2 bbl unless it is the shop\'s top seller. Keep each rep\'s order at or above its minimum if you pick from it, or say so in why. Keg deposits are never part of a price. ' +
    'Return ONLY JSON: {"picks":[{"supplier":string,"beer":string,"size":string,"why":string}]}. supplier exactly as the "## " heading; beer is only the beer name (the text before the first |); size as listed. why is one plain sentence under 90 characters with the evidence (sales, what is missing, season). No made-up numbers.');
  var picks = (f.picks || []).slice(0, 6).map(boPickClean_).filter(function (p) { return p.beer && p.supplier; });
  props.setProperty('BEER_PICKS', JSON.stringify({ sig: sig, at: new Date().toISOString(), picks: picks }));
  return picks;
}
/** Gemini sometimes returns the whole list line ("Beer | Brewery | Style | Size | $price") as the beer: keep the name, take the size from the line. */
function boPickClean_(p) {
  var parts = String((p && p.beer) || '').split('|').map(function (x) { return x.trim(); });
  return { supplier: clean_(p && p.supplier).slice(0, 80), beer: clean_(parts[0]).slice(0, 80), size: clean_((p && p.size) || parts[3] || '').slice(0, 20), why: clean_(p && p.why).slice(0, 120) };
}
/** Who may open the order screen and send orders: managers, plus the names in BEER_ORDER_WHO (default "Bell,Adam"). */
function boWho_() { return String(PropertiesService.getScriptProperties().getProperty('BEER_ORDER_WHO') || 'Bell,Adam').split(',').map(function (x) { return x.trim().toLowerCase(); }).filter(String); }
function boRequire_(who) { if (AUTH_ROLE_ !== 'manager' && boWho_().indexOf(String(who || '').trim().toLowerCase()) < 0) throw new Error('Only Bell and managers order beer'); }
/** Order day state for the Today row. Light: no reader calls. */
function beerOrderState_() {
  var w = boWeekLog_();
  return { can: true, day: boDay_(), today: boToday_(), done: w.done, sent: Object.keys(w.sent).length, lists: rlLatest_().length, test: !!PropertiesService.getScriptProperties().getProperty('BEER_ORDER_TEST_TO') };
}
/** The order screen: each rep's newest list with picks marked, terms, and whether it was ordered this week. */
function beerBoard_(req) {
  var lists = rlLatest_(), info = boSupInfo_(), w = boWeekLog_(), picks = [], note = '';
  try { picks = boPicks_(!!(req && req.refresh)); } catch (e) { note = 'Picks are not ready: ' + String(e.message || e).slice(0, 100); }
  var kegs = kegLoad_(), has = function (re) { return kegs.some(function (k) { return (k.status === 'tap' || k.status === 'deck' || k.status === 'ordered') && re.test(String(k.style || '') + ' ' + String(k.beer || '')); }); };
  var out = lists.map(function (l) {
    var s = boSupFind_(info, l.supplier) || {}, sk = pkKey_(l.supplier);
    var pk = picks.filter(function (p) { return pkSame_(p.supplier, l.supplier); });
    return { supplier: l.supplier, received: l.received, subject: l.subject, lists: l.lists || 1, to: s.to || '', rep: s.rep || '', minimum: l.minimum || s.minimum || 0,
      orderBy: l.orderBy || '', delivery: l.delivery || '', cadence: s.cadence || '', terms: s.terms || '', deposit: s.deposit || '', sent: w.sent[sk] || null,
      kegs: l.kegs.map(function (k, i) { var p = pk.filter(function (x) { return beerKey_(x.beer) === beerKey_(k.beer) && (!x.size || kSizeKey_(x.size) === kSizeKey_(k.size)); })[0];
        return { i: i, beer: k.beer, brewery: k.brewery, style: k.style, abv: k.abv, size: k.size, price: k.price, note: k.note, pick: !!p, why: p ? p.why : '' }; }) };
  });
  return { lists: out, done: w.done, day: boDay_(), today: boToday_(), note: note, test: !!PropertiesService.getScriptProperties().getProperty('BEER_ORDER_TEST_TO'),
    have: { onTap: kegs.filter(function (k) { return k.status === 'tap'; }).length, onDeck: kegs.filter(function (k) { return k.status === 'deck'; }).length,
      ordered: kegs.filter(function (k) { return k.status === 'ordered'; }).length, ipa: has(/ipa/i), lager: has(/lager|pils|helles|kolsch|kölsch/i) } };
}
/** The reorder screen: every rep on the Suppliers tab with its email, rep name and minimum, and this week's sends. */
function beerSups_() {
  var info = boSupInfo_(), w = boWeekLog_();
  return Object.keys(info).map(function (k) { var s = info[k];
    return { name: s.name, to: s.to, rep: s.rep, minimum: s.minimum || 0, cadence: s.cadence.slice(0, 120), sent: w.sent[pkKey_(s.name)] || null }; }).filter(function (s) { return s.to; });
}
function kSizeKey_(s) { var m = String(s || '').match(/1\s*\/\s*(6|4|2)/); if (m) return '1/' + m[1]; s = String(s || '').toLowerCase().replace(/\s+/g, ''); if (/^sixtel/.test(s)) return '1/6'; return s.replace(/(lt|ltr|liters?|litres?)$/, 'l'); }
/** Managers only. req: {supplier, kegs:[{beer, brewery, size, price, qty}], body, again, send}. Without send it returns the draft. */
function beerOrderMail_(req, who) {
  var props = PropertiesService.getScriptProperties(), test = String(props.getProperty('BEER_ORDER_TEST_TO') || '').trim();
  var info = boSupInfo_(), s = boSupFind_(info, clean_(req.supplier));
  if (!s) throw new Error('That rep is not in the Suppliers tab.');
  if (!EMAIL_RE_.test(s.to || '')) throw new Error('No email on file for ' + s.name + '.');
  var kegs = (req.kegs || []).slice(0, 12).map(function (k) { return { beer: clean_(k.beer).slice(0, 80), brewery: clean_(k.brewery).slice(0, 60), size: clean_(k.size).slice(0, 20) || '1/6 bbl',
    price: Number(k.price) > 0 ? Math.round(Number(k.price) * 100) / 100 : 0, qty: Math.max(1, Math.min(4, Math.round(Number(k.qty) || 1))) }; }).filter(function (k) { return k.beer; });
  if (!kegs.length) throw new Error('Tick at least one keg.');
  var n = kegs.reduce(function (a, k) { return a + k.qty; }, 0), subject = 'Hunky Dory Raleigh keg order';
  var lines = kegs.map(function (k) { return '- ' + k.qty + ' x ' + (k.brewery && pkKey_(k.brewery) !== pkKey_(s.name) ? k.brewery + ' ' : '') + k.beer + ', ' + k.size + (k.price ? ' ($' + k.price.toFixed(2).replace(/\.00$/, '') + ')' : ''); }).join('\n');
  var body = String(req.body || '').replace(/\r/g, '').trim().slice(0, 3000) ||
    'Hi ' + (s.rep || 'there') + ',\n\nWe\'d like to order ' + (n === 1 ? 'this keg' : 'these kegs') + ' for our next delivery:\n\n' + lines +
    '\n\nThanks!\n' + (clean_(who) || 'Hunky Dory') + '\nHunky Dory Raleigh\n1101 East Whitaker Mill Rd, Suite 114, Raleigh';
  var cc = test ? '' : String(props.getProperty('BEER_ORDER_CC') || RL.cc);
  var draft = { to: test || s.to, cc: cc, subject: subject, body: body, supplier: s.name, test: !!test };
  if (!req.send) return { ok: true, draft: draft };
  var prev = boWeekLog_().sent[pkKey_(s.name)];
  if (prev && !req.again && !test) return { ok: false, error: 'Already sent ' + s.name + ' an order this week (' + Utilities.formatDate(new Date(prev.ts), 'America/New_York', 'EEE h:mm a') + ' by ' + prev.who + ').', again: true };
  if (MailApp.getRemainingDailyQuota() < 1) throw new Error('Not enough email left for today');
  var opts = { name: 'Hunky Dory Raleigh' }; if (cc) opts.cc = cc;
  GmailApp.sendEmail(draft.to, subject + (test ? ' [TEST for ' + s.to + ']' : ''), body, opts);
  var added = [];
  if (!test) added = boApply_({ kegs: kegs.map(function (k) { return { beer: k.beer, brewery: k.brewery || s.name, size: k.size, qty: k.qty, cost: k.price, deposit: 0, note: '' }; }), cancel: [], delivery: '' },
    { name: s.name }, 'bo' + Utilities.getUuid().replace(/-/g, ''), new Date());
  bwClose_('screen');
  logEntry_({ task: 'beerorder', summary: (test ? 'TEST order email for ' : 'Ordered from ') + s.name + ': ' + kegs.map(function (k) { return k.qty + ' x ' + k.beer; }).join(', '),
    data: { supplier: s.name, to: draft.to, kegs: kegs, test: !!test, added: added } }, who);
  return { ok: true, sent: true, draft: draft, added: added };
}
/** Managers only. Bell is done ordering for this week (or skips it). undo puts the Today row back. */
function beerOrderDone_(req, who) {
  logEntry_({ task: 'beerorderdone', summary: req.undo ? 'Beer order reopened for this week' : req.skip ? 'Skipped the beer order this week' : 'Done ordering beer this week', data: { skip: !!req.skip, undo: !!req.undo } }, who);
  return boWeekLog_().done;
}

// ---------- Bell's weekly beer email (Adam, 12/26: "a reminder emailed to bell with a button to either approve, edit, or skip the automatic beer selections each week") ----------
// sendBeerWeekly() runs Tuesday morning (installBeerWeeklyTrigger). It suggests kegs the same way the Reorder beer screen does, keeps each rep at its minimum where it can,
// and emails Bell three buttons. Approve and Skip open a page with one more tap (mail scanners open links on their own); the link works for that week only and once.
// Edit opens Reorder beer in Backstage (PIN) with the same picks loaded. Properties: BEER_WEEKLY_TO (default BELL_DIGEST_TO, then the store inbox), BACKSTAGE_APP_URL.
var BW = { reg: [{ beer: 'Tropical Lightning', brewery: 'Wilmington' }, { beer: 'House Pilsner', brewery: 'Oaklyn Springs' }],
  exec: 'https://script.google.com/macros/s/AKfycbzlu0sZz66b8t60AaQrIfXmo_UgzG6ZApjbYo3lHthgni2bigzNPYmaro-_uH-qaRrNTA/exec',
  app: 'https://adamhajnos.github.io/hd-receiving/v2/', preview: 'https://adamhajnos.github.io/hd-receiving/v2-preview/' };
function esc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function bwK_(s) { return String(s || '').toLowerCase().replace(/&/g, 'and').replace(/\(.*?\)/g, ' ').replace(/\b(brewing|brewery|brewers|beer|company|co|inc|the|ipa)\b/g, ' ').replace(/[^a-z0-9]/g, ''); }
function bwSame_(a, b) { a = bwK_(a); b = bwK_(b); return !!a && !!b && (a === b || a.indexOf(b) === 0 || b.indexOf(a) === 0); }
function bwHazy_(s) { return /haz|new england|neipa|juic/i.test(String(s || '')); }
function bwWeek_() { return Utilities.formatDate(boWeekStart_(), 'America/New_York', 'yyyy-MM-dd'); }
function bwMoney_(n) { return '$' + (Math.round(Number(n || 0) * 100) / 100).toFixed(2).replace(/\.00$/, ''); }
/** This week's suggested kegs, grouped by rep: [{sup, to, rep, minimum, kegs:[{beer, brewery, size, price, qty, why}], tot, low}]. */
function bwSuggest_() {
  var kegs = kegLoad_(), lists = rlLatest_(), info = boSupInfo_(), sups = Object.keys(info).map(function (k) { return info[k]; }), picks = [];
  try { picks = boPicks_(false); } catch (e) { picks = []; }
  var recent = kegs.slice().reverse();
  var supFor = function (brew, own) {
    if (own) return own;
    var hit = lists.filter(function (l) { return l.kegs.some(function (k) { return bwSame_(k.brewery, brew); }); })[0]; if (hit) return hit.supplier;
    var s = sups.filter(function (x) { return bwSame_(x.name, brew); })[0]; if (s) return s.name;
    var l = lists.filter(function (x) { return bwSame_(x.supplier, brew); })[0]; return l ? l.supplier : '';
  };
  var offer = function (beer, brew, size) {
    for (var i = 0; i < lists.length; i++) for (var j = 0; j < lists[i].kegs.length; j++) { var k = lists[i].kegs[j];
      if (bwSame_(k.beer, beer) && (!brew || !k.brewery || bwSame_(k.brewery, brew)) && kSizeKey_(k.size) === kSizeKey_(size)) return { sup: lists[i].supplier, price: Number(k.price) || 0, size: k.size, style: k.style }; }
    return null;
  };
  var coming = function (beer, brew) { return kegs.some(function (k) { return (k.status === 'deck' || k.status === 'ordered') && bwSame_(k.beer, beer) && bwSame_(k.brewery, brew); }); };
  var onTap = function (beer, brew) { return kegs.some(function (k) { return k.status === 'tap' && bwSame_(k.beer, beer) && bwSame_(k.brewery, brew); }); };
  var minOf = function (sup) { var s = boSupFind_(info, sup), l = lists.filter(function (x) { return pkSame_(x.supplier, sup); })[0]; return (l && l.minimum) || (s && s.minimum) || 0; };
  var item = function (beer, brew, size, cost, own, why) { var off = offer(beer, brew, size), sup = supFor(brew, own) || (off && off.sup) || '';
    var last = recent.filter(function (x) { return Number(x.cost) > 0 && bwSame_(x.beer, beer) && bwSame_(x.brewery, brew) && kSizeKey_(x.size) === kSizeKey_(size); })[0];
    return { beer: beer, brewery: brew, size: /1\s*\/\s*[246]/.test(String(size)) ? kSizeKey_(size) + ' bbl' : String(size || '1/6 bbl'), price: (off && off.price) || Number(cost) || (last ? Number(last.cost) : 0), sup: sup, off: !!off, qty: 1, why: why }; };
  var out = [];
  BW.reg.forEach(function (r) {
    var k = recent.filter(function (x) { return bwSame_(x.beer, r.beer) && bwSame_(x.brewery, r.brewery); })[0];
    var beer = k ? k.beer : r.beer, brew = k ? k.brewery : r.brewery; if (coming(beer, brew)) return;
    var it = item(beer, brew, (k && k.size) || '1/6', k ? k.cost : 0, k && k.supplier, 'Always on tap, none on deck'); if (it.sup) out.push(it);
  });
  var anyHazy = kegs.some(function (k) { return (k.status === 'deck' || k.status === 'ordered') && (bwHazy_(k.style) || bwHazy_(k.beer)); });
  var C = [];
  if (!anyHazy) {
    picks.forEach(function (p) { var l = lists.filter(function (x) { return pkSame_(x.supplier, p.supplier); })[0], k = l && l.kegs.filter(function (x) { return beerKey_(x.beer) === beerKey_(p.beer); })[0];
      if (k && bwHazy_(k.style)) C.push(item(k.beer, k.brewery, k.size, k.price, l.supplier, 'Hazy IPA, Backstage pick')); });
    recent.filter(function (k) { return bwHazy_(k.style) || bwHazy_(k.beer); }).forEach(function (k) { C.push(item(k.beer, k.brewery, k.size, k.cost, k.supplier, 'Hazy IPA we have bought before')); });
    C = C.filter(function (i) { return i.sup && i.off && !onTap(i.beer, i.brewery) && !coming(i.beer, i.brewery); });
    // a hazy IPA that keeps its rep at the minimum (with what else goes to that rep) comes first
    var fits = function (i) { var m = minOf(i.sup); if (!m) return true; var t = out.filter(function (o) { return pkSame_(o.sup, i.sup); }).reduce(function (a, o) { return a + o.price * o.qty; }, 0); return t + (i.price || 0) >= m; };
    var h = C.filter(fits)[0] || C[0]; if (h) out.push(h);
  }
  // group by rep, then lift any rep under its minimum: a Backstage pick from that rep, a beer we bought before that is on its list, else one more of the same keg
  var by = {}; out.forEach(function (i) { var k = pkKey_(i.sup); (by[k] = by[k] || { sup: i.sup, kegs: [] }).kegs.push(i); });
  return Object.keys(by).map(function (k) {
    var o = by[k], s = boSupFind_(info, o.sup) || {}, m = minOf(o.sup), tot = function () { return o.kegs.reduce(function (a, x) { return a + (x.price || 0) * x.qty; }, 0); };
    var l = lists.filter(function (x) { return pkSame_(x.supplier, o.sup); })[0], have = function (b) { return o.kegs.some(function (x) { return bwSame_(x.beer, b.beer); }); };
    if (m && tot() < m && l) {
      var extra = picks.filter(function (p) { return pkSame_(p.supplier, o.sup); }).map(function (p) { return l.kegs.filter(function (x) { return beerKey_(x.beer) === beerKey_(p.beer); })[0]; }).filter(Boolean)
        .concat(recent.map(function (r) { return l.kegs.filter(function (x) { return bwSame_(x.beer, r.beer) && kSizeKey_(x.size) === kSizeKey_(r.size); })[0]; }).filter(Boolean))
        .filter(function (x) { return Number(x.price) > 0 && !have(x) && !onTap(x.beer, x.brewery) && !coming(x.beer, x.brewery) && !/1\s*\/\s*2/.test(String(x.size)); });
      if (extra[0]) o.kegs.push(item(extra[0].beer, extra[0].brewery, extra[0].size, extra[0].price, o.sup, 'Added to reach the ' + bwMoney_(m) + ' minimum'));
      else if (o.kegs.length === 1 && o.kegs[0].price && o.kegs[0].price * 2 >= m) { o.kegs[0].qty = 2; o.kegs[0].why += '; 2 kegs to reach the ' + bwMoney_(m) + ' minimum'; }
    }
    return { sup: s.name || o.sup, to: s.to || '', rep: s.rep || '', minimum: m, kegs: o.kegs.map(function (x) { return { beer: x.beer, brewery: x.brewery, size: x.size, price: x.price, qty: x.qty, why: x.why }; }), tot: tot(), low: !!(m && tot() < m) };
  });
}
function bwGet_() { var r = {}; try { r = JSON.parse(PropertiesService.getScriptProperties().getProperty('BEER_WEEKLY') || '{}'); } catch (e) { r = {}; } return r; }
function bwPut_(r) { PropertiesService.getScriptProperties().setProperty('BEER_WEEKLY', JSON.stringify(r)); }
/** For the Reorder beer screen: this week's suggestions (the emailed ones while that email is still open). */
function beerWeekly_() {
  var r = bwGet_(), wk = bwWeek_();
  if (r.wk === wk && r.status === 'pending' && !r.test) return { wk: wk, status: 'pending', token: r.token.slice(0, 8), orders: r.orders };
  return { wk: wk, status: r.wk === wk ? r.status : '', orders: bwSuggest_() };
}
/** The Reorder beer screen sent orders itself: the emailed Approve and Skip links stop working. */
function bwClose_(how) { var r = bwGet_(); if (r.wk === bwWeek_() && r.status === 'pending') { r.status = how; r.doneAt = new Date().toISOString(); bwPut_(r); } }
/** Weekly (trigger) or by hand. opts: {to, test, app}. Sends nothing when this week's order is already done, sent or skipped. */
function sendBeerWeekly(opts) {
  opts = opts && typeof opts === 'object' && !opts.triggerUid ? opts : {};
  var props = PropertiesService.getScriptProperties(), wk = bwWeek_(), r = bwGet_(), w = boWeekLog_();
  if (!opts.test && (w.done || Object.keys(w.sent).length || (r.wk === wk && r.status !== 'pending'))) return 'This week is already ordered or skipped. No email sent.';
  var orders = bwSuggest_(), token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  bwPut_({ wk: wk, token: token, status: 'pending', at: new Date().toISOString(), orders: orders, test: !!opts.test });
  var to = opts.to || props.getProperty('BEER_WEEKLY_TO') || props.getProperty('BELL_DIGEST_TO') || 'hunkydoryraleigh@gmail.com';
  var app = (opts.app || props.getProperty('BACKSTAGE_APP_URL') || BW.app) + '?go=reorder';
  var link = function (a) { return BW.exec + '?bw=' + a + '&t=' + token; };
  var n = orders.reduce(function (a, o) { return a + o.kegs.reduce(function (b, k) { return b + k.qty; }, 0); }, 0);
  var btn = function (href, label, bg, fg) { return '<a href="' + href + '" style="display:inline-block;margin:0 8px 10px 0;padding:14px 22px;border-radius:12px;background:' + bg + ';color:' + fg + ';font-weight:800;font-size:17px;text-decoration:none;border:2px solid #141414">' + label + '</a>'; };
  var testNote = props.getProperty('BEER_ORDER_TEST_TO') ? '<p style="background:#FFF1E8;border-radius:10px;padding:10px 12px;font-size:14px">TEST MODE: approving sends the order emails to the test inbox only, never to the reps.</p>' : '';
  var rows = orders.map(function (o) {
    return '<tr><td colspan="3" style="padding:16px 0 6px;font-weight:800;font-size:16px">' + esc_(o.sup) + (o.rep ? ' <span style="font-weight:400;color:#6B6B66">(' + esc_(o.rep) + ')</span>' : '') + '</td></tr>' +
      o.kegs.map(function (k) { return '<tr><td style="padding:6px 0;border-top:1px solid #E6E4DE">' + k.qty + ' x <b>' + esc_(k.beer) + '</b><br><span style="color:#6B6B66;font-size:13px">' + esc_([k.brewery, k.size, k.why].filter(String).join(' · ')) + '</span></td><td></td><td style="padding:6px 0;border-top:1px solid #E6E4DE;text-align:right;white-space:nowrap">' + (k.price ? bwMoney_(k.price * k.qty) : 'price not listed') + '</td></tr>'; }).join('') +
      '<tr><td style="padding:4px 0;color:#6B6B66;font-size:14px">' + (o.minimum ? bwMoney_(o.minimum) + ' minimum' : 'No minimum on file') + '</td><td></td><td style="padding:4px 0;text-align:right;font-weight:800">' + bwMoney_(o.tot) + '</td></tr>' +
      (o.low ? '<tr><td colspan="3" style="color:#B3261E;font-weight:700;font-size:14px;padding:0 0 6px">Under ' + esc_(o.sup) + '\'s ' + bwMoney_(o.minimum) + ' minimum. Tap Edit to add a keg, or the rep may not deliver.</td></tr>' : '');
  }).join('');
  var html = '<div style="font-family:-apple-system,Helvetica,Arial,sans-serif;color:#141414;max-width:560px">' + testNote +
    '<p style="font-size:17px">Hi Bell, here is this week\'s beer order from Backstage' + (n ? ': ' + n + ' keg' + (n === 1 ? '' : 's') + ' from ' + orders.length + ' rep' + (orders.length === 1 ? '' : 's') + '.' : '. Nothing needs reordering this week.') + '</p>' +
    (n ? '<table style="width:100%;border-collapse:collapse;font-size:15px">' + rows + '</table>' : '') +
    '<p style="margin:22px 0 4px">' + (n ? btn(link('approve'), 'Approve', '#FF6A1F', '#141414') : '') + btn(app, 'Edit', '#FFFFFF', '#141414') + btn(link('skip'), 'Skip this week', '#FFFFFF', '#141414') + '</p>' +
    '<p style="font-size:13px;color:#6B6B66">Approve shows the order once more, then one tap emails each rep. Edit opens Reorder beer in Backstage. Skip orders nothing this week. These links work this week only.</p></div>';
  var plain = 'This week\'s beer order from Backstage:\n\n' + orders.map(function (o) { return o.sup + (o.low ? ' (UNDER the ' + bwMoney_(o.minimum) + ' minimum)' : '') + ':\n' + o.kegs.map(function (k) { return '- ' + k.qty + ' x ' + k.beer + ', ' + k.size + (k.price ? ', ' + bwMoney_(k.price * k.qty) : ''); }).join('\n'); }).join('\n\n') +
    '\n\nApprove: ' + link('approve') + '\nEdit: ' + app + '\nSkip this week: ' + link('skip');
  GmailApp.sendEmail(to, (opts.test ? '[TEST] ' : '') + 'Beer order for this week: approve, edit or skip', plain, { htmlBody: html, name: 'HD Backstage' });
  try { logEntry_({ task: 'beerweekly', summary: (opts.test ? 'TEST weekly beer email to ' : 'Weekly beer email to ') + to + ': ' + n + ' kegs', data: { to: to, orders: orders.map(function (o) { return { sup: o.sup, n: o.kegs.length, tot: o.tot, low: o.low }; }) } }, 'Backstage'); } catch (e) { /* the email went; the log line is optional */ }
  return 'Sent to ' + to + ': ' + n + ' kegs from ' + orders.length + ' reps.';
}
/** Test: emails this week's suggestion to the store test inbox (BEER_ORDER_TEST_TO). Edit opens the preview. Nothing goes to Bell or a rep. */
function testBeerWeekly() {
  var to = PropertiesService.getScriptProperties().getProperty('BEER_ORDER_TEST_TO');
  if (!to) throw new Error('Set BEER_ORDER_TEST_TO first');
  Logger.log(sendBeerWeekly({ to: to, test: true, app: BW.preview }));
}
/** Run from the editor: the emailed Approve and Skip links stop working (for test emails). */
function expireBeerWeekly() { var r = bwGet_(); if (r.token) { r.status = 'expired'; r.doneAt = new Date().toISOString(); bwPut_(r); } Logger.log('Weekly email links expired.'); }
/** Run once from the editor: Bell's email every Tuesday at about 9 AM. */
function installBeerWeeklyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'sendBeerWeekly') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendBeerWeekly').timeBased().onWeekDay(ScriptApp.WeekDay.TUESDAY).atHour(9).create();
}
function bwPage_(title, body, act, token, label) {
  var btn = act ? '<button id="go" style="display:block;width:100%;padding:18px;border:0;border-radius:14px;background:' + (act === 'approve' ? '#FF6A1F' : '#141414') + ';color:' + (act === 'approve' ? '#141414' : '#fff') + ';font-weight:800;font-size:20px;cursor:pointer">' + label + '</button>' +
    '<p id="msg" style="font-size:16px;margin:14px 0 0"></p><script>document.getElementById("go").onclick=function(){var b=this;b.disabled=true;b.textContent="Working…";' +
    'google.script.run.withSuccessHandler(function(r){b.style.display="none";document.getElementById("msg").innerHTML=r}).withFailureHandler(function(e){b.disabled=false;b.textContent=' + JSON.stringify(label) + ';document.getElementById("msg").textContent="Didn’t go through: "+(e&&e.message||e)}).bwAct(' + JSON.stringify(token) + ',' + JSON.stringify(act) + ')}</script>' : '';
  var h = '<div style="font-family:-apple-system,Helvetica,Arial,sans-serif;background:#F6F6F5;color:#141414;min-height:100vh;padding:6vh 16px"><div style="max-width:520px;margin:0 auto;background:#fff;border-radius:16px;padding:24px;box-shadow:0 2px 10px rgba(0,0,0,.08)">' +
    '<div style="font-weight:800;font-size:13px;letter-spacing:.08em;color:#FF6A1F">HD BACKSTAGE · BEER ORDER</div><h1 style="font-size:24px;margin:8px 0 12px">' + title + '</h1>' + body + btn + '</div></div>';
  return HtmlService.createHtmlOutput(h).setTitle('Beer order').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function bwCheck_(t) {
  var r = bwGet_();
  if (!t || !r.token || String(t) !== r.token) return { err: ['This link doesn’t work', 'It may be from an older email. Open Reorder beer in Backstage.'] };
  if (r.wk !== bwWeek_()) return { err: ['This link has expired', 'It was for an earlier week. Open Reorder beer in Backstage.'] };
  if (r.status === 'expired') return { err: ['This link has expired', 'It was from a test email. Open Reorder beer in Backstage.'] };
  if (r.test && !PropertiesService.getScriptProperties().getProperty('BEER_ORDER_TEST_TO')) return { err: ['This link has expired', 'It was from a test email, and tests are over. Open Reorder beer in Backstage.'] };
  if (r.status !== 'pending') return { err: ['Already taken care of', r.status === 'skipped' ? 'This week was skipped.' : 'This week\'s order went out' + (r.status === 'sent' ? ' from this email.' : ' from Backstage.')] };
  return { r: r };
}
/** doGet ?bw=approve|skip&t=… : shows the order and one button; nothing happens until the button is tapped. */
function bwGetPage_(q) {
  var c = bwCheck_(q.t); if (c.err) return bwPage_(c.err[0], '<p style="font-size:17px">' + c.err[1] + '</p>');
  var O = c.r.orders || [], test = !!PropertiesService.getScriptProperties().getProperty('BEER_ORDER_TEST_TO');
  if (q.bw === 'skip') return bwPage_('Skip this week?', '<p style="font-size:17px;margin:0 0 20px">No kegs get ordered this week. You can still order from Reorder beer in Backstage later.</p>', 'skip', c.r.token, 'Skip this week');
  var list = O.map(function (o) { return '<p style="margin:14px 0 4px;font-weight:800">' + esc_(o.sup) + ' <span style="font-weight:400;color:#6B6B66">· ' + bwMoney_(o.tot) + '</span></p>' +
    o.kegs.map(function (k) { return '<div style="font-size:15px;padding:3px 0">' + k.qty + ' x ' + esc_(k.beer) + ' <span style="color:#6B6B66">' + esc_(k.size) + '</span></div>'; }).join('') +
    (o.low ? '<p style="color:#B3261E;font-weight:700;font-size:14px;margin:4px 0">Under the ' + bwMoney_(o.minimum) + ' minimum.</p>' : ''); }).join('');
  return bwPage_('Send ' + O.length + ' order' + (O.length === 1 ? '' : 's') + '?', (test ? '<p style="background:#FFF1E8;border-radius:10px;padding:10px 12px;font-size:14px">TEST MODE: these go to the test inbox only.</p>' : '') + list +
    '<p style="font-size:15px;color:#6B6B66;margin:16px 0 20px">Each rep gets one email from the store inbox.</p>', 'approve', c.r.token, 'Send ' + O.length + ' order' + (O.length === 1 ? '' : 's'));
}
/** Called by the page's button. Public on purpose (google.script.run); the week's token is the key. */
function bwAct(t, act) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var c = bwCheck_(t); if (c.err) return esc_(c.err[0] + '. ' + c.err[1]);
    var r = c.r, who = 'Bell (weekly email)';
    if (act === 'skip') { beerOrderDone_({ skip: true }, who); r.status = 'skipped'; r.doneAt = new Date().toISOString(); bwPut_(r); return '<b>Skipped.</b> Nothing gets ordered this week.'; }
    if (act !== 'approve') return 'Unknown step.';
    r.status = 'sending'; bwPut_(r);
    var ok = [], bad = [];
    (r.orders || []).forEach(function (o) {
      try { var j = beerOrderMail_({ supplier: o.sup, kegs: o.kegs, send: true }, who); if (j.ok) ok.push(o.sup); else bad.push(o.sup + ': ' + j.error); }
      catch (e) { bad.push(o.sup + ': ' + String(e.message || e)); }
    });
    r.status = 'sent'; r.doneAt = new Date().toISOString(); r.result = { ok: ok, bad: bad }; bwPut_(r);
    return (ok.length ? '<b>Sent</b> to ' + esc_(ok.join(', ')) + '.' : '<b>Nothing sent.</b>') + (bad.length ? '<br>Not sent: ' + esc_(bad.join('; ')) + '. Open Reorder beer in Backstage to finish.' : '');
  } finally { lock.releaseLock(); }
}

/** Prompt for drink (cans) or snack delivery invoices. Returns {supplier, invoice, items:[{product,brand,type,qty,unit}]}. */
function itemsPrompt_(mode) {
  var snacks = mode === 'snacks';
  return 'This is a photo of a delivery invoice for ' + (snacks ? 'snacks (chips, candy, jerky and similar)' : 'drinks (beer cans, HEMP drinks, soda, water and similar)') + '. Return ONLY JSON: ' +
    '{"supplier":string,"invoice":string,"items":[{"product":string,"brand":string,"type":' + (snacks ? '"Chips"|"Candy"|"Jerky"|"Other"' : '"Beer"|"HEMP"|"Soda"|"Water"|"Other"') + ',"qty":number,"unit":' + (snacks ? '"Cases"|"Boxes"' : '"Cases"|"Packs"') + '}]}. ' +
    'One entry per product line being delivered. Skip lines that are crossed out or struck through, and skip deposits, fees, taxes, discounts, empties and totals. ' +
    'qty is how many cases or packs were shipped (the quantity column, not the price). product is the product name without the pack size. brand is the maker or brewery when the line shows one, otherwise an empty string. ' +
    'unit is "Cases" for case lines' + (snacks ? ' and "Boxes" for box lines.' : ' and "Packs" for 4-pack, 6-pack or similar lines.');
}

/* ---------- First login: a new person signs in with a starting PIN, then picks their own ----------
 * The starting PINs are NOT in this code. They live in the store account: Project Settings > Script properties,
 * START_PIN_STAFF and START_PIN_MANAGER. Only turnOnStartingPins() writes those two, after checking them.
 * New person: a row in the Staff tab with the PIN left empty (Role = manager for a manager). Forgotten PIN: empty that cell.
 * A starting PIN never signs in. The app asks who you are (only names with an empty PIN, staff or managers to match) and has you choose your own.
 * A starting PIN is refused as anyone's own PIN, and so is a PIN another person already uses.
 * RETIRED_START_PINS (same place) remembers starting PINs that were replaced: they never sign in and can't be picked again. */
function startPins_() {
  var p = PropertiesService.getScriptProperties(), out = {};
  [['START_PIN_STAFF', 'staff'], ['START_PIN_MANAGER', 'manager']].forEach(function (x) {
    var v = String(p.getProperty(x[0]) || '').trim();
    if (/^\d{4}$/.test(v)) out[v] = x[1];
  });
  return out;
}
function retiredPins_() { return String(PropertiesService.getScriptProperties().getProperty('RETIRED_START_PINS') || '').split(',').filter(String); }
function staffRows_(sh) {
  var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues() : [];
  return rows.map(function (r, i) {
    return { row: i + 2, name: String(r[0]).trim(), pin: String(r[1]).trim(), role: String(r[2] || '').trim().toLowerCase() === 'manager' ? 'manager' : 'staff' };
  }).filter(function (r) { return r.name; });
}
function firstLogin_(req) {
  var p = String(req.pin == null ? '' : req.pin).trim(), starts = startPins_(), kind = starts[p];
  if (!kind) return null;
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= 8) throw new Error('Too many tries, wait a minute');
  var sh = ss_().getSheetByName('Staff');
  if (!sh) throw new Error('Run setup() first');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var rows = staffRows_(sh);
    // an empty PIN, or a starting PIN typed into the cell by hand, both mean "hasn't picked one yet"
    var gone = retiredPins_(), pending = rows.filter(function (r) { return r.role === kind && (!r.pin || r.pin === p || gone.indexOf(r.pin) >= 0); });
    if (!pending.length) return null; // nobody is waiting: falls through to "Wrong PIN"
    if (req.action === 'login') return { ok: true, first: true, role: kind, names: pending.map(function (x) { return x.name; }) };
    // setpin: { pin: starting PIN, name, newpin }
    var name = String(req.name || '').trim(), np = String(req.newpin == null ? '' : req.newpin).trim(), me = null;
    pending.forEach(function (x) { if (x.name === name) me = x; });
    if (!me) { cache.put('fails', String(fails + 1), 300); throw new Error('Wrong PIN'); }
    if (!/^\d{4}$/.test(np)) throw new Error('Pick a 4-digit PIN');
    if (starts[np] || gone.indexOf(np) >= 0) throw new Error('Pick a PIN that is not the starting PIN');
    if (rows.some(function (r) { return r.row !== me.row && r.pin === np; })) throw new Error('Someone already uses that PIN. Pick another.');
    var cell = sh.getRange(me.row, 2);
    cell.setNumberFormat('@'); cell.setValue(np);
    return { ok: true, name: me.name, role: me.role };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Run from the editor to set or change the starting PINs. First add two Script properties (Project Settings):
 * NEW_START_PIN_STAFF and NEW_START_PIN_MANAGER, two different 4-digit PINs that weren't starting PINs before.
 * It checks them, empties the PIN of anyone still on a replaced starting PIN, saves the new ones and removes the two NEW_ properties.
 * Everyone who already has their own PIN keeps it. The log never shows a PIN. If anything is wrong it changes nothing.
 */
function turnOnStartingPins() {
  var props = PropertiesService.getScriptProperties(), get = function (k) { return String(props.getProperty(k) || '').trim(); };
  var s = get('NEW_START_PIN_STAFF'), m = get('NEW_START_PIN_MANAGER');
  if (!/^\d{4}$/.test(s) || !/^\d{4}$/.test(m)) throw new Error('Nothing changed. Add NEW_START_PIN_STAFF and NEW_START_PIN_MANAGER first, 4 digits each.');
  if (s === m) throw new Error('Nothing changed. The two starting PINs have to be different.');
  var old = retiredPins_().concat(Object.keys(startPins_()));
  if (old.indexOf(s) >= 0 || old.indexOf(m) >= 0) throw new Error('Nothing changed. Pick new PINs, not one that was a starting PIN before.');
  var sh = ss_().getSheetByName('Staff'), lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var rows = staffRows_(sh);
    if (rows.some(function (r) { return r.pin === s || r.pin === m; })) throw new Error('Nothing changed. Someone already uses one of those as their own PIN. Pick another.');
    var reset = rows.filter(function (r) { return r.pin && old.indexOf(r.pin) >= 0; });
    reset.forEach(function (r) { sh.getRange(r.row, 2).setValue(''); });
    props.setProperty('RETIRED_START_PINS', old.join(','));
    props.setProperty('START_PIN_STAFF', s); props.setProperty('START_PIN_MANAGER', m);
    props.deleteProperty('NEW_START_PIN_STAFF'); props.deleteProperty('NEW_START_PIN_MANAGER');
    var waiting = rows.filter(function (r) { return !r.pin || reset.indexOf(r) >= 0; }).map(function (r) { return r.name; });
    Logger.log('Done. New starting PINs are on. ' + (rows.length - waiting.length) + ' people keep their own PIN. Waiting to pick one: ' + (waiting.join(', ') || 'nobody') + '.');
    return { kept: rows.length - waiting.length, waiting: waiting };
  } finally {
    lock.releaseLock();
  }
}

/** Returns the staff name for a PIN, or throws. Locks guessing after 8 misses in 5 minutes. */
var AUTH_ROLE_ = 'staff';
function authenticate_(pin) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= 8) throw new Error('Too many tries, wait a minute');
  var p = String(pin == null ? '' : pin).trim();
  var sh = ss_().getSheetByName('Staff');
  if (!sh) throw new Error('Run setup() first');
  if (p && !startPins_()[p] && retiredPins_().indexOf(p) < 0) { // a starting PIN, now or before, never signs in, even if it is in someone's row
    var rows = staffRows_(sh);
    for (var i = 0; i < rows.length; i++) if (rows[i].pin === p) { AUTH_ROLE_ = rows[i].role; return rows[i].name; }
  }
  cache.put('fails', String(fails + 1), 300);
  throw new Error('Wrong PIN');
}

/** The running Trove list: one row per record in the "Trove" tab. Rows without a Code get a new random one (trNewCodes_). */
function troveItems_() {
  var sh = sheet_(ss_(), 'Trove');
  if (sh.getLastRow() < 2) return [];
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sh.getRange(1, 6, 1, 4).setValues([['Code', 'Genre', 'Status', 'Listed']]).setFontWeight('bold');
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    var blank = rows.filter(function (r) { return (r[0] || r[1]) && !r[5]; });
    if (blank.length) { var fresh = trNewCodes_(ss_(), blank.length); blank.forEach(function (r, i) { r[5] = fresh[i]; }); }
    if (blank.length) sh.getRange(2, 6, rows.length, 1).setValues(rows.map(function (r) { return [r[5]]; }));
    return rows.filter(function (r) { return r[0] || r[1]; })
      .map(function (r) { return { code: String(r[5]), artist: String(r[0]), title: String(r[1]), location: String(r[2]), price: r[3], cover: r[4] === 'none' ? '' : String(r[4]), genre: String(r[6] || ''), status: String(r[7] || ''), listed: String(r[8] || '') }; });
  } finally {
    lock.releaseLock();
  }
}
/** n random letters and digits. No 0 O 1 I L, no vowels. Starts with a letter when lead is true. */
function randCode_(n, lead) {
  var A = '23456789BCDFGHJKMNPQRSTVWXYZ', s = '';
  while (s.length < n) {
    var h = Utilities.getUuid().replace(/-/g, '');
    for (var i = 0; i < 32 && s.length < n; i += 2) {
      if (i === 12 || i === 16) continue; // these two bytes of a UUID are partly fixed
      var b = parseInt(h.substr(i, 2), 16), c = A.charAt(b % 28);
      if (b < 252 && !(lead && !s && /\d/.test(c))) s += c;
    }
  }
  return s;
}
/** Which of these SKUs Square already has (archived items included): {sku: true}. */
function sqSkusTaken_(skus) {
  var hit = {};
  for (var i = 0; i < skus.length; i += 50) {
    var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], query: { set_query: { attribute_name: 'sku', attribute_values: skus.slice(i, i + 50) } } });
    (res.objects || []).forEach(function (o) { if (!o.is_deleted) hit[o.item_variation_data.sku] = true; });
  }
  return hit;
}
/** n new Trove codes: TT- and 4 random letters and digits (Adam, Dec 26). Never one the Trove, its deleted list, the sync tab or Square has or had. Codes already on records stay. Call inside the lock. */
function trNewCodes_(ss, n) {
  var taken = {}, out = [], live = !!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN');
  [['Trove', 6], ['Trove Deleted', 8], ['TroveSync', 1]].forEach(function (t) {
    var sh = ss.getSheetByName(t[0]);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, t[1], sh.getLastRow() - 1, 1).getValues().forEach(function (r) { taken[String(r[0]).trim().toUpperCase()] = true; });
  });
  while (out.length < n) {
    var batch = [];
    while (out.length + batch.length < n) {
      var c = 'TT-' + randCode_(4, true); // a letter first, so it never looks like an old TT-0001 number
      if (!taken[c]) { taken[c] = true; batch.push(c); }
    }
    var hit = {};
    if (live) try { hit = sqSkusTaken_(batch); } catch (e) { /* Square down: the sheet checks still hold */ }
    batch.forEach(function (c) { if (!hit[c]) out.push(c); });
  }
  return out;
}

/** Adds a Trove record with a new random code. Call inside the lock. Returns the code. */
function addTrove_(ss, d) {
  var sh = sheet_(ss, 'Trove');
  var code = trNewCodes_(ss, 1)[0];
  var row = [clean_(d.artist), clean_(d.album), clean_(d.location), Number(d.price) || '', '', code, clean_(d.genre), clean_(d.status) || 'Active', clean_(d.listed)];
  // New records go at the end of their own section (the sheet's row order is the shelf order), not the bottom of the sheet.
  var last = -1, loc = clean_(d.location);
  if (loc && sh.getLastRow() > 1) sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues().forEach(function (r, i) { if (String(r[0]).trim() === loc) last = i + 2; });
  if (last > 0) { sh.insertRowAfter(last); sh.getRange(last + 1, 1, 1, row.length).setValues([row]); }
  else sh.appendRow(row);
  return code;
}

/**
 * Fills the "Cover URL" column for any Trove row that has none, using the free
 * iTunes Search API. Rows with no match are marked "none" so they are not retried.
 * Safe to re-run: it stops before Apps Script's 6-minute limit and picks up the rest next time.
 * Clear a cell to retry it, or paste a better URL by hand.
 */
function fillCovers() {
  var sh = sheet_(ss_(), 'Trove');
  var last = sh.getLastRow();
  if (last < 2) return;
  var rows = sh.getRange(2, 1, last - 1, 5).getValues();
  var start = Date.now();
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][4] || !(rows[i][0] || rows[i][1])) continue;
    if (Date.now() - start > 4.5 * 60 * 1000) break;
    sh.getRange(i + 2, 5).setValue(lookupCover_(String(rows[i][0]), String(rows[i][1])) || 'none');
    Utilities.sleep(3000); // stay under iTunes' rate limit
  }
}

function lookupCover_(artist, title) {
  try {
    var url = 'https://itunes.apple.com/search?media=music&entity=album&limit=5&term=' + encodeURIComponent(artist + ' ' + title);
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return '';
    var hits = JSON.parse(res.getContentText()).results || [];
    var a = artist.toLowerCase();
    var best = hits.filter(function (h) { return String(h.artistName).toLowerCase().indexOf(a) >= 0; })[0] || hits[0];
    return best && best.artworkUrl100 ? best.artworkUrl100.replace('100x100bb', '300x300bb') : '';
  } catch (e) {
    return '';
  }
}

/** Run once: checks for new covers every hour (a no-op when none are missing). */
function installCoverTrigger() {
  ScriptApp.newTrigger('fillCovers').timeBased().everyHours(1).create();
}

function logEntry_(req, who) {
  who = clean_(who);
  var task = clean_(req.task), summary = clean_(req.summary);
  var d = req.data || {};
  if (['opening', 'closing', 'cash', 'dropoff', 'request', 'note', 'issue', 'record', 'receive',
       'reqstatus', 'dropstatus', 'feature', 'supplies', 'keg', 'kegrecv', 'stockrecv', 'beerreq', 'noteclear', 'pickupmail', 'beerorder', 'beerorderdone', 'expscan', 'beerweekly'].indexOf(task) < 0) throw new Error('Unknown task');
  if (!who) throw new Error('Missing name');

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  var result = {};
  try {
    var ss = ss_();
    var now = new Date();
    var tz = ss.getSpreadsheetTimeZone();
    var date = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    // A retry after a dropped connection must not log a received invoice twice: skip it if this request id is already in the recent Log.
    if (d.rid && (task === 'kegrecv' || task === 'stockrecv')) {
      var lg = sheet_(ss, 'Log'), ln = lg.getLastRow();
      if (ln > 1) {
        var from = Math.max(2, ln - 79), recent = lg.getRange(from, 6, ln - from + 1, 1).getValues();
        var needle = '"rid":' + JSON.stringify(String(d.rid));
        for (var ri = 0; ri < recent.length; ri++) { if (String(recent[ri][0]).indexOf(needle) >= 0) return { dup: true }; }
      }
    }
    // Received-stock invoice photos are kept in "HD Ops Photos"; the Log row stores the link. A photo problem never blocks the log entry.
    var photoNote = d.photo ? '(photo)' : '';
    if (d.photo && (task === 'kegrecv' || task === 'stockrecv')) {
      try { photoNote = saveIssuePhoto_(String(d.photo), now, tz, 'invoice'); } catch (e) { photoNote = '(photo not saved: ' + String(e.message || e).slice(0, 60) + ')'; }
    }
    sheet_(ss, 'Log').appendRow([now, date, who, task, summary, JSON.stringify(Object.assign({}, d, { photo: photoNote }))]);

    if (task === 'opening' || task === 'closing') {
      var amounts = Object.keys(d.amounts || {}).map(function (k) { return clean_(k) + ': ' + money_(d.amounts[k]); }).join('; ');
      sheet_(ss, task === 'opening' ? 'Opening' : 'Closing').appendRow([now, who, amounts, (d.done || []).length,
        (d.cant || []).map(function (c) { return clean_(c.step) + ': ' + clean_(c.reason); }).join('; '), clean_(d.regnote)]);
      if (task === 'opening') { try { registerMismatch_(who, now, d.amounts); } catch (e) { /* an alert problem must never block opening */ } }
      if ((d.cant || []).length) { try { skipEmail_(task, who, now, tz, d.cant); } catch (e) { /* an alert problem must never block open/close */ } }
    } else if (task === 'note') {
      if (!summary) throw new Error('Empty note');
    } else if (task === 'noteclear') {
      /* just a log line: latestNote_ stops at it */
    } else if (task === 'issue') {
      var url = d.photo ? saveIssuePhoto_(String(d.photo), now, tz) : '';
      sheet_(ss, 'Issues').appendRow([now, who, clean_(d.type), clean_(d.details), url, 'Open']);
      try { issueEmail_(who, now, tz, d, url); } catch (e) { /* an email problem must never block a report */ }
    } else if (task === 'beerreq') {
      if (!clean_(d.beer)) throw new Error('Missing beer');
      try { beerReqEmail_(who, now, tz, d); } catch (e) { /* an email problem must never block the request */ }
    } else if (task === 'cash') {
      sheet_(ss, 'Cash').appendRow([now, who, money_(d.drawer), money_(d.deposit), clean_(d.note), 'Count', '']);
    } else if (task === 'request') {
      requestEntry_(d, who, now, tz);
    } else if (task === 'receive') {
      try { sqQueue_(ss, d.got, now, d.prices); } catch (e) { /* Square problems must never block a receipt */ }
      try { sqQueueExtras_(ss, d.extras, now); } catch (e) { /* same: never block a receipt */ }
      applyReceived_(ss, d.got);
      var pack = d.packing ? saveIssuePhoto_(String(d.packing), now, tz) : (d.noPacking ? 'None in box' : '');
      sheet_(ss, 'Receiving').appendRow([now, who, clean_(d.order), Number(d.expected) || 0, Number(d.scanned) || 0,
        (d.short || []).map(clean_).join('; '), (d.over || []).map(clean_).join('; '), (d.extra || []).map(clean_).join('; '), pack]);
    } else if (task === 'expscan') {
      applyReceived_(ss, d.got); // ticks the Expected line only; nothing goes to Square from here
    } else if (task === 'record') {
      if (!clean_(d.artist) || !clean_(d.album) || !(Number(d.price) > 0)) throw new Error('Missing record details');
      if (clean_(d.type) === 'Trove') { result.code = addTrove_(ss, d); d.barcode = result.code; }
      sheet_(ss, 'Records').appendRow([now, who, clean_(d.type), clean_(d.artist), clean_(d.album), clean_(d.genre), clean_(d.format),
        clean_(d.barcode), Number(d.msrp) || '', Number(d.price), clean_(d.status), clean_(d.location), clean_(d.listed), d.printLabel ? 'Yes' : 'No', clean_(d.notes)]);
    } else if (task === 'reqstatus' || task === 'dropstatus' || task === 'feature' || task === 'supplies' || task === 'keg' || task === 'kegrecv' || task === 'stockrecv') {
      // Logged to the Log tab above. Nothing else to write yet.
    } else if (task === 'dropoff') {
      var dem = clean_(d.email), dpay = clean_(d.payment), dleft = clean_(d.unwanted);
      if (!clean_(d.name) || !clean_(d.items) || ['Cash', 'Store credit'].indexOf(dpay) < 0 || ['Donate', 'Return'].indexOf(dleft) < 0) throw new Error('Missing drop-off details');
      if (!EMAIL_RE_.test(dem)) throw new Error('A valid email is required'); // offers and store credit go by email
      if (String(d.phone || '').replace(/\D/g, '').length < 10) throw new Error('A phone number is required');
      if (!d.terms) throw new Error('The customer must agree to the terms');
      var dsh = dropSheet_(), drow = new Array(DR_W).fill('');
      drow[DR.TS] = now; drow[DR.WHO] = who; drow[DR.NAME] = clean_(d.name); drow[DR.PHONE] = phoneFmt_(d.phone); drow[DR.EMAIL] = dem; drow[DR.ITEMS] = clean_(d.items);
      drow[DR.COUNT] = Number(d.count) || ''; drow[DR.ID] = 'D' + Utilities.getUuid().replace(/-/g, '').slice(0, 7).toUpperCase(); drow[DR.STATUS] = 'New';
      drow[DR.PAY] = dpay; drow[DR.LEFT] = dleft; drow[DR.CHANGED] = now; drow[DR.BY] = who; drow[DR.HIST] = '[]';
      drow[DR.PHOTO] = d.photo ? saveIssuePhoto_(String(d.photo), now, tz) : ''; drow[DR.SHOP] = myShop_(); drow[DR.NOTE] = clean_(d.note).slice(0, 600); drow[DR.TERMS] = now; // terms accepted: when (who logged it is in the Logged by column)
      dsh.getRange(dsh.getLastRow() + 1, 1, 1, DR_W).setValues([drow]);
      result.drop = drow;
    }
  } finally {
    lock.releaseLock();
  }
  if (clean_(d.type) === 'Trove') { try { troveSquareSync_(false); } catch (e) { /* the TroveSync tab shows what is pending; re-run troveSquareRun */ } }
  if (task === 'record') { try { var sqr = sqRecordAdd_(d); if (sqr) result.square = sqr; } catch (e) { result.square = { ok: false, note: String(e.message || e).slice(0, 160) }; } }
  // New drop-offs no longer email Bell right away: they appear in his summary email (sendBellDigest).
  if (task === 'receive') { try { squareSync(); } catch (e) { /* stays queued in SquareSync; the hourly retry picks it up */ } }
  if (d.autoEmail) sendAutoEmail_(d.autoEmail, task, who);
  return result;
}

/**
 * Automatic emails the app queues (customer "it's in", "can't get it", request confirmation, feature/bug notes).
 * Only a signed-in staff PIN can get here. Sent from this Google account as "Hunky Dory Records".
 * Script Properties (Project Settings): SHOP_EMAIL (reply-to, optional), FEATURE_EMAIL (where feature/bug notes go).
 * Capped at 60 emails a day as a safety net.
 */
function sendAutoEmail_(m, task, who) {
  var props = PropertiesService.getScriptProperties();
  var to = String(m.to || '').trim();
  var subject = String(m.subject || '').slice(0, 200);
  var body = String(m.body || '').slice(0, 6000);
  if (task === 'feature') to = props.getProperty('FEATURE_EMAIL') || '';
  if (!to || !subject || !body) return;
  if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(to)) return;
  var cache = CacheService.getScriptCache();
  var key = 'mail-' + Utilities.formatDate(new Date(), 'UTC', 'yyyyMMdd');
  var n = Number(cache.get(key) || 0);
  if (n >= 60) throw new Error('Daily email limit reached');
  cache.put(key, String(n + 1), 86400);
  var opts = { name: task === 'dropoff' ? 'HD ' + (m.shop || myShop_()) : 'Hunky Dory Records' };
  var reply = props.getProperty('SHOP_EMAIL') || String(m.replyTo || '').trim();
  if (reply && /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(reply)) opts.replyTo = reply;
  var cc = String(m.cc || '').trim();
  if (cc && /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(cc)) opts.cc = cc;
  MailApp.sendEmail(to, subject, body, opts);
}

/**
 * Emails each "Report an issue" to Adam (IT for Backstage).
 * Recipient: Script Property ISSUE_EMAIL, else FEATURE_EMAIL, else the script owner.
 */
function issueEmail_(who, now, tz, d, url) {
  var props = PropertiesService.getScriptProperties();
  var to = props.getProperty('ISSUE_EMAIL') || props.getProperty('FEATURE_EMAIL') || Session.getEffectiveUser().getEmail();
  if (!to) return;
  var type = clean_(d.type) || 'Other', details = clean_(d.details) || '(no details)';
  var body = who + ' reported an issue at ' + myShop_() + ', ' + Utilities.formatDate(now, tz, 'EEE MMM d, h:mm a') + '.\n\n' +
    'Type: ' + type + '\n' +
    'What\'s wrong: ' + details + '\n' +
    (url ? 'Photo: ' + url + '\n' : '') +
    '\nIt is also logged in the Issues tab of the HD Ops sheet.';
  MailApp.sendEmail(to, 'HD Backstage issue: ' + type + ' (' + who + ')', body, { name: 'HD Backstage' });
}

/**
 * Emails managers when staff request a beer (a specific beer or a style) so they know what to order.
 * Recipients: Script Property BEER_REQUEST_TO (comma separated), else REGISTER_ALERT_TO, else the script owner.
 */
function beerReqEmail_(who, now, tz, d) {
  var props = PropertiesService.getScriptProperties();
  var to = props.getProperty('BEER_REQUEST_TO') || props.getProperty('REGISTER_ALERT_TO') || Session.getEffectiveUser().getEmail();
  if (!to) return;
  var beer = clean_(d.beer), kind = clean_(d.kind) || 'A specific beer', note = clean_(d.note);
  var body = who + ' requested a beer at ' + myShop_() + ', ' + Utilities.formatDate(now, tz, 'EEE MMM d, h:mm a') + '.\n\n' +
    kind + ': ' + beer + '\n' + (note ? 'Notes: ' + note + '\n' : '') + '\nIt is also in the Log tab of the HD Ops sheet.';
  MailApp.sendEmail(to, 'Beer request: ' + beer + ' (' + who + ')', body, { name: 'HD Backstage' });
}

/**
 * Emails managers when someone marks a task "Can't" on the Open or Close checklist.
 * Recipients: Script Property SKIP_ALERT_TO (comma separated), else REGISTER_ALERT_TO, else the script owner.
 */
function skipEmail_(task, who, now, tz, cant) {
  var props = PropertiesService.getScriptProperties();
  var to = props.getProperty('SKIP_ALERT_TO') || props.getProperty('REGISTER_ALERT_TO') || Session.getEffectiveUser().getEmail();
  if (!to) return;
  var what = task === 'closing' ? 'close' : 'open';
  var lines = cant.map(function (c) { return '- ' + clean_(c.step) + ': ' + (clean_(c.reason) || '(no reason)'); }).join('\n');
  var body = who + ' skipped ' + cant.length + ' task' + (cant.length === 1 ? '' : 's') + ' at ' + what + ', ' + myShop_() + ', ' +
    Utilities.formatDate(now, tz, 'EEE MMM d, h:mm a') + '.\n\n' + lines +
    '\n\nIt is also logged in the ' + (task === 'closing' ? 'Closing' : 'Opening') + ' tab of the HD Ops sheet.';
  MailApp.sendEmail(to, 'Hunky Dory ' + myShop_() + ': ' + cant.length + ' skipped at ' + what + ' (' + who + ')', body, { name: 'HD Backstage' });
}

/** Run once from the editor to test: sends a sample email to this account. */
function testEmail() {
  MailApp.sendEmail(Session.getActiveUser().getEmail(), 'HD Backstage test', 'If you can read this, the shop can send emails.', { name: 'Hunky Dory Records' });
}

/** In-store requests (Customer request tile) go to the shared Requests tab, same as the website form. */
function requestEntry_(d, who, now, tz) {
  var shop = PropertiesService.getScriptProperties().getProperty('SHOP') || 'Raleigh';
  addRequests_(ss_(), 'Store', shop, who, d, now, false);
}

function saveIssuePhoto_(b64, now, tz, prefix) {
  if (b64.length > 4000000) throw new Error('Photo too large');
  var it = DriveApp.getFoldersByName('HD Ops Photos');
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder('HD Ops Photos');
  var name = (prefix || 'issue') + '-' + Utilities.formatDate(now, tz, 'yyyy-MM-dd-HHmmss') + '.jpg';
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', name)).getUrl();
}

/** The newest shift note from the last 36 hours, or null. */
function latestNote_() {
  var sh = sheet_(ss_(), 'Log');
  var last = sh.getLastRow();
  if (last < 2) return null;
  var from = Math.max(2, last - 199);
  var rows = sh.getRange(from, 1, last - from + 1, 5).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    if (rows[i][3] === 'noteclear') return null;
    if (rows[i][3] === 'note' && Date.now() - new Date(rows[i][0]).getTime() < 36 * 3600 * 1000) {
      return { ts: new Date(rows[i][0]).toISOString(), who: rows[i][2], text: String(rows[i][4]) };
    }
  }
  return null;
}

/** Today's log, summaries only. No amounts, names or contact info. */
/**
 * Emails Bell right away when this morning's opening count is not what the last close left behind
 * (last close count minus the cash moved to the deposit). Recipient: Script Property REGISTER_ALERT_TO, else the script owner.
 */
function registerMismatch_(who, now, amounts) {
  var m = /^\s*\$?(-?[\d,.]+)/.exec(String((amounts || {})['Count the register'] || ''));
  if (!m) return;
  var opened = parseFloat(m[1].replace(/,/g, ''));
  var prev = null, log = registerLog_();
  for (var i = 0; i < log.length; i++) {
    if (log[i].kind === 'Close' && log[i].amount !== '' && new Date(log[i].ts) < now) { prev = log[i]; break; }
  }
  if (!prev) return;
  var dep = prev.deposit === '' ? 0 : prev.deposit, expected = Math.round((prev.amount - dep) * 100) / 100, diff = Math.round((opened - expected) * 100) / 100;
  if (Math.abs(diff) < 0.005) return;
  var tz = ss_().getSpreadsheetTimeZone(), fmt = function (n) { return (n < 0 ? '-$' : '$') + Math.abs(n).toFixed(2); };
  var to = PropertiesService.getScriptProperties().getProperty('REGISTER_ALERT_TO') || Session.getEffectiveUser().getEmail();
  var body = 'The register does not match between the last close and this morning\'s open.\n\n' +
    'Last close: ' + fmt(prev.amount) + ' (' + prev.who + ', ' + Utilities.formatDate(new Date(prev.ts), tz, 'EEE MMM d') + ')\n' +
    'Moved to deposit: ' + fmt(dep) + '\n' +
    'Expected opening: ' + fmt(expected) + '\n' +
    'Counted at open: ' + fmt(opened) + ' (' + who + ', ' + Utilities.formatDate(now, tz, 'EEE MMM d, h:mm a') + ')\n' +
    'Difference: ' + (diff > 0 ? '+' : '') + fmt(diff) + (prev.note ? '\n\nNote on last close: ' + prev.note : '') +
    '\n\nThe full history is under Register count in HD Backstage.';
  MailApp.sendEmail(to, 'Hunky Dory Raleigh: register is off by ' + fmt(diff), body, { name: 'Hunky Dory Records' });
}

/** Running register-count log for managers: opening and closing "Count the register" amounts plus counts logged from the Register count tile. Newest first, max 600. */
function registerLog_() {
  var ss = ss_(), out = [];
  function tail_(name, cols, n) {
    var sh = ss.getSheetByName(name), last = sh ? sh.getLastRow() : 0;
    if (last < 2) return [];
    var from = Math.max(2, last - ((n || 200) - 1));
    return sh.getRange(from, 1, last - from + 1, cols).getValues();
  }
  ['Opening', 'Closing'].forEach(function (n) {
    tail_(n, 6).forEach(function (r) {
      var m = /Count the register:\s*\$?(-?[\d,.]+)/i.exec(String(r[2] || '')), dp = /Cash moved to the deposit[^:]*:\s*\$?(-?[\d,.]+)/i.exec(String(r[2] || ''));
      if (m && r[0]) out.push({ ts: new Date(r[0]).toISOString(), who: String(r[1]), kind: n === 'Opening' ? 'Open' : 'Close', amount: parseFloat(m[1].replace(/,/g, '')), deposit: dp ? parseFloat(dp[1].replace(/,/g, '')) : '', note: String(r[5] || '') });
    });
  });
  tail_('Cash', 7, 700).forEach(function (r) {
    if (!r[0]) return;
    var amt = r[2] === '' ? NaN : parseFloat(r[2]);
    if (isNaN(amt) && r[3] === '') return;
    out.push({ ts: new Date(r[0]).toISOString(), who: String(r[1]), kind: String(r[5] || 'Count'), amount: isNaN(amt) ? '' : amt, deposit: r[3] === '' ? '' : parseFloat(r[3]), note: String(r[4] || ''), src: String(r[6] || '') });
  });
  // The old register sheet is the record for the days it covers: drop live Opening/Closing rows on a day that has an imported row of the same kind.
  var tz = ss.getSpreadsheetTimeZone(), day = function (iso) { return Utilities.formatDate(new Date(iso), tz, 'yyyy-MM-dd'); }, imported = {};
  out.forEach(function (c) { if (c.src === 'Import') imported[c.kind + day(c.ts)] = true; });
  out = out.filter(function (c) { return c.src === 'Import' || c.src === 'Cash' || !imported[c.kind + day(c.ts)] || c.kind === 'Count'; });
  // The history is one Open and one Close per day: the first open and the last close. Mid-day counts are not part of it.
  out.sort(function (a, b) { return a.ts < b.ts ? -1 : 1; });
  var keep = {}, kept = [];
  out.forEach(function (c) {
    if (c.kind !== 'Open' && c.kind !== 'Close') return;
    var k = c.kind + day(c.ts);
    if (c.kind === 'Open') { if (keep[k] === undefined) { keep[k] = kept.length; kept.push(c); } }
    else { if (keep[k] === undefined) keep[k] = kept.length; kept[keep[k]] = c; }
  });
  out = kept;
  out.sort(function (a, b) { return a.ts < b.ts ? 1 : -1; });
  return out.slice(0, 600);
}

/** Open supply restock requests, from the Log: newest event per item wins (a "Restocked" line clears it). Looks back through the last 1500 log rows. */
function supplyState_() {
  var ss = ss_(), sh = sheet_(ss, 'Log'), last = sh.getLastRow(), state = {};
  if (last < 2) return state;
  var from = Math.max(2, last - 1499);
  sh.getRange(from, 1, last - from + 1, 6).getValues().forEach(function (r) {
    if (r[3] !== 'supplies') return;
    var d = {};
    try { d = JSON.parse(r[5] || '{}'); } catch (e) { return; }
    var name = clean_(d.item);
    if (!name) return;
    if (d.cancelled) delete state[name];
    else if (d.request) {
      // "We're out" stays on until the supply comes in, even if someone also requests it later
      var was = state[name] || {}, st = { need: d.need || [], ts: new Date(r[0]).toISOString(), who: String(r[2] || '') };
      if (d.out || was.out) st.out = true;
      if (d.mailed || was.mailed) st.mailed = d.mailed || was.mailed;
      if (was.out && !d.out) { st.ts = was.ts; st.who = was.who; }
      state[name] = st;
    }
  });
  return state;
}

/** Where supply emails go: Script Property SUPPLY_TO (the store inbox, which Bell reads), else OVERDUE_TO, else SHOP_EMAIL. */
function supplyTo_() {
  var props = PropertiesService.getScriptProperties();
  return props.getProperty('SUPPLY_TO') || props.getProperty('OVERDUE_TO') || props.getProperty('SHOP_EMAIL') || '';
}

/**
 * "We're out" on Backstage's Inventory page: emails Bell right away. req: {item}.
 * One email per supply every 24 hours, checked here under the lock, so a double tap or two iPads send one.
 * The Log line is written first and marked mailed after the send, so if the email fails the supply still goes in the evening email.
 */
function supplyOut_(req, who) {
  var key = function (x) { return clean_(x).toLowerCase().replace(/\s+/g, ' '); };
  var item = clean_(req.item).replace(/\s+/g, ' ').slice(0, 60);
  if (!item) throw new Error('Which supply is out?');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var state = supplyState_(), hit = Object.keys(state).filter(function (n) { return key(n) === key(item); })[0], prev = hit ? state[hit] : null;
    if (hit) item = hit;
    if (prev && prev.mailed && Date.now() - new Date(prev.mailed).getTime() < 864e5) return { ok: true, already: true, mailed: true, ts: prev.mailed, who: prev.who };
    var ss = ss_(), tz = ss.getSpreadsheetTimeZone(), now = new Date(), ts = now.toISOString(), sh = sheet_(ss, 'Log'), row = sh.getLastRow() + 1;
    var data = { item: item, request: true, out: true };
    sh.getRange(row, 1, 1, 6).setValues([[now, Utilities.formatDate(now, tz, 'yyyy-MM-dd'), who, 'supplies', 'Out of ' + item, JSON.stringify(data)]]);
    var fmt = function (d) { return Utilities.formatDate(new Date(d), tz, 'EEE MMM d, h:mm a'); };
    try {
      var to = supplyTo_(); if (!to) throw new Error('No address');
      MailApp.sendEmail(to, 'Out of ' + item + ' at Hunky Dory ' + myShop_(), 'Hi Bell,\n\nWe\'re out of ' + item + '.\n\n' +
        'Sent by ' + who + ' from Backstage, ' + fmt(now) + '.\n' +
        (prev ? (prev.out ? 'First reported out ' : 'First requested ') + fmt(prev.ts) + (prev.who ? ' by ' + prev.who : '') + '.\n' : '') +
        '\nWhen it comes in, tap It\'s here next to it on the Inventory page in Backstage.', { name: 'HD Backstage' });
    } catch (e) { return { ok: true, mailed: false, ts: ts, who: who }; }
    data.mailed = ts;
    try { sh.getRange(row, 5, 1, 2).setValues([['Out of ' + item + '. Emailed Bell.', JSON.stringify(data)]]); } catch (e) { /* the email went; at worst the evening email lists it too */ }
    return { ok: true, mailed: true, ts: ts, who: who };
  } finally { lock.releaseLock(); }
}

/** Last restock request time per supply (kept after it is marked restocked), so the iPad can grey out Request for 7 days. */
function supplyLast_() {
  var sh = sheet_(ss_(), 'Log'), last = sh.getLastRow(), out = {};
  if (last < 2) return out;
  var from = Math.max(2, last - 2999);
  sh.getRange(from, 1, last - from + 1, 6).getValues().forEach(function (r) {
    if (r[3] !== 'supplies') return;
    var d = {}; try { d = JSON.parse(r[5] || '{}'); } catch (e) { return; }
    var name = clean_(d.item); if (name && d.request) out[name] = { ts: new Date(r[0]).toISOString(), who: String(r[2] || '') };
  });
  return out;
}

/* ---------- Empty kegs: "Email rep to pick up" (Adam, 12/15) ----------
 * Sent from the shop account, CC Adam only. One email per supplier every 10 days (checked here, not just on the iPad).
 * Suppliers who agreed to take empties with the next order get no button; a few have no email on file. */
var PICKUP = {
  cc: 'adamh@hunkydoryvinyl.com', days: 10,
  wait: ['Advintage Distributing', 'Burial Beer Co.', 'Proof Wine & Spirits', 'Flying Machine Brewing'],
  noEmail: ['Hopfly Brewing', 'Millennium Beverage East', 'Vicious Fishes', 'Longleaf']
};
function pkKey_(s) { return String(s || '').toLowerCase().replace(/&/g, 'and').replace(/\b(brewing|brewery|brewers|beer|beverage|company|co|inc|the|distributing|east|group|wine|and|spirits)\b/g, ' ').replace(/[^a-z0-9]/g, ''); }
function pkSame_(a, b) { a = pkKey_(a); b = pkKey_(b); return !!a && !!b && (a === b || a.indexOf(b) === 0 || b.indexOf(a) === 0); }
/** {supplier, rule:'email'|'wait'|'noemail'|'unknown', to, rep} for a keg's supplier or brewery name. */
function pickupWho_(name) {
  if (PICKUP.wait.some(function (w) { return pkSame_(w, name); })) return { supplier: name, rule: 'wait' };
  if (PICKUP.noEmail.some(function (w) { return pkSame_(w, name); })) return { supplier: name, rule: 'noemail' };
  var sh = ss_().getSheetByName('Suppliers'), hit = null;
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) { if (!hit && pkSame_(r[0], name)) hit = r; });
  if (!hit) return { supplier: name, rule: 'unknown' };
  var c = String(hit[2] || ''), m = c.match(/([^;<>]*)<?\s*([a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]+)/i);
  if (!m) return { supplier: String(hit[0]), rule: 'noemail' };
  var rep = String(m[1] || '').replace(/[()]/g, '').trim().split(/\s+/)[0] || '';
  if (/^(sales|orders|info)$/i.test(rep)) rep = '';
  return { supplier: String(hit[0]), rule: 'email', to: m[2], rep: rep };
}
function pickupLast_() {
  var sh = sheet_(ss_(), 'Log'), last = sh.getLastRow(), out = {};
  if (last < 2) return out;
  var from = Math.max(2, last - 2999);
  sh.getRange(from, 1, last - from + 1, 6).getValues().forEach(function (r) {
    if (r[3] !== 'pickupmail') return;
    var d = {}; try { d = JSON.parse(r[5] || '{}'); } catch (e) { return; }
    if (d.supplier) out[pkKey_(d.supplier)] = { ts: new Date(r[0]).toISOString(), who: String(r[2] || ''), supplier: d.supplier };
  });
  return out;
}
/** req: {supplier, kegs:[{beer, brewery, size}], send}. Without send it only returns the draft. */
function pickupMail_(req, who) {
  var w = pickupWho_(clean_(req.supplier));
  if (w.rule === 'wait') throw new Error(w.supplier + ' takes empties back with the next order. No email needed.');
  if (w.rule !== 'email') throw new Error('No email on file for ' + w.supplier + '.');
  var kegs = (req.kegs || []).slice(0, 40).map(function (k) { return { beer: clean_(k.beer), brewery: clean_(k.brewery), size: clean_(k.size) }; }).filter(function (k) { return k.beer; });
  if (!kegs.length) throw new Error('No empties to list.');
  var prev = pickupLast_()[pkKey_(w.supplier)];
  if (prev) {
    var left = Math.ceil((new Date(prev.ts).getTime() + PICKUP.days * 864e5 - Date.now()) / 864e5);
    if (left > 0) return { ok: false, error: 'Already emailed ' + w.supplier + ' on ' + Utilities.formatDate(new Date(prev.ts), 'America/New_York', 'MMM d') + '. You can email again in ' + left + ' day' + (left === 1 ? '' : 's') + '.' };
  }
  var n = kegs.length, subject = 'Empty keg' + (n === 1 ? '' : 's') + ' ready for pickup at Hunky Dory Raleigh';
  var body = 'Hi ' + (w.rep || 'there') + ',\n\n' +
    'We have ' + n + ' empty keg' + (n === 1 ? '' : 's') + ' from ' + w.supplier + ' ready to go back:\n\n' +
    kegs.map(function (k) { return '- ' + (k.brewery && pkKey_(k.brewery) !== pkKey_(w.supplier) ? k.brewery + ' ' : '') + k.beer + (k.size ? ' (' + k.size + ' bbl)' : ''); }).join('\n') +
    '\n\nCould you pick ' + (n === 1 ? 'it' : 'them') + ' up on your next run? We\'re at 1101 East Whitaker Mill Rd, Suite 114 in Raleigh.\n\n' +
    'Thanks!\n' + (clean_(who) || 'Hunky Dory') + '\nHunky Dory Raleigh';
  var draft = { to: w.to, cc: PICKUP.cc, subject: subject, body: body, supplier: w.supplier };
  if (!req.send) return { ok: true, draft: draft };
  GmailApp.sendEmail(w.to, subject, body, { cc: PICKUP.cc, name: 'Hunky Dory Raleigh' });
  logEntry_({ task: 'pickupmail', summary: 'Emailed ' + w.supplier + ' to pick up ' + n + ' empty keg' + (n === 1 ? '' : 's'), data: { supplier: w.supplier, to: w.to, kegs: kegs } }, who);
  return { ok: true, sent: true, draft: draft };
}

function todayEntries_() {
  var ss = ss_();
  var tz = ss.getSpreadsheetTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var sh = sheet_(ss, 'Log');
  var last = sh.getLastRow();
  if (last < 2) return [];
  var from = Math.max(2, last - 199); // newest 200 rows is plenty for one day
  var rows = sh.getRange(from, 1, last - from + 1, 5).getValues();
  return rows.filter(function (r) {
    var rd = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]);
    return rd === today;
  }).map(function (r) {
    return { ts: new Date(r[0]).toISOString(), who: r[2], task: r[3], summary: safeSummary_(r[3], r[4]) };
  });
}


function safeSummary_(task, summary) { return String(summary).slice(0, 300); }

function sheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Run setup() first');
  return sh;
}
// Strip leading = + - @ so typed text can never become a spreadsheet formula.
function clean_(v) {
  var s = String(v == null ? '' : v).trim().slice(0, 1000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function money_(v) {
  var n = parseFloat(v);
  return isNaN(n) ? '' : n;
}

/**
 * ONE-TIME: loads the Raleigh Trove list from the master "TREASURE TROVE DURM - CARY - IRON WORKS" sheet
 * (Raleigh Shop tab, unsold records only, with store locations; Nov 17 2026) into the Trove tab.
 * Replaces everything in the Trove tab, so run it once. Codes (TT- and 4 random characters) are assigned the next time the app loads the list.
 */
function importRaleighTrove() {
  var rows = [["Hank Mobley", "Roll Call", "Bar wall", 800, "", "Active", "Discogs"], ["Lee Konitz", "Live From Harvard Square", "Bar wall", 325, "", "Active", "Discogs"], ["Harbinger", "Second Coming", "Bar wall", 400, "", "Active", "Discogs"], ["AFI", "The Blood Album", "Bar wall", 300, "", "Active", "Discogs"], ["AFI", "DecemberUnderground (7\" Box)", "Bar wall", 165, "", "Active", ""], ["Phish", "Picture of Nectar", "Bar wall", 200, "", "Active", "Discogs"], ["Helen Merrill", "S/T", "Bar wall", 300, "", "Active", "Discogs"], ["Jay Jay Johnson", "The Eminent JJJ", "Bar wall", 90, "", "Active", ""], ["Roy Haynes", "Cymbalism", "Bar wall", 350, "", "Active", "Discogs, eBay"], ["Metallica", "Jump In The Fire", "Bar wall", 200, "", "Active", ""], ["Tash Sultana", "Flow State", "Bar wall", 90, "", "Active", ""], ["Khruangbin", "The Universe Smiles Upon You", "Bar cubbies", 175, "", "Active", ""], ["Sky Ferreira", "Night Time, My Time", "Bar cubbies", 150, "", "Active", "Discogs, eBay"], ["My Bloody Valentine", "Loveless", "Bar cubbies", 225, "", "Active", ""], ["Pink Floyd", "LIVE (Boot)", "Bar cubbies", 100, "", "Active", ""], ["2 Live Crew", "Move Somethin'", "Bar cubbies", 40, "", "Active", ""], ["Desire", "Cry At The Sky", "Bar cubbies", 80, "", "Active", ""], ["Quasimodo", "The Unseen", "Bar cubbies", 50, "", "Active", ""], ["Alien", "S/T", "Bar cubbies", 40, "", "Active", ""], ["Umphrey's McGee", "Hall of Fame", "Bar cubbies", 80, "", "Active", ""], ["The Monzas", "Hey! I Know You", "Bar cubbies", 500, "", "Active", ""], ["Bruce Springsteen", "Born to Run (Promo 45)", "Bar cubbies", 40, "", "Active", ""], ["AIR", "Music for Museum", "Bar cubbies", 350, "", "Active", "Discogs"], ["Jimmy Buffett", "Down to Earth", "Bar cubbies", 350, "", "Active", "eBay"], ["*45* Black Lips/KE$HA TP", "\"They's A Person Of The World\"", "Bar cubbies", 90, "", "Active", "Discogs"], ["Hotline Miami", "ST", "Bar cubbies", 250, "", "Active", "Discogs"], ["Fetti", "Roma", "Bar cubbies", 275, "", "Active", ""], ["Alberta Cross", "Broken Side of Time", "Bar cubbies", 120, "", "Active", ""], ["Under The Skin", "Mondo ST", "Bar cubbies", 80, "", "Active", "Discogs"], ["Bobby Hutcherson", "Enjoy The View", "Bar cubbies", 60, "", "Active", ""], ["Gene Barber and Cavaliers 45", "I Need a Love", "Bar cubbies", 100, "", "Active", ""], ["AFI (45)", "December Underground 45 Box", "Wall trove", 175, "", "Active", ""], ["Byard Lancaster", "It's Not Up to Us", "Wall trove", 200, "", "Active", "eBay"], ["Chet Baker", "Let's Get Lost ST", "Wall trove", 65, "", "Active", ""], ["Small Pools", "Love Tap!", "Wall trove", 75, "", "Active", ""], ["Tinariwen", "Aman Iman", "Wall trove", 75, "", "Active", ""], ["Major Lazer", "Peace Is The Mission (Sealed)", "Wall trove", 90, "", "Active", ""], ["Sister Hazel", "20 Stages", "Wall trove", 180, "", "Active", "Discogs"], ["Red Hot + Cool", "Stolen Moments", "Wall trove", 40, "", "Active", ""], ["De La Soul", "3 Feet High And Rising", "Wall trove", 100, "", "Active", ""], ["Status Quo", "Messages from the Status Quo", "Wall trove", 50, "", "Active", ""], ["The Wedding Present", "", "Wall trove", 60, "", "Active", ""], ["Smyrna", "Harvest Song", "Wall trove", 100, "", "Active", "Discogs"], ["Curtis Mayfield", "Curtis", "Wall trove", 100, "", "Active", ""], ["MC 900", "Hell With the Lid Off", "Wall trove", 75, "", "Active", ""], ["Kiss", "Love Gun (Promo)", "Wall trove", 75, "", "Active", ""], ["Beastie Boys", "Paul's Boutique", "Trove bin: Freshest", 65, "", "Active", ""], ["De La Soul", "Say No Go", "Trove bin: Freshest", 50, "", "Active", ""], ["De La Soul", "Say No Go", "Trove bin: Freshest", 45, "", "Active", ""], ["2 Live Crew", "Is What We Are", "Trove bin: Freshest", 60, "", "Active", ""], ["2 Live Crew", "As Nasty As They Wanna Be", "Trove bin: Freshest", 80, "", "Active", ""], ["Schoolly D", "Saturday Night The Album", "Trove bin: Freshest", 60, "", "Active", ""], ["Joni Mitchell", "Lennie and Dom Songs (Boot)", "Trove bin: Freshest", 40, "", "Active", ""], ["Antidope", "Go Pogo", "Trove bin: Freshest", 45, "", "Active", ""], ["Jimmy Smith", "The Sounds of Jimmy Smith", "Trove bin: Freshest", 100, "", "Active", ""], ["Tommy Flanagan Trio", "Moodville", "Trove bin: Freshest", 40, "", "Active", ""], ["Thomas Chapin", "Spirits Rebellious", "Trove bin: Freshest", 100, "", "Active", ""], ["Drive Like Jehu", "Headhunter", "Trove bin: Freshest", 100, "", "Active", ""], ["Jerry & Mike", "Duck 1", "Trove bin: Freshest", 40, "", "Active", ""], ["The Fall", "Extricate", "Trove bin: Freshest", 65, "", "Active", ""], ["Republic", "New World Order", "Trove bin: Freshest", 130, "", "Active", ""], ["The Smiths", "Meat Is Murder", "Trove bin: Freshest", 100, "", "Active", ""], ["Joy Division", "1977-1980", "Trove bin: Freshest", 90, "", "Active", ""], ["Dead Kennedys", "Fresh Fruit for Rotting Vegetables", "Trove bin: Freshest", 50, "", "Active", ""], ["Güngör", "Ghosts Upon The Earth", "Trove bin: Freshest", 45, "", "Active", ""], ["Ben E. King", "Don't Play That Song", "Trove bin: Freshest", 45, "", "Active", ""], ["Blue Magic", "Magic #", "Trove bin: Freshest", 60, "", "Active", ""], ["Bob Dylan", "", "Trove bin: Freshest", 50, "", "Active", ""], ["Black Ivory", "Don't Turn Around", "Trove bin: Freshest", 50, "", "Active", ""], ["Big Boi", "Boomiverse", "Trove bin: Freshest", 45, "", "Active", ""], ["Young Family", "Series 5", "Trove bin: Freshest", 40, "", "Active", ""], ["Max Roach", "4 Plays", "Trove bin: Freshest", 90, "", "Active", ""], ["Ed Sheeran", "You Need Me", "Trove bin: Freshest", 60, "", "Active", ""], ["Scribble Mural Comic Journal", "A Sunny Day in Glasgow", "Trove bin: Rock", 100, "Rock", "Active", "Discogs, eBay"], ["Robert Ashley", "Perfect Lives", "Trove bin: Rock", 40, "Rock", "Active", ""], ["Billy Bragg & Wilco", "Mermaid Avenue Vol. 2", "Trove bin: Rock", 175, "Rock", "Active", ""], ["Carl & the Passions", "So Tough", "Trove bin: Rock", 50, "Rock", "Active", ""], ["Julie Driscoll", "", "Trove bin: Rock", 40, "Rock", "Active", ""], ["Embers", "Roll", "Trove bin: Rock", 40, "Rock", "Active", ""], ["Mountain", "Burgundy", "Trove bin: Rock", 70, "Rock", "Active", ""], ["Nico", "Desertshore", "Trove bin: Rock", 75, "Rock", "Active", ""], ["Nightbird", "Cosmic Connections", "Trove bin: Rock", 50, "Rock", "Active", "eBay"], ["Sam Phillips", "Martinis & Bikinis", "Trove bin: Rock", 60, "Rock", "Active", ""], ["The Pretenders", "Live @ Santa Monica Civic", "Trove bin: Rock", 60, "Rock", "Active", ""], ["Starflyer 59", "Dial M", "Trove bin: Rock", 45, "Rock", "Active", ""], ["Tiny Habits", "All For Something", "Trove bin: Rock", 50, "Rock", "Active", ""], ["Tree Fox", "Rough Trade", "Trove bin: Rock", 45, "Rock", "Active", ""], ["Miniature Tigers", "Fortress", "Trove bin: Indie Pop", 100, "Indie Pop", "Active", "Discogs"], ["OneRepublic", "Native", "Trove bin: Indie Pop", 60, "Indie Pop", "Active", ""], ["Montaigne", "Complex (Red)", "Trove bin: Indie Pop", 60, "Indie Pop", "Active", "eBay"], ["Ed Sheeran", "Songs I Wrote With Amy", "Trove bin: Indie Pop", 50, "Indie Pop", "Active", ""], ["STRFKR", "Miracle Mile", "Trove bin: Indie Pop", 40, "Indie Pop", "Active", ""], ["Cannibal Corpse", "Red Before Black", "Trove bin: Indie Pop", 40, "Indie Pop", "Active", ""], ["White Fence", "Growing Faith", "Trove bin: Indie Pop", 40, "Indie Pop", "Active", ""], ["Big Black", "Atomizer", "Trove bin: Hard Rock/Punk/Metal", 40, "Hard Rock/Punk/Metal", "Active", ""], ["Bono Boys", "", "Trove bin: Hard Rock/Punk/Metal", 60, "Hard Rock/Punk/Metal", "Active", ""], ["Dragnet", "The Fall", "Trove bin: Hard Rock/Punk/Metal", 80, "Hard Rock/Punk/Metal", "Active", ""], ["First Strike", "Only For You (Signed)", "Trove bin: Hard Rock/Punk/Metal", 100, "Hard Rock/Punk/Metal", "Active", ""], ["Living Death", "Vengeance of Hell", "Trove bin: Hard Rock/Punk/Metal", 45, "Hard Rock/Punk/Metal", "Active", ""], ["Osker", "Idle Will Kill", "Trove bin: Hard Rock/Punk/Metal", 50, "Hard Rock/Punk/Metal", "Active", ""], ["The Saints", "Eternally Yours", "Trove bin: Hard Rock/Punk/Metal", 45, "Hard Rock/Punk/Metal", "Active", ""], ["Scratch Acid", "Berserker", "Trove bin: Hard Rock/Punk/Metal", 40, "Hard Rock/Punk/Metal", "Active", ""], ["Stormwitch", "Tales of Terror", "Trove bin: Hard Rock/Punk/Metal", 55, "Hard Rock/Punk/Metal", "Active", ""], ["Thor", "Only The Strong", "Trove bin: Hard Rock/Punk/Metal", 50, "Hard Rock/Punk/Metal", "Active", ""], ["Upright Citizens", "Open Eyes Open Ears", "Trove bin: Hard Rock/Punk/Metal", 40, "Hard Rock/Punk/Metal", "Active", ""], ["XTRMST", "S/T (Signed)", "Trove bin: Hard Rock/Punk/Metal", 95, "Hard Rock/Punk/Metal", "Active", ""], ["Aesop Rock", "Float", "Trove bin: HipHop", 95, "HipHop", "Active", ""], ["Eagle-Eye Cherry", "Save Tonight", "Trove bin: Electronic", 70, "Electronic", "Active", ""], ["AlunaGeorge", "Body Music", "Trove bin: Electronic", 50, "Electronic", "Active", ""], ["The Herbaliser", "Blow Your Headphones", "Trove bin: Electronic", 60, "Electronic", "Active", ""], ["HKE", "HK", "Trove bin: Electronic", 50, "Electronic", "Active", ""], ["Lewis", "L'Amour", "Trove bin: Electronic", 44, "Electronic", "Active", ""], ["Lizzy Mercier Descloux", "Press Color", "Trove bin: Electronic", 75, "Electronic", "Active", ""], ["Mr. Twin Sister", "", "Trove bin: Electronic", 40, "Electronic", "Active", ""], ["Report: Drug Addiction", "", "Trove bin: Electronic", 40, "Electronic", "Active", ""], ["Shpongle", "Codex VI", "Trove bin: Electronic", 40, "Electronic", "Active", ""], ["Whitehouse", "Great White Death", "Trove bin: Electronic", 50, "Electronic", "Active", ""], ["Darrell Banks", "Is Here", "Trove bin: Soul/R&B/Funk/Disco", 60, "Soul/R&B/Funk/Disco", "Active", ""], ["James Brown", "Shout and Shimmy", "Trove bin: Soul/R&B/Funk/Disco", 100, "Soul/R&B/Funk/Disco", "Active", ""], ["Dwayne Dopson", "Get Down", "Trove bin: Soul/R&B/Funk/Disco", 40, "Soul/R&B/Funk/Disco", "Active", ""], ["The Impressions", "The Never Ending", "Trove bin: Soul/R&B/Funk/Disco", 80, "Soul/R&B/Funk/Disco", "Active", ""], ["Martha and the Vandals", "Come Get These Memories", "Trove bin: Soul/R&B/Funk/Disco", 50, "Soul/R&B/Funk/Disco", "Active", ""], ["Garnet Mimms", "Cry Baby", "Trove bin: Soul/R&B/Funk/Disco", 55, "Soul/R&B/Funk/Disco", "Active", ""], ["Wilson Pickett", "The Midnight Mover", "Trove bin: Soul/R&B/Funk/Disco", 50, "Soul/R&B/Funk/Disco", "Active", ""], ["The Strikers", "The Strikers", "Trove bin: Soul/R&B/Funk/Disco", 45, "Soul/R&B/Funk/Disco", "Active", ""], ["Wilson Williams", "Up the Down Stairs", "Trove bin: Soul/R&B/Funk/Disco", 75, "Soul/R&B/Funk/Disco", "Active", ""], ["Val Anthony", "What Can I Say", "Trove bin: Jazz", 50, "Jazz", "Active", ""], ["Brian Blade", "Landmarks", "Trove bin: Jazz", 65, "Jazz", "Active", ""], ["Sonny Clark", "Cool Struttin (09 Blue Note 45 Ltd)", "Trove bin: Jazz", 150, "Jazz", "Active", ""], ["Ahmad Jamal", "73", "Trove bin: Jazz", 60, "Jazz", "Active", ""], ["Shelly Manne", "At the Blackhawk", "Trove bin: Jazz", 60, "Jazz", "Active", ""], ["Jackie McLean", "Fat Jazz", "Trove bin: Jazz", 90, "Jazz", "Active", ""], ["Harry Partch", "", "Trove bin: Jazz", 100, "Jazz", "Active", ""], ["Gabor Szabo", "Dreams", "Trove bin: Jazz", 60, "Jazz", "Active", ""], ["Larry Young", "Young Blues", "Trove bin: Jazz", 225, "Jazz", "Active", ""], ["Dan & Shay", "Obsessed", "Trove bin: Country/Folk", 135, "Country/Folk", "Active", ""], ["Scotty McCreery", "Seasons Change", "Trove bin: Country/Folk", 70, "Country/Folk", "Active", ""], ["Winding River", "", "Trove bin: Country/Folk", 60, "Country/Folk", "Active", ""], ["Women of Old Time Music", "S/T", "Trove bin: Country/Folk", 40, "Country/Folk", "Active", ""], ["Satyajit Ray", "Goopy Gyne & Bagha Byne", "Trove bin: World/Latin/Reggae", 200, "World/Latin/Reggae", "Active", ""], ["Inezita Barroso", "Vamos Falar De Brasil, Novamente…", "Trove bin: World/Latin/Reggae", 40, "World/Latin/Reggae", "Active", ""], ["Johnny Reviens", "les rocl", "Trove bin: World/Latin/Reggae", 50, "World/Latin/Reggae", "Active", ""], ["Tom MacDonald", "Exposed", "Trove bin: Misc", 60, "Misc", "Active", ""], ["Tee Vee Toons", "Television's Greatest Hits of Cable TV", "Trove bin: Misc", 50, "Misc", "Active", ""], ["Tee Vee Toons", "Television's Greatest Hits of Black and White", "Trove bin: Misc", 50, "Misc", "Active", ""], ["Tee Vee Toons", "Television's Greatest Hits of Remote Control", "Trove bin: Misc", 50, "Misc", "Active", ""], ["Sly Johnson", "Complete Mythology", "Backfill cubbie", 70, "", "Backfill", ""], ["*45* The Green Slime", "Far Beyond", "Backfill cubbie", 60, "", "Backfill", ""], ["Apples in Stereo", "Fun Trick Noisemaker", "Backfill cubbie", 200, "", "Backfill", "Discogs, eBay"], ["Cliff Jordan", "Blowing In From Chicago", "Backfill cubbie", 800, "", "Backfill", "Discogs"], ["Ronald Ingraham Concert Choir", "Saturday Morning With RICC", "Backfill cubbie", 45, "", "Backfill", ""], ["George Duke", "No Rhyme, No Reason", "Backfill cubbie", 40, "", "Backfill", ""], ["Forrest Frank", "Child of God", "Backfill cubbie", 125, "", "Backfill", ""], ["Thomas Chapin", "Spirits Rebellious", "Backfill cubbie", 100, "", "Backfill", "Discogs"], ["In Trousers", "ST", "Backfill cubbie", 100, "", "Backfill", ""], ["George Duke", "No Rhyme, No Reason", "Backfill cubbie", 40, "", "Backfill", ""], ["Taj Mahal", "Present Awakening", "Backfill cubbie", 40, "", "Backfill", ""], ["Drive Like Jehu", "S/T", "Backfill cubbie", 100, "", "Backfill", ""], ["Paul Hibbets", "Childhood Dream", "Backfill cubbie", 200, "", "Backfill", ""], ["Andrew Hill", "Judgement!", "Backfill cubbie", "", "", "Backfill", ""], ["Albert Hash", "Whitetop", "Backfill cubbie", 40, "", "Backfill", ""], ["Leaf River", "Sonshine", "Backfill cubbie", 100, "", "Backfill", ""], ["Frantic", "Conception (Sealed)", "Backfill cubbie", 150, "", "Backfill", "Discogs"], ["Eli's", "S/T", "Backfill cubbie", 45, "", "Backfill", ""], ["JuJu", "A Message From Mozambique", "Backfill cubbie", 400, "", "Backfill", "Discogs, eBay"], ["45\" The Annuals", "Hungry / Once in a Lifetime", "Backfill cubbie", 250, "", "Backfill", ""], ["*45* Richie sings", "Dream Lover", "Backfill cubbie", 100, "", "Backfill", ""], ["The Overtones", "Rustic (45)", "Backfill cubbie", 40, "", "Backfill", ""], ["Soft Rock", "Soft Rock", "Backfill cubbie", 500, "", "Backfill", "eBay"], ["The Wrens", "The Meadowlands", "Backfill cubbie", 400, "", "Backfill", "Discogs"], ["The Pyramids", "Lalibela", "Backfill cubbie", 750, "", "Backfill", "Discogs, eBay"], ["Sam Gendel and Sam Wilkes", "Music for Saxophone and Bass Guitar", "Backfill cubbie", 400, "", "Backfill", "Discogs, eBay"], ["Wild Sugar", "Bring It Here", "Backfill cubbie", 40, "", "Backfill", ""], ["65daysofstatic", "No Man's Sky ST", "Backfill cubbie", 140, "", "Backfill", "eBay"], ["Richard Pryor", "I Hope I'm Funny", "Backfill cubbie", 90, "", "Backfill", ""], ["*45* Moon Kim", "I'm Dingy Dongy Over You", "Backfill cubbie", 50, "", "Backfill", ""], ["*45* Chevells", "Pretty Little Girl", "Backfill cubbie", 300, "", "Backfill", ""], ["*45* Music Machine", "The Eagle Never Hunts the Fly", "Backfill cubbie", 75, "", "Backfill", ""]];
  var sh = sheet_(ss_(), 'Trove');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), 9)).clearContent();
  sh.getRange(1, 1, 1, 9).setValues([TABS.Trove]).setFontWeight('bold');
  var out = rows.map(function (r) { return [r[0], r[1], r[2], r[3], '', '', r[4], r[5], r[6]]; });
  sh.getRange(2, 1, out.length, 9).setValues(out);
  troveItems_();
  Logger.log('Imported ' + out.length + ' records.');
}

/**
 * ONE-TIME: syncs the Trove tab to the "trove adam version" sheet (Raleigh Shop tab, Nov 17 2026).
 * Matched records keep their code, shelf, genre, cover, status and listed flags; titles and prices take Adam's version.
 * Records not on his sheet are removed; new ones are added with no shelf and get the next TT code. Run it once.
 */
function syncAdamTrove() {
  var N = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); };
  var ALIAS = { 'mc900ftjesus': 'mc900', 'jerrygoldsmith': 'alien', 'micalevi': 'undertheskin' };
  var want = [["Hank Mobley","Roll Call",800],["Lee Konitz","Live From Harvard Square",325],["Harbinger","Second Coming",400],["AFI","The Blood Album",300],["AFI","DecemberUnderground (7\" Box)",165],["Phish","Picture of Nectar",200],["Helen Merrill","Helen Merrill",300],["Jay Jay Johnson","The Eminent Jay Jay Johnson, Vol. 2",90],["Roy Haynes","Cymbalism",350],["Metallica","Jump in the Fire",200],["Tash Sultana","Flow State",90],["Khruangbin","The Universe Smiles Upon You",175],["Sky Ferreira","Night Time, My Time",150],["My Bloody Valentine","Loveless",225],["2 Live Crew","Move Somethin'",40],["Jerry Goldsmith","Alien (Original Motion Picture Soundtrack)",40],["The Monzas","Hey! I Know You",500],["Bruce Springsteen","Born to Run (Promo 45)",40],["AIR","Music for Museum",350],["Jimmy Buffett","Down to Earth",350],["*45* Black Lips/KE$HA TP","\"They's A Person Of The World\"",90],["Hotline Miami","Soundtrack",250],["Fetti","Roma",275],["Gene Barber and Cavaliers 45","I Need a Love",100],["Quasimodo","The Unseen",50],["Bobby Hutcherson","Enjoy the View",60],["Byard Lancaster","It's Not Up to Us",200],["Chet Baker","Chet Baker Sings and Plays from the Film \"Let's Get Lost\"",65],["Small Pools","Love Tap!",75],["Tinariwen","Aman Iman: Water Is Life",75],["Major Lazer","Peace Is the Mission (Sealed)",90],["Vulfpeck","2011-2014",175],["Red Hot + Cool","Stolen Moments: Red Hot + Cool",40],["De La Soul","3 Feet High and Rising",100],["Status Quo","Messages from the Status Quo",50],["The Wedding Present","Bizarro",60],["Smyrna","Harvest Song",100],["Curtis Mayfield","Curtis",100],["MC 900 Ft. Jesus","Hell with the Lid Off",75],["KISS","Love Gun (Promo)",75],["De La Soul","Say No Go",50],["De La Soul","Say No Go",45],["2 Live Crew","2 Live Crew Is What We Are",60],["2 Live Crew","As Nasty as They Wanna Be",80],["Schoolly D","Saturday Night! The Album",60],["Antidope","Go Pogo",45],["Jimmy Smith","The Sounds of Jimmy Smith",100],["Thomas Chapin","Spirits Rebellious",100],["Drive Like Jehu","Headhunter",100],["Jerry & Mike","Duck 1",40],["The Fall","Extricate",65],["Republic","New World Order",130],["Güngör","Ghosts Upon The Earth",45],["Ben E. King","Don't Play That Song",45],["Blue Magic","Magic #",60],["Black Ivory","Don't Turn Around",50],["Big Boi","Boomiverse",45],["Young Family","Series 5",40],["Robert Ashley","Perfect Lives",40],["Billy Bragg & Wilco","Mermaid Avenue Vol. II",175],["Carl & the Passions","So Tough",50],["Julie Driscoll","1969",40],["Mountain","Burgundy",70],["Nico","Desertshore",75],["Nielsen & Pearson","If You Should Set Sail",40],["Nightbird","Cosmic Connections",50],["Sam Phillips","Martinis & Bikinis",60],["The Pretenders","Live @ Santa Monica Civic",60],["Sister Hazel","20 Stages",180],["Starflyer 59","Dial M",45],["Tiny Habits","All for Something",50],["Tree Fox","Rough Trade",45],["OneRepublic","Native",60],["Montaigne","Complex (Red)",60],["Ed Sheeran","Songs I Wrote with Amy",50],["STRFKR","Miracle Mile",40],["White Fence","Is Growing Faith",40],["Big Black","Atomizer",40],["Bono Boys","",60],["Dragnet","The Fall",80],["First Strike","Only For You (Signed)",100],["Living Death","Vengeance of Hell",45],["Osker","Idle Will Kill",50],["The Saints","Eternally Yours",45],["Savatage","Power of the Night ('85 EU)",55],["Scratch Acid","Berserker",40],["Stormwitch","Tales of Terror",55],["Thor","Only The Strong",50],["Upright Citizens","Open Eyes Open Ears",40],["XTRMST","XTRMST (Signed)",95],["Aesop Rock","Float",95],["Eagle-Eye Cherry","Save Tonight",70],["AlunaGeorge","Body Music",50],["The Herbaliser","Blow Your Headphones",60],["HKE","HK",50],["Lewis","L'Amour",44],["Lizzy Mercier Descloux","Press Color",75],["Mr. Twin Sister","Mr Twin Sister",40],["Report: Drug Addiction","A View from the Belly",40],["Shpongle","Codex VI",40],["Whitehouse","Great White Death",50],["Darrell Banks","Darrell Banks Is Here!",60],["James Brown","Shout and Shimmy",100],["Dwayne Dopson","Get Down",40],["The Impressions","The Never Ending Impressions",80],["Garnet Mimms","Cry Baby",55],["Wilson Pickett","The Midnight Mover",50],["The Strikers","The Strikers",45],["Wilson Williams","Up the Down Stairs",75],["Val Anthony","What Can I Say",50],["Brian Blade","Landmarks",65],["Sonny Clark","Cool Struttin (09 Blue Note 45 Ltd)",150],["Ahmad Jamal","73",60],["Shelly Manne","At the Blackhawk",60],["Jackie McLean","Fat Jazz",90],["Harry Partch","30 Years of Lyrical and Dramatic Music",100],["Gabor Szabo","Dreams",60],["Larry Young","Young Blues",225],["Dan & Shay","Obsessed",135],["Scotty McCreery","Seasons Change",70],["Winding River","Winding River",60],["Women of Old Time Music","Women of Old Time Music",40],["Inezita Barroso","Vamos Falar De Brasil, Novamente…",40],["Johnny Reviens","les rocl",50],["Tom MacDonald","Exposed",60],["Tee Vee Toons","Television's Greatest Hits of Cable TV",50],["Tee Vee Toons","Television's Greatest Hits of Black and White",50],["Tee Vee Toons","Television's Greatest Hits of Remote Control",50],["Mica Levi","Under the Skin (Original Motion Picture Soundtrack)",80],["Apples in Stereo","Fun Trick Noisemaker",200],["Cliff Jordan","Blowing in from Chicago",800],["Ronald Ingraham Concert Choir","Saturday Morning with RICC",45],["George Duke","No Rhyme, No Reason",40],["Forrest Frank","Child of God",125],["Thomas Chapin","Spirits Rebellious",100],["In Trousers","ST",100],["George Duke","No Rhyme, No Reason",40],["Taj Mahal","Present Awakening",40],["Drive Like Jehu","Drive Like Jehu",100],["Paul Hibbets","Childhood Dream",200],["Andrew Hill","Judgement!",""],["Albert Hash","Whitetop",40],["Leaf River","Sonshine",100],["Frantic","Conception (Sealed)",150],["Eli's","S/T",45],["JuJu","A Message from Mozambique",400],["45\" The Annuals","Hungry / Once in a Lifetime",250],["*45* Richie sings","Dream Lover",100],["The Overtones","Rustic (45)",40],["Soft Rock","Soft Rock",500],["The Wrens","The Meadowlands",400],["The Pyramids","Lalibela",750],["Sam Gendel and Sam Wilkes","Music for Saxophone and Bass Guitar",400],["Wild Sugar","Bring It Here",40],["65daysofstatic","No Man's Sky: Music for an Infinite Universe",140],["Richard Pryor","I Hope I'm Funny",90]];
  var sh = sheet_(ss_(), 'Trove');
  var old = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().filter(function (r) { return r[0] || r[1]; }) : [];
  var used = {}, keep = {}, added = [];
  want.forEach(function (w, wi) {
    var k = ALIAS[N(w[0])] || N(w[0]), hit = -1, i;
    for (i = 0; i < old.length && hit < 0; i++) if (!used[i] && N(old[i][0]) === k && Number(old[i][3]) === Number(w[2])) hit = i;
    for (i = 0; i < old.length && hit < 0; i++) if (!used[i] && N(old[i][0]) === k) hit = i;
    if (hit >= 0) { used[hit] = 1; keep[hit] = w; } else added.push(w);
  });
  var out = [], removed = [];
  old.forEach(function (r, i) {
    if (keep[i]) { r[0] = keep[i][0]; r[1] = keep[i][1]; r[3] = keep[i][2]; out.push(r); } else removed.push(r[0] + ' - ' + r[1]);
  });
  added.forEach(function (w) { out.push([w[0], w[1], 'No location', w[2], '', '', '', 'Active', '']); });
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 9).clearContent();
  sh.getRange(2, 1, out.length, 9).setValues(out);
  troveItems_();
  Logger.log('Kept ' + (out.length - added.length) + ', added ' + added.length + ', removed ' + removed.length + '. Removed: ' + removed.join('; '));
}



/**
 * Inventory reset (managers only). The app sends the codes of every record that was scanned.
 * Scanned records stay on (or return to) the list; Active/Backfill records that were NOT scanned get Status "Removed",
 * so they drop off the list but stay in the sheet. Sold records stay Sold. Nothing is deleted and Square is not touched.
 * Every reset is logged in the "Trove Resets" tab (who, when, counts, and what was removed) so it can be undone by hand.
 */
function troveResetApply_(req, who) {
  var codes = req.codes;
  if (Object.prototype.toString.call(codes) !== '[object Array]' || !codes.length) throw new Error('No scanned records');
  if (codes.length > 5000) throw new Error('Too many records');
  var want = {};
  codes.forEach(function (c) { want[String(c).trim().toLowerCase()] = true; });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = ss_(), sh = sheet_(ss, 'Trove');
    if (sh.getLastRow() < 2) throw new Error('The Trove tab is empty');
    var rg = sh.getRange(2, 1, sh.getLastRow() - 1, 9), rows = rg.getValues();
    var known = {}, kept = 0, removed = [], revived = 0;
    rows.forEach(function (r) {
      var code = String(r[5] || '').trim();
      if (!code || !(r[0] || r[1])) return;
      var st = String(r[7] || '').trim(), live = /^(active|backfill|)$/i.test(st);
      known[code.toLowerCase()] = true;
      if (want[code.toLowerCase()]) {
        kept++;
        if (!live) { r[7] = 'Active'; revived++; }       // scanned, so it is physically here (was Sold or Removed)
      } else if (live) {
        r[7] = 'Removed'; removed.push(r[0] + ' - ' + r[1] + ' (' + code + ')');
      }
    });
    var unknown = codes.filter(function (c) { return !known[String(c).trim().toLowerCase()]; }).length;
    if (!kept) throw new Error('None of the scanned codes match the Trove list');
    rg.setValues(rows);
    // Column J "Scan order": 1 = first record scanned. Records not in this scan are left blank.
    var pos = {};
    codes.forEach(function (c, i) { var k = String(c).trim().toLowerCase(); if (!(k in pos)) pos[k] = i + 1; });
    sh.getRange(1, 10).setValue('Scan order').setFontWeight('bold');
    sh.getRange(2, 10, rows.length, 1).setValues(rows.map(function (r) { var k = String(r[5] || '').trim().toLowerCase(); return [k && pos[k] ? pos[k] : '']; }));
    var log = ss.getSheetByName('Trove Resets') || ss.insertSheet('Trove Resets');
    if (log.getLastRow() === 0) { log.getRange(1, 1, 1, 6).setValues([['When', 'Who', 'Scanned', 'Removed', 'Brought back', 'Removed records']]).setFontWeight('bold'); log.setFrozenRows(1); }
    log.appendRow([new Date(), clean_(who), codes.length, removed.length, revived, removed.join('; ').slice(0, 45000)]);
    return { ok: true, kept: kept, removed: removed.length, revived: revived, unknown: unknown };
  } finally {
    lock.releaseLock();
  }
}

/** Deletes one Trove row by code (falls back to artist + title). A copy goes to the 'Trove Deleted' tab first. */
/** Moves one Trove record (by code) to another shelf section: sets its Location in the Trove tab. */
function moveTrove_(req, who) {
  // Moves a record to a section and, when ref is given, to just before/after that record.
  // The Trove tab's row order IS the shelf order, so every iPad and browser sees the same order.
  var code = String(req.code || '').trim(), loc = String(req.location || '').trim();
  var ref = String(req.ref || '').trim(), after = !!req.after;
  if (!code || !loc) throw new Error('Missing code or location');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_(ss_(), 'Trove');
    if (sh.getLastRow() < 2) return 0;
    var w = Math.max(sh.getLastColumn(), 9), rg = sh.getRange(2, 1, sh.getLastRow() - 1, w), rows = rg.getValues();
    var from = -1;
    for (var i = 0; i < rows.length; i++) if (String(rows[i][5]).trim() === code) { from = i; break; }
    if (from < 0) return 0;
    var row = rows.splice(from, 1)[0]; row[2] = loc;
    var to = -1;
    if (ref && ref !== code) {
      for (var j = 0; j < rows.length; j++) if (String(rows[j][5]).trim() === ref) { to = after ? j + 1 : j; break; }
    }
    if (to < 0) { // no ref: end of that section, or back where it was if the section is new
      var last = -1;
      for (var k = 0; k < rows.length; k++) if (String(rows[k][2]).trim() === loc && (rows[k][0] || rows[k][1])) last = k;
      to = last >= 0 ? last + 1 : from;
    }
    rows.splice(to, 0, row);
    rg.setValues(rows);
    return 1;
  } finally {
    lock.releaseLock();
  }
}
/** Edits a Trove record's artist, title, price and genre (found by its TT code). Updates the sheet, then the record's Square item (name and price). Logged in "Trove Edits". */
function editTrove_(req, who) {
  var code = String(req.code || '').trim();
  if (!code) throw new Error('Missing code');
  var artist = clean_(req.artist), title = clean_(req.title), genre = clean_(req.genre);
  if (!artist && !title) throw new Error('Needs an artist or a title');
  var pr = req.price === '' || req.price == null ? '' : Number(req.price);
  if (pr !== '' && !(pr >= 0)) throw new Error('Bad price');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = ss_(), sh = sheet_(ss, 'Trove');
    if (sh.getLastRow() < 2) return { ok: true, edited: 0 };
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues(), idx = -1;
    for (var i = 0; i < rows.length; i++) if (String(rows[i][5]).trim() === code) { idx = i; break; }
    if (idx < 0) return { ok: true, edited: 0 };
    var r = rows[idx], before = [r[0], r[1], r[3], r[6]].join(' | ');
    sh.getRange(idx + 2, 1, 1, 2).setValues([[artist, title]]);
    sh.getRange(idx + 2, 4).setValue(pr);
    sh.getRange(idx + 2, 7).setValue(genre);
    var log = ss.getSheetByName('Trove Edits') || ss.insertSheet('Trove Edits');
    if (log.getLastRow() === 0) log.getRange(1, 1, 1, 5).setValues([['When', 'Who', 'Code', 'Before (artist | title | price | genre)', 'After']]).setFontWeight('bold');
    log.appendRow([new Date(), who, code, before, [artist, title, pr, genre].join(' | ')]);
    var sq;
    try { sq = troveSquareUpdate_(code, artist, title, pr); } catch (err) { sq = 'Square NOT updated: ' + String(err.message || err).slice(0, 160); }
    try { // keep the Square sync log in step
      var ts = ss.getSheetByName('TroveSync');
      if (ts && ts.getLastRow() > 1) {
        var tc = ts.getRange(2, 1, ts.getLastRow() - 1, 1).getDisplayValues();
        for (var k = 0; k < tc.length; k++) if (String(tc[k][0]).trim() === code) { ts.getRange(k + 2, 2, 1, 3).setValues([[artist, title, pr]]); break; }
      }
    } catch (err2) { /* the log is only a convenience */ }
    return { ok: true, edited: 1, square: sq };
  } finally {
    lock.releaseLock();
  }
}

/** Changes the name ("Artist: Title") and price of the Square item whose SKU is this TT code. Returns a short note for the app. */
function troveSquareUpdate_(code, artist, title, price) {
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return 'Square NOT updated: no Square token';
  var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], query: { exact_query: { attribute_name: 'sku', attribute_value: code } } });
  var v = (res.objects || [])[0];
  if (!v) return 'Not in Square yet, so nothing to change there';
  var item = sq_('get', '/v2/catalog/object/' + v.item_variation_data.item_id).object;
  if (!item || item.is_deleted || (item.item_data && item.item_data.is_archived)) return 'Square item is archived, so it was not changed';
  var d = item.item_data;
  d.name = (artist && title) ? artist + ': ' + title : (artist || title);
  if (price > 0) (d.variations || []).forEach(function (x) { if (x.item_variation_data && x.item_variation_data.sku === code) x.item_variation_data.price_money = { amount: Math.round(price * 100), currency: 'USD' }; });
  sq_('post', '/v2/catalog/object', { idempotency_key: 'hd-trove-edit-' + code + '-' + Date.now(), object: item });
  return price > 0 ? 'Square updated to $' + price : 'Square name updated (price left as it was)';
}

function deleteTrove_(req, who) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = ss_(), sh = sheet_(ss, 'Trove');
    if (sh.getLastRow() < 2) return 0;
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    var code = String(req.code || '').trim(), at = String(req.artist || '').trim().toLowerCase(), ti = String(req.title || '').trim().toLowerCase();
    var idx = -1;
    for (var i = 0; i < rows.length; i++) {
      if (code && String(rows[i][5]).trim() === code) { idx = i; break; }
      if (!code && at && String(rows[i][0]).trim().toLowerCase() === at && String(rows[i][1]).trim().toLowerCase() === ti) { idx = i; break; }
    }
    if (idx < 0) return 0;
    var bin = ss.getSheetByName('Trove Deleted') || ss.insertSheet('Trove Deleted');
    if (bin.getLastRow() === 0) bin.getRange(1, 1, 1, 11).setValues([['Deleted at', 'Deleted by', 'Artist', 'Title', 'Location', 'Price', 'Cover URL', 'Code', 'Genre', 'Status', 'Listed']]).setFontWeight('bold');
    bin.appendRow([new Date(), who].concat(rows[idx]));
    sh.deleteRow(idx + 2);
    return 1;
  } finally {
    lock.releaseLock();
  }
}


/* ---------- Expected records (Raleigh = Alliance account 066847) ---------- */

/** Open lines: everything invoiced and not yet scanned in. Oldest first. */
function expectedLines_() {
  var sh = ss_().getSheetByName('Expected');
  if (!sh || sh.getLastRow() < 2) return [];
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues(), out = [];
  rows.forEach(function (r) {
    var left = Number(r[8]) - Number(r[9] || 0);
    if (r[4] && left > 0) out.push({ inv: String(r[0]), date: dstr_(r[1]), po: String(r[2]), prod: String(r[3]), upc: String(r[4]),
      artist: String(r[5]), title: String(r[6]), list: Number(r[7]), qty: left, media: 'LP', carton: String(r[12] || '') });
  });
  return out;
}

/** Add scanned counts ({upc: n}) to the oldest open lines for that UPC. Runs inside the log lock. */
function applyReceived_(ss, got) {
  if (!got || typeof got !== 'object') return;
  var sh = ss.getSheetByName('Expected');
  if (!sh || sh.getLastRow() < 2) return;
  var rg = sh.getRange(2, 1, sh.getLastRow() - 1, 11), rows = rg.getValues(), changed = false;
  Object.keys(got).forEach(function (u) {
    var n = Math.floor(Number(got[u]) || 0);
    for (var i = 0; i < rows.length && n > 0; i++) {
      if (String(rows[i][4]) !== String(u)) continue;
      var room = Number(rows[i][8]) - Number(rows[i][9] || 0);
      if (room <= 0) continue;
      var take = Math.min(room, n);
      rows[i][9] = Number(rows[i][9] || 0) + take; n -= take; changed = true;
    }
  });
  if (changed) rg.setValues(rows);
}

/** Add invoice lines. Each: {inv, date:'yyyy-mm-dd', po, prod, upc, artist, title, list, qty, cost (invoice unit cost)}. Skips lines already there. */
function addExpected_(lines) {
  var ss = ss_(), sh = sheet_(ss, 'Expected');
  var have = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) { have[r[0] + '|' + r[3]] = 1; });
  var rows = [];
  sh.getRange('A:E').setNumberFormat('@'); // text, so leading zeros and dates survive
  lines.forEach(function (l) {
    if (have[l.inv + '|' + l.prod]) return;
    rows.push([l.inv, l.date, l.po, l.prod, String(l.upc), l.artist, l.title, l.list, l.qty, Math.min(Number(l.got) || 0, l.qty), '', Number(l.cost) || '', String(l.carton || '')]);
  });
  if (!rows.length) return 0;
  if (!sh.getRange(1, 13).getValue()) sh.getRange(1, 13).setValue('Carton').setFontWeight('bold');
  sh.getRange('M:M').setNumberFormat('@');
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 13).setValues(rows);
  return rows.length;
}

/* ---------- Alliance e-invoice ingest (Raleigh = account 066847) ----------
 * Alliance emails one "E-Invoice" per shipment from hdadmin@aent.com to the shop Gmail (this script runs as that account).
 * The attachment (PLS#.XLS) is really tab-delimited text with a header block, then one line per title.
 * ingestAllianceInvoices() runs every 10 minutes: it reads new invoice emails (spam included), adds the SHIPPED lines to
 * Expected (the receiving queue), and tracks backordered lines in the Backordered tab until a later invoice ships them.
 * Run installInvoiceTriggers() once from the editor (it will ask for Gmail permission the first time).
 */
var INVOICE_FROM = 'hdadmin@aent.com';
var INVOICE_ACCOUNT = '066847';
var INVOICE_LABEL = 'HD/invoice-loaded';
var INVOICE_PROBLEM_LABEL = 'HD/invoice-problem';

/** 11-digit UPCs on the invoice are missing the check digit; add it to get the scannable UPC-A. */
function upcWithCheck_(raw) {
  var d = String(raw || '').replace(/\D/g, '');
  if (d.length !== 11) return d;
  var odd = 0, even = 0;
  for (var i = 0; i < 11; i++) { if (i % 2 === 0) odd += +d.charAt(i); else even += +d.charAt(i); }
  return d + ((10 - ((odd * 3 + even) % 10)) % 10);
}

/** "PRINCE / 1999" -> artist "PRINCE", title "1999". No " / " (e.g. "HOZIER"): the whole text is the artist. */
function splitDesc_(desc) {
  var s = String(desc || '').replace(/\s+/g, ' ').trim(), i = s.indexOf(' / ');
  return i < 0 ? { artist: s, title: '' } : { artist: s.slice(0, i).trim(), title: s.slice(i + 3).trim() };
}

/** Invoice text -> {inv, date 'yyyy-mm-dd', customer, total, due, lines:[{po, prod, upc, artist, title, list, cost, ord, shp, bo, carton}]}. Throws if it does not look like an Alliance invoice. */
function parseAllianceInvoice_(text) {
  var rows = String(text || '').split(/\r?\n/).map(function (l) { return l.split('\t').map(function (c) { return c.trim(); }); });
  var out = { inv: '', date: '', customer: '', total: '', due: '', lines: [] }, hdr = -1;
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i], k = r[0];
    if (k === 'AEC Product#') { hdr = i; break; }
    if (k === 'Invoice') out.inv = r[1] || '';
    else if (k === 'Customer') out.customer = r[1] || '';
    else if (k === 'Inv Date') { var m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(r[1] || ''); if (m) out.date = (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2); }
    else if (k === 'Total') out.total = r[1] || '';
    else if (k === 'Terms') out.due = r[3] || ''; // "Terms  30 DAYS NET  Due  12/24/26"
  }
  if (hdr < 0 || !out.inv || !out.date) throw new Error('Not an Alliance invoice file');
  var col = {}; rows[hdr].forEach(function (h, j) { if (h) col[h] = j; });
  ['Product Description', 'UPC', 'Qty Ord', 'Qty Shp', 'Qty B/O', 'Unit Price', 'List Price', 'Orig P/O'].forEach(function (h) { if (col[h] == null) throw new Error('Invoice file is missing the "' + h + '" column'); });
  for (var j = hdr + 1; j < rows.length; j++) {
    var c = rows[j], prod = c[col['AEC Product#']];
    if (!prod || !/^\d{8,14}$/.test(String(c[col['UPC']] || '').replace(/\s/g, ''))) continue; // blank rows and the "As of ..." footer
    var d = splitDesc_(c[col['Product Description']]);
    out.lines.push({ po: c[col['Orig P/O']] || '', prod: prod, upc: upcWithCheck_(c[col['UPC']]), artist: d.artist, title: d.title,
      list: parseFloat(c[col['List Price']]) || 0, cost: parseFloat(c[col['Unit Price']]) || 0,
      ord: parseInt(c[col['Qty Ord']], 10) || 0, shp: parseInt(c[col['Qty Shp']], 10) || 0, bo: parseInt(c[col['Qty B/O']], 10) || 0,
      carton: c[col['Carton']] || '' });
  }
  if (!out.lines.length) throw new Error('No lines found in the invoice file');
  return out;
}

/** Backordered titles stay here until a later invoice ships them (matched by PO + product #). */
function backorderSheet_(ss) {
  var sh = ss.getSheetByName('Backordered');
  if (!sh) {
    sh = ss.insertSheet('Backordered');
    sh.getRange(1, 1, 1, TABS.Backordered.length).setValues([TABS.Backordered]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:E').setNumberFormat('@');
  }
  return sh;
}

/** One parsed invoice -> Expected (shipped lines) + Backordered (still owed lines). Safe to run twice on the same invoice. */
function loadInvoice_(p) {
  var ss = ss_(), added = addExpected_(p.lines.filter(function (l) { return l.shp > 0; }).map(function (l) {
    return { inv: p.inv, date: p.date, po: l.po, prod: l.prod, upc: l.upc, artist: l.artist, title: l.title, list: l.list, qty: l.shp, cost: l.cost, carton: l.carton };
  }));
  var sh = backorderSheet_(ss), have = {}, n = sh.getLastRow() - 1, vals = n > 0 ? sh.getRange(2, 1, n, TABS.Backordered.length).getValues() : [];
  vals.forEach(function (r, i) { have[r[2] + '|' + r[3]] = i; });
  var drop = [], newBo = 0, cleared = 0;
  p.lines.forEach(function (l) {
    var key = l.po + '|' + l.prod, at = have[key];
    if (l.bo > 0) {
      if (at == null) { sh.appendRow([p.inv, p.date, l.po, l.prod, l.upc, l.artist, l.title, l.list, l.bo, '']); newBo++; }
      else if (Number(vals[at][8]) !== l.bo) sh.getRange(at + 2, 9).setValue(l.bo);
    } else if (l.shp > 0 && at != null) { drop.push(at + 2); cleared++; }
  });
  drop.sort(function (a, b) { return b - a; }).forEach(function (row) { sh.deleteRow(row); });
  return { added: added, backordered: newBo, cleared: cleared };
}

/** Add inventory > Expected: every line of the most recent invoices, grouped by invoice, newest first. qty = shipped, got = scanned in so far. */
function expectedAll_() {
  var sh = ss_().getSheetByName('Expected');
  if (!sh || sh.getLastRow() < 2) return [];
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues(), by = {}, order = [];
  rows.forEach(function (r) {
    if (!r[4]) return;
    var k = String(r[0]);
    if (!by[k]) { by[k] = { inv: k, date: dstr_(r[1]), po: String(r[2]), lines: [] }; order.push(k); }
    by[k].lines.push({ upc: String(r[4]), artist: String(r[5]), title: String(r[6]), list: Number(r[7]) || 0, qty: Number(r[8]) || 0, got: Number(r[9]) || 0, carton: String(r[12] || '') });
  });
  return order.map(function (k) { return by[k]; }).sort(function (a, b) { return b.date < a.date ? -1 : b.date > a.date ? 1 : 0; }).slice(0, 8);
}

/** Titles Alliance still owes us (Backordered tab), oldest first, with how many days since the first invoice. */
function backorderedList_() {
  var sh = ss_().getSheetByName('Backordered');
  if (!sh || sh.getLastRow() < 2) return [];
  var today = new Date(), out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, TABS.Backordered.length).getValues().forEach(function (r) {
    if (!r[3]) return;
    var d = new Date(dstr_(r[1]) + 'T12:00:00');
    out.push({ inv: String(r[0]), date: dstr_(r[1]), po: String(r[2]), prod: String(r[3]), upc: String(r[4]), artist: String(r[5]), title: String(r[6]),
      list: Number(r[7]) || 0, qty: Number(r[8]) || 0, days: isNaN(d) ? 0 : Math.max(0, Math.floor((today - d) / 864e5)) });
  });
  return out.sort(function (a, b) { return b.days - a.days; });
}

/** Read-only: what price does Square have for this UPC right now? Called by the iPad after each matched scan. */
function sqPrice_(req) {
  var u = String(req.upc || '').replace(/\D/g, '');
  if (!u || u.length > 14) throw new Error('Bad barcode');
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return { ok: true, found: false, noToken: true };
  var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], include_related_objects: true,
    query: { set_query: { attribute_name: 'upc', attribute_values: [u] } } });
  var v = (res.objects || []).filter(function (o) { return o.item_variation_data && o.item_variation_data.upc === u && !o.is_deleted; })[0];
  if (!v) return { ok: true, found: false };
  var it = (res.related_objects || []).filter(function (o) { return o.id === v.item_variation_data.item_id; })[0];
  var cents = v.item_variation_data.price_money && v.item_variation_data.price_money.amount;
  return { ok: true, found: true, price: cents == null ? null : cents / 100, name: it ? it.item_data.name : '', archived: !!(it && it.item_data.is_archived) };
}

/** Print labels and Find search (v2): read-only text search of Square items sold at Raleigh. Returns name, price and barcode (UPC, else SKU) per variation.
 *  With stock:1 (Find) each one also says how many Raleigh has: see searchStock_. */
function labelSearch_(req) {
  var q = String(req.q || '').trim().slice(0, 60);
  if (q.length < 2) return { ok: true, items: [] };
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return { ok: true, items: [], noToken: true };
  var res = sq_('post', '/v2/catalog/search-catalog-items', { text_filter: q, enabled_location_ids: [SQ.loc], archived_state: 'ARCHIVED_STATE_NOT_ARCHIVED', limit: 20 });
  var out = [];
  (res.items || []).forEach(function (it) {
    var d = it.item_data || {}, vs = d.variations || [];
    vs.forEach(function (v) {
      var vd = v.item_variation_data || {}, cents = vd.price_money && vd.price_money.amount;
      var o = { id: v.id, name: d.name || '', variation: vs.length > 1 ? (vd.name || '') : '', price: cents == null ? null : cents / 100, upc: vd.upc || '', sku: vd.sku || '' };
      if (req.stock) {
        var ov = (vd.location_overrides || []).filter(function (x) { return x.location_id === SQ.loc; })[0] || {};
        o.tracked = typeof ov.track_inventory === 'boolean' ? ov.track_inventory : !!vd.track_inventory; // the store's own setting wins
        o.soldOut = !!ov.sold_out;
      }
      out.push(o);
    });
  });
  out = out.slice(0, 30);
  if (req.stock) searchStock_(out);
  return { ok: true, items: out };
}
/** Adds stock to search results: 'in' with qty, 'out', 'untracked' (Square doesn't count it: any number it holds is left over and is never shown),
 *  'nocount' (tracked, but nobody ever entered a count) or 'error' (Square didn't answer). Read only. Never stops the search. */
function searchStock_(list) {
  var ids = list.filter(function (o) { return o.tracked; }).map(function (o) { return o.id; }), qty = {}, bad = false;
  if (ids.length) try {
    var cur = null;
    do {
      var body = { catalog_object_ids: ids, location_ids: [SQ.loc], states: ['IN_STOCK'] };
      if (cur) body.cursor = cur;
      var c = sq_('post', '/v2/inventory/counts/batch-retrieve', body);
      (c.counts || []).forEach(function (k) { if (k.state === 'IN_STOCK' && k.location_id === SQ.loc) qty[k.catalog_object_id] = Number(k.quantity); });
      cur = c.cursor;
    } while (cur);
  } catch (e) { bad = true; }
  list.forEach(function (o) {
    var n = qty[o.id];
    if (!o.tracked) o.stock = o.soldOut ? 'out' : 'untracked';
    else if (bad) o.stock = 'error';
    else if (n > 0) { o.stock = 'in'; o.qty = n; }
    else if (n <= 0 || o.soldOut) o.stock = 'out';
    else o.stock = 'nocount';
    delete o.tracked; delete o.soldOut;
  });
}

/** Runs every 10 minutes. Reads new Alliance e-invoice emails (spam included) and loads them. Each email is labelled once loaded. */
function ingestAllianceInvoices() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    var done = GmailApp.getUserLabelByName(INVOICE_LABEL) || GmailApp.createLabel(INVOICE_LABEL);
    var bad = GmailApp.getUserLabelByName(INVOICE_PROBLEM_LABEL) || GmailApp.createLabel(INVOICE_PROBLEM_LABEL);
    var q = 'from:' + INVOICE_FROM + ' subject:"E-Invoice" has:attachment -label:' + INVOICE_LABEL + ' -label:' + INVOICE_PROBLEM_LABEL + ' newer_than:45d in:anywhere';
    GmailApp.search(q, 0, 25).forEach(function (th) {
      try {
        var loaded = 0;
        th.getMessages().forEach(function (msg) {
          msg.getAttachments().forEach(function (att) {
            if (!/\.xls$/i.test(att.getName())) return;
            var p = parseAllianceInvoice_(att.getDataAsString('ISO-8859-1'));
            if (p.customer !== INVOICE_ACCOUNT) return; // another store's account: ignore
            loadInvoice_(p); loaded++;
          });
        });
        th.addLabel(done);
        if (th.isInSpam()) th.moveToInbox(); // the shop should see the email too
      } catch (e) {
        th.addLabel(bad);
        var to = PropertiesService.getScriptProperties().getProperty('OVERDUE_TO') || PropertiesService.getScriptProperties().getProperty('SHOP_EMAIL') || '';
        if (to) MailApp.sendEmail(to, 'Hunky Dory Backstage: could not read an Alliance invoice',
          'The invoice email "' + th.getFirstMessageSubject() + '" could not be loaded into receiving: ' + String(e.message || e) + '\n\nThe invoice is still in the shop Gmail. Tell Adam so the reader can be fixed.', { name: 'Hunky Dory Records' });
      }
    });
    try { sqEnsureExpected_(); } catch (e) { Logger.log('Square item prep: ' + e); } // Square problems never stop invoices loading
  } finally { lock.releaseLock(); }
}

/**
 * Invoice time: every record still expected that is not in Square yet gets its item now (house pricing: MSRP rounded up + $1, cost, zero stock).
 * Items made through the API start hidden from the online store. Records already in Square are left alone here; their price is updated when the record is scanned in.
 * Stock is only ever added by a scan, so a short box never inflates Square. Safe to re-run; creates at most 40 a run, the 10-minute reader finishes the rest.
 */
function sqEnsureExpected_() {
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return { created: 0, problems: [] };
  var ex = ss_().getSheetByName('Expected');
  if (!ex || ex.getLastRow() < 2) return { created: 0, problems: [] };
  var seen = {}, want = [];
  ex.getRange(2, 1, ex.getLastRow() - 1, 13).getValues().forEach(function (r) {
    var left = Number(r[8]) - Number(r[9] || 0), u = String(r[4]);
    if (!u || left < 1 || seen[u]) return;
    seen[u] = 1; want.push(r);
  });
  var have = {};
  for (var i = 0; i < want.length; i += 50) {
    var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], query: { set_query: { attribute_name: 'upc',
      attribute_values: want.slice(i, i + 50).map(function (r) { return String(r[4]); }) } } });
    (res.objects || []).forEach(function (o) { have[String(o.item_variation_data.upc)] = 1; });
  }
  var made = 0, errs = [];
  want.forEach(function (r) {
    var u = String(r[4]);
    if (have[u] || made >= 40) return;
    try {
      sqCreate_([new Date(), u, r[5], r[6], Number(r[8]), 'Pending', '', 'hd-inv-' + String(r[0]) + '-' + u, Number(r[7]) || 0, String(r[3]), Number(r[11]) || '', '']);
      made++;
    } catch (e) { errs.push(u + ': ' + String(e.message || e).slice(0, 80)); }
  });
  if (made || errs.length) Logger.log('Square items for open invoices: created ' + made + (errs.length ? '; could not create ' + errs.join(' | ') : ''));
  return { created: made, problems: errs };
}

/**
 * Staff confirmed a box is short and tapped "Notify Webami": emails Alliance's account manager what was missing, cc Forrest.
 * Recipients: Script Properties SHORTAGE_TO / SHORTAGE_CC (defaults below). Each invoice + box + product is reported only once (Shortages tab).
 */
var SHORTAGE_TO_DEFAULT = 'Katie.Curtis@aent.com';
var SHORTAGE_CC_DEFAULT = 'forrest@hunkydoryvinyl.com';
function shortageSend_(req, who) {
  var items = (req.items || []).slice(0, 80).map(function (x) {
    return { artist: clean_(x.artist), title: clean_(x.title), prod: clean_(x.prod), upc: clean_(x.upc), qty: Math.max(1, Number(x.qty) || 1),
      inv: clean_(x.inv), po: clean_(x.po), date: clean_(x.date), carton: clean_(x.carton) };
  }).filter(function (x) { return x.inv && (x.prod || x.upc); });
  if (!items.length) throw new Error('Nothing to report');
  var props = PropertiesService.getScriptProperties();
  var to = props.getProperty('SHORTAGE_TO') || SHORTAGE_TO_DEFAULT, cc = props.getProperty('SHORTAGE_CC') || SHORTAGE_CC_DEFAULT;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = ss_(), sh = ss.getSheetByName('Shortages') || ss.insertSheet('Shortages');
    if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, 8).setValues([['Timestamp', 'Who', 'Invoice', 'Box', 'Product #', 'Record', 'Qty', 'Key']]).setFontWeight('bold'); sh.setFrozenRows(1); }
    var seen = {};
    if (sh.getLastRow() > 1) sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { seen[String(r[0])] = 1; });
    var fresh = items.filter(function (x) { return !seen[x.inv + '|' + x.carton + '|' + (x.prod || x.upc)]; });
    if (!fresh.length) return { ok: true, already: true, sent: 0 };
    var f = fresh[0], dm = String(f.date).match(/^(\d{4})-(\d+)-(\d+)$/), date = dm ? (+dm[2]) + '/' + (+dm[3]) + '/' + dm[1].slice(2) : f.date;
    var list = fresh.map(function (x, i) {
      return (i + 1) + '. ' + x.artist + (x.title ? ' / ' + x.title : '') + ': ' + (x.prod ? x.prod : '') + (x.upc ? ' (UPC ' + x.upc + ')' : '') + (x.qty > 1 ? ', ' + x.qty + ' copies' : '');
    }).join('\n');
    var n = fresh.length;
    var body = 'Hi Katie,\n\nOur shipment on invoice ' + f.inv + ' (' + date + (f.po ? ', PO ' + f.po : '') + ') arrived. ' +
      (n === 1 ? 'One record' : n + ' records') + ' listed for ' + (f.carton ? 'carton ' + f.carton : 'this shipment') + ' ' + (n === 1 ? 'was' : 'were') + ' not in the box:\n\n' + list +
      '\n\nAll ' + (n === 1 ? 'was' : 'were') + ' billed on the invoice. Could you send ' + (n === 1 ? 'a replacement' : 'replacements') + ' or issue a credit?\n\nAccount 066847 (Hunky Dory, Raleigh)\n\nThanks,\nHunky Dory Records, Raleigh\n(box checked by ' + who + ')';
    var opts = { name: 'Hunky Dory Records', cc: cc };
    var reply = props.getProperty('SHOP_EMAIL'); if (reply) opts.replyTo = reply;
    MailApp.sendEmail(to, 'Short shipment: invoice ' + f.inv + ' (' + n + ' record' + (n === 1 ? '' : 's') + ' missing), acct 066847', body, opts);
    var now = new Date();
    sh.getRange(sh.getLastRow() + 1, 1, fresh.length, 8).setValues(fresh.map(function (x) {
      return [now, who, x.inv, x.carton, x.prod || x.upc, x.artist + ' - ' + x.title, x.qty, x.inv + '|' + x.carton + '|' + (x.prod || x.upc)];
    }));
    return { ok: true, sent: n };
  } finally { lock.releaseLock(); }
}

/** Runs every morning. Backordered titles still owed after 14 days are listed in one email (once each) so someone can chase Katie. */
function checkBackorders() {
  var props = PropertiesService.getScriptProperties();
  var to = props.getProperty('OVERDUE_TO') || props.getProperty('SHOP_EMAIL') || '';
  var ss = ss_(), sh = ss.getSheetByName('Backordered');
  if (!to || !sh || sh.getLastRow() < 2) return;
  var rg = sh.getRange(2, 1, sh.getLastRow() - 1, TABS.Backordered.length), rows = rg.getValues();
  var tz = ss.getSpreadsheetTimeZone(), today = new Date(), todayStr = Utilities.formatDate(today, tz, 'yyyy-MM-dd'), lines = [];
  rows.forEach(function (r) {
    if (r[9]) return;
    var d = new Date(dstr_(r[1]) + 'T12:00:00');
    if (isNaN(d) || (today - d) / 864e5 <= 14) return;
    lines.push(r[5] + (r[6] ? ' - ' + r[6] : '') + ' (' + r[8] + ' owed, PO ' + r[2] + ', first backordered on invoice ' + r[0] + ')');
    r[9] = todayStr;
  });
  if (!lines.length) return;
  MailApp.sendEmail(to, 'Hunky Dory Raleigh: ' + lines.length + ' backordered record' + (lines.length === 1 ? '' : 's') + ' still not shipped',
    'These titles have been backordered at Alliance (account ' + INVOICE_ACCOUNT + ') for more than 14 days:\n\n  ' + lines.join('\n  ') + '\n\nCall or email Katie Curtis to ask when they will ship or cancel them.', { name: 'Hunky Dory Records' });
  rg.setValues(rows);
}

/** Run once from the editor: reads invoice emails every 10 minutes and checks backorders every morning around 8. */
function installInvoiceTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { var f = t.getHandlerFunction(); if (f === 'ingestAllianceInvoices' || f === 'checkBackorders') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('ingestAllianceInvoices').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('checkBackorders').timeBased().everyDays(1).atHour(8).create();
  ingestAllianceInvoices(); // load anything already waiting
}

/**
 * Runs every morning. Any invoiced record still not scanned in after 14 days gets listed in one email
 * to Forrest and Bell (Script Property OVERDUE_TO, comma separated). Each line is only reported once.
 */
function checkOverdue() {
  var props = PropertiesService.getScriptProperties();
  var to = props.getProperty('OVERDUE_TO') || props.getProperty('SHOP_EMAIL') || '';
  var sh = ss_().getSheetByName('Expected');
  if (!to || !sh || sh.getLastRow() < 2) return;
  var rg = sh.getRange(2, 1, sh.getLastRow() - 1, 11), rows = rg.getValues();
  var tz = ss_().getSpreadsheetTimeZone(), today = new Date(), todayStr = Utilities.formatDate(today, tz, 'yyyy-MM-dd');
  var byInv = {}, hit = 0;
  rows.forEach(function (r) {
    var left = Number(r[8]) - Number(r[9] || 0);
    if (left <= 0 || r[10]) return;
    var d = new Date(dstr_(r[1]) + 'T12:00:00');
    if (isNaN(d) || (today - d) / 864e5 <= 14) return;
    (byInv[r[0]] = byInv[r[0]] || { date: dstr_(r[1]), lines: [] }).lines.push(r[5] + ' - ' + r[6] + (left > 1 ? ' (' + left + ' missing)' : ''));
    r[10] = todayStr; hit++;
  });
  if (!hit) return;
  var body = 'These records were on a Raleigh Alliance invoice (account 066847) but still have not been scanned in after 14 days.\n\n';
  Object.keys(byInv).forEach(function (k) {
    body += 'Invoice ' + k + ' (' + byInv[k].date + '):\n  ' + byInv[k].lines.join('\n  ') + '\n\n';
  });
  body += 'If a box is sitting somewhere, scan it in. If it never arrived, it is a claim with Alliance (claims must be made within 5 days of the invoice date, so call Katie Curtis now).\n';
  MailApp.sendEmail(to, 'Hunky Dory Raleigh: ' + hit + ' record' + (hit === 1 ? '' : 's') + ' invoiced but not received', body, { name: 'Hunky Dory Records' });
  rg.setValues(rows);
}

/** Run once from the editor: runs checkOverdue every morning around 8. */
function installOverdueTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'checkOverdue') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('checkOverdue').timeBased().everyDays(1).atHour(8).create();
}

/**
 * End-of-day supplies email. Reads today's "supplies" lines from the Log (restock requests and low-count alerts),
 * keeps the latest state per item (a cancelled request drops off), and sends ONE email only if something is open.
 * Supplies that already got their own "We're out" email today (supplyOut_) are not listed again as new.
 * Recipients: Script Property SUPPLY_TO (comma separated), else OVERDUE_TO, else SHOP_EMAIL.
 */
function sendSupplyDigest() {
  var to = supplyTo_();
  if (!to) return;
  var ss = ss_(), tz = ss.getSpreadsheetTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var sh = sheet_(ss, 'Log'), last = sh.getLastRow();
  if (last < 2) return;
  var from = Math.max(2, last - 499);
  var rows = sh.getRange(from, 1, last - from + 1, 6).getValues();
  var items = {}, order = [];
  rows.forEach(function (r) {
    var rd = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]);
    if (rd !== today || r[3] !== 'supplies') return;
    var d = {};
    try { d = JSON.parse(r[5] || '{}'); } catch (e) { return; }
    var name = clean_(d.item);
    if (!name) return;
    if (order.indexOf(name) < 0) order.push(name);
    if (d.cancelled) { items[name] = null; return; }
    if (d.mailed || (items[name] && items[name].mailed)) { items[name] = { mailed: true }; return; } // Bell already got its own email today
    items[name] = d.out ? 'we are out' : d.request
      ? 'restock requested' + (d.need && d.need.length ? ' (' + d.need.join(', ') + ')' : '')
      : (d.low ? 'running low' : 'running low (' + d.count + ' left, reorder at ' + d.reorderAt + ')');
  });
  var told = order.filter(function (n) { return items[n] && items[n].mailed; });
  var lines = order.filter(function (n) { return items[n] && !items[n].mailed; }).map(function (n) { return '- ' + n + ': ' + items[n]; });
  if (!lines.length) return;
  var body = 'Supplies flagged at Hunky Dory Raleigh today:\n\n' + lines.join('\n') +
    (told.length ? '\n\nAlready emailed to you today: ' + told.join(', ') + '.' : '') +
    '\n\nThe full list is on the Inventory page in HD Backstage, under Office supplies.';
  MailApp.sendEmail(to, 'Hunky Dory Raleigh: supplies to reorder (' + lines.length + ')', body, { name: 'Hunky Dory Records' });
}

/** Run once from the editor: sends the supplies email every evening around 9. */
function installSupplyDigestTrigger() {
  setSupplyRecipients();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'sendSupplyDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendSupplyDigest').timeBased().everyDays(1).atHour(21).create();
}

/** Who gets the evening supplies email (also run by installSupplyDigestTrigger). */
function setSupplyRecipients() {
  PropertiesService.getScriptProperties().setProperty('SUPPLY_TO', 'hunkydoryraleigh@gmail.com');
  Logger.log(PropertiesService.getScriptProperties().getProperty('SUPPLY_TO'));
}

/** Read-only check: Trove sheet vs Square. Logs counts; writes the TroveReview tab (Square Trove items in stock that are not on the sheet). */
function troveAudit() {
  var sh = ss_().getSheetByName('Trove');
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  var statusOf = {}, nm = {}, by = {};
  rows.forEach(function (r) {
    if (!(r[0] || r[1])) return;
    var st = String(r[7] || '').trim() || 'Active'; by[st] = (by[st] || 0) + 1;
    var code = String(r[5] || '').trim(); if (!code) return;
    statusOf[code] = st; nm[code] = r[0] + ' - ' + r[1];
  });
  Logger.log('SHEET status counts: ' + JSON.stringify(by));
  var items = [], cursor = null;
  do {
    var b = { category_ids: [TS.cat], limit: 100 }; if (cursor) b.cursor = cursor;
    var s = sq_('post', '/v2/catalog/search-catalog-items', b);
    (s.items || []).forEach(function (it) { (it.item_data.variations || []).forEach(function (v) { items.push({ id: v.id, sku: v.item_variation_data.sku, name: it.item_data.name, price: v.item_variation_data.price_money ? v.item_variation_data.price_money.amount / 100 : '' }); }); });
    cursor = s.cursor;
  } while (cursor);
  var qty = {};
  for (var j = 0; j < items.length; j += 100) {
    var body = { catalog_object_ids: items.slice(j, j + 100).map(function (x) { return x.id; }), location_ids: [SQ.loc], states: ['IN_STOCK'] }, cur = null;
    do { if (cur) body.cursor = cur; var c = sq_('post', '/v2/inventory/counts/batch-retrieve', body);
      (c.counts || []).forEach(function (k) { qty[k.catalog_object_id] = Number(k.quantity); }); cur = c.cursor; } while (cur);
  }
  var groups = {}, samples = {};
  items.forEach(function (x) {
    var st = statusOf[x.sku] || 'NOT ON SHEET', stock = qty[x.id] > 0 ? 'in stock' : 'no stock';
    var k = st + ' / ' + stock; groups[k] = (groups[k] || 0) + 1;
    if (!(/^active/i.test(st) && stock === 'in stock')) { (samples[k] = samples[k] || []).length < 6 && samples[k].push(x.sku + ' ' + x.name); }
  });
  Logger.log('SQUARE Trove category: ' + items.length + ' items. By sheet status / Square stock: ' + JSON.stringify(groups));
  Object.keys(samples).forEach(function (k) { Logger.log(k + ' e.g. ' + samples[k].join(' ; ')); });
  var rev = items.filter(function (x) { return !statusOf[x.sku] && qty[x.id] > 0; }).map(function (x) { return [x.sku, x.name, x.price, qty[x.id]]; });
  var ts = ss_().getSheetByName('TroveReview') || ss_().insertSheet('TroveReview');
  ts.clear(); ts.getRange(1, 1, 1, 4).setValues([['Square SKU', 'Square item name', 'Price', 'Square stock']]).setFontWeight('bold');
  if (rev.length) ts.getRange(2, 1, rev.length, 4).setValues(rev);
  Logger.log('TroveReview tab written: ' + rev.length + ' rows');
}

function dstr_(v) { return v instanceof Date ? Utilities.formatDate(v, 'UTC', 'yyyy-MM-dd') : String(v); }

/** Barcodes staff matched by hand (or Discogs matched): scanned code -> the UPC on the invoice. Shared by every iPad. */
function upcMap_() {
  var sh = ss_().getSheetByName('UpcMap'), out = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) out[String(r[0])] = String(r[1]); });
  return out;
}
function learnUpc_(req, who) {
  var a = String(req.scanned || '').replace(/\D/g, '').replace(/^0+/, ''), b = String(req.to || '').replace(/\D/g, '');
  if (!a || !b || a.length > 14 || b.length > 14) return false;
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = sheet_(ss_(), 'UpcMap');
    sh.getRange('A:B').setNumberFormat('@');
    if (upcMap_()[a]) return true;
    sh.appendRow([a, b, clean_(who), new Date()]);
  } finally { lock.releaseLock(); }
  return true;
}


/* ---------- Square sync: received records go straight into the Square catalog + stock ----------
 * Script Property needed: SQUARE_TOKEN (Square developer dashboard > your app > Production access token;
 * needs ITEMS_READ, ITEMS_WRITE, INVENTORY_READ, INVENTORY_WRITE). Until it is set, receipts just wait in the SquareSync tab.
 * Each scanned UPC: exists in Square -> add stock (un-archives it first if needed); new -> create the item, then add stock.
 * Safe to re-run: every stock change carries a fixed idempotency key, so a retry can never double-count.
 */
var SQ = { loc: 'L7WFX5VKQEQ29', cat: 'MC5G6VGYDMHIDS3QHHTIDZ76', tax: 'UIFR5UKZEUSS566Z644HZN6D', vendor: 'ZJSCSOCI6C2JMLMX', ver: '2025-10-16' };

/** Queue one row per scanned UPC (called inside the log lock, before applyReceived_ changes the counts). */
function sqQueue_(ss, got, now, prices) {
  if (!got || typeof got !== 'object') return;
  var ex = ss.getSheetByName('Expected'), info = {};
  if (ex && ex.getLastRow() > 1) ex.getRange(2, 1, ex.getLastRow() - 1, 12).getValues().forEach(function (r) { if (r[4] && !info[String(r[4])]) info[String(r[4])] = r; });
  var rows = [];
  Object.keys(got).forEach(function (u) {
    var n = Math.floor(Number(got[u]) || 0), r = info[String(u)];
    if (n < 1 || !r) return;
    rows.push([now, String(u), r[5], r[6], n, 'Pending', '', 'hd-recv-' + now.getTime() + '-' + u, Number(r[7]) || 0, String(r[3]), Number(r[11]) || '', (prices && Number(prices[u]) > 0) ? Math.round(Number(prices[u])) : '']);
  });
  if (!rows.length) return;
  var sh = ss.getSheetByName('SquareSync');
  if (!sh) { sh = ss.insertSheet('SquareSync'); sh.getRange(1, 1, 1, TABS.SquareSync.length).setValues([TABS.SquareSync]).setFontWeight('bold'); sh.setFrozenRows(1); }
  sh.getRange('B:B').setNumberFormat('@'); sh.getRange('J:J').setNumberFormat('@');
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/** Records scanned that were on no invoice (staff added artist/title/price): queue them for Square like any other receipt. SKU = the barcode. */
function sqQueueExtras_(ss, extras, now) {
  if (!extras || !extras.length) return;
  var rows = [];
  extras.forEach(function (e) {
    var u = String(e.upc || '').replace(/\D/g, ''), n = Math.floor(Number(e.qty) || 1), price = Math.round(Number(e.price) || 0);
    if (!u || price < 1) return;
    // The sync prices as ceil(MSRP)+1, so store price-1 to land on exactly the price staff typed.
    rows.push([now, u, clean_(e.artist), clean_(e.title), n, 'Pending', '', 'hd-recv-' + now.getTime() + '-x-' + u, price - 1, u, '', '']);
  });
  if (!rows.length) return;
  var sh = ss.getSheetByName('SquareSync');
  if (!sh) { sh = ss.insertSheet('SquareSync'); sh.getRange(1, 1, 1, TABS.SquareSync.length).setValues([TABS.SquareSync]).setFontWeight('bold'); sh.setFrozenRows(1); }
  sh.getRange('B:B').setNumberFormat('@'); sh.getRange('J:J').setNumberFormat('@');
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function sq_(method, path, body) {
  var tok = PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN');
  if (!tok) throw new Error('SQUARE_TOKEN not set');
  var r = UrlFetchApp.fetch('https://connect.squareup.com' + path, { method: method, contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + tok, 'Square-Version': SQ.ver }, payload: body ? JSON.stringify(body) : undefined });
  var j = JSON.parse(r.getContentText() || '{}');
  if (r.getResponseCode() >= 300) throw new Error((j.errors || []).map(function (e) { return e.detail || e.code; }).join('; ') || ('HTTP ' + r.getResponseCode()));
  return j;
}

/** Push every Pending/Error row to Square. Runs after each receipt and hourly (installSquareTrigger). */
function squareSync() {
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return;
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = ss_().getSheetByName('SquareSync');
    if (!sh || sh.getLastRow() < 2) return;
    var rg = sh.getRange(2, 1, sh.getLastRow() - 1, 12), rows = rg.getValues();
    var todo = rows.filter(function (r) { return r[5] !== 'Done'; });
    if (!todo.length) return;
    var upcs = todo.map(function (r) { return String(r[1]); }).filter(function (u, i, a) { return a.indexOf(u) === i; });
    var found = {}, items = {};
    for (var i = 0; i < upcs.length; i += 50) {
      var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], include_related_objects: true,
        query: { set_query: { attribute_name: 'upc', attribute_values: upcs.slice(i, i + 50) } } });
      (res.objects || []).forEach(function (o) { found[o.item_variation_data.upc] = o; });
      (res.related_objects || []).forEach(function (o) { if (o.type === 'ITEM') items[o.id] = o; });
    }
    rows.forEach(function (r) {
      if (r[5] === 'Done') return;
      try {
        var u = String(r[1]), v = found[u];
        if (!v) { v = sqCreate_(r); found[u] = v; r[6] = v.noCost ? 'Created new item, NO COST (none on invoice line): add it in Square' : 'Created new item with cost'; }
        else {
          var it = items[v.item_variation_data.item_id];
          if (it && it.item_data.is_archived) { it.item_data.is_archived = false; sq_('post', '/v2/catalog/object', { idempotency_key: r[7] + '-un', object: it }); r[6] = 'Restored archived item'; }
          else r[6] = 'Added stock';
          // Staff chose "Use new price" on the iPad for a record already in Square: change the price (explicit choice only).
          if (Number(r[11]) > 0) {
            var vo = JSON.parse(JSON.stringify(v)); vo.item_variation_data.price_money = { amount: Math.round(Number(r[11]) * 100), currency: 'USD' };
            sq_('post', '/v2/catalog/object', { idempotency_key: r[7] + '-price', object: vo });
            r[6] += '; price set to $' + Number(r[11]);
          }
        }
        sq_('post', '/v2/inventory/changes/batch-create', { idempotency_key: r[7], changes: [{ type: 'ADJUSTMENT', adjustment: {
          catalog_object_id: v.id, from_state: 'NONE', to_state: 'IN_STOCK', location_id: SQ.loc, quantity: String(r[4]), occurred_at: new Date().toISOString() } }] });
        r[5] = 'Done';
      } catch (err) { r[5] = 'Error'; r[6] = String(err.message || err).slice(0, 200); }
    });
    rg.setValues(rows);
  } finally { lock.releaseLock(); }
}

/** New catalog item in the house style: "Artist: Title", SKU = product #, price = MSRP rounded up + $1, New Records, taxed, Raleigh only. */
function sqCreate_(r) {
  var price = Math.round((Math.ceil(Number(r[8])) + 1) * 100);
  if (!(price > 100)) throw new Error('No MSRP on the invoice line, so no price. Add the item in Square by hand.');
  var res = sq_('post', '/v2/catalog/object', { idempotency_key: r[7] + '-new', object: { type: 'ITEM', id: '#i', present_at_all_locations: false, present_at_location_ids: [SQ.loc],
    item_data: { name: String(r[2]) + ': ' + String(r[3]), tax_ids: [SQ.tax], categories: [{ id: SQ.cat }], variations: [{ type: 'ITEM_VARIATION', id: '#v', present_at_all_locations: false,
      present_at_location_ids: [SQ.loc], item_variation_data: { item_id: '#i', name: '', sku: String(r[9]), upc: String(r[1]), pricing_type: 'FIXED_PRICING',
        price_money: { amount: price, currency: 'USD' }, track_inventory: true } }] } } });
  var v = res.catalog_object.item_data.variations[0];
  if (Number(r[10]) > 0) sq_('post', '/v2/catalog/object', { idempotency_key: r[7] + '-cost', object: { type: 'ITEM_VARIATION_VENDOR_INFO', id: '#c',
    present_at_all_locations: false, present_at_location_ids: [SQ.loc], item_variation_vendor_info_data: { ordinal: 1,
      price_money: { amount: Math.round(Number(r[10]) * 100), currency: 'USD' }, item_variation_id: v.id, vendor_id: SQ.vendor } } });
  else v.noCost = true;
  return v;
}

/* ---------- Used / New / CD records -> Square ----------
 * Every Used, New and CD record added in the app puts itself in Square: one item per album ("Artist: Title"), one price option (variation) per price, stock +1.
 * Used -> Used Records category, New -> New Records, CD -> "CDs" (created under Records the first time). Taxed, Raleigh only.
 * Returns {ok, note, code}: code is the barcode Square has for this copy (an item that was already there keeps its own), so the label prints that one. A Square problem never blocks the record (the Records tab row is already saved). */
var SQR = { parent: 'EDTVLXKHJTMPC5NCTYV2GEVR', used: 'KAGWWNRYA2ERK3ULPNFMCV2C', neu: 'MC5G6VGYDMHIDS3QHHTIDZ76' };

function sqRecCat_(type) {
  if (type === 'Used') return SQR.used;
  if (type === 'New') return SQR.neu;
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('SQ_CD_CAT');
  if (id) return id;
  var res = sq_('post', '/v2/catalog/search', { object_types: ['CATEGORY'], query: { exact_query: { attribute_name: 'name', attribute_value: 'CDs' } } });
  var f = (res.objects || []).filter(function (o) { return !o.is_deleted; })[0];
  if (!f) f = sq_('post', '/v2/catalog/object', { idempotency_key: Utilities.getUuid(), object: { type: 'CATEGORY', id: '#cds',
    category_data: { name: 'CDs', category_type: 'REGULAR_CATEGORY', parent_category: { id: SQR.parent }, is_top_level: false } } }).catalog_object;
  props.setProperty('SQ_CD_CAT', f.id);
  return f.id;
}

/** Merch / Snack / Other -> Square categories by name: Merch and Other -> "Merch", Snack -> "Food & Snacks" (same mapping as the Add stock flow). */
function sqMiscCat_(type) {
  var nm = type === 'Snack' ? 'Food & Snacks' : 'Merch', props = PropertiesService.getScriptProperties(), key = 'SQ_CAT_' + nm.replace(/\W/g, '');
  var id = props.getProperty(key);
  if (id) return id;
  var res = sq_('post', '/v2/catalog/search', { object_types: ['CATEGORY'], query: { exact_query: { attribute_name: 'name', attribute_value: nm } } });
  var f = (res.objects || []).filter(function (o) { return !o.is_deleted; })[0];
  if (!f) throw new Error('No "' + nm + '" category in Square');
  props.setProperty(key, f.id);
  return f.id;
}

function sqRecordAdd_(d) {
  var type = clean_(d.type), misc = ['Merch', 'Snack', 'Other'].indexOf(type) >= 0;
  if (['Used', 'New', 'CD'].indexOf(type) < 0 && !misc) return null;
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return { ok: false, note: 'Square is not connected' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var cat = misc ? sqMiscCat_(type) : sqRecCat_(type), name = misc ? clean_(d.artist) : clean_(d.artist) + ': ' + clean_(d.album), qty = misc ? String(Math.max(1, Math.min(999, Math.round(Number(d.qty) || 1)))) : '1', cents = Math.round(Number(d.price) * 100);
    if (!(cents > 0)) throw new Error('No price');
    var vname = clean_(d.variation) || (misc ? 'Regular' : type === 'Used' ? 'Used $' + Number(d.price) : type === 'CD' ? 'CD $' + Number(d.price) : 'New');
    var upc = /^\d{8,14}$/.test(clean_(d.barcode)) ? clean_(d.barcode) : '';
    var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM'], query: { exact_query: { attribute_name: 'name', attribute_value: name } } });
    var item = (res.objects || []).filter(function (o) {
      if (o.is_deleted || (o.item_data || {}).is_archived || (o.item_data || {}).name !== name) return false;
      return ((o.item_data.categories || []).concat(o.item_data.reporting_category ? [o.item_data.reporting_category] : [])).some(function (c) { return c.id === cat; });
    })[0];
    var vid, note, code = clean_(d.code), it2 = item;
    var v = item ? (item.item_data.variations || []).filter(function (x) { var vd = x.item_variation_data; return !x.is_deleted && vd.price_money && vd.price_money.amount === cents && (type !== 'Used' || /^Used/.test(vd.name || '')); })[0] : null;
    if (!v && upc) { // the same UPC under another spelling: at the same price it's the same record; at another price the new item goes in without the UPC, so one scan never finds two
      var ur = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], include_related_objects: true, query: { exact_query: { attribute_name: 'upc', attribute_value: upc } } });
      var live = {}; (ur.related_objects || []).forEach(function (o) { var here = (o.present_at_location_ids || []).indexOf(SQ.loc) >= 0 || (o.present_at_all_locations !== false && (o.absent_at_location_ids || []).indexOf(SQ.loc) < 0);
        if (o.type === 'ITEM' && here && !o.is_deleted && !(o.item_data || {}).is_archived) live[o.id] = o; });
      var same = (ur.objects || []).filter(function (o) { return !o.is_deleted && live[o.item_variation_data.item_id]; });
      v = same.filter(function (o) { var pm = o.item_variation_data.price_money; return pm && pm.amount === cents; })[0];
      if (v) it2 = live[v.item_variation_data.item_id];
      if (same.length) upc = '';
    }
    if (!v && code && sqSkusTaken_([code])[code]) code = randCode_(7, true); // two items never share a barcode
    if (v) {
      vid = v.id; note = 'Added ' + qty + ' to ' + vname + ' in Square';
      var has = v.item_variation_data.upc || v.item_variation_data.sku;
      if (has) code = has;
      else if (code) { // it had no barcode at all: give it this one
        if (sqSkusTaken_([code])[code]) code = randCode_(7, true);
        var vo = JSON.parse(JSON.stringify((it2.item_data.variations || []).filter(function (x) { return x.id === v.id; })[0] || v));
        vo.item_variation_data.sku = code;
        sq_('post', '/v2/catalog/object', { idempotency_key: Utilities.getUuid(), object: vo });
      }
    } else if (item) {
      var vars = item.item_data.variations || [];
      var r = sq_('post', '/v2/catalog/object', { idempotency_key: Utilities.getUuid(), object: { type: 'ITEM', id: item.id, version: item.version,
        present_at_all_locations: item.present_at_all_locations, present_at_location_ids: item.present_at_location_ids, item_data: Object.assign({}, item.item_data, {
          variations: vars.concat([{ type: 'ITEM_VARIATION', id: '#v', present_at_all_locations: false, present_at_location_ids: [SQ.loc],
            item_variation_data: { item_id: item.id, name: vname, sku: code, pricing_type: 'FIXED_PRICING', price_money: { amount: cents, currency: 'USD' }, track_inventory: true } }]) }) } });
      vid = (r.id_mappings || []).filter(function (m) { return m.client_object_id === '#v'; })[0].object_id; note = 'Added the ' + vname + ' price to the existing Square item';
    } else {
      var vd = { item_id: '#i', name: vname, sku: code, pricing_type: 'FIXED_PRICING', price_money: { amount: cents, currency: 'USD' }, track_inventory: true };
      if (upc) vd.upc = upc;
      var c = sq_('post', '/v2/catalog/object', { idempotency_key: Utilities.getUuid(), object: { type: 'ITEM', id: '#i', present_at_all_locations: false, present_at_location_ids: [SQ.loc],
        item_data: { name: name, tax_ids: [SQ.tax], categories: [{ id: cat }], reporting_category: { id: cat }, variations: [{ type: 'ITEM_VARIATION', id: '#v', present_at_all_locations: false, present_at_location_ids: [SQ.loc], item_variation_data: vd }] } } });
      vid = c.catalog_object.item_data.variations[0].id; note = 'Created in Square';
    }
    sq_('post', '/v2/inventory/changes/batch-create', { idempotency_key: Utilities.getUuid(), changes: [{ type: 'ADJUSTMENT', adjustment: {
      catalog_object_id: vid, from_state: 'NONE', to_state: 'IN_STOCK', location_id: SQ.loc, quantity: qty, occurred_at: new Date().toISOString() } }] });
    return { ok: true, note: note, code: code };
  } catch (e) { return { ok: false, note: String(e.message || e).slice(0, 160) }; }
  finally { lock.releaseLock(); }
}

/* ---------- Trove -> Square ----------
 * Every Trove record (Trove tab) becomes its own Square item: name "Artist: Title", SKU = its TT code, price = the Trove price, stock 1, category Treasure Trove.
 * Step 1: run troveSquarePreview() - lists what it WOULD create in the "TroveSync" tab (status Planned). Nothing is sent to Square.
 * Step 2: after approval, run troveSquareRun() - creates the Planned rows (safe to re-run; skips codes already in Square; picks up where it stopped).
 * New Trove records added in the app sync automatically. Sold records are skipped.
 */
var TS = { cat: 'RFY4M6FBLOC2W3ZJKAIN5AK7', head: ['Code', 'Artist', 'Title', 'Price', 'Trove status', 'Sync status', 'Square item', 'Note'] };

function troveSquarePreview() { troveSquareSync_(true); }
function troveSquareRun() { troveSquareSync_(false); }

function troveSquareSync_(preview) {
  if (!preview && !PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) throw new Error('SQUARE_TOKEN not set');
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = ss_(), tr = ss.getSheetByName('Trove');
    if (!tr || tr.getLastRow() < 2) return;
    var tab = ss.getSheetByName('TroveSync');
    if (!tab) { tab = ss.insertSheet('TroveSync'); tab.getRange(1, 1, 1, TS.head.length).setValues([TS.head]).setFontWeight('bold'); tab.setFrozenRows(1); }
    tab.getRange('A:A').setNumberFormat('@');
    var have = {};
    if (tab.getLastRow() > 1) tab.getRange(2, 1, tab.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0])] = true; });
    var add = [];
    tr.getRange(2, 1, tr.getLastRow() - 1, 9).getValues().forEach(function (r) {
      var code = String(r[5] || '').trim();
      if (!code || !(r[0] || r[1]) || have[code]) return;
      var st = String(r[7] || 'Active'), price = Number(r[3]) || 0, sold = /sold|removed/i.test(st);
      add.push([code, String(r[0]), String(r[1]), price || '', st, sold ? 'Skipped' : (price > 0 ? 'Planned' : 'Skipped'), '', sold ? 'Sold' : (price > 0 ? '' : 'No price')]);
    });
    if (add.length) tab.getRange(tab.getLastRow() + 1, 1, add.length, TS.head.length).setValues(add);
    if (preview) return;
    var rg = tab.getRange(2, 1, tab.getLastRow() - 1, TS.head.length), rows = rg.getValues(), t0 = Date.now();
    var todo = rows.filter(function (r) { return r[5] === 'Planned' || r[5] === 'Error'; });
    var found = {}, codes = todo.map(function (r) { return String(r[0]); });
    for (var i = 0; i < codes.length; i += 50) {
      var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], query: { set_query: { attribute_name: 'sku', attribute_values: codes.slice(i, i + 50) } } });
      (res.objects || []).forEach(function (o) { found[o.item_variation_data.sku] = o; });
    }
    todo.forEach(function (r) {
      if (Date.now() - t0 > 5 * 60 * 1000) return; // out of time: re-run to continue
      var code = String(r[0]);
      try {
        if (found[code]) { r[5] = 'Done'; r[6] = found[code].item_variation_data.item_id; r[7] = 'Already in Square'; return; }
        var res = sq_('post', '/v2/catalog/object', { idempotency_key: 'hd-trove-' + code + '-' + Date.now(), object: { type: 'ITEM', id: '#i', present_at_all_locations: false, present_at_location_ids: [SQ.loc],
          item_data: { name: String(r[1]) + ': ' + String(r[2]), tax_ids: [SQ.tax], categories: [{ id: TS.cat }], variations: [{ type: 'ITEM_VARIATION', id: '#v', present_at_all_locations: false,
            present_at_location_ids: [SQ.loc], item_variation_data: { item_id: '#i', name: '', sku: code, pricing_type: 'FIXED_PRICING',
              price_money: { amount: Math.round(Number(r[3]) * 100), currency: 'USD' }, track_inventory: true } }] } } });
        var v = res.catalog_object.item_data.variations[0];
        sq_('post', '/v2/inventory/changes/batch-create', { idempotency_key: 'hd-trove-' + code + '-stock-' + Date.now(), changes: [{ type: 'ADJUSTMENT', adjustment: {
          catalog_object_id: v.id, from_state: 'NONE', to_state: 'IN_STOCK', location_id: SQ.loc, quantity: '1', occurred_at: new Date().toISOString() } }] });
        r[5] = 'Done'; r[6] = res.catalog_object.id; r[7] = '';
      } catch (err) { r[5] = 'Error'; r[7] = String(err.message || err).slice(0, 200); }
    });
    rg.setValues(rows);
  } finally { lock.releaseLock(); }
}

function installSquareTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'squareSync') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('squareSync').timeBased().everyHours(1).create();
}

/** One-time: fill Unit cost on the 4 lines already in Expected. Run once from the editor. */
function backfillCosts() {
  var cost = { 'DEDO383C1.1': 19.83, 'PKFL872027.1': 24.47, 'ISCB002333701.1': 26.41, 'MERNB002349201.1': 24.55 };
  var sh = sheet_(ss_(), 'Expected');
  sh.getRange(1, 12).setValue('Unit cost').setFontWeight('bold');
  if (sh.getLastRow() < 2) return;
  var rg = sh.getRange(2, 1, sh.getLastRow() - 1, 12), rows = rg.getValues();
  rows.forEach(function (r) { if (!r[11] && cost[String(r[3])]) r[11] = cost[String(r[3])]; });
  rg.setValues(rows);
}

/* ---------- Trove: mark sold records ----------
 * Looks up every Active Trove record in Square by its TT code (SKU). If the Square item exists but has no stock left,
 * (or the item is archived), the record is gone: its Status in the Trove tab becomes "Sold" and it drops off the scan list.
 * Runs when the app loads the Trove list (at most once every 5 minutes). Never writes to Square. */
function troveSoldSync_(force) {
  var cache = CacheService.getScriptCache();
  if (!force && cache.get('trovesold')) return 0;
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return 0;
  var sh = ss_().getSheetByName('Trove');
  if (!sh || sh.getLastRow() < 2) return 0;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues(), idx = {}, codes = [];
  rows.forEach(function (r, n) {
    var code = String(r[5] || '').trim(), st = String(r[7] || 'Active');
    if (code && /^(active|)$/i.test(st.trim())) { idx[code] = n; codes.push(code); }
  });
  var varId = {}, varItem = {}, archived = {};
  for (var i = 0; i < codes.length; i += 50) {
    var res = sq_('post', '/v2/catalog/search', { object_types: ['ITEM_VARIATION'], include_related_objects: true, query: { set_query: { attribute_name: 'sku', attribute_values: codes.slice(i, i + 50) } } });
    (res.related_objects || []).forEach(function (o) { if (o.type === 'ITEM' && o.item_data && o.item_data.is_archived) archived[o.id] = true; });
    (res.objects || []).forEach(function (o) { varId[o.id] = o.item_variation_data.sku; varItem[o.id] = o.item_variation_data.item_id; });
  }
  var ids = Object.keys(varId), inStock = {};
  for (var j = 0; j < ids.length; j += 100) {
    var body = { catalog_object_ids: ids.slice(j, j + 100), location_ids: [SQ.loc], states: ['IN_STOCK'] }, cur = null;
    do {
      if (cur) body.cursor = cur;
      var c = sq_('post', '/v2/inventory/counts/batch-retrieve', body);
      (c.counts || []).forEach(function (k) { if (Number(k.quantity) > 0) inStock[k.catalog_object_id] = true; });
      cur = c.cursor;
    } while (cur);
  }
  var sold = 0;
  ids.forEach(function (id) {
    if (inStock[id] && !archived[varItem[id]]) return; // archived in Square counts as gone
    var n = idx[varId[id]];
    if (n === undefined) return;
    sh.getRange(n + 2, 8).setValue('Sold'); sold++;
  });
  cache.put('trovesold', '1', 300);
  return sold;
}
/** Run once by hand to check right now. */
function troveSoldNow() { Logger.log(troveSoldSync_(true) + ' records marked Sold'); }

/* =====================================================================================
 * CUSTOMER REQUESTS: one shared list (Requests tab) for the website's Request Line and the in-store tile.
 * Flow: New > Quoted (price entered; Forrest contacts the customer himself) > Ordered (customer said yes)
 *       > Waiting for pickup (arrived; held 10 days) > Picked up.   Closed = declined, can't get it, or no reply in 14 days.
 * Every shop's requests are stored (Shop column); a manager PIN only sees and changes the shop set in Script Property SHOP (default Raleigh).
 * Managers are rows in the Staff tab with Role = manager (third column).
 * ===================================================================================== */
var SHOPS = ['Raleigh', 'Cary', 'Durham', 'Apex'];
var QUOTE_EXPIRE_DAYS = 14, HOLD_DAYS = 10, HOLD_REMIND_DAY = 8;
var RQ = { ID: 0, CREATED: 1, SOURCE: 2, SHOP: 3, NAME: 4, PHONE: 5, EMAIL: 6, ARTIST: 7, ALBUM: 8, FORMAT: 9, NOTES: 10, STATUS: 11,
           CHANGED: 12, QUOTE: 13, QNOTE: 14, BY: 15, HOLD: 16, REASON: 17, REMINDED: 18 };
var EMAIL_RE_ = /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/;

function myShop_() { return PropertiesService.getScriptProperties().getProperty('SHOP') || 'Raleigh'; }
function phoneFmt_(v) {
  var dg = String(v || '').replace(/\D/g, '');
  if (dg.length === 11 && dg.charAt(0) === '1') dg = dg.slice(1);
  return dg.length === 10 ? '(' + dg.slice(0, 3) + ') ' + dg.slice(3, 6) + '-' + dg.slice(6) : clean_(v);
}
function firstName_(n) { return String(n || '').trim().split(/\s+/)[0] || 'there'; }

/** Appends one row per record. web=true applies the website's stricter rules (phone and email both required, terms ticked). */
function addRequests_(ss, source, shop, who, d, now, web) {
  var name = clean_(d.name), phone = clean_(d.phone), email = clean_(d.email);
  if (SHOPS.indexOf(shop) < 0) throw new Error('Pick a shop');
  if (!name) throw new Error('Name is required');
  if (web) {
    if (String(phone).replace(/\D/g, '').length < 10) throw new Error('A 10-digit phone number is required');
    if (!EMAIL_RE_.test(email)) throw new Error('A valid email is required');
    if (d.terms !== true) throw new Error('Please agree to the request terms');
  } else {
    if (!(phone || email)) throw new Error('Phone or email is required');
    if (email && !EMAIL_RE_.test(email)) throw new Error('That email does not look right');
  }
  var items = (d.items && d.items.length ? d.items : [d]).slice(0, 10);
  var sh = sheet_(ss, 'Requests');
  var rows = items.map(function (it) {
    var artist = clean_(it.artist), album = clean_(it.album);
    if (!artist || !album) throw new Error('Artist and album are required');
    var row = new Array(19).fill('');
    row[RQ.ID] = 'R' + Utilities.getUuid().replace(/-/g, '').slice(0, 7).toUpperCase();
    row[RQ.CREATED] = now; row[RQ.SOURCE] = source; row[RQ.SHOP] = shop; row[RQ.NAME] = name;
    row[RQ.PHONE] = phoneFmt_(phone); row[RQ.EMAIL] = email; row[RQ.ARTIST] = artist; row[RQ.ALBUM] = album;
    row[RQ.FORMAT] = ['Vinyl', 'CD', 'Cassette', 'Tape', 'Other'].indexOf(clean_(it.format)) >= 0 ? clean_(it.format) : 'Vinyl';
    row[RQ.NOTES] = clean_(it.notes); row[RQ.STATUS] = 'New'; row[RQ.CHANGED] = now; row[RQ.BY] = who;
    return row;
  });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  return rows;
}

/** Website Request Line posts here with no PIN: {action:'webrequest', shop, name, phone, email, terms, items:[{artist,album,format,notes}], hp}. */
function webRequest_(req) {
  if (clean_(req.hp)) return { ok: true }; // honeypot ("leave this empty") filled in: a bot. Pretend it worked, save nothing.
  var cache = CacheService.getScriptCache();
  var day = 'webreq-' + Utilities.formatDate(new Date(), 'UTC', 'yyyyMMdd');
  var n = Number(cache.get(day) || 0);
  if (n >= 100) return { ok: false, error: 'Too many requests today. Please stop by the shop.' };
  var em = clean_(req.email).toLowerCase(), ek = 'webmail-' + em;
  if (Number(cache.get(ek) || 0) >= 5) return { ok: false, error: 'Too many requests from this email today.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  var rows;
  try {
    rows = addRequests_(ss_(), 'Web', clean_(req.shop), 'Website', req, new Date(), true);
    cache.put(day, String(n + 1), 86400); cache.put(ek, String(Number(cache.get(ek) || 0) + 1), 86400);
  } catch (err) {
    return { ok: false, error: String(err.message || err) };
  } finally {
    lock.releaseLock();
  }
  try { sendRequestConfirmation_(rows); } catch (err) { /* the request is saved even if the email fails */ }
  return { ok: true, count: rows.length };
}

function sendRequestConfirmation_(rows) {
  var r = rows[0], to = String(r[RQ.EMAIL] || '');
  if (!EMAIL_RE_.test(to)) return;
  var list = rows.map(function (x) { return '  • ' + x[RQ.ARTIST] + ', ' + x[RQ.ALBUM] + ' (' + x[RQ.FORMAT] + ')'; }).join('\n');
  sendAutoEmail_({
    to: to,
    subject: 'We got your request' + (rows.length > 1 ? 's' : '') + ': Hunky Dory Records ' + r[RQ.SHOP],
    body: 'Hi ' + firstName_(r[RQ.NAME]) + ',\n\nThanks for your request at Hunky Dory Records ' + r[RQ.SHOP] + ':\n\n' + list +
      '\n\nWe will contact you with a price quote. We do not order anything until you say yes. This is a request, not a guarantee.\n\nReply to this email if you have questions.\n\nHunky Dory Records'
  }, 'request', 'Website');
}

function requireManager_() { if (AUTH_ROLE_ !== 'manager') throw new Error('Managers only'); }

function reqObj_(row, rowNum) {
  var iso = function (v) { return v instanceof Date ? v.toISOString() : String(v || ''); };
  return { id: row[RQ.ID], row: rowNum, created: iso(row[RQ.CREATED]), source: row[RQ.SOURCE], shop: row[RQ.SHOP], name: row[RQ.NAME], phone: row[RQ.PHONE],
    email: row[RQ.EMAIL], artist: row[RQ.ARTIST], album: row[RQ.ALBUM], format: row[RQ.FORMAT], notes: row[RQ.NOTES], status: row[RQ.STATUS],
    changed: iso(row[RQ.CHANGED]), quote: row[RQ.QUOTE] === '' ? null : Number(row[RQ.QUOTE]), quoteNote: row[RQ.QNOTE], by: row[RQ.BY],
    holdUntil: iso(row[RQ.HOLD]), reason: row[RQ.REASON] };
}
function reqKey_(r) { return (String(r.artist) + '|' + String(r.album)).toLowerCase().replace(/[^a-z0-9|]/g, ''); }

/** Managers get EVERY request: all shops, every status, no date cutoff. Staff get only Ordered and Waiting for pickup for this shop, trimmed (name, record,
 *  price, hold date; phone only when there is no email on file, so they can call) so they can check people off at the counter. "asked" = open requests for the same record. */
function reqList_(req) {
  var isMgr = AUTH_ROLE_ === 'manager';
  var shop = myShop_(), sh = sheet_(ss_(), 'Requests');
  var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 19).getValues() : [];
  var out = [], open = {};
  vals.forEach(function (row, i) {
    var o = reqObj_(row, i + 2), closed = ['Picked up', 'Closed'].indexOf(o.status) >= 0;
    if (!isMgr) {
      if (row[RQ.SHOP] !== shop || ['Ordered', 'Waiting for pickup'].indexOf(o.status) < 0) return;
      var hasEmail = EMAIL_RE_.test(String(o.email));
      o = { id: o.id, shop: o.shop, name: o.name, artist: o.artist, album: o.album, format: o.format, status: o.status, quote: o.quote,
            holdUntil: o.holdUntil, changed: o.changed, hasEmail: hasEmail, phone: hasEmail ? '' : o.phone };
    }
    if (!closed) open[o.shop + '|' + reqKey_(o)] = (open[o.shop + '|' + reqKey_(o)] || 0) + 1;
    out.push(o);
  });
  out.forEach(function (o) { o.asked = open[o.shop + '|' + reqKey_(o)] || 0; });
  return out;
}

var REQ_MOVES_ = { // action: [from statuses, new status]
  quote:    [['New', 'Quoted'], 'Quoted'],
  accepted: [['Quoted'], 'Ordered'],
  declined: [['Quoted'], 'Closed'],
  cantget:  [['New', 'Quoted', 'Ordered'], 'Closed'],
  arrived:  [['Ordered'], 'Waiting for pickup'],
  setaside: [['New', 'Quoted', 'Ordered'], 'Waiting for pickup'], // a scanned copy is set aside for them; no email goes out
  pickedup: [['Waiting for pickup'], 'Picked up']
};

/** Staff may only mark Picked up and Arrived (receiving); managers can do every step. {ids:[...], op:'quote'|'accepted'|'declined'|'cantget'|'arrived'|'pickedup', price, note}. Several ids = the same record asked for by several people. */
function reqUpdate_(req, who) {
  var op = clean_(req.op), mv = REQ_MOVES_[op], setSt = op === 'setstatus' ? clean_(req.status) : '';
  if (AUTH_ROLE_ !== 'manager' && op !== 'pickedup' && op !== 'arrived' && op !== 'setaside') throw new Error('Managers only'); // staff: check people off, and mark arrivals from receiving
  if (setSt && ['New', 'Quoted', 'Ordered', 'Waiting for pickup', 'Picked up', 'Closed'].indexOf(setSt) < 0) throw new Error('Unknown status');
  if (!mv && !setSt) throw new Error('Unknown request action');
  var ids = (req.ids || []).map(String).slice(0, 25);
  if (!ids.length) throw new Error('No request chosen');
  var price = Number(req.price);
  if (op === 'quote' && !(price > 0)) throw new Error('Enter the quoted price');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  var changed = [], shop = myShop_(), now = new Date(), mails = [];
  try {
    var ss = ss_(), sh = sheet_(ss, 'Requests');
    var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 19).getValues() : [];
    vals.forEach(function (row, i) {
      if (ids.indexOf(String(row[RQ.ID])) < 0) return;
      if (AUTH_ROLE_ !== 'manager' && row[RQ.SHOP] !== shop) throw new Error('That request belongs to another shop'); // managers work every shop's list
      if (!setSt && mv[0].indexOf(row[RQ.STATUS]) < 0) throw new Error(row[RQ.ARTIST] + ' is ' + row[RQ.STATUS] + ', so that step is not allowed');
      var ns = setSt || mv[1], was = row[RQ.STATUS];
      row[RQ.STATUS] = ns; row[RQ.CHANGED] = now; row[RQ.BY] = who;
      if (setSt) { // manager sets the status directly: no emails
        if (ns === 'Waiting for pickup') { row[RQ.HOLD] = new Date(now.getTime() + HOLD_DAYS * 86400000); row[RQ.REMINDED] = 'manual'; } else if (was === 'Waiting for pickup') row[RQ.HOLD] = '';
        row[RQ.REASON] = ns === 'Closed' ? (row[RQ.REASON] || 'Closed by manager') : '';
      }
      if (op === 'quote') { row[RQ.QUOTE] = price; row[RQ.QNOTE] = clean_(req.note); }
      if (op === 'declined') row[RQ.REASON] = 'Customer declined the quote';
      if (op === 'cantget') row[RQ.REASON] = "Can't get it";
      if (op === 'arrived') { var h = new Date(now.getTime() + HOLD_DAYS * 86400000); row[RQ.HOLD] = h; row[RQ.REMINDED] = ''; }
      sh.getRange(i + 2, 1, 1, 19).setValues([row]);
      changed.push(row);
      sheet_(ss, 'Log').appendRow([now, Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'), who, 'reqstatus',
        'Request ' + row[RQ.NAME] + ' (' + row[RQ.ARTIST] + ' - ' + row[RQ.ALBUM] + '): ' + ns, JSON.stringify({ id: row[RQ.ID], op: op })]);
    });
    if (!changed.length) throw new Error('Request not found');
  } finally { lock.releaseLock(); }
  if (op === 'arrived' || op === 'cantget') {
    var byCust = {};
    changed.forEach(function (r) { if (EMAIL_RE_.test(String(r[RQ.EMAIL]))) (byCust[r[RQ.EMAIL]] = byCust[r[RQ.EMAIL]] || []).push(r); });
    Object.keys(byCust).forEach(function (em) { try { (op === 'arrived' ? sendArrival_ : sendCantGet_)(byCust[em]); } catch (e) { /* status already saved */ } });
  }
  return changed.map(function (r) { return { id: r[RQ.ID], status: r[RQ.STATUS] }; });
}

function dateLong_(d) { return Utilities.formatDate(d, 'America/New_York', 'EEEE, MMMM d'); }
function sendArrival_(rows) {
  var r = rows[0], one = rows.length === 1, hold = rows[0][RQ.HOLD] instanceof Date ? rows[0][RQ.HOLD] : new Date(rows[0][RQ.HOLD]);
  var list = rows.map(function (x) { return '  • ' + x[RQ.ARTIST] + ', ' + x[RQ.ALBUM]; }).join('\n');
  sendAutoEmail_({ to: r[RQ.EMAIL],
    subject: one ? "It's in: " + r[RQ.ARTIST] + ', ' + r[RQ.ALBUM] : 'Your ' + rows.length + ' records are in',
    body: 'Hi ' + firstName_(r[RQ.NAME]) + ',\n\n' + (one ? 'Your record is' : 'Your records are') + ' in at Hunky Dory Records ' + r[RQ.SHOP] + ':\n\n' + list +
      '\n\nWe will hold ' + (one ? 'it' : 'them') + ' for you through ' + dateLong_(hold) + '. Reply to this email if you would like to cancel.\n\nHunky Dory Records' }, 'request', 'Backstage');
}
function sendCantGet_(rows) {
  // One friendly email per customer, no matter how many of their records we could not get.
  var r = rows[0], one = rows.length === 1;
  var list = rows.map(function (x) { return '  • ' + x[RQ.ARTIST] + ', ' + x[RQ.ALBUM]; }).join('\n');
  sendAutoEmail_({ to: r[RQ.EMAIL],
    subject: 'Update on your record request' + (one ? ': ' + r[RQ.ARTIST] + ', ' + r[RQ.ALBUM] : 's'),
    body: 'Hi ' + firstName_(r[RQ.NAME]) + ',\n\nThanks for your request at Hunky Dory Records ' + r[RQ.SHOP] + '. Unfortunately our supplier didn’t have ' + (one ? 'this one' : 'these') + ':\n\n' + list +
      '\n\nThere’s nothing you need to do and nothing to pay. We’ll keep an eye out, and if ' + (one ? 'it turns' : 'they turn') + ' up, or we find something close like another pressing, we’ll reach out. If you’d like us to look for something else, just reply to this email or ask at the shop.\n\nHunky Dory Records' }, 'request', 'Backstage');
}

/** Daily: quotes with no answer after 14 days close themselves; held records get a reminder on day 8. Run installRequestsTrigger() once. */
function requestsDaily() {
  var ss = ss_(), sh = sheet_(ss, 'Requests');
  if (sh.getLastRow() < 2) return;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 19).getValues(), now = new Date(), closed = 0, reminded = 0;
  vals.forEach(function (row, i) {
    var changed = new Date(row[RQ.CHANGED]).getTime(), dirty = false;
    if (row[RQ.STATUS] === 'Quoted' && now.getTime() - changed >= QUOTE_EXPIRE_DAYS * 86400000) {
      row[RQ.STATUS] = 'Closed'; row[RQ.REASON] = 'No response to quote (auto-closed)'; row[RQ.CHANGED] = now; row[RQ.BY] = 'Auto'; dirty = true; closed++;
    } else if (row[RQ.STATUS] === 'Waiting for pickup' && !row[RQ.REMINDED] && now.getTime() - changed >= HOLD_REMIND_DAY * 86400000 && EMAIL_RE_.test(String(row[RQ.EMAIL]))) {
      try {
        var hold = row[RQ.HOLD] instanceof Date ? row[RQ.HOLD] : new Date(row[RQ.HOLD]);
        sendAutoEmail_({ to: row[RQ.EMAIL], subject: 'Reminder: ' + row[RQ.ARTIST] + ', ' + row[RQ.ALBUM] + ' is waiting for you',
          body: 'Hi ' + firstName_(row[RQ.NAME]) + ',\n\nA reminder that ' + row[RQ.ARTIST] + ', ' + row[RQ.ALBUM] + ' is being held for you at Hunky Dory Records ' + row[RQ.SHOP] +
            ' through ' + dateLong_(hold) + '. Reply to this email if you would like to cancel.\n\nHunky Dory Records' }, 'request', 'Backstage');
        row[RQ.REMINDED] = now; dirty = true; reminded++;
      } catch (e) { /* tries again tomorrow */ }
    }
    if (dirty) sh.getRange(i + 2, 1, 1, 19).setValues([row]);
  });
  Logger.log(closed + ' quotes auto-closed, ' + reminded + ' pickup reminders sent');
}
function installRequestsTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'requestsDaily') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('requestsDaily').timeBased().everyDays(1).atHour(9).create();
}


/* =====================================================================================
 * CUSTOMER DROP-OFFS: one shared queue Bell works from.
 * Status: New > Offer made > Accepted | Declined > Paid > Done. Rows with no Status are old history (shown as Done, never changed).
 * Everyone signed in sees a trimmed list (no phone, email or amounts). Managers (Bell) see everything and make the offer, record the answer,
 * pay cash, or issue store credit as a Square gift card (once per drop-off, even if tapped twice).
 * Script Properties: DROPOFF_ALERT_TO (who is emailed about each new drop-off; falls back to REGISTER_ALERT_TO, then the script owner),
 * SQUARE_TOKEN (needs gift card write permission) for store credit.
 * ===================================================================================== */
var DR = { TS: 0, WHO: 1, NAME: 2, PHONE: 3, EMAIL: 4, ITEMS: 5, COUNT: 6, ID: 7, STATUS: 8, PAY: 9, LEFT: 10, OFFER: 11, SENT: 12, CHANGED: 13, BY: 14,
           LEFTDONE: 15, HIST: 16, CARD: 17, CARDOK: 18, PHOTO: 19, SHOP: 20, NOTE: 21, CASHO: 22, CREDO: 23, HASLEFT: 24, TERMS: 25 };
var DR_W = 26;

function dropSheet_() {
  var sh = sheet_(ss_(), 'DropOffs');
  if (sh.getMaxColumns() < DR_W) sh.insertColumnsAfter(sh.getMaxColumns(), DR_W - sh.getMaxColumns());
  if (String(sh.getRange(1, DR.ID + 1).getValue()) !== TABS.DropOffs[DR.ID] || String(sh.getRange(1, DR.TERMS + 1).getValue()) !== TABS.DropOffs[DR.TERMS]) sh.getRange(1, 1, 1, DR_W).setValues([TABS.DropOffs]).setFontWeight('bold');
  return sh;
}

/** Are there leftover records (ones we are not buying)? Bell ticks this when making the offer. Older rows without the box: Return means yes, Donate means no. */
function dropHasLeft_(row) {
  var v = String(row[DR.HASLEFT] || '');
  return v === 'Yes' ? true : v === 'No' ? false : row[DR.LEFT] === 'Return';
}

/** The offers on a drop-off: {cash, credit}. Older rows have only a single Offer + Pay. */
function dropOffers_(row) {
  var c = Number(row[DR.CASHO]) || 0, r = Number(row[DR.CREDO]) || 0;
  if (!c && !r && row[DR.OFFER] !== '' && Number(row[DR.OFFER]) > 0) { if (row[DR.PAY] === 'Cash') c = Number(row[DR.OFFER]); else r = Number(row[DR.OFFER]); }
  return { cash: c, credit: r };
}

function dropHist_(v) { try { var a = JSON.parse(String(v || '[]')); return Array.isArray(a) ? a : []; } catch (e) { return []; } }

function dropObj_(row, n, mgr) {
  var iso = function (v) { return v instanceof Date ? v.toISOString() : String(v || ''); };
  var legacy = !row[DR.STATUS];
  var o = { id: String(row[DR.ID] || 'L' + n), ts: iso(row[DR.TS]), who: String(row[DR.WHO]), name: String(row[DR.NAME]), items: String(row[DR.ITEMS]),
    pay: String(row[DR.PAY] || ''), left: String(row[DR.LEFT] || ''), status: legacy ? 'Done' : String(row[DR.STATUS]),
    sts: iso(row[DR.CHANGED] || row[DR.TS]), leftDone: row[DR.LEFTDONE] === 'Yes', legacy: legacy, hasCard: !!row[DR.CARD], hasPhoto: !!row[DR.PHOTO], shop: String(row[DR.SHOP] || ''), count: row[DR.COUNT] === '' ? '' : String(row[DR.COUNT]), note: String(row[DR.NOTE] || ''), termsAt: row[DR.TERMS] instanceof Date ? row[DR.TERMS].toISOString() : '', hasLeft: dropHasLeft_(row), cashOffer: dropOffers_(row).cash || '', creditOffer: dropOffers_(row).credit || '' };
  if (mgr) {
    o.phone = String(row[DR.PHONE] || ''); o.email = String(row[DR.EMAIL] || ''); o.offer = row[DR.OFFER] === '' ? '' : String(Number(row[DR.OFFER]));
    o.sent = iso(row[DR.SENT]); o.hist = dropHist_(row[DR.HIST]); o.photo = String(row[DR.PHOTO] || ''); o.cardOk = !!row[DR.CARDOK];
  }
  return o;
}

function dropList_() {
  var mgr = AUTH_ROLE_ === 'manager', sh = dropSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  var from = Math.max(2, last - 799), vals = sh.getRange(from, 1, last - from + 1, DR_W).getValues();
  var me = myShop_();
  return vals.map(function (r, i) { return [r, i]; }).filter(function (p) { return p[0][DR.NAME] && (mgr || !p[0][DR.SHOP] || p[0][DR.SHOP] === me); }).map(function (p) { return dropObj_(p[0], from + p[1], mgr); });
}

function dropAlert_(r) {
  var to = PropertiesService.getScriptProperties().getProperty('DROPOFF_ALERT_TO') || PropertiesService.getScriptProperties().getProperty('REGISTER_ALERT_TO') || Session.getEffectiveUser().getEmail();
  var body = 'A customer dropped off records at HD ' + myShop_() + '.\n\n' +
    'Customer: ' + r[DR.NAME] + '\nEmail: ' + r[DR.EMAIL] + '\nPhone: ' + (r[DR.PHONE] || 'none') + '\nWhat they dropped off: ' + r[DR.ITEMS] + '\n' + (r[DR.NOTE] ? 'Notes: ' + r[DR.NOTE] + '\n' : '') +
    'Wants to be paid in: ' + r[DR.PAY] + '\nRecords we do not want: ' + String(r[DR.LEFT]).toLowerCase() + '\nLogged by: ' + r[DR.WHO] + '\n' + (r[DR.PHOTO] ? 'Photo: ' + r[DR.PHOTO] + '\n' : '') +
    '\nMake the offer under Drop-off list in HD Backstage.';
  MailApp.sendEmail(to, 'New drop-off: ' + r[DR.NAME], body, { name: 'HD ' + myShop_() });
}

/**
 * Bell's summary email: ONE email on a schedule instead of instant alerts. Sections: Needs payment, Waiting on offer,
 * Waiting on pickup, New requests. Sends nothing when none of them has anything in it.
 * Settings (Project Settings > Script properties; the defaults below apply when blank):
 *   BELL_DIGEST_TO    who gets it (comma separated). Default: hunkydoryraleigh@gmail.com (the shop inbox).
 *   BELL_DIGEST_CC    cc (comma separated). Default: adamh@hunkydoryvinyl.com.
 *   BELL_DIGEST_DAYS  which days: daily | weekdays | mon,thu (any list of mon,tue,wed,thu,fri,sat,sun). Default: daily.
 *   BELL_DIGEST_HOUR  hour of day to send, 0-23 in the sheet's time zone. Default: 17 (5pm). Re-run installBellDigestTrigger after changing it.
 */
function sendBellDigest(force) {
  var props = PropertiesService.getScriptProperties(), ss = ss_(), tz = ss.getSpreadsheetTimeZone();
  var to = props.getProperty('BELL_DIGEST_TO') || 'hunkydoryraleigh@gmail.com';
  var cc = props.getProperty('BELL_DIGEST_CC') || 'adamh@hunkydoryvinyl.com';
  var daysPref = String(props.getProperty('BELL_DIGEST_DAYS') || 'daily').toLowerCase().replace(/\s+/g, '');
  var dow = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'][Number(Utilities.formatDate(new Date(), tz, 'u')) % 7];
  var allowed = daysPref === 'daily' ? ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'] : daysPref === 'weekdays' ? ['mon', 'tue', 'wed', 'thu', 'fri'] : daysPref.split(',');
  if (force !== true && allowed.indexOf(dow) < 0) return;
  var needPay = [], needOffer = [], needPickup = [], newReq = [], ago = function (d) { var n = Math.floor((Date.now() - new Date(d).getTime()) / 86400000); return n <= 0 ? 'today' : n === 1 ? '1 day ago' : n + ' days ago'; };
  var dsh = dropSheet_(), dl = dsh.getLastRow();
  if (dl > 1) dsh.getRange(2, 1, dl - 1, DR_W).getValues().forEach(function (r) {
    if (!r[DR.NAME]) return;
    var st = String(r[DR.STATUS]), nm = r[DR.NAME];
    if (st === 'New') needOffer.push('- ' + nm + ': ' + clean_(r[DR.ITEMS]).slice(0, 80) + ' (dropped off ' + ago(r[DR.TS]) + ')');
    else if (st === 'Accepted') needPay.push('- ' + nm + ': ' + dropMoney_(r[DR.OFFER]) + ' ' + (r[DR.PAY] === 'Cash' ? 'cash / digital' : 'store credit (issue the eGift card in Square POS to ' + r[DR.EMAIL] + ')'));
    else if ((st === 'Paid' || st === 'Declined') && dropHasLeft_(r) && r[DR.LEFTDONE] !== 'Yes') needPickup.push('- ' + nm + ': leftover records, ' + (r[DR.LEFT] === 'Donate' ? 'to donate' : 'customer to pick up'));
  });
  var rsh = sheet_(ss, 'Requests');
  if (rsh.getLastRow() > 1) rsh.getRange(2, 1, rsh.getLastRow() - 1, 19).getValues().forEach(function (r) {
    if (String(r[RQ.STATUS]) === 'New') newReq.push('- ' + r[RQ.ARTIST] + ', ' + r[RQ.ALBUM] + ' (' + r[RQ.NAME] + ', ' + ago(r[RQ.CREATED]) + ')');
  });
  var sec = function (t, a) { return a.length ? t + ' (' + a.length + ')\n' + a.join('\n') + '\n\n' : ''; };
  var body = sec('NEEDS PAYMENT', needPay) + sec('WAITING ON AN OFFER', needOffer) + sec('WAITING ON PICKUP', needPickup) + sec('NEW REQUESTS NEEDING A QUOTE', newReq);
  if (!body) return;
  var opts = { name: 'HD Backstage' }; if (cc) opts.cc = cc;
  MailApp.sendEmail(to, 'HD Backstage: ' + (needPay.length + needOffer.length + needPickup.length + newReq.length) + ' to look at', 'Here is what is waiting on you in Backstage.\n\n' + body + 'Open Backstage to take care of them.', opts);
}

/** Run once from the editor (and again after changing BELL_DIGEST_HOUR): schedules the summary at the chosen hour. */
function installBellDigestTrigger() {
  var hour = Number(PropertiesService.getScriptProperties().getProperty('BELL_DIGEST_HOUR'));
  if (!(hour >= 0 && hour <= 23)) hour = 17;
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'sendBellDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendBellDigest').timeBased().everyDays(1).atHour(hour).create();
}

/** The photo staff took at drop-off, as a base64 JPEG (any signed-in user). */
function dropPhoto_(req) {
  var id = clean_(req.id), sh = dropSheet_(), last = sh.getLastRow();
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, DR_W).getValues() : [];
  for (var i = 0; i < vals.length; i++) if (String(vals[i][DR.ID]) === id) {
    var m = /[-\w]{25,}/.exec(String(vals[i][DR.PHOTO] || ''));
    if (!m) return '';
    return Utilities.base64Encode(DriveApp.getFileById(m[0]).getBlob().getBytes());
  }
  throw new Error('Drop-off not found');
}

/** {id, op, amount}. Managers: offer, accepted, declined, paid (cash), credit (store credit gift card), undo. Any staff: leftdone, done. Returns the changed drop-off. */
function dropUpdate_(req, who) {
  var op = clean_(req.op), id = clean_(req.id);
  if (['offer', 'accepted', 'declined', 'paid', 'credit', 'undo'].indexOf(op) >= 0) requireManager_();
  else if (['leftdone', 'done'].indexOf(op) < 0) throw new Error('Unknown drop-off action');
  var amount = Math.round(Number(req.amount) * 100) / 100;
  var cashAmt = Math.round(Number(req.cash) * 100) / 100 || 0, credAmt = Math.round(Number(req.credit) * 100) / 100 || 0, newOffer = req.cash !== undefined || req.credit !== undefined;
  if (op === 'offer') {
    if (newOffer) { if (!(cashAmt > 0 || credAmt > 0)) throw new Error('Enter a store credit offer, a cash offer, or both'); if (cashAmt >= 100000 || credAmt >= 100000) throw new Error('That offer is too large'); }
    else if (!(amount > 0 && amount < 100000)) throw new Error('Enter the offer amount');
  }
  var FROM = { offer: ['New', 'Offer made'], accepted: ['Offer made'], declined: ['Offer made'], paid: ['Accepted'], credit: ['Accepted'], leftdone: ['Paid', 'Declined'], done: ['Paid', 'Declined'] };
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  var row, rowNum, now = new Date(), mail = null, card = null, acceptedAt = null, check = null;
  try {
    var ss = ss_(), sh = dropSheet_(), last = sh.getLastRow();
    var vals = last > 1 ? sh.getRange(2, 1, last - 1, DR_W).getValues() : [];
    for (var i = 0; i < vals.length; i++) if (String(vals[i][DR.ID]) === id) { row = vals[i]; rowNum = i + 2; break; }
    if (!row) throw new Error('Drop-off not found');
    var st = String(row[DR.STATUS]);
    if (!st) throw new Error('That is an old record and cannot be changed');
    var hist = dropHist_(row[DR.HIST]);
    if (op === 'undo') {
      if (!hist.length || st === 'New') throw new Error('Nothing to undo');
      if (row[DR.CARD]) throw new Error('A gift card was already issued, so this cannot be undone');
      row[DR.STATUS] = hist.pop(); row[DR.LEFTDONE] = '';
    } else if (op === 'leftdone') {
      if (FROM.leftdone.indexOf(st) < 0) throw new Error('Not ready for that step');
      row[DR.LEFTDONE] = row[DR.LEFTDONE] === 'Yes' ? '' : 'Yes';
      if (row[DR.LEFTDONE] === 'Yes') { hist.push(st); hist.push(req.how === 'Donated' ? 'Donated' : 'Picked up'); row[DR.STATUS] = 'Done'; } // picked up or donated: the drop-off is finished
    } else {
      if (FROM[op].indexOf(st) < 0) throw new Error('This drop-off is ' + st + ', so that step is not allowed');
      var ns = { offer: 'Offer made', accepted: 'Accepted', declined: 'Declined', paid: 'Paid', credit: 'Paid', done: 'Done' }[op];
      if (op === 'paid' && row[DR.PAY] !== 'Cash') throw new Error('This customer chose store credit');
      if (op === 'credit' && row[DR.PAY] !== 'Store credit') throw new Error('This customer chose cash');
      if (op === 'done' && st === 'Paid' && row[DR.LEFTDONE] !== 'Yes') throw new Error('Handle the leftover records first');
      if ((ns === 'Paid' || ns === 'Declined') && !dropHasLeft_(row)) { if (ns === 'Declined') hist.push('Declined'); ns = 'Done'; row[DR.LEFTDONE] = 'Yes'; } // nothing left to do: donated leftovers close the drop-off
      if (op === 'offer') {
        if (newOffer) { row[DR.CASHO] = cashAmt > 0 ? cashAmt : ''; row[DR.CREDO] = credAmt > 0 ? credAmt : ''; if (cashAmt > 0 && credAmt > 0) row[DR.OFFER] = ''; else { row[DR.PAY] = cashAmt > 0 ? 'Cash' : 'Store credit'; row[DR.OFFER] = cashAmt > 0 ? cashAmt : credAmt; } }
        else { row[DR.OFFER] = amount; row[DR.CASHO] = row[DR.PAY] === 'Cash' ? amount : ''; row[DR.CREDO] = row[DR.PAY] === 'Cash' ? '' : amount; }
        if (req.hasLeft !== undefined) row[DR.HASLEFT] = (req.hasLeft === true || req.hasLeft === 'true' || req.hasLeft === 'Yes') ? 'Yes' : 'No';
        row[DR.SENT] = now; mail = 'offer';
      }
      if (op === 'accepted') {
        var of = dropOffers_(row), ch = clean_(req.choice);
        if (of.cash && of.credit) { if (ch !== 'Cash' && ch !== 'Store credit') throw new Error('Pick cash or store credit'); row[DR.PAY] = ch; row[DR.OFFER] = ch === 'Cash' ? of.cash : of.credit; }
        else { row[DR.PAY] = of.cash ? 'Cash' : 'Store credit'; row[DR.OFFER] = of.cash || of.credit; }
        mail = 'accepted';
      }
      if (op === 'credit') { acceptedAt = row[DR.CHANGED]; } // staff issued the eGift card in Square POS themselves; Square emails it. Backstage only marks Paid, then checks Square read-only.
      if (st !== ns) hist.push(st);
      row[DR.STATUS] = ns;
    }
    row[DR.HIST] = JSON.stringify(hist.slice(-12)); row[DR.CHANGED] = now; row[DR.BY] = who;
    sh.getRange(rowNum, 1, 1, DR_W).setValues([row]);
    sheet_(ss, 'Log').appendRow([now, Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'), who, 'dropstatus', 'Drop-off ' + row[DR.ID] + ': ' + row[DR.STATUS], JSON.stringify({ id: id, op: op })]);
  } finally { lock.releaseLock(); }
  if (op === 'credit') { try { check = dropCheckCard_(row, acceptedAt); } catch (e) { check = { found: false, error: String(e.message || e).slice(0, 120) }; } }
  try { if (mail === 'offer') sendDropOffer_(row); } catch (e) { /* the step is saved; the customer email can be resent by hand */ }
  var out = dropObj_(row, rowNum, true); if (check) out.check = check; return out;
}

/** Read-only check after staff issue an eGift card in Square POS: looks for a gift card activation or load for this offer's amount since the offer was accepted. Square's API does not expose the recipient email, so this confirms amount and time, not the address. */
function dropCheckCard_(row, since) {
  var cents = Math.round(Number(row[DR.OFFER]) * 100), from = new Date((since instanceof Date ? since.getTime() : Date.now() - 6 * 3600000) - 3600000).toISOString();
  var j = sq_('GET', '/v2/gift-cards/activities?location_id=' + SQ.loc + '&begin_time=' + encodeURIComponent(from) + '&sort_order=DESC&limit=50');
  var hit = (j.gift_card_activities || []).filter(function (a) {
    var d = a.activate_activity_details || a.load_activity_details; var amt = d && d.amount_money && Number(d.amount_money.amount);
    return (a.type === 'ACTIVATE' || a.type === 'LOAD') && amt === cents;
  })[0];
  if (!hit) return { found: false };
  return { found: true, gan: String(hit.gift_card_gan || '').slice(-4), at: hit.created_at || '' };
}

/** (No longer used: staff issue the card in Square POS.) Creates and loads a Square digital gift card for the accepted offer. Safe to call twice: the card id is saved before loading, and both Square calls carry fixed idempotency keys. */
function dropIssueCard_(row, id) {
  var cents = Math.round(Number(row[DR.OFFER]) * 100);
  if (!(cents > 0)) throw new Error('No offer amount on this drop-off');
  var gid = '', gan = '';
  if (row[DR.CARD]) { var p = String(row[DR.CARD]).split('|'); gid = p[0]; gan = p[1] || ''; }
  else {
    var c = sq_('POST', '/v2/gift-cards', { idempotency_key: 'hd-drop-' + id, location_id: SQ.loc, gift_card: { type: 'DIGITAL' } }).gift_card || {};
    if (!c.id) throw new Error('Square did not create the gift card');
    gid = c.id; gan = c.gan || ''; row[DR.CARD] = gid + '|' + gan;
  }
  if (!row[DR.CARDOK]) {
    sq_('POST', '/v2/gift-cards/activities', { idempotency_key: 'hd-drop-act-' + id, gift_card_activity: { type: 'ACTIVATE', location_id: SQ.loc, gift_card_id: gid,
      activate_activity_details: { amount_money: { amount: cents, currency: 'USD' }, buyer_payment_instrument_ids: ['hd-dropoff-' + id], reference_id: id } } });
    row[DR.CARDOK] = new Date();
  }
  try { dropLinkCustomer_(row, gid); } catch (e) { /* card is issued; linking only helps the Store credit page */ }
  return { gid: gid, gan: gan, amount: cents / 100 };
}

/** Staff sheet: Name, PIN, Role, Email. Returns people who have an email and the names that do not. */
function staffMailInfo_() {
  var sh = ss_().getSheetByName('Staff'), people = [], missing = [];
  if (!sh || sh.getLastRow() < 2) return { count: 0, missing: [] };
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {
    var nm = String(r[0] || '').trim(), em = String(r[3] || '').trim();
    if (!nm) return;
    if (/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(em)) people.push({ name: nm, email: em }); else missing.push(nm);
  });
  return { count: people.length, missing: missing, people: people };
}

/** Managers only. mode 'group' = one email to everyone (addresses hidden in Bcc); 'each' = a separate email per person. */
function staffMail_(req, who) {
  var subject = String(req.subject || '').trim().slice(0, 150), body = String(req.message || '').trim().slice(0, 5000), mode = req.mode === 'each' ? 'each' : 'group';
  if (!subject || !body) throw new Error('Add a subject and a message');
  var info = staffMailInfo_(), people = info.people || [];
  if (!people.length) throw new Error('No staff emails on file yet');
  if (MailApp.getRemainingDailyQuota() < (mode === 'each' ? people.length : 1)) throw new Error('Not enough email left for today');
  var props = PropertiesService.getScriptProperties(), reply = props.getProperty('SHOP_EMAIL') || Session.getEffectiveUser().getEmail();
  var opts = { name: 'Hunky Dory Records', replyTo: reply }, sign = '\n\n' + who + ', Hunky Dory';
  if (mode === 'each') {
    people.forEach(function (p) { MailApp.sendEmail(p.email, subject, 'Hi ' + firstName_(p.name) + ',\n\n' + body + sign, opts); });
  } else {
    opts.bcc = people.map(function (p) { return p.email; }).join(',');
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, body + sign, opts);
  }
  sheet_(ss_(), 'Log').appendRow([new Date(), Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd'), who, 'staffmail', 'Emailed all staff (' + mode + '): ' + subject, JSON.stringify({ count: people.length })]);
  return people.length;
}

/** Store credit page: every active Square gift card, grouped by the customer it is linked to, plus loyalty points. Managers only. */
/** Square customer directory for Backstage v2 (view only). Cached 10 min so screens open fast. */
function squareCustomers_() {
  // The shop has thousands of Square customers. Pulling them all takes dozens of Square calls, so the list
  // is kept in the script cache in chunks for 6 hours and rebuilt by warmCustomers (installCustomersTrigger).
  // Without that, every iPad refresh re-pulled the whole list and Square rate-limited the shop.
  var cache = CacheService.getScriptCache(), n = +(cache.get('sqc_n') || 0);
  if (n) {
    var keys = []; for (var i = 0; i < n; i++) keys.push('sqc_' + i);
    var got = cache.getAll(keys), rows = [], whole = true;
    keys.forEach(function (k) { if (got[k]) rows = rows.concat(JSON.parse(got[k])); else whole = false; });
    if (whole) return rows;
  }
  if (cache.get('sqc_busy')) throw new Error('Square customers are still loading. Try again in a minute.');
  return buildCustomerCache_();
}

function buildCustomerCache_() {
  var cache = CacheService.getScriptCache();
  cache.put('sqc_busy', '1', 300);
  try {
    var out = [], cur = '', n = 0;
    do {
      var j = null;
      for (var t = 0; t < 6 && !j; t++) {
        try { j = sq_('POST', '/v2/customers/search', { limit: 100, cursor: cur || undefined }); }
        catch (e) { if (!/exceeded the number of requests|RATE_LIMIT/i.test(e.message) || t === 5) throw e; Utilities.sleep(3000 * (t + 1)); }
      }
      (j.customers || []).forEach(function (c) {
        out.push([c.id, ((c.given_name || '') + ' ' + (c.family_name || '')).trim() || c.company_name || '', c.phone_number || '', c.email_address || '']);
      });
      cur = j.cursor || ''; n++;
      if (cur) Utilities.sleep(150);
    } while (cur && n < 400);
    out.sort(function (a, b) { var x = (a[1] || a[3]).toLowerCase(), y = (b[1] || b[3]).toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; });
    var put = {}, k = 0;
    for (var i = 0; i < out.length; i += 600) put['sqc_' + (k++)] = JSON.stringify(out.slice(i, i + 600));
    put.sqc_n = String(k); cache.putAll(put, 21600);
    return out;
  } finally { cache.remove('sqc_busy'); }
}

/** Every 4 hours: rebuild the Square customer list so the iPads never wait on (or rate-limit) Square. */
function warmCustomers() { buildCustomerCache_(); }

/** Run once from the editor. */
function installCustomersTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'warmCustomers') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('warmCustomers').timeBased().everyHours(4).create();
  warmCustomers();
}

function creditList_() {
  var cards = [], cur = '', n = 0;
  do {
    var j = sq_('GET', '/v2/gift-cards?state=ACTIVE&limit=200' + (cur ? '&cursor=' + encodeURIComponent(cur) : ''));
    cards = cards.concat(j.gift_cards || []); cur = j.cursor || ''; n++;
  } while (cur && n < 10);
  var ids = {};
  cards.forEach(function (c) { (c.customer_ids || []).forEach(function (i) { ids[i] = 1; }); });
  var cust = {}, idList = Object.keys(ids);
  if (idList.length) {
    for (var k = 0; k < idList.length; k += 100) {
      var r = sq_('POST', '/v2/customers/bulk-retrieve', { customer_ids: idList.slice(k, k + 100) }).responses || {};
      Object.keys(r).forEach(function (i) { if (r[i].customer) cust[i] = r[i].customer; });
    }
  }
  var pts = {};
  try {
    var lc = '', m = 0;
    do {
      var lj = sq_('POST', '/v2/loyalty/accounts/search', { query: {}, limit: 200, cursor: lc || undefined });
      (lj.loyalty_accounts || []).forEach(function (a) { if (a.customer_id) pts[a.customer_id] = a.balance || 0; });
      lc = lj.cursor || ''; m++;
    } while (lc && m < 10);
  } catch (e) { /* loyalty may not be enabled; balances still show */ }
  var out = {};
  cards.forEach(function (c) {
    var cid = (c.customer_ids || [])[0] || '', key = cid || ('card-' + c.id), u = cust[cid] || {};
    if (!out[key]) {
      var nm = ((u.given_name || '') + ' ' + (u.family_name || '')).trim();
      out[key] = { id: key, name: nm || (cid ? (u.email_address || 'Square customer') : 'Card …' + String(c.gan || '').slice(-4)), phone: u.phone_number || '', email: u.email_address || '', bal: 0, pts: pts[cid] || 0, cards: [] };
    }
    out[key].bal += Number((c.balance_money || {}).amount || 0) / 100; out[key].cards.push(c.id);
  });
  return Object.keys(out).map(function (k) { return out[k]; }).sort(function (a, b) { return b.bal - a.bal; });
}

function creditHist_(cardIds) {
  var out = [];
  (cardIds || []).slice(0, 5).forEach(function (id) {
    var j = sq_('GET', '/v2/gift-cards/activities?gift_card_id=' + encodeURIComponent(id) + '&limit=50');
    (j.gift_card_activities || []).forEach(function (a) {
      var d = a.activate_activity_details || a.load_activity_details || a.redeem_activity_details || a.adjust_increment_activity_details || a.adjust_decrement_activity_details || a.refund_activity_details || {};
      var amt = Number((d.amount_money || {}).amount || 0) / 100, t = a.type, neg = t === 'REDEEM' || t === 'ADJUST_DECREMENT';
      var label = { ACTIVATE: 'Store credit issued', LOAD: 'Store credit added', REDEEM: 'Used at the register', REFUND: 'Refunded to the card', ADJUST_INCREMENT: 'Adjusted up', ADJUST_DECREMENT: 'Adjusted down' }[t];
      if (label) out.push({ ts: a.created_at, d: label, a: neg ? -amt : amt });
    });
  });
  return out.sort(function (a, b) { return a.ts < b.ts ? -1 : 1; });
}

/** Links a new gift card to the Square customer (found by email, else created) so the Store credit page can find it. */
function dropLinkCustomer_(row, gid) {
  var email = String(row[DR.EMAIL] || '').trim(), cid = '';
  if (email) { var f = sq_('POST', '/v2/customers/search', { query: { filter: { email_address: { exact: email } } } }).customers || []; if (f.length) cid = f[0].id; }
  if (!cid) {
    var nm = String(row[DR.NAME] || '').trim().split(/\s+/), ph = String(row[DR.PHONE] || '').replace(/\D/g, '');
    cid = sq_('POST', '/v2/customers', { idempotency_key: 'hd-drop-cust-' + row[DR.ID], given_name: nm.shift() || '', family_name: nm.join(' '), email_address: email || undefined, phone_number: ph.length >= 10 ? '+1' + ph.slice(-10) : undefined, reference_id: String(row[DR.ID]) }).customer.id;
  }
  sq_('POST', '/v2/gift-cards/' + gid + '/link-customer', { customer_id: cid });
}

function dropMoney_(n) { return '$' + Number(n).toFixed(2); }

/** Signed, per-offer token: changes whenever a new offer is sent, so an old link stops working. Secret is made once and kept in Script Properties. */
function dropToken_(row) {
  var props = PropertiesService.getScriptProperties(), sec = props.getProperty('DROPOFF_LINK_SECRET');
  if (!sec) { sec = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('DROPOFF_LINK_SECRET', sec); }
  var sent = row[DR.SENT] instanceof Date ? row[DR.SENT].getTime() : String(row[DR.SENT]);
  var raw = Utilities.computeHmacSha256Signature(String(row[DR.ID]) + '|' + sent + '|' + dropOffers_(row).cash + '|' + dropOffers_(row).credit, sec);
  return raw.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('').slice(0, 32);
}
function dropLink_(row, answer) {
  return ScriptApp.getService().getUrl() + '?drop=' + encodeURIComponent(row[DR.ID]) + '&t=' + dropToken_(row) + '&r=' + answer;
}
function dropPage_(title, msg, btn) {
  var h = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + title + '</title></head>' +
    '<body style="margin:0;font-family:-apple-system,Helvetica,Arial,sans-serif;background:#F6F6F5;color:#141414"><div style="max-width:460px;margin:12vh auto;padding:0 20px">' +
    '<div style="background:#fff;border-radius:16px;padding:28px;box-shadow:0 2px 10px rgba(0,0,0,.08)"><div style="font-weight:800;font-size:14px;letter-spacing:.08em;color:#FF6A1F">HUNKY DORY RECORDS</div>' +
    '<h1 style="font-size:26px;margin:10px 0 12px">' + title + '</h1><p style="font-size:18px;line-height:1.45;margin:0 0 ' + (btn ? '22' : '0') + 'px">' + msg + '</p>' + (btn || '') + '</div></div></body></html>';
  return HtmlService.createHtmlOutput(h).setTitle('Hunky Dory Records');
}
/** Tells Bell when an offer is accepted (payment is owed: cash or store credit) or declined. */
function dropAnswerAlert_(row, accepted, how) {
  var props = PropertiesService.getScriptProperties(), shop = myShop_();
  var to = props.getProperty('DROPOFF_ALERT_TO') || props.getProperty('REGISTER_ALERT_TO') || Session.getEffectiveUser().getEmail();
  var what = dropMoney_(row[DR.OFFER]) + ' ' + (row[DR.PAY] === 'Cash' ? 'cash' : 'store credit');
  MailApp.sendEmail(to, accepted ? 'Payment needed: ' + row[DR.NAME] + ' accepted ' + what : 'Declined: ' + row[DR.NAME],
    row[DR.NAME] + (accepted ? ' accepted our ' + what + ' offer (' + how + '). Payment is needed.\n\nNext: log the records, then ' + (row[DR.PAY] === 'Cash' ? 'pay cash' : 'send the eGift card') + ' under Drop-offs in Backstage.' : ' declined our ' + dropMoney_(row[DR.OFFER]) + ' offer (' + how + ').\n\nNext: handle the leftover records under Drop-offs in Backstage.'), { name: 'HD ' + shop });
}
/** The customer's one-click answer from the offer email. First visit shows a confirm button (so mail scanners that open links cannot answer for them); the button answers. Works only while the drop-off is "Offer made". */
function dropReply_(q) {
  var id = clean_(q.drop), tok = String(q.t || ''), ans = q.r === 'decline' ? 'decline' : 'accept', choice = q.r === 'cash' ? 'Cash' : q.r === 'credit' ? 'Store credit' : '', shop = myShop_();
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  var row, rowNum, now = new Date(), done = false;
  try {
    var ss = ss_(), sh = dropSheet_(), last = sh.getLastRow(), vals = last > 1 ? sh.getRange(2, 1, last - 1, DR_W).getValues() : [];
    for (var i = 0; i < vals.length; i++) if (String(vals[i][DR.ID]) === id) { row = vals[i]; rowNum = i + 2; break; }
    if (!row || !tok || tok !== dropToken_(row)) return dropPage_('This link doesn’t work', 'It may be old or mistyped. Reply to our email or stop by the shop and we’ll sort it out.');
    var st = String(row[DR.STATUS]), of = dropOffers_(row), chosen = choice === 'Cash' ? of.cash : choice === 'Store credit' ? of.credit : 0, amt = dropMoney_(chosen || row[DR.OFFER]);
    if (ans === 'accept' && !chosen) return dropPage_('This link doesn’t work', 'It may be old or mistyped. Reply to our email or stop by the shop and we’ll sort it out.');
    if (st === 'Accepted' || st === 'Paid' || st === 'Done' && row[DR.PAY]) return dropPage_('Already answered', 'We have your answer on this offer. Reply to our email if you need to change anything.');
    if (st === 'Declined') return dropPage_('Already answered', 'We have your answer on this offer. Reply to our email if you need to change anything.');
    if (st !== 'Offer made') return dropPage_('This offer is no longer open', 'Reply to our email or stop by the shop and we’ll help.');
    var sent = row[DR.SENT] instanceof Date ? row[DR.SENT].getTime() : 0;
    if (sent && now.getTime() - sent > 14 * 86400000) return dropPage_('This offer has expired', 'Offers are open for 14 days. Reply to our email or stop by the shop and we’ll help.');
    if (String(q.go) !== '1') {
      var label = ans === 'accept' ? 'Yes, accept ' + amt + (choice === 'Cash' ? ' cash' : ' store credit') : 'No, decline the offer', col = ans === 'accept' ? '#FF6A1F' : '#141414';
      var btn = '<a href="' + ScriptApp.getService().getUrl() + '?drop=' + encodeURIComponent(id) + '&t=' + tok + '&r=' + q.r + '&go=1" target="_top" style="display:block;text-align:center;background:' + col + ';color:#fff;text-decoration:none;font-weight:800;font-size:20px;padding:18px;border-radius:14px">' + label + '</a>';
      return dropPage_(ans === 'accept' ? 'Accept our offer?' : 'Decline our offer?', ans === 'accept' ? 'You’re accepting <b>' + amt + '</b> ' + (choice === 'Cash' ? 'in cash' : 'in store credit') + ' for the records we are keeping. Tap below to confirm.' : 'Tap below to decline our offer.', btn);
    }
    var hist = dropHist_(row[DR.HIST]); hist.push(st);
    if (ans === 'accept') { row[DR.PAY] = choice; row[DR.OFFER] = chosen; }
    row[DR.STATUS] = ans === 'accept' ? 'Accepted' : (!dropHasLeft_(row) ? 'Done' : 'Declined'); if (ans !== 'accept' && !dropHasLeft_(row)) { row[DR.LEFTDONE] = 'Yes'; hist.push('Declined'); } row[DR.HIST] = JSON.stringify(hist.slice(-12)); row[DR.CHANGED] = now; row[DR.BY] = 'Customer (email link)';
    sh.getRange(rowNum, 1, 1, DR_W).setValues([row]);
    sheet_(ss, 'Log').appendRow([now, Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'), 'Customer', 'dropstatus', 'Drop-off ' + id + ': ' + row[DR.STATUS] + ' (from the offer email)', JSON.stringify({ id: id, op: ans })]);
    done = true;
  } finally { lock.releaseLock(); }
  if (done) {
    // No instant alert: accepted offers show up as Needs payment in Backstage and in Bell's summary email.
  }
  return ans === 'accept' ? dropPage_('Thank you!', 'We have your acceptance. We’ll be in touch about the next step' + (row[DR.PAY] === 'Cash' ? '.' : ' and your store credit.')) : dropPage_('Got it', 'We’ve marked the offer as declined. ' + (row[DR.LEFT] === 'Return' ? 'Your records are held for pickup at the shop.' : 'Thanks for bringing them in.'));
}

function sendDropOffer_(row) {
  var shop = row[DR.SHOP] || myShop_(), props = PropertiesService.getScriptProperties(), of = dropOffers_(row), both = of.cash && of.credit;
  var addr = props.getProperty('SHOP_ADDRESS') || (shop === 'Raleigh' ? '1101 E Whitaker Mill Rd, Ste 114, Raleigh, NC 27604' : '');
  var hrs = props.getProperty('SHOP_HOURS') || (shop === 'Raleigh' ? 'Mon-Thu 12-8pm, Fri-Sat 12-9pm, Sun 12-6pm' : '');
  var info = [addr, hrs && 'Hours: ' + hrs].filter(function (x) { return x; }).join('\n');
  var offerLines = (both ? 'We can offer you either:\n' : 'We can offer you:\n') + (of.credit ? '  • ' + dropMoney_(of.credit) + ' in store credit (an eGift card sent to this email)\n' : '') + (of.cash ? '  • ' + dropMoney_(of.cash) + ' in cash\n' : '');
  var accept = (of.credit ? '\nTo accept the ' + dropMoney_(of.credit) + ' store credit, tap here:\n' + dropLink_(row, 'credit') + '\n' : '') + (of.cash ? '\nTo accept the ' + dropMoney_(of.cash) + ' cash, tap here:\n' + dropLink_(row, 'cash') + '\n' : '');
  sendAutoEmail_({ shop: shop, to: row[DR.EMAIL], subject: 'Your offer from HD ' + shop,
    body: 'Hi ' + firstName_(row[DR.NAME]) + ',\n\nThanks for bringing your records in to HD ' + shop + '. We looked through them and for the records we are keeping:\n\n' + offerLines +
      (!dropHasLeft_(row) ? '' : row[DR.LEFT] === 'Donate' ? '\nSome records are not ones we can buy. As you asked, we will donate them.' : '\nSome records are not ones we can buy. You can pick those up at the shop whenever you like.') + '\n' +
      accept + '\nNot interested? Tap here to decline:\n' + dropLink_(row, 'decline') +
      '\n\nQuestions? Just reply to this email.' + (info ? '\n\n' + info : '') + '\n\nHD ' + shop }, 'dropoff', 'Backstage');
}

function sendDropCard_(row, card) {
  var gan = String(card.gan || '').replace(/(\d{4})(?=\d)/g, '$1 '), shop = row[DR.SHOP] || myShop_();
  sendAutoEmail_({ shop: shop, to: row[DR.EMAIL], subject: 'Your HD ' + shop + ' store credit: ' + dropMoney_(card.amount),
    body: 'Hi ' + firstName_(row[DR.NAME]) + ',\n\nYour store credit is ready: ' + dropMoney_(card.amount) + ' at HD ' + shop + '.\n\nGift card number: ' + gan +
      '\n\nGive this number to us at the register and we will take it off your total. Keep this email; it is your gift card.\n\nHD ' + shop + '', cc: PropertiesService.getScriptProperties().getProperty('DROPOFF_CARD_CC') || 'hunkydoryraleigh@gmail.com' }, 'dropoff', 'Backstage');
}

/** Shared album-cover links so every iPad looks a cover up once, ever. */
function coversSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Covers');
  if (!sh) { sh = ss.insertSheet('Covers'); sh.getRange(1, 1, 1, 3).setValues([TABS.Covers]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function coversMap_() {
  var sh = coversSheet_(), n = sh.getLastRow(), out = {};
  if (n < 2) return out;
  sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) { if (r[0] && r[1]) out[String(r[0])] = String(r[1]); });
  return out;
}
function coverSet_(entries) {
  if (!Array.isArray(entries)) return 0;
  var have = coversMap_(), rows = [], now = new Date();
  entries.slice(0, 200).forEach(function (e) {
    var k = String(e && e.k || '').slice(0, 200), u = String(e && e.u || '').trim();
    if (!k || have[k] || !/^https:\/\/[^\s]{4,400}$/.test(u)) return;
    have[k] = u; rows.push([clean_(k), u, now]);
  });
  if (rows.length) { var sh = coversSheet_(); sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows); }
  return rows.length;
}

/**
 * ONE-TIME (Nov 24 2026): tidies the Trove tab. Run it once from the editor.
 * Merges "Backfill" into "Backfill cubbie", puts the two plain "Trove bin" records in their genre bins,
 * archives TT-0176/0177/0178 to "Trove Deleted", sorts rows so each section appears once in shelf order,
 * and puts Forrest Frank (TT-0153) just before Tash Sultana (TT-0011).
 */
function tidyTroveSections() {
  var ORDER = ['Bar wall', 'Bar cubbies', 'Wall trove', 'Trove bin: Freshest', 'Trove bin: Rock', 'Trove bin: Indie Pop', 'Trove bin: Hard Rock/Punk/Metal', 'Trove bin: HipHop', 'Trove bin: Electronic', 'Trove bin: Soul/R&B/Funk/Disco', 'Trove bin: Jazz', 'Trove bin: Country/Folk', 'Trove bin: World/Latin/Reggae', 'Trove bin: Misc', 'Backfill cubbie'];
  var FIX = { 'TT-0186': 'Trove bin: Rock', 'TT-0187': 'Trove bin: Soul/R&B/Funk/Disco' };
  var ARCHIVE = { 'TT-0176': 1, 'TT-0177': 1, 'TT-0178': 1 };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = ss_(), sh = sheet_(ss, 'Trove');
    var n = sh.getLastRow() - 1; if (n < 1) return;
    var w = Math.max(sh.getLastColumn(), 9), rg = sh.getRange(2, 1, n, w), rows = rg.getValues();
    var keep = [], gone = [], blank = [], seen = {}, extra = 0;
    rows.forEach(function (r, i) {
      if (!(r[0] || r[1])) { blank.push(r); return; }
      var code = String(r[5]).trim();
      if (ARCHIVE[code]) { gone.push(r); return; }
      if (String(r[2]).trim() === 'Backfill') r[2] = 'Backfill cubbie';
      if (FIX[code]) r[2] = FIX[code];
      var loc = String(r[2]).trim(), k = ORDER.indexOf(loc);
      if (k < 0) { if (!(loc in seen)) seen[loc] = 100 + (extra++); k = seen[loc]; }
      keep.push({ r: r, k: k, i: i });
    });
    keep.sort(function (a, b) { return a.k - b.k || a.i - b.i; });
    var out = keep.map(function (x) { return x.r; });
    var fi = -1, ti = -1;
    out.forEach(function (r, i) { var c = String(r[5]).trim(); if (c === 'TT-0153') fi = i; });
    if (fi >= 0) { var ff = out.splice(fi, 1)[0]; ff[2] = 'Bar wall';
      out.forEach(function (r, i) { if (ti < 0 && String(r[5]).trim() === 'TT-0011') ti = i; });
      out.splice(ti >= 0 ? ti : 0, 0, ff); }
    out = out.concat(blank); while (out.length < n) out.push(new Array(w).fill(''));
    rg.setValues(out);
    if (gone.length) {
      var bin = ss.getSheetByName('Trove Deleted') || ss.insertSheet('Trove Deleted');
      if (bin.getLastRow() === 0) bin.getRange(1, 1, 1, 11).setValues([['Deleted at', 'Deleted by', 'Artist', 'Title', 'Location', 'Price', 'Cover URL', 'Code', 'Genre', 'Status', 'Listed']]).setFontWeight('bold');
      gone.forEach(function (r) { bin.appendRow([new Date(), 'Adam (archived in cleanup)'].concat(r.slice(0, 9))); });
      sh.getRange(2 + n - gone.length, 1, gone.length, w).clearContent();
    }
    Logger.log('Kept ' + keep.length + ', archived ' + gone.length + '. Sections: ' + out.map(function (r) { return r[2]; }).filter(function (v, i, a) { return v && a.indexOf(v) === i; }).join(' | '));
  } finally { lock.releaseLock(); }
}

/* ---------- Wake Co. Bev Tax cleanup ----------
 * Square puts every tax on every item created by hand, and cannot default a tax by category.
 * So: any item in a category listed in BEVTAX.strip that carries the Wake Co. Bev Tax has it removed (Sales Tax stays).
 * Draft, hemp and wine/cider items are never touched, and neither are uncategorized items.
 * Runs hourly (installBevTaxTrigger). Safe to re-run; run fixBevTax from the editor to do it right now and read the log.
 */
var BEVTAX = {
  tax: 'FO6G3IYQWTUVI4U6X2PEGV67',
  // Records (parent, Used, New, Treasure Trove, RSD), Merch, Clothing, Food & Snacks, NA cans, Soda/Water
  strip: ['EDTVLXKHJTMPC5NCTYV2GEVR', 'KAGWWNRYA2ERK3ULPNFMCV2C', 'MC5G6VGYDMHIDS3QHHTIDZ76', 'RFY4M6FBLOC2W3ZJKAIN5AK7', 'XVQOM7LDZDI4GNSZD2YOA4WT',
          'QQ6WDVOAFCE4V4YI2MVUR2WB', 'WSLDSHEL52VXSKZPROBLW5OB', 'IPBTD4KC5NKE2IPLRQL32G4J', 'VPF3H2PYDF33NOFLZ5OJYPDY', '6JHLFF2L3I2NG7YNK4EYCQZ5'],
  // Draft, HEMP, Wine & Cider: keeps the tax even if an item is also in a strip category
  keep: ['R75SXLU53C6FCS2WHWHD7LF3', '4OOGZS36CJWU4FYDCPWL6VJM', 'NXQXMWBYYP6OIXPTBNCWIRFP']
};

function fixBevTax() {
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return { ok: false, note: 'Square is not connected yet.' };
  var lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return { ok: false, note: 'Another run is in progress.' };
  try {
    var ids = [], names = [], cursor;
    do {
      var res = sq_('post', '/v2/catalog/search-catalog-items', { category_ids: BEVTAX.strip, archived_state: 'ARCHIVED_STATE_NOT_ARCHIVED', limit: 100, cursor: cursor || undefined });
      (res.items || []).forEach(function (it) {
        var d = it.item_data || {};
        if ((d.tax_ids || []).indexOf(BEVTAX.tax) < 0) return;
        var cats = (d.categories || []).map(function (c) { return c.id; });
        if (cats.some(function (c) { return BEVTAX.keep.indexOf(c) >= 0; })) return;
        ids.push(it.id); names.push(d.name);
      });
      cursor = res.cursor;
    } while (cursor);
    for (var i = 0; i < ids.length; i += 500) sq_('post', '/v2/catalog/update-item-taxes', { item_ids: ids.slice(i, i + 500), taxes_to_disable: [BEVTAX.tax] });
    if (ids.length) Logger.log('Wake Co. Bev Tax removed from ' + ids.length + ': ' + names.slice(0, 40).join(' | '));
    return { ok: true, removed: ids.length, names: names.slice(0, 40) };
  } finally { lock.releaseLock(); }
}

function installBevTaxTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'fixBevTax') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('fixBevTax').timeBased().everyHours(1).create();
}

/* ---------- Beer discounts (Sunday "to $5" + Thursday $1 off) ----------
 * Square's automatic discounts apply to fixed lists of item variations ("product sets"), one Sunday set per beer price plus one Thursday set for all tap beers.
 * This keeps those lists in step with what is on tap: every active tap beer joins the Thursday set and the Sunday set that matches its CURRENT price,
 * and leaves any other Sunday set (price changed) or any set at all (item archived). Variations that are not tap-beer items are never touched.
 * Runs right after a keg goes on tap (kegsquare) and hourly (installBeerDiscountTrigger), so a price change in Square is picked up too.
 * A price with no Sunday set (e.g. $7.50) is reported in `missing` so a new Sunday rule can be made in Square.
 */
var BEERDISC = {
  thursday: 'UUDEMDCVSP22UPH4GSSICGXG',
  sunday: { 550: 'NNOLRWZ2LVQTP55KVUEINUTN', 600: 'I45ALTDQRFAS6CFWFSJJYG6O', 650: 'TZ3VVOOU2QXOB5GS267MPHTL', 700: 'M4HGAIQ4ZYVYBCI35L3YW65A', 750: '2ATGHGKRQCMBF7G2BVWMXGM6', 800: 'BC3DCUF5LUC6JEBQN2CMITIY' }
};

function syncBeerDiscounts_() {
  if (!PropertiesService.getScriptProperties().getProperty('SQUARE_TOKEN')) return { ok: false, note: 'Square is not connected yet.' };
  var lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return { ok: false, note: 'Another run is in progress.' };
  try {
    var managed = {}, want = {}, missing = [], cursor = '';
    var setIds = [BEERDISC.thursday]; Object.keys(BEERDISC.sunday).forEach(function (p) { setIds.push(BEERDISC.sunday[p]); });
    setIds.forEach(function (id) { want[id] = {}; });
    do {
      var res = sq_('post', '/v2/catalog/search-catalog-items', { category_ids: [SQK.cat], archived_state: 'ARCHIVED_STATE_ALL', limit: 100, cursor: cursor || undefined });
      (res.items || []).forEach(function (o) {
        var d = o.item_data || {}, v = d.variations && d.variations[0];
        if (!v || !/^\d\d$/.test(String(d.abbreviation || ''))) return;
        managed[v.id] = true;
        if (d.is_archived) return;
        var cents = v.item_variation_data && v.item_variation_data.price_money && v.item_variation_data.price_money.amount;
        want[BEERDISC.thursday][v.id] = true;
        var sid = BEERDISC.sunday[cents];
        if (sid) want[sid][v.id] = true; else missing.push(d.name + ' ($' + ((cents || 0) / 100).toFixed(2) + ')');
      });
      cursor = res.cursor || '';
    } while (cursor);
    var sets = sq_('post', '/v2/catalog/batch-retrieve', { object_ids: setIds }).objects || [], changed = [], moved = [];
    sets.forEach(function (o) {
      var cur = (o.product_set_data.product_ids_any || []), w = want[o.id] || {};
      var next = cur.filter(function (id) { return !managed[id] || w[id]; });
      Object.keys(w).forEach(function (id) { if (next.indexOf(id) < 0) next.push(id); });
      if (next.length !== cur.length || next.some(function (id) { return cur.indexOf(id) < 0; })) { o.product_set_data.product_ids_any = next; changed.push(o); moved.push(o.product_set_data.name); }
    });
    if (changed.length) sq_('post', '/v2/catalog/batch-upsert', { idempotency_key: 'hd-beerdisc-' + Date.now(), batches: [{ objects: changed }] });
    if (changed.length || missing.length) Logger.log('Beer discounts: updated ' + (moved.join(' | ') || 'nothing') + (missing.length ? ' | NO SUNDAY RULE FOR: ' + missing.join(', ') : ''));
    return { ok: true, updated: moved, missing: missing };
  } finally { lock.releaseLock(); }
}
function runBeerDiscounts() { return syncBeerDiscounts_(); }
function installBeerDiscountTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'runBeerDiscounts') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('runBeerDiscounts').timeBased().everyHours(1).create();
}
