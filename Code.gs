/**
 * الأصدقاء - Google Sheet connection
 *
 * HOW TO USE
 * 1. In your Google Sheet open Extensions > Apps Script.
 * 2. Delete the default code and paste this whole file. Save.
 * 3. Click Deploy > New deployment > type "Web app".
 *    Execute as: Me.   Who has access: Anyone.
 * 4. Click Deploy, approve the permissions, and copy the Web app URL.
 *
 * Nothing else to set up. The first time the app connects, this script builds the sheet for you:
 *   Overview   - the numbers at a glance (updates by itself)
 *   Open       - requests still collecting, newest first
 *   Completed  - requests that reached their goal: your history, newest first
 *   requests   - every request, with Raised / Left / Funded / Status worked out for you
 *   gifts      - every contribution: amount, date and time, and which request (never a name)
 *   clothes    - every set of clothes: who it is for, size, condition, who is holding it, and how many are left
 *   meals      - every meal table: how many meals, the price of one, and how many are funded so far
 *   mealgifts  - every meals contribution: how many meals, amount and time (never a name)
 *   handouts   - what was handed out, when, and to which request (if one was chosen)
 * It also creates the Google Drive folder for request photos.
 * If you update this script later, deploy it again as a new version.
 *
 * WHO CAN EDIT THE SHEET: only you and the people listed in EDITORS below. Everyone else can look but not change
 * anything. To give two more people access, put their Google email addresses in EDITORS, save, and deploy a new version.
 * (They also need the sheet shared with them; this script does that for the people in the list.)
 */

var EDITORS = [];   // for example: ['first.person@gmail.com', 'second.person@gmail.com']

// Your admin password. Only someone who knows it can manage meals, open the Database page, see who gave, and change what others added.
// Write it between the quotes, save, and deploy a new version. While it is empty, nobody can add meals.
var ADMIN_PASSWORD = '';

// When the app uses Firebase, put its project ID here (for example 'alasdiqa-12345') and deploy a new version.
// From then on this script only takes photos from the app, and answers the admin's own sign-in.
var FIREBASE_PROJECT_ID = '';

var TABS = {
  requests: ['id', 'title', 'name', 'desc', 'target', 'date', 'owner', 'phone', 'photos', 'createdAt', 'sample',
             'created', 'raised', 'left', 'percent', 'status', 'progress', 'days', 'last_gift', 'activity', 'deletedAt', 'by'],
  gifts: ['id', 'rid', 'amount', 'ts', 'time', 'request', 'week', 'name', 'by'],
  clothes: ['id', 'group', 'type', 'size', 'qty', 'condition', 'season', 'washed', 'holder', 'phone', 'state', 'expected',
            'createdAt', 'deletedAt', 'given', 'remaining', 'now', 'by'],
  handouts: ['id', 'cid', 'qty', 'rid', 'ts', 'time', 'item', 'received_by'],
  meals: ['id', 'title', 'date', 'place', 'contact', 'phone', 'count', 'price', 'createdAt', 'deletedAt', 'booked', 'remaining', 'raised', 'status'],
  mealgifts: ['id', 'mid', 'n', 'amount', 'ts', 'time', 'meal', 'name', 'by']
};
var NUM_FMT = { target: '#,##0', amount: '#,##0', qty: '#,##0', count: '#,##0', price: '#,##0', n: '#,##0', createdAt: '0', ts: '0', deletedAt: '0' };
// columns the script fills with formulas (the app never reads them)
var COMPUTED = { raised: '#,##0', left: '#,##0', percent: '0%', status: 'General', request: 'General', progress: 'General', days: '0', last_gift: 'General', activity: 'General',
                 given: '#,##0', remaining: '#,##0', now: 'General', item: 'General', received_by: 'General', booked: '#,##0', meal: 'General' };
var DESIGN_TABS = ['Overview', 'Open', 'Completed', 'calc'];
var DESIGN_VERSION = 'd5';
var PHOTO_FOLDER = 'الأصدقاء photos';
var BACKUP_FOLDER = 'الأصدقاء backups';
var KEEP_BACKUPS = 60;          // one file per day, the newest 60 are kept
var MAX_PHOTOS = 3;

var INK = '#32104F', SKY = '#8CCFFF', TINT = '#F7F4FA', LILAC = '#EDE6F3', MUTED = '#5B4573';
var WIDTHS = { title: 240, name: 130, desc: 320, target: 100, date: 100, owner: 110, phone: 120, created: 140,
               raised: 100, left: 100, percent: 80, status: 100, progress: 110, days: 70, last_gift: 100, activity: 90, amount: 110, time: 140, request: 260, week: 100,
               group: 90, type: 130, size: 90, qty: 70, condition: 110, season: 100, washed: 80, holder: 130, state: 90, expected: 100, given: 80, remaining: 90, now: 110, item: 240, received_by: 240, place: 160, contact: 120, count: 80, price: 80, booked: 90, n: 80, meal: 240 };
var HIDDEN = { requests: ['id', 'photos', 'createdAt', 'sample', 'deletedAt', 'by'], gifts: ['id', 'rid', 'ts', 'week', 'by'],
               clothes: ['id', 'state', 'createdAt', 'deletedAt', 'by'], handouts: ['id', 'cid', 'rid', 'ts'],
               meals: ['id', 'createdAt', 'deletedAt'], mealgifts: ['id', 'mid', 'ts', 'by'] };
var SOFT_RED = '#FBE4E1';

/* ---------- web app entry points ---------- */

// The app asks for the data. If nothing changed since the version it sends, we answer "unchanged".
function doGet(e) {
  return run_(function () {
    if (e && e.parameter && e.parameter.action === 'ping') return ping_();
    guard_('');
    ensureTabs_(false);
    var v = version_();
    var p = (e && e.parameter) || {};
    if (p.v && p.v === v) return { ok: true, unchanged: true, v: v };
    return listAll_(v);
  });
}
function listAll_(v) {
  var rq = readAll_('requests').map(outRequest_), cl = readAll_('clothes').map(outClothes_), ml = readAll_('meals').map(outMeal_);
  var live = function (o) { return !o.deletedAt; }, gone = function (o) { return !!o.deletedAt; };
  return { ok: true, v: v, requests: rq.filter(live), gifts: readAll_('gifts').map(outGift_), clothes: cl.filter(live), handouts: readAll_('handouts').map(outHandout_),
           meals: ml.filter(live), mealgifts: readAll_('mealgifts').map(outMealGift_),
           trash: { requests: rq.filter(gone), clothes: cl.filter(gone), meals: ml.filter(gone) }, lock: !!ADMIN_PASSWORD };
}

function admin_(pw) {
  if (!ADMIN_PASSWORD) throw new Error('Set ADMIN_PASSWORD in the Google script first');
  var cache = CacheService.getScriptCache(), n = Number(cache.get('wrong')) || 0;
  if (n >= 10) throw new Error('Too many wrong passwords. Try again in 10 minutes');
  if (String(pw || '') !== ADMIN_PASSWORD) { cache.put('wrong', String(n + 1), 600); throw new Error('Wrong password'); }
}

// People without the password can only change or delete what they added themselves, from the same phone.
// The app sends a secret key made on that phone; it is kept in the hidden column "by" and never sent out.
function row_(tab, id) { return readAll_(tab).filter(function (x) { return x.id === String(id); })[0]; }
function own_(body, tab, id) {
  if (!ADMIN_PASSWORD || FIREBASE_PROJECT_ID) return;
  if (body.admin) { admin_(body.admin); return; }
  var r = row_(tab, id);
  if (r && (!r.by || r.by !== String(body.key || ''))) throw new Error('Only the admin or the person who added this can change it');
}
function stamp_(tab, id, by) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tab), at = findRow_(sh, id);
  if (at) sh.getRange(at, headers_(sh).indexOf('by') + 1).setValue(cut_(by, 40));
}

// Once FIREBASE_PROJECT_ID is filled in, only the admin may use this script (photos aside). We ask Firebase, with the
// admin's own sign-in, to open a small record that only the admin may read: if Firebase says yes, so do we.
function guard_(token) {
  if (!FIREBASE_PROJECT_ID) return;
  if (!token) throw new Error('Please sign in to the app first');
  throw new Error('Firebase is not connected to this script yet');
}

// The app changes something: add, edit or delete a request, add or undo a contribution.
function doPost(e) {
  return run_(function () {
    var body = JSON.parse(e.postData.contents);
    if (body.action !== 'uploadPhoto') guard_(body.token);
    if (body.action === 'checkAdmin') { admin_(body.admin); return { ok: true }; }
    if (body.action === 'saveMeal' || (body.action === 'setDeleted' && body.tab === 'meals')) admin_(body.admin);
    if (body.action === 'backup' && !FIREBASE_PROJECT_ID) admin_(body.admin);     // without Firebase the sheet is the main copy, so nobody may overwrite it
    if (body.action === 'names') {        // who gave: for the admin only
      if (!FIREBASE_PROJECT_ID) admin_(body.admin);
      ensureTabs_(false); var names = {};
      ['gifts', 'mealgifts'].forEach(function (t) { readAll_(t).forEach(function (x) { if (x.name) names[x.id] = x.name; }); });
      return { ok: true, names: names };
    }
    if (body.action === 'list') { ensureTabs_(false); return listAll_(version_()); }
    if (body.action === 'uploadPhoto') return { ok: true, url: photoUrl_(uploadPhoto_(String(body.photo), String(body.id || 'photo'))) };
    var lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      ensureTabs_(true);
      var out = {}, a = body.action, TAB = { saveRequest: ['requests', body.request], saveClothes: ['clothes', body.clothes], addGift: ['gifts', body.gift], addMealGift: ['mealgifts', body.gift] }[a];
      var was = TAB && TAB[1] && TAB[1].id ? row_(TAB[0], TAB[1].id) : null;
      if (a === 'saveRequest' || a === 'saveClothes') own_(body, TAB[0], TAB[1] && TAB[1].id);
      if (a === 'removeRequest') own_(body, 'requests', body.id);
      if (a === 'setDeleted' && body.tab !== 'meals') own_(body, String(body.tab), body.id);
      if (a === 'removeGift') own_(body, 'gifts', body.id);
      if (a === 'removeMealGift') own_(body, 'mealgifts', body.id);
      if (a === 'addHandout') own_(body, 'clothes', body.handout && body.handout.cid);
      if (a === 'removeHandout') { var ho = row_('handouts', body.id); if (ho) own_(body, 'clothes', ho.cid); }
      if (a === 'removeMany' && ADMIN_PASSWORD && !FIREBASE_PROJECT_ID) admin_(body.admin);
      switch (body.action) {
        case 'saveRequest': out.request = outRequest_(saveRequest_(body.request)); break;
        case 'removeRequest': setDeleted_('requests', String(body.id), new Date().getTime()); break;      // goes to the trash, can be restored
        case 'setDeleted': setDeleted_(String(body.tab), String(body.id), Number(body.at) || 0); break;
        case 'removeMany': (body.ids || []).forEach(function (id) { eraseRequest_(String(id)); }); break;    // only used for the sample requests
        case 'saveClothes': saveClothes_(body.clothes); break;
        case 'saveMeal': saveMeal_(body.meal); break;
        case 'addMealGift': addMealGift_(body.gift); break;
        case 'removeMealGift': removeRow_('mealgifts', String(body.id)); break;
        case 'addHandout': addHandout_(body.handout); break;
        case 'removeHandout': removeRow_('handouts', String(body.id)); break;
        case 'backup': out.backup = backup_(body.snapshot); break;
        case 'addGift': addGift_(body.gift); break;
        case 'removeGift': removeRow_('gifts', String(body.id)); break;
        default: throw new Error('Unknown action');
      }
      if (TAB) stamp_(TAB[0], TAB[1].id, was ? was.by : String(body.key || ''));
      out.ok = true;
      out.v = bump_();
      return out;
    } finally {
      lock.releaseLock();
    }
  });
}

// Open  <your web app URL>?action=ping  in a browser to see whether everything is set up and allowed.
function ping_() {
  ensureTabs_(false);
  var out = { ok: true, tabs: SpreadsheetApp.getActiveSpreadsheet().getSheets().map(function (s) { return s.getName(); }), drive: 'ok' };
  try { var f = folder_(); out.photoFolder = f.getName(); out.photoFolderUrl = f.getUrl(); }
  catch (err) { out.drive = 'NOT ALLOWED - ' + String((err && err.message) || err); }
  return out;
}
// Run this once from the Apps Script editor (select testSetup, click Run) to grant permissions and create the photo folder.
function testSetup() {
  ensureTabs_(false);
  var f = folder_();
  Logger.log('Ready. Photos folder: ' + f.getName() + '  ' + f.getUrl());
}

function run_(fn) {
  try { return json_(fn()); }
  catch (err) { return json_({ ok: false, error: String((err && err.message) || err) }); }
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- version: lets the app skip downloads when nothing changed ---------- */

function version_() {
  var props = PropertiesService.getScriptProperties();
  var v = props.getProperty('v');
  if (!v) { v = Utilities.getUuid(); props.setProperty('v', v); }
  return v;
}
function bump_() {
  var v = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('v', v);
  return v;
}

/* ---------- the sheet builds itself ---------- */

function ensureTabs_(locked) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  var missing = Object.keys(TABS).some(function (name) {
    var sh = ss.getSheetByName(name);
    return !sh || !headersOk_(sh, TABS[name]);
  }) || DESIGN_TABS.some(function (n) { return !ss.getSheetByName(n); }) || props.getProperty('design') !== DESIGN_VERSION;
  if (!missing) return;
  var lock = null;
  if (!locked) { lock = LockService.getScriptLock(); lock.waitLock(25000); }
  try {
    Object.keys(TABS).forEach(function (name) { prepare_(ss, name); });
    dropBlankDefault_(ss);
    attempt_(function () { design_(ss); });     // looks only: a styling problem can never stop the app from saving data
    props.setProperty('design', DESIGN_VERSION);
    bump_();
  } finally {
    if (lock) lock.releaseLock();
  }
}
function attempt_(fn) { try { fn(); } catch (err) { console.error('Design step skipped: ' + err); } }

// a brand-new sheet starts with an empty default tab ("Sheet1" / "ورقة1"); it is removed once ours exist
function dropBlankDefault_(ss) {
  ss.getSheets().forEach(function (sh) {
    if (!TABS[sh.getName()] && /^(Sheet ?1|ورقة ?1)$/.test(sh.getName()) && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
}
function headersOk_(sh, cols) {
  if (sh.getLastRow() < 1) return false;
  var have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  return cols.every(function (c) { return have.indexOf(c) >= 0; });
}
function prepare_(ss, name) {
  delete HDR_[name];
  var cols = TABS[name];
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  var have = [];
  if (sh.getLastRow() >= 1) have = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].filter(String);
  if (!have.length) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    have = cols.slice();
  } else {
    cols.forEach(function (c) {
      if (have.indexOf(c) < 0) { sh.getRange(1, have.length + 1, 1, 1).setValue(c); have.push(c); }
    });
  }
  // text columns stay text, so dates, ids and phone numbers (01012345678) are never converted
  have.forEach(function (c, i) {
    sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat(colFormat_(c));
  });
  sh.setFrozenRows(1);
}
function colFormat_(c) { return NUM_FMT[c] || COMPUTED[c] || '@'; }

/* ---------- design: colours, widths, readable columns, overview, open and completed lists ---------- */

function colMap_(hdr) { var m = {}; hdr.forEach(function (h, i) { m[h] = i + 1; }); return m; }
function letter_(n) { var s = ''; while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }
function L_(name, col) { var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); return letter_(colMap_(headers_(sh))[col]); }

function design_(ss) {
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    attempt_(function () { fillFormulas_(name); });
    attempt_(function () { styleData_(sh, name); });
  });
  attempt_(function () { buildOverview_(ss); });
  attempt_(function () {
    buildList_(ss, 'Open', 'Open requests', 'Still collecting, newest first.', 'Open',
      [['title', 'Request'], ['name', 'For'], ['owner', 'Case owner'], ['date', 'Requested'], ['target', 'Goal (EGP)'], ['raised', 'Raised (EGP)'], ['left', 'Left (EGP)'], ['percent', 'Funded'], ['days', 'Days open'], ['activity', 'Activity']],
      { 5: '#,##0', 6: '#,##0', 7: '#,##0', 8: '0%', 9: '0' }, { 1: 260, 2: 140, 3: 120, 4: 110, 5: 110, 6: 120, 7: 110, 8: 90, 9: 90, 10: 100, 11: 140 });
  });
  attempt_(function () {
    buildList_(ss, 'Completed', 'Completed requests', 'Requests that reached their goal. Your history, newest first.', 'Completed',
      [['title', 'Request'], ['name', 'For'], ['owner', 'Case owner'], ['date', 'Requested'], ['target', 'Goal (EGP)'], ['raised', 'Raised (EGP)']],
      { 5: '#,##0', 6: '#,##0' }, { 1: 260, 2: 140, 3: 120, 4: 110, 5: 110, 6: 120 });
  });
  attempt_(function () { buildCalc_(ss); });
  attempt_(function () { buildCharts_(ss); });
  attempt_(function () {
    ['Overview', 'Open', 'Completed', 'clothes', 'meals', 'requests', 'gifts', 'handouts', 'mealgifts'].forEach(function (n, i) {
      var sh = ss.getSheetByName(n);
      if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
    });
    ss.setActiveSheet(ss.getSheetByName('Overview'));
    var calc = ss.getSheetByName('calc'); if (calc) calc.hideSheet();
  });
  attempt_(function () { protectAll_(ss); });
}

// formulas that work out Raised / Left / Funded / Status for every request, and show the request name on every contribution
function rowFormulas_(name, r) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), c = colMap_(headers_(sh));
  if (name === 'requests') {
    var g = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('gifts'), gc = colMap_(headers_(g));
    var rid = '$' + letter_(gc.rid), amt = '$' + letter_(gc.amount), id = '$' + letter_(c.id) + r, t = '$' + letter_(c.target) + r, rs = '$' + letter_(c.raised) + r;
    var f = {};
    var del = '$' + letter_(c.deletedAt) + r;
    f.raised = '=IF(' + del + '>0,0,SUMIF(gifts!' + rid + ':' + rid + ',' + id + ',gifts!' + amt + ':' + amt + '))';
    f.left = '=MAX(0,' + t + '-' + rs + ')';
    f.percent = '=IF(' + t + '>0,MIN(1,' + rs + '/' + t + '),"")';
    f.status = '=IF(' + del + '>0,"Deleted",IF(' + t + '<=0,"No goal",IF(' + rs + '>=' + t + ',"Completed","Open")))';
    var dt = '$' + letter_(c.date) + r, stc = '$' + letter_(c.status) + r, pc = '$' + letter_(c.percent) + r, dy = '$' + letter_(c.days) + r, lg = '$' + letter_(c.last_gift) + r;
    var gts = 'gifts!$' + letter_(gc.ts) + ':$' + letter_(gc.ts);
    f.progress = '=IF(' + pc + '="","",SPARKLINE(' + pc + ',{"charttype","bar";"max",1;"color1","' + INK + '";"color2","#E9E2F0"}))';
    f.last_gift = '=IF(COUNTIF(gifts!' + rid + ':' + rid + ',' + id + ')=0,"",TEXT(MAXIFS(' + gts + ',gifts!' + rid + ':' + rid + ',' + id + ')/86400000+25569,"yyyy-mm-dd"))';
    f.days = '=IF(' + stc + '="Open",TODAY()-DATEVALUE(' + dt + '),IF(AND(' + stc + '="Completed",' + lg + '<>""),MAX(0,DATEVALUE(' + lg + ')-DATEVALUE(' + dt + ')),""))';
    f.activity = '=IF(' + stc + '<>"Open","",IF(AND(' + dy + '>14,OR(' + lg + '="",TODAY()-DATEVALUE(' + lg + ')>14)),"Stalled","Active"))';
    return f;
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var look = function (tab, col, key) {        // the value of a column on another tab, for the row with this id
    var m = colMap_(headers_(ss.getSheetByName(tab))), L = function (k) { return tab + '!$' + letter_(m[k]) + ':$' + letter_(m[k]); };
    return 'INDEX(' + L(col) + ',MATCH(' + key + ',' + L('id') + ',0))';
  };
  if (name === 'clothes') {
    var h = colMap_(headers_(ss.getSheetByName('handouts'))), at = function (k) { return '$' + letter_(c[k]) + r; };
    return {
      given: '=SUMIF(handouts!$' + letter_(h.cid) + ':$' + letter_(h.cid) + ',' + at('id') + ',handouts!$' + letter_(h.qty) + ':$' + letter_(h.qty) + ')',
      remaining: '=MAX(0,' + at('qty') + '-' + at('given') + ')',
      now: '=IF(' + at('deletedAt') + '>0,"Deleted",IF(' + at('remaining') + '=0,"Handed out",IF(' + at('state') + '="expected","Expected",IF(' + at('state') + '="reserved","Reserved","Here"))))'
    };
  }
  if (name === 'meals') {
    var mg = colMap_(headers_(ss.getSheetByName('mealgifts'))), cell = function (k) { return '$' + letter_(c[k]) + r; }, col = function (k) { return 'mealgifts!$' + letter_(mg[k]) + ':$' + letter_(mg[k]); };
    return {
      booked: '=SUMIF(' + col('mid') + ',' + cell('id') + ',' + col('n') + ')',
      remaining: '=MAX(0,' + cell('count') + '-' + cell('booked') + ')',
      raised: '=SUMIF(' + col('mid') + ',' + cell('id') + ',' + col('amount') + ')',
      status: '=IF(' + cell('deletedAt') + '>0,"Deleted",IF(' + cell('remaining') + '=0,"Completed","Open"))'
    };
  }
  if (name === 'mealgifts') return { meal: '=IFERROR(' + look('meals', 'title', '$' + letter_(c.mid) + r) + ',"")' };
  if (name === 'handouts') {
    var k = '$' + letter_(c.cid) + r;
    return {
      item: '=IFERROR(' + look('clothes', 'type', k) + '&" · "&' + look('clothes', 'group', k) + '&" · "&' + look('clothes', 'size', k) + ',"")',
      received_by: '=IFERROR(' + look('requests', 'title', '$' + letter_(c.rid) + r) + ',"")'
    };
  }
  var rq = ss.getSheetByName('requests'), rc = colMap_(headers_(rq));
  var ri = 'requests!$' + letter_(rc.id) + ':$' + letter_(rc.id), rt = 'requests!$' + letter_(rc.title) + ':$' + letter_(rc.title);
  return { request: '=IFERROR(INDEX(' + rt + ',MATCH($' + letter_(c.rid) + r + ',' + ri + ',0)),"")' };
}
function setRowFormulas_(name, r) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), c = colMap_(headers_(sh)), f = rowFormulas_(name, r);
  Object.keys(f).forEach(function (k) { sh.getRange(r, c[k]).setFormula(f[k]); });
}
function fillFormulas_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), last = sh.getLastRow(), hc = headers_(sh);
  var pair = name === 'requests' ? ['createdAt', 'created'] : ['ts', 'time'];       // raw milliseconds -> readable date and time
  for (var r = 2; r <= last; r++) {
    var vals = sh.getRange(r, 1, 1, hc.length).getValues()[0];
    if (!vals[hc.indexOf('id')]) continue;
    if (name === 'clothes' || name === 'meals') { setRowFormulas_(name, r); continue; }
    var ms = Number(vals[hc.indexOf(pair[0])]) || 0;
    if (ms && !vals[hc.indexOf(pair[1])]) sh.getRange(r, hc.indexOf(pair[1]) + 1).setValue(readable_(ms));
    if (name === 'gifts' && ms && hc.indexOf('week') >= 0 && !vals[hc.indexOf('week')]) sh.getRange(r, hc.indexOf('week') + 1).setValue(weekStart_(ms));
    setRowFormulas_(name, r);
  }
}
function weekStart_(ms) {      // the Monday of the week, so contributions can be added up per week
  var d = new Date(ms), day = (d.getDay() + 6) % 7;
  d.setDate(d.getDate() - day);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function readable_(ms) { return ms ? Utilities.formatDate(new Date(ms), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : ''; }

function styleData_(sh, name) {
  var hdr = headers_(sh), n = hdr.length, c = colMap_(hdr);
  var head = sh.getRange(1, 1, 1, n);
  head.setBackground(INK).setFontColor('#FFFFFF').setFontWeight('bold').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 34);
  sh.setFrozenRows(1);
  sh.setTabColor(name === 'requests' ? INK : SKY);
  hdr.forEach(function (h, i) { if (WIDTHS[h]) sh.setColumnWidth(i + 1, WIDTHS[h]); });
  sh.showColumns(1, n);
  (HIDDEN[name] || []).forEach(function (h) { if (c[h]) sh.hideColumns(c[h]); });
  var body = sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), n);
  body.setVerticalAlignment('top').setFontColor('#1F1030');
  if (c.desc) sh.getRange(2, c.desc, Math.max(1, sh.getMaxRows() - 1), 1).setWrap(true);
  var rules = [SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ROW()>1,ISEVEN(ROW()))').setBackground(TINT).setRanges([body]).build()];
  if (c.now) {
    var nw = sh.getRange(2, c.now, Math.max(1, sh.getMaxRows() - 1), 1);
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Handed out').setBackground(SKY).setFontColor(INK).setBold(true).setRanges([nw]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Here').setBackground(LILAC).setFontColor(INK).setRanges([nw]).build());
  }
  if (c.status) {
    var st = sh.getRange(2, c.status, Math.max(1, sh.getMaxRows() - 1), 1);
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Completed').setBackground(SKY).setFontColor(INK).setBold(true).setRanges([st]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Open').setBackground(LILAC).setFontColor(INK).setRanges([st]).build());
  }
  sh.setConditionalFormatRules(rules);
  attempt_(function () {                                   // goals and amounts must be numbers of at least 1
    var col = c.target || c.count || c.amount || c.qty;
    if (col) sh.getRange(2, col, Math.max(1, sh.getMaxRows() - 1), 1).setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(1).setAllowInvalid(false).setHelpText('Enter a number of at least 1.').build());
  });
  if (!sh.getFilter()) sh.getRange(1, 1, Math.max(2, sh.getLastRow()), n).createFilter();   // sort and search from the header arrows
}

function title_(sh, text, sub) {
  sh.getRange(1, 1).setValue(text).setFontSize(22).setFontWeight('bold').setFontColor(INK);
  sh.getRange(2, 1).setValue(sub).setFontColor(MUTED);
  sh.setRowHeight(1, 40);
}
function buildOverview_(ss) {
  var sh = ss.getSheetByName('Overview') || ss.insertSheet('Overview');
  sh.clear();
  sh.setHiddenGridlines(true);
  sh.setTabColor(SKY);
  title_(sh, 'الأصدقاء', 'Friends helping friends. These numbers update by themselves.');
  var st = 'requests!$' + L_('requests', 'status') + ':$' + L_('requests', 'status');
  var ra = 'requests!$' + L_('requests', 'raised') + ':$' + L_('requests', 'raised');
  var le = 'requests!$' + L_('requests', 'left') + ':$' + L_('requests', 'left');
  var rq = ss.getSheetByName('requests'), rcm = colMap_(headers_(rq));
  var col = function (k) { return 'requests!$' + letter_(rcm[k]) + ':$' + letter_(rcm[k]); };
  var mm = function (k) { return 'meals!$' + L_('meals', k) + ':$' + L_('meals', k); };
  var cc = function (k) { return 'clothes!$' + L_('clothes', k) + ':$' + L_('clothes', k); };
  var gam = 'gifts!$' + L_('gifts', 'amount') + ':$' + L_('gifts', 'amount');
  var rows = [
    ['Open requests', '=COUNTIF(' + col('status') + ',"Open")', '#,##0'],
    ['Completed requests', '=COUNTIF(' + col('status') + ',"Completed")', '#,##0'],
    ['Raised so far (EGP)', '=SUM(' + col('raised') + ')', '#,##0'],
    ['Still needed on open requests (EGP)', '=SUMIF(' + col('status') + ',"Open",' + col('left') + ')', '#,##0'],
    ['Funding rate (raised / goals)', '=IFERROR(SUM(' + col('raised') + ')/(SUM(' + col('target') + ')-SUMIF(' + col('status') + ',"Deleted",' + col('target') + ')),0)', '0%'],
    ['Open requests with no recent activity', '=COUNTIF(' + col('activity') + ',"Stalled")', '#,##0'],
    ['Average days to complete a request', '=IFERROR(AVERAGEIF(' + col('status') + ',"Completed",' + col('days') + '),0)', '0.0'],
    ['Average contribution (EGP)', '=IFERROR(AVERAGE(' + gam + '),0)', '#,##0'],
    ['Clothes ready to give (pieces)', '=SUMIF(' + cc('now') + ',"Here",' + cc('remaining') + ')', '#,##0'],
    ['Clothes on the way (pieces)', '=SUMIF(' + cc('now') + ',"Expected",' + cc('remaining') + ')', '#,##0'],
    ['Clothes handed out (pieces)', '=SUM(' + cc('given') + ')-SUMIF(' + cc('now') + ',"Deleted",' + cc('given') + ')', '#,##0']
    , ['Meals funded', '=SUM(' + mm('booked') + ')-SUMIF(' + mm('status') + ',"Deleted",' + mm('booked') + ')', '#,##0']
    , ['Raised for meals (EGP)', '=SUM(' + mm('raised') + ')-SUMIF(' + mm('status') + ',"Deleted",' + mm('raised') + ')', '#,##0']
  ];
  sh.getRange(4, 1, rows.length, 1).setValues(rows.map(function (r) { return [r[0]]; })).setFontColor(MUTED);
  sh.getRange(4, 2, rows.length, 1).setFormulas(rows.map(function (r) { return [r[1]]; }));
  sh.getRange(4, 2, rows.length, 1).setFontSize(18).setFontWeight('bold').setFontColor(INK).setHorizontalAlignment('left');
  rows.forEach(function (r, i) { sh.getRange(4 + i, 2).setNumberFormat(r[2]); sh.setRowHeight(4 + i, 36); });
  sh.getRange(4, 1, rows.length, 2).setBackground(TINT).setVerticalAlignment('middle');
  sh.getRange(4 + rows.length + 1, 1).setValue('Open requests are on the Open tab, finished ones on Completed. The raw data is on requests and gifts. To see an older version of anything: File > Version history.').setFontColor(MUTED).setFontStyle('italic');
  sh.setColumnWidth(1, 320); sh.setColumnWidth(2, 170);
}
function buildList_(ss, tab, heading, sub, statusValue, cols, formats, widths) {
  var sh = ss.getSheetByName(tab) || ss.insertSheet(tab);
  sh.clear();
  sh.setHiddenGridlines(true);
  sh.setTabColor(tab === 'Open' ? INK : SKY);
  title_(sh, heading, sub);
  var rq = ss.getSheetByName('requests'), rc = colMap_(headers_(rq));
  var last = letter_(rq.getLastColumn() || TABS.requests.length);
  var sel = cols.map(function (c) { return letter_(rc[c[0]]); }).join(',');
  var labels = cols.map(function (c) { return letter_(rc[c[0]]) + " '" + c[1] + "'"; }).join(',');
  var q = 'select ' + sel + " where " + letter_(rc.status) + " = '" + statusValue + "' order by " + letter_(rc.createdAt) + ' desc label ' + labels;
  var formula = '=IFERROR(QUERY(requests!$A$2:$' + last + ',"' + q + '",0),"Nothing here yet.")';
  sh.getRange(4, 1).setFormula(formula);
  var width = cols.length + (tab === 'Open' ? 1 : 0);
  if (tab === 'Open') {                       // a small bar next to every request shows how funded it is
    sh.getRange(4, width).setValue('Progress');
    var bars = [];
    for (var i = 5; i < 65; i++) bars.push(['=IF(H' + i + '="","",SPARKLINE(H' + i + ',{"charttype","bar";"max",1;"color1","' + INK + '";"color2","#E9E2F0"}))']);
    sh.getRange(5, width, bars.length, 1).setFormulas(bars);
  }
  sh.getRange(4, 1, 1, width).setBackground(INK).setFontColor('#FFFFFF').setFontWeight('bold').setVerticalAlignment('middle');
  sh.setRowHeight(4, 32);
  sh.setFrozenRows(4);
  Object.keys(formats).forEach(function (k) { sh.getRange(5, Number(k), 500, 1).setNumberFormat(formats[k]); });
  Object.keys(widths).forEach(function (k) { sh.setColumnWidth(Number(k), widths[k]); });
  sh.getRange(5, 1, 500, width).setVerticalAlignment('top');
  var lr = [SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ROW()>4,ISEVEN(ROW()))').setBackground(TINT).setRanges([sh.getRange(5, 1, 500, width)]).build()];
  if (tab === 'Open') lr.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Stalled').setBackground(SOFT_RED).setFontColor('#8A1C14').setBold(true).setRanges([sh.getRange(5, 10, 500, 1)]).build());
  sh.setConditionalFormatRules(lr);
}

// small helper tab (hidden) with the weekly totals that the chart draws
function buildCalc_(ss) {
  var sh = ss.getSheetByName('calc') || ss.insertSheet('calc');
  sh.clear();
  var wk = L_('gifts', 'week'), am = L_('gifts', 'amount'), last = letter_(ss.getSheetByName('gifts').getLastColumn() || TABS.gifts.length);
  var q = 'select ' + wk + ', sum(' + am + ") where " + wk + " <> '' group by " + wk + ' order by ' + wk + " desc limit 12 label " + wk + " 'Week starting', sum(" + am + ") 'Raised (EGP)'";
  sh.getRange(1, 1).setFormula('=IFERROR(QUERY(gifts!$A$2:$' + last + ',"' + q + '",0),{"Week starting","Raised (EGP)"})');
  // open requests ordered by how much is still needed (feeds the funding chart)
  var rq = ss.getSheetByName('requests'), rc = colMap_(headers_(rq)), rl = letter_(rq.getLastColumn() || TABS.requests.length);
  var q2 = 'select ' + letter_(rc.title) + ', ' + letter_(rc.raised) + ', ' + letter_(rc.left) + " where " + letter_(rc.status) + " = 'Open' order by " + letter_(rc.left) + ' desc limit 15 label ' + letter_(rc.title) + " 'Request', " + letter_(rc.raised) + " 'Raised (EGP)', " + letter_(rc.left) + " 'Still needed (EGP)'";
  sh.getRange(1, 4).setFormula('=IFERROR(QUERY(requests!$A$2:$' + rl + ',"' + q2 + '",0),{"Request","Raised (EGP)","Still needed (EGP)"})');
}
function buildCharts_(ss) {
  var sh = ss.getSheetByName('Overview'), open = ss.getSheetByName('Open'), calc = ss.getSheetByName('calc');
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  var funding = sh.newChart().setChartType(Charts.ChartType.BAR)
    .addRange(calc.getRange('D1:F16')).setNumHeaders(1)
    .setOption('title', 'Funding per open request (EGP)').setOption('isStacked', true).setOption('colors', [INK, SKY])
    .setOption('legend', { position: 'bottom' }).setOption('vAxis', { direction: -1 }).setOption('width', 700).setOption('height', 360)
    .setPosition(20, 1, 0, 0).build();
  sh.insertChart(funding);
  var weekly = sh.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(calc.getRange('A1:B13')).setNumHeaders(1)
    .setOption('title', 'Raised per week (EGP)').setOption('colors', [INK]).setOption('legend', { position: 'none' })
    .setOption('hAxis', { direction: -1 }).setOption('width', 700).setOption('height', 320)
    .setPosition(39, 1, 0, 0).build();
  sh.insertChart(weekly);
}

// only you and the people in EDITORS can change anything; everyone else can only look
function protectAll_(ss) {
  var me = Session.getEffectiveUser();
  attempt_(function () { if (EDITORS.length) ss.addEditors(EDITORS); });
  ['Overview', 'Open', 'Completed', 'requests', 'gifts', 'clothes', 'handouts', 'meals', 'mealgifts', 'calc'].forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) return;
    attempt_(function () {
      var list = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
      var p = list.length ? list[0] : sh.protect();
      p.setDescription(n + ': only the owners can edit this tab');
      p.addEditor(me);
      p.removeEditors(p.getEditors().filter(function (u) { return u.getEmail() !== me.getEmail() && EDITORS.indexOf(u.getEmail()) < 0; }));
      EDITORS.forEach(function (e) { p.addEditor(e); });
      if (p.canDomainEdit()) p.setDomainEdit(false);
    });
  });
}

/* ---------- reading ---------- */

function readAll_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  var vals = sh.getDataRange().getValues();
  var hdr = vals[0], out = [];
  for (var r = 1; r < vals.length; r++) {
    var o = {}, empty = true;
    for (var c = 0; c < hdr.length; c++) {
      var v = vals[r][c];
      if (v !== '' && v !== null) empty = false;
      o[hdr[c]] = norm_(hdr[c], v);
    }
    if (!empty && o.id) out.push(o);
  }
  return out;
}
function norm_(col, v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (NUM_FMT[col]) return Number(v) || 0;
  return v === null || v === undefined ? '' : String(v);
}
function outRequest_(o) {
  var r = {
    id: o.id, title: o.title, name: o.name, desc: o.desc, target: Number(o.target) || 0,
    date: o.date, owner: o.owner || '', phone: o.phone || '', createdAt: Number(o.createdAt) || 0,
    photos: photoIds_(o.photos).map(photoUrl_)
  };
  if (o.sample === true || o.sample === 'TRUE' || o.sample === 'true') r.sample = true;
  if (Number(o.deletedAt)) r.deletedAt = Number(o.deletedAt);
  return r;
}
function outClothes_(o) {
  var r = { id: o.id, group: o.group, type: o.type, size: o.size, qty: Number(o.qty) || 0, condition: o.condition, season: o.season, washed: o.washed || 'no',
            holder: o.holder, phone: o.phone || '', state: o.state || 'here', expected: o.expected || '', createdAt: Number(o.createdAt) || 0 };
  if (Number(o.deletedAt)) r.deletedAt = Number(o.deletedAt);
  return r;
}
function outMeal_(o) {
  var r = { id: o.id, title: o.title, date: o.date, place: o.place || '', contact: o.contact || '', phone: o.phone || '', count: Number(o.count) || 0, price: Number(o.price) || 0, createdAt: Number(o.createdAt) || 0 };
  if (Number(o.deletedAt)) r.deletedAt = Number(o.deletedAt);
  return r;
}
function outMealGift_(o) { return { id: o.id, mid: o.mid, n: Number(o.n) || 0, amount: Number(o.amount) || 0, ts: Number(o.ts) || 0 }; }
function outHandout_(o) { return { id: o.id, cid: o.cid, qty: Number(o.qty) || 0, rid: o.rid || '', ts: Number(o.ts) || 0 }; }
function outGift_(o) { return { id: o.id, rid: o.rid, amount: Number(o.amount) || 0, ts: Number(o.ts) || 0 }; }
function photoIds_(cell) {
  try { var a = JSON.parse(cell || '[]'); return Array.isArray(a) ? a.filter(String) : []; } catch (e) { return []; }
}
function photoUrl_(id) { return 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1000'; }

/* ---------- writing ---------- */

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(1, 1, last, 1).getValues();
  for (var i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return 0;
}
var HDR_ = {};
function headers_(sh) {
  var n = sh.getName();
  if (!HDR_[n]) HDR_[n] = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  return HDR_[n];
}
function needRows_(sh, n) { var m = sh.getMaxRows(); if (n > m) sh.insertRowsAfter(m, n - m + 200); }
function writeRow_(sh, hdr, rowNo, obj) {
  needRows_(sh, rowNo);
  var formats = hdr.map(colFormat_);
  var row = hdr.map(function (h) { return COMPUTED[h] || obj[h] === undefined || obj[h] === null ? '' : obj[h]; });
  var rng = sh.getRange(rowNo, 1, 1, hdr.length);
  rng.setNumberFormats([formats]);
  rng.setValues([row]);
}

function saveRequest_(req) {
  if (!req || !req.id) throw new Error('Missing request id');
  var target = Math.round(Number(req.target));
  if (!(target >= 1)) throw new Error('The goal must be a number above zero');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('requests');
  var hdr = headers_(sh);
  var rowNo = findRow_(sh, req.id);
  var oldIds = [];
  if (rowNo) {
    var oldRow = sh.getRange(rowNo, 1, 1, hdr.length).getValues()[0];
    oldIds = photoIds_(oldRow[hdr.indexOf('photos')]);
  }
  // photos: new ones (data:...) go to Google Drive, existing Drive links are kept, removed ones are trashed
  var keep = [];
  (req.photos || []).slice(0, MAX_PHOTOS).forEach(function (p) {
    if (typeof p !== 'string') return;
    if (p.indexOf('data:') === 0) keep.push(uploadPhoto_(p, String(req.id)));
    else { var m = /[?&]id=([^&]+)/.exec(p); if (m) keep.push(m[1]); }
  });
  oldIds.forEach(function (id) { if (keep.indexOf(id) < 0) trash_(id); });
  var createdAt = Number(req.createdAt) || new Date().getTime();
  var obj = {
    id: String(req.id), title: String(req.title || '').slice(0, 70), name: String(req.name || '').slice(0, 40),
    desc: String(req.desc || '').slice(0, 280), target: target, date: String(req.date || ''),
    owner: String(req.owner || '').slice(0, 40), phone: String(req.phone || '').slice(0, 20),
    photos: JSON.stringify(keep), createdAt: createdAt, sample: req.sample ? 'TRUE' : '', created: readable_(createdAt)
  };
  var at = rowNo || sh.getLastRow() + 1;
  writeRow_(sh, hdr, at, obj);
  attempt_(function () { setRowFormulas_('requests', at); });
  return obj;
}

// "delete" in the app: the row stays, marked as deleted, so it can always be restored (at = 0 restores it)
function setDeleted_(tab, id, at) {
  if (tab !== 'requests' && tab !== 'clothes' && tab !== 'meals') throw new Error('Unknown tab');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tab), rowNo = findRow_(sh, id);
  if (!rowNo) throw new Error('That item was not found');
  sh.getRange(rowNo, headers_(sh).indexOf('deletedAt') + 1).setValue(at || '');
}

function cut_(v, n) { return String(v === undefined || v === null ? '' : v).slice(0, n); }
function clothesRow_(c) {
  return { id: String(c.id), group: cut_(c.group, 20), type: cut_(c.type, 30), size: cut_(c.size, 30), qty: Math.round(Number(c.qty)), condition: cut_(c.condition, 20), season: cut_(c.season, 20),
           washed: c.washed === 'yes' ? 'yes' : 'no', holder: cut_(c.holder, 40), phone: cut_(c.phone, 20), state: cut_(c.state, 12) || 'here', expected: cut_(c.expected, 10),
           createdAt: Number(c.createdAt) || new Date().getTime(), deletedAt: Number(c.deletedAt) || '' };
}
function saveClothes_(c) {
  if (!c || !c.id) throw new Error('Missing clothes id');
  if (!(Number(c.qty) >= 1)) throw new Error('The number of pieces must be at least 1');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('clothes'), at = findRow_(sh, c.id) || sh.getLastRow() + 1;
  writeRow_(sh, headers_(sh), at, clothesRow_(c));
  attempt_(function () { setRowFormulas_('clothes', at); });
}
function mealRow_(m) {
  return { id: String(m.id), title: cut_(m.title, 70), date: cut_(m.date, 10), place: cut_(m.place, 60), contact: cut_(m.contact, 40), phone: cut_(m.phone, 20), count: Math.round(Number(m.count)) || 0, price: Math.round(Number(m.price)) || 0,
           createdAt: Number(m.createdAt) || new Date().getTime(), deletedAt: Number(m.deletedAt) || '' };
}
function saveMeal_(m) {
  if (!m || !m.id || !(Number(m.count) >= 1) || !(Number(m.price) >= 1)) throw new Error('The number of meals and the price must be at least 1');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('meals'), at = findRow_(sh, m.id) || sh.getLastRow() + 1;
  writeRow_(sh, headers_(sh), at, mealRow_(m));
  attempt_(function () { setRowFormulas_('meals', at); });
}
function addMealGift_(g) {
  var n = Math.round(Number(g && g.n));
  if (!g || !g.id || !g.mid || !(n >= 1)) throw new Error('Missing contribution details');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('mealgifts');
  if (findRow_(sh, g.id)) return;                       // already saved (a retry): nothing to do
  var m = readAll_('meals').filter(function (x) { return x.id === String(g.mid) && !x.deletedAt; })[0];
  if (!m) throw new Error('That table was not found');
  var left = m.count - readAll_('mealgifts').reduce(function (t, x) { return t + (x.mid === m.id ? x.n : 0); }, 0);
  if (n > left) throw new Error('Only ' + Math.max(0, left) + ' meals are still needed');
  var ts = Number(g.ts) || new Date().getTime(), at = sh.getLastRow() + 1;
  writeRow_(sh, headers_(sh), at, { id: String(g.id), mid: m.id, n: n, amount: n * m.price, ts: ts, time: readable_(ts), name: cut_(g.name, 40) });
  attempt_(function () { setRowFormulas_('mealgifts', at); });
}
function addHandout_(h) {
  var n = Math.round(Number(h && h.qty));
  if (!h || !h.id || !h.cid || !(n >= 1)) throw new Error('Missing hand-out details');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('handouts');
  if (findRow_(sh, h.id)) return;                       // already saved (a retry): nothing to do
  var item = readAll_('clothes').filter(function (c) { return c.id === String(h.cid); })[0];
  if (!item) throw new Error('Those clothes were not found');
  var given = readAll_('handouts').reduce(function (t, x) { return t + (x.cid === item.id ? x.qty : 0); }, 0);
  if (given + n > item.qty) throw new Error('Only ' + Math.max(0, item.qty - given) + ' pieces are left');
  var ts = Number(h.ts) || new Date().getTime(), at = sh.getLastRow() + 1;
  writeRow_(sh, headers_(sh), at, { id: String(h.id), cid: String(h.cid), qty: n, rid: String(h.rid || ''), ts: ts, time: readable_(ts) });
  attempt_(function () { setRowFormulas_('handouts', at); });
}

/* ---------- backup: the app (on Firebase) sends a full copy, we keep it in Drive and refresh the sheet ---------- */

function backup_(snap) {
  ['requests', 'gifts', 'clothes', 'handouts'].forEach(function (k) { if (!snap || !Array.isArray(snap[k])) throw new Error('The backup is incomplete'); });
  var total = function (k) { return readAll_(k).length; };
  // an empty copy never overwrites a sheet that has data
  if (!snap.requests.length && !snap.clothes.length && total('requests') + total('clothes') > 0) throw new Error('The backup was empty, so the sheet was left as it is');
  var day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), name = 'backup-' + day + '.json';
  var f = namedFolder_(BACKUP_FOLDER), json = JSON.stringify(snap), it = f.getFilesByName(name);
  if (it.hasNext()) it.next().setContent(json); else f.createFile(name, json, 'application/json');
  attempt_(function () {
    var all = [], files = f.getFiles();
    while (files.hasNext()) { var x = files.next(); if (/^backup-\d{4}-\d{2}-\d{2}\.json$/.test(x.getName())) all.push(x); }
    all.sort(function (a, b) { return a.getName() < b.getName() ? 1 : -1; }).slice(KEEP_BACKUPS).forEach(function (x) { x.setTrashed(true); });
  });
  replaceTab_('requests', snap.requests.map(function (r) {
    var ids = (r.photos || []).map(function (p) { var m = /[?&]id=([^&]+)/.exec(p); return m ? m[1] : ''; }).filter(String);
    return { id: r.id, title: r.title, name: r.name, desc: r.desc, target: Number(r.target) || 0, date: r.date, owner: r.owner, phone: r.phone, photos: JSON.stringify(ids),
             createdAt: Number(r.createdAt) || 0, sample: r.sample ? 'TRUE' : '', created: readable_(Number(r.createdAt)), deletedAt: Number(r.deletedAt) || '' };
  }));
  replaceTab_('gifts', snap.gifts.map(function (g) { return { id: g.id, rid: g.rid, amount: Number(g.amount) || 0, ts: Number(g.ts) || 0, time: readable_(Number(g.ts)), week: weekStart_(Number(g.ts) || 0), name: cut_(g.name, 40) }; }));
  replaceTab_('clothes', snap.clothes.map(clothesRow_));
  if (Array.isArray(snap.meals)) replaceTab_('meals', snap.meals.map(mealRow_));
  if (Array.isArray(snap.mealgifts)) replaceTab_('mealgifts', snap.mealgifts.map(function (g) { return { id: g.id, mid: g.mid, n: Number(g.n) || 0, amount: Number(g.amount) || 0, ts: Number(g.ts) || 0, time: readable_(Number(g.ts)), name: cut_(g.name, 40) }; }));
  replaceTab_('handouts', snap.handouts.map(function (h) { return { id: h.id, cid: h.cid, qty: Number(h.qty) || 0, rid: h.rid || '', ts: Number(h.ts) || 0, time: readable_(Number(h.ts)) }; }));
  return { day: day, requests: snap.requests.length, clothes: snap.clothes.length };
}
function replaceTab_(name, objs) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), hdr = headers_(sh), last = sh.getLastRow(), n = objs.length;
  needRows_(sh, n + 1);
  if (last > 1) sh.getRange(2, 1, last - 1, hdr.length).clearContent();
  if (!n) return;
  sh.getRange(2, 1, n, hdr.length).setValues(objs.map(function (o) {
    return hdr.map(function (h) { return COMPUTED[h] || o[h] === undefined || o[h] === null ? '' : o[h]; });
  }));
  attempt_(function () {
    var c = colMap_(hdr), all = objs.map(function (o, i) { return rowFormulas_(name, i + 2); });
    Object.keys(all[0]).forEach(function (k) { sh.getRange(2, c[k], n, 1).setFormulas(all.map(function (f) { return [f[k]]; })); });
  });
}

function eraseRequest_(id) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('requests'), hdr = headers_(sh);
  var rowNo = findRow_(sh, id);
  if (rowNo) {
    photoIds_(sh.getRange(rowNo, 1, 1, hdr.length).getValues()[0][hdr.indexOf('photos')]).forEach(trash_);
    sh.deleteRow(rowNo);
  }
  var g = ss.getSheetByName('gifts'), gh = headers_(g), last = g.getLastRow();
  if (last >= 2) {
    var vals = g.getRange(1, 1, last, gh.length).getValues(), col = gh.indexOf('rid');
    for (var i = vals.length - 1; i >= 1; i--) if (String(vals[i][col]) === String(id)) g.deleteRow(i + 1);
  }
}

function addGift_(g) {
  if (!g || !g.id || !g.rid) throw new Error('Missing contribution details');
  var amount = Math.round(Number(g.amount));
  if (!(amount >= 1)) throw new Error('The amount must be at least 1');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('gifts'), hdr = headers_(sh);
  if (findRow_(sh, g.id)) return;                       // already saved (a retry): nothing to do
  var ts = Number(g.ts) || new Date().getTime(), at = sh.getLastRow() + 1;
  writeRow_(sh, hdr, at, { id: String(g.id), rid: String(g.rid), amount: amount, ts: ts, time: readable_(ts), week: weekStart_(ts), name: cut_(g.name, 40) });
  attempt_(function () { setRowFormulas_('gifts', at); });
}

function removeRow_(tab, id) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tab);
  var rowNo = findRow_(sh, id);
  if (rowNo) sh.deleteRow(rowNo);
}

/* ---------- photos live in a Google Drive folder ---------- */

function namedFolder_(name) { var it = DriveApp.getFoldersByName(name); return it.hasNext() ? it.next() : DriveApp.createFolder(name); }
function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('folderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* recreate below */ } }
  var f = namedFolder_(PHOTO_FOLDER);
  props.setProperty('folderId', f.getId());
  return f;
}
function uploadPhoto_(dataUrl, reqId) {
  var m = /^data:(image\/[a-zA-Z+.-]+);base64,(.+)$/.exec(dataUrl);
  if (!m) throw new Error('That photo could not be read');
  var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'request-' + reqId + '-' + new Date().getTime() + '.jpg');
  var file = folder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}
function trash_(id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* already gone */ } }
