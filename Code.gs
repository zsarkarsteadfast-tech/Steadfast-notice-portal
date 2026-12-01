/**
 * Steadfast Update Hub - Google Apps Script backend
 * Reads your existing tabs (SFC Notice, QA Follow-up, IB Product Knowledge, Police Station)
 * and adds 4 helper tabs when you run setup(): Users, Reports, Ticker, Links.
 *
 * 1) Paste this whole file into Extensions > Apps Script (in the Google Sheet)
 * 2) Run setup() once, then Deploy > New deployment > Web app
 *    (Execute as: Me, Who has access: Anyone). The site uses password login and server-validated sessions; FIRST_ADMIN below is auto-approved as admin the first time setup() runs.
 */
var FIRST_ADMIN = PropertiesService.getScriptProperties().getProperty('PORTAL_FIRST_ADMIN') || ''; // private setup configuration
var SHEET_ID = PropertiesService.getScriptProperties().getProperty('PORTAL_SHEET_ID') || '';
var QA_DATA_SHEET_ID = '1_Pb32Lc3lhceT1aCNUVekZAakmkYxjGoDjYarKaamwM';
var QA_DATA_GID = 0;
// Any valid email may request access; an admin must approve it.
var TZ        = 'Asia/Dhaka';
var NOTICE_TABS = [{tab: 'SFC Notice', group: 'cs'}, {tab: 'QA Follow-up', group: 'qa'}];   // cs = CS Official Notice, qa = QA Follow-up
var FAQ_TAB = 'IB Product Knowledge';
var POLICE_TAB = 'Police Station';

/* ------------------------------ entry points ------------------------------ */
function doGet() { return out_({ok: true, name: 'Steadfast Update Hub API'}); }

function doPost(e) {
  var req,changed=false;
  try {
    req = JSON.parse(e.postData.contents);
    changed=!/^(login|logout|load|loadSection|translateNotices)$/.test(req.action||'');
    if(changed)invalidatePortalCache_();
    return out_(handle_(req));
  } catch (err) {
    return out_({error: String(err.message || err), code: err.code || 'error'});
  } finally { if(changed)invalidatePortalCache_(); }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(code, msg) { var e = new Error(msg || code); e.code = code; throw e; }

function handle_(req) {
  if (req.action === 'login') { var signedIn = lock_(function () { return login_(req); }); var initial = load_(signedIn.user); initial.token = signedIn.token; return initial; }
  if (req.action === 'forgotPassword') return forgotPassword_(req);
  var user = sessionUser_(req.token);
  if (req.action === 'logout') { removeSession_(req.token); return {ok: true}; }
  if (req.action === 'changePassword') return lock_(function () { return changePassword_(req, user); });

  switch (req.action) {
    case 'verifyQaCode': return verifyQaCode_(req,user);
    case 'getQaData': return getQaData_(req,user);
    case 'load': return load_(user);
    case 'loadSection': return sectionData_(req, user);
    case 'translateNotices': return translateNotices_(req,user);
    case 'report': return lock_(function () { return report_(req, user); });
  }
  if (user.role === 'viewer') fail_('forbidden', 'Editors only');
  switch (req.action) {
    case 'setExpired': return lock_(function () { return setExpired_(req, user); });
    case 'dismiss': return lock_(function () { delReports_(Number(req.id)); return mutationPatch_(user,'reports'); });
    case 'saveTicker': return lock_(function () { return saveTicker_(req.messages); });
    case 'saveLink': return lock_(function () { return saveLink_(req, user); });
    case 'deleteLink': return lock_(function () { return deleteLink_(req, user); });
    case 'deleteFaq': return lock_(function () { return deleteFaq_(req, user); });
    case 'saveFaq': return lock_(function () { return saveFaq_(req, user); });
  }
  if (user.role !== 'admin' && user.role !== 'superadmin') fail_('forbidden', 'Admins only');
  switch (req.action) {
    case 'saveAnnouncement': return lock_(function(){return saveAnnouncement_(req,user);});
    case 'saveNotice': return lock_(function () { return saveNotice_(req, user); });
    case 'createNotice': return lock_(function () { req.id = 0; return saveNotice_(req, user); });
    case 'deleteNotice': return lock_(function () { return deleteNotice_(req, user); });
    case 'resetPassword': return lock_(function () { return resetPassword_(req, user); });
    case 'dismissResetRequest': return lock_(function () { return dismissResetRequest_(req, user); });
    case 'saveUser': return lock_(function () { return saveUser_(req, user); });
    case 'deleteUser': return lock_(function () { return deleteUser_(req, user); });
  }
  fail_('bad', 'Unknown action');
}

function lock_(fn) {
  var l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

/* ------------------------------ sheet helpers ------------------------------ */
var requestSpreadsheet_;
function ss_() { if(!requestSpreadsheet_)requestSpreadsheet_=SpreadsheetApp.openById(SHEET_ID);return requestSpreadsheet_; }
function tab_(name) { var s = ss_().getSheetByName(name); if (!s) fail_('server', 'Missing tab: ' + name); return s; }

function readTab_(sh) {
  var vals = sh.getDataRange().getValues();
  var cols = {}, rows = [];
  if (!vals.length) return {sh: sh, cols: cols, rows: rows};
  vals[0].forEach(function (h, i) {
    var k = String(h).trim().toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
    if (k && cols[k] === undefined) cols[k] = i;
  });
  for (var r = 1; r < vals.length; r++) {
    var o = {_row: r + 1};
    for (var k in cols) o[k] = vals[r][cols[k]];
    rows.push(o);
  }
  return {sh: sh, cols: cols, rows: rows};
}

function s_(v) { return v === null || v === undefined ? '' : String(v); }
function nz_(v) { var t = s_(v).trim(); return /^(_|-|n\/a|na|null)$/i.test(t) ? '' : t; }
function yes_(v) { return v === true || /^(yes|y|true|1|expired|urgent)$/i.test(s_(v).trim()); }
function pad_(n) { return (n < 10 ? '0' : '') + n; }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm"); }
function h32_(s) { var h = 5381; for (var i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return h >>> 0; }

var MONTHS_ = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
function parseDate_(v, y, m) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var t = s_(v).trim(), a;
  if ((a = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/))) {          // M/D/YYYY (as in your sheet)
    var yr = +a[3]; if (yr < 100) yr += 2000;
    if (+a[1] >= 1 && +a[1] <= 12 && +a[2] >= 1 && +a[2] <= 31) return yr + '-' + pad_(+a[1]) + '-' + pad_(+a[2]);
  }
  if ((a = t.match(/^(\d{4})-(\d{2})-(\d{2})/))) return a[0];
  var mi = MONTHS_.indexOf(s_(m).trim().toLowerCase().slice(0, 3));
  if (Number(y) && mi >= 0) return Number(y) + '-' + pad_(mi + 1) + '-01';
  return '';
}

/* ------------------------------ notices ------------------------------ */
var GENERIC_ = /^(notice|নোটিশ|ঘোষণা|ঘোষণা|বিজ্ঞপ্তি|announcement|official notice|অফিসিয়াল নোটিশ|জরুরি ঘোষণা|জরুরি নোটিশ|গুরুত্বপূর্ণ বিজ্ঞপ্তি|জরুরি আপডেট|hello team)\s*[!:।]?$/i;
function lineClean_(l) {
  return l.replace(/[\u200b\u200c\u200d\ufeff]/g, '').trim()
    .replace(/^[^\p{L}\p{M}\p{N}“"(\[]+/u, '')
    .replace(/[^\p{L}\p{M}\p{N}”")\]?!.।]+$/u, '').trim();
}
function cut_(s, n) {
  if (s.length <= n) return s;
  var c = s.slice(0, n), i = c.lastIndexOf(' ');
  return (i > n * 0.5 ? c.slice(0, i) : c) + '…';
}
function splitNotice_(text) {
  var lines = s_(text).replace(/\r/g, '').split('\n');
  var urgent = /জরুরি|urgent/i.test(lines.slice(0, 4).join(' '));
  for (var i = 0; i < lines.length; i++) {
    var c = lineClean_(lines[i]);
    if (!c || GENERIC_.test(c)) continue;
    c = c.replace(/^(বিষয়|subject|নোটিশ|notice)\s*[:：]\s*/i, '').trim();
    var rest = lines.slice(i + 1).join('\n').trim();
    if (!rest) return {title: cut_(c, 80), body: c.length > 80 ? c : '', urgent: urgent};
    return {title: cut_(c, 120), body: rest, urgent: urgent};
  }
  return {title: cut_(lineClean_(s_(text)) || s_(text).trim(), 80), body: '', urgent: urgent};
}

function noticeId_(tabName, r, seen) {
  if (Number(r.notice_id) > 0) return Number(r.notice_id);
  var key = tabName + '|' + r.date_key + '|' + s_(r.notice).trim().slice(0, 80);
  seen[key] = (seen[key] || 0) + 1;
  return h32_(key + '|' + seen[key]);
}

function noticesOf_(nt) {
  var sh = ss_().getSheetByName(nt.tab);
  if (!sh) return [];
  var d = readTab_(sh), seen = {}, out = [], today = today_();
  d.rows.forEach(function (r) {
    var txt = s_(r.notice).trim();
    if (!txt) return;
    var date = parseDate_(r.date, r.year, r.month);
    r.date_key = date;
    var id = noticeId_(nt.tab, r, seen);
    var sp = splitNotice_(txt);
    var combined = (nz_(r.title) + (s_(r.body) ? '\n\n' + s_(r.body) : '')).trim();
    var externalChange = nz_(r.title) && combined !== txt;
    var title = externalChange ? sp.title : (nz_(r.title) || sp.title);
    var exp = yes_(r.expired) || /^expired$/i.test(s_(r.status).trim());
    if (!exp && r.expires) { var ex = parseDate_(r.expires, '', ''); if (ex && ex < today) exp = true; }
    var urgent = d.cols.urgent !== undefined && s_(r.urgent).trim() !== '' ? yes_(r.urgent) : sp.urgent;
    out.push({
      id: id, tab: nt.tab, src: nt.group, date: date,
      cat: s_(r.type).replace(/\s+/g, ' ').trim() || 'General',
      topics: parseNoticeTopics_(r.topics),
      title: title, body: externalChange ? sp.body : (d.cols.body !== undefined && s_(r.body) ? s_(r.body) : sp.body), expires: r.expires ? parseDate_(r.expires, "", "") : "", revision: digest_(JSON.stringify(r)), urgent: urgent ? 1 : 0, expired: exp ? 1 : 0,
      ann: nz_(r.announced_by), appr: nz_(r.approved_by),
      upd: {by: nz_(r.sheet_update_by), at: ''}
    });
  });
  return out;
}
function notices_() {
  var all = [];
  NOTICE_TABS.forEach(function (nt) { all = all.concat(noticesOf_(nt)); });
  return stampNotices_(all);
}

/* ------------------------------ FAQ (IB Product Knowledge) ------------------------------ */
var NUMLINE_ = /^[^\p{L}\p{N}]*\d+\s*[.)]\s*/u;
function lastQuestion_(s) {
  var lines = s_(s).replace(/\r/g, '').split('\n'), idx = -1;
  for (var i = 0; i < lines.length; i++) if (NUMLINE_.test(lines[i].trim())) idx = i;
  var q = idx >= 0 ? lines.slice(idx).join(' ') : lines.filter(function (x) { return x.trim(); }).slice(-1).join(' ');
  return q.replace(NUMLINE_, '').replace(/\s+/g, ' ').replace(/[^\p{L}\p{M}\p{N}?)\]”"।.]+$/u, '').trim();
}
function trimHeaders_(a) {
  var lines = a.split('\n');
  while (lines.length > 1) {
    var l = lines[lines.length - 1].trim();
    if (l === '' || (/^[^\p{L}\p{N}]/u.test(l) && l.length < 70)) lines.pop(); else break;
  }
  return lines.join('\n').trim();
}
function parseQA_(text) {
  var t = s_(text).replace(/\r/g, '').trim();
  var parts = t.split(/Answer\s*[:：]/i);
  if (parts.length < 2) return [];
  var out = [], q = lastQuestion_(parts[0]);
  for (var k = 1; k < parts.length; k++) {
    var seg = parts[k], a = seg, next = '';
    if (k < parts.length - 1) {
      var m = seg.search(/\n[ \t]*[^\p{L}\p{N}\n]*\d+\s*[.)]\s/u);
      if (m >= 0) { a = seg.slice(0, m); next = seg.slice(m + 1); }
    }
    a = trimHeaders_(a.trim());
    if (q && a) out.push({q: q, a: a});
    q = lastQuestion_(next);
  }
  return out;
}
function faqs_() {
  var sh = ss_().getSheetByName(FAQ_TAB);
  if (!sh) return [];
  var d = readTab_(sh), seen = {}, out = [];
  d.rows.forEach(function (r) {
    var cat = s_(r.type).replace(/\s+/g, ' ').trim() || 'General';
    var date = parseDate_(r.date, r.year, r.month);
    var pairs = s_(r.question || r.q).trim() ? [{q:s_(r.question || r.q),a:s_(r.answer || r.a)}] : parseQA_(r.service);
    pairs.forEach(function (p) {
      var key = 'faq|' + cat + '|' + p.q.slice(0, 80);
      seen[key] = (seen[key] || 0) + 1;
      out.push({id: h32_(key + '|' + seen[key]), cat: cat, q: p.q, a: p.a, upd: {by: nz_(r.added_by), at: ''}, date: date, sourceRevision: digest_(p.q + '\n' + p.a)});
    });
  });
  // Keep edits in a separate helper tab so the original knowledge sheet is never overwritten.
  var edits = ss_().getSheetByName('FAQ Edits');
  if (edits) {
    var ed = readTab_(edits), byId = {};
    ed.rows.forEach(function (r) { if (s_(r.faq_id).trim()) byId[s_(r.faq_id).trim()] = r; });
    out.forEach(function (f) {
      var r = byId[String(f.id)];
      if (r && (!s_(r.source_revision) || s_(r.source_revision) === f.sourceRevision)) { if (/^deleted$/i.test(s_(r.status))) { f.deleted = true; return; } f.q = s_(r.q) || f.q; f.a = s_(r.a); f.upd = {by: s_(r.updated_by), at: s_(r.updated_at)}; }
    });
  }
  if (edits) ed.rows.forEach(function(r){ if (/^active$/i.test(s_(r.status)) && !s_(r.source_revision) && !out.some(function(f){return String(f.id)===s_(r.faq_id);}) && s_(r.q).trim()) out.push({id:Number(r.faq_id),cat:s_(r.cat)||'General',q:s_(r.q),a:s_(r.a),upd:{by:s_(r.updated_by),at:s_(r.updated_at)}}); });
  return out.filter(function(f){return !f.deleted;});
}

function saveFaq_(req, user) {
  var f = req.faq || {}, id = s_(f.id).trim();
  var q = s_(f.q).trim(), a = s_(f.a).trim(), cat = s_(f.cat).trim();
  if (!/^\d+$/.test(id) || !q || !a || q.length > 5000 || a.length > 20000 || cat.length > 150)
    fail_('bad', 'Invalid FAQ content');
  var existing = faqs_().filter(function (x) { return String(x.id) === id; })[0];
  if (!existing) existing = {cat:cat || 'General', sourceRevision:''};
  // Prevent changing an FAQ into a different record by tampering with its identity.
  if (cat && cat !== existing.cat) fail_('conflict', 'FAQ category changed; reload and try again');
  var sh = ensureTab_(ss_(), 'FAQ Edits', ['faq_id', 'cat', 'q', 'a', 'updated_by', 'updated_at', 'source_revision', 'status']);
  var d = readTab_(sh), hit = null;
  d.rows.forEach(function (r) { if (s_(r.faq_id).trim() === id) hit = r; });
  var values = [Number(id), existing.cat, q, a, user.name || user.email, now_(),existing.sourceRevision || '', 'Active'];
  if (hit) sh.getRange(hit._row, 1, 1, values.length).setValues([values]);
  else sh.appendRow(values);
  audit_(user, 'EDIT_FAQ', 'faq', id, q, 'FAQ question and answer updated', FAQ_TAB);
  return mutationPatch_(user,'faqs');
}

/* ------------------------------ police station lookup ------------------------------ */
function police_() {
  var sh = ss_().getSheetByName(POLICE_TAB);
  if (!sh) return [];
  return readTab_(sh).rows.map(function (r) {
    var name = s_(r.name || r.police_station).replace(/\s+/g, ' ').trim();
    var hub = s_(r.hub).replace(/\s+/g, ' ').trim();
    var type = s_(r.type).replace(/\s+/g, ' ').trim();
    var status = s_(r.status).replace(/\s+/g, ' ').trim();
    var id = s_(r.id || r.record_id).trim();
    var area = s_(r.area || r.areas || r.delivery_area).replace(/\s+/g, ' ').trim();
    return {id: id, name: name, ps: name, hub: hub, type: type, status: status, area: area};
  }).filter(function (x) { return x.hub || x.name || x.area; });
}

/* ------------------------------ users, links, reports, ticker ------------------------------ */
function ids_(v) {
  var t = s_(v).trim().toLowerCase();
  if (t === 'all' || t === '*') return 'all';
  return t.split(/[,\s;]+/).filter(Boolean).map(Number).filter(function (n) { return isFinite(n); });
}

/* Content tabs use one permission map; future tabs are opt-in unless explicitly allowed. */
function portalTabs_(){return [
  {id:'notice',en:'Notice',bn:'নোটিশ',legacy:'n'},
  {id:'faq',en:'FAQ',bn:'প্রশ্নোত্তর',legacy:'f'},
  {id:'sop',en:'SOP',bn:'SOP'},
  {id:'ranking',en:'Ranking',bn:'র‍্যাংকিং'},
  {id:'sheets',en:'Sheets',bn:'শিট',legacy:'s'}
];}
function cleanTabMap_(value){
  var out={};if(!value||typeof value!=='object'||Array.isArray(value))return out;
  Object.keys(value).forEach(function(k){if(/^[a-z][a-z0-9_-]{0,49}$/.test(k)&&k!=='admin')out[k]=value[k]===true||value[k]===1||value[k]==='1';});
  return out;
}
function userTabPermissions_(r){
  var legacy={n:yes_(r.notice)?1:0,f:yes_(r.faq)?1:0,s:yes_(r.sheets)?1:0,ids:ids_(r.sheet_ids)},stored=null;
  try{stored=JSON.parse(s_(r.tab_permissions)||'null');}catch(e){}
  var sections=stored&&typeof stored==='object'&&!Array.isArray(stored)?cleanTabMap_(stored):{notice:!!legacy.n,faq:!!legacy.f,sop:true,ranking:true,sheets:!!legacy.s};
  legacy.sections=sections;legacy.futureTabs=yes_(r.future_tabs);
  legacy.n=sections.notice?1:0;legacy.f=sections.faq?1:0;legacy.s=sections.sheets?1:0;
  return legacy;
}
function canTab_(user,id){
  if(id==='admin')return user.role==='admin'||user.role==='superadmin';
  if(id==='qaOnly')return !!user.qaAccess;
  if(user.role!=='viewer')return true;
  var p=user.perms||{},sections=p.sections;
  if(sections&&Object.prototype.hasOwnProperty.call(sections,id))return !!sections[id];
  var legacy={notice:'n',faq:'f',sheets:'s'};
  if(!sections&&legacy[id])return !!p[legacy[id]];
  if(!sections&&(id==='sop'||id==='ranking'))return true;
  return !!p.futureTabs;
}

function userOf_(r) {
  var role = s_(r.role).trim().toLowerCase();
  var email = s_(r.email).trim().toLowerCase();
  if (email === String(FIRST_ADMIN||'').trim().toLowerCase()) role = 'superadmin';
  if (['superadmin','admin','editor'].indexOf(role) < 0) role = 'viewer';
  var st = s_(r.status).trim().toLowerCase();
  if (st !== 'pending' && st !== 'blocked') st = 'active';
  return {
    email: s_(r.email).trim().toLowerCase(), name: s_(r.name).trim(), role: role, status: st,
    perms: userTabPermissions_(r),
    qaAccess: yes_(r.qa_access),
    req: s_(r.requested_at)
  };
}
var requestUsers_;
function users_() { if(!requestUsers_)requestUsers_=readTab_(tab_('Users')).rows.map(userOf_).filter(function(u){return u.email;}); return requestUsers_; }
function findUser_(email) {
  var all = users_();
  for (var i = 0; i < all.length; i++) if (all[i].email === email) {
    if (!all[i].name) all[i].name = email.split('@')[0].split(/[._-]+/).map(function (w) { return w.charAt(0).toUpperCase() + w.slice(1); }).join(' ');
    return all[i];
  }
  return null;
}
function requestAccess_(email) {
  var d = readTab_(tab_('Users'));
  for (var i = 0; i < d.rows.length; i++) if (s_(d.rows[i].email).trim().toLowerCase() === email) return;
  d.sh.appendRow([email, 'viewer', '', 'pending', 'no', 'no', 'no', '', now_()]);
}
function links_() {
  return readTab_(tab_('Links')).rows.filter(function (r) { return s_(r.title).trim(); }).map(function (r) {
    var type = /police/i.test(s_(r.type)) ? 'police' : 'link', url = s_(r.url).trim();
    if (type === 'link' && !/^https?:\/\//i.test(url)) url = '';
    return {id: Number(r.id) || h32_(s_(r.title)), cat: s_(r.category).trim() || 'IB', title: s_(r.title).trim(), desc: s_(r.description).trim(), url: url, type: type, upd: {by: '', at: ''}};
  });
}
function reports_(user) {
  var rows = readTab_(tab_('Reports')).rows.map(function (r) {
    return {id: Number(r.id), nid: Number(r.notice_id), by: s_(r.reported_by).toLowerCase(), note: s_(r.note), date: parseDate_(r.date, '', '')};
  });
  return user.role === 'viewer' ? rows.filter(function (r) { return r.by === user.email; }) : rows;
}
function ticker_() {
  return readTab_(tab_('Ticker')).rows.map(function (r) { return s_(r.message).trim(); }).filter(Boolean);
}

function audit_(user, action, targetType, targetId, title, details, tabName) {
  var sh = ensureTab_(ss_(), 'Edit History', ['event_at', 'actor_email', 'actor_name', 'action', 'target_type', 'target_id', 'title', 'details', 'tab']);
  sh.appendRow([now_(), s_(user.email), s_(user.name), s_(action), s_(targetType), s_(targetId), s_(title).slice(0, 1000), s_(details).slice(0, 5000), s_(tabName)]);
}
function history_() {
  var sh = ss_().getSheetByName('Edit History');
  if (!sh) return [];
  return readTab_(sh).rows.slice(-500).reverse().map(function (r) {
    return {at: s_(r.event_at), email: s_(r.actor_email), name: s_(r.actor_name), action: s_(r.action), target_type: s_(r.target_type), id: s_(r.target_id), title: s_(r.title), details: s_(r.details), tab: s_(r.tab)};
  });
}

/* Small, private server cache shared by authenticated reads. Permissions are
 * applied after retrieval; account status and credentials are checked every request.
 * Short expiry also covers edits/imports that do not fire the sheet edit trigger. */
function portalCacheKey_(name) { return 'portal-v24:' + name; }
function invalidatePortalCache_() {
  CacheService.getScriptCache().removeAll([portalCacheKey_('shared'),portalCacheKey_('history')]);
}
function portalCached_(name,build,maxAge) {
  var cache=CacheService.getScriptCache(),key=portalCacheKey_(name),meta,parts,values;
  try {
    meta=JSON.parse(cache.get(key)||'null');
    if(meta&&meta.count>0&&meta.count<=100&&Date.now()-meta.at<(maxAge||8000)){
      parts=[];for(var i=0;i<meta.count;i++)parts.push(key+':'+meta.id+':'+i);
      values=cache.getAll(parts);
      if(parts.every(function(k){return typeof values[k]==='string';}))return JSON.parse(parts.map(function(k){return values[k];}).join(''));
    }
  } catch(ignored) {}
  var result=build();
  try {
    var raw=JSON.stringify(result),id=Utilities.getUuid(),chunks={},count=Math.ceil(raw.length/12000);
    if(count>0&&count<=100){
      for(var j=0;j<count;j++)chunks[key+':'+id+':'+j]=raw.slice(j*12000,(j+1)*12000);
      cache.putAll(chunks,maxAge?Math.min(21600,Math.ceil(maxAge/1000)):30);
      cache.put(key,JSON.stringify({id:id,count:count,at:Date.now()}),maxAge?Math.min(21600,Math.ceil(maxAge/1000)):30);
    }
  } catch(ignored) {}
  return result;
}
function sharedPortalData_() {
  return portalCached_('shared',function(){
    var sop=sopData_(),links=links_(),police=links.some(function(l){return l.type==='police';})?police_():null;
    return {notices:notices_(),faqs:faqs_(),sops:sop.entries,sopCategories:sop.categories,
      ranking:ranking_(),sheets:links,police:police,policeMeta:police?policeMeta_(police):null,ticker:ticker_()};
  });
}
function load_(user) {
  var can=function(k){return canTab_(user,{n:'notice',f:'faq',s:'sheets'}[k]||k);},shared=sharedPortalData_();
  var links=can('s')?shared.sheets.filter(function(l){return user.role!=='viewer'||user.perms.ids==='all'||user.perms.ids.indexOf(l.id)>-1;}):[];
  var policeAllowed=links.some(function(l){return l.type==='police';});
  var d={user:user,notices:can('n')?shared.notices:[],faqs:can('f')?shared.faqs:[],
    sops:can('sop')?shared.sops:[],sopCategories:can('sop')?shared.sopCategories:[],ranking:can('ranking')?shared.ranking:{years:[],entries:[],issues:[]},
    sheets:links,police:policeAllowed?shared.police:null,policeMeta:policeAllowed?shared.policeMeta:null,
    permissionsVersion:2,tabCatalog:portalTabs_(),announcementConfig:can('n')||user.role==='admin'?announcementConfig_():{mode:'off'},ticker:shared.ticker,reports:reports_(user),users:null,resetRequests:[],history:[]};
  if(user.role==='admin'||user.role==='superadmin'){d.users=users_();d.resetRequests=resetRequests_();d.history=portalCached_('history',history_);}
  return d;
}


function qaAllowed_(u){if(!u||u.status!=='active'||!u.qaAccess)fail_('forbidden','QA access is not enabled');}
function verifyQaCode_(req,u){qaAllowed_(u);var c=CacheService.getScriptCache(),k='qa-attempt:'+digest_(u.email),n=Number(c.get(k)||0);if(n>=5)fail_('rate','Too many attempts');var code=PropertiesService.getScriptProperties().getProperty('QA_ACCESS_CODE')||'';if(!code)fail_('server','Set QA_ACCESS_CODE in Script Properties');if(String(req.code||'')!==code){c.put(k,String(n+1),900);fail_('credentials','Incorrect QA code');}c.remove(k);var token=Utilities.getUuid()+Utilities.getUuid();c.put('qa-session:'+digest_(token),JSON.stringify({email:u.email}),900);ensureTab_(ss_(),'QA Access Log',['event_at','email','event','result']).appendRow([now_(),u.email,'Unlock','Success']);return {ok:true,qaToken:token};}
function getQaData_(req,u){qaAllowed_(u);var raw=CacheService.getScriptCache().get('qa-session:'+digest_(String(req.qaToken||'')));if(!raw||JSON.parse(raw).email!==u.email)fail_('auth','QA session expired');var sh=SpreadsheetApp.openById(QA_DATA_SHEET_ID).getSheetById(QA_DATA_GID);if(!sh)fail_('server','QA sheet gid 0 not found');var v=sh.getDataRange().getDisplayValues();if(v.length<2)return {ok:true,rows:[],updatedAt:now_()};var h=v[0].map(function(x){return String(x||'').toLowerCase().replace(/[^a-z0-9]/g,'');}),a={timestamp:['timestamp','date','datetime'],callerNumber:['callersnumber','callernumber','phonenumber'],ibAgent:['ibagent','agentname','agent'],queryType:['querytype','fcrnfcr'],generalQuery:['generalquery','querycategory'],complainType:['complaintype','complaintcategory','complaint'],merchantId:['merchantid'],consignmentId:['consignmentid'],agentComment:['ibcomments','agentcomment','comments']},ix={};Object.keys(a).forEach(function(k){ix[k]=h.findIndex(function(x){return a[k].indexOf(x)>-1;});});var rows=v.slice(1).map(function(r,i){var o={_row:i+2};Object.keys(ix).forEach(function(k){o[k]=ix[k]>=0?r[ix[k]]:'';});return o;}).filter(function(o){return Object.keys(o).some(function(k){return k!=='_row'&&o[k];});});return {ok:true,rows:rows.slice(-1500).reverse(),updatedAt:now_(),total:rows.length};}

/* ------------------------------ writes ------------------------------ */
function delReports_(nid) {
  var d = readTab_(tab_('Reports')), c = d.cols.notice_id;
  if (c === undefined) return;
  for (var i = d.rows.length - 1; i >= 0; i--) if (Number(d.rows[i].notice_id) === nid) d.sh.deleteRow(d.rows[i]._row);
}
function report_(req, user) {
  if(!canTab_(user,'notice'))fail_('forbidden','Notice access required');
  var nid = Number(req.id);
  var exists = notices_().some(function (n) { return n.id === nid && !n.expired; });
  if (!exists) fail_('bad', 'Notice not found');
  var d = readTab_(tab_('Reports'));
  for (var i = 0; i < d.rows.length; i++)
    if (Number(d.rows[i].notice_id) === nid && s_(d.rows[i].reported_by).toLowerCase() === user.email) return mutationPatch_(user,'reports');
  d.sh.appendRow([Date.now(), nid, user.email, s_(req.note).slice(0, 500), today_()]);
  return mutationPatch_(user,'reports');
}
function setExpired_(req, user) {
  var nt = NOTICE_TABS.filter(function (x) { return x.tab === req.tab; })[0];
  if (!nt) fail_('bad', 'Unknown tab');
  var sh = tab_(nt.tab), d = readTab_(sh), seen = {}, hit = null, id = Number(req.id);
  d.rows.forEach(function (r) {
    if (!s_(r.notice).trim()) return;
    r.date_key = parseDate_(r.date, r.year, r.month);
    if (noticeId_(nt.tab, r, seen) === id) hit = r;
  });
  if (!hit) fail_('bad', 'Notice not found');
  var col = d.cols.expired;
  if (col === undefined) { col = sh.getLastColumn(); sh.getRange(1, col + 1).setValue('Expired'); }
  allowPortalRow_(sh,hit._row,sh.getLastColumn());
  sh.getRange(hit._row, col + 1).setValue(req.expired ? 'Yes' : '');
  if(d.cols.status!==undefined)sh.getRange(hit._row,d.cols.status+1).setValue(req.expired?'Expired':'Active');
  if (d.cols.sheet_update_by !== undefined) { var cell=sh.getRange(hit._row,d.cols.sheet_update_by+1),rule=cell.getDataValidation();if(rule)cell.setDataValidation(rule.copy().setAllowInvalid(true).build());cell.setValue(user.name); }
  if (req.expired) {
    audit_(user, 'MARK_EXPIRED', 'notice', id, s_(hit.title) || splitNotice_(hit.notice).title, 'Notice marked as expired', nt.tab);
    delReports_(id);
  } else {
    audit_(user, 'RESTORE_NOTICE', 'notice', id, s_(hit.title) || splitNotice_(hit.notice).title, 'Notice restored to active status', nt.tab);
  }
  return mutationPatch_(user,'notices,reports');
}
function saveTicker_(msgs) {
  var sh = tab_('Ticker'), list = (msgs || []).map(function (m) { return s_(m).trim().slice(0, 300); }).filter(Boolean).slice(0, 20);
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 1).clearContent();
  if (list.length) sh.getRange(2, 1, list.length, 1).setNumberFormat('@').setValues(list.map(function (m) { return [m]; }));
  return {ok:true,patch:{ticker:list}};
}
function saveUser_(req, me) {
  var email = s_(req.email).trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) fail_('bad', 'Bad email');
  var role = ['viewer', 'editor', 'admin','superadmin'].indexOf(req.role) > -1 ? req.role : 'viewer';
  if(role==='superadmin' && me.role!=='superadmin') fail_('forbidden','Only Super Admin can assign Super Admin');
  var st = ['active', 'blocked'].indexOf(req.status) > -1 ? req.status : 'active';
  if (email === me.email && (role !== 'admin' || st !== 'active')) fail_('self', 'You cannot block or demote yourself');
  var p = req.perms || {}, ids = p.ids === 'all' ? 'all' : (p.ids || []).map(Number).filter(isFinite).join(',');
  var sections=Object.prototype.hasOwnProperty.call(p,'sections')?cleanTabMap_(p.sections):null;
  var yn = function (b) { return b ? 'yes' : 'no'; };
  var d = readTab_(tab_('Users')), row = null;
  d.rows.forEach(function (r) { if (s_(r.email).trim().toLowerCase() === email) row = r; });
  var keep = row ? s_(row.name) : '';
  if(row && s_(row.role).toLowerCase()==='superadmin' && me.role!=='superadmin') fail_('forbidden','Only Super Admin can manage Super Admin');
  var qaAccess = me.role==='superadmin' ? !!req.qaAccess : (row ? yes_(row.qa_access) : false);
  if(!sections){sections=row?userTabPermissions_(row).sections:{sop:true,ranking:true};sections.notice=!!p.n;sections.faq=!!p.f;sections.sheets=!!p.s;}
  p.n=!!sections.notice;p.f=!!sections.faq;p.s=!!sections.sheets;
  var future=Object.prototype.hasOwnProperty.call(p,'futureTabs')?!!p.futureTabs:row?yes_(row.future_tabs):false;
  ['tab_permissions','future_tabs','qa_access'].forEach(function(key){if(d.cols[key]===undefined){var col=d.sh.getLastColumn();d.sh.getRange(1,col+1).setValue(key==='tab_permissions'?'Tab Permissions':key==='future_tabs'?'Future Tabs':'QA Access');d.cols[key]=col;}});
  var vals = [email, role, keep, st, yn(p.n), yn(p.f), yn(p.s), ids, ''];
  if (row) { vals[8] = s_(row.requested_at); d.sh.getRange(row._row, 1, 1, vals.length).setNumberFormat('@').setValues([vals]); }
  else d.sh.appendRow(vals);
  var targetRow=row?row._row:d.sh.getLastRow();
  d.sh.getRange(targetRow,d.cols.tab_permissions+1).setNumberFormat('@').setValue(JSON.stringify(sections));
  d.sh.getRange(targetRow,d.cols.future_tabs+1).setValue(yn(future));
  d.sh.getRange(targetRow,d.cols.qa_access+1).setValue(yn(qaAccess));
  requestUsers_=null;
  return {ok:true,changes:{user:userOf_({email:email,role:role,name:keep,status:st,notice:yn(p.n),faq:yn(p.f),sheets:yn(p.s),sheet_ids:ids,requested_at:vals[8],tab_permissions:JSON.stringify(sections),future_tabs:yn(future),qa_access:yn(qaAccess)})}};
}
function deleteUser_(req, me) {
  var email = s_(req.email).trim().toLowerCase();
  if (email === me.email) fail_('self', 'You cannot remove yourself');
  var target=findUser_(email); if(target && target.role==='superadmin' && me.role!=='superadmin') fail_('forbidden','Only Super Admin can remove a Super Admin');
  var d = readTab_(tab_('Users'));
  for (var i = d.rows.length - 1; i >= 0; i--) if (s_(d.rows[i].email).trim().toLowerCase() === email) d.sh.deleteRow(d.rows[i]._row);
  requestUsers_=null;
  return {ok:true,changes:{deletedUser:email}};
}

/* ------------------------------ one-time setup (run from the editor) ------------------------------ */
function ensureTab_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  else { var current=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),headers.length)).getValues()[0];headers.forEach(function(h,i){if(!current[i])sh.getRange(1,i+1).setValue(h);}); }
  return sh;
}
function setup() {
  var ss = ss_();
  var users = ensureTab_(ss, 'Users', ['email', 'role', 'name', 'status', 'notice', 'faq', 'sheets', 'sheet_ids', 'requested_at','Tab Permissions','Future Tabs','QA Access']);
  ensureTab_(ss, 'Reports', ['id', 'notice_id', 'reported_by', 'note', 'date']);
  ensureTab_(ss, 'FAQ Edits', ['faq_id', 'cat', 'q', 'a', 'updated_by', 'updated_at', 'source_revision', 'status']);
  ensureTab_(ss, 'Edit History', ['event_at', 'actor_email', 'actor_name', 'action', 'target_type', 'target_id', 'title', 'details', 'tab']);
  ensureTab_(ss, 'Password Reset Requests', ['email', 'admin_id', 'requested_at', 'status']);
  var tk = ensureTab_(ss, 'Ticker', ['message']);
  var links = ensureTab_(ss, 'Links', ['id', 'category', 'title', 'description', 'url', 'type']);
  var hasAdmin = users.getLastRow() > 1 && readTab_(users).rows.some(function (r) { return s_(r.email).trim().toLowerCase() === FIRST_ADMIN; });
  if (!hasAdmin) users.appendRow([FIRST_ADMIN, 'superadmin', '', 'active', 'yes', 'yes', 'yes', 'all', '', '{}', 'no', 'yes']);
  else { readTab_(users).rows.forEach(function(r){if(s_(r.email).trim().toLowerCase()===String(FIRST_ADMIN||'').trim().toLowerCase()){users.getRange(r._row,2).setValue('superadmin');users.getRange(r._row,users.getLastColumn()).setValue('yes');}}); }
  if (tk.getLastRow() < 2) tk.getRange(2, 1, 2, 1).setValues([['📢 প্রতিদিন কাজ শুরুর আগে নতুন নোটিশ দেখে নিন'], ['🚩 পুরনো বা ভুল নোটিশ দেখলে ফ্ল্যাগ আইকন দিয়ে জানান']]);
  if (links.getLastRow() < 2) {
    var base = ss.getUrl().replace(/\/edit.*$/, '/edit'), gid = function (n) { var s = ss.getSheetByName(n); return s ? base + '#gid=' + s.getSheetId() : base; };
    links.getRange(2, 1, 3, 6).setValues([
      [1, 'IB', 'IB Product Knowledge', 'Questions and answers for IB agents', gid(FAQ_TAB), 'link'],
      [2, 'IB', 'Police Station Finder', 'Search an area to find its hub and police station', '', 'police'],
      [3, 'QA', 'QA Follow-up', 'QA notices and follow-ups', gid('QA Follow-up'), 'link']
    ]);
  }
  Logger.log('Setup done. Admin email: ' + users.getRange(2, 1).getValue());
}

var INITIAL_PASSWORD_ = PropertiesService.getScriptProperties().getProperty('PORTAL_INITIAL_PASSWORD') || '';
function authKey_(email) { return 'password:' + email; }
function digest_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function passwordHash_(password, salt) { var v = salt + ':' + password; for (var i = 0; i < 1000; i++) v = digest_(v); return v; }
function credentials_(email) { var value = PropertiesService.getScriptProperties().getProperty(authKey_(email)); return value ? JSON.parse(value) : {version: 'initial'}; }
function matchesPassword_(email, password) { var c = credentials_(email); return c.hash ? passwordHash_(String(password || ''), c.salt) === c.hash : !!INITIAL_PASSWORD_ && String(password || '') === INITIAL_PASSWORD_; }
function setPassword_(email, password) { var salt = Utilities.getUuid(), version = Utilities.getUuid(); PropertiesService.getScriptProperties().setProperty(authKey_(email), JSON.stringify({salt: salt, hash: passwordHash_(password, salt), version: version})); return version; }
function issueSession_(email) { var token = Utilities.getUuid() + Utilities.getUuid(); CacheService.getScriptCache().put('session:' + digest_(token), JSON.stringify({email: email, version: credentials_(email).version}), 21600); return token; }
function sessionUser_(token) { var raw = CacheService.getScriptCache().get('session:' + digest_(String(token || ''))); if (!raw) fail_('auth', 'Please sign in again'); var s = JSON.parse(raw), user = findUser_(s.email); if (!user || user.status !== 'active' || s.version !== credentials_(s.email).version) fail_('auth', 'Please sign in again'); return user; }
function checkRate_(email) { var c = CacheService.getScriptCache(), key = 'attempt:' + digest_(email), n = Number(c.get(key) || 0); if (n >= 10) fail_('rate', 'Too many attempts. Try again in 15 minutes'); c.put(key, String(n + 1), 900); }
function login_(req) { var email = String(req.email || '').trim().toLowerCase(); if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 254) fail_('credentials', 'Enter a valid email and password'); checkRate_(email); if (!matchesPassword_(email, req.password)) fail_('credentials', 'Incorrect email or password'); var user = findUser_(email); if (!user) { requestAccess_(email); fail_('pending', 'Access requested. Wait for admin approval'); } if (user.status === 'pending') fail_('pending', 'Waiting for approval'); if (user.status !== 'active') fail_('denied', 'Access denied'); CacheService.getScriptCache().remove('attempt:' + digest_(email)); return {user: user, token: issueSession_(email)}; }
function resetRequests_() {
  var sh = ss_().getSheetByName('Password Reset Requests');
  if (!sh || sh.getLastRow() < 2) return [];
  return readTab_(sh).rows.filter(function(r){return s_(r.status).toLowerCase() !== 'resolved';}).map(function(r){return {email:s_(r.email).trim().toLowerCase(),adminId:s_(r.admin_id).trim(),requestedAt:s_(r.requested_at)};}).filter(function(r){return r.email;}).reverse();
}
function forgotPassword_(req) {
  var email=String(req.email||'').trim().toLowerCase(),adminId=String(req.adminId||'').trim();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)||email.length>254)fail_('bad','Enter a valid email');
  if(!adminId||adminId.length>100)fail_('bad','Enter your Admin ID');
  var sh=ensureTab_(ss_(),'Password Reset Requests',['email','admin_id','requested_at','status']);
  var existing=readTab_(sh).rows.some(function(r){
    return s_(r.email).trim().toLowerCase()===email&&s_(r.status).trim().toLowerCase()!=='resolved';
  });
  if(!existing)sh.appendRow([email,adminId,now_(),'Pending']);
  SpreadsheetApp.flush();
  return {ok:true};
}
function dismissResetRequest_(req,user) {
  var email=String(req.email||'').trim().toLowerCase(),sh=ss_().getSheetByName('Password Reset Requests');
  if(sh){var d=readTab_(sh);for(var i=d.rows.length-1;i>=0;i--)if(s_(d.rows[i].email).trim().toLowerCase()===email&&s_(d.rows[i].status).toLowerCase()!=='resolved')sh.getRange(d.rows[i]._row,d.cols.status+1).setValue('Resolved');}
  return mutationPatch_(user,'resetRequests');
}
function changePassword_(req, user) { checkRate_(user.email); if (!matchesPassword_(user.email, req.currentPassword)) fail_('credentials', 'Current password is incorrect'); var password = String(req.newPassword || ''); if (password.length < 8 || password.length > 128) fail_('bad', 'Use 8 to 128 characters'); setPassword_(user.email, password); PropertiesService.getScriptProperties().deleteProperty('reset:' + user.email); CacheService.getScriptCache().remove('attempt:' + digest_(user.email)); return {ok: true, token: issueSession_(user.email)}; }
function resetPassword_(req, user) {
  var email=String(req.email||'').trim().toLowerCase();
  if(!findUser_(email))fail_('bad','User not found');
  if(!INITIAL_PASSWORD_)fail_('server','The admin must configure the initial password.');
  setPassword_(email,INITIAL_PASSWORD_);
  PropertiesService.getScriptProperties().deleteProperty('reset:'+email);
  CacheService.getScriptCache().remove('attempt:'+digest_(email));
  var sh=ss_().getSheetByName('Password Reset Requests');
  if(sh){
    var d=readTab_(sh);
    if(d.cols.status!==undefined){
      for(var i=d.rows.length-1;i>=0;i--){
        if(s_(d.rows[i].email).trim().toLowerCase()===email)
          sh.getRange(d.rows[i]._row,d.cols.status+1).setValue('Resolved');
      }
    }
  }
  SpreadsheetApp.flush();
  return mutationPatch_(user,'resetRequests');
}

function removeSession_(token) { var key = 'session:' + digest_(String(token || '')); PropertiesService.getScriptProperties().deleteProperty(key); CacheService.getScriptCache().remove(key); }
function issueSession_(email) { var token = Utilities.getUuid() + Utilities.getUuid(), props = PropertiesService.getScriptProperties(), now = Date.now(); var cleanupCache=CacheService.getScriptCache(); if(!cleanupCache.get('session-cleanup-hour')){ cleanupCache.put('session-cleanup-hour','1',3600); var all=props.getProperties(); Object.keys(all).forEach(function(key){if(key.indexOf('session:')===0){try{if(JSON.parse(all[key]).expires<now)props.deleteProperty(key);}catch(e){props.deleteProperty(key);}}}); } props.setProperty('session:' + digest_(token), JSON.stringify({email:email,version:credentials_(email).version,expires:now+7*86400000})); return token; }
function sessionUser_(token) { var key = 'session:' + digest_(String(token || '')), props = PropertiesService.getScriptProperties(); var raw = props.getProperty(key) || CacheService.getScriptCache().get(key); if (!raw) fail_('auth','Please sign in again'); var session=JSON.parse(raw),user=findUser_(session.email),now=Date.now(); if (!user || user.status !== 'active' || session.version !== credentials_(session.email).version || (session.expires && session.expires < now)) { removeSession_(token); fail_('auth','Please sign in again'); } if (!session.expires || session.expires-now < 6*86400000) { session.expires=now+7*86400000;props.setProperty(key,JSON.stringify(session)); } return user; }
function saveNotice_(req, user) {
  var creating = !(Number(req.id) > 0);
  var target = NOTICE_TABS.filter(function (x) { return x.group === req.src; })[0];
  var nt = creating ? target : NOTICE_TABS.filter(function (x) { return x.tab === req.tab; })[0];
  if (!nt || !target) fail_('bad', 'Unknown notice group');
  if (creating) nt = target;
  var title = s_(req.title).trim(), body = s_(req.body).trim(), category = s_(req.cat).trim();
  var topics=parseNoticeTopics_(req.topics);
  if(Array.isArray(req.topics)&&req.topics.length>10)fail_('bad','A notice can contain up to 10 additional topics');
  if(topics.some(function(t){return !t.title||t.title.length>200||t.body.length>5000;})||JSON.stringify(topics).length>45000)fail_('bad','Each topic needs a title (up to 200 characters) and a body of up to 5000 characters');
  if (!title || !category || title.length > 1000 || body.length > 40000 || category.length > 150) fail_('bad', 'Invalid notice content');
  var validDate = function (v) {
    if (!v) return true;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) return false;
    var d = new Date(v + 'T00:00:00Z');
    return !isNaN(d) && Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd') === v;
  };
  var date = s_(req.date), expires = s_(req.expires);
  if (!validDate(date) || !validDate(expires)) fail_('bad', 'Invalid date');
  var src = tab_(nt.tab), data = readTab_(src), id = creating ? Date.now() : Number(req.id), hit = null, seen = {};
  if (data.cols.notice_id === undefined) {
    data.cols.notice_id = src.getLastColumn();
    src.getRange(1, data.cols.notice_id + 1).setValue('Notice ID');
    data = readTab_(src);
  }
  if (!creating) {
    data.rows.forEach(function (r) {
      if (!s_(r.notice).trim()) return;
      r.date_key = parseDate_(r.date, r.year, r.month);
      if (noticeId_(nt.tab, r, seen) === id) hit = r;
    });
    if (!hit) {
      // Recover the edited row using the original snapshot when its legacy/generated ID changed.
      if (s_(req.revision).trim()) {
        for (var ri = 0; ri < data.rows.length; ri++) {
          var rr = data.rows[ri];
          if (!s_(rr.notice).trim()) continue;
          rr.date_key = parseDate_(rr.date, rr.year, rr.month);
          if (digest_(JSON.stringify(rr)) === s_(req.revision).trim()) { hit = rr; break; }
        }
      }
      if (!hit && s_(req.originalTitle).trim()) {
        var originalTitle = s_(req.originalTitle).trim(), originalBody = s_(req.originalBody).trim(), originalDate = s_(req.originalDate).trim();
        var candidates = data.rows.filter(function (rr) {
          if (!s_(rr.notice).trim()) return false;
          var rd = parseDate_(rr.date, rr.year, rr.month);
          var parts = splitNotice_(rr.notice);
          var rt = s_(rr.title).trim() || parts.title;
          var rb = (data.cols.body !== undefined && s_(rr.body)) ? s_(rr.body) : parts.body;
          return rt === originalTitle && (!originalDate || rd === originalDate) && (!originalBody || s_(rb).trim() === originalBody);
        });
        if (candidates.length === 1) hit = candidates[0];
      }
      if (!hit) fail_('notfound', 'The notice could not be located. Refresh the page and reopen it.');
    }
    // Persist the selected notice's stable ID only. Do not rewrite IDs across the entire sheet.
    // Bulk ID rewrites can cause stale-ID conflicts when legacy rows have generated IDs.
    if (data.cols.notice_id !== undefined && !(Number(hit.notice_id) > 0)) {
      src.getRange(hit._row, data.cols.notice_id + 1).setValue(id);
      hit.notice_id = id;
    }
  }
  if(!creating&&!Object.prototype.hasOwnProperty.call(req,'topics'))topics=parseNoticeTopics_(hit.topics);
  var dest = tab_(target.tab), destData = target.tab === nt.tab ? data : readTab_(dest);
  var fields = {
    notice_id: id, title: title, body: body, topics: JSON.stringify(topics), notice: title + (body ? '\n\n' + body : ''),
    type: category, urgent: req.urgent ? 'Yes' : 'No', expired: req.expired ? 'Yes' : '',
    status: req.expired ? 'Expired' : 'Active', date: date, year: date ? date.slice(0, 4) : '',
    month: date ? MONTHS_[Number(date.slice(5, 7)) - 1] : '', expires: expires,
    announced_by: s_(req.ann).trim(), approved_by: s_(req.appr).trim(), sheet_update_by: user.name || user.email
  };
  var headerNames = {topics:'Topics',notice_id:'Notice ID', title:'Title', body:'Body', notice:'Notice', type:'Type', urgent:'Urgent', expired:'Expired', status:'Status', date:'Date', year:'Year', month:'Month', expires:'Expires', announced_by:'Announced By', approved_by:'Approved By', sheet_update_by:'Sheet Update By'};
  Object.keys(fields).forEach(function (key) {
    if (destData.cols[key] === undefined) {
      var col = dest.getLastColumn();
      dest.getRange(1, col + 1).setValue(headerNames[key]);
      destData.cols[key] = col;
    }
  });
  if (creating) {
    var values = new Array(dest.getLastColumn()).fill('');
    Object.keys(fields).forEach(function (key) { values[destData.cols[key]] = fields[key]; });
    allowPortalRow_(dest,dest.getLastRow()+1,values.length);
    dest.appendRow(values.map(function (v) { return typeof v === 'string' && v.charAt(0) === '=' ? "'" + v : v; }));
    audit_(user, 'CREATE_NOTICE', 'notice', id, title, 'Notice created', target.tab);
  } else if (target.tab === nt.tab) {
    Object.keys(fields).forEach(function (key) {
      var value = fields[key];
      var cell = dest.getRange(hit._row, destData.cols[key] + 1);
      var rule = cell.getDataValidation(); if (rule) cell.setDataValidation(rule.copy().setAllowInvalid(true).build());
      cell.setValue(typeof value === 'string' && value.charAt(0) === '=' ? "'" + value : value);
    });
    audit_(user, 'EDIT_NOTICE', 'notice', id, title, 'Notice details updated', target.tab);
  } else {
    var values = new Array(dest.getLastColumn()).fill('');
    Object.keys(destData.cols).forEach(function (key) { if (hit[key] !== undefined) values[destData.cols[key]] = hit[key]; });
    Object.keys(fields).forEach(function (key) { values[destData.cols[key]] = fields[key]; });
    allowPortalRow_(dest,dest.getLastRow()+1,values.length);
    dest.appendRow(values.map(function (v) { return typeof v === 'string' && v.charAt(0) === '=' ? "'" + v : v; }));
    src.deleteRow(hit._row);
    audit_(user, 'EDIT_NOTICE', 'notice', id, title, 'Notice updated and moved to ' + target.tab, target.tab);
  }
  if (req.expired) delReports_(id);
  return mutationPatch_(user,'notices,reports');
}
function deleteNotice_(req, user) {
  var nt = NOTICE_TABS.filter(function (x) { return x.tab === req.tab; })[0];
  if (!nt) fail_('bad', 'Unknown notice group');
  var sh = tab_(nt.tab), d = readTab_(sh), seen = {}, hit = null, id = Number(req.id);
  d.rows.forEach(function (r) {
    if (!s_(r.notice).trim()) return;
    r.date_key = parseDate_(r.date, r.year, r.month);
    if (noticeId_(nt.tab, r, seen) === id) hit = r;
  });
  if (!hit) fail_('bad', 'Notice not found');
  var title = s_(hit.title) || splitNotice_(hit.notice).title || 'Notice';
  sh.deleteRow(hit._row);
  delReports_(id);
  audit_(user, 'DELETE_NOTICE', 'notice', id, title, 'Notice permanently deleted', nt.tab);
  return mutationPatch_(user,'notices,reports');
}


/* Police lookup freshness: actual edits plus a scheduled 12-hour refresh. */
function policeMeta_(rows, forceRefresh) {
  var props = PropertiesService.getScriptProperties(), key = 'policeLookupMeta';
  var meta = JSON.parse(props.getProperty(key) || '{}'), now = Date.now();
  var fingerprint = digest_(JSON.stringify(rows));
  if (meta.fingerprint !== fingerprint) { meta.changedAt = now; meta.refreshedAt = now; }
  if (forceRefresh || !meta.refreshedAt || now - meta.refreshedAt >= 12 * 3600000) meta.refreshedAt = now;
  meta.fingerprint = fingerprint;
  props.setProperty(key, JSON.stringify(meta));
  return {changedAt: meta.changedAt, refreshedAt: meta.refreshedAt};
}
function refreshPoliceLookup() {
  return lock_(function () { return policeMeta_(police_(), true); });
}
function policeLookupEdited(e) {
  if (!e || !e.range) return;
  invalidatePortalCache_();
  if(e.range.getSheet().getName()===POLICE_TAB)refreshPoliceLookup();
}
function setupPoliceLookupRefresh() {
  var triggers = ScriptApp.getProjectTriggers();
  var has = function (name) { return triggers.some(function (t) { return t.getHandlerFunction() === name; }); };
  if (!has('refreshPoliceLookup')) ScriptApp.newTrigger('refreshPoliceLookup').timeBased().everyHours(12).create();
  if (!has('policeLookupEdited')) ScriptApp.newTrigger('policeLookupEdited').forSpreadsheet(SHEET_ID).onEdit().create();
  var meta = refreshPoliceLookup();
  Logger.log('Police lookup refresh installed: ' + JSON.stringify(meta));
}

/* SOP rows are published from the SOP worksheet; no invented service guidance. */
function sopData_() {
  var sh = ss_().getSheetByName('SOP'), categories = [], entries = [];
  if (!sh) return {categories: categories, entries: entries};
  readTab_(sh).rows.forEach(function (r) {
    var category = s_(r.category).trim(), scenario = s_(r.scenario).trim(), body = s_(r.sop).trim();
    if (!category) return;
    if (categories.indexOf(category) < 0) categories.push(category);
    var status = s_(r.status).trim().toLowerCase();
    if (!scenario || !body || (status && status !== 'active' && status !== 'published')) return;
    var at = r.updated_at instanceof Date ? Utilities.formatDate(r.updated_at, TZ, "yyyy-MM-dd'T'HH:mm") : s_(r.updated_at);
    entries.push({id: r._row, cat: category, scenario: scenario, body: body, upd: {by: s_(r.updated_by), at: at}});
  });
  return {categories: categories, entries: entries};
}

/* One row per agent, department and year. Blank months are excluded; zero counts. */
function ranking_(){
  var sh=ss_().getSheetByName('Ranking'), result={years:[],entries:[],issues:[]};if(!sh)return result;
  var months=['january','february','march','april','may','june','july','august','september','october','november','december'],seen={};
  readTab_(sh).rows.forEach(function(r){
    var name=s_(r.agent_name).trim(),dept=s_(r.department).trim().toUpperCase(),year=Number(r.year),id=s_(r.agent_id).trim();
    if(!name)return;
    if(['IB','IR'].indexOf(dept)<0||!Number.isInteger(year)||year<2000||year>2100){result.issues.push({row:r._row,year:year||null,department:dept,reason:'Check year and department'});return;}
    if(result.years.indexOf(year)<0)result.years.push(year);
    var values=[],total=0,count=0,invalid=false;
    months.forEach(function(m){var v=r[m];if(v===null||v===undefined||s_(v).trim()===''){values.push(null);return;}
      var text=s_(v).trim(),number=typeof v==='number'?v:(/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(text)?Number(text):NaN);
      if(typeof v==='boolean'||!isFinite(number)||number<0){values.push(null);invalid=true;return;}values.push(number);total+=number;count++;
    });
    if(!isFinite(total))invalid=true;
    var key=year+'|'+dept+'|'+(id||name).toLowerCase();seen[key]=(seen[key]||0)+1;
    result.entries.push({key:key,year:year,department:dept,id:id,name:name,months:values,total:total,count:count,average:count&&!invalid?total/count:null,invalid:invalid,row:r._row});
  });
  result.entries.forEach(function(e){if(seen[e.key]>1){e.invalid=true;e.average=null;result.issues.push({row:e.row,year:e.year,department:e.department,reason:'Duplicate agent row'});}else if(e.invalid)result.issues.push({row:e.row,year:e.year,department:e.department,reason:'Enter non-negative numeric marks'});});
  result.years.sort(function(a,b){return b-a;});
  result.entries.sort(function(a,b){return b.year-a.year||a.department.localeCompare(b.department)||(a.average===null&&b.average===null?0:a.average===null?1:b.average===null?-1:b.average-a.average)||a.name.localeCompare(b.name)||a.id.localeCompare(b.id);});
  return result;
}

function deleteFaq_(req,user){
  var f=faqs_().filter(function(x){return String(x.id)===String(req.id);})[0]; if(!f) fail_('notfound','FAQ not found');
  var sh=ensureTab_(ss_(),'FAQ Edits',['faq_id','cat','q','a','updated_by','updated_at','source_revision','status']), d=readTab_(sh),hit=null;
  d.rows.forEach(function(r){if(String(r.faq_id)===String(f.id))hit=r;});
  var values=[f.id,f.cat,f.q,f.a,user.name||user.email,now_(),f.sourceRevision||'','Deleted'];
  if(hit)sh.getRange(hit._row,1,1,values.length).setValues([values]);else sh.appendRow(values);
  return mutationPatch_(user,'faqs');
}
function saveLink_(req,user){
  var f=req.link||{},id=Number(f.id)||Date.now(), title=s_(f.title).trim(), url=s_(f.url).trim();
  if(!title || !/^https?:\/\//i.test(url))fail_('bad','Enter a title and valid web URL');
  var sh=tab_('Links'),d=readTab_(sh),hit=null;
  d.rows.forEach(function(r){if(Number(r.id)===id)hit=r;});
  var fields={id:id,category:s_(f.cat)||'IB',title:title,description:s_(f.desc),url:url,type:f.type==='police'?'police':'link'};
  var row=hit?hit._row:sh.getLastRow()+1;
  Object.keys(fields).forEach(function(k){if(d.cols[k]!==undefined)sh.getRange(row,d.cols[k]+1).setValue(s_(fields[k]).charAt(0)==='=' ? "'"+fields[k] : fields[k]);});
  return mutationPatch_(user,'sheets');
}
function deleteLink_(req,user){
  var d=readTab_(tab_('Links')),hit=d.rows.filter(function(r){return Number(r.id)===Number(req.id);})[0];
  if(!hit)fail_('notfound','Link not found');d.sh.deleteRow(hit._row);return mutationPatch_(user,'sheets');
}

function allowPortalRow_(sh,row,width){if(row>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),1);var range=sh.getRange(row,1,1,width),rules=range.getDataValidations();rules[0]=rules[0].map(function(rule){return rule?rule.copy().setAllowInvalid(true).build():null;});range.setDataValidations(rules);}

// Mutations return only affected collections; never rebuild the whole portal.
function mutationPatch_(user,scopes){
  var patch={};scopes.split(',').forEach(function(scope){
    if(scope==='notices')patch.notices=notices_();
    if(scope==='reports')patch.reports=reports_(user);
    if(scope==='faqs')patch.faqs=faqs_();
    if(scope==='sheets')patch.sheets=links_().filter(function(l){return user.role!=='viewer'||user.perms.ids==='all'||user.perms.ids.indexOf(l.id)>-1;});
    if(scope==='resetRequests'&&user.role==='admin')patch.resetRequests=resetRequests_();
  });return {ok:true,patch:patch,savedAt:now_()};
}

// Background freshness reads only the section currently visible to this user.
function sectionData_(req,user){
  var section=s_(req.section),patch={},can=function(k){return canTab_(user,{n:'notice',f:'faq',s:'sheets'}[k]||k);};
  if(section==='notice'&&can('n')){patch.notices=notices_();patch.reports=reports_(user);}
  else if(section==='faq'&&can('f'))patch.faqs=faqs_();
  else if(section==='sop'&&can('sop')){var sop=sopData_();patch.sops=sop.entries;patch.sopCategories=sop.categories;}
  else if(section==='ranking'&&can('ranking'))patch.ranking=ranking_();
  else if(section==='sheets'&&can('s')){
    patch.sheets=links_().filter(function(l){return user.role!=='viewer'||user.perms.ids==='all'||user.perms.ids.indexOf(l.id)>-1;});
    if(req.policeOpen&&patch.sheets.some(function(l){return l.type==='police';})){patch.police=police_();patch.policeMeta=policeMeta_(patch.police);}
  }else if(section==='admin'&&user.role==='admin'){
    if(req.adminView==='notices')patch.notices=notices_();
    else if(req.adminView==='history')patch.history=history_();
    else {patch.users=users_();patch.resetRequests=resetRequests_();}
  }
  return {ok:true,patch:patch};
}

/* Announcement selection and schedules are private deployment settings. */
function announcementConfig_(){
  try{var v=JSON.parse(PropertiesService.getScriptProperties().getProperty('PORTAL_ANNOUNCEMENT')||'null');if(v&&['latest','manual','off'].indexOf(v.mode)>=0)return v;}catch(e){}
  return {mode:'latest',noticeId:'',startsAt:'',endsAt:''};
}
function saveAnnouncement_(req,user){
  if(user.role!=='admin')fail_('forbidden','Admins only');
  var c=req.config||{},mode=String(c.mode||''),ids=(Array.isArray(c.noticeIds)?c.noticeIds:[c.noticeId]).filter(Boolean).map(String);
  if(ids.length>2)fail_('bad','Choose up to two notices');
  if(ids.length!==ids.filter(function(id,i){return ids.indexOf(id)===i;}).length)fail_('bad','Choose two different notices');
  if(['latest','manual','off'].indexOf(mode)<0)fail_('bad','Invalid announcement mode');
  if(mode==='manual'){var active=notices_().filter(function(n){return !n.expired;}).map(function(n){return String(n.id);});if(!ids.length||ids.some(function(id){return active.indexOf(id)<0;}))fail_('bad','Choose active notices');}
  function time(v){if(!v)return '';var d=new Date(String(v));if(isNaN(d.getTime()))fail_('bad','Invalid display time');return d.toISOString();}
  var start=time(c.startsAt),end=time(c.endsAt);
  if(end&&new Date(end).getTime()<=(start?new Date(start).getTime():Date.now()))fail_('bad','End time must be after the start time');
  var out={mode:mode,noticeId:mode==='manual'?ids[0]:'',noticeIds:mode==='manual'?ids:[],startsAt:start,endsAt:end};
  PropertiesService.getScriptProperties().setProperty('PORTAL_ANNOUNCEMENT',JSON.stringify(out));
  return {ok:true,patch:{announcementConfig:out}};
}
function stampNotices_(rows){
  var props=PropertiesService.getScriptProperties(),all=props.getProperties(),ready=!!all.PORTAL_NOTICE_TRACKING_READY,changes={},now=new Date().toISOString();
  rows.forEach(function(n){
    var key='notice-stamp:'+digest_(String(n.tab)+'|'+n.id),old;
    try{old=JSON.parse(all[key]||'null');}catch(e){}
    var revisionFields=[n.date,n.title,n.body,n.cat,n.urgent,n.expired];if(n.topics&&n.topics.length)revisionFields.push(n.topics);
    var revision=digest_(JSON.stringify(revisionFields));
    var at=old&&old.revision===revision?old.at:old||ready?now:(n.date?n.date+'T00:00:00Z':now);
    n.updatedAt=at;
    if(!old||old.revision!==revision)changes[key]=JSON.stringify({revision:revision,at:at});
  });
  if(!ready)changes.PORTAL_NOTICE_TRACKING_READY='1';
  if(Object.keys(changes).length)props.setProperties(changes,false);
  return rows;
}
function translateNoticeText_(text){
  text=String(text||'');if(!text.trim())return text;
  var latin=(text.match(/[A-Za-z]/g)||[]).length,bangla=(text.match(/[\u0980-\u09ff]/g)||[]).length;
  if(!latin||bangla>latin)return text;
  var pieces=[],rest=text;
  while(rest.length){var end=Math.min(3000,rest.length);if(end<rest.length){var space=rest.lastIndexOf(' ',end);if(space>1500)end=space;}pieces.push(LanguageApp.translate(rest.slice(0,end),'','bn',{contentType:'text'}));rest=rest.slice(end);}
  return pieces.join('\n');
}
function translateNotices_(req,user){
  if(user.role==='viewer'&&!user.perms.n)fail_('forbidden','Notice access required');
  var ids=Array.isArray(req.ids)?req.ids.slice(0,3).map(String):[],rows=sharedPortalData_().notices,out=[],failed=[];
  rows.filter(function(n){return ids.indexOf(String(n.id))>=0;}).forEach(function(n){
    try{
      var title=typeof n.title==='string'?n.title:String(n.title.en||''),body=typeof n.body==='string'?n.body:String(n.body.en||'');
      var topics=n.topics||[],key='bn:'+digest_(title+'\n'+body+'\n'+JSON.stringify(topics));
      var translated=portalCached_(key,function(){return {titleBn:translateNoticeText_(title),bodyBn:translateNoticeText_(body),topics:topics.map(function(t){return {sourceTitle:t.title,sourceBody:t.body,titleBn:translateNoticeText_(t.title),bodyBn:translateNoticeText_(t.body)};})};},21600000);
      out.push({id:n.id,sourceTitle:title,sourceBody:body,titleBn:translated.titleBn,bodyBn:translated.bodyBn,topics:translated.topics||[]});
    }catch(e){failed.push(n.id);}
  });
  return {ok:true,translations:out,failed:failed};
}

function parseNoticeTopics_(value){
  var rows=value;if(typeof value==='string'){try{rows=JSON.parse(value||'[]');}catch(e){return [];}}
  if(!Array.isArray(rows))return [];
  return rows.map(function(t){return {title:s_(t&&t.title).trim(),body:s_(t&&t.body).trim()};}).filter(function(t){return t.title||t.body;});
}
