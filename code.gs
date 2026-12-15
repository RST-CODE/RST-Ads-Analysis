/****************************************************************************************
 * RST Ads Dashboard — เว็บแอปสรุปประสิทธิภาพแอดระดับ Ad ID + ผลจาก CRM
 *
 * อ่านข้อมูลสดจาก 3 ไฟล์ (ไม่เขียนอะไรกลับ):
 *   1) RST Ads Data      : Ads_Meta (การตั้งค่า/สถานะแอด), Change_Log, Sync_Log
 *   2) RST Ads Tracker   : Ads_Daily (ค่าแอด/แชทรายวันจาก Meta), Leads (เบอร์), Ad_Referrals (คนทักแชทจากแอด)
 *   3) CRM_Master_Database : customers (สถานะ + follow_up_log ของเซลล์)
 *
 * ติดตั้ง: วางไฟล์นี้เป็น Code.gs และ Index.html ในโปรเจกต์ Apps Script ใหม่ → Deploy → Web app
 * เว็บไซต์ (เช่น GitHub Pages) ใช้ไฟล์ index.html ฉบับเว็บไซต์ ซึ่งดึงข้อมูลผ่าน …/exec?api=1&key=รหัส
 * ผลลัพธ์ถูกเก็บแคช 40 นาที ปุ่ม "รีเฟรช" ในหน้าเว็บจะดึงใหม่ทันที
 ****************************************************************************************/

var CFG = {
  ADS_DATA_ID: '1i3rThRZVidMQiPPMenK2vxz9MtfTgu7ABA2klQTwPqU',
  TRACKER_ID: '1D2A9eTmgkl7Ovzz3q7jULZsjIOmI2uIuoocC1Gklwnk',
  CRM_ID: '1qsuBtj-7j3p4-jwgeU-rDpjbJ1gPVXM45EtK-ywLk9U',
  DAYS_BACK: 45,            // ดึงข้อมูลย้อนหลังกี่วัน
  CHANGE_DAYS: 14,          // log การแก้แอดย้อนหลังกี่วัน
  CACHE_SEC: 2400,          // แคชผลลัพธ์ 40 นาที (ปุ่มรีเฟรชในหน้าเว็บดึงใหม่ได้ทันที)
  ACCT_TZ: 'America/Los_Angeles', // เวลาของบัญชีโฆษณา (วันของ Meta)
  TH_TZ: 'Asia/Bangkok',
  CACHE_KEY: 'rst_dash_v1',
  NOW_OVERRIDE: null        // ใช้ทดสอบเท่านั้น
};

/* ============================== Web app ============================== */

// รหัสสำหรับให้เว็บไซต์ดึงข้อมูล — เปลี่ยนเป็นรหัสยาวๆ ของคุณเอง (ห้ามใส่รหัสนี้ไว้ในไฟล์บนเว็บ)
var API_KEY = 'เปลี่ยนเป็นรหัสยาวๆ-ที่ตั้งเอง-2026';

function doGet(e) {
  var p = (e && e.parameter) || {};
  // โหมด API: เว็บไซต์เรียก …/exec?api=1&key=รหัส  → ได้ข้อมูลเป็น JSON
  if (p.api === '1') {
    var out = (API_KEY && p.key === API_KEY) ? getDashboard(p.force === '1') : JSON.stringify({ error: 'bad key' });
    return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
  }
  // เปิด …/exec ตรงๆ → ได้หน้า Dashboard จาก Apps Script
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('RST Ads Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** เรียกจากหน้าเว็บ: คืนค่าเป็น JSON string */
function getDashboard(force) {
  var cache = CacheService.getScriptCache();
  var hit;
  if (!force) { hit = cacheGet_(cache, CFG.CACHE_KEY); if (hit) return hit; }
  var lock = LockService.getScriptLock();
  lock.waitLock(90000);
  try {
    if (!force) { hit = cacheGet_(cache, CFG.CACHE_KEY); if (hit) return hit; }
    var t0 = Date.now();
    var out = buildDashboard_(readSources_());
    out.buildMs = Date.now() - t0;
    var json = JSON.stringify(out);
    try { cachePut_(cache, CFG.CACHE_KEY, json, CFG.CACHE_SEC); } catch (e) { /* แคชเต็ม ไม่เป็นไร */ }
    return json;
  } finally {
    lock.releaseLock();
  }
}

/** (ไม่บังคับ) อุ่นแคชไว้ล่วงหน้าทุก 30 นาที หน้าเว็บจะเปิดได้ทันที — รัน setupWarmTrigger() ครั้งเดียว */
function warmCache() { getDashboard(true); }
function setupWarmTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'warmCache') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('warmCache').timeBased().everyMinutes(30).create();
}

/** รันเองใน editor เพื่อทดสอบ/อนุญาตสิทธิ์ครั้งแรก */
function testBuild() {
  var s = getDashboard(true);
  var o = JSON.parse(s);
  Logger.log('ok: ads=%s leads=%s followups=%s size=%sKB time=%sms',
    Object.keys(o.ads).length, o.leads.length, o.followups.length, Math.round(s.length / 1024), o.buildMs);
}

/* ============================== อ่านข้อมูล (เฉพาะ Apps Script) ============================== */

function readSources_() {
  var now = CFG.NOW_OVERRIDE ? new Date(CFG.NOW_OVERRIDE) : new Date();
  var ads = SpreadsheetApp.openById(CFG.ADS_DATA_ID);
  var trk = SpreadsheetApp.openById(CFG.TRACKER_ID);
  var crm = SpreadsheetApp.openById(CFG.CRM_ID);

  var raw = {
    now: now,
    adsMeta: readTable_(ads, 'Ads_Meta'),
    changeLog: readTable_(ads, 'Change_Log'),
    syncLog: readTable_(ads, 'Sync_Log', 30),
    adsDaily: readTable_(trk, 'Ads_Daily'),
    leads: readTable_(trk, 'Leads', 0, ['raw']),
    referrals: readTable_(trk, 'Ad_Referrals'),
    webhookLast: lastCell_(trk, 'Webhook_Log', 'time'),
    trackerTz: trk.getSpreadsheetTimeZone()
  };

  // ---- CRM: อ่านเฉพาะคอลัมน์ที่ใช้ แล้วเก็บเฉพาะลูกค้าล่าสุด + ลูกค้าที่เบอร์ตรงกับเบอร์จากแอด + มีการติดตามช่วงนี้ ----
  var sh = crm.getSheetByName('customers');
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  var header = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  var want = ['created_by', 'created_date', 'first_name', 'last_name', 'type', 'product', 'district', 'province', 'phone',
    'follow_up_log', 'last_followup_date', 'created_at_ts', 'lead_source', 'lead_source_detail'];
  var idx = want.map(function (w) { return header.indexOf(w); }).filter(function (i) { return i >= 0; }).sort(function (x, y) { return x - y; });
  // รวมคอลัมน์ที่อยู่ติดกันเป็นช่วงเดียว เพื่ออ่านครั้งเดียว
  var spans = [];
  idx.forEach(function (i) { var sp = spans[spans.length - 1]; if (sp && i - sp[1] <= 2) sp[1] = i; else spans.push([i, i]); });
  var n = lastRow - 1, cols = {};
  spans.forEach(function (sp) {
    var vals = sh.getRange(2, sp[0] + 1, n, sp[1] - sp[0] + 1).getValues();
    for (var c = sp[0]; c <= sp[1]; c++) cols[header[c]] = vals.map(function (r) { return r[c - sp[0]]; });
  });
  var cutoff = new Date(now.getTime() - (CFG.DAYS_BACK + 30) * 864e5);
  var need = {};
  var lp = raw.leads.header.indexOf('phone');
  raw.leads.rows.forEach(function (r) { var k = p9_(r[lp]); if (k) need[k] = 1; });
  var hdr = Object.keys(cols), rows = [];
  for (var i = 0; i < n; i++) {
    var cd = cols.created_date ? cols.created_date[i] : null, lf = cols.last_followup_date ? cols.last_followup_date[i] : null;
    var keep = (cd instanceof Date && cd >= cutoff) || (lf instanceof Date && lf >= cutoff) || need[p9_(cols.phone[i])];
    if (!keep) continue;
    rows.push(hdr.map(function (h) { return cols[h][i]; }));
  }
  raw.crm = { header: hdr, rows: rows };

  var intake = crm.getSheetByName('lead_intake_log');
  raw.crmIntakeLast = intake ? lastCell_(crm, 'lead_intake_log', 'received_at') : null;
  return raw;
}

function readTable_(ss, name, limitRows, dropCols) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return { header: [], rows: [] };
  var lr = sh.getLastRow(), lc = sh.getLastColumn();
  var header = sh.getRange(1, 1, 1, lc).getValues()[0].map(String);
  if (lr < 2) return { header: header, rows: [] };
  var first = 2, count = lr - 1;
  if (limitRows && count > limitRows) count = limitRows; // ใช้กับชีตที่ล่าสุดอยู่บนสุด (Sync_Log)
  var rows = sh.getRange(first, 1, count, lc).getValues();
  if (dropCols && dropCols.length) {
    var keep = header.map(function (h, i) { return dropCols.indexOf(h) < 0 ? i : -1; }).filter(function (i) { return i >= 0; });
    header = keep.map(function (i) { return header[i]; });
    rows = rows.map(function (r) { return keep.map(function (i) { return r[i]; }); });
  }
  return { header: header, rows: rows };
}

function lastCell_(ss, name, col) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return null;
  var header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var c = header.indexOf(col);
  if (c < 0) return null;
  var lr = sh.getLastRow();
  var top = sh.getRange(2, c + 1, 1, 1).getValues()[0][0];
  var bot = sh.getRange(lr, c + 1, 1, 1).getValues()[0][0];
  var a = toDate_(top, 7), b = toDate_(bot, 7);
  if (a && b) return a > b ? a : b;
  return a || b;
}

function cacheGet_(cache, key) {
  var meta = cache.get(key + '_n');
  if (!meta) return null;
  var n = +meta, keys = [];
  for (var i = 0; i < n; i++) keys.push(key + '_' + i);
  var got = cache.getAll(keys), parts = [];
  for (i = 0; i < n; i++) { if (got[keys[i]] == null) return null; parts.push(got[keys[i]]); }
  return parts.join('');
}

function cachePut_(cache, key, str, sec) {
  var size = 90000, obj = {}, n = Math.ceil(str.length / size);
  if (n > 90) return;
  for (var i = 0; i < n; i++) obj[key + '_' + i] = str.substr(i * size, size);
  obj[key + '_n'] = String(n);
  cache.putAll(obj, sec);
}

/* ============================== คำนวณ (ใช้ได้ทั้ง Apps Script และทดสอบนอกระบบ) ============================== */

function buildDashboard_(raw) {
  var now = raw.now instanceof Date ? raw.now : new Date(raw.now);
  var cutoff = new Date(now.getTime() - CFG.DAYS_BACK * 864e5);
  var cutoffDay = fmtDay_(cutoff, CFG.ACCT_TZ);

  /* ---------- 1) Ads_Meta ---------- */
  var ads = {};
  eachRow_(raw.adsMeta, function (r) {
    var id = str_(r.ad_id); if (!id) return;
    ads[id] = {
      name: str_(r.ad_name), st: str_(r.ad_status), eff: str_(r.ad_effective_status),
      post: str_(r.post_id), created: ms_(r['ad_created (ไทย)'], 7), updated: ms_(r['ad_updated (ไทย)'], 7),
      as: str_(r.adset_id), asName: str_(r.adset_name), asSt: str_(r.adset_status), asEff: str_(r.adset_effective_status),
      budget: num_(r.daily_budget), opt: str_(r.optimization_goal), bid: str_(r.bid_strategy),
      geo: str_(r.geo), age: str_(r.age), interests: str_(r.interests), adv: str_(r.advantage_audience),
      cp: str_(r.campaign_id), cpName: str_(r.campaign_name), cpSt: str_(r.campaign_status),
      obj: str_(r.campaign_objective), cpBudget: num_(r.campaign_daily_budget), meta: true
    };
  });
  var metaSynced = null;
  eachRow_(raw.adsMeta, function (r) { var t = ms_(r['synced_at (ไทย)'], 7); if (t && (!metaSynced || t > metaSynced)) metaSynced = t; });

  /* ---------- 2) ค่าแอดรายวัน (วันตามเวลาบัญชี) ---------- */
  var dmap = {}, dailyUpdated = null;
  eachRow_(raw.adsDaily, function (r) {
    var day = dayStr_(r.date, raw.trackerTz); var id = str_(r.ad_id);
    if (!day || !id || day < cutoffDay) return;
    var k = day + '|' + id;
    var o = dmap[k] || (dmap[k] = [day, id, 0, 0, 0, 0, 0]);
    o[2] += num_(r.spend); o[3] += num_(r.impressions); o[4] += num_(r.clicks);
    o[5] += num_(r.msg_started); o[6] += num_(r.leads_meta);
    if (!ads[id]) ads[id] = { name: str_(r.ad_name), cp: str_(r.campaign_id), cpName: str_(r.campaign_name), asName: str_(r.adset_name), meta: false };
    var u = ms_(r.updated_at, 7); if (u && (!dailyUpdated || u > dailyUpdated)) dailyUpdated = u;
  });
  var daily = Object.keys(dmap).map(function (k) { var o = dmap[k]; o[2] = Math.round(o[2] * 100) / 100; return o; });

  /* ---------- 3) แชทจากแอด (Tracker: นับคนไม่ซ้ำต่อแอดต่อวันไทย) ---------- */
  var seen = {}, chats = [], lastRef = null;
  eachRow_(raw.referrals, function (r) {
    var t = ms_(r.received_at, 7); if (!t) return;
    if (!lastRef || t > lastRef) lastRef = t;
    if (t < cutoff.getTime()) return;
    var type = str_(r.type); if (type && type !== 'referral') return;
    var id = str_(r.ad_id); if (!id) return;
    var key = str_(r.psid) + '|' + id + '|' + fmtDay_(new Date(t), CFG.TH_TZ);
    if (seen[key]) return; seen[key] = 1;
    chats.push([Math.round(t / 1000), id]);
  });

  /* ---------- 4) CRM ---------- */
  var crmBy = {}, crmLast = null, followups = [];
  var CH = raw.crm.header;
  raw.crm.rows.forEach(function (row) {
    var r = {}; CH.forEach(function (h, i) { r[h] = row[i]; });
    var k = p9_(r.phone); if (!k) return;
    var created = crmCreated_(r);
    if (created && (!crmLast || created > crmLast)) crmLast = created;
    var fus = parseFu_(r.follow_up_log, str_(r.type));
    var c = crmBy[k];
    var rec = {
      name: (str_(r.first_name) + ' ' + str_(r.last_name)).trim(), type: str_(r.type), src: str_(r.lead_source),
      srcD: str_(r.lead_source_detail), prov: str_(r.province), dist: str_(r.district), product: str_(r.product),
      created: created, fus: fus, by: str_(r.created_by)
    };
    if (!c) crmBy[k] = rec;
    else { // เบอร์เดียวกันหลายแถว: ใช้แถวล่าสุดเป็นหลัก รวม follow-up ทั้งหมด
      var base = (rec.created || 0) >= (c.created || 0) ? rec : c, other = base === rec ? c : rec;
      base.fus = base.fus.concat(other.fus).sort(function (a, b) { return a.t - b.t; });
      base.firstCreated = Math.min(c.created || Infinity, rec.created || Infinity);
      crmBy[k] = base;
    }
  });

  /* ---------- 5) เบอร์จาก Tracker ---------- */
  var leads = [], lastLead = null, adByPhone = {};
  eachRow_(raw.leads, function (r) {
    var t = ms_(r.received_at, 7); if (!t) return;
    if (!lastLead || t > lastLead) lastLead = t;
    var k = p9_(r.phone); if (!k) return;
    var id = str_(r.ad_id);
    if (id) (adByPhone[k] = adByPhone[k] || []).push([t, id]);
    if (t < cutoff.getTime()) return;
    var srcAd = str_(r.source_ad);
    var kind = id ? 'ad' : /^\[คอมเมนต์\]/.test(srcAd) ? 'comment' : /^\[เติมจาก CRM\]/.test(srcAd) ? 'backfill' : 'unknown';
    leads.push({ t: t, p: k, name: str_(r.name), ad: id, dup: !!str_(r.duplicate), src: srcAd.slice(0, 80), by: str_(r.match_by), kind: kind });
  });
  leads.sort(function (a, b) { return a.t - b.t; });

  // ผลจาก CRM ต่อเบอร์ (นับเฉพาะการติดตามหลังได้เบอร์ ลบ 36 ชม.)
  leads.forEach(function (L) {
    var c = crmBy[L.p];
    if (!c) { L.crm = null; return; }
    L.crm = outcome_(c, L.t - 36 * 3600e3, now.getTime());
    L.crm.type = c.type; L.crm.prov = c.prov; L.crm.dist = c.dist; L.crm.cname = c.name; L.crm.src = c.src;
  });

  /* ---------- 6) ลูกค้าใหม่เข้า CRM ในช่วง (ทุกช่องทาง) ---------- */
  var crmNew = [], leadPhones = {};
  leads.forEach(function (L) { leadPhones[L.p] = 1; });
  Object.keys(crmBy).forEach(function (k) {
    var c = crmBy[k];
    if (!c.created || c.created < cutoff.getTime()) return;
    if (c.firstCreated && c.firstCreated < c.created - 864e5) return; // เคยมีในระบบก่อนหน้า
    var ad = adFor_(adByPhone[k], c.created + 36 * 3600e3);
    crmNew.push({ t: c.created, p: k, name: c.name, src: c.src, srcD: c.srcD.slice(0, 40), type: c.type, prov: c.prov,
      ad: ad, trk: !!leadPhones[k], o: outcome_(c, c.created - 864e5, now.getTime()) });
  });
  crmNew.sort(function (a, b) { return a.t - b.t; });

  /* ---------- 7) กิจกรรมการติดตามของเซลล์ในช่วง ---------- */
  Object.keys(crmBy).forEach(function (k) {
    var c = crmBy[k];
    c.fus.forEach(function (f) {
      if (f.t < cutoff.getTime()) return;
      followups.push({ t: f.t, p: k, name: c.name, src: c.src, type: c.type, ft: f.ft, note: f.note.slice(0, 240),
        by: f.by, cat: f.cat, next: f.next, ad: adFor_(adByPhone[k], f.t) });
    });
  });
  followups.sort(function (a, b) { return a.t - b.t; });

  /* ---------- 8) Log การแก้แอด ---------- */
  var chCut = now.getTime() - CFG.CHANGE_DAYS * 864e5, changes = [], chSeen = {};
  eachRow_(raw.changeLog, function (r) {
    var t = ms_(r['เวลา (ไทย)'], 7); if (!t || t < chCut) return;
    var what = str_(r['สิ่งที่เปลี่ยน']); if (what === 'Account billed' || what === 'Ad delivered') return;
    var key = t + '|' + str_(r.ID) + '|' + what;
    if (chSeen[key]) return; chSeen[key] = 1;
    changes.push({ t: t, lv: str_(r['ระดับ']), id: str_(r.ID), name: str_(r['ชื่อ']), as: str_(r.adset_id), cp: str_(r.campaign_id),
      what: what, b: chVal_(r['ก่อน']), a: chVal_(r['หลัง']), by: str_(r['ผู้แก้']), src: str_(r['ที่มา']) });
  });
  changes.sort(function (a, b) { return b.t - a.t; });

  /* ---------- 9) สถานะการซิงก์ ---------- */
  var syncs = [];
  eachRow_(raw.syncLog, function (r) {
    syncs.push({ t: ms_(r['เวลา (ไทย)'], 7), ok: str_(r['ผล']), step: str_(r['ขั้นตอน']), msg: str_(r['รายละเอียด']).slice(0, 200) });
  });
  syncs.sort(function (a, b) { return (b.t || 0) - (a.t || 0); });

  /* ---------- 10) ย่อข้อมูลแอด: เก็บเฉพาะแอดที่มีความเคลื่อนไหว ---------- */
  var used = {};
  daily.forEach(function (d) { if (d[2] > 0 || d[5] > 0) used[d[1]] = 1; });
  chats.forEach(function (c) { used[c[1]] = 1; });
  leads.forEach(function (L) { if (L.ad) used[L.ad] = 1; });
  changes.forEach(function (c) { if (c.lv === 'ad') used[c.id] = 1; });
  var outAds = {}, adsets = {}, camps = {};
  Object.keys(ads).forEach(function (id) {
    var a = ads[id];
    var live = /ACTIVE|PENDING|IN_PROCESS|WITH_ISSUES|DISAPPROVED/.test(a.eff || '') && !/PAUSED/.test(a.eff || '');
    if (!used[id] && !live) return;
    outAds[id] = { n: a.name, st: a.st || '', eff: a.eff || '', post: a.post || '', as: a.as || '', cp: a.cp || '', c: a.created || null, u: a.updated || null };
    if (a.as && !adsets[a.as]) adsets[a.as] = { n: a.asName, st: a.asSt || '', eff: a.asEff || '', b: a.budget || 0, opt: a.opt || '', bid: a.bid || '',
      geo: a.geo || '', age: a.age || '', int: a.interests || '', adv: a.adv || '', cp: a.cp || '' };
    if (a.cp && !camps[a.cp]) camps[a.cp] = { n: a.cpName || '', st: a.cpSt || '', obj: a.obj || '', b: a.cpBudget || 0 };
    if (!a.as && a.asName) outAds[id].asName = a.asName;
  });

  return {
    v: 1, now: now.getTime(), cfg: { daysBack: CFG.DAYS_BACK, acctTz: CFG.ACCT_TZ, thTz: CFG.TH_TZ },
    fresh: {
      metaSynced: metaSynced, dailyUpdated: dailyUpdated, lastReferral: lastRef, lastLead: lastLead,
      webhook: ms_(raw.webhookLast, 7), crmLast: crmLast, crmIntake: ms_(raw.crmIntakeLast, 7),
      syncs: syncs.slice(0, 8)
    },
    ads: outAds, adsets: adsets, camps: camps, daily: daily, chats: chats, leads: leads, crmNew: crmNew, followups: followups, changes: changes
  };
}

/* ---------- ผลการติดตามของ 1 ลูกค้า ---------- */
var CAT_RANK = { sale: 7, appt: 6, visit: 5, info: 4, think: 3, noans: 2, other: 1, no: 0 };

function outcome_(c, fromT, nowT) {
  var list = c.fus.filter(function (f) { return f.t >= fromT; });
  var best = null, last = null, appt = null, sale = null, calls = 0;
  list.forEach(function (f) {
    if (!best || CAT_RANK[f.cat] > CAT_RANK[best.cat]) best = f;
    last = f;
    if (f.cat === 'appt' && !appt) appt = f;
    if (f.cat === 'sale' && !sale) sale = f;
    if (f.cat === 'noans') calls++;
  });
  var cat = best ? best.cat : 'none';
  // สถานะใน CRM ช่วยยืนยัน (นับเฉพาะลูกค้าที่มีการติดตามหลังได้เบอร์ หรือเพิ่งเข้าระบบ)
  var fresh = list.length > 0 || (c.created && c.created >= fromT);
  if (fresh && /^(ทำสัญญา|ส่งมอบ|ปิดการขาย)$/.test(c.type)) cat = 'sale';
  else if (fresh && c.type === 'รอปิดการขาย' && CAT_RANK[cat] < CAT_RANK.appt) cat = 'appt';
  return {
    cat: cat, n: list.length, noans: calls,
    last: last ? { t: last.t, note: last.note.slice(0, 160), by: last.by, cat: last.cat } : null,
    appt: appt ? appt.t : null, sale: sale ? sale.t : null
  };
}

function parseFu_(s, ctype) {
  s = str_(s); if (!s || s.length < 5) return [];
  var arr; try { arr = JSON.parse(s); } catch (e) { return []; }
  if (!Array.isArray(arr)) return [];
  var out = [];
  arr.forEach(function (e) {
    if (!e || !e.followupType) return; // ข้ามรายการที่ระบบเพิ่มเอง
    var by = String(e.by || '');
    if (/manychat|ระบบ/i.test(by)) return;
    var t = e.loggedAt ? Date.parse(e.loggedAt) : NaN;
    if (isNaN(t) && e.date) t = Date.parse(e.date + 'T12:00:00+07:00');
    if (isNaN(t)) return;
    var note = String(e.note || '').replace(/\s+/g, ' ').trim();
    out.push({ t: t, ft: String(e.followupType), note: note, by: by, next: e.nextFollowUpDate || '', cat: classify_(e.followupType, note) });
  });
  return out.sort(function (a, b) { return a.t - b.t; });
}

/** จัดกลุ่มผลการติดตามจากประเภท + โน้ตของเซลล์ */
function classify_(ft, note) {
  var n = String(note || '');
  if (/ทำสัญญา|ซื้อเงินสด|ปิดการขาย|ส่งมอบ|เซ็นสัญญา|เซ็นคนค้ำ|เช็คประวัติ|วางเงินจอง|โอนเงินจอง|จ่ายดาวน์/.test(n)) return 'sale';
  if (/ไม่สนใจ|ไม่ได้สนใจ|ไม่ต้องการ|ซื้อที่อื่น|ซื้อไปแล้ว|ยกเลิก/.test(n)) return 'no';
  if (/นัด|ตีเทิร์น|ตีเทิน/.test(n) || ft === 'นัดทดลองรถ / ดูสินค้า' || ft === 'เข้าพบลูกค้า') return 'appt';
  if (/เข้ามาดู|มาดูตัวรถ|มาดูรถ|ดูรถที่ร้าน|เข้าร้าน|มาที่ร้าน|แวะร้าน/.test(n)) return 'visit';
  if (/ไม่รับสาย|สายไม่ว่าง|ติดต่อไม่ได้|ปิดเครื่อง|ไม่มีสัญญาณ|โทรไม่ติด/.test(n)) return 'noans';
  if (/ส่งรายละเอียด|รายละเอียด.*(ไลน์|แชท|line)|รูปรถ|ส่งรูป|ส่งโปร|ใบเสนอราคา|ทางไลน์|ทางแชท/i.test(n) || ft === 'ส่งโปร / ใบเสนอราคา') return 'info';
  if (/พิจารณา|ปรึกษา|รวบรวม|ตัดสินใจ|รอเงิน|หลังปีใหม่|ยังไม่พร้อม|เก็บเงิน/.test(n)) return 'think';
  return 'other';
}

function chVal_(v) {
  var s = str_(v);
  if (/fbcdn\.net|https?:\/\//.test(s)) return '(รูป/วิดีโอ/ลิงก์)';
  return s.slice(0, 160);
}

function adFor_(list, t) {
  if (!list || !list.length) return '';
  var best = '';
  list.forEach(function (x) { if (x[0] <= t) best = x[1]; });
  return best || list[0][1];
}

function crmCreated_(r) {
  var v = r.created_at_ts;
  if (v instanceof Date) return v.getTime();
  if (typeof v === 'string' && v) {
    var m = v.match(/^(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2}:\d{2})(\.\d+)?\s*UTC$/);
    if (m) return Date.parse(m[1] + 'T' + m[2] + 'Z');
    var t = Date.parse(v); if (!isNaN(t)) return t;
  }
  var d = r.created_date;
  if (d instanceof Date) return d.getTime() + 12 * 3600e3;
  return null;
}

/* ============================== helpers ============================== */

function eachRow_(tbl, fn) {
  if (!tbl || !tbl.rows) return;
  var h = tbl.header;
  tbl.rows.forEach(function (row) { var o = {}; for (var i = 0; i < h.length; i++) o[h[i]] = row[i]; fn(o); });
}
function str_(v) { if (v == null) return ''; if (v instanceof Date) return fmtDay_(v, CFG.TH_TZ); return String(v).trim(); }
function num_(v) { var n = typeof v === 'number' ? v : parseFloat(String(v == null ? '' : v).replace(/,/g, '')); return isNaN(n) ? 0 : n; }
function p9_(v) {
  if (v == null || v === '') return '';
  var s = typeof v === 'number' ? String(Math.round(v)) : String(v);
  s = s.replace(/\D/g, '');
  if (s.length < 9) return '';
  return s.slice(-9);
}
/** แปลงค่าเวลาเป็น ms: Date ใช้ตรงๆ, ข้อความ "yyyy-MM-dd HH:mm:ss" ถือเป็นเวลาท้องถิ่น offset ชม. */
function toDate_(v, offsetH) {
  if (v instanceof Date) return v;
  if (v == null || v === '') return null;
  var s = String(v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?/);
  if (!m) { var t = Date.parse(s); return isNaN(t) ? null : new Date(t); }
  var utc = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  return new Date(utc - (offsetH || 0) * 3600e3);
}
function ms_(v, offsetH) { var d = toDate_(v, offsetH); return d ? d.getTime() : null; }
function dayStr_(v, tz) {
  if (v instanceof Date) return fmtDay_(v, tz || CFG.TH_TZ); // เซลล์วันที่ = เที่ยงคืนตามเขตเวลาของไฟล์
  var s = str_(v).slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}
function fmtDay_(d, tz) {
  if (typeof Utilities !== 'undefined') return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit' }).format(d);
}

if (typeof module !== 'undefined') module.exports = { buildDashboard_: buildDashboard_, CFG: CFG, classify_: classify_ };
