/**
 * 中山分隊勤務月曆｜勤務表資料
 *
 * 版本紀錄（改程式時請同步更新下方 SCRIPT_VERSION，網站月曆底下會顯示）
 * v5.2  2026-12-17  推播改短：一則只講一件事、最多兩行；好幾天有變動合成一則
 * v5.1  2026-12-15  推播通知改成花俏版文字；回應裡帶版本號
 * v5    2026-12-15  勤務表更動推播通知（Firebase），每 15 分鐘比對
 * v4    2026-12-12  讀當天「勤務分配表」xlsx 的附記、備註；試算表、資料夾 ID 改放指令碼屬性
 * v3    2026-12-11  回傳番號對照的姓名
 * v2    2026-12-11  每日勤務表（番號），需要通關碼
 *
 * 讀「勤務暨火警任務編組表」的「勤務表（YYYY-MM）」分頁，
 * 回傳日期、時段、各勤務欄的番號，以及勤務表上出現的「番號→姓名」對照。
 * 另外用 ?day=YYYY-MM-DD 讀「每日勤務分配表」資料夾裡當天的 xlsx，回傳附記、備註和檔案連結。
 * 姓名、附記、備註只在通關碼正確時才回傳，不寫在網站程式裡。
 * 需要分隊通關碼（指令碼屬性 PASSCODE），通關碼不寫在程式裡。
 * 試算表和資料夾的 ID 也放在指令碼屬性：SHEET_ID（勤務暨火警任務編組表）、DAILY_FOLDER_ID（每日勤務分配表資料夾），
 * 因為這兩份檔案「知道連結的人」就能開，ID 不能出現在公開的程式碼裡。
 *
 * 推播通知（選用）：指令碼屬性 FIREBASE_CONFIG、FIREBASE_VAPID、FIREBASE_SA 設好後，執行一次 setupPush，
 * 之後每 15 分鐘比對勤務表，誰的時段有變就只通知誰。
 *
 * 部署：網頁應用程式，執行身分「我」，存取「所有人」。
 */
const prop_ = k => { const v = PropertiesService.getScriptProperties().getProperty(k); if (!v) throw new Error('尚未設定 ' + k); return v; };
const TAB = ym => '勤務表（' + ym + '）';
const SCRIPT_VERSION = '5.2';
const CACHE_SECONDS = 600; // 10 分鐘內重複讀取用快取

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    const code = PropertiesService.getScriptProperties().getProperty('PASSCODE');
    if (!code) throw new Error('尚未設定通關碼');
    if (String(p.code || '') !== code) {
      Utilities.sleep(800);
      out = { ok: false, error: 'code' };
    } else {
      if (p.push === 'cfg') {
        out = { ok: true, v: 5, push: pushCfg_() };
      } else if (p.sub) {
        out = { ok: true, v: 5, sub: addSub_(p.sub, p.no) };
      } else if (p.unsub) {
        out = { ok: true, v: 5, unsub: delSub_(p.unsub) };
      } else if (/^\d{4}-\d{2}-\d{2}$/.test(String(p.day || ''))) {
        out = { ok: true, v: 4, day: p.day, daily: getDaily_(p.day) };
      } else {
      const names = {};
      out = { ok: true, v: 3, updated: new Date().toISOString(), days: getDays_(p.from, p.to, names), names: names };
      }
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  out.sv = SCRIPT_VERSION;
  const body = JSON.stringify(out);
  const cb = String(p.callback || '');
  if (/^[A-Za-z_$][\w$]{0,40}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + body + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

/** 預設今天往前 40 天、往後 14 天 */
function getDays_(from, to, names) {
  const tz = 'Asia/Taipei';
  const now = new Date();
  const fmt = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const okDate = s => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ''));
  const f = okDate(from) ? from : fmt(new Date(now.getTime() - 40 * 864e5));
  const t = okDate(to) ? to : fmt(new Date(now.getTime() + 14 * 864e5));
  const months = [];
  let y = Number(f.slice(0, 4)), m = Number(f.slice(5, 7));
  while (months.length < 4) {
    const ym = y + '-' + ('0' + m).slice(-2);
    if (ym > t.slice(0, 7)) break;
    months.push(ym);
    m++; if (m > 12) { m = 1; y++; }
  }
  const days = {};
  months.forEach(ym => {
    const month = readMonth_(ym);
    Object.keys(month.days).forEach(d => { if (d >= f && d <= t) days[d] = month.days[d]; });
    if (names) Object.keys(month.names).forEach(n => { names[n] = month.names[n]; });
  });
  return days;
}

function readMonth_(ym) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('m3:' + ym);
  if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheetByName(TAB(ym));
  const names = {};
  const data = { days: sh ? parseMonth(sh.getDataRange().getDisplayValues(), names) : {}, names: names };
  try { cache.put('m3:' + ym, JSON.stringify(data), CACHE_SECONDS); } catch (e) { /* 太大就不快取 */ }
  return data;
}

/** 解析一個月的分頁；每天一個區塊：「中山分隊勤務表」｜日期，下一列是「時段」與各勤務欄 */
function parseMonth(v, names) {
  const days = {};
  for (let r = 0; r < v.length; r++) {
    const jc = v[r].indexOf('中山分隊勤務表');
    if (jc < 0) continue;
    const dm = String(v[r][jc + 1] || '').match(/(\d{4})-(\d{2})-(\d{2})/);
    const hr = v[r + 1];
    if (!dm || !hr || String(hr[jc]).trim() !== '時段') continue;
    const cols = [];
    for (let c = jc + 1; c < hr.length; c++) { const l = String(hr[c]).trim(); if (l) cols.push({ c: c, l: l }); }
    const slots = [];
    for (let k = r + 2; k < v.length; k++) {
      const tm = String(v[k][jc] || '').trim().match(/^(\d{1,2})(?::\d{2})?\s*[～~\-–]\s*(\d{1,2})(?::\d{2})?$/);
      if (!tm) break;
      slots.push({ t: Number(tm[1]) + '~' + Number(tm[2]), a: cols.map(o => nums_(v[k][o.c])) });
      if (names) cols.forEach(o => names_(v[k][o.c], names));
    }
    if (slots.length) days[dm[1] + '-' + dm[2] + '-' + dm[3]] = { cols: cols.map(o => o.l), slots: slots };
  }
  return days;
}

/** 「05 王小明\n12 陳大同」、「01 李志強　14 張建國」→ [5, 12]、[1, 14]；只留番號 */
function nums_(s) {
  const out = [];
  String(s || '').split(/\n|[\s　]+(?=\d)/).forEach(seg => {
    const m = seg.trim().match(/^(\d{1,2})(?!\d)/);
    if (m && out.indexOf(Number(m[1])) < 0) out.push(Number(m[1]));
  });
  return out;
}

/** 「05 王小明\n12 陳大同」→ {5:'王小明', 12:'陳大同'} */
function names_(s, into) {
  const re = /(?:^|[\s　,，、])0*(\d{1,2})[\s　]*([\u3400-\u9fff]{2,4})/g;
  let m;
  while ((m = re.exec(String(s || '')))) into[Number(m[1])] = m[2];
}

/** 讀當天的「YYYMMDD_中山分隊勤務分配表.xlsx」（民國年），回傳附記、備註、名冊、檔案連結 */
function getDaily_(day) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('d1:' + day);
  if (hit) return JSON.parse(hit);
  const roc = String(Number(day.slice(0, 4)) - 1911) + day.slice(5, 7) + day.slice(8, 10);
  const it = DriveApp.getFolderById(prop_('DAILY_FOLDER_ID')).searchFiles("title contains '" + roc + "' and trashed = false");
  let file = null;
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf(roc) === 0 && /\.xlsx$/i.test(f.getName()) && (!file || f.getLastUpdated() > file.getLastUpdated())) file = f;
  }
  let out = { found: false };
  if (file) {
    const parts = {};
    Utilities.unzip(file.getBlob().setContentType('application/zip')).forEach(b => { parts[b.getName()] = b; });
    const str = n => parts[n] ? parts[n].getDataAsString('UTF-8') : '';
    const rid = (str('xl/workbook.xml').match(/<sheet\b[^>]*\br:id="([^"]+)"/) || [])[1];
    const tgt = rid && (str('xl/_rels/workbook.xml.rels').match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"')) || [])[1];
    const sheetPath = tgt ? 'xl/' + tgt.replace(/^\/?xl\//, '') : 'xl/worksheets/sheet1.xml';
    const r = dailyNotes(str(sheetPath), str('xl/sharedStrings.xml'));
    out = { found: true, notes: r.notes, names: r.names, url: 'https://drive.google.com/file/d/' + file.getId() + '/view', updated: file.getLastUpdated().toISOString() };
  }
  try { cache.put('d1:' + day, JSON.stringify(out), CACHE_SECONDS); } catch (e) { /* 太大就不快取 */ }
  return out;
}

/** 從 xlsx 的 XML 字串取出 附記、備註、番號名冊 */
function xmlText_(s) {
  return String(s).replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').replace(/<[^>]+>/g, '')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (m, n) => String.fromCharCode(Number(n))).replace(/&amp;/g, '&');
}
function sheetRows_(sheetXml, sstXml) {
  const sst = [];
  String(sstXml || '').replace(/<si\b[^>]*>([\s\S]*?)<\/si>/g, (m, inner) => { sst.push(xmlText_((inner.match(/<t\b[^>]*>[\s\S]*?<\/t>/g) || []).join(''))); return ''; });
  const rows = {};
  String(sheetXml).replace(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (m, attrs, inner) => {
    const ref = (attrs.match(/\br="([A-Z]+)(\d+)"/) || []);
    if (!ref[1] || !inner) return '';
    const t = (attrs.match(/\bt="(\w+)"/) || [])[1] || '';
    let val = '';
    if (t === 's') { const v = inner.match(/<v>(\d+)<\/v>/); val = v ? sst[Number(v[1])] || '' : ''; }
    else if (t === 'inlineStr') val = xmlText_((inner.match(/<t\b[^>]*>[\s\S]*?<\/t>/g) || []).join(''));
    else { const v = inner.match(/<v>([\s\S]*?)<\/v>/); val = v ? xmlText_(v[1]) : ''; }
    val = String(val).trim();
    if (!val) return '';
    const r = Number(ref[2]); (rows[r] = rows[r] || []).push({ c: ref[1], v: val });
    return '';
  });
  return Object.keys(rows).map(Number).sort((a, b) => a - b).map(r => rows[r]);
}
function dailyNotes(sheetXml, sstXml) {
  const rows = sheetRows_(sheetXml, sstXml), out = { notes: [], names: {} };
  rows.forEach(cells => {
    const lab = cells[0] && cells[0].v.replace(/\s+/g, '');
    if (lab === '附記' || lab === '備註') {
      const txt = cells.slice(1).map(x => x.v).join('\n').trim();
      if (txt) out.notes.push({ l: lab, t: txt });
    }
    for (let i = 0; i + 2 < cells.length; i++) {
      const n = cells[i].v.match(/^0*(\d{1,2})$/), nm = cells[i + 2].v;
      if (n && /^[㐀-鿿]{2,4}$/.test(nm) && /[㐀-鿿]/.test(cells[i + 1].v) && !/\d/.test(cells[i + 1].v)) out.names[Number(n[1])] = nm;
    }
  });
  return out;
}

/** 在編輯器執行一次：檢查讀得到今天的每日勤務分配表（會要求雲端硬碟授權） */
function testToday() {
  const day = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  const d = getDaily_(day);
  Logger.log(day + (d.found ? ' 找到檔案；' + d.notes.map(n => n.l).join('、') + '；名冊 ' + Object.keys(d.names).length + ' 人' : ' 沒找到檔案'));
}

/** 在編輯器執行一次，檢查讀得到這個月的資料（會要求授權） */
function testThisMonth() {
  const ym = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM');
  const d = readMonth_(ym);
  Logger.log(ym + ' 讀到 ' + Object.keys(d.days).length + ' 天：' + Object.keys(d.days).join(', '));
  Logger.log('番號對照 ' + Object.keys(d.names).length + ' 人');
}

/* ===================== 推播通知 ===================== */

/** 給網站的 Firebase 網頁設定（可以直接貼 Firebase 主控台給的 const firebaseConfig = {...} 整段） */
function pushCfg_() {
  const pr = PropertiesService.getScriptProperties();
  const raw = pr.getProperty('FIREBASE_CONFIG'), vapid = pr.getProperty('FIREBASE_VAPID');
  if (!raw || !vapid || !pr.getProperty('FIREBASE_SA')) return null;
  const cfg = {};
  String(raw).replace(/["']?(\w+)["']?\s*:\s*["']([^"']*)["']/g, (_, k, v) => { cfg[k] = v; return ''; });
  if (!cfg.apiKey || !cfg.projectId || !cfg.messagingSenderId || !cfg.appId) return null;
  const keep = {};
  ['apiKey', 'authDomain', 'projectId', 'storageBucket', 'messagingSenderId', 'appId'].forEach(k => { if (cfg[k]) keep[k] = cfg[k]; });
  return { cfg: keep, vapid: String(vapid).trim() };
}

const subKey_ = tk => 'sub:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(tk))).slice(0, 22);

/** 一台裝置登記一次；換番號就覆蓋 */
function addSub_(tk, no) {
  tk = String(tk || ''); no = Number(no);
  if (!/^[\w:\-]{20,500}$/.test(tk) || !(no >= 1 && no <= 99)) return false;
  PropertiesService.getScriptProperties().setProperty(subKey_(tk), JSON.stringify({ tk: tk, no: no, t: new Date().toISOString() }));
  return true;
}
function delSub_(tk) {
  PropertiesService.getScriptProperties().deleteProperty(subKey_(tk));
  return true;
}

/** 一天的勤務表 → {番號: '08–10 值班、22–08 值宿'}；22:00–08:00 的緊急救護算夜救、值班算值宿 */
function summarize_(day) {
  const pad = n => ('0' + n).slice(-2);
  const per = {};
  day.slots.forEach(s => {
    const ab = String(s.t).split('~').map(Number);
    const night = ab[0] >= 22 || ab[0] < 8;
    s.a.forEach((list, i) => (list || []).forEach(no => {
      let l = day.cols[i];
      if (night && l === '值班') l = '值宿';
      if (night && l === '緊急救護') l = '夜救';
      (per[no] = per[no] || []).push({ a: ab[0], b: ab[1], l: l });
    }));
  });
  const out = {};
  Object.keys(per).forEach(no => {
    const segs = [];
    per[no].forEach(x => {
      const last = segs.filter(g => g.l === x.l && g.b === x.a)[0];
      if (last) last.b = x.b; else segs.push({ a: x.a, b: x.b, l: x.l });
    });
    out[no] = segs.map(g => pad(g.a) + '–' + pad(g.b) + ' ' + g.l).join('、');
  });
  return out;
}

const WD_ = '日一二三四五六';
const dayLabel_ = d => Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10)) + '（' + WD_[new Date(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10))).getUTCDay()] + '）';

/**
 * 比對勤務表，找出每個番號有變動的日子。
 * days：{日期: 一天的勤務表}；snaps：上次記下的 {日期: {番號: 摘要}}。
 * 回傳 { put: 要記下的新摘要, changes: {番號: [{d, s, first}]} }。還沒填人的日子不動也不通知。
 */
function diffDays_(days, snaps, today) {
  const put = {}, changes = {};
  Object.keys(days).filter(d => d >= today).sort().forEach(d => {
    const cur = summarize_(days[d]);
    if (!Object.keys(cur).length) return;
    const prev = snaps[d];
    if (prev && JSON.stringify(prev) === JSON.stringify(cur)) return;
    put[d] = cur;
    const nos = Object.keys(Object.assign({}, prev || {}, cur));
    nos.forEach(no => {
      if ((prev || {})[no] !== cur[no]) (changes[no] = changes[no] || []).push({ d: d, s: cur[no] || '', p: (prev || {})[no] || '', first: !prev });
    });
  });
  return { put: put, changes: changes };
}

/** 時段順序：08～22 每小時，再來 22～06、06～08 */
const SLOT_ORDER_ = [8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 6];
/** 「08–10 緊急救護、22–06 夜救」→ {時段起點: 勤務} */
function slotMap_(s) {
  const m = {};
  String(s || '').split('、').forEach(seg => {
    const r = seg.match(/^(\d+)–(\d+) (.+)$/);
    if (!r) return;
    const a = +r[1], b = +r[2];
    let i = SLOT_ORDER_.indexOf(a);
    if (i < 0) return;
    do { m[SLOT_ORDER_[i]] = r[3]; i++; } while (i < SLOT_ORDER_.length && SLOT_ORDER_[i] !== b);
  });
  return m;
}
/** 前後兩份摘要有幾處不一樣（連續變動的時段算一處） */
function changeCount_(p, s) {
  const a = slotMap_(p), b = slotMap_(s);
  let n = 0, run = false;
  SLOT_ORDER_.forEach(h => {
    const diff = (a[h] || '') !== (b[h] || '');
    if (diff && !run) n++;
    run = diff;
  });
  return n || 1;
}
const shortDay_ = d => Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10));

/** 一個人的通知內容：一則只講一件事、最多兩行 */
function pushText_(list) {
  const title = '🚒 中山分隊｜勤務異動快報', url = './#' + list[0].d;
  if (list.length > 1) {
    const ds = list.slice(0, 3).map(x => shortDay_(x.d)).join('、') + (list.length > 3 ? ' 等 ' + list.length + ' 天' : '');
    const allNew = list.every(x => x.first);
    return { title: title, url: url, body: allNew ? '🆕 ' + ds + ' 勤務表出爐，點我看月曆 👀' : '📢 ' + ds + ' 班表有變動，點我看月曆 👀' };
  }
  const x = list[0], day = dayLabel_(x.d);
  let body;
  if (x.first) {
    if (!x.s) body = '🆕 ' + day + '勤務表出爐｜你這天沒排到班';
    else {
      const first = x.s.split('、')[0];
      const night = /值宿/.test(x.s) ? '｜晚上值宿' : /夜救/.test(x.s) ? '｜晚上夜救' : '';
      body = '🆕 ' + day + '勤務表出爐｜第一班 ' + first + night;
    }
  } else if (!x.s) body = '😎 ' + day + '你這天沒排到班囉';
  else body = '📢 ' + day + '你的班表有 ' + changeCount_(x.p, x.s) + ' 處變動，點我看 👀';
  return { title: title, body: body, url: url };
}

/** 每 15 分鐘由觸發條件執行：比對今天起到下個月底的勤務表 */
function checkChanges() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const tz = 'Asia/Taipei', now = new Date();
    const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const ym = today.slice(0, 7);
    let y = +ym.slice(0, 4), m = +ym.slice(5, 7) + 1; if (m > 12) { m = 1; y++; }
    const sh = SpreadsheetApp.openById(prop_('SHEET_ID'));
    const days = {};
    [ym, y + '-' + ('0' + m).slice(-2)].forEach(k => {
      const tab = sh.getSheetByName(TAB(k));
      if (tab) Object.assign(days, parseMonth(tab.getDataRange().getDisplayValues()));
    });
    const pr = PropertiesService.getScriptProperties();
    const all = pr.getProperties();
    const snaps = {};
    Object.keys(all).forEach(k => { if (k.indexOf('snap:') === 0) snaps[k.slice(5)] = JSON.parse(all[k]); });
    const first = !all.snapInit;
    const r = diffDays_(days, snaps, today);
    const put = {};
    Object.keys(r.put).forEach(d => { put['snap:' + d] = JSON.stringify(r.put[d]); });
    if (Object.keys(put).length) pr.setProperties(put, false);
    const old = Utilities.formatDate(new Date(now.getTime() - 2 * 864e5), tz, 'yyyy-MM-dd');
    Object.keys(snaps).forEach(d => { if (d < old) pr.deleteProperty('snap:' + d); });
    if (first) { pr.setProperty('snapInit', today); Logger.log('第一次執行，只記下目前的勤務表，不發通知'); return; }
    const msgs = [];
    Object.keys(all).forEach(k => {
      if (k.indexOf('sub:') !== 0) return;
      const sub = JSON.parse(all[k]);
      const list = r.changes[sub.no];
      if (list) msgs.push({ key: k, tk: sub.tk, msg: pushText_(list) });
    });
    if (Object.keys(r.changes).length) Logger.log('有變動的番號 ' + Object.keys(r.changes).join(', ') + '；發出 ' + sendPush_(msgs) + ' 則通知');
  } finally {
    lock.releaseLock();
  }
}

/** 用 Firebase 服務帳戶金鑰換存取權杖（快取 50 分鐘） */
function fcmAuth_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('fcmTok');
  if (hit) return JSON.parse(hit);
  let sa;
  try { sa = JSON.parse(prop_('FIREBASE_SA')); } catch (e) { throw new Error('FIREBASE_SA 不是完整的金鑰檔內容'); }
  const b64 = x => Utilities.base64EncodeWebSafe(x).replace(/=+$/, '');
  const t = Math.floor(Date.now() / 1000);
  const head = b64(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const claim = b64(JSON.stringify({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging', aud: 'https://oauth2.googleapis.com/token', iat: t, exp: t + 3600 }));
  const sig = b64(Utilities.computeRsaSha256Signature(head + '.' + claim, sa.private_key));
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
    method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: head + '.' + claim + '.' + sig }
  });
  const j = JSON.parse(res.getContentText() || '{}');
  if (!j.access_token) throw new Error('Firebase 金鑰換不到權杖：' + (j.error_description || j.error || res.getResponseCode()));
  const out = { t: j.access_token, p: sa.project_id };
  cache.put('fcmTok', JSON.stringify(out), 3000);
  return out;
}

/** msgs：[{key, tk, msg:{title, body, url}}]；裝置已失效的就刪掉登記。回傳成功則數 */
function sendPush_(msgs) {
  if (!msgs.length) return 0;
  const a = fcmAuth_();
  const url = 'https://fcm.googleapis.com/v1/projects/' + a.p + '/messages:send';
  const res = UrlFetchApp.fetchAll(msgs.map(x => ({
    url: url, method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + a.t },
    payload: JSON.stringify({ message: { token: x.tk, webpush: { headers: { Urgency: 'high', TTL: '86400' }, data: x.msg } } })
  })));
  const pr = PropertiesService.getScriptProperties();
  let ok = 0;
  res.forEach((r, i) => {
    const c = r.getResponseCode(), t = r.getContentText();
    if (c === 200) { ok++; return; }
    Logger.log('通知失敗 ' + c + '：' + t.slice(0, 300));
    if (c === 404 || /UNREGISTERED|registration token/i.test(t)) pr.deleteProperty(msgs[i].key);
  });
  return ok;
}

/** 在編輯器執行一次：開啟每 15 分鐘檢查，並記下目前的勤務表 */
function setupPush() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'checkChanges') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('checkChanges').timeBased().everyMinutes(15).create();
  if (!pushCfg_()) Logger.log('注意：FIREBASE_CONFIG、FIREBASE_VAPID、FIREBASE_SA 還沒設好');
  fcmAuth_();
  checkChanges();
  Logger.log('已開啟每 15 分鐘檢查；Firebase 金鑰可以用');
}

/** 在編輯器執行：發一則測試通知給所有已開啟通知的裝置 */
function testPush() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const msgs = Object.keys(all).filter(k => k.indexOf('sub:') === 0).map(k => {
    const s = JSON.parse(all[k]);
    return { key: k, tk: s.tk, msg: { title: '勤務月曆測試通知', body: s.no + ' 番，看到這則代表通知開好了', url: './' } };
  });
  Logger.log('已登記 ' + msgs.length + ' 台裝置，送出成功 ' + sendPush_(msgs) + ' 則');
}

if (typeof module !== 'undefined') module.exports = { parseMonth: parseMonth, names_: names_, dailyNotes: dailyNotes, summarize_: summarize_, diffDays_: diffDays_, pushText_: pushText_, pushCfg_: pushCfg_, changeCount_: changeCount_ };
