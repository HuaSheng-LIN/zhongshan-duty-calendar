/**
 * 中山分隊勤務月曆｜勤務表資料
 *
 * 讀「勤務暨火警任務編組表」的「勤務表（YYYY-MM）」分頁，
 * 回傳日期、時段、各勤務欄的番號，以及勤務表上出現的「番號→姓名」對照。
 * 不回傳勤務備註或其他分頁。姓名只在通關碼正確時才回傳，不寫在網站程式裡。
 * 需要分隊通關碼（指令碼屬性 PASSCODE），通關碼不寫在程式裡。
 *
 * 部署：網頁應用程式，執行身分「我」，存取「所有人」。
 */
const SHEET_ID = '（試算表ID）';
const TAB = ym => '勤務表（' + ym + '）';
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
      const names = {};
      out = { ok: true, v: 3, updated: new Date().toISOString(), days: getDays_(p.from, p.to, names), names: names };
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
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
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB(ym));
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

/** 在編輯器執行一次，檢查讀得到這個月的資料（會要求授權） */
function testThisMonth() {
  const ym = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM');
  const d = readMonth_(ym);
  Logger.log(ym + ' 讀到 ' + Object.keys(d.days).length + ' 天：' + Object.keys(d.days).join(', '));
  Logger.log('番號對照 ' + Object.keys(d.names).length + ' 人');
}

if (typeof module !== 'undefined') module.exports = { parseMonth: parseMonth, names_: names_ };
