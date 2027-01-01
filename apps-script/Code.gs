/**
 * 中山分隊勤務月曆｜勤務表資料
 *
 * 版本紀錄（改程式時請同步更新下方 SCRIPT_VERSION，網站月曆底下會顯示）
 * v6.5  2027-01-01  跨年健檢：下個月整個月都算預排（不只 15 號起），底稿改動不通知；原始 Excel 備援找檔兩種檔名都認得
 *                    （1160109_…、[20270109] …）；LEAVE_SHEET_ID 可用逗號放好幾個年度的輪休表，依檔名的民國年自動選
 * v6.4  2026-12-28  推播紀錄：每次發送記下時間、種類、番號、成功或失敗（指令碼屬性 pushLog，最近 40 筆）；失敗或刪掉登記時寫出番號；
 *                    新增 pushStatus（列出已登記的番號和最近的推播紀錄），testPush 逐一列出每個番號的結果；
 *                    每支手機的通知收件匣（?inbox=權杖）：雲端替這支手機發過的通知（最近 15 則）和這支手機還有沒有登記，網站鈴鐺用
 * v6.3  2026-12-23  勤務表夜間改成每小時一格（22~23、23~24、0~1…）時，跨午夜的時段接成一段（22–08 值宿），異動處數照每小時算；
 *                    只是寫法不同、每個小時都一樣的不算變動，不發通知
 * v6.2  2026-12-18  手機使用紀錄：每支手機第一次／最後使用、番號與換番號紀錄、手機型號，寫進維護者雲端硬碟的試算表
 * v6.1  2026-12-18  同一天在勤務表分頁出現兩次時，空白的區塊不再蓋掉已填好的（12/18 沒有黃點的原因）
 * v6    2026-12-17  2027 起：上班／值宿／夜救讀「輪休表」，每日勤務改讀「勤務表」資料夾的 xlsx（沒有才用編組表）；
 *                    輪休表改了、勤務表和輪休表對不上都會通知；每晚 20:00 提醒明天上班的人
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
 * 2027 起（指令碼屬性 NEW_FROM 可改起始日，預設 2027-01-01）：
 *  - LEAVE_SHEET_ID：輪休預定表（每個民國年一份，可以用逗號放好幾份，依檔名「116年…」自動選對應年份）。依番號回傳該番號自己的上班、公假、休假、值宿、夜救；只讀日期欄，超勤時數、金額欄不讀也不回傳。
 *  - DAILY_FOLDER_ID：可以填好幾個資料夾 ID（用逗號分開），含子資料夾。每 15 分鐘只重讀有改過的 xlsx，
 *    日期先看檔案裡的「勤務日期」，沒有才看檔名；同一天有兩個檔案取最後修改的。資料夾沒有那天的檔案才用編組表。
 *
 * 推播通知（選用）：指令碼屬性 FIREBASE_CONFIG、FIREBASE_VAPID、FIREBASE_SA 設好後，執行一次 setupPush，
 * 之後每 15 分鐘比對勤務表，誰的時段有變就只通知誰；每天 20:00 提醒明天上班的人。
 *
 * 手機使用紀錄：網站每次打開（30 分鐘最多一次、換番號馬上）帶 ?seen=手機代碼 回報，寫進試算表
 * 「中山分隊勤務月曆｜手機使用紀錄」（指令碼屬性 DEVICE_SHEET_ID，沒有就自動建立；可先執行 setupDeviceLog）。
 * 只記手機代碼、番號、時間、手機型號（Android 型號代碼、iPhone 只有 iOS 版本）、開啟方式、通知開關、網站版本；不記姓名、位置、IP。
 *
 * 部署：網頁應用程式，執行身分「我」，存取「所有人」。
 */
const prop_ = k => { const v = PropertiesService.getScriptProperties().getProperty(k); if (!v) throw new Error('尚未設定 ' + k); return v; };
const TAB = ym => '勤務表（' + ym + '）';
const SCRIPT_VERSION = '6.5';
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
      } else if (p.inbox) {
        out = { ok: true, v: 6, inbox: inbox_(p.inbox) };
      } else if (p.unsub) {
        out = { ok: true, v: 5, unsub: delSub_(p.unsub) };
      } else if (p.seen) {
        out = { ok: true, v: 6, seen: seen_(p) };
      } else if (/^\d{4}-\d{2}-\d{2}$/.test(String(p.day || ''))) {
        out = { ok: true, v: 4, day: p.day, daily: getDaily_(p.day) };
      } else {
      const names = {};
      out = { ok: true, v: 6, updated: new Date().toISOString(), days: getDays_(p.from, p.to, names), names: names, from: newFrom_() };
      const no = Number(p.no);
      if (no >= 1 && no <= 99) {
        const r = range_(p.from, p.to), lt = endOfNextMonth_(r.t);
        out.lr = [r.f, lt];
        out.leave = leaveFor_(no, r.f, lt);
        out.warn = warnFor_(no, r.f, lt);
      }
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
function range_(from, to) {
  const tz = 'Asia/Taipei';
  const now = new Date();
  const fmt = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const okDate = s => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ''));
  return { f: okDate(from) ? from : fmt(new Date(now.getTime() - 40 * 864e5)), t: okDate(to) ? to : fmt(new Date(now.getTime() + 14 * 864e5)) };
}
function getDays_(from, to, names) {
  const r = range_(from, to), f = r.f, t = r.t;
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
  overlayFolder_(days, f, t, names);
  return days;
}

/** 2027 起：資料夾有那天的 xlsx 就用它，沒有才留編組表的 */
function overlayFolder_(days, f, t, names) {
  const from6 = newFrom_();
  if (t < from6) return;
  const dp = dayProps_();
  Object.keys(dp).forEach(d => {
    if (d < f || d > t || d < from6) return;
    days[d] = { cols: dp[d].cols, slots: dp[d].slots, leave: dp[d].leave || {} };
    if (names) Object.keys(dp[d].names || {}).forEach(n => { names[n] = dp[d].names[n]; });
  });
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
    const key = dm[1] + '-' + dm[2] + '-' + dm[3];
    const filled = slots.some(s => s.a.some(l => l.length));
    // 同一天有兩個區塊時（例如先排好的空白表格還留在下面），空白的不能蓋掉已經填好的
    if (slots.length && (filled || !days[key])) days[key] = { cols: cols.map(o => o.l), slots: slots };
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

/** 讀當天的勤務分配表 xlsx（先用資料夾比對記下的檔案，沒有再用檔名找），回傳附記、備註、名冊、檔案連結 */
function getDaily_(day) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('d1:' + day);
  if (hit) return JSON.parse(hit);
  let file = null;
  const dp = PropertiesService.getScriptProperties().getProperty('day:' + day);
  if (dp) { try { file = DriveApp.getFileById(JSON.parse(dp).f); } catch (e) { file = null; } }
  if (!file) {
    // 檔名每月的排班幹部寫法不同：「1160109_…」（民國）或「[20270109] …」（西元），兩種都找
    const roc = String(Number(day.slice(0, 4)) - 1911) + day.slice(5, 7) + day.slice(8, 10), ad = day.replace(/-/g, '');
    folderIds_().forEach(id => {
      const it = DriveApp.getFolderById(id).searchFiles("(title contains '" + roc + "' or title contains '" + ad + "') and trashed = false");
      while (it.hasNext()) {
        const f = it.next();
        if (dateFromName_(f.getName()) === day && /\.xlsx$/i.test(f.getName()) && (!file || f.getLastUpdated() > file.getLastUpdated())) file = f;
      }
    });
  }
  let out = { found: false };
  if (file) {
    const r = dailyNotesRows_(xlsxRows_(file.getBlob()));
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
/** xlsx 檔 → 第一個工作表的列（每列是 [{c: 欄, v: 值}]） */
function xlsxRows_(blob) {
  const parts = {};
  Utilities.unzip(blob.setContentType('application/zip')).forEach(b => { parts[b.getName()] = b; });
  const str = n => parts[n] ? parts[n].getDataAsString('UTF-8') : '';
  const rid = (str('xl/workbook.xml').match(/<sheet\b[^>]*\br:id="([^"]+)"/) || [])[1];
  const tgt = rid && (str('xl/_rels/workbook.xml.rels').match(new RegExp('Id="' + rid + '"[^>]*Target="([^"]+)"')) || [])[1];
  const sheetPath = tgt ? 'xl/' + tgt.replace(/^\/?xl\//, '') : 'xl/worksheets/sheet1.xml';
  return sheetRows_(str(sheetPath), str('xl/sharedStrings.xml'));
}
function dailyNotes(sheetXml, sstXml) { return dailyNotesRows_(sheetRows_(sheetXml, sstXml)); }
function dailyNotesRows_(rows) {
  const out = { notes: [], names: {} };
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

/* ===================== 2027 起：輪休表 + 勤務表資料夾 ===================== */

const newFrom_ = () => PropertiesService.getScriptProperties().getProperty('NEW_FROM') || '2027-01-01';
const folderIds_ = () => String(PropertiesService.getScriptProperties().getProperty('DAILY_FOLDER_ID') || '').split(/[\s,，]+/).filter(Boolean);
const daysIn_ = ym => new Date(Date.UTC(+ym.slice(0, 4), +ym.slice(5, 7), 0)).getUTCDate();
const nextYm_ = ym => { let y = +ym.slice(0, 4), m = +ym.slice(5, 7) + 1; if (m > 12) { m = 1; y++; } return y + '-' + ('0' + m).slice(-2); };
const endOfNextMonth_ = d => { const ym = nextYm_(d.slice(0, 7)); return ym + '-' + ('0' + daysIn_(ym)).slice(-2); };
/** 下個月的輪休表還在預排（1～14 號是小隊長的底稿，15 號起隊員自己排，月底封關），整個月都算 */
const isPre_ = (d, today) => d.slice(0, 7) === nextYm_(today.slice(0, 7));

/** 「21,27」「03,12,16,\n25」「21 林華聖」→ [21, 27]… */
function numList_(s) {
  const out = [];
  String(s == null ? '' : s).split(/[,，、\s]+/).forEach(seg => {
    const m = seg.match(/^0*(\d{1,2})(?!\d)/);
    if (m && +m[1] > 0 && out.indexOf(+m[1]) < 0) out.push(+m[1]);
  });
  return out;
}

/** 輪休表一格 → w 上班（空白、訓）、p 公假（公、公o、公.）、o 休（○、※、補、兵、育…） */
function leaveCode_(s) {
  s = String(s == null ? '' : s).replace(/\s+/g, '');
  if (!s || /^訓/.test(s)) return 'w';
  if (/^公/.test(s)) return 'p';
  return 'o';
}

/**
 * 解析輪休表一個月的分頁。只看日期欄（1 日到月底），超勤時數、金額欄不讀。
 * 回傳 { n: 天數, m: {番號: 'wwo…'（只收有填的人）}, s: [每天值宿番號], e: [[每天大夜番號]] }
 */
function parseLeave_(v) {
  let hr = -1, cols = [], noCol = 1;
  for (let r = 0; r < Math.min(v.length, 12) && hr < 0; r++) {
    for (let c = 0; c < v[r].length; c++) {
      if (String(v[r][c]).trim() !== '1') continue;
      const cs = [];
      for (let k = c; k < v[r].length && String(v[r][k]).trim() === String(cs.length + 1); k++) cs.push(k);
      if (cs.length >= 28) { hr = r; cols = cs.slice(0, 31); break; }
    }
  }
  const out = { n: cols.length, m: {}, s: [], e: [] };
  if (hr < 0) return out;
  for (let r = 0; r < Math.min(v.length, hr + 6); r++) {
    const c = v[r].slice(0, cols[0]).map(x => String(x).trim()).indexOf('番號');
    if (c >= 0) { noCol = c; break; }
  }
  const lab = row => (row || []).slice(0, cols[0]).map(x => String(x).replace(/\s+/g, '')).join('');
  let r = hr + 1;
  for (; r < v.length; r++) {
    const row = v[r], l = lab(row);
    if (/值宿人員|大夜人員|備註/.test(l)) break;
    const no = Number(String(row[noCol] == null ? '' : row[noCol]).trim());
    if (!(no >= 1 && no <= 99) || out.m[no]) continue;
    const cells = cols.map(c => String(row[c] == null ? '' : row[c]).trim());
    if (!cells.some(x => x)) continue; // 還沒填的人不算
    out.m[no] = cells.map(leaveCode_).join('');
  }
  for (let k = r; k < v.length; k++) {
    const l = lab(v[k]);
    if (/值宿人員/.test(l) && !out.s.length) out.s = cols.map(c => numList_(v[k][c])[0] || 0);
    if (/大夜人員/.test(l) && !out.e.length) {
      const below = v[k + 1] && !lab(v[k + 1]) ? v[k + 1] : [];
      out.e = cols.map(c => numList_(v[k][c]).concat(numList_(below[c])).filter((x, i, a) => a.indexOf(x) === i).slice(0, 4));
    }
  }
  return out;
}

/** 某番號第 i 天（0 起算）的代碼：w/p/o，值宿加 s、夜救加 e；沒填回傳 '' */
function codeAt_(lv, no, i) {
  const n = lv.s[i] === no ? 's' : (lv.e[i] || []).indexOf(no) >= 0 ? 'e' : '';
  if (n) return 'w' + n;
  return lv.m[no] ? lv.m[no][i] || '' : '';
}

/**
 * 找這個月份所屬年度的輪休表：LEAVE_SHEET_ID 可以放好幾份（逗號分開），依檔名的民國年（例：116年）選。
 * 檔名沒有民國年的，只在找不到對應年度時才用（只放一份時和以前一樣）。檔名年份快取 6 小時。
 */
function leaveBook_(ym) {
  const ids = String(PropertiesService.getScriptProperties().getProperty('LEAVE_SHEET_ID') || '').split(/[\s,，]+/).filter(Boolean);
  const cache = CacheService.getScriptCache(), want = +ym.slice(0, 4) - 1911;
  let spare = null;
  for (let i = 0; i < ids.length; i++) {
    const ck = 'lvy:' + ids[i];
    let yr = cache.get(ck), ss = null;
    if (yr === null) {
      try { ss = SpreadsheetApp.openById(ids[i]); } catch (e) { Logger.log('有一份輪休表打不開：' + e); continue; }
      yr = (ss.getName().match(/(\d{3})\s*年/) || [])[1] || '';
      cache.put(ck, yr, 21600);
    }
    if (yr && +yr === want) return ss || SpreadsheetApp.openById(ids[i]);
    if (!yr && !spare) spare = ids[i];
  }
  return spare ? SpreadsheetApp.openById(spare) : null;
}

/** 讀輪休表的「N月」分頁（快取 10 分鐘；fresh 時重讀）。檔名的民國年要對得上 */
function readLeave_(ym, fresh) {
  const cache = CacheService.getScriptCache(), key = 'lv1:' + ym;
  if (!fresh) { const hit = cache.get(key); if (hit) return JSON.parse(hit); }
  let out = { n: 0, m: {}, s: [], e: [] };
  const ss = ym >= newFrom_().slice(0, 7) ? leaveBook_(ym) : null;
  if (ss) {
    const sh = ss.getSheetByName(Number(ym.slice(5, 7)) + '月');
    if (sh) {
      const rows = sh.getLastRow(), cols = Math.min(sh.getLastColumn(), 40);
      if (rows && cols) out = parseLeave_(sh.getRange(1, 1, rows, cols).getDisplayValues());
    }
  }
  try { cache.put(key, JSON.stringify(out), CACHE_SECONDS); } catch (e) { /* 太大就不快取 */ }
  return out;
}

/** 這個番號在 f～t 的輪休表代碼 {日期: 代碼}；2027 以前、還沒填的不回傳 */
function leaveFor_(no, f, t) {
  const out = {}, from6 = newFrom_();
  if (t < from6) return out;
  let ym = (f > from6 ? f : from6).slice(0, 7);
  for (let k = 0; k < 14 && ym <= t.slice(0, 7); k++, ym = nextYm_(ym)) {
    const lv = readLeave_(ym);
    for (let i = 0; i < lv.n; i++) {
      const d = ym + '-' + ('0' + (i + 1)).slice(-2);
      if (d < f || d > t || d < from6) continue;
      const c = codeAt_(lv, no, i);
      if (c) out[d] = c;
    }
  }
  return out;
}

/** 這個番號在 f～t 勤務表和輪休表對不上的日子 {日期: 說明} */
function warnFor_(no, f, t) {
  const out = {}, all = PropertiesService.getScriptProperties().getProperties();
  Object.keys(all).forEach(k => {
    if (k.indexOf('mm:') !== 0) return;
    const d = k.slice(3);
    if (d < f || d > t) return;
    const m = JSON.parse(all[k]);
    if (m[no]) out[d] = m[no];
  });
  return out;
}

/** 一天的勤務表和輪休表比對：{番號: 說明}。勤務表還沒填人就不比 */
function dayMismatch_(lv, i, day) {
  const out = {};
  if (!day || !day.slots || !day.slots.some(s => s.a.some(l => (l || []).length))) return out;
  const on = {};
  day.slots.forEach(s => s.a.forEach(l => (l || []).forEach(n => { on[n] = 1; })));
  const night = day.slots.filter(s => Number(String(s.t).split('~')[0]) === 22)[0];
  const wc = day.cols.indexOf('值班'), ec = day.cols.indexOf('緊急救護');
  const inW = n => !!night && wc >= 0 && (night.a[wc] || []).indexOf(n) >= 0;
  const inE = n => !!night && ec >= 0 && (night.a[ec] || []).indexOf(n) >= 0;
  const sOk = lv.s[i] > 0, eOk = (lv.e[i] || []).length > 0;
  const nos = {};
  Object.keys(lv.m).forEach(n => { nos[n] = 1; });
  if (sOk) nos[lv.s[i]] = 1;
  (lv.e[i] || []).forEach(n => { nos[n] = 1; });
  Object.keys(nos).map(Number).forEach(no => {
    const c = codeAt_(lv, no, i), m = [];
    if (!c || c[0] === 'p') return;
    const work = c[0] === 'w';
    if (work && !on[no]) m.push('輪休表是上班，勤務表沒有排你');
    if (!work && on[no]) m.push('輪休表是休假，勤務表有排你');
    if (work && on[no] && night) {
      if (sOk && c[1] === 's' && !inW(no)) m.push('輪休表排你值宿，勤務表 22–06 值班不是你');
      if (sOk && c[1] !== 's' && inW(no)) m.push('勤務表 22–06 值班是你，輪休表沒排你值宿');
      if (eOk && c[1] === 'e' && !inE(no)) m.push('輪休表排你夜救，勤務表 22–06 緊急救護沒有你');
      if (eOk && c[1] !== 'e' && inE(no)) m.push('勤務表 22–06 緊急救護有你，輪休表沒排你夜救');
    }
    if (m.length) out[no] = m.join('；');
  });
  return out;
}

/** 輪休表一個月 → 快照 {番號: 'w,ws,o,…'}（含只出現在值宿、大夜列的人） */
function leaveSnap_(lv) {
  const nos = {};
  Object.keys(lv.m).forEach(n => { nos[n] = 1; });
  lv.s.forEach(n => { if (n) nos[n] = 1; });
  lv.e.forEach(l => l.forEach(n => { nos[n] = 1; }));
  const out = {};
  Object.keys(nos).forEach(n => {
    const a = [];
    for (let i = 0; i < lv.n; i++) a.push(codeAt_(lv, Number(n), i));
    out[n] = a.join(',');
  });
  return out;
}

/** 兩份快照比對：{番號: [{d, p, s}]}。今天以前、預排中的日子、新填的人都不算 */
function leaveDiff_(prev, cur, ym, today) {
  const ch = {};
  Object.keys(cur).forEach(no => {
    if (!prev[no]) return;
    const a = prev[no].split(','), b = cur[no].split(',');
    b.forEach((c, i) => {
      const d = ym + '-' + ('0' + (i + 1)).slice(-2);
      if (d < today || isPre_(d, today) || !c || (a[i] || '') === c) return;
      (ch[no] = ch[no] || []).push({ d: d, p: a[i] || '', s: c });
    });
  });
  return ch;
}

const codeLabel_ = c => !c ? '空白' : c[1] === 's' ? '值宿' : c[1] === 'e' ? '夜救' : c[0] === 'w' ? '上班' : c[0] === 'p' ? '公假' : '休';
const dayList_ = ds => ds.slice(0, 3).map(shortDay_).join('、') + (ds.length > 3 ? ' 等 ' + ds.length + ' 天' : '');

function leavePushText_(list) {
  const title = '🚒 中山分隊｜輪休表異動', url = './#' + list[0].d;
  if (list.length > 1) return { title: title, url: url, body: '🗓 ' + dayList_(list.map(x => x.d)) + ' 輪休表改了，點我看 👀' };
  const x = list[0];
  return { title: title, url: url, body: '🗓 ' + dayLabel_(x.d) + '輪休表改了：' + codeLabel_(x.p) + ' → ' + codeLabel_(x.s) };
}
function warnPushText_(ds) {
  return { title: '🚒 中山分隊｜勤務提醒', url: './#' + ds[0], body: '⚠️ ' + (ds.length > 1 ? dayList_(ds) + ' ' : dayLabel_(ds[0])) + '勤務表和輪休表對不上，點我看' };
}
/** 前一晚 20:00 提醒：code 是明天的代碼，segs 是明天勤務表上他的時段 */
function remindText_(d, code, segs, hasTable) {
  let body = '🌙 明天 ' + dayLabel_(d) + '上班';
  if (segs) body += '｜第一班 ' + segs.split('、')[0];
  else body += hasTable ? '｜勤務表上沒有你的時段' : '｜勤務表還沒出來';
  const n = code[1] === 's' ? '值宿' : code[1] === 'e' ? '夜救' : /值宿/.test(segs) ? '值宿' : /夜救/.test(segs) ? '夜救' : '';
  if (n) body += '｜晚上' + n;
  return { title: '🚒 中山分隊｜明日勤務提醒', body: body, url: './#' + d };
}

/* ---------- 每日勤務分配表 xlsx ---------- */

/** 「勤務日期:115/12/17」「勤務日期：2027/1/8」→ 2026-12-17 */
function dateFromText_(s) {
  const m = String(s || '').match(/勤務日期\s*[:：]?\s*(\d{2,4})\s*[\/\-.年]\s*(\d{1,2})\s*[\/\-.月]\s*(\d{1,2})/);
  if (!m) return '';
  const y = +m[1] < 1911 ? +m[1] + 1911 : +m[1];
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}
/** 檔名「1151217_…」「[20261130] …」→ 日期 */
function dateFromName_(name) {
  name = String(name || '');
  let m = name.match(/(?:^|\D)(20\d{2})[\-_.]?(\d{2})[\-_.]?(\d{2})(?!\d)/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = name.match(/(?:^|\D)(1\d{2})[\-_.]?(\d{2})[\-_.]?(\d{2})(?!\d)/);
  if (m) return (+m[1] + 1911) + '-' + m[2] + '-' + m[3];
  return '';
}

/** 勤務分配表的列 → { date, day: {cols, slots, leave}, names } */
function parseDailyRows_(rows) {
  let date = '', cols = null;
  const slots = [], leave = {};
  rows.forEach(cells => {
    if (!cells.length) return;
    if (!date) cells.forEach(x => { if (!date) date = dateFromText_(x.v); });
    const first = cells[0].v.replace(/\s+/g, '');
    if (!cols && /^時段/.test(first)) { cols = cells.slice(1).map(x => ({ c: x.c, l: x.v.replace(/\s+/g, '') })); return; }
    const tm = cols && first.match(/^(\d{1,2})(?::\d{2})?[～~\-–](\d{1,2})(?::\d{2})?$/);
    if (tm) {
      const at = {};
      cells.forEach(x => { at[x.c] = x.v; });
      slots.push({ t: Number(tm[1]) + '~' + Number(tm[2]), a: cols.map(o => numList_(at[o.c])) });
      return;
    }
    if (first === '輪休' || first === '其他假別') {
      let lab = first;
      cells.slice(1).forEach(x => {
        if (/\d/.test(x.v)) { const n = numList_(x.v); if (n.length) leave[lab] = (leave[lab] || []).concat(n); }
        else lab = x.v.replace(/\s+/g, '');
      });
    }
  });
  const r = dailyNotesRows_(rows);
  return { date: date, day: cols && slots.length ? { cols: cols.map(o => o.l), slots: slots, leave: leave } : null, names: r.names };
}

/** 列出勤務表資料夾（含子資料夾）最近 70 天改過的 xlsx */
function listDailyFiles_() {
  const since = Utilities.formatDate(new Date(Date.now() - 70 * 864e5), 'UTC', "yyyy-MM-dd'T'HH:mm:ss");
  const out = [], seen = {};
  let ok = false;
  const walk = (folder, depth) => {
    const it = folder.searchFiles("modifiedDate > '" + since + "' and trashed = false");
    while (it.hasNext()) {
      const f = it.next();
      if (!seen[f.getId()] && /\.xlsx$/i.test(f.getName())) { seen[f.getId()] = 1; out.push(f); }
    }
    if (depth < 3) { const sub = folder.getFolders(); while (sub.hasNext()) walk(sub.next(), depth + 1); }
  };
  folderIds_().forEach(id => {
    try { walk(DriveApp.getFolderById(id), 0); ok = true; } catch (e) { Logger.log('有一個勤務表資料夾讀不到：' + e); }
  });
  return { files: out, ok: ok };
}

/** 只重讀有改過的檔案，更新每天的勤務表（指令碼屬性 day:日期）。回傳有更新的日期 */
function refreshFolders_() {
  const pr = PropertiesService.getScriptProperties(), all = pr.getProperties();
  const lst = listDailyFiles_();
  if (!lst.ok) return [];
  const seen = {}, best = {}, parsed = {}, put = {};
  const parse = f => { try { return parseDailyRows_(xlsxRows_(f.getBlob())); } catch (e) { Logger.log('讀不到 ' + f.getName() + '：' + e); return null; } };
  lst.files.forEach(f => {
    const id = f.getId(), u = f.getLastUpdated().getTime();
    let rec = all['f:' + id] ? JSON.parse(all['f:' + id]) : null;
    if (!rec || rec.u !== u) {
      const p = parse(f);
      rec = { u: u, d: (p && p.date) || dateFromName_(f.getName()) };
      if (p) parsed[id] = p;
      put['f:' + id] = JSON.stringify(rec);
    }
    seen[id] = 1;
    if (rec.d && (!best[rec.d] || u > best[rec.d].u)) best[rec.d] = { id: id, u: u, f: f };
  });
  const changed = [];
  Object.keys(best).forEach(d => {
    const b = best[d], old = all['day:' + d] ? JSON.parse(all['day:' + d]) : null;
    if (old && old.f === b.id && old.u === b.u) return;
    const p = parsed[b.id] || parse(b.f);
    if (!p || !p.day) return;
    put['day:' + d] = JSON.stringify({ f: b.id, u: b.u, cols: p.day.cols, slots: p.day.slots, leave: p.day.leave, names: p.names });
    changed.push(d);
  });
  if (Object.keys(put).length) pr.setProperties(put, false);
  Object.keys(all).forEach(k => {
    if (k.indexOf('f:') === 0 && !seen[k.slice(2)]) pr.deleteProperty(k);
    if (k.indexOf('day:') === 0 && !best[k.slice(4)]) pr.deleteProperty(k);
  });
  return changed.sort();
}

/** 指令碼屬性裡每天的勤務表 {日期: {cols, slots, leave, names}} */
function dayProps_() {
  const all = PropertiesService.getScriptProperties().getProperties(), out = {};
  Object.keys(all).forEach(k => { if (k.indexOf('day:') === 0) out[k.slice(4)] = JSON.parse(all[k]); });
  return out;
}

/** 每天 20:00 由觸發條件執行：提醒明天上班的人 */
function eveningRemind() {
  const tz = 'Asia/Taipei';
  const tmr = Utilities.formatDate(new Date(Date.now() + 864e5), tz, 'yyyy-MM-dd');
  const days = getDays_(tmr, tmr, null);
  const day = days[tmr] && days[tmr].slots.some(s => s.a.some(l => (l || []).length)) ? days[tmr] : null;
  const sum = day ? summarize_(day) : {};
  const lv = tmr >= newFrom_() ? readLeave_(tmr.slice(0, 7), true) : null;
  const i = +tmr.slice(8, 10) - 1;
  const all = PropertiesService.getScriptProperties().getProperties();
  const msgs = [];
  Object.keys(all).forEach(k => {
    if (k.indexOf('sub:') !== 0) return;
    const sub = JSON.parse(all[k]);
    let code = lv ? codeAt_(lv, sub.no, i) : '';
    if (!code && sum[sub.no]) code = 'w';
    if (code[0] !== 'w') return;
    msgs.push({ key: k, tk: sub.tk, no: sub.no, kind: '明日提醒', msg: remindText_(tmr, code, sum[sub.no] || '', !!day) });
  });
  const nSub = Object.keys(all).filter(k => k.indexOf('sub:') === 0).length;
  Logger.log(tmr + ' 明日提醒：已登記 ' + nSub + ' 台，明天上班 ' + msgs.map(x => x.no).join(', ') + '；發出 ' + sendPush_(msgs) + ' 則');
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
/** 每支手機的通知收件匣：和登記同一個代碼，登記被刪掉也留著，網站才看得到「雲端有發、但登記遺失」 */
const inboxKey_ = k => 'ib:' + String(k).slice(4);
const INBOX_MAX = 15;

/** 網站鈴鐺：{reg: 雲端還有沒有這支手機的登記, no: 登記的番號, items: [{t, title, body, url, ok, c}]}，新的在前 */
function inbox_(tk) {
  tk = String(tk || '');
  if (!/^[\w:\-]{20,500}$/.test(tk)) return { reg: false, no: null, items: [] };
  const pr = PropertiesService.getScriptProperties(), k = subKey_(tk);
  const sub = pr.getProperty(k), box = pr.getProperty(inboxKey_(k));
  let items = [];
  try { items = box ? JSON.parse(box) : []; } catch (e) { items = []; }
  return { reg: !!sub, no: sub ? JSON.parse(sub).no : null, items: items };
}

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

/* ---------- 手機使用紀錄 ---------- */
const DEV_SHEET = '手機', DEV_LOG = '番號紀錄';
const DEV_HEAD = ['手機代碼', '第一次使用', '最後使用', '使用天數', '目前番號', '換番號紀錄', '手機', '開啟方式', '通知', '網站版本'];
const LOG_HEAD = ['時間', '手機代碼', '原本番號', '改成番號', '手機'];
/** 只留安全的字，開頭不能是 = + - @（避免被當成公式） */
function devClean_(s, n) {
  return String(s || '').replace(/[^\w .\-()\/\u4e00-\u9fff]/g, '').replace(/^[=+\-@\s]+/, '').slice(0, n || 40).trim();
}
/** 打開紀錄試算表；沒有就建一份放在維護者的雲端硬碟（有「中山分隊勤務月曆」資料夾就放進去） */
function devBook_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('DEVICE_SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { /* 被刪掉了就重建 */ } }
  const ss = SpreadsheetApp.create('中山分隊勤務月曆｜手機使用紀錄');
  ss.setSpreadsheetTimeZone('Asia/Taipei');
  const a = ss.getSheets()[0].setName(DEV_SHEET), b = ss.insertSheet(DEV_LOG);
  [[a, DEV_HEAD], [b, LOG_HEAD]].forEach(x => {
    x[0].getRange(1, 1, x[0].getMaxRows(), x[1].length).setNumberFormat('@');
    x[0].getRange(1, 1, 1, x[1].length).setValues([x[1]]).setFontWeight('bold');
    x[0].setFrozenRows(1);
  });
  a.getRange(1, 4, a.getMaxRows(), 1).setNumberFormat('0');
  props.setProperty('DEVICE_SHEET_ID', ss.getId());
  try {
    const it = DriveApp.getRootFolder().getFoldersByName('中山分隊勤務月曆');
    if (it.hasNext()) DriveApp.getFileById(ss.getId()).moveTo(it.next());
  } catch (e) { Logger.log('紀錄試算表沒搬進資料夾：' + e); }
  return ss;
}
/** ?seen=手機代碼&no=番號&pf=手機&how=開啟方式&nt=通知&ver=網站版本 → 更新「手機」分頁；番號有變記一筆到「番號紀錄」 */
function seen_(p) {
  const dev = String(p.seen || '');
  if (!/^[A-Za-z0-9]{12,40}$/.test(dev)) return false;
  const n0 = Number(p.no), no = n0 >= 1 && n0 <= 99 ? String(n0) : '還沒選';
  const pf = devClean_(p.pf, 60), how = devClean_(p.how, 10), nt = devClean_(p.nt, 4), ver = devClean_(p.ver, 10);
  const lock = LockService.getUserLock(); // 不用 ScriptLock，免得和每 15 分鐘的比對互相等
  if (!lock.tryLock(10000)) return false;
  try {
    const ss = devBook_();
    const sh = ss.getSheetByName(DEV_SHEET), lg = ss.getSheetByName(DEV_LOG);
    const now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm');
    const mark = now.slice(0, 10).replace(/-/g, '/') + ' ' + (no === '還沒選' ? '取消番號' : no + ' 番');
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => r[0]) : [];
    const i = ids.indexOf(dev);
    if (i < 0) {
      sh.appendRow([dev, now, now, 1, no, no === '還沒選' ? '' : mark, pf, how, nt, ver]);
      if (no !== '還沒選' && lg) lg.appendRow([now, dev, '（第一次使用）', no, pf]);
      return true;
    }
    const row = i + 2, cur = sh.getRange(row, 1, 1, DEV_HEAD.length).getDisplayValues()[0];
    let days = Number(cur[3]) || 1, hist = cur[5];
    if (cur[2].slice(0, 10) !== now.slice(0, 10)) days++;
    if (cur[4] !== no) {
      hist = (hist ? hist + '；' : '') + mark;
      if (lg) lg.appendRow([now, dev, cur[4] || '還沒選', no, pf || cur[6]]);
    }
    sh.getRange(row, 3, 1, 8).setValues([[now, days, no, hist, pf || cur[6], how || cur[7], nt || cur[8], ver || cur[9]]]);
    return true;
  } finally {
    lock.releaseLock();
  }
}
/** 在編輯器執行一次：建立（或找到）手機使用紀錄試算表，印出網址 */
function setupDeviceLog() {
  const ss = devBook_();
  const n = Math.max(0, ss.getSheetByName(DEV_SHEET).getLastRow() - 1);
  Logger.log('手機使用紀錄：' + ss.getUrl() + '（目前 ' + n + ' 支手機）');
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
      const last = segs.filter(g => g.l === x.l && g.b % 24 === x.a % 24)[0]; // 23~24 接 0~1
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
      if ((prev || {})[no] !== cur[no] && !(prev && sameSlots_((prev || {})[no], cur[no]))) (changes[no] = changes[no] || []).push({ d: d, s: cur[no] || '', p: (prev || {})[no] || '', first: !prev });
    });
  });
  return { put: put, changes: changes };
}

/** 時段順序：08 起每小時到隔天 08（勤務表可能是 22~6、6~8 兩格，也可能每小時一格） */
const SLOT_ORDER_ = [8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 0, 1, 2, 3, 4, 5, 6, 7];
/** 「08–10 緊急救護、22–06 夜救」→ {每個小時: 勤務} */
function slotMap_(s) {
  const m = {};
  String(s || '').split('、').forEach(seg => {
    const r = seg.match(/^(\d+)–(\d+) (.+)$/);
    if (!r) return;
    const b = +r[2] % 24;
    let h = +r[1] % 24, k = 0;
    do { m[h] = r[3]; h = (h + 1) % 24; k++; } while (h !== b && k < 24);
  });
  return m;
}
/** 兩份摘要每個小時的勤務都一樣（只是寫法不同，例如 22–24、00–08 和 22–08）就不算變動 */
function sameSlots_(p, s) {
  if (!p || !s) return !p && !s;
  const a = slotMap_(p), b = slotMap_(s);
  return SLOT_ORDER_.every(h => (a[h] || '') === (b[h] || ''));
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
    const ym2 = y + '-' + ('0' + m).slice(-2), from6 = newFrom_();
    const sh = SpreadsheetApp.openById(prop_('SHEET_ID'));
    const days = {};
    [ym, ym2].forEach(k => {
      const tab = sh.getSheetByName(TAB(k));
      if (tab) Object.assign(days, parseMonth(tab.getDataRange().getDisplayValues()));
    });
    if (folderIds_().length) { try { refreshFolders_(); } catch (e) { Logger.log('勤務表資料夾更新失敗：' + e); } }
    overlayFolder_(days, today, ym2 + '-31', null);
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
    // 登記已經不在、最後一則超過 30 天的收件匣刪掉
    const ibOld = new Date(now.getTime() - 30 * 864e5).toISOString();
    Object.keys(all).forEach(k => {
      if (k.indexOf('ib:') !== 0 || all['sub:' + k.slice(3)]) return;
      let last = '';
      try { last = (JSON.parse(all[k])[0] || {}).t || ''; } catch (e) { /* 壞掉的直接刪 */ }
      if (last < ibOld) pr.deleteProperty(k);
    });

    // 2027 起：輪休表有沒有改、勤務表和輪休表對不對得上
    const lvCh = {}, warnCh = {};
    const lvs = {};
    if (pr.getProperty('LEAVE_SHEET_ID')) [ym, ym2].forEach(k => { if (k >= from6.slice(0, 7)) lvs[k] = readLeave_(k, true); });
    Object.keys(lvs).forEach(k => {
      const cur = JSON.stringify(leaveSnap_(lvs[k])), old = all['lvs:' + k];
      if (old && old !== cur) {
        const ch = leaveDiff_(JSON.parse(old), JSON.parse(cur), k, today);
        Object.keys(ch).forEach(no => { lvCh[no] = (lvCh[no] || []).concat(ch[no]); });
      }
      if (old !== cur) pr.setProperty('lvs:' + k, cur);
    });
    Object.keys(all).forEach(k => { if (k.indexOf('lvs:') === 0 && k.slice(4) < ym) pr.deleteProperty(k); });
    const mmNow = {};
    Object.keys(days).filter(d => d >= today && d >= from6).forEach(d => {
      const lv = lvs[d.slice(0, 7)];
      if (!lv || !lv.n) return;
      const mm = dayMismatch_(lv, +d.slice(8, 10) - 1, days[d]);
      if (Object.keys(mm).length) mmNow[d] = mm;
    });
    Object.keys(mmNow).forEach(d => {
      const old = all['mm:' + d] ? JSON.parse(all['mm:' + d]) : {};
      Object.keys(mmNow[d]).forEach(no => { if (old[no] !== mmNow[d][no]) (warnCh[no] = warnCh[no] || []).push(d); });
      const v = JSON.stringify(mmNow[d]);
      if (all['mm:' + d] !== v) pr.setProperty('mm:' + d, v);
    });
    Object.keys(all).forEach(k => { if (k.indexOf('mm:') === 0 && !mmNow[k.slice(3)]) pr.deleteProperty(k); });
    const v6First = !all.v6Init;
    if (v6First) pr.setProperty('v6Init', today);

    if (first) { pr.setProperty('snapInit', today); Logger.log('第一次執行，只記下目前的勤務表，不發通知'); return; }
    const msgs = [];
    Object.keys(all).forEach(k => {
      if (k.indexOf('sub:') !== 0) return;
      const sub = JSON.parse(all[k]);
      const list = r.changes[sub.no];
      if (list) msgs.push({ key: k, tk: sub.tk, no: sub.no, kind: '勤務表變動', msg: pushText_(list) });
      if (v6First) return;
      if (lvCh[sub.no]) msgs.push({ key: k, tk: sub.tk, no: sub.no, kind: '輪休表變動', msg: leavePushText_(lvCh[sub.no]) });
      if (warnCh[sub.no]) msgs.push({ key: k, tk: sub.tk, no: sub.no, kind: '對不上', msg: warnPushText_(warnCh[sub.no].sort()) });
    });
    if (msgs.length) Logger.log('勤務表有變動 ' + Object.keys(r.changes).join(', ') + '｜輪休表有變動 ' + Object.keys(lvCh).join(', ') + '｜對不上 ' + Object.keys(warnCh).join(', ') + '；發出 ' + sendPush_(msgs) + ' 則通知');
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
  const when = Utilities.formatDate(new Date(), 'Asia/Taipei', 'MM-dd HH:mm');
  const log = [];
  let ok = 0;
  res.forEach((r, i) => {
    const c = r.getResponseCode(), t = r.getContentText(), x = msgs[i];
    const who = (x.no ? x.no + ' 番' : '') + (x.kind ? ' ' + x.kind : '');
    if (c === 200) { ok++; log.push(when + ' ' + who + ' 成功'); return; }
    const gone = c === 404 || /UNREGISTERED|registration token/i.test(t);
    Logger.log('通知失敗 ' + who + ' ' + c + (gone ? '（手機的通知已失效，刪掉登記）' : '') + '：' + t.slice(0, 300));
    log.push(when + ' ' + who + ' 失敗 ' + c + (gone ? ' 已刪登記' : ''));
    if (gone) pr.deleteProperty(x.key);
  });
  try {
    const old = String(pr.getProperty('pushLog') || '').split('\n').filter(Boolean);
    pr.setProperty('pushLog', log.concat(old).slice(0, 40).join('\n'));
  } catch (e) { /* 紀錄寫不進去不影響發送 */ }
  try {
    const now = new Date().toISOString(), boxes = {};
    msgs.forEach((x, i) => {
      if (!x.key) return;
      const bk = inboxKey_(x.key), c = res[i].getResponseCode();
      if (!boxes[bk]) { try { boxes[bk] = JSON.parse(pr.getProperty(bk) || '[]'); } catch (e) { boxes[bk] = []; } }
      boxes[bk].unshift({ t: now, title: String(x.msg.title || '').slice(0, 40), body: String(x.msg.body || '').slice(0, 100), url: String(x.msg.url || './'), ok: c === 200, c: c });
    });
    const put = {};
    Object.keys(boxes).forEach(bk => { put[bk] = JSON.stringify(boxes[bk].slice(0, INBOX_MAX)); });
    if (Object.keys(put).length) pr.setProperties(put, false);
  } catch (e) { Logger.log('通知收件匣寫不進去：' + e); }
  return ok;
}

/** 在編輯器執行一次：開啟每 15 分鐘檢查，並記下目前的勤務表 */
function setupPush() {
  ScriptApp.getProjectTriggers().forEach(t => { if (['checkChanges', 'eveningRemind'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('checkChanges').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('eveningRemind').timeBased().atHour(20).nearMinute(0).everyDays(1).inTimezone('Asia/Taipei').create();
  if (!pushCfg_()) Logger.log('注意：FIREBASE_CONFIG、FIREBASE_VAPID、FIREBASE_SA 還沒設好');
  fcmAuth_();
  checkChanges();
  Logger.log('已開啟每 15 分鐘檢查、每天 20:00 明日提醒；Firebase 金鑰可以用');
}

/** 在編輯器執行：發一則測試通知給所有已開啟通知的裝置 */
function testPush() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const msgs = Object.keys(all).filter(k => k.indexOf('sub:') === 0).map(k => {
    const s = JSON.parse(all[k]);
    return { key: k, tk: s.tk, no: s.no, kind: '測試', msg: { title: '勤務月曆測試通知', body: s.no + ' 番，看到這則代表通知開好了', url: './' } };
  });
  Logger.log('已登記 ' + msgs.length + ' 台裝置（番號 ' + msgs.map(x => x.no).sort((a, b) => a - b).join(', ') + '），送出成功 ' + sendPush_(msgs) + ' 則');
}

/** 在編輯器執行：列出已登記通知的番號（登記時間）和最近的推播紀錄，不發通知 */
function pushStatus() {
  const pr = PropertiesService.getScriptProperties(), all = pr.getProperties();
  const subs = Object.keys(all).filter(k => k.indexOf('sub:') === 0).map(k => JSON.parse(all[k]))
    .sort((a, b) => a.no - b.no).map(s => s.no + ' 番（' + Utilities.formatDate(new Date(s.t), 'Asia/Taipei', 'MM-dd HH:mm') + ' 登記）');
  Logger.log('已登記 ' + subs.length + ' 台：' + subs.join('、'));
  const tr = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  Logger.log('觸發條件：' + (tr.length ? tr.join('、') : '沒有') + (tr.indexOf('eveningRemind') < 0 ? '（少了 eveningRemind，請執行 setupPush）' : ''));
  Logger.log('最近的推播紀錄：\n' + (all.pushLog || '（還沒有，v6.4 之後才開始記）'));
}

/** 在編輯器執行：檢查讀得到輪休表和勤務表資料夾（只印天數、人數，不印姓名） */
function test2027() {
  const ym = newFrom_().slice(0, 7);
  const lv = readLeave_(ym, true);
  Logger.log('輪休表 ' + ym + '：' + lv.n + ' 天，已填 ' + Object.keys(lv.m).length + ' 人；值宿列 ' + lv.s.filter(Boolean).length + ' 天有填、大夜列 ' + lv.e.filter(l => l.length).length + ' 天有填');
  const ch = refreshFolders_();
  const dp = dayProps_();
  Logger.log('勤務表資料夾：' + Object.keys(dp).length + ' 天（' + Object.keys(dp).sort().slice(0, 1).concat(Object.keys(dp).sort().slice(-1)).join(' 到 ') + '），這次更新 ' + ch.length + ' 天');
}

if (typeof module !== 'undefined') module.exports = { slotMap_: slotMap_, parseMonth: parseMonth, names_: names_, dailyNotes: dailyNotes, summarize_: summarize_, diffDays_: diffDays_, pushText_: pushText_, pushCfg_: pushCfg_, changeCount_: changeCount_, seen_: seen_, devClean_: devClean_ };
