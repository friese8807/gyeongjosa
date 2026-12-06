/**
 * 경조사 기록장 — 구글 시트 서버 (Apps Script)
 *
 * 쓰는 법
 *  1. 이 코드가 들어갈 구글 시트를 열고 [확장 프로그램 → Apps Script] 를 누른다.
 *  2. Code.gs 내용을 모두 지우고 이 파일 내용을 붙여 넣은 뒤 저장한다.
 *  3. [배포 → 새 배포 → 유형: 웹 앱] · 실행: 나 · 액세스: 모든 사용자 → 배포 → 권한 허용.
 *  4. 나온 …/exec 주소를 앱 [설정 → 구글 시트 백업] 에 붙여 넣는다.
 *  코드를 고친 뒤에는 [배포 관리 → 수정 → 새 버전] 으로 다시 배포해야 반영된다(주소는 그대로).
 *
 * 시트
 *  · 기록 : 한 줄에 경조사 한 건. 1행은 제목. 시트에서 직접 고쳐도 앱에 반영된다.
 *  · 항목 : 앱의 [항목 관리] 목록(누구의·종류·사이·금액 버튼·표시)을 JSON 으로 저장.
 */
const TZ = 'Asia/Seoul';
const CAL_ID = 'flgud9n3n59heibq2kimn7lgjo@group.calendar.google.com';   // 「개인할일」 캘린더
const HEAD = ['id', '날짜', '구분', '이름', '누구의', '종류', '금액', '나와의 사이', '표시', '연락처', '메모', '수정시각', '캘린더', '급여정리'];

/* 속도(2026-12, 올포오션과 같은 방법): Utilities.formatDate 는 부를 때마다 구글 서버를 거쳐 느리다(목록 수백 줄이면 수십 초).
   1990년 이후 한국 시각은 늘 UTC+9 라 계산으로 바로 만들고, 그 전(시트의 '시각만' 칸 = 1899-12-30)이나 처음 보는 형식은 Utilities 로 하고 결과를 기억한다 */
var kstF0_ = {};
function kstFmt_(d, f) {
  var t = (d instanceof Date ? d : new Date(d)).getTime();
  if (t > 6.3e11) {
    var z = new Date(t + 324e5), x = z.toISOString(), Y = x.slice(0, 4), M = x.slice(5, 7), D = x.slice(8, 10), h = x.slice(11, 13), m = x.slice(14, 16), s = x.slice(17, 19);
    switch (f) {
      case 'yyyy-MM-dd': return Y + '-' + M + '-' + D;
      case 'yyyyMMdd': return Y + M + D;
      case 'yyyyMMddHHmm': return Y + M + D + h + m;
      case 'yyyy-MM-dd HH:mm': return Y + '-' + M + '-' + D + ' ' + h + ':' + m;
      case 'yyyy-MM-dd HH:mm:ss': return Y + '-' + M + '-' + D + ' ' + h + ':' + m + ':' + s;
      case "yyyy-MM-dd'T'HH:mm": return Y + '-' + M + '-' + D + 'T' + h + ':' + m;
      case "yyyy-MM-dd'T'HH:mm:ss": return Y + '-' + M + '-' + D + 'T' + h + ':' + m + ':' + s;
      case 'MM/dd HH:mm': return M + '/' + D + ' ' + h + ':' + m;
      case 'MM-dd HH:mm': return M + '-' + D + ' ' + h + ':' + m;
      case 'HH:mm': return h + ':' + m;
      case 'HH:mm:ss': return h + ':' + m + ':' + s;
      case 'H': return String(+h);
      case 'u': return String(z.getUTCDay() || 7);
    }
  }
  var k = f + '|' + t;
  return kstF0_[k] || (kstF0_[k] = Utilities.formatDate(new Date(t), 'Asia/Seoul', f));
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) {}
  return out_(handle_(p));
}
/* 아이폰 홈 화면 앱에서 fetch 가 막힐 때 쓰는 JSONP: …/exec?callback=이름&p=JSON */
function doGet(e) {
  const cb = e.parameter.callback;
  let p = {};
  try { p = JSON.parse(e.parameter.p || '{}'); } catch (err) {}
  const res = cb ? handle_(p) : { ok: true, data: '경조사 기록장 서버가 동작하고 있어요.' };
  if (cb && /^[A-Za-z0-9_]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + JSON.stringify(res) + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return out_(res);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle_(p) {
  try {
    switch (p.action) {
      case 'load': return { ok: true, data: { recs: readAll_(), cats: readCats_() } };
      case 'save': return withLock_(() => saveOne_(p.rec, p.cal !== false, true));
      case 'del':  return withLock_(() => { delOne_(p.id); return true; });
      case 'bulk': return withLock_(() => { (p.recs || []).forEach(r => saveOne_(r, false)); return true; });
      case 'cats': return withLock_(() => { sheet_('항목').getRange('A1').setValue(JSON.stringify(p.cats || {})); return true; });
      default: return { ok: false, code: 'bad', message: '알 수 없는 요청이에요' };
    }
  } catch (err) {
    return { ok: false, code: 'error', message: '서버에서 처리하지 못했어요: ' + err.message };
  }
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return { ok: true, data: fn() }; } finally { lock.releaseLock(); }
}

/* ── 시트 ── */
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (name === '기록') { sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold'); sh.setFrozenRows(1); sh.getRange('B:B').setNumberFormat('@'); }   // 날짜를 글자로 두어 시간대 문제를 막는다
  }
  return sh;
}
const fmtDate_ = v => v instanceof Date ? kstFmt_(v, 'yyyy-MM-dd') : String(v || '').trim().replace(/[./]/g, '-');

function readAll_() {
  const sh = sheet_('기록'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const rows = sh.getRange(2, 1, n, HEAD.length).getValues();
  const recs = [];
  rows.forEach((r, i) => {
    if (!r[3]) return;                                   // 이름이 없는 줄은 건너뛴다
    if (!r[0]) { r[0] = 'r' + Date.now().toString(36) + i; sh.getRange(i + 2, 1).setValue(r[0]); }   // 시트에 직접 쓴 줄은 id 를 붙인다
    recs.push({
      id: String(r[0]), date: fmtDate_(r[1]), dir: /받/.test(r[2]) ? 'recv' : 'give', name: String(r[3]),
      who: String(r[4] || ''), type: String(r[5] || ''), amount: Number(String(r[6]).replace(/[^0-9]/g, '')) || 0,
      grp: String(r[7] || ''), tags: String(r[8] || '').split(/[\s,#]+/).filter(String), phone: String(r[9] || ''),
      memo: String(r[10] || ''), upd: r[11] instanceof Date ? r[11].getTime() : Number(r[11]) || 0,
    });
  });
  return recs;
}
function findRow_(sh, id) {
  const n = sh.getLastRow() - 1; if (n < 1) return 0;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
function saveOne_(r, cal, pay) {
  if (!r || !r.id || !r.name) throw new Error('이름이 없는 기록이에요');
  const sh = sheet_('기록'), row = findRow_(sh, r.id);
  if (sh.getRange(1, 14).getValue() !== '급여정리') sh.getRange(1, 14).setValue('급여정리').setFontWeight('bold');
  const oldEv = row ? String(sh.getRange(row, 13).getValue() || '') : '';
  const ev = cal ? syncEvent_(r, oldEv) : oldEv;
  const oldPay = row ? String(sh.getRange(row, 14).getValue() || '') : '';
  let payRes = { pay: '' };
  if (pay) { try { payRes = syncPay_(r, oldPay); } catch (e) { payRes = { pay: oldPay, payMsg: '급여정리에 넣지 못했어요: ' + e.message }; } }
  else payRes.pay = oldPay;
  const vals = [[r.id, r.date, r.dir === 'recv' ? '받음' : '보냄', r.name, r.who || '', r.type || '', Number(r.amount) || 0,
    r.grp || '', (r.tags || []).map(t => '#' + t).join(' '), r.phone ? "'" + r.phone : '', r.memo || '', new Date(), ev, payRes.pay]];
  if (row) sh.getRange(row, 1, 1, HEAD.length).setValues(vals);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, HEAD.length).setValues(vals);
  return payRes;
}
function delOne_(id) {
  const sh = sheet_('기록'), row = findRow_(sh, id);
  if (!row) return;
  const ev = String(sh.getRange(row, 13).getValue() || '');
  if (ev) { try { findEvent_(ev)?.deleteEvent(); } catch (e) {} }
  const pay = String(sh.getRange(row, 14).getValue() || '');
  if (pay) { try { payRemove_(pay); } catch (e) {} }
  sh.deleteRow(row);
}
function readCats_() {
  const v = sheet_('항목').getRange('A1').getValue();
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

/* ── 구글 캘린더 ── 오늘 이후 경조사는 「개인할일」 캘린더에 종일 일정 + 전날 오전 9시 알림 */
function cal_() { return CalendarApp.getCalendarById(CAL_ID) || CalendarApp.getCalendarsByName('개인할일')[0] || CalendarApp.getDefaultCalendar(); }
/* 예전에 기본 캘린더에 만든 일정도 찾아서 고치거나 지울 수 있게 두 곳을 다 본다 */
function findEvent_(id) {
  for (const c of [cal_(), CalendarApp.getDefaultCalendar()]) { try { const ev = c.getEventById(id); if (ev) return ev; } catch (e) {} }
  return null;
}
function syncEvent_(r, evId) {
  const today = kstFmt_(new Date(), 'yyyy-MM-dd');
  const calApp = cal_();
  let ev = evId ? findEvent_(evId) : null;
  if (ev && ev.getOriginalCalendarId() !== calApp.getId()) { try { ev.deleteEvent(); } catch (e) {} ev = null; }   // 다른 캘린더에 있던 일정은 지우고 새로 만든다
  if (r.date < today) return ev ? ev.getId() : '';
  const [y, m, d] = r.date.split('-').map(Number);
  const day = new Date(y, m - 1, d);
  const title = [r.type ? `[${r.type}]` : '[경조사]', r.name, r.who].filter(String).join(' ');
  const desc = [`${r.dir === 'recv' ? '받음' : '보냄'} ${Number(r.amount || 0).toLocaleString('ko-KR')}원`, r.phone, r.memo].filter(String).join('\n');
  if (ev) { ev.setTitle(title); ev.setAllDayDate(day); ev.setDescription(desc); }
  else { ev = calApp.createAllDayEvent(title, day, { description: desc }); }
  ev.removeAllReminders(); ev.addPopupReminder(900);   // 종일 일정 시작(자정) 15시간 전 = 전날 오전 9시
  return ev.getId();
}

/* ── 급여정리 시트 ── 보낸 경조사비를 그 달 열의 '경조사비' 칸(금액별 행)에 "이름 모친상" 처럼 적는다.
 *  행: E열 금액(200,000 / 100,000 / 50,000 / 30,000)과 같은 줄. 같은 칸에 여럿이면 ", " 로 잇는다.
 *  기록 시트 N열에 "열행|글" 을 남겨, 고치거나 지울 때 그 글만 빼고 다시 넣는다. 앱에서 [저장]한 건만(가져오기 제외). */
const PAY_ID = '16x3r_GgoBdFZlA7LDpUFBlR0CZSH7pONZCD84w-E5NQ', PAY_SHEET = '01.급여정리(202108~)';
function paySheet_() { const sh = SpreadsheetApp.openById(PAY_ID).getSheetByName(PAY_SHEET); if (!sh) throw new Error('급여정리 시트를 찾지 못했어요'); return sh; }
function payLabel_(r) {
  const who = r.who && r.who !== '본인' ? r.who : '';
  const what = r.type === '장례' ? (who || '본인') + '상' : [who, r.type || '경조사'].filter(String).join(' ');
  return (r.grp === '배우자 지인' ? '(배우자)' : '') + r.name + ' ' + what;
}
function payCell_(sh, date, amount) {
  const [y, m] = date.split('-').map(Number);
  const head = sh.getRange(3, 1, 2, sh.getLastColumn()).getDisplayValues();
  let year = 0, col = 0;
  for (let c = 0; c < head[0].length; c++) {
    const yy = head[0][c].match(/(\d{4})년/); if (yy) year = +yy[1];
    const mm = head[1][c].match(/^\s*(\d{1,2})月/);
    if (mm && year === y && +mm[1] === m) { col = c + 1; break; }
  }
  if (!col) return null;
  const lab = sh.getRange(1, 2, sh.getLastRow(), 4).getValues();          // B~E
  let start = lab.findIndex(v => String(v[0]).trim() === '경조사비');
  if (start < 0) throw new Error("'경조사비' 행이 없어요");
  for (let i = start; i < lab.length && (i === start || !String(lab[i][0]).trim()); i++) {
    if (Number(lab[i][3]) === Number(amount)) return sh.getRange(i + 1, col);
  }
  return null;
}
const payParts_ = v => String(v || '').split(/\s*,\s*/).filter(String);
function payRemove_(saved) {
  const [a1, label] = saved.split('|'); if (!a1 || !label) return;
  const cell = paySheet_().getRange(a1);
  cell.setValue(payParts_(cell.getValue()).filter(x => x !== label).join(', '));
}
function syncPay_(r, oldPay) {
  if (oldPay) payRemove_(oldPay);
  if (r.dir === 'recv' || !r.amount || !r.date) return { pay: '' };
  const cell = payCell_(paySheet_(), r.date, r.amount);
  if (!cell) return { pay: '', payMsg: '급여정리에 맞는 칸이 없어 넣지 않았어요(금액은 20만·10만·5만·3만 원만)' };
  const label = payLabel_(r), parts = payParts_(cell.getValue());
  if (!parts.includes(label)) cell.setValue(parts.concat(label).join(', '));
  return { pay: cell.getA1Notation() + '|' + label };
}

/* 처음 한 번 [실행]해 두면 권한 허용 창이 미리 떠서 배포가 수월하다 */
function setup() { sheet_('기록'); sheet_('항목'); Logger.log('일정 넣을 캘린더: ' + cal_().getName()); }
