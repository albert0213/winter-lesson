/**
 * 공대야구부 동계레슨 신청 – Google Apps Script 백엔드
 *
 * ▶ 운영 중 바꾸는 값(레슨일·정원·시간·취소마감·명단공개)은 전부 스프레드시트 '설정' 시트에서 고치세요.
 *   저장하는 즉시 반영되고, 재배포가 필요 없어요.
 * ▶ 이 코드(Code.gs)를 고쳤을 때만:
 *   ① 아래 CODE_VERSION 값을 바꾸고 ② 배포 → 배포 관리 → ✏️(편집) → 버전: '새 버전' → 배포
 *   ③ 시트 메뉴 [레슨 신청 관리 → 설정 점검]으로 반영됐는지 확인
 *   ('새 배포'를 누르면 주소가 바뀌어 사이트가 옛 서버를 계속 보게 되니 꼭 '배포 관리'로!)
 */
const CODE_VERSION = '1.1';   // index.html의 SERVER_VERSION과 같아야 해요

const CFG = '설정', REG = 'registrations';
const HEADER = ['신청시각', '레슨일', '이름', '비밀번호해시', '상태', '취소시각'];
const ACTIVE = '신청', CANCELLED = '취소';
const DAY = 864e5, WD = ['일', '월', '화', '수', '목', '금', '토'];
const DEFAULT_CFG = [
  ['항목', '값', '설명'],
  ['정원', '12', '회차당 최대 인원'],
  ['시작시각', '07:30', '레슨 시작 = 신청 마감 시각 (24시간, HH:mm)'],
  ['종료시각', '09:30', '레슨 끝나는 시각 (HH:mm)'],
  ['취소마감_며칠전', '1', '레슨 n일 전 0시에 취소 마감. 1 = 전날(토) 0시 = 금요일 밤 12시'],
  ['명단공개', '예', "'아니오'로 바꾸면 홍*동처럼 가려서 표시"],
  ['비번오류_허용횟수', '5', '이만큼 연속으로 틀리면 잠금'],
  ['잠금_분', '10', '잠금 시간(분)'],
  ['웹앱주소', '', '배포 후 .../exec 주소를 붙여 넣으면 [설정 점검]이 배포된 버전까지 확인해요'],
  ['레슨일', '2027-01-03', '한 줄에 하나씩 YYYY-MM-DD. 추가·삭제·순서 변경 자유 (기존 신청은 날짜로 연결돼서 안전)'],
  ['레슨일', '2027-01-10', ''],
  ['레슨일', '2027-01-17', ''],
  ['레슨일', '2027-01-24', ''],
  ['레슨일', '2027-01-31', ''],
  ['레슨일', '2027-02-14', ''],
  ['레슨일', '2027-02-21', ''],
  ['레슨일', '2027-02-28', ''],
];

/* ---------- 관리자 메뉴 ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('레슨 신청 관리')
    .addItem('처음 설정 (한 번만)', 'setup')
    .addItem('설정 점검', 'checkConfig')
    .addToUi();
}

/** 처음 한 번: '설정'·'registrations' 시트와 비밀 salt를 만들고 점검 결과를 보여 줍니다. 여러 번 눌러도 기존 데이터는 그대로예요. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(CFG)) {
    const sh = ss.insertSheet(CFG, 0);
    sh.getRange('A:C').setNumberFormat('@');   // 날짜·시간 자동 변환 방지
    sh.getRange(1, 1, DEFAULT_CFG.length, 3).setValues(DEFAULT_CFG);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 140); sh.setColumnWidth(3, 520);
  }
  if (!ss.getSheetByName(REG)) {
    const sh = ss.insertSheet(REG);
    sh.getRange('A:F').setNumberFormat('@');
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SALT')) props.setProperty('SALT', Utilities.getUuid());
  return checkConfig();
}

/** 설정 시트 검증 + 회차별 마감 시각 미리보기 + (웹앱주소가 있으면) 배포된 코드가 최신인지 확인 */
function checkConfig() {
  const lines = [];
  try {
    const c = readConfig_(), ss = sessions_(c);
    lines.push('✅ 설정 시트 정상');
    lines.push('정원 ' + c.capacity + '명 · ' + c.start + '–' + c.end + ' · 명단 ' + (c.showNames ? '공개' : '가림'));
    ss.forEach(s => lines.push(s.no + '회차 ' + md_(s.start) + ' ' + c.start + ' · 취소 ' + md_(s.cancelBy - 1) + ' 24:00까지'));
    const notSun = ss.filter(s => new Date(s.start + 9 * 36e5).getUTCDay() !== 0);
    if (notSun.length) lines.push('⚠️ 일요일이 아닌 레슨일: ' + notSun.map(s => md_(s.start)).join(', ') + ' (의도한 거면 무시)');
    if (!c.webAppUrl) {
      lines.push('ℹ️ 웹앱주소가 비어 있어 배포된 버전은 확인하지 않았어요.');
    } else {
      try {
        const res = UrlFetchApp.fetch(c.webAppUrl, { muteHttpExceptions: true, followRedirects: true });
        const r = JSON.parse(res.getContentText());
        if (r.version === CODE_VERSION) lines.push('✅ 배포된 웹 앱도 최신 코드(v' + CODE_VERSION + ')예요.');
        else lines.push('❌ 배포된 웹 앱은 v' + (r.version || '?') + ', 지금 코드는 v' + CODE_VERSION + '. 배포 → 배포 관리 → ✏️ → 버전: 새 버전 → 배포 하세요.');
        if (r.ok === false) lines.push('❌ 웹 앱 응답 오류: ' + r.message);
      } catch (e) {
        lines.push('❌ 웹앱주소에 접속하지 못했어요. 주소가 .../exec 로 끝나는지, 배포 액세스가 "모든 사용자"인지 확인하세요.');
      }
    }
  } catch (e) {
    lines.push('❌ ' + (e.message || e));
  }
  lines.push('', '※ 설정 시트 변경은 즉시 반영돼요(재배포 불필요). Code.gs를 고쳤을 때만 새 버전 배포가 필요해요.');
  const text = lines.join('\n');
  try { SpreadsheetApp.getUi().alert('설정 점검', text, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { Logger.log(text); }
  return text;
}

/* ---------- 웹 앱 ---------- */

function doGet() { return out_(handle_({ action: 'list' })); }
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, version: CODE_VERSION, message: '잘못된 요청이에요.' }); }
  return out_(handle_(req));
}

function handle_(req) {
  let res;
  try {
    switch (req.action) {
      case 'list': res = list_(); break;
      case 'mine': res = mine_(req); break;
      case 'register': res = withLock_(() => register_(req)); break;
      case 'cancel': res = withLock_(() => cancel_(req)); break;
      default: res = { ok: false, message: '알 수 없는 요청이에요.' };
    }
  } catch (err) {
    res = { ok: false, message: String(err && err.message || err) };
  }
  res.version = CODE_VERSION;
  return res;
}

function list_() {
  const c = readConfig_(), act = readRows_().filter(r => r.status === ACTIVE);
  return {
    ok: true, now: Date.now(), capacity: c.capacity,
    sessions: sessions_(c).map(s => {
      const names = act.filter(r => r.date === s.id).map(r => c.showNames ? r.name : mask_(r.name));
      return Object.assign({}, s, { count: names.length, names });
    }),
  };
}

function register_(req) {
  const c = readConfig_(), u = creds_(req), t = Date.now();
  checkLock_(c, u.n);
  const ss = sessions_(c), byId = {};
  ss.forEach(s => byId[s.id] = s);
  const ids = [...new Set((Array.isArray(req.sessionIds) ? req.sessionIds : []).map(String))].filter(id => byId[id]).sort();
  if (!ids.length) throw new Error('회차를 하나 이상 골라 주세요.');

  const act = readRows_().filter(r => r.status === ACTIVE);
  const h = hash_(u.n, u.pin), mine = act.filter(r => r.name === u.n);
  if (mine.length && mine[0].pinHash !== h) {
    throw new Error('이 이름으로 이미 신청한 내역이 있어요. 처음 신청할 때 쓴 비밀번호를 넣어 주세요. ' + failNote_(c, addFail_(c, u.n)));
  }
  clearFail_(u.n);

  const add = [], stamp = kstStamp_(t);
  const results = ids.map(id => {
    const s = byId[id];
    const cnt = act.filter(r => r.date === id).length;
    if (t >= s.start) return { id, ok: false, message: '신청 마감 (레슨 시작 시각 지남)' };
    if (mine.some(r => r.date === id)) return { id, ok: false, message: '이미 신청되어 있어요' };
    if (cnt >= c.capacity) return { id, ok: false, message: '정원이 다 찼어요' };
    add.push([stamp, id, u.n, h, ACTIVE, '']);
    return { id, ok: true, message: '신청 완료 (' + (cnt + 1) + '/' + c.capacity + ')' };
  });
  if (add.length) {
    const sh = sheet_(REG);
    sh.getRange(sh.getLastRow() + 1, 1, add.length, HEADER.length).setValues(add);
  }
  return { ok: true, name: u.n, results };
}

function mine_(req) {
  const c = readConfig_(), u = creds_(req);
  checkLock_(c, u.n);
  const rows = readRows_().filter(r => r.status === ACTIVE && r.name === u.n);
  if (!rows.length) return { ok: true, name: u.n, sessionIds: [] };
  if (rows[0].pinHash !== hash_(u.n, u.pin)) throw new Error('비밀번호가 맞지 않아요. ' + failNote_(c, addFail_(c, u.n)));
  clearFail_(u.n);
  return { ok: true, name: u.n, sessionIds: rows.map(r => r.date).sort() };
}

function cancel_(req) {
  const c = readConfig_(), u = creds_(req), t = Date.now();
  checkLock_(c, u.n);
  const id = String(req.sessionId || ''), s = sessions_(c).find(x => x.id === id);
  if (!s) throw new Error('잘못된 회차예요.');
  const row = readRows_().find(r => r.status === ACTIVE && r.name === u.n && r.date === id);
  if (!row) throw new Error('이 회차에 신청한 내역이 없어요.');
  if (row.pinHash !== hash_(u.n, u.pin)) throw new Error('비밀번호가 맞지 않아요. ' + failNote_(c, addFail_(c, u.n)));
  clearFail_(u.n);
  if (t >= s.cancelBy) throw new Error('취소 기한(' + md_(s.cancelBy - 1) + ' 24:00)이 지났어요. 못 오게 되면 운영진에게 직접 알려 주세요.');
  sheet_(REG).getRange(row.row, 5, 1, 2).setValues([[CANCELLED, kstStamp_(t)]]);
  return { ok: true, message: s.no + '회차 ' + md_(s.start) + ' 신청을 취소했어요.' };
}

/* ---------- 설정 읽기 ---------- */

function readConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(CFG);
  if (!sh) throw new Error('관리자: 시트 메뉴 [레슨 신청 관리 → 처음 설정]을 먼저 실행해 주세요.');
  const tz = ss.getSpreadsheetTimeZone(), raw = {}, dates = [], errs = [];
  sh.getDataRange().getValues().slice(1).forEach(r => {
    const k = String(r[0]).trim();
    if (!k) return;
    let v = r[1];
    if (isDate_(v)) v = Utilities.formatDate(v, tz, k === '레슨일' ? 'yyyy-MM-dd' : 'HH:mm');
    v = String(v).trim();
    if (k === '레슨일') { if (v) dates.push(v); } else raw[k] = v;
  });
  const num = (k, min) => {
    const n = Number(raw[k]);
    if (!Number.isInteger(n) || n < min) errs.push(k + ' 값이 이상해요(' + (raw[k] || '비어 있음') + ')');
    return n;
  };
  const time = k => {
    const v = raw[k] || '';
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(v)) errs.push(k + '는 07:30 같은 형식이어야 해요(' + (v || '비어 있음') + ')');
    return v;
  };
  const c = {
    capacity: num('정원', 1), start: time('시작시각'), end: time('종료시각'),
    cancelDays: num('취소마감_며칠전', 0), showNames: (raw['명단공개'] || '예') !== '아니오',
    maxFails: num('비번오류_허용횟수', 1), lockMin: num('잠금_분', 1),
    webAppUrl: raw['웹앱주소'] || '', dates: [],
  };
  if (c.start && c.end && c.end <= c.start) errs.push('종료시각이 시작시각보다 빨라요');
  const seen = {};
  dates.forEach(d => {
    const p = Date.parse(d + 'T00:00:00+09:00');   // 2/30처럼 넘어가는 날짜도 걸러내려고 되돌려 비교
    const ok = /^\d{4}-\d{2}-\d{2}$/.test(d) && !isNaN(p) && new Date(p + 9 * 36e5).toISOString().slice(0, 10) === d;
    if (!ok) errs.push('레슨일 "' + d + '" 형식 오류(예: 2027-01-03)');
    else if (seen[d]) errs.push('레슨일 ' + d + ' 중복');
    else { seen[d] = true; c.dates.push(d); }
  });
  if (!c.dates.length && !errs.length) errs.push('레슨일이 하나도 없어요');
  if (errs.length) throw new Error('관리자: 설정 시트를 확인해 주세요 – ' + errs.join(' / '));
  c.dates.sort();
  return c;
}

function sessions_(c) {
  return c.dates.map((d, i) => ({
    id: d, no: i + 1, date: d,
    start: Date.parse(d + 'T' + c.start + ':00+09:00'),
    end: Date.parse(d + 'T' + c.end + ':00+09:00'),
    cancelBy: Date.parse(d + 'T00:00:00+09:00') - c.cancelDays * DAY,
  }));
}

/* ---------- 도우미 ---------- */

function creds_(req) {
  const n = String(req.name || '').replace(/\s+/g, '');
  const pin = String(req.pin || '');
  if (!/^[가-힣a-zA-Z0-9()._·-]{2,20}$/.test(n)) throw new Error('이름은 2~20자 한글·영문·숫자로 입력해 주세요.');
  if (!/^\d{4}$/.test(pin)) throw new Error('비밀번호는 숫자 4자리예요.');
  return { n, pin };
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('관리자: 시트 메뉴 [레슨 신청 관리 → 처음 설정]을 먼저 실행해 주세요.');
  return sh;
}

function readRows_() {
  const sh = sheet_(REG), last = sh.getLastRow();
  if (last < 2) return [];
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, last - 1, HEADER.length).getValues().map((v, i) => ({
    row: i + 2,
    date: isDate_(v[1]) ? Utilities.formatDate(v[1], tz, 'yyyy-MM-dd') : String(v[1]).trim(),
    name: String(v[2]).trim(), pinHash: String(v[3]), status: String(v[4]).trim(),
  }));
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('신청이 몰리고 있어요. 잠시 후 다시 눌러 주세요.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function hash_(name, pin) {
  const salt = PropertiesService.getScriptProperties().getProperty('SALT') || '';
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + name + '|' + pin, Utilities.Charset.UTF_8);
  return bytes.map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function failKey_(n) { return 'fail_' + Utilities.base64EncodeWebSafe(n, Utilities.Charset.UTF_8); }
function checkLock_(c, n) {
  if (Number(CacheService.getScriptCache().get(failKey_(n)) || 0) >= c.maxFails)
    throw new Error('비밀번호를 ' + c.maxFails + '번 틀려서 ' + c.lockMin + '분 동안 잠겼어요. 잠시 후 다시 해 주세요.');
}
function addFail_(c, n) {
  const cache = CacheService.getScriptCache(), k = failKey_(n), v = Number(cache.get(k) || 0) + 1;
  cache.put(k, String(v), c.lockMin * 60);
  return v;
}
function clearFail_(n) { CacheService.getScriptCache().remove(failKey_(n)); }
function failNote_(c, f) { return '(' + f + '/' + c.maxFails + ')'; }

function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function md_(ms) { const d = new Date(ms + 9 * 36e5); return (d.getUTCMonth() + 1) + '/' + d.getUTCDate() + '(' + WD[d.getUTCDay()] + ')'; }
function mask_(n) { return n.length <= 2 ? n[0] + '*' : n[0] + '*'.repeat(n.length - 2) + n[n.length - 1]; }
function kstStamp_(t) { return Utilities.formatDate(new Date(t), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
