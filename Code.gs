/**
 * 글로벌 탐방 위치 인증 — Apps Script 백엔드
 * 1) 새 구글 시트 → 확장 프로그램 → Apps Script 에 이 코드를 붙여넣기
 * 2) 함수 목록에서 setup 실행 (권한 허용) → 실행 로그에 교사 PIN이 표시됨
 * 3) '학생명단' 탭에 학번 / 이름 / 생년월일(6자리, 예: 080315) 입력 — 학생은 학번+생년월일로 로그인
 * 4) 배포 → 새 배포 → 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → URL을 config.js에 붙여넣기
 * PIN 변경: 프로젝트 설정 → 스크립트 속성 TEACHER_PIN
 */
const TZ = 'Asia/Tokyo';
const SH_SCHEDULE = '일정';
const SH_REPORT = '보고';
const SH_ROSTER = '학생명단';
const SH_CHECK = '도착확인';     // 반별 도착 확인 페이지에서 선생님이 직접 체크한 기록
const SH_EXCLUDE = '잔류(제외)'; // 탐방에 가지 않는 학생: 로그인·친구 목록·미보고에서 빠짐
const REPORT_HEADERS = ['접수시각', 'ts', '학번', '이름', '일정ID', '일정명', '집합장소',
  '위도', '경도', '정확도(m)', '거리(m)', '판정', '메모', '사진ID', '썸네일', '동행'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);

  let s = ss.getSheetByName(SH_SCHEDULE) || ss.insertSheet(SH_SCHEDULE);
  if (s.getLastRow() === 0) {
    s.getRange('A:C').setNumberFormat('@');
    s.appendRow(['날짜', '시작', '종료', '일정명', '집합장소', '위도', '경도', '허용반경(m)']);
    // 예시 일정 — 실제 일정과 집합장소로 바꿔 주세요 (위도·경도는 구글 지도에서 장소를 길게 눌러 복사)
    [
      ['2026-12-08', '13:00', '16:00', '(예시) 오사카성', '오사카성 공원 입구', 34.6873, 135.5262, 200],
      ['2026-12-08', '17:00', '20:00', '(예시) 도톤보리 자유시간', '글리코 사인 앞', 34.6687, 135.5013, 150],
      ['2026-12-09', '09:00', '12:00', '(예시) 기요미즈데라', '기요미즈데라 니오몬', 34.9949, 135.7850, 200],
      ['2026-12-09', '13:30', '16:00', '(예시) 후시미 이나리', '후시미 이나리 정문', 34.9671, 135.7727, 200],
    ].forEach(r => s.appendRow(r));
    s.setFrozenRows(1);
  }

  let r = ss.getSheetByName(SH_REPORT) || ss.insertSheet(SH_REPORT);
  r.getRange('A:P').setNumberFormat('@');
  if (r.getLastRow() === 0) { r.appendRow(REPORT_HEADERS); r.setFrozenRows(1); }
  else r.getRange(1, 1, 1, REPORT_HEADERS.length).setValues([REPORT_HEADERS]);

  let st = ss.getSheetByName(SH_ROSTER) || ss.insertSheet(SH_ROSTER);
  st.getRange('A:E').setNumberFormat('@');
  if (st.getLastRow() === 0) { st.appendRow(['학번', '이름', '생년월일', '반(비우면 학번에서 자동)', '호차']); st.setFrozenRows(1); }
  else { if (!st.getRange('C1').getValue()) st.getRange('C1').setValue('생년월일'); if (!st.getRange('E1').getValue()) st.getRange('E1').setValue('호차'); }

  let ex = ss.getSheetByName(SH_EXCLUDE) || ss.insertSheet(SH_EXCLUDE);
  ex.getRange('A:C').setNumberFormat('@');
  if (ex.getLastRow() === 0) { ex.appendRow(['학번', '이름', '반(학번 모를 때)']); ex.setFrozenRows(1); }

  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder('글로벌탐방_인증샷').getId());
  if (!p.getProperty('TEACHER_PIN')) p.setProperty('TEACHER_PIN', String(Math.floor(100000 + Math.random() * 900000)));
  Logger.log('교사 PIN: %s  — 학생명단 탭에 학번/이름/생년월일(6자리)을 채워 주세요', p.getProperty('TEACHER_PIN'));
}

function doGet() {
  return json_({ ok: true, msg: '위치 인증 서버 작동 중', now: nowStr_() });
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    switch (b.action) {
      case 'login': return json_(Object.assign({ ok: true }, checkStudent_(b)));
      case 'schedule': {
        const me = checkStudent_(b);
        const mates = readRoster_().filter(s => s.sid !== me.sid).map(s => ({ sid: s.sid, name: s.name })); // 동행 선택용 (생년월일 제외)
        return json_(Object.assign({ ok: true, mates }, scheduleInfo_()));
      }
      case 'report': return json_(saveReport_(b, checkStudent_(b)));
      case 'admin': checkPin_(b); return json_(adminData_());
      case 'photo': checkPin_(b); return json_(photo_(b.id));
      case 'setCheck': checkPin_(b); return json_(setCheck_(b));
      case 'setChecks': checkPin_(b); return json_(setChecks_(b));
      default: throw new Error('알 수 없는 요청');
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- 요청 처리 ---------- */

function scheduleInfo_() {
  const list = readSchedule_();
  const now = nowStr_();
  const cur = pickCurrent_(list, now);
  return { now, schedule: list, currentId: cur ? cur.id : null };
}

function saveReport_(b, stu) {
  const sid = stu.sid, name = stu.name; // 이름은 명단 기준

  const list = readSchedule_();
  const now = nowStr_();
  const cur = pickCurrent_(list, now);
  const lat = num_(b.lat), lng = num_(b.lng), acc = num_(b.acc);

  let dist = '', verdict = '위치없음';
  if (cur && lat !== null && lng !== null) {
    dist = Math.round(haversine_(lat, lng, cur.lat, cur.lng));
    verdict = dist <= cur.radius ? '반경 안' : '반경 밖';
  }

  let photoId = '';
  if (b.photo) {
    const folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
    const fname = Utilities.formatDate(new Date(), TZ, 'MMdd_HHmmss') + '_' + sid + '_' + name + '.jpg';
    const blob = Utilities.newBlob(Utilities.base64Decode(b.photo), 'image/jpeg', fname);
    photoId = folder.createFile(blob).getId();
  }

  const row = [now + ':' + Utilities.formatDate(new Date(), TZ, 'ss'), String(Date.now()), sid, name,
    cur ? cur.id : '', cur ? cur.title : '', cur ? cur.place : '',
    lat === null ? '' : String(lat), lng === null ? '' : String(lng),
    acc === null ? '' : String(Math.round(acc)), String(dist), verdict,
    String(b.memo || '').slice(0, 300), photoId,
    photoId && /^[A-Za-z0-9+\/=]+$/.test(String(b.thumb || '')) ? String(b.thumb).slice(0, 30000) : ''];

  // 같이 있는 친구: 명단에 있는 학번만 "30301 김민준, 30302 이서연" 형태로 저장
  const roster = readRoster_();
  const withList = (Array.isArray(b.with) ? b.with : []).map(String).filter((v, i, a) => a.indexOf(v) === i && v !== sid)
    .map(id => roster.find(s => s.sid === id)).filter(Boolean).slice(0, 30).map(s => s.sid + ' ' + s.name).join(', ');
  row.push(withList);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { sheet_(SH_REPORT).appendRow(row); } finally { lock.releaseLock(); }

  return { ok: true, time: row[0], schedule: cur, distance: dist === '' ? null : dist, verdict };
}

function adminData_() {
  const info = scheduleInfo_();
  const rv = sheet_(SH_REPORT).getDataRange().getDisplayValues().slice(1);
  const reports = rv.filter(r => r[2]).map(r => ({
    time: r[0], ts: Number(r[1]), sid: r[2], name: r[3], scheduleId: normId_(r[4]), title: r[5], place: r[6],
    lat: num_(r[7]), lng: num_(r[8]), acc: num_(r[9]), distance: num_(r[10]), verdict: r[11],
    memo: r[12], photoId: r[13], with: r[15] || ''
  }));
  const roster = readRoster_().map(s => ({ sid: s.sid, name: s.name, cls: s.cls, bus: s.bus })); // 생년월일은 보내지 않음
  // 학생별 가장 최근 사진의 작은 썸네일만 보냄 (지도·목록 표시용)
  const thumbs = {};
  rv.forEach(r => { if (r[2] && r[14]) thumbs[r[2]] = r[14]; });
  return Object.assign({ ok: true, reports, roster, thumbs, checks: readChecks_() }, info);
}

function checkSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SH_CHECK);
  if (!sh) { sh = ss.insertSheet(SH_CHECK); sh.getRange('A:E').setNumberFormat('@'); sh.appendRow(['확인시각', 'ts', '일정ID', '학번', '도착']); sh.setFrozenRows(1); }
  return sh;
}

// 선생님이 도착 체크/해제 → 기록을 쌓고, 마지막 기록이 현재 상태
function setCheck_(b) {
  const sid = String(b.sid || '').trim(), sched = String(b.scheduleId || '').trim();
  if (!sid || !sched) throw new Error('학번과 일정이 필요해요');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { checkSheet_().appendRow([nowStr_() + ':' + Utilities.formatDate(new Date(), TZ, 'ss'), String(Date.now()), sched, sid, b.on ? '1' : '0']); }
  finally { lock.releaseLock(); }
  return { ok: true };
}

// 여러 명을 한 번에 저장 (빠르게 연속으로 눌러도 잠금이 겹치지 않게)
function setChecks_(b) {
  const items = (Array.isArray(b.items) ? b.items : []).filter(x => x && x.sid && x.scheduleId).slice(0, 300);
  if (!items.length) return { ok: true, time: '' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const t = nowStr_() + ':' + Utilities.formatDate(new Date(), TZ, 'ss'), ts = String(Date.now()), sh = checkSheet_();
    const rows = items.map(x => [t, ts, normId_(x.scheduleId), String(x.sid).trim(), x.on ? '1' : '0']);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
    return { ok: true, time: t };
  } finally { lock.releaseLock(); }
}

function readChecks_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CHECK);
  if (!sh) return [];
  const last = {};
  sh.getDataRange().getDisplayValues().slice(1).forEach(r => { if (r[2] && r[3]) last[normId_(r[2]) + '|' + r[3]] = { time: r[0], ts: Number(r[1]), scheduleId: normId_(r[2]), sid: r[3], on: r[4] === '1' }; });
  return Object.values(last);
}

function photo_(id) {
  if (!id) throw new Error('사진 없음');
  const blob = DriveApp.getFileById(id).getBlob();
  return { ok: true, mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

/* ---------- 도우미 ---------- */

function readSchedule_() {
  const v = sheet_(SH_SCHEDULE).getDataRange().getDisplayValues().slice(1);
  return v.filter(r => r[0] && r[1] && r[5] && r[6]).map(r => {
    const date = normDate_(r[0]), start = normTime_(r[1]);
    let end = normTime_(r[2] || r[1]);
    if (end < start && Number(end.slice(0, 2)) < 12) end = ('0' + (Number(end.slice(0, 2)) + 12)).slice(-2) + end.slice(2); // '4:00' → 16:00
    return {
      id: date + ' ' + start, date, start, end, title: r[3], place: r[4],
      lat: Number(r[5]), lng: Number(r[6]), radius: Number(r[7]) || 150
    };
  }).sort((a, b) => a.id < b.id ? -1 : a.id > b.id ? 1 : 0);
}

// 진행 중인 일정 → 없으면 다음 일정 → 없으면 마지막 일정
function pickCurrent_(list, now) {
  if (!list.length) return null;
  return list.find(x => x.id <= now && now <= x.date + ' ' + x.end)
    || list.find(x => x.id > now)
    || list[list.length - 1];
}

function normDate_(s) {
  const p = String(s).match(/\d+/g) || [];
  const y = p.length >= 3 ? p[0] : Utilities.formatDate(new Date(), TZ, 'yyyy');
  const m = p.length >= 3 ? p[1] : p[0], d = p.length >= 3 ? p[2] : p[1];
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}

function normTime_(s) {
  const m = String(s).match(/(\d{1,2}):(\d{2})/);
  if (!m) return '00:00';
  let h = Number(m[1]);
  if (/오후|PM/i.test(s) && h < 12) h += 12;
  if (/오전|AM/i.test(s) && h === 12) h = 0;
  return ('0' + h).slice(-2) + ':' + m[2];
}

function haversine_(a1, o1, a2, o2) {
  const R = 6371000, t = Math.PI / 180;
  const da = (a2 - a1) * t, dob = (o2 - o1) * t;
  const x = Math.sin(da / 2) ** 2 + Math.cos(a1 * t) * Math.cos(a2 * t) * Math.sin(dob / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(x));
}

function readRoster_() {
  const ex = readExclude_();
  return sheet_(SH_ROSTER).getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0]).map(r => ({ sid: String(r[0]).trim(), name: String(r[1]).trim(), birth: birth6_(r[2]), cls: String(r[3] || '').replace(/[^0-9A-Za-z가-힣]/g, '').replace(/반$/, ''), bus: String(r[4] || '').replace(/\D/g, '') }))
    .filter(s => !ex.some(e => e.sid ? e.sid === s.sid : (e.name === s.name && (!e.cls || e.cls === clsFromSid_(s)))));
}

// 잔류(제외) 탭: 학번이 있으면 학번으로, 없으면 이름(+반)으로 제외
function readExclude_() {
  const sh = sheet_(SH_EXCLUDE);
  if (!sh) return [];
  return sh.getDataRange().getDisplayValues().slice(1).filter(r => r[0] || r[1])
    .map(r => ({ sid: String(r[0]).trim(), name: String(r[1]).trim(), cls: String(r[2] || '').replace(/\D/g, '') }));
}

// 학번 → 반: 3113 → 1, 30315 → 3
function clsFromSid_(s) {
  if (s.cls) return String(Number(s.cls) || s.cls);
  const d = s.sid.replace(/\D/g, '');
  return d.length === 4 ? String(Number(d.slice(1, 2))) : d.length === 5 ? String(Number(d.slice(1, 3))) : '';
}

// 생년월일 → YYMMDD 6자리 (080315, 2008-03-15, 20080315, 2008. 3. 15 모두 허용)
function birth6_(v) {
  const s = String(v || '').trim();
  const p = s.match(/\d+/g) || [];
  if (p.length >= 3) return (p[0].slice(-2) + ('0' + p[1]).slice(-2) + ('0' + p[2]).slice(-2));
  const d = s.replace(/\D/g, '');
  return d.length === 8 ? d.slice(2) : d;
}

// 학번+생년월일 확인. 같은 학번으로 5번 틀리면 10분 잠금
function checkStudent_(b) {
  const sid = String(b.sid || '').trim(), birth = birth6_(b.birth);
  if (!sid || birth.length !== 6) throw new Error('학번과 생년월일 6자리를 입력해 주세요');
  const cache = CacheService.getScriptCache(), key = 'fail_' + sid;
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('너무 많이 틀렸어요. 10분 뒤에 다시 시도하거나 선생님께 말씀해 주세요');
  const stu = readRoster_().find(s => s.sid === sid);
  if (!stu || !stu.birth || stu.birth !== birth) {
    cache.put(key, String(fails + 1), 600);
    throw new Error('학번 또는 생년월일이 명단과 맞지 않아요');
  }
  return { sid: stu.sid, name: stu.name };
}

function checkPin_(b) {
  if (String(b.pin || '').trim() !== PropertiesService.getScriptProperties().getProperty('TEACHER_PIN'))
    throw new Error('교사 PIN이 맞지 않아요');
}

// 시트가 '2026-12-08 08:30'을 '2026-12-08 8:30'이나 날짜로 바꿔 놓아도 일정ID를 같은 모양으로 맞춤
function normId_(v) {
  const s0 = String(v || ''), bar = s0.lastIndexOf('|');
  if (bar >= 0) return s0.slice(0, bar + 1) + normId_(s0.slice(bar + 1)); // 'bus|2026-12-08 08:30' 같은 접두어 유지
  const s = s0, d = s.match(/\d+/g) || [];
  if (d.length < 5) return s;
  let h = Number(d[3]);
  if (/오후|PM/i.test(s) && h < 12) h += 12;
  if (/오전|AM/i.test(s) && h === 12) h = 0;
  const p = n => ('0' + n).slice(-2);
  return d[0] + '-' + p(d[1]) + '-' + p(d[2]) + ' ' + p(h) + ':' + p(d[4]);
}

function nowStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function num_(v) { const n = parseFloat(v); return isFinite(n) ? n : null; }
function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
