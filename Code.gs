/**
 * 글로벌 탐방 위치 인증 — Apps Script 백엔드
 * 1) 새 구글 시트 → 확장 프로그램 → Apps Script 에 이 코드를 붙여넣기
 * 2) 함수 목록에서 setup 실행 (권한 허용) → 실행 로그에 입장 코드·교사 PIN이 표시됨
 * 3) 배포 → 새 배포 → 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → URL을 config.js에 붙여넣기
 * 입장 코드·PIN 변경: 프로젝트 설정 → 스크립트 속성 TRIP_CODE / TEACHER_PIN
 */
const TZ = 'Asia/Tokyo';
const SH_SCHEDULE = '일정';
const SH_REPORT = '보고';
const SH_ROSTER = '학생명단';
const REPORT_HEADERS = ['접수시각', 'ts', '학번', '이름', '일정ID', '일정명', '집합장소',
  '위도', '경도', '정확도(m)', '거리(m)', '판정', '메모', '사진ID'];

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
  if (r.getLastRow() === 0) {
    r.getRange('A:N').setNumberFormat('@');
    r.appendRow(REPORT_HEADERS);
    r.setFrozenRows(1);
  }

  let st = ss.getSheetByName(SH_ROSTER) || ss.insertSheet(SH_ROSTER);
  if (st.getLastRow() === 0) {
    st.getRange('A:B').setNumberFormat('@');
    st.appendRow(['학번', '이름']);
    st.setFrozenRows(1);
  }

  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder('글로벌탐방_인증샷').getId());
  if (!p.getProperty('TRIP_CODE')) p.setProperty('TRIP_CODE', 'osaka2026');
  if (!p.getProperty('TEACHER_PIN')) p.setProperty('TEACHER_PIN', String(Math.floor(100000 + Math.random() * 900000)));
  Logger.log('학생 입장 코드: %s   /   교사 PIN: %s', p.getProperty('TRIP_CODE'), p.getProperty('TEACHER_PIN'));
}

function doGet() {
  return json_({ ok: true, msg: '위치 인증 서버 작동 중', now: nowStr_() });
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    switch (b.action) {
      case 'schedule': checkCode_(b); return json_(Object.assign({ ok: true }, scheduleInfo_()));
      case 'report': checkCode_(b); return json_(saveReport_(b));
      case 'admin': checkPin_(b); return json_(adminData_());
      case 'photo': checkPin_(b); return json_(photo_(b.id));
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

function saveReport_(b) {
  const sid = String(b.sid || '').trim();
  const name = String(b.name || '').trim();
  if (!sid || !name) throw new Error('학번과 이름을 입력해 주세요');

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
    String(b.memo || '').slice(0, 300), photoId];

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { sheet_(SH_REPORT).appendRow(row); } finally { lock.releaseLock(); }

  return { ok: true, time: row[0], schedule: cur, distance: dist === '' ? null : dist, verdict };
}

function adminData_() {
  const info = scheduleInfo_();
  const rv = sheet_(SH_REPORT).getDataRange().getDisplayValues().slice(1);
  const reports = rv.filter(r => r[2]).map(r => ({
    time: r[0], ts: Number(r[1]), sid: r[2], name: r[3], scheduleId: r[4], title: r[5], place: r[6],
    lat: num_(r[7]), lng: num_(r[8]), acc: num_(r[9]), distance: num_(r[10]), verdict: r[11],
    memo: r[12], photoId: r[13]
  }));
  const roster = sheet_(SH_ROSTER).getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0] || r[1]).map(r => ({ sid: String(r[0]).trim(), name: String(r[1]).trim() }));
  return Object.assign({ ok: true, reports, roster }, info);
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

function checkCode_(b) {
  if (String(b.code || '').trim() !== PropertiesService.getScriptProperties().getProperty('TRIP_CODE'))
    throw new Error('입장 코드가 맞지 않아요');
}

function checkPin_(b) {
  if (String(b.pin || '').trim() !== PropertiesService.getScriptProperties().getProperty('TEACHER_PIN'))
    throw new Error('교사 PIN이 맞지 않아요');
}

function nowStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function num_(v) { const n = parseFloat(v); return isFinite(n) ? n : null; }
function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
