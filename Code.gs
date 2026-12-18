/**
 * 빌더스 새가족 명단 — 구글 시트 저장소 (Google Apps Script)
 *
 * 1. 아래 PASSCODE를 담당자끼리 쓸 비밀번호로 바꾸고 저장
 * 2. 위쪽 함수 목록에서 setup 선택 → 실행 (처음 한 번, 권한 허용)
 * 3. 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자) → 웹 앱 URL 복사
 * 4. 복사한 URL을 index.html의 API_URL에 붙여넣기
 *
 * 코드를 고친 뒤에는 배포 → 배포 관리 → 수정 → 버전 '새 버전' → 배포 (URL은 그대로 유지됨)
 */

const PASSCODE = '여기에-비밀번호-입력';   // ← 담당자끼리 쓸 비밀번호로 변경
const WEEKS = 5;                          // 주차 수 (index.html의 WEEKS와 같게)

const SHEET = '명단';
const PHOTO_SHEET = '사진';
const TZ = 'Asia/Seoul';
const MAX_PHOTO = 49000;                  // 시트 한 칸 최대 5만 자 이내
const MAX_TEXT = 5000;
const VERSION = 3;                        // 3: 배정 조 칸 추가 (배정 팀/조 → 배정 팀)

/** 예전 머리글 이름 → 새 이름 (있으면 열 이름만 바꾸고 기록은 그대로 둠) */
const RENAMED = { '배정 팀': ['배정 팀/조'], '배정 조': ['최종 등반조'] };

/** 내부 키와 시트 머리글. 머리글 이름은 바꾸지 말 것 (열 순서는 바꿔도 됨) */
function fields_() {
  const f = [
    ['id', 'ID'], ['no', '번호'], ['name', '이름'], ['gender', '성별'], ['birth', '생년월일'],
    ['reg', '등록일'], ['faith', '신급'], ['mgr', '담당자'], ['phone', '핸드폰'], ['addr', '주소'],
    ['prev', '이전 출석 교회'], ['school', '학교/전공'], ['reason', '교회 출석하게 된 사유']
  ];
  for (let i = 1; i <= WEEKS; i++) {
    f.push(['w' + i + 'd', i + '주차 진행날짜'], ['w' + i + 'b', i + '주차 진행 담당자'], ['w' + i + 'n', i + '주차 비고']);
  }
  f.push(['team', '배정 팀'], ['group', '배정 조'], ['buddy', '버디'], ['asc', '등반식'], ['ascDate', '등반 날짜'],
    ['hasPhoto', '사진'], ['updatedAt', '마지막 수정']);
  return f;
}
const KEYS = fields_().map(function (x) { return x[0]; });
const EDITABLE = KEYS.filter(function (k) { return k !== 'id' && k !== 'hasPhoto' && k !== 'updatedAt'; });

/** 처음 한 번 실행: 시트와 머리글 준비. 다시 실행해도 기존 기록은 그대로이고 빠진 머리글만 뒤에 추가됨 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  ensure_();
  const total = sh.getLastColumn();
  sh.getRange(1, 1, 1, total).setFontWeight('bold').setBackground('#e3eafb');
  sh.getRange(1, 1, sh.getMaxRows(), total).setNumberFormat('@');
  sh.setFrozenRows(1);

  const ph = ss.getSheetByName(PHOTO_SHEET) || ss.insertSheet(PHOTO_SHEET);
  ph.getRange(1, 1, 1, 2).setValues([['ID', '사진 데이터']]).setFontWeight('bold');
  ph.setFrozenRows(1);
}

function doGet() {
  return json_({ ok: true, message: '빌더스 새가족 명단 저장소가 동작 중입니다.', v: VERSION });
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!PASSCODE || PASSCODE === '여기에-비밀번호-입력') throw err_('setup', '앱스 스크립트에 비밀번호(PASSCODE)가 설정되지 않았어요.');
    if (String(req.pass || '') !== PASSCODE) throw err_('pass', '비밀번호가 맞지 않아요.');
    ensure_();
    switch (req.action) {
      case 'ping': out = { ok: true, v: VERSION }; break;
      case 'list': out = { ok: true, rows: list_() }; break;
      case 'photos': out = { ok: true, photos: photos_(req.ids) }; break;
      case 'create': out = { ok: true, row: write_('', req.data || {}) }; break;
      case 'update': out = { ok: true, row: write_(String(req.id || ''), req.data || {}) }; break;
      case 'delete': remove_(String(req.id || '')); out = { ok: true }; break;
      default: throw err_('action', '알 수 없는 요청이에요.');
    }
  } catch (x) {
    out = { ok: false, code: (x && x.code) || 'error', message: (x && x.message) || String(x) };
  }
  return json_(out);
}

/* ---------- 내부 함수 ---------- */

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function err_(code, message) {
  const e = new Error(message);
  e.code = code;
  return e;
}

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
  if (!sh) throw err_('setup', "'명단' 시트가 없어요. 앱스 스크립트에서 setup을 먼저 실행해 주세요.");
  return sh;
}

/** 새 칸이 생기면 시트 맨 뒤에 머리글을 자동으로 추가 (setup을 다시 안 해도 됨) */
function ensure_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
  if (!sh) return;
  const labels = fields_().map(function (x) { return x[1]; });
  const read = function () {
    const lastCol = sh.getLastColumn();
    return lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  };
  const now = read();
  if (labels.every(function (l) { return now.indexOf(l) >= 0; })) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const heads = read();
    const add = [];
    labels.forEach(function (l) {
      if (heads.indexOf(l) >= 0) return;
      const old = (RENAMED[l] || []).map(function (o) { return heads.indexOf(o); }).filter(function (i) { return i >= 0; })[0];
      if (old !== undefined) { sh.getRange(1, old + 1).setValue(l); heads[old] = l; }
      else add.push(l);
    });
    if (!add.length) return;
    const start = heads.length + 1;
    sh.getRange(1, start, 1, add.length).setValues([add]).setFontWeight('bold').setBackground('#e3eafb');
    sh.getRange(1, start, sh.getMaxRows(), add.length).setNumberFormat('@');
  } finally {
    lock.releaseLock();
  }
}

/** 머리글 이름으로 열 위치 찾기 */
function cols_(sh) {
  const lastCol = sh.getLastColumn();
  const heads = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  const map = {};
  fields_().forEach(function (x) {
    const i = heads.indexOf(x[1]);
    if (i < 0) throw err_('setup', "'" + x[1] + "' 열이 없어요. 앱스 스크립트에서 setup을 다시 실행해 주세요.");
    map[x[0]] = i + 1;
  });
  return map;
}

function text_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}

function clean_(v) {
  let s = text_(v).slice(0, MAX_TEXT);
  if (/^[=+]/.test(s)) s = "'" + s;   // 수식으로 바뀌지 않게
  return s;
}

function rowObj_(vals, map) {
  const o = {};
  KEYS.forEach(function (k) { o[k] = text_(vals[map[k] - 1]); });
  return o;
}

function list_() {
  const sh = sheet_();
  const map = cols_(sh);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, sh.getLastColumn()).getValues()
    .filter(function (r) { return text_(r[map.id - 1]) !== ''; })
    .map(function (r) { return rowObj_(r, map); });
}

function findRow_(sh, map, id) {
  const n = sh.getLastRow() - 1;
  if (!id || n < 1) return 0;
  const ids = sh.getRange(2, map.id, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (text_(ids[i][0]) === id) return i + 2;
  return 0;
}

function write_(id, data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const map = cols_(sh);
    const isNew = !id;
    let row;
    if (isNew) {
      id = Utilities.getUuid();
      row = sh.getLastRow() + 1;
    } else {
      row = findRow_(sh, map, id);
      if (!row) throw err_('gone', '다른 분이 이 기록을 삭제했어요.');
    }
    const set = {};
    EDITABLE.forEach(function (k) {
      if (Object.prototype.hasOwnProperty.call(data, k)) set[k] = clean_(data[k]);
    });
    if (Object.prototype.hasOwnProperty.call(data, 'photo')) set.hasPhoto = savePhoto_(id, data.photo) ? 'O' : '';
    set.updatedAt = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');

    const width = sh.getLastColumn();
    if (isNew) {
      set.id = id;
      const vals = [];
      for (let c = 0; c < width; c++) vals.push('');
      Object.keys(set).forEach(function (k) { vals[map[k] - 1] = set[k]; });
      sh.getRange(row, 1, 1, width).setNumberFormat('@').setValues([vals]);
    } else {
      Object.keys(set).forEach(function (k) { sh.getRange(row, map[k]).setNumberFormat('@').setValue(set[k]); });
    }
    return rowObj_(sh.getRange(row, 1, 1, width).getValues()[0], map);
  } finally {
    lock.releaseLock();
  }
}

function remove_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const row = findRow_(sh, cols_(sh), id);
    if (row) sh.deleteRow(row);
    savePhoto_(id, '');
  } finally {
    lock.releaseLock();
  }
}

function photoSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(PHOTO_SHEET) || ss.insertSheet(PHOTO_SHEET);
}

/** 사진은 작은 JPEG 데이터로 '사진' 탭에 저장. 빈 값이면 삭제. 저장되어 있으면 true */
function savePhoto_(id, data) {
  const ph = photoSheet_();
  const n = Math.max(ph.getLastRow() - 1, 0);
  const ids = n ? ph.getRange(2, 1, n, 1).getValues().map(function (r) { return text_(r[0]); }) : [];
  const i = ids.indexOf(id);
  const s = data ? String(data) : '';
  if (!s) {
    if (i >= 0) ph.deleteRow(i + 2);
    return false;
  }
  if (s.length > MAX_PHOTO || !/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(s)) {
    throw err_('photo', '사진을 저장할 수 없어요. 다른 사진으로 다시 골라 주세요.');
  }
  if (i >= 0) ph.getRange(i + 2, 2).setValue(s);
  else ph.appendRow([id, s]);
  return true;
}

function photos_(ids) {
  const ph = photoSheet_();
  const n = ph.getLastRow() - 1;
  const out = {};
  if (n < 1) return out;
  const want = Array.isArray(ids) ? ids.map(String) : null;
  ph.getRange(2, 1, n, 2).getValues().forEach(function (r) {
    const id = text_(r[0]);
    if (id && (!want || want.indexOf(id) >= 0)) out[id] = text_(r[1]);
  });
  return out;
}
