// ===== Code.gs =====
// 학급 관리 웹앱 - GAS 서버 사이드 메인
// MVP 1단계: 학생 명단 / 출결 / 상담 / 행동 관찰 기록

// 스프레드시트 ID (나중에 교체 가능하도록 상수로 선언)
// 사용법: 새 스프레드시트를 만든 뒤 URL의 d/ 와 /edit 사이 문자열을 붙여넣으세요.
//   예) https://docs.google.com/spreadsheets/d/XXXXXXXX/edit  ->  'XXXXXXXX'
// 비워두면(''), 이 스크립트가 바인딩된 컨테이너 스프레드시트를 사용합니다.
const SPREADSHEET_ID = '';

// 탭(시트) 이름 및 헤더 정의
const SHEETS = {
  Students: {
    name: 'Students',
    headers: ['ID', '번호', '이름', '성별', '등록일시']
  },
  Attendance: {
    name: 'Attendance',
    headers: ['ID', '날짜', '학생', '상태', '사유', '기록일시']
  },
  Counseling: {
    name: 'Counseling',
    headers: ['ID', '날짜', '대상', '카테고리', '내용', '기록일시']
  },
  Observation: {
    name: 'Observation',
    headers: ['ID', '날짜', '대상', '내용', '기록일시']
  }
};

/**
 * 웹앱 진입점
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('학급 관리')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * HTML 파일 인클루드 (Style.html, Script.html 분리 로드용)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * 스프레드시트 핸들 반환
 */
function getSpreadsheet_() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('SPREADSHEET_ID를 설정하거나, 스프레드시트에 바인딩된 스크립트로 실행하세요.');
  }
  return active;
}

/**
 * 시트를 가져오되 없으면 헤더와 함께 생성
 */
function getSheet_(key) {
  const def = SHEETS[key];
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(def.name);
  if (!sheet) {
    sheet = ss.insertSheet(def.name);
    sheet.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * 시트의 데이터를 객체 배열로 반환 (헤더 제외, getValues로 일괄 조회)
 */
function readRows_(key) {
  const def = SHEETS[key];
  const sheet = getSheet_(key);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const numCols = def.headers.length;
  const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  const rows = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const obj = {};
    for (let c = 0; c < def.headers.length; c++) {
      obj[def.headers[c]] = row[c];
    }
    rows.push(obj);
  }
  return rows;
}

/**
 * 한 행 추가 (setValues로 일괄 기록)
 */
function appendRow_(key, rowArray) {
  const sheet = getSheet_(key);
  const targetRow = sheet.getLastRow() + 1;
  sheet.getRange(targetRow, 1, 1, rowArray.length).setValues([rowArray]);
}

/** 고유 ID 생성 */
function newId_() {
  return Utilities.getUuid();
}

/** 현재 시각 문자열 */
function now_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

/** 오늘 날짜 (yyyy-MM-dd) */
function today_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// ===================== 학생 명단 =====================

function getStudents() {
  const rows = readRows_('Students');
  // 번호 오름차순 정렬
  rows.sort(function (a, b) {
    return (Number(a['번호']) || 0) - (Number(b['번호']) || 0);
  });
  return rows;
}

function addStudent(data) {
  const row = [
    newId_(),
    data.number || '',
    data.name || '',
    data.gender || '',
    now_()
  ];
  appendRow_('Students', row);
  return getStudents();
}

// ===================== 출결 =====================

function getAttendance() {
  const rows = readRows_('Attendance');
  // 최신 기록이 위로
  rows.reverse();
  return rows;
}

function addAttendance(data) {
  const row = [
    newId_(),
    data.date || today_(),
    data.student || '',
    data.status || '',
    data.reason || '',
    now_()
  ];
  appendRow_('Attendance', row);
  return getAttendance();
}

// ===================== 상담 =====================

function getCounseling() {
  const rows = readRows_('Counseling');
  rows.reverse();
  return rows;
}

function addCounseling(data) {
  const row = [
    newId_(),
    data.date || today_(),
    data.target || '',
    data.category || '',
    data.content || '',
    now_()
  ];
  appendRow_('Counseling', row);
  return getCounseling();
}

// ===================== 행동 관찰 =====================

function getObservation() {
  const rows = readRows_('Observation');
  rows.reverse();
  return rows;
}

function addObservation(data) {
  const row = [
    newId_(),
    data.date || today_(),
    data.target || '',
    data.content || '',
    now_()
  ];
  appendRow_('Observation', row);
  return getObservation();
}

/**
 * (선택) 시트 초기 세팅용 - 에디터에서 1회 수동 실행하면 4개 탭이 헤더와 함께 생성됩니다.
 */
function setup() {
  Object.keys(SHEETS).forEach(function (k) {
    getSheet_(k);
  });
}
