/**
 * my.netax.kr — 고객 통합 페이지 백엔드
 * Google Apps Script - Web App (doPost)
 *
 * rpt.netax.kr의 report_id 인증 로직(4자리 열람번호, 비밀번호 해시, 만료일)을
 * 그대로 재사용하되, 대상이 "파일 1개"가 아니라 "케이스 폴더 1개"로 바뀐 버전.
 *
 * 케이스 폴더는 기존에 쓰던 "고객사건/고객명 사건명" 폴더를 그대로 재사용하고,
 * 그 안에 "제출자료" / "보고서" 하위폴더만 추가로 둔다.
 *
 * ===== 배포 방법 =====
 * 1. 아래 MY_SHEET_ID가 비어있으면, 이 스크립트를 아무 구글시트에 바인딩한 뒤
 *    확장프로그램 → Apps Script에서 SETUP_createSheet()를 한 번 실행한다.
 *    (Cases/SubmissionLog 시트와 헤더가 자동 생성되고, 로그에 새 SHEET_ID가 찍힌다 —
 *    그 값을 MY_SHEET_ID에 붙여넣고 다시 저장하면 된다.)
 * 2. SETUP_setAdminCode()를 한 번 실행해 관리자 코드를 설정한다(스크립트 속성).
 * 3. 배포 → 새 배포 → 웹 앱, 액세스 권한: 전체 공개(익명 사용자 포함)
 * 4. 배포 URL을 my.netax.kr의 config.js(GAS_URL)에 붙여넣는다.
 */

// ===== 설정 =====
let MY_SHEET_ID = '1-rHNUuds5QxmH9OoLpfIejnlPmNnlyuHGWTLZCM3XU4';
const SHEET_CASES = 'Cases';
const SHEET_SUB_LOG = 'SubmissionLog';

// 케이스 폴더들이 들어있는 상위 폴더 ("고객사건" 폴더, 기존 그대로 재사용)
const ROOT_FOLDER_ID = '1y1Wf0Dra6RQ0Nm5HA2Rm_DYwPl9LpiYc';

const SUBFOLDER_UPLOAD = '제출자료';
const SUBFOLDER_REPORT = '보고서';

// 열람번호 생성 문자셋 — rpt.netax.kr과 동일(혼동문자 0/O,1/I/L 제외)
const REPORT_ID_CHARS = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
const REPORT_ID_LENGTH = 4;

// ===== 최초 1회 실행: 관리자 코드 설정 =====
function SETUP_setAdminCode() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ADMIN_CODE')) {
    Logger.log('ADMIN_CODE가 이미 설정되어 있어 건너뜁니다.');
    return;
  }
  props.setProperty('ADMIN_CODE', '여기에_원하는_관리자코드_입력');
}

// ===== 최초 1회 실행: 시트 자동 생성 =====
function SETUP_createSheet() {
  const ss = SpreadsheetApp.create('NETAX_My_Cases');
  const sheet1 = ss.getSheets()[0];
  sheet1.setName(SHEET_CASES);
  sheet1.appendRow([
    '고객명', '사건명', 'report_id', '발급일', '비밀번호해시', '만료일',
    '폴더ID', '체크리스트', '제출상태', '권한'
  ]);
  const logSheet = ss.insertSheet(SHEET_SUB_LOG);
  logSheet.appendRow(['report_id', '파일명', '항목', '시각']);

  Logger.log('생성된 스프레드시트 ID(이 값을 MY_SHEET_ID에 붙여넣으세요): ' + ss.getId());
  Logger.log('스프레드시트 링크: ' + ss.getUrl());
}

function isValidAdminCode(inputCode) {
  const stored = PropertiesService.getScriptProperties().getProperty('ADMIN_CODE');
  if (!stored || !inputCode) return false;
  return String(inputCode).toLowerCase() === String(stored).toLowerCase();
}

// ===== 메인 진입점 =====
function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    switch (params.action) {
      case 'admin_create_case': return handleAdminCreateCase(params);
      case 'admin_list': return handleAdminList(params.admin_code || '');
      case 'login': return handleLogin(params);
      case 'get_checklist_status': return withAuth_(params, handleGetChecklistStatus);
      case 'upload_file': return withAuth_(params, handleUploadFile);
      case 'get_report_list': return withAuth_(params, handleGetReportList);
      case 'get_report_file': return withAuth_(params, handleGetReportFile);
      case 'admin_add_checklist_item': return handleAdminAddChecklistItem(params);
      default:
        return jsonResponse({ success: false, message: '알 수 없는 action: ' + params.action });
    }
  } catch (err) {
    return jsonResponse({ success: false, message: '서버 오류: ' + err.message });
  }
}

// =========================================================
// 인증 공통 헬퍼 — report_id + 비밀번호해시 검증 후 콜백 실행
// (login과 동일한 검증 로직이지만, 이미 비밀번호가 설정된 케이스에서만 쓰인다)
// =========================================================
function withAuth_(params, callback) {
  const reportId = String(params.report_id || '').trim();
  const passwordHash = params.password_hash || '';
  if (!reportId || !passwordHash) {
    return jsonResponse({ success: false, message: 'report_id와 password_hash가 필요합니다.' });
  }

  const ss = SpreadsheetApp.openById(MY_SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_CASES);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = colMap_(headers);

  let row = null, rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][col.report_id]).trim() === reportId) { row = data[i]; rowIndex = i + 1; break; }
  }
  if (!row) return jsonResponse({ success: false, message: '존재하지 않는 report_id입니다.' });

  const expiry = new Date(row[col.만료일]);
  expiry.setHours(0, 0, 0, 0);
  const today = new Date(); today.setHours(0, 0, 0, 0);
  if (today > expiry) return jsonResponse({ success: false, message: '이용 기간이 만료되었습니다.' });

  const storedHash = String(row[col.비밀번호해시]).trim();
  if (!storedHash || passwordHash !== storedHash) {
    return jsonResponse({ success: false, message: '인증에 실패했습니다.' });
  }

  return callback(params, { ss, sheet, data, headers, col, row, rowIndex });
}

function colMap_(headers) {
  const map = {};
  ['고객명', '사건명', 'report_id', '발급일', '비밀번호해시', '만료일', '폴더ID', '체크리스트', '제출상태', '권한']
    .forEach(name => { map[name] = headers.indexOf(name); });
  map.report_id = headers.indexOf('report_id');
  return map;
}

// =========================================================
// 로그인 — 최초 접속 시 비밀번호 설정, 이후엔 검증
// =========================================================
function handleLogin(params) {
  const reportId = String(params.report_id || '').trim();
  const passwordHash = params.password_hash || '';
  if (!reportId) return jsonResponse({ success: false, message: 'report_id가 필요합니다.' });

  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (err) {
    return jsonResponse({ success: false, message: '동시 접속이 많아 처리가 지연되고 있습니다. 잠시 후 다시 시도해주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(MY_SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_CASES);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const col = colMap_(headers);

    let row = null, rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][col.report_id]).trim() === reportId) { row = data[i]; rowIndex = i + 1; break; }
    }
    if (!row) return jsonResponse({ success: false, message: '존재하지 않는 report_id입니다.' });

    const expiry = new Date(row[col.만료일]);
    expiry.setHours(0, 0, 0, 0);
    const today = new Date(); today.setHours(0, 0, 0, 0);
    if (today > expiry) return jsonResponse({ success: false, message: '이용 기간이 만료되었습니다.' });

    const storedHash = String(row[col.비밀번호해시]).trim();
    const hasPassword = storedHash.length > 0;

    if (!hasPassword) {
      if (!passwordHash) {
        return jsonResponse({ success: false, needs_setup: true, customer_name: row[col.고객명], message: '최초 접속입니다. 비밀번호를 설정해주세요.' });
      }
      sheet.getRange(rowIndex, col.비밀번호해시 + 1).setValue(passwordHash);
      SpreadsheetApp.flush();
    } else {
      if (!passwordHash) {
        return jsonResponse({ success: false, needs_login: true, customer_name: row[col.고객명], message: '비밀번호를 입력해주세요.' });
      }
      if (passwordHash !== storedHash) {
        return jsonResponse({ success: false, message: '비밀번호가 일치하지 않습니다.' });
      }
    }

    let checklist = [];
    try { checklist = JSON.parse(row[col.체크리스트] || '[]'); } catch (e2) { checklist = []; }
    let status = {};
    try { status = JSON.parse(row[col.제출상태] || '{}'); } catch (e3) { status = {}; }

    return jsonResponse({
      success: true,
      customer_name: row[col.고객명],
      case_name: row[col.사건명],
      checklist: checklist,
      submission_status: status
    });
  } finally {
    lock.releaseLock();
  }
}

function handleGetChecklistStatus(params, ctx) {
  let checklist = [];
  try { checklist = JSON.parse(ctx.row[ctx.col.체크리스트] || '[]'); } catch (e) { checklist = []; }
  let status = {};
  try { status = JSON.parse(ctx.row[ctx.col.제출상태] || '{}'); } catch (e2) { status = {}; }
  return jsonResponse({ success: true, checklist: checklist, submission_status: status });
}

// =========================================================
// 자료 업로드 — base64로 받은 파일을 "제출자료" 폴더에 저장
// =========================================================
function handleUploadFile(params, ctx) {
  const base64Data = params.base64_data || '';
  const fileName = String(params.filename || '제출파일').trim();
  const mimeType = params.mime_type || 'application/pdf';
  const checklistItem = String(params.checklist_item || '').trim();

  if (!base64Data) return jsonResponse({ success: false, message: '업로드할 파일 데이터가 없습니다.' });

  const lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (err) {
    return jsonResponse({ success: false, message: '다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도해주세요.' });
  }

  try {
    const folderId = ctx.row[ctx.col.폴더ID];
    if (!folderId) return jsonResponse({ success: false, message: '케이스 폴더가 설정되어 있지 않습니다.' });

    const caseFolder = DriveApp.getFolderById(folderId);
    const uploadFolder = getOrCreateSubfolder_(caseFolder, SUBFOLDER_UPLOAD);

    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName);
    uploadFolder.createFile(blob);

    // 제출상태 갱신
    let status = {};
    try { status = JSON.parse(ctx.row[ctx.col.제출상태] || '{}'); } catch (e) { status = {}; }
    if (checklistItem) {
      // 체크리스트 항목에 대한 제출 — 항목당 최신 1건으로 덮어씀
      status[checklistItem] = { submitted: true, fileName: fileName, uploadedAt: new Date().toISOString() };
    } else {
      // 체크리스트에 없는 자유 제출 — 여러 건 누적
      if (!Array.isArray(status._extra)) status._extra = [];
      status._extra.push({ fileName: fileName, uploadedAt: new Date().toISOString() });
    }
    ctx.sheet.getRange(ctx.rowIndex, ctx.col.제출상태 + 1).setValue(JSON.stringify(status));
    SpreadsheetApp.flush();

    // 제출 로그
    const logSheet = ctx.ss.getSheetByName(SHEET_SUB_LOG);
    logSheet.appendRow([params.report_id, fileName, checklistItem || '(기타제출)', new Date()]);

    return jsonResponse({ success: true, submission_status: status });
  } finally {
    lock.releaseLock();
  }
}

// =========================================================
// 보고서 목록 조회 — "보고서" 폴더 안의 완성 HTML 파일 리스트
// =========================================================
function handleGetReportList(params, ctx) {
  const folderId = ctx.row[ctx.col.폴더ID];
  if (!folderId) return jsonResponse({ success: true, reports: [] });

  const caseFolder = DriveApp.getFolderById(folderId);
  const reportFolder = getOrCreateSubfolder_(caseFolder, SUBFOLDER_REPORT);

  const reports = [];
  const files = reportFolder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    const name = f.getName().toLowerCase();
    if (name.endsWith('.html') || name.endsWith('.htm')) {
      reports.push({ id: f.getId(), name: f.getName(), updated: f.getLastUpdated().toISOString() });
    }
  }
  reports.sort((a, b) => new Date(b.updated) - new Date(a.updated));
  return jsonResponse({ success: true, reports: reports });
}

// =========================================================
// 보고서 파일 내용 조회 — 완성 HTML을 그대로 반환(렌더링 없음)
// =========================================================
function handleGetReportFile(params, ctx) {
  const folderId = ctx.row[ctx.col.폴더ID];
  const fileId = String(params.file_id || '').trim();
  if (!folderId || !fileId) return jsonResponse({ success: false, message: '파일 정보가 부족합니다.' });

  const caseFolder = DriveApp.getFolderById(folderId);
  const reportFolder = getOrCreateSubfolder_(caseFolder, SUBFOLDER_REPORT);

  // 케이스 폴더 소속 파일인지 확인(다른 케이스 파일 ID로 접근하는 것 방지)
  let belongs = false;
  const files = reportFolder.getFiles();
  while (files.hasNext()) {
    if (files.next().getId() === fileId) { belongs = true; break; }
  }
  if (!belongs) return jsonResponse({ success: false, message: '이 케이스에 속한 보고서가 아닙니다.' });

  const file = DriveApp.getFileById(fileId);
  const content = file.getBlob().getDataAsString('UTF-8');
  return jsonResponse({ success: true, html: content, name: file.getName() });
}

// =========================================================
// 관리자: 신규 케이스 생성 (report_id 발급 + 폴더 자동 생성)
// =========================================================
function handleAdminCreateCase(params) {
  if (!isValidAdminCode(params.admin_code || '')) {
    return jsonResponse({ success: false, message: '관리자 코드가 올바르지 않습니다.' });
  }
  const name = String(params.name || '').trim();
  const caseName = String(params.case_name || '').trim();
  const checklist = Array.isArray(params.checklist) ? params.checklist : [];
  const permission = String(params.permission || '허용').trim();

  if (!name || !caseName) {
    return jsonResponse({ success: false, message: '고객명과 사건명은 필수입니다.' });
  }

  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (err) {
    return jsonResponse({ success: false, message: '처리가 지연되고 있습니다. 잠시 후 다시 시도해주세요.' });
  }

  try {
    // "고객명 사건명" 폴더가 이미 있으면(기존 검토용 폴더) 재사용, 없으면 새로 생성
    const folderName = (name + ' ' + caseName).trim();
    const rootFolder = DriveApp.getFolderById(ROOT_FOLDER_ID);
    let caseFolder = null;
    const existing = rootFolder.getFoldersByName(folderName);
    if (existing.hasNext()) {
      caseFolder = existing.next();
    } else {
      caseFolder = rootFolder.createFolder(folderName);
    }
    getOrCreateSubfolder_(caseFolder, SUBFOLDER_UPLOAD);
    getOrCreateSubfolder_(caseFolder, SUBFOLDER_REPORT);

    const ss = SpreadsheetApp.openById(MY_SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_CASES);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const col = colMap_(headers);

    const reportId = generateReportId_(sheet, col);
    const today = new Date();

    const rowValues = new Array(headers.length).fill('');
    rowValues[col.고객명] = name;
    rowValues[col.사건명] = caseName;
    rowValues[col.report_id] = reportId;
    rowValues[col.발급일] = today;
    rowValues[col.비밀번호해시] = '';
    rowValues[col.폴더ID] = caseFolder.getId();
    rowValues[col.체크리스트] = JSON.stringify(checklist);
    rowValues[col.제출상태] = JSON.stringify({});
    rowValues[col.권한] = permission;

    const newRow = sheet.getLastRow() + 1;
    sheet.getRange(newRow, 1, 1, headers.length).setValues([rowValues]);

    const issuedCellA1 = sheet.getRange(newRow, col.발급일 + 1).getA1Notation();
    sheet.getRange(newRow, col.만료일 + 1).setFormula(`=${issuedCellA1}+30`);

    SpreadsheetApp.flush();
    return jsonResponse({ success: true, report_id: reportId, folder_url: caseFolder.getUrl() });
  } finally {
    lock.releaseLock();
  }
}

function handleAdminList(adminCode) {
  if (!isValidAdminCode(adminCode)) {
    return jsonResponse({ success: false, message: '관리자 코드가 올바르지 않습니다.' });
  }
  const ss = SpreadsheetApp.openById(MY_SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_CASES);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = colMap_(headers);

  const cases = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[col.report_id]) continue;

    let checklist = [];
    try { checklist = JSON.parse(row[col.체크리스트] || '[]'); } catch (e) { checklist = []; }
    let status = {};
    try { status = JSON.parse(row[col.제출상태] || '{}'); } catch (e) { status = {}; }

    cases.push({
      name: row[col.고객명],
      case_name: row[col.사건명],
      report_id: row[col.report_id],
      issued: row[col.발급일],
      expiry: row[col.만료일],
      has_password: String(row[col.비밀번호해시]).trim().length > 0,
      folder_id: row[col.폴더ID],
      checklist: checklist,
      submission_status: status
    });
  }
  return jsonResponse({ success: true, cases: cases });
}

// =========================================================
// 관리자: 기존 케이스에 체크리스트 항목 추가
// =========================================================
function handleAdminAddChecklistItem(params) {
  if (!isValidAdminCode(params.admin_code || '')) {
    return jsonResponse({ success: false, message: '관리자 코드가 올바르지 않습니다.' });
  }
  const reportId = String(params.report_id || '').trim();
  const newItem = String(params.item || '').trim();
  if (!reportId || !newItem) {
    return jsonResponse({ success: false, message: 'report_id와 item이 필요합니다.' });
  }

  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (err) {
    return jsonResponse({ success: false, message: '처리가 지연되고 있습니다. 잠시 후 다시 시도해주세요.' });
  }

  try {
    const ss = SpreadsheetApp.openById(MY_SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_CASES);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const col = colMap_(headers);

    let rowIndex = -1;
    let row = null;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][col.report_id]).trim() === reportId) { row = data[i]; rowIndex = i + 1; break; }
    }
    if (!row) return jsonResponse({ success: false, message: '존재하지 않는 report_id입니다.' });

    let checklist = [];
    try { checklist = JSON.parse(row[col.체크리스트] || '[]'); } catch (e) { checklist = []; }

    if (checklist.indexOf(newItem) === -1) {
      checklist.push(newItem);
      sheet.getRange(rowIndex, col.체크리스트 + 1).setValue(JSON.stringify(checklist));
      SpreadsheetApp.flush();
    }

    return jsonResponse({ success: true, checklist: checklist });
  } finally {
    lock.releaseLock();
  }
}

// ===== 유틸 =====
function getOrCreateSubfolder_(parentFolder, name) {
  const found = parentFolder.getFoldersByName(name);
  if (found.hasNext()) return found.next();
  return parentFolder.createFolder(name);
}

function generateReportId_(sheet, col) {
  const data = sheet.getDataRange().getValues();
  const existingIds = new Set(data.slice(1).map(row => String(row[col.report_id]).trim()).filter(Boolean));

  function randomCode() {
    let code = '';
    for (let i = 0; i < REPORT_ID_LENGTH; i++) {
      code += REPORT_ID_CHARS[Math.floor(Math.random() * REPORT_ID_CHARS.length)];
    }
    return code;
  }
  let newId;
  do { newId = randomCode(); } while (existingIds.has(newId));
  return newId;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
