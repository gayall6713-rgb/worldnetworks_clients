/**
 * 월드네트웍스 거래처 관리 — 구글 시트·드라이브 저장 서버 (Google Apps Script)
 *
 * 설치 방법
 *  1) 구글 드라이브 → 새로 만들기 → 더보기 → Google Apps Script
 *  2) 이 내용을 전부 붙여넣고, 아래 APP_KEY 를 원하는 비밀번호로 바꾼 뒤 저장(Ctrl+S)
 *  3) 배포 → 새 배포 → 유형 선택: 웹 앱
 *       - 다음 사용자 인증정보로 실행: 나
 *       - 액세스 권한이 있는 사용자: 모든 사용자
 *     → 배포 → 권한 검토 → 허용
 *  4) 나온 "웹 앱 URL"과 비밀번호를 거래처 관리 앱의 [저장·연결 설정]에 넣기
 *
 *  처음 연결하면 내 드라이브에 아래가 자동으로 만들어집니다.
 *    📁 월드네트웍스_거래처관리
 *       ├─ 📗 거래처관리대장 (구글 시트: 거래처 / 세금계산서 탭)
 *       ├─ 📁 사업자등록증 (등록증 이미지)
 *       ├─ 📁 세금계산서 (세금계산서 사본)
 *       └─ 📁 백업 (JSON 백업 파일)
 *
 *  ※ 코드를 고친 뒤에는 [배포 → 배포 관리 → 수정(연필) → 버전: 새 버전 → 배포]를 해야 반영됩니다.
 */
const APP_KEY = '여기에_비밀번호를_넣으세요';
const ROOT_NAME = '월드네트웍스_거래처관리';
const SHEET_NAME = '거래처';
const DEL_SHEET = '삭제기록';
const INV_SHEET = '세금계산서';
const INV_DEL = '삭제기록_세금계산서';
const FOLDERS = ['사업자등록증', '세금계산서'];

// [앱의 필드, 시트 머리글]
const COLS = [
  ['kind', '구분'], ['status', '상태'], ['name', '상호'], ['bizNo', '사업자등록번호'], ['ceo', '대표자'],
  ['taxType', '과세유형'], ['openDate', '개업연월일'], ['corpNo', '법인등록번호'], ['addr', '사업장 주소'], ['hqAddr', '본점 주소'],
  ['bizType', '업태'], ['bizItem', '종목'], ['tel', '대표전화'], ['fax', '팩스'], ['manager', '담당자'], ['managerTel', '담당자 연락처'],
  ['email', '세금계산서 이메일'], ['bank', '은행'], ['account', '계좌번호'], ['holder', '예금주'], ['memo', '메모'],
  ['ntsStatus', '국세청 상태'], ['ntsTax', '국세청 과세유형'], ['ntsCheckedAt', '상태 조회일'],
  ['certUrl', '사업자등록증 링크'], ['certName', '등록증 파일명'], ['needCheck', '확인필요'],
  ['createdAt', '등록시각'], ['updatedAt', '수정시각'], ['id', 'ID']
];

const INV_COLS = [
  ['date', '작성일자'], ['dir', '구분'], ['kind', '종류'], ['approvalNo', '승인번호'], ['cpName', '거래처'], ['cpNo', '사업자등록번호'],
  ['cpCeo', '대표자'], ['cpType', '업태'], ['cpItem', '종목'], ['cpAddr', '주소'], ['cpEmail', '이메일'], ['items', '품목'], ['site', '현장'],
  ['supply', '공급가액'], ['tax', '세액'], ['total', '합계금액'], ['receipt', '영수/청구'], ['payState', '결제상태'], ['paidDate', '결제일'],
  ['paidAmt', '결제금액'], ['memo', '메모'], ['fileUrl', '사본 링크'], ['needCheck', '확인필요'], ['clientId', '거래처ID'],
  ['createdAt', '등록시각'], ['updatedAt', '수정시각'], ['id', 'ID']
];

function doGet() { return out({ ok: true, msg: '거래처 관리 서버가 작동 중입니다.' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (String(req.key || '') !== APP_KEY) return out({ ok: false, error: '비밀번호가 맞지 않습니다.' });
    switch (req.action) {
      case 'ping': return out({ ok: true, sheetUrl: book().getUrl(), folderUrl: root().getUrl() });
      case 'list': return out({ ok: true, clients: readAll(), invoices: readTable(INV_SHEET, INV_DEL, INV_COLS, true) });
      case 'saveAll':
        writeAll(req.clients || []);
        if (req.invoices) writeTable(INV_SHEET, INV_DEL, INV_COLS, req.invoices, (a, b) => String(b.date || '').localeCompare(String(a.date || '')));
        return out({ ok: true });
      case 'uploadCert': req.folder = '사업자등록증'; return out(uploadFile(req));
      case 'uploadFile': return out(uploadFile(req));
      case 'backup': return out(backup(req));
      default: return out({ ok: false, error: '알 수 없는 요청: ' + req.action });
    }
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- 폴더·시트 ---------- */
function props() { return PropertiesService.getScriptProperties(); }
function root() {
  const id = props().getProperty('ROOT_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder(ROOT_NAME);
  props().setProperty('ROOT_ID', f.getId());
  return f;
}
function sub(name) {
  const r = root(), it = r.getFoldersByName(name);
  return it.hasNext() ? it.next() : r.createFolder(name);
}
function book() {
  const id = props().getProperty('BOOK_ID');
  if (id) { try { const ss = SpreadsheetApp.openById(id); if (!DriveApp.getFileById(id).isTrashed()) return ss; } catch (e) {} }
  const ss = SpreadsheetApp.create('거래처관리대장');
  DriveApp.getFileById(ss.getId()).moveTo(root());
  const sh = ss.getSheets()[0];
  sh.setName(SHEET_NAME);
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])])
    .setFontWeight('bold').setBackground('#002C5F').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setColumnWidth(3, 200); sh.setColumnWidth(9, 280);
  const d = ss.insertSheet(DEL_SHEET);
  d.getRange(1, 1, 1, 4).setValues([['ID', '상호', '사업자등록번호', '삭제시각']]).setFontWeight('bold');
  const iv = ss.insertSheet(INV_SHEET);
  iv.getRange(1, 1, 1, INV_COLS.length).setValues([INV_COLS.map(c => c[1])]).setFontWeight('bold').setBackground('#002C5F').setFontColor('#ffffff');
  iv.setFrozenRows(1);
  props().setProperty('BOOK_ID', ss.getId());
  return ss;
}
function sheet(name) { const ss = book(); return ss.getSheetByName(name) || ss.insertSheet(name); }

/* ---------- 읽기 ---------- */
function readAll() {
  const sh = sheet(SHEET_NAME), vals = sh.getDataRange().getDisplayValues();
  const head = vals.shift() || [], idx = {};
  COLS.forEach(c => { const i = head.indexOf(c[1]); if (i >= 0) idx[c[0]] = i; });
  const list = vals.filter(r => r.join('').trim()).map(r => {
    const o = {};
    Object.keys(idx).forEach(k => { o[k] = r[idx[k]]; });
    o.needCheck = o.needCheck === 'O' || o.needCheck === 'TRUE' || o.needCheck === 'true';
    if (!o.id) o.id = 'c' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);   // 시트에서 직접 추가한 줄
    return o;
  });
  const del = sheet(DEL_SHEET).getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0]).map(r => ({ id: r[0], name: r[1], bizNo: r[2], updatedAt: r[3], deleted: true }));
  return list.concat(del);
}

/* ---------- 쓰기 (앱의 전체 목록으로 시트를 다시 씀) ---------- */
function writeAll(clients) {
  const liveRows = clients.filter(c => c && !c.deleted)
    .sort((a, b) => String(a.name || '').localeCompare(String(b.name || ''), 'ko'))
    .map(c => COLS.map(([k]) => k === 'needCheck' ? (c.needCheck ? 'O' : '') : (c[k] == null ? '' : String(c[k]))));
  const sh = sheet(SHEET_NAME);
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])]);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), COLS.length)).clearContent();
  if (liveRows.length) {
    const rg = sh.getRange(2, 1, liveRows.length, COLS.length);
    rg.setNumberFormat('@');   // 전화번호·사업자번호·날짜가 숫자/날짜로 바뀌지 않게
    rg.setValues(liveRows);
  }
  const delRows = clients.filter(c => c && c.deleted).map(c => [c.id, c.name || '', c.bizNo || '', c.updatedAt || '']);
  const d = sheet(DEL_SHEET), dl = d.getLastRow();
  if (dl > 1) d.getRange(2, 1, dl - 1, 4).clearContent();
  if (delRows.length) d.getRange(2, 1, delRows.length, 4).setNumberFormat('@').setValues(delRows);
}

/* ---------- 세금계산서 등 일반 표 ---------- */
function headerOf(sh, cols) {
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, cols.length).setValues([cols.map(c => c[1])]).setFontWeight('bold').setBackground('#002C5F').setFontColor('#ffffff');
}
function readTable(name, delName, cols, money) {
  const sh = sheet(name); headerOf(sh, cols);
  const vals = sh.getDataRange().getDisplayValues(), head = vals.shift() || [], idx = {};
  cols.forEach(c => { const i = head.indexOf(c[1]); if (i >= 0) idx[c[0]] = i; });
  const list = vals.filter(r => r.join('').trim()).map(r => {
    const o = {}; Object.keys(idx).forEach(k => { o[k] = r[idx[k]]; });
    o.needCheck = o.needCheck === 'O';
    if (money) ['supply', 'tax', 'total'].forEach(k => { if (o[k] !== undefined && o[k] !== '') o[k] = Number(String(o[k]).replace(/[^\d.-]/g, '')) || 0; });
    if (!o.id) o.id = 'i' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    return o;
  });
  const del = sheet(delName).getDataRange().getDisplayValues().slice(1).filter(r => r[0]).map(r => ({ id: r[0], updatedAt: r[3], deleted: true }));
  return list.concat(del);
}
function writeTable(name, delName, cols, all, sorter) {
  const sh = sheet(name);
  const rows = all.filter(c => c && !c.deleted).sort(sorter)
    .map(c => cols.map(([k]) => k === 'needCheck' ? (c.needCheck ? 'O' : '') : (c[k] == null ? '' : String(c[k]))));
  sh.getRange(1, 1, 1, cols.length).setValues([cols.map(c => c[1])]).setFontWeight('bold').setBackground('#002C5F').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), cols.length)).clearContent();
  if (rows.length) {
    const rg = sh.getRange(2, 1, rows.length, cols.length);
    rg.setNumberFormat('@'); rg.setValues(rows);
    ['supply', 'tax', 'total', 'paidAmt'].forEach(k => {   // 금액 칸은 숫자로 (시트에서 합계 계산 가능)
      const ci = cols.findIndex(c => c[0] === k); if (ci < 0) return;
      const r = sh.getRange(2, ci + 1, rows.length, 1);
      r.setValues(rows.map(x => [x[ci] === '' ? '' : Number(x[ci]) || 0])).setNumberFormat('#,##0');
    });
  }
  const d = sheet(delName);
  if (d.getLastRow() < 1) d.getRange(1, 1, 1, 4).setValues([['ID', '이름', '번호', '삭제시각']]).setFontWeight('bold');
  const delRows = all.filter(c => c && c.deleted).map(c => [c.id, c.cpName || c.name || '', c.approvalNo || c.bizNo || '', c.updatedAt || '']);
  const dl = d.getLastRow(); if (dl > 1) d.getRange(2, 1, dl - 1, 4).clearContent();
  if (delRows.length) d.getRange(2, 1, delRows.length, 4).setNumberFormat('@').setValues(delRows);
}

/* ---------- 이미지 파일 (사업자등록증 · 세금계산서 사본) ---------- */
function uploadFile(req) {
  const m = String(req.data || '').match(/^data:([^;]+);base64,(.+)$/);
  if (!m) return { ok: false, error: '이미지 데이터가 없습니다.' };
  const folder = FOLDERS.indexOf(req.folder) >= 0 ? req.folder : '사업자등록증';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), req.mimeType || m[1], req.fileName || (folder + '.jpg'));
  if (req.oldFileId) { try { DriveApp.getFileById(req.oldFileId).setTrashed(true); } catch (e) {} }
  const f = sub(folder).createFile(blob);
  f.setDescription('ID: ' + (req.id || ''));
  return { ok: true, url: f.getUrl(), fileId: f.getId() };
}

/* ---------- JSON 백업 (하루 한 파일, 같은 날은 덮어씀) ---------- */
function backup(req) {
  const name = '거래처_백업_' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd') + '.json';
  const folder = sub('백업'), it = folder.getFilesByName(name);
  const f = it.hasNext() ? it.next() : null;
  if (f) f.setContent(req.json || '');
  const file = f || folder.createFile(name, req.json || '', MimeType.PLAIN_TEXT);
  return { ok: true, url: file.getUrl(), name: name };
}
