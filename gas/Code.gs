/**
 * 학교 정보·견적 관리 — 구글 시트 저장소
 *
 * script.google.com → 새 프로젝트 에 붙여 넣어 씁니다. (시트의 확장 프로그램 → Apps Script 도 됩니다)
 * 1) 위쪽 함수 선택에서 setup 을 고르고 ▶ 실행 → 권한 허용
 *    → 구글 시트 "학교관리 데이터"가 자동으로 만들어지고,
 *      실행 로그에 시트 주소와 "비밀코드"가 나옵니다.
 * 2) 배포 → 새 배포 → 유형: 웹 앱
 *    다음 사용자 인증 정보로 실행: 나 / 액세스 권한이 있는 사용자: 모든 사용자
 *    → 나온 웹 앱 URL(…/exec)을 앱 첫 화면에 넣으세요.
 *
 * 탭: 학교(학교·공공기관 정보), 견적(견적·도면 대장), 지역(직접 추가한 지역)
 * 사진·도면 파일은 구글 드라이브 "학교관리 도면" 폴더에 저장됩니다.
 */

var TABS = {
  schools: { name: '학교', head: ['id', '지역', '구분', '이름', '교장', '행정실장', '반응', '체육부장', '재방문', '최근 메모', '최근 날짜', '기록 수', 'json'] },
  items:   { name: '견적', head: ['id', '지역', '이름', '견적', '견적일', '도면 파일', '도면 링크', '도면 등록일', '메일', '메일일', '메모', 'json'] },
  regions: { name: '지역', head: ['id', '시', '구', 'json'] }
};
var FOLDER_NAME = '학교관리 도면';

function row_(col, d) {
  if (col === 'schools') return [d.id, d.region || '', d.level || '', d.name || '', d.principal || '', d.admin || '', d.react || '', d.pe || '', d.revisit || '', d.memo || '', d.last || '', (d.log || []).length, JSON.stringify(d)];
  if (col === 'items') return [d.id, d.region || '', d.school || '', d.quote ? 'YES' : 'NO', d.quoteDate || '', d.drawName || '', d.drawUrl || '', d.drawDate || '', d.mail ? 'YES' : 'NO', d.mailDate || '', d.memo || '', JSON.stringify(d)];
  return [d.id, d.sido || '', d.gu || '', JSON.stringify(d)];
}

function sheet_(col) {
  var t = TABS[col];
  if (!t) throw new Error('알 수 없는 목록: ' + col);
  var ss = book_();
  var sh = ss.getSheetByName(t.name);
  if (!sh) {
    sh = ss.insertSheet(t.name);
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@');   // 날짜·숫자가 자동 변환되지 않게
    sh.hideColumns(t.head.length);             // json 열은 숨김
  }
  return sh;
}

function book_() {
  var a = SpreadsheetApp.getActiveSpreadsheet();
  if (a) return a;                                   // 시트에 붙여 넣은 경우
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var ss = SpreadsheetApp.create('학교관리 데이터');   // 따로 만든 프로젝트면 시트를 새로 만듦
  p.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function setup() {
  Object.keys(TABS).forEach(sheet_);
  var p = PropertiesService.getScriptProperties();
  var key = p.getProperty('APP_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    p.setProperty('APP_KEY', key);
  }
  folder_();
  var ss = book_(), first = ss.getSheets()[0];
  if (ss.getSheets().length > 3 && first.getLastRow() === 0 && first.getName() !== TABS.schools.name) ss.deleteSheet(first);  // 빈 기본 탭 정리
  Logger.log('시트 주소: ' + ss.getUrl());
  Logger.log('비밀코드: ' + key);
  return key;
}

function folder_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder(FOLDER_NAME);
  p.setProperty('FOLDER_ID', f.getId());
  return f;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function checkKey_(k) {
  var key = PropertiesService.getScriptProperties().getProperty('APP_KEY');
  if (!key || String(k) !== key) throw new Error('비밀코드가 맞지 않습니다');
}

function readAll_(col) {
  var sh = sheet_(col), n = sh.getLastRow(), w = TABS[col].head.length;
  if (n < 2) return [];
  return sh.getRange(2, w, n - 1, 1).getValues().map(function (r) {
    try { return JSON.parse(r[0]); } catch (e) { return null; }
  }).filter(Boolean);
}

function doGet(e) {
  try {
    checkKey_(e.parameter.key);
    return out_({ ok: true, schools: readAll_('schools'), items: readAll_('items'), regions: readAll_('regions') });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var b = JSON.parse(e.postData.contents);
    checkKey_(b.key);
    if (b.action === 'upload') return out_(upload_(b));
    if (b.action === 'alarm') return out_(alarm_(b));
    if (b.action === 'unalarm') return out_(unalarm_(b));
    lock.waitLock(20000);
    if (b.action === 'put') return out_(put_(b.col, b.docs || []));
    if (b.action === 'del') return out_(del_(b.col, b.ids || []));
    throw new Error('알 수 없는 요청');
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function ids_(sh) {
  var n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); });
}

function put_(col, docs) {
  var sh = sheet_(col), ids = ids_(sh), add = [];
  docs.forEach(function (d) {
    var r = row_(col, d), i = ids.indexOf(String(d.id));
    if (i >= 0) sh.getRange(i + 2, 1, 1, r.length).setValues([r]);
    else add.push(r);
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
  return { ok: true, n: docs.length };
}

function del_(col, list) {
  var sh = sheet_(col), ids = ids_(sh), rows = [];
  list.forEach(function (id) { var i = ids.indexOf(String(id)); if (i >= 0) rows.push(i + 2); });
  rows.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  return { ok: true, n: rows.length };
}

function upload_(b) {
  var bytes = Utilities.base64Decode(b.data);
  var name = (b.school ? b.school + '_' : '') + (b.name || '파일');
  var file = folder_().createFile(Utilities.newBlob(bytes, b.mime || 'application/octet-stream', name));
  return { ok: true, id: file.getId(), name: name, url: 'https://drive.google.com/file/d/' + file.getId() + '/view' };
}

function alarm_(b) {
  var p = String(b.date).split('-');
  var start = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 9, 0);
  var end = new Date(start.getTime() + 15 * 60000);
  var ev = CalendarApp.getDefaultCalendar().createEvent(b.title, start, end, { description: b.desc || '' });
  ev.removeAllReminders();
  ev.addPopupReminder(0);
  return { ok: true, id: ev.getId() };
}

function unalarm_(b) {
  try { var ev = CalendarApp.getDefaultCalendar().getEventById(b.id); if (ev) ev.deleteEvent(); } catch (e) {}
  return { ok: true };
}
