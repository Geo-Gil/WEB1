/**
 * 할 일 메모장 — Google Apps Script 버전
 * - 데이터: 내 Google Drive의 스프레드시트 "할 일 메모장 데이터"
 * - 화면: 웹 앱 (Index.html)
 * - 리마인더: 매일 오전 7시(Asia/Seoul) 미완료 항목을 내 Gmail로 발송
 *
 * 처음 한 번: 편집기에서 setup 함수를 실행하세요.
 */

const TZ = 'Asia/Seoul';
const SHEET_NAME = 'todos';
const HEADERS = ['id', 'title', 'note', 'due', 'done', 'createdAt', 'doneAt'];

/** 최초 1회 실행: 스프레드시트 생성 + 매일 7시 트리거 등록 */
function setup() {
  getSheet_();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendDailyReminder')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendDailyReminder')
    .timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
  Logger.log('준비 완료. 데이터 시트: ' + SpreadsheetApp.openById(getSheetId_()).getUrl());
}

/** 웹 앱 진입점 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('할 일 메모장')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- 데이터 ---------- */

function getSheetId_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (id) {
    try { SpreadsheetApp.openById(id); return id; } catch (e) { /* 지워졌으면 새로 생성 */ }
  }
  const ss = SpreadsheetApp.create('할 일 메모장 데이터');
  ss.getSheets()[0].setName(SHEET_NAME).appendRow(HEADERS);
  ss.getSheets()[0].setFrozenRows(1);
  id = ss.getId();
  props.setProperty('SHEET_ID', id);
  return id;
}

function getSheet_() {
  return SpreadsheetApp.openById(getSheetId_()).getSheetByName(SHEET_NAME);
}

function readAll_() {
  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  values.shift();
  return values.filter(r => r[0]).map(r => ({
    id: String(r[0]),
    title: String(r[1] || ''),
    note: String(r[2] || ''),
    due: r[3] instanceof Date ? Utilities.formatDate(r[3], TZ, 'yyyy-MM-dd') : String(r[3] || ''),
    done: r[4] === true || r[4] === 'TRUE',
    createdAt: Number(r[5]) || 0,
    doneAt: Number(r[6]) || 0,
  }));
}

function findRow_(id) {
  const ids = getSheet_().getRange(2, 1, Math.max(getSheet_().getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

/* ---------- 웹 앱에서 호출 ---------- */

function listTodos() { return readAll_(); }

function addTodo(item) {
  const title = String(item.title || '').trim().slice(0, 200);
  if (!title) throw new Error('할 일을 입력해주세요.');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const row = [Utilities.getUuid(), title, String(item.note || '').slice(0, 2000), String(item.due || ''), false, Date.now(), ''];
    sh.appendRow(row);
    sh.getRange(sh.getLastRow(), 4).setNumberFormat('@').setValue(row[3]);
  } finally { lock.releaseLock(); }
  return readAll_();
}

function toggleTodo(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const r = findRow_(id);
    if (r > 0) {
      const sh = getSheet_();
      const done = sh.getRange(r, 5).getValue() === true;
      sh.getRange(r, 5, 1, 3).setValues([[!done, sh.getRange(r, 6).getValue(), done ? '' : Date.now()]]);
    }
  } finally { lock.releaseLock(); }
  return readAll_();
}

function deleteTodo(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { const r = findRow_(id); if (r > 0) getSheet_().deleteRow(r); }
  finally { lock.releaseLock(); }
  return readAll_();
}

function clearDone() {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const values = sh.getDataRange().getValues();
    for (let i = values.length - 1; i >= 1; i--) if (values[i][4] === true) sh.deleteRow(i + 1);
  } finally { lock.releaseLock(); }
  return readAll_();
}

/* ---------- 아침 리마인더 ---------- */

function sendDailyReminder() {
  const open = readAll_().filter(t => !t.done);
  if (!open.length) return; // 남은 일이 없으면 보내지 않음

  const now = new Date();
  const today = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  const dayNames = ['일', '월', '화', '수', '목', '금', '토'];
  const dow = dayNames[Number(Utilities.formatDate(now, TZ, 'u')) % 7];
  const sortFn = (a, b) => (a.due || '9999') === (b.due || '9999')
    ? a.createdAt - b.createdAt : ((a.due || '9999') < (b.due || '9999') ? -1 : 1);

  const groups = [
    ['마감 지남', open.filter(t => t.due && t.due < today)],
    ['오늘 마감', open.filter(t => t.due === today)],
    ['그 외', open.filter(t => !t.due || t.due > today)],
  ].filter(g => g[1].length).map(g => [g[0], g[1].sort(sortFn)]);

  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const appUrl = ScriptApp.getService().getUrl() || '';

  let html = '<div style="font-family:-apple-system,\'Apple SD Gothic Neo\',\'Malgun Gothic\',sans-serif;color:#1b2430;max-width:560px;line-height:1.6">'
    + '<h2 style="margin:0 0 12px">할 일 리마인더 · 미완료 ' + open.length + '개</h2>';
  let text = '할 일 리마인더 · 미완료 ' + open.length + '개\n';
  groups.forEach(([name, items]) => {
    const color = name === '그 외' ? '#5f6b7a' : '#b4421d';
    html += '<h3 style="font-size:14px;color:' + color + ';margin:18px 0 6px">' + name + ' (' + items.length + ')</h3><ul style="padding-left:18px;margin:0">';
    text += '\n[' + name + ']\n';
    items.forEach(t => {
      html += '<li style="margin-bottom:6px"><b>' + esc(t.title) + '</b>'
        + (t.due ? ' <span style="color:#5f6b7a;font-size:13px">· 마감 ' + esc(t.due) + '</span>' : '')
        + (t.note ? '<div style="color:#5f6b7a;font-size:13px;white-space:pre-wrap">' + esc(t.note) + '</div>' : '')
        + '</li>';
      text += '- ' + t.title + (t.due ? ' (마감 ' + t.due + ')' : '') + (t.note ? '\n  ' + t.note : '') + '\n';
    });
    html += '</ul>';
  });
  if (appUrl) { html += '<p style="margin-top:20px"><a href="' + appUrl + '" style="color:#2348b8">메모장 열기 →</a></p>'; text += '\n메모장 열기: ' + appUrl + '\n'; }
  html += '</div>';

  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: '[할 일 리마인더] ' + today.replace(/-/g, '.') + ' (' + dow + ') · 미완료 ' + open.length + '개',
    body: text,
    htmlBody: html,
  });
}
