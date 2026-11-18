/**
 * 할 일 메모장 — Google Apps Script 버전
 * - 데이터: 내 Google Drive의 스프레드시트 "할 일 메모장 데이터"
 * - 화면: 웹 앱 (Index.html)
 * - 리마인더: 매일 오전 7시(Asia/Seoul) 미완료 항목을 내 Gmail로 발송
 *
 * 이 파일 하나만 Apps Script 편집기에 붙여넣으면 됩니다 (화면 HTML 포함).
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
  return HtmlService.createHtmlOutput(PAGE_HTML)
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

/* ---------- 화면 (HTML) ---------- */

const PAGE_HTML = `<!DOCTYPE html>
<html lang="ko">
<head>
<base target="_top">
<meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500&family=IBM+Plex+Sans+KR:wght@400;500;700&display=swap">
<style>
/* Layout: one narrow ledger column — composer on top, open items, then a folded "done" pile. */
:root {
  --bg: #eef1f4;
  --paper: #ffffff;
  --ink: #1b2430;
  --muted: #5f6b7a;
  --line: #d6dce4;
  --accent: #2348b8;
  --accent-soft: #e3e9fa;
  --warn: #b4421d;
  --warn-soft: #fbe9e2;
  --ok: #2f7a4f;
  --font-body: "IBM Plex Sans KR", "Apple SD Gothic Neo", "Malgun Gothic", system-ui, sans-serif;
  --font-mono: "IBM Plex Mono", ui-monospace, Menlo, monospace;
}
@media (prefers-color-scheme: dark) {
  :root:not([data-theme="light"]) {
    --bg: #12161c; --paper: #1a2029; --ink: #e6ebf2; --muted: #95a1b2; --line: #2c3542;
    --accent: #8aa6ff; --accent-soft: #232f4d; --warn: #ff9a73; --warn-soft: #3a2420; --ok: #7fcf9d;
    color-scheme: dark;
  }
}
:root[data-theme="dark"] {
  --bg: #12161c; --paper: #1a2029; --ink: #e6ebf2; --muted: #95a1b2; --line: #2c3542;
  --accent: #8aa6ff; --accent-soft: #232f4d; --warn: #ff9a73; --warn-soft: #3a2420; --ok: #7fcf9d;
  color-scheme: dark;
}
* { box-sizing: border-box; }
body {
  background: var(--bg); color: var(--ink); font-family: var(--font-body); font-size: 15px; line-height: 1.55;
  padding-left: max(16px, env(safe-area-inset-left, 0px));
  padding-right: max(16px, env(safe-area-inset-right, 0px));
  padding-block: 28px 48px;
}
.wrap { max-width: 640px; margin: 0 auto; display: flex; flex-direction: column; gap: 20px; }
header { display: flex; flex-wrap: wrap; align-items: end; justify-content: space-between; gap: 8px 16px; }
h1 { font-size: 1.6rem; margin: 0; letter-spacing: -0.01em; text-wrap: balance; }
.today { font-family: var(--font-mono); color: var(--muted); font-size: 0.85rem; }
.reminder {
  display: flex; align-items: center; gap: 10px; font-size: 0.88rem; color: var(--muted);
  border: 1px dashed var(--line); border-radius: 10px; padding: 8px 12px;
}
.reminder b { font-family: var(--font-mono); color: var(--accent); font-weight: 500; }
form.compose {
  background: var(--paper); border: 1px solid var(--line); border-radius: 12px; padding: 14px;
  display: flex; flex-direction: column; gap: 10px;
}
input, textarea {
  font: inherit; color: var(--ink); background: transparent; border: 1px solid var(--line);
  border-radius: 8px; padding: 9px 11px; width: 100%;
}
input:focus-visible, textarea:focus-visible, button:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
textarea { resize: vertical; min-height: 44px; }
.row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
.row label { font-size: 0.85rem; color: var(--muted); display: flex; align-items: center; gap: 8px; }
.row input[type=date] { width: auto; font-family: var(--font-mono); font-size: 0.85rem; padding: 6px 8px; }
.spacer { flex: 1; }
button {
  font: inherit; cursor: pointer; border-radius: 8px; border: 1px solid transparent; padding: 8px 16px;
}
.primary { background: var(--accent); color: var(--paper); font-weight: 700; }
.primary:disabled { opacity: .5; cursor: default; }
.ghost { background: transparent; color: var(--muted); border-color: var(--line); padding: 4px 10px; font-size: 0.82rem; }
.ghost:hover { color: var(--ink); }
.section-head { display: flex; align-items: baseline; justify-content: space-between; gap: 8px; }
h2 { font-size: 0.82rem; letter-spacing: 0.08em; text-transform: uppercase; color: var(--muted); margin: 0; }
.count { font-family: var(--font-mono); font-size: 0.85rem; color: var(--muted); font-variant-numeric: tabular-nums; }
ul.list { list-style: none; margin: 0; padding: 0; background: var(--paper); border: 1px solid var(--line); border-radius: 12px; }
ul.list li { display: grid; grid-template-columns: 28px 1fr auto; gap: 10px; padding: 12px 14px; border-top: 1px solid var(--line); align-items: start; }
ul.list li:first-child { border-top: 0; }
.check {
  width: 22px; height: 22px; border-radius: 6px; border: 2px solid var(--muted); background: transparent;
  padding: 0; margin-top: 2px; display: grid; place-items: center; color: var(--paper);
}
.check:hover { border-color: var(--accent); }
li.done .check { background: var(--ok); border-color: var(--ok); }
.body { min-width: 0; }
.title { font-weight: 500; overflow-wrap: anywhere; }
li.done .title { text-decoration: line-through; color: var(--muted); }
.note { color: var(--muted); font-size: 0.88rem; white-space: pre-wrap; overflow-wrap: anywhere; margin-top: 2px; }
.meta { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 6px; }
.chip { font-family: var(--font-mono); font-size: 0.75rem; padding: 1px 8px; border-radius: 999px; background: var(--accent-soft); color: var(--accent); }
.chip.late { background: var(--warn-soft); color: var(--warn); }
.del { background: transparent; color: var(--muted); padding: 2px 6px; font-size: 0.8rem; }
.del:hover { color: var(--warn); }
.empty { padding: 26px 16px; text-align: center; color: var(--muted); font-size: 0.92rem; }
.status { font-size: 0.85rem; color: var(--warn); }
details summary { cursor: pointer; list-style: none; }
details summary::-webkit-details-marker { display: none; }
details[open] summary { margin-bottom: 8px; }
@media (prefers-reduced-motion: no-preference) { .check { transition: background .15s, border-color .15s; } }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>할 일 메모장</h1>
    <span class="today" id="today"></span>
  </header>

  <div class="reminder">⏰ <span>매일 <b>오전 7:00 (KST)</b>, 아직 완료하지 않은 항목을 Gmail로 보내드려요.</span></div>

  <form class="compose" id="compose" autocomplete="off">
    <input id="f-title" maxlength="200" placeholder="기억해야 할 일을 적어주세요" aria-label="할 일">
    <textarea id="f-note" rows="2" maxlength="2000" placeholder="메모 (선택)" aria-label="메모"></textarea>
    <div class="row">
      <label for="f-due">마감일 <input type="date" id="f-due"></label>
      <span class="spacer"></span>
      <button class="primary" id="f-add" type="submit">추가</button>
    </div>
    <div class="status" id="status" hidden></div>
  </form>

  <section>
    <div class="section-head"><h2>진행 중</h2><span class="count" id="open-count"></span></div>
    <ul class="list" id="open-list" style="margin-top:8px">
      <li style="display:block"><div class="empty" id="open-empty">메모를 불러오는 중…</div></li>
    </ul>
  </section>

  <section>
    <details id="done-box">
      <summary class="section-head"><h2>완료함 ▸</h2><span class="count" id="done-count"></span></summary>
      <ul class="list" id="done-list"></ul>
      <div class="row" style="margin-top:8px"><span class="spacer"></span><button class="ghost" id="clear-done" type="button">완료 항목 모두 지우기</button></div>
    </details>
  </section>
</div>

<script>
(function () {
  const $ = (id) => document.getElementById(id);
  const pad = (n) => String(n).padStart(2, "0");
  const todayStr = () => { const d = new Date(); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); };
  const days = ["일", "월", "화", "수", "목", "금", "토"];
  $("today").textContent = todayStr().replace(/-/g, ".") + " (" + days[new Date().getDay()] + ")";

  let items = [], clearArmed = false;
  function showStatus(msg) { const s = $("status"); s.textContent = msg; s.hidden = !msg; }

  // 서버 함수 호출 → 최신 목록을 받아 다시 그림
  function call(fn, arg) {
    return new Promise((resolve, reject) => {
      google.script.run
        .withSuccessHandler((list) => { items = list || []; render(); showStatus(""); resolve(); })
        .withFailureHandler((e) => { showStatus((e && e.message) || "저장하지 못했어요. 다시 시도해주세요."); reject(e); })
        [fn](arg);
    });
  }

  function dueChip(due, done) {
    if (!due) return null;
    const c = document.createElement("span"); c.className = "chip"; const t = todayStr();
    if (!done && due < t) { c.classList.add("late"); c.textContent = "지남 · " + due; }
    else if (!done && due === t) { c.classList.add("late"); c.textContent = "오늘 마감"; }
    else c.textContent = "마감 " + due;
    return c;
  }

  function renderItem(it) {
    const li = document.createElement("li"); if (it.done) li.classList.add("done");
    const chk = document.createElement("button"); chk.type = "button"; chk.className = "check";
    chk.setAttribute("aria-label", it.done ? "미완료로 되돌리기" : "완료로 표시");
    chk.textContent = it.done ? "✓" : "";
    chk.onclick = () => { it.done = !it.done; render(); call("toggleTodo", it.id).catch(() => {}); };
    const body = document.createElement("div"); body.className = "body";
    const title = document.createElement("div"); title.className = "title"; title.textContent = it.title; body.appendChild(title);
    if (it.note) { const n = document.createElement("div"); n.className = "note"; n.textContent = it.note; body.appendChild(n); }
    const meta = document.createElement("div"); meta.className = "meta";
    const chip = dueChip(it.due, it.done); if (chip) meta.appendChild(chip);
    if (it.createdAt) { const c = document.createElement("span"); c.className = "chip"; c.style.background = "transparent"; c.style.color = "var(--muted)"; const d = new Date(it.createdAt); c.textContent = "작성 " + (d.getMonth() + 1) + "/" + d.getDate(); meta.appendChild(c); }
    if (meta.childNodes.length) body.appendChild(meta);
    const del = document.createElement("button"); del.type = "button"; del.className = "del"; del.textContent = "삭제";
    del.onclick = () => {
      if (del.dataset.armed) { items = items.filter((x) => x.id !== it.id); render(); call("deleteTodo", it.id).catch(() => {}); }
      else { del.dataset.armed = "1"; del.textContent = "정말 삭제?"; setTimeout(() => { delete del.dataset.armed; del.textContent = "삭제"; }, 3000); }
    };
    li.append(chk, body, del);
    return li;
  }

  function render() {
    const open = items.filter((i) => !i.done).sort((a, b) => { const ad = a.due || "9999", bd = b.due || "9999"; return ad === bd ? a.createdAt - b.createdAt : ad < bd ? -1 : 1; });
    const done = items.filter((i) => i.done).sort((a, b) => (b.doneAt || 0) - (a.doneAt || 0));
    const ol = $("open-list"); ol.replaceChildren();
    if (!open.length) {
      const li = document.createElement("li"); li.style.display = "block";
      const e = document.createElement("div"); e.className = "empty";
      e.textContent = done.length ? "남은 일이 없어요. 오늘도 수고했어요!" : "아직 메모가 없어요. 위 칸에 첫 할 일을 적어보세요.";
      li.appendChild(e); ol.appendChild(li);
    } else open.forEach((i) => ol.appendChild(renderItem(i)));
    $("open-count").textContent = open.length + "개";
    $("done-count").textContent = done.length + "개";
    const dl = $("done-list"); dl.replaceChildren(); done.forEach((i) => dl.appendChild(renderItem(i)));
    $("clear-done").hidden = !done.length;
  }

  $("compose").addEventListener("submit", (e) => {
    e.preventDefault();
    const title = $("f-title").value.trim();
    if (!title) { $("f-title").focus(); return; }
    $("f-add").disabled = true;
    call("addTodo", { title, note: $("f-note").value.trim(), due: $("f-due").value || "" })
      .then(() => { $("f-title").value = ""; $("f-note").value = ""; $("f-due").value = ""; $("f-title").focus(); })
      .catch(() => {})
      .finally(() => { $("f-add").disabled = false; });
  });

  $("clear-done").onclick = () => {
    const btn = $("clear-done");
    if (!clearArmed) { clearArmed = true; btn.textContent = "한 번 더 누르면 삭제돼요"; setTimeout(() => { clearArmed = false; btn.textContent = "완료 항목 모두 지우기"; }, 3000); return; }
    clearArmed = false; btn.textContent = "완료 항목 모두 지우기";
    call("clearDone").catch(() => {});
  };

  call("listTodos").catch(() => { const e = $("open-empty"); if (e) e.textContent = "메모를 불러오지 못했어요. 새로고침해 주세요."; });
})();
</script>
</body>
</html>
`;
