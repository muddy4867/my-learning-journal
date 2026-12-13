// 기록의 서재 ↔ 「한능검 심화 날짜별 공부 계획」 시트 연결
// 시트의 '공부 계획' 탭을 앱에 보여 주고, 앱에서 바꾼 완료 체크·날짜·단계·공부 내용을 같은 줄에 적습니다.
// 줄을 지우거나 새로 만들지 않습니다. 바꾸기 전에 그 줄이 앱이 알던 내용과 같은지 먼저 확인합니다.
//
// 설치 방법은 저장소의 apps-script/설치방법.md 를 보세요.

var SHEET_ID = '1MJCZgYirQ3U9YtpvgnUXczJy4WOtYo0SuTIg2Gbwprw';
var TAB = '공부 계획';
var KEY = '여기에-나만-아는-암호';   // 기록의 서재 「시트 연결」 칸에 같은 암호를 넣어 주세요 (바꾸면 앱에도 다시 넣기)

var COLS = { date: ['날짜'], day: ['요일'], stage: ['단계'], content: ['공부 내용'], done: ['완료', '완료 체크'] };
var DAYS = ['일', '월', '화', '수', '목', '금', '토'];

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!p.key) return ContentService.createTextOutput('기록의 서재 시트 연결 주소입니다. 이 주소를 기록의 서재 「시트 연결」 칸에 붙여넣어 주세요.');
  if (p.key !== KEY) return json({ ok: false, error: 'key' });
  try {
    return json({ ok: true, rows: readRows(open()) });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var out = { ok: false };
  try {
    var b = JSON.parse(e.postData.contents);
    if (b.key !== KEY) return json({ ok: false, error: 'key' });
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var t = open();
      out.applied = [];
      out.conflicts = [];
      (b.edits || []).forEach(function (ed) {
        if (applyEdit(t, ed)) out.applied.push(ed.id); else out.conflicts.push(ed.id);
      });
      SpreadsheetApp.flush();
      out.rows = readRows(t);
      out.ok = true;
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    out.error = String(err);
  }
  return json(out);
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 탭과 열 위치를 찾습니다 (열 순서가 바뀌어도 첫 줄 제목으로 찾아요)
function open() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(TAB);
  if (!sh) throw new Error('「' + TAB + '」 탭이 없어요');
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
  var col = {};
  Object.keys(COLS).forEach(function (k) {
    for (var i = 0; i < head.length; i++) if (COLS[k].indexOf(head[i]) >= 0) { col[k] = i + 1; break; }
  });
  ['date', 'content', 'done'].forEach(function (k) { if (!col[k]) throw new Error('「' + COLS[k][0] + '」 열을 찾지 못했어요'); });
  return { sh: sh, tz: ss.getSpreadsheetTimeZone(), col: col };
}

function ymd(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v).trim();
}

function readRows(t) {
  var last = t.sh.getLastRow();
  if (last < 2) return [];
  var width = t.sh.getLastColumn();
  var vals = t.sh.getRange(2, 1, last - 1, width).getValues();
  var rows = [];
  vals.forEach(function (r, i) {
    var row = toRow(t, r, i + 2);
    if (row.date || row.content) rows.push(row);
  });
  return rows;
}

function toRow(t, r, n) {
  var c = t.col;
  var done = r[c.done - 1];
  return {
    row: n,
    date: ymd(r[c.date - 1], t.tz),
    day: c.day ? String(r[c.day - 1]).trim() : '',
    stage: c.stage ? String(r[c.stage - 1]).trim() : '',
    content: String(r[c.content - 1]).trim(),
    done: done === true || String(done).toUpperCase() === 'TRUE'
  };
}

// ed = { id, row, expect: { date, content }, set: { date?, stage?, content?, done? } }
function applyEdit(t, ed) {
  var n = Number(ed.row);
  if (!(n >= 2) || n > t.sh.getLastRow()) return false;
  var now = toRow(t, t.sh.getRange(n, 1, 1, t.sh.getLastColumn()).getValues()[0], n);
  var ex = ed.expect || {};
  if (now.date !== ex.date || now.content !== ex.content) return false;   // 그사이 시트에서 줄이 바뀜 → 건드리지 않음
  var s = ed.set || {};
  if ('done' in s) t.sh.getRange(n, t.col.done).setValue(!!s.done);
  if ('content' in s) t.sh.getRange(n, t.col.content).setValue(String(s.content));
  if ('stage' in s && t.col.stage) t.sh.getRange(n, t.col.stage).setValue(String(s.stage));
  if ('date' in s) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s.date));
    if (!m) return false;
    // 시간대와 상관없이 같은 날짜가 되도록 날짜 일련번호로 적습니다
    var serial = (Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000;
    var cell = t.sh.getRange(n, t.col.date);
    if (!/[yd]/i.test(cell.getNumberFormat())) cell.setNumberFormat('yyyy-mm-dd');
    cell.setValue(serial);
    if (t.col.day) t.sh.getRange(n, t.col.day).setValue(DAYS[new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])).getUTCDay()]);
  }
  return true;
}
