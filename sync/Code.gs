// workout-log: 운동 사이트(psojeong.github.io/workout)의 출석·완료 기록 저장소
const SHEET = '기록';

function sh_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET, 0);
    s.appendRow(['날짜', '출석 도장 각도', '운동 ID', '운동 이름']);
    s.setFrozenRows(1);
  }
  return s;
}

function read_() {
  const rows = sh_().getDataRange().getDisplayValues().slice(1);
  const out = { visits: {}, done: {} };
  rows.forEach(function (r) {
    if (!r[0]) return;
    if (r[1] !== '') out.visits[r[0]] = Number(r[1]);
    if (r[2]) out.done[r[0]] = r[2];
  });
  return out;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_(read_());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const s = sh_();
    const dates = s.getRange(1, 1, s.getLastRow(), 1).getDisplayValues().map(function (r) { return r[0]; });
    (body.entries || []).slice(0, 400).forEach(function (en) {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(en.date)) return;
      let row = dates.indexOf(en.date) + 1;
      if (!row) {
        s.appendRow(["'" + en.date, '', '', '']);
        row = s.getLastRow();
        dates.push(en.date);
      }
      if (en.visit !== undefined && en.visit !== null && s.getRange(row, 2).getDisplayValue() === '') {
        s.getRange(row, 2).setValue(Number(en.visit) || 0);
      }
      if (en.done) {
        s.getRange(row, 3, 1, 2).setValues([[String(en.done).slice(0, 20), String(en.doneName || '').slice(0, 60)]]);
      }
    });
    return json_(read_());
  } finally {
    lock.releaseLock();
  }
}
