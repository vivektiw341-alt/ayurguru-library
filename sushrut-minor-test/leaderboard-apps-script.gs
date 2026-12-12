// Sushrut Samhita Minor Test — leaderboard backend (Google Apps Script)
// Mobile numbers are stored in the sheet only and are never returned to the website.
// Setup: Google Sheet > Extensions > Apps Script > paste this > Deploy > New deployment >
// type "Web app", Execute as "Me", Who has access "Anyone" > Deploy > copy the /exec URL
// and paste it into LB_URL in index.html.
const SHEET = 'Results';
function sh_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(['Time','Test','Name','Mobile','Score','Total','Seconds','Id']); }
  if (s.getRange(1, 4).getValue() !== 'Mobile') s.getRange(1, 4).setValue('Mobile');
  return s;
}
function clean_(v, n) { v = String(v == null ? '' : v).slice(0, n); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function board_(test) {
  return sh_().getDataRange().getValues().slice(1)
    .filter(r => r[1] === test)
    .map(r => ({ name: r[2], score: Number(r[4]), total: Number(r[5]), sec: Number(r[6]), id: String(r[7]) }))
    .sort((a, b) => b.score - a.score || a.sec - b.sec);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e) {
  const b = board_(String(e.parameter.test || ''));
  return out_({ total: b.length, top: b.slice(0, 100) });
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const test = clean_(d.test, 30), id = clean_(d.id, 40);
  const total = Math.max(0, Math.min(Number(d.total) || 0, 1000));
  const score = Math.max(-total, Math.min(Number(d.score) || 0, total));
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { sh_().appendRow([new Date(), test, clean_(d.name, 40), clean_(d.mobile, 15), score, total, Math.max(0, Number(d.sec) || 0), id]); }
  finally { lock.releaseLock(); }
  const b = board_(test);
  return out_({ total: b.length, rank: b.findIndex(r => r.id === id) + 1, top: b.slice(0, 100) });
}
