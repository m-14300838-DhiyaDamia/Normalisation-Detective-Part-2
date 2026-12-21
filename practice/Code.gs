// Normalisation Detective · Topic 6 Step-by-Step Practice — Google Apps Script (Web App)
// Sheet data: https://docs.google.com/spreadsheets/d/1ww65BcPqubJlEJ-DRlxRkXwz69lPmRVIJK7wPe6BFQw
// Deploy: Extensions > Apps Script > paste this > Deploy > New deployment > Web app
//   Execute as: Me    Who has access: Anyone
// Copy the Web App URL (ends with /exec) into SHEET_URL at the top of the HTML script.

const SHEET_ID = '1ww65BcPqubJlEJ-DRlxRkXwz69lPmRVIJK7wPe6BFQw';
const TAB = 'Students T6P2 Practice';
const HEAD = ['Time', 'Matric', 'Name', 'Section', 'Avatar', 'XP', 'FirstTryOK', 'FirstTryTotal', 'Solved', 'Of', 'Rank'];

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(TAB);
  if (!sh) { sh = ss.insertSheet(TAB); sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.action !== 'save') return ContentService.createTextOutput('ignored');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(), data = sh.getDataRange().getValues();
    const row = [d.time, d.matric, d.name, d.section, d.avatar, d.xp, d.ok, d.total, d.solved, d.of, d.rank];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]).toUpperCase() === String(d.matric).toUpperCase()) {
        sh.getRange(i + 1, 1, 1, row.length).setValues([row]);   // update the same student
        return ContentService.createTextOutput('updated');
      }
    }
    sh.appendRow(row);
    return ContentService.createTextOutput('saved');
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  if (!e.parameter || e.parameter.action !== 'board') return ContentService.createTextOutput('ok');
  const data = sheet_().getDataRange().getValues().slice(1);
  const rows = data.map(r => ({ matric: r[1], name: r[2], section: r[3], avatar: r[4], xp: r[5], solved: r[8], of: r[9] }))
    .sort((a, b) => b.xp - a.xp);   // semua pelajar (tiada had)
  return ContentService.createTextOutput(JSON.stringify({ rows: rows })).setMimeType(ContentService.MimeType.JSON);
}
