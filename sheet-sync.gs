// Google Apps Script for the house-hunt Sheet: lets the website hide a house
// for every device by ticking column Y (ตัดออก) of tab 'บ้าน'.
//
// Setup (once): open the Google Sheet > Extensions > Apps Script, paste this
// file, then Deploy > New deployment > type "Web app", Execute as "Me",
// Who has access "Anyone". Copy the Web app URL into SYNC in index.html.
//
// GET <url>                      -> {"hidden": ["BK003", ...]}
// GET <url>?id=BK003&hide=1      -> ticks column Y for BK003, then returns the list
// GET <url>?id=BK003&hide=0      -> unticks it

const TAB = 'บ้าน';
const COL_HIDE = 25; // column Y

function doGet(e) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
  const n = Math.max(sh.getLastRow() - 1, 0);
  const ids = n ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()) : [];
  const p = (e && e.parameter) || {};
  if (/^BK\d{3,}$/.test(p.id || '') && (p.hide === '1' || p.hide === '0')) {
    const i = ids.indexOf(p.id);
    if (i >= 0) sh.getRange(i + 2, COL_HIDE).setValue(p.hide === '1');
  }
  const y = n ? sh.getRange(2, COL_HIDE, n, 1).getValues() : [];
  const hidden = ids.filter((id, i) => id && (y[i][0] === true || String(y[i][0]).toUpperCase() === 'TRUE'));
  return ContentService.createTextOutput(JSON.stringify({ hidden }))
    .setMimeType(ContentService.MimeType.JSON);
}
