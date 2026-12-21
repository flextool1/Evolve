/** BNI EVOLVE pre-meeting attendance - 24 December 2026
 *  Paste into Extensions > Apps Script of the Google Sheet that holds the "Members" tab. */
const CLOSE_AT = new Date('2026-12-24T07:00:00+05:30'); // change the cut-off here
const MAX_TRIES = 5; // wrong PINs allowed per name in 15 minutes
const STATUSES = ['Attending', 'Substitute', 'Absent'];

/** Run once: creates the Responses and Summary tabs. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const members = readMembers_();
  if (ss.getSheetByName('Responses')) throw new Error('Responses tab already exists. Delete it first if you want to start again.');
  const res = ss.insertSheet('Responses');
  const rows = members.map(m => [m.name, m.team, 'No response', '', '']);
  res.getRange(1, 1, 1, 5).setValues([['Name', 'Power Team', 'Status', 'Substitute Name', 'Submitted At']]).setFontWeight('bold');
  res.getRange(2, 1, rows.length, 5).setValues(rows);
  res.setFrozenRows(1);
  res.autoResizeColumns(1, 5);
  const sum = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  const list = STATUSES.concat('No response');
  sum.getRange(1, 1, 1, 2).setValues([['Status', 'Members']]).setFontWeight('bold');
  sum.getRange(2, 1, list.length, 2).setValues(list.map((s, i) => [s, '=COUNTIF(Responses!C:C,A' + (i + 2) + ')']));
  const teams = [...new Set(members.map(m => m.team))];
  sum.getRange(8, 1, 1, 5).setValues([['Power Team'].concat(list)]).setFontWeight('bold');
  sum.getRange(9, 1, teams.length, 5).setValues(teams.map((t, i) => [t].concat(
    ['B', 'C', 'D', 'E'].map(c => '=COUNTIFS(Responses!$B:$B,$A' + (i + 9) + ',Responses!$C:$C,' + c + '$8)'))));
  sum.autoResizeColumns(1, 5);
}

function readMembers_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Members');
  if (!sh) throw new Error('No "Members" tab. Import the Excel file first.');
  const v = sh.getDataRange().getDisplayValues();
  const col = h => { const i = v[0].indexOf(h); if (i < 0) throw new Error('Missing column ' + h); return i; };
  const n = col('Name'), t = col('Power Team'), p = col('PIN');
  return v.slice(1).filter(r => r[n]).map(r => ({ name: r[n].trim(), team: r[t], pin: r[p].trim() }));
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    if (new Date() > CLOSE_AT) return reply_(false, 'Responses for this meeting are closed.');
    if (STATUSES.indexOf(d.status) < 0) return reply_(false, 'Please choose Attending, Substitute or Absent.');
    const member = readMembers_().find(m => m.name === String(d.name));
    if (!member) return reply_(false, 'Name not found.');
    const cache = CacheService.getScriptCache();
    const key = 'tries_' + member.name;
    const tries = Number(cache.get(key) || 0);
    if (tries >= MAX_TRIES) return reply_(false, 'Too many wrong PINs. Try again after 15 minutes.');
    if (String(d.pin).trim() !== member.pin) {
      cache.put(key, String(tries + 1), 900);
      return reply_(false, 'Wrong PIN. Please check your WhatsApp message.');
    }
    cache.remove(key);
    const sh = SpreadsheetApp.getActive().getSheetByName('Responses');
    const names = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(r => r[0]);
    const row = names.indexOf(member.name) + 1;
    if (row < 2) return reply_(false, 'Name missing in Responses tab. Please inform the coordinator.');
    let sub = d.status === 'Substitute' ? String(d.substitute || '').trim().slice(0, 60) : '';
    if (/^[=+\-@]/.test(sub)) sub = "'" + sub; // never let typed text become a formula
    sh.getRange(row, 3, 1, 3).setValues([[d.status, sub, new Date()]]);
    return reply_(true, 'Thank you ' + member.name + '. Recorded: ' + d.status + '.');
  } catch (err) {
    console.error(err);
    return reply_(false, 'Could not save. Please try again.');
  } finally {
    lock.releaseLock();
  }
}

function reply_(ok, message) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok, message: message }))
    .setMimeType(ContentService.MimeType.JSON);
}
