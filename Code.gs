/**
 * Deborah & Praise · RSVP endpoint
 * Paste into the Google Sheet: Extensions > Apps Script > Code.gs
 * 1. Run setup() once (authorise when asked).
 * 2. Deploy > New deployment > Web app
 *      Execute as: Me    Who has access: Anyone
 * 3. Copy the /exec URL into SHEET_URL in the website.
 * After editing this code: Deploy > Manage deployments > Edit > Version: New version
 * (keeps the same URL; a brand-new deployment gives a new URL).
 */

const SHEET = 'RSVPs';
const HEAD = ['Received', 'Name', 'Phone', 'Attending', 'Ceremony', 'Reception', 'Guests', 'Dietary', 'Song', 'Note', 'Times updated'];
const NOTIFY_EMAIL = '';   // e.g. 'deborah@example.com' to get an email for every reply; leave '' for none

/** Run once from the editor: creates the RSVPs tab and a Summary tab with live totals. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#f3e9d6');
  sh.setFrozenRows(1);
  sh.getRange('C:C').setNumberFormat('@');           // keep leading zeros on phone numbers
  sh.getRange('A:A').setNumberFormat('d mmm yyyy, hh:mm');

  const sum = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  sum.clear();
  sum.getRange('A1:B7').setValues([
    ['Replies received', `=COUNTA(${SHEET}!B2:B)`],
    ['Accepted (replies)', `=COUNTIF(${SHEET}!D2:D,"Yes")`],
    ['Declined (replies)', `=COUNTIF(${SHEET}!D2:D,"No")`],
    ['Total guests coming', `=SUMIF(${SHEET}!D2:D,"Yes",${SHEET}!G2:G)`],
    ['Guests at ceremony', `=SUMIFS(${SHEET}!G2:G,${SHEET}!D2:D,"Yes",${SHEET}!E2:E,"Yes")`],
    ['Guests at reception', `=SUMIFS(${SHEET}!G2:G,${SHEET}!D2:D,"Yes",${SHEET}!F2:F,"Yes")`],
    ['With dietary needs', `=COUNTIF(${SHEET}!H2:H,"?*")`]
  ]);
  sum.getRange('A1:A7').setFontWeight('bold');
  sum.autoResizeColumn(1);
}

/** Lets you open the /exec URL in a browser to check it is live. */
function doGet() {
  return json_({ ok: true, message: 'RSVP endpoint is live' });
}

/** Receives each RSVP from the website. */
function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return json_({ ok: true });         // honeypot: bots fill hidden fields, people don't

  // Everything that doesn't touch the sheet happens before queueing, so each reply holds the queue briefly
  const raw = String(p.name || '').trim().replace(/\s+/g, ' ').slice(0, 120);
  if (raw.length < 2) return json_({ ok: false, error: 'Please enter your name.' });
  const name = text_(raw, 120);
  const yes = p.attending === 'yes';
  const row = [
    new Date(),
    name,
    text_(p.phone, 30),
    yes ? 'Yes' : 'No',
    yes && p.ceremony === '1' ? 'Yes' : 'No',
    yes && p.reception === '1' ? 'Yes' : 'No',
    yes ? Math.min(Math.max(parseInt(p.guests, 10) || 1, 1), 10) : 0,
    yes ? text_(p.diet, 300) : '',
    yes ? text_(p.song, 200) : '',
    text_(p.note, 1000)
  ];

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return json_({ ok: false, busy: true, error: 'Server busy, please try again.' });
  let found = -1;
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
    // Same guest replying again? Find their row by name (fast search, ignores upper/lower case)
    const hit = sh.getRange('B2:B').createTextFinder(raw).matchEntireCell(true).matchCase(false).findNext();
    if (hit) {
      found = hit.getRow();
      const updates = (Number(sh.getRange(found, 11).getValue()) || 0) + 1;
      sh.getRange(found, 1, 1, HEAD.length).setValues([row.concat(updates)]);
    } else {
      sh.appendRow(row.concat(0));
    }
    SpreadsheetApp.flush();                            // make sure the write lands before the next reply starts
  } catch (err) {
    return json_({ ok: false, busy: true, error: 'Server busy, please try again.' });
  } finally {
    lock.releaseLock();
  }

  // The alert email is sent after leaving the queue, so it never slows other guests down
  if (NOTIFY_EMAIL) try {
    MailApp.sendEmail(NOTIFY_EMAIL,
      `RSVP: ${raw} ${yes ? 'accepts' : 'declines'}${found > 0 ? ' (updated)' : ''}`,
      HEAD.slice(1, 10).map((h, i) => `${h}: ${String(row[i + 1]).replace(/^'/, '')}`).join('\n'));
  } catch (mailErr) { /* daily email quota reached: the reply is already saved */ }

  return json_({ ok: true, updated: found > 0 });
}

/** Trims, limits length, and forces plain text so "=..." or "0771..." is never turned into a formula or number. */
function text_(v, max) {
  const s = String(v || '').trim().slice(0, max);
  return s ? "'" + s : '';
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────────── Guest list & personalised invites ─────────────
 * Run setupGuests() once. Then type each guest's name (column A) and phone (column B).
 * Column C builds their personal link, column D a one-tap WhatsApp message,
 * columns F–H show whether they have replied (matched by name from the RSVPs tab).
 * Edit the site address in J1 and the message in J2 at any time; every row updates.
 */
function setupGuests() {
  const ss = SpreadsheetApp.getActive();
  const g = ss.getSheetByName('Guests') || ss.insertSheet('Guests', 0);
  g.clear();
  g.getRange('A1:H1').setValues([['Guest name(s)', 'Phone', 'Personal link', 'Send', 'Sent', 'Replied', 'Attending', 'Guests']])
    .setFontWeight('bold').setBackground('#f3e9d6');
  g.setFrozenRows(1);
  g.getRange('B:B').setNumberFormat('@');
  g.getRange('I1:I2').setValues([['Site address'], ['Message ({name}, {link})']]).setFontWeight('bold');
  g.getRange('J1').setValue('https://deborah-and-praise.pages.dev/');
  g.getRange('J2').setValue('Dear {name},\n\nTogether with their families, Deborah and Praise joyfully invite you to celebrate their wedding on Saturday 3 April 2027 at Elephant Hills, Victoria Falls.\n\nOpen your personal invitation and RSVP here:\n{link}\n\nWith love,\nDeborah & Praise');

  const slug = 'REGEXREPLACE(REGEXREPLACE(LOWER(TRIM(A2:A)),"&","and"),"[^a-z0-9]+","-")';
  const digits = 'REGEXREPLACE(B2:B&"","[^0-9]","")';
  const phone = `IF(LEFT(${digits})="0","263"&MID(${digits},2,20),${digits})`;
  const msg = 'SUBSTITUTE(SUBSTITUTE($J$2,"{name}",TRIM(A2:A)),"{link}",C2:C)';
  const rs = 'LOWER(TRIM(RSVPs!B2:B))';

  g.getRange('C2').setFormula(`=ARRAYFORMULA(IF(A2:A="","",$J$1&"#for-"&${slug}))`);
  g.getRange('D2').setFormula(`=ARRAYFORMULA(IF((A2:A="")+(B2:B=""),"",HYPERLINK("https://wa.me/"&${phone}&"?text="&ENCODEURL(${msg}),"Send on WhatsApp")))`);
  g.getRange('E2:E400').insertCheckboxes();
  g.getRange('F2').setFormula(`=ARRAYFORMULA(IF(A2:A="","",IF(ISNUMBER(MATCH(LOWER(TRIM(A2:A)),${rs},0)),"Yes","Not yet")))`);
  g.getRange('G2').setFormula(`=ARRAYFORMULA(IF(F2:F="Yes",IFERROR(VLOOKUP(LOWER(TRIM(A2:A)),{${rs},RSVPs!D2:D},2,0),""),""))`);
  g.getRange('H2').setFormula(`=ARRAYFORMULA(IF(F2:F="Yes",IFERROR(VLOOKUP(LOWER(TRIM(A2:A)),{${rs},RSVPs!G2:G},2,0),""),""))`);

  g.getRange('A2:B4').setValues([['Tendai Moyo', '0771234567'], ['Rudo and Farai Chikore', '0712345678'], ['Grace Ndlovu', '0783456789']]);
  g.getRange('A2:B4').setFontColor('#9a8f80');   // sample rows: overwrite with real guests
  g.setColumnWidth(1, 220); g.setColumnWidth(3, 360); g.setColumnWidth(4, 150); g.setColumnWidth(10, 380);
  g.getRange('J2').setWrap(true);

  const cf = SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Not yet').setBackground('#fbe9d0')
    .setRanges([g.getRange('F2:F400')]).build();
  g.setConditionalFormatRules([cf]);
}

/** Message for guests who haven't replied yet: change J2 to this, then resend only to "Not yet" rows. */
const REMINDER = 'Dear {name}, a gentle reminder to RSVP for Deborah & Praise\'s wedding on 3 April 2027. Your personal invitation: {link}';

/** After a burst test: run this from the editor to remove every RSVP row whose name starts with "ZZ Test". */
function deleteTestRows() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  const last = sh.getLastRow();
  if (last < 2) return;
  const names = sh.getRange(2, 2, last - 1, 1).getValues();
  let removed = 0;
  for (let i = names.length - 1; i >= 0; i--) {
    if (/^ZZ Test /.test(String(names[i][0]))) { sh.deleteRow(i + 2); removed++; }
  }
  Logger.log('Removed ' + removed + ' test rows');
}
