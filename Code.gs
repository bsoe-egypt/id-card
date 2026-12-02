/**
 * BSOE Egypt — Student ID card submissions
 * Receives a submission from the ID card page, saves the finished card
 * (front + back PNG) to a Drive folder and writes one row per student.
 *
 * Corrections:
 *  - While a row's Status is "Pending", the student can submit again with the
 *    same passport number; the row and card are replaced.
 *  - 24 hours after the first submission the row is approved automatically
 *    (hourly trigger + a check at submit time). The admin can approve earlier.
 *  - When Status is "Approved" or "Printed", the row is locked:
 *    a new submission with that passport number is refused, and the admin
 *    corrects mistakes directly in the sheet.
 *
 * Columns are found by their header name in row 1, so columns can be moved
 * or added by hand; a missing column is added at the end automatically.
 *
 * QR code: the card's QR holds a random 16-character Card ID. The info page
 * (c.html) calls doGet with it and gets the student's photo, details and Status.
 */

const SHEET_NAME = 'Submissions';
const FOLDER_NAME = 'BSOE ID Cards';
const STATUSES = ['Pending', 'Approved', 'Printed'];
const HEADERS = ['Status', 'Submitted at', 'Updated at', 'Name', 'University', 'Faculty/Inst', 'Class',
  'Date of Birth', 'Passport No', 'Blood', 'Mobile No', 'Designation', 'Fee paid to', 'InstaPay from', 'Card front', 'Card back', 'Times submitted',
  'Card ID', 'Photo'];
const MAX_IMAGE_BYTES = 5 * 1024 * 1024;
const MAX_PHOTO_BYTES = 400 * 1024;
const AUTO_APPROVE_MS = 24 * 60 * 60 * 1000;
const INSTAPAY = 'InstaPay (01214501555)';
const FEE_OPTIONS = ['তাব্বা — ইনজামুল হক রাফি', 'দাররাসা, সায়্যিদা আয়েশা — আবু সুফিয়ান', 'আশের, যাহরা — আব্দুর রহমান',
  'আব্দু বাসা, ময়দানুল গায়শ, বাবুশ শারিয়াহ — মাহমুদুন নবী', 'InstaPay (01214501555)'];
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'fixback') return fixBack_(d);
    const s = clean_(d);
    const err = check_(s, d);
    if (err) return json_({ ok: false, error: err });

    ensureTrigger_();
    const sheet = sheet_();
    const col = columns_(sheet);
    const width = sheet.getLastColumn();
    const row = findPassport_(sheet, col, s.passport);
    const get = (r, h) => r[col[h] - 1];
    let old = null;
    if (row) {
      old = sheet.getRange(row, 1, 1, width).getValues()[0];
      let status = String(get(old, 'Status') || 'Pending');
      if (status === 'Pending' && isDue_(get(old, 'Submitted at'), new Date())) {
        status = 'Approved';
        sheet.getRange(row, col['Status']).setValue(status);
      }
      if (status !== 'Pending') {
        return json_({ ok: false, locked: true,
          error: 'This card is already ' + status.toLowerCase() + '. To correct it, please contact BSOE.' });
      }
    }

    const folder = folder_();
    const now = new Date();
    const base = s.passport + '_' + s.name.replace(/[^A-Z0-9]+/g, '-');
    const front = saveImage_(folder, base + '_front.png', d.front);
    const back = saveImage_(folder, base + '_back.png', d.back);
    const photo = d.photo ? saveImage_(folder, base + '_photo.jpg', d.photo, 'image/jpeg') : null;

    const values = {
      'Status': 'Pending', 'Updated at': now, 'Name': s.name, 'University': s.university,
      'Faculty/Inst': s.faculty, 'Class': s.klass, 'Date of Birth': "'" + s.dobText, 'Passport No': "'" + s.passport, 'Blood': s.blood,
      'Mobile No': "'" + s.mobile, 'Designation': s.designation, 'Fee paid to': s.fee,
      'InstaPay from': s.instapayFrom ? "'" + s.instapayFrom : '',
      'Card front': front.getUrl(), 'Card back': back.getUrl(),
      'Card ID': s.token || (old ? get(old, 'Card ID') : ''),
      'Photo': photo ? photo.getUrl() : (old ? get(old, 'Photo') : '')
    };
    if (row) {
      trashOld_(get(old, 'Card front'));
      trashOld_(get(old, 'Card back'));
      if (photo) trashOld_(get(old, 'Photo'));
      values['Submitted at'] = get(old, 'Submitted at');
      values['Times submitted'] = (Number(get(old, 'Times submitted')) || 1) + 1;
      const out = old.slice();           // keep any extra columns the admin added
      HEADERS.forEach(h => out[col[h] - 1] = values[h]);
      sheet.getRange(row, 1, 1, width).setValues([out]);
      return json_({ ok: true, updated: true });
    }
    values['Submitted at'] = now;
    values['Times submitted'] = 1;
    const out = new Array(width).fill('');
    HEADERS.forEach(h => out[col[h] - 1] = values[h]);
    sheet.appendRow(out);
    return json_({ ok: true, updated: false });
  } catch (x) {
    return json_({ ok: false, error: 'Server error. Please try again.' });
  } finally {
    lock.releaseLock();
  }
}

/** ?t=<Card ID> -> the student's details, photo and Status for the QR info page. */
function doGet(e) {
  const t = String((e && e.parameter && e.parameter.t) || '');
  if (!t) return json_({ ok: true, service: 'BSOE ID card' });
  if (!/^[A-Za-z0-9]{16}$/.test(t)) return json_({ ok: false, notFound: true });
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return json_({ ok: false, notFound: true });
  const col = columns_(sh);
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  const r = vals.find(v => String(v[col['Card ID'] - 1]) === t);
  if (!r) return json_({ ok: false, notFound: true });
  const g = h => String(r[col[h] - 1] == null ? '' : r[col[h] - 1]).replace(/^'/, '');
  let photo = '';
  const m = g('Photo').match(/[-\w]{25,}/);
  if (m) {
    try { photo = 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(m[0]).getBlob().getBytes()); } catch (x) {}
  }
  return json_({ ok: true, status: g('Status') || 'Pending', name: g('Name'), university: g('University'),
    faculty: g('Faculty/Inst'), klass: g('Class'), dob: g('Date of Birth'), passport: g('Passport No'),
    blood: g('Blood'), mobile: g('Mobile No'), designation: g('Designation'), photo: photo });
}

function clean_(d) {
  const t = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, 60);
  return {
    name: t(d.name).toUpperCase(), university: t(d.university), faculty: t(d.faculty),
    klass: t(d.klass), dob: t(d.dob), passport: t(d.passport).toUpperCase().replace(/[^A-Z0-9]/g, ''),
    blood: t(d.blood), mobile: t(d.mobile), designation: t(d.designation) || 'Member', fee: String(d.fee || '').trim(),
    instapayFrom: t(d.instapayFrom), token: String(d.token || '').trim()
  };
}

function check_(s, d) {
  if (!s.name || !s.university || !s.faculty || !s.klass) return 'Missing information.';
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s.dob);
  const yr = m ? Number(m[1]) : 0, mo = m ? Number(m[2]) : 0, dy = m ? Number(m[3]) : 0;
  const born = m ? new Date(yr, mo - 1, dy) : null;
  if (!born || born.getMonth() !== mo - 1 || born.getDate() !== dy || yr < 1960 || born > new Date()) return 'Check the date of birth.';
  s.dobText = dy + ' ' + MON[mo - 1] + ' ' + yr;
  if (!/^[A-Z]{1,2}[0-9]{6,8}$/.test(s.passport)) return 'Check the passport number.';
  if (['A+', 'A-', 'B+', 'B-', 'AB+', 'AB-', 'O+', 'O-'].indexOf(s.blood) < 0) return 'Check the blood group.';
  if (!/^\+?[0-9 ]{10,15}$/.test(s.mobile)) return 'Check the mobile number.';
  if (FEE_OPTIONS.indexOf(s.fee) < 0) return 'Choose who you paid the fee to.';
  if (s.fee === INSTAPAY) {
    if (!/^\+?[0-9 ]{10,15}$/.test(s.instapayFrom)) return 'Write the number you sent the InstaPay payment from.';
  } else {
    s.instapayFrom = '';
  }
  if (s.token && !/^[A-Za-z0-9]{16}$/.test(s.token)) return 'Card code is not valid. Reload the page.';
  if (d.photo && (typeof d.photo !== 'string' || d.photo.indexOf('data:image/jpeg;base64,') !== 0)) return 'Photo missing.';
  for (const k of ['front', 'back']) {
    if (typeof d[k] !== 'string' || d[k].indexOf('data:image/png;base64,') !== 0) return 'Card image missing.';
  }
  return '';
}

function saveImage_(folder, name, dataUrl, type) {
  const bytes = Utilities.base64Decode(dataUrl.split(',')[1]);
  if (bytes.length > (type ? MAX_PHOTO_BYTES : MAX_IMAGE_BYTES)) throw new Error('image too large');
  return folder.createFile(Utilities.newBlob(bytes, type || 'image/png', name));
}

function trashOld_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  if (!m) return;
  try { DriveApp.getFileById(m[0]).setTrashed(true); } catch (x) {}
}

function findPassport_(sheet, col, passport) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const vals = sheet.getRange(2, col['Passport No'], last - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).replace(/^'/, '').toUpperCase() === passport) return i + 2;
  }
  return 0;
}

/** Column number (1-based) of every header; adds any missing header at the end. */
function columns_(sh) {
  const width = Math.max(sh.getLastColumn(), 1);
  const row1 = sh.getRange(1, 1, 1, width).getValues()[0].map(v => String(v).trim());
  const col = {};
  row1.forEach((h, i) => { if (h && !col[h]) col[h] = i + 1; });
  let next = row1.length + 1;
  while (next > 1 && !row1[next - 2]) next--;      // first empty column after the last header
  HEADERS.forEach(h => {
    if (!col[h]) {
      sh.getRange(1, next).setValue(h).setFontWeight('bold').setBackground('#054a4f').setFontColor('#ffffff');
      col[h] = next++;
    }
  });
  return col;
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEET_READY') !== 'yes') {
    // first run: header row, colours and the Status dropdown
    if (sh.getLastColumn() === 0) sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    const col = columns_(sh);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#054a4f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build();
    sh.getRange(2, col['Status'], sh.getMaxRows() - 1, 1).setDataValidation(rule);
    props.setProperty('SHEET_READY', 'yes');
  }
  return sh;
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (x) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function isDue_(submittedAt, now) {
  const t = submittedAt instanceof Date ? submittedAt.getTime() : new Date(submittedAt).getTime();
  return !isNaN(t) && now.getTime() - t >= AUTO_APPROVE_MS;
}

/** Hourly: approve every Pending row submitted 24+ hours ago. */
function autoApprove() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_();
    const col = columns_(sh);
    const last = sh.getLastRow();
    if (last < 2) return;
    const vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
    const now = new Date();
    vals.forEach((r, i) => {
      if (String(r[col['Status'] - 1] || 'Pending') === 'Pending' && isDue_(r[col['Submitted at'] - 1], now)) {
        sh.getRange(i + 2, col['Status']).setValue('Approved');
      }
    });
  } finally {
    lock.releaseLock();
  }
}

/** Creates the hourly auto-approve trigger once, under the account that deployed the web app. */
function ensureTrigger_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('TRIGGER_ON') === 'yes') return;
  try {
    if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'autoApprove')) {
      ScriptApp.newTrigger('autoApprove').timeBased().everyHours(1).create();
    }
    props.setProperty('TRIGGER_ON', 'yes');
  } catch (x) {}
}

/** Optional: run once from the editor to create the sheet, folder and hourly trigger ahead of time. */
function setup() {
  sheet_();
  Logger.log('Folder: ' + folder_().getUrl());
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoApprove')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoApprove').timeBased().everyHours(1).create();
  Logger.log('Hourly auto-approve trigger is on.');
}

/**
 * Admin only: replace one card's back image (e.g. after a template correction).
 * Needs the script property FIX_KEY (Project Settings -> Script properties); delete it to switch this off.
 * Keeps Status, dates and Times submitted; only the 'Card back' file and link change.
 */
function fixBack_(d) {
  const key = PropertiesService.getScriptProperties().getProperty('FIX_KEY');
  if (!key || d.key !== key) return json_({ ok: false, error: 'forbidden' });
  const t = String(d.token || '');
  if (!/^[A-Za-z0-9]{16}$/.test(t)) return json_({ ok: false, error: 'bad token' });
  if (typeof d.back !== 'string' || d.back.indexOf('data:image/png;base64,') !== 0) return json_({ ok: false, error: 'image missing' });
  const sheet = sheet_();
  const col = columns_(sheet);
  const last = sheet.getLastRow();
  if (last < 2) return json_({ ok: false, notFound: true });
  const ids = sheet.getRange(2, col['Card ID'], last - 1, 1).getValues();
  let r = -1;
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === t) { r = i + 2; break; }
  if (r < 0) return json_({ ok: false, notFound: true });
  const oldUrl = sheet.getRange(r, col['Card back']).getValue();
  const passport = String(sheet.getRange(r, col['Passport No']).getValue()).replace(/^'/, '');
  const name = String(sheet.getRange(r, col['Name']).getValue());
  const file = saveImage_(folder_(), passport + '_' + name.replace(/[^A-Z0-9]+/g, '-') + '_back.png', d.back);
  sheet.getRange(r, col['Card back']).setValue(file.getUrl());
  trashOld_(oldUrl);
  return json_({ ok: true, row: r });
}
