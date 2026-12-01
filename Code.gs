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
 */

const SHEET_NAME = 'Submissions';
const FOLDER_NAME = 'BSOE ID Cards';
const STATUSES = ['Pending', 'Approved', 'Printed'];
const HEADERS = ['Status', 'Submitted at', 'Updated at', 'Name', 'University', 'Faculty/Inst', 'Class',
  'Date of Birth', 'Passport No', 'Blood', 'Mobile No', 'Designation', 'Fee paid to', 'Card front', 'Card back', 'Times submitted'];
const C = {};                       // column numbers by header, 1-based
HEADERS.forEach((h, i) => C[h] = i + 1);
const MAX_IMAGE_BYTES = 5 * 1024 * 1024;
const AUTO_APPROVE_MS = 24 * 60 * 60 * 1000;
const FEE_OPTIONS = ['তাব্বা — ইনজামুল হক রাফি', 'দাররাসা, সায়্যিদা আয়েশা — আবু সুফিয়ান', 'আশের, যাহরা — আব্দুর রহমান',
  'আব্দু বাসা, ময়দানুল গায়শ, বাবুশ শারিয়াহ — মাহমুদুন নবী', 'InstaPay (01214501555)'];
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const d = JSON.parse(e.postData.contents);
    const s = clean_(d);
    const err = check_(s, d);
    if (err) return json_({ ok: false, error: err });

    ensureTrigger_();
    const sheet = sheet_();
    const row = findPassport_(sheet, s.passport);
    let old = null;
    if (row) {
      old = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
      let status = String(old[C['Status'] - 1] || 'Pending');
      if (status === 'Pending' && isDue_(old[C['Submitted at'] - 1], new Date())) {
        status = 'Approved';
        sheet.getRange(row, C['Status']).setValue(status);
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

    const values = {
      'Status': 'Pending', 'Updated at': now, 'Name': s.name, 'University': s.university,
      'Faculty/Inst': s.faculty, 'Class': s.klass, 'Date of Birth': "'" + s.dobText, 'Passport No': "'" + s.passport, 'Blood': s.blood,
      'Mobile No': "'" + s.mobile, 'Designation': s.designation, 'Fee paid to': s.fee,
      'Card front': front.getUrl(), 'Card back': back.getUrl()
    };
    if (row) {
      trashOld_(old[C['Card front'] - 1]);
      trashOld_(old[C['Card back'] - 1]);
      values['Submitted at'] = old[C['Submitted at'] - 1];
      values['Times submitted'] = (Number(old[C['Times submitted'] - 1]) || 1) + 1;
      sheet.getRange(row, 1, 1, HEADERS.length).setValues([HEADERS.map(h => values[h])]);
      return json_({ ok: true, updated: true });
    }
    values['Submitted at'] = now;
    values['Times submitted'] = 1;
    sheet.appendRow(HEADERS.map(h => values[h]));
    return json_({ ok: true, updated: false });
  } catch (x) {
    return json_({ ok: false, error: 'Server error. Please try again.' });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, service: 'BSOE ID card' });
}

function clean_(d) {
  const t = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, 60);
  return {
    name: t(d.name).toUpperCase(), university: t(d.university), faculty: t(d.faculty),
    klass: t(d.klass), dob: t(d.dob), passport: t(d.passport).toUpperCase().replace(/[^A-Z0-9]/g, ''),
    blood: t(d.blood), mobile: t(d.mobile), designation: t(d.designation) || 'Member', fee: String(d.fee || '').trim()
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
  for (const k of ['front', 'back']) {
    if (typeof d[k] !== 'string' || d[k].indexOf('data:image/png;base64,') !== 0) return 'Card image missing.';
  }
  return '';
}

function saveImage_(folder, name, dataUrl) {
  const bytes = Utilities.base64Decode(dataUrl.split(',')[1]);
  if (bytes.length > MAX_IMAGE_BYTES) throw new Error('image too large');
  return folder.createFile(Utilities.newBlob(bytes, 'image/png', name));
}

function trashOld_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  if (!m) return;
  try { DriveApp.getFileById(m[0]).setTrashed(true); } catch (x) {}
}

function findPassport_(sheet, passport) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const vals = sheet.getRange(2, C['Passport No'], last - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).replace(/^'/, '').toUpperCase() === passport) return i + 2;
  }
  return 0;
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEET_READY') !== 'yes') {
    // header row, colours and the Status dropdown (also for a tab made by hand beforehand)
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#054a4f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build();
    sh.getRange(2, C['Status'], sh.getMaxRows() - 1, 1).setDataValidation(rule);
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
    const last = sh.getLastRow();
    if (last < 2) return;
    const range = sh.getRange(2, 1, last - 1, HEADERS.length);
    const vals = range.getValues();
    const now = new Date();
    vals.forEach((r, i) => {
      if (String(r[C['Status'] - 1] || 'Pending') === 'Pending' && isDue_(r[C['Submitted at'] - 1], now)) {
        sh.getRange(i + 2, C['Status']).setValue('Approved');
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
