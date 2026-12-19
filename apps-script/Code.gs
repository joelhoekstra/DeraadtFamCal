/**
 * Family Calendar POC. Run setupFamilyCalendar_ in the Apps Script editor ONCE
 * before deploying. All real data stays in the owner's Google account.
 * Public client methods never expose IDs, keys or unrestricted Drive access.
 */
const CONFIG = Object.freeze({
  // Set to a dedicated test calendar's ID. Empty = the account's primary calendar.
  CALENDAR_ID: '',
  // Change this if using a different GitHub Pages origin (no repository path).
  WRAPPER_ORIGIN: 'https://joelhoekstra.github.io',
  TIME_ZONE: 'America/Toronto',
  PROFILE_NAME: 'Family',
  MAX_PHOTO_BYTES: 600000
});

function setupFamilyCalendar_() {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('ACCESS_HASH')) {
    Logger.log('Already configured. No files or keys were changed. Run rotateAccessKey_ if needed.');
    return;
  }
  if (!/^https:\/\/[a-z0-9.-]+$/i.test(CONFIG.WRAPPER_ORIGIN)) {
    throw new Error('WRAPPER_ORIGIN must be an HTTPS origin without a path.');
  }
  const ss = SpreadsheetApp.create('Family Calendar — POC data');
  ss.setSpreadsheetTimeZone(CONFIG.TIME_ZONE);
  const chores = ss.getSheets()[0];
  chores.setName('Chores');
  chores.appendRow(['ID','Title','Completed','Updated at']);
  chores.setFrozenRows(1);
  chores.getRange('A:B').setNumberFormat('@');
  chores.appendRow([Utilities.getUuid(), 'Clear the dinner table', false, new Date()]);
  const profile = ss.insertSheet('Profile');
  profile.appendRow(['Name', 'Photo file ID']);
  profile.getRange('A:B').setNumberFormat('@');
  profile.appendRow([safeCell_(CONFIG.PROFILE_NAME), '']);
  const folder = DriveApp.createFolder('Family Calendar — POC photos');
  const key = createKey_();
  p.setProperties({
    SHEET_ID: ss.getId(),
    PHOTO_FOLDER_ID: folder.getId(),
    ACCESS_HASH: hash_(key)
  });
  Logger.log('Spreadsheet: ' + ss.getUrl());
  Logger.log('Private photo folder: ' + folder.getUrl());
  Logger.log('ACCESS KEY (copy privately; do not put in GitHub): ' + key);
}

function rotateAccessKey_() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ACCESS_HASH')) throw new Error('Run setupFamilyCalendar_ first.');
  const key = createKey_();
  p.setProperty('ACCESS_HASH', hash_(key));
  Logger.log('NEW ACCESS KEY (old keys stop working): ' + key);
}

function createKey_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

function hash_(value) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8)
  );
}

function authorized_(key) {
  const p = PropertiesService.getScriptProperties();
  const hash = p.getProperty('ACCESS_HASH');
  if (!hash) throw new Error('NOT_CONFIGURED: run setupFamilyCalendar_ from the editor.');
  if (typeof key !== 'string' || !/^[a-f0-9]{64}$/i.test(key)) throw new Error('ACCESS_DENIED');
  const supplied = hash_(key);
  let difference = supplied.length ^ hash.length;
  for (let i = 0; i < Math.max(supplied.length, hash.length); i++) {
    difference |= (supplied.charCodeAt(i) || 0) ^ (hash.charCodeAt(i) || 0);
  }
  if (difference !== 0) throw new Error('ACCESS_DENIED');
  return p;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Family Calendar')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    // Required for the external wrapper. The UI verifies its top-level origin.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// No household data or secrets in this unauthenticated response.
function getPublicConfig() {
  return {origin: CONFIG.WRAPPER_ORIGIN};
}

function sheets_(props) {
  const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  return {chores: ss.getSheetByName('Chores'), profile: ss.getSheetByName('Profile')};
}

function safeCell_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function text_(value, max) {
  const clean = typeof value === 'string' ? value.trim() : '';
  if (!clean || clean.length > max || /[\x00-\x1f\x7f]/.test(clean)) throw new Error('Invalid text.');
  return clean;
}

function rows_(sheet) {
  const last = sheet.getLastRow();
  return last < 2 ? [] : sheet.getRange(2, 1, last - 1, 4).getValues();
}

function locked_(work) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) throw new Error('The calendar is busy. Try again.');
  try {
    const result = work();
    SpreadsheetApp.flush();
    return result;
  } finally { lock.releaseLock(); }
}

function getDashboard(key, includePhoto) {
  const p = authorized_(key);
  const s = sheets_(p);
  const profileRow = s.profile.getRange(2,1,1,2).getValues()[0];
  const name = String(profileRow[0] || 'Family');
  const photoId = String(profileRow[1] || '');
  const chores = rows_(s.chores).map(r => ({
    id: String(r[0]), title: String(r[1]), done: r[2] === true
  }));
  let photo = null, photoError = '';
  if (includePhoto === true && photoId) {
    try {
      const blob = DriveApp.getFileById(photoId).getBlob();
      const bytes = blob.getBytes();
      if (bytes.length > CONFIG.MAX_PHOTO_BYTES) throw new Error('Photo too large');
      photo = 'data:image/jpeg;base64,' + Utilities.base64Encode(bytes);
    } catch (_) { photoError = 'Profile photo could not be loaded.'; }
  }
  let events = [], calendarName = '', calendarError = '';
  const now = new Date();
  try {
    const calendar = CONFIG.CALENDAR_ID
      ? CalendarApp.getCalendarById(CONFIG.CALENDAR_ID)
      : CalendarApp.getDefaultCalendar();
    if (!calendar) throw new Error('Calendar not found or not shared');
    calendarName = calendar.getName();
    // Today through the next six days in the configured script timezone.
    const start = new Date(now); start.setHours(0,0,0,0);
    const end = new Date(start); end.setDate(end.getDate()+7);
    events = calendar.getEvents(start, end).slice(0,200).map(e => {
      const startDate = e.getStartTime();
      const allDay = e.isAllDayEvent();
      const finish = e.getEndTime();
      return {
        title: e.getTitle() || '(Untitled)',
        date: Utilities.formatDate(startDate, CONFIG.TIME_ZONE, 'yyyy-MM-dd'),
        start: startDate.toISOString(),
        end: finish.toISOString(),
        allDay: allDay
      };
    }).sort((a,b) => a.start.localeCompare(b.start));
  } catch (_) { calendarError = 'Calendar could not be read. Check its ID and permissions.'; }
  return {
    name, photoId, photo, photoError, chores, events, calendarName, calendarError,
    now: now.toISOString(), timeZone: CONFIG.TIME_ZONE
  };
}

function addChore(key, requestId, title) {
  const p = authorized_(key);
  if (typeof requestId !== 'string' || !/^[a-f0-9-]{32,36}$/i.test(requestId)) throw new Error('Invalid request ID.');
  const clean = text_(title, 120);
  return locked_(() => {
    const sheet = sheets_(p).chores;
    const rows = rows_(sheet);
    if (rows.some(r => String(r[0]) === requestId)) return {ok:true};
    if (rows.length >= 500) throw new Error('Prototype limit of 500 chores reached.');
    sheet.appendRow([requestId, safeCell_(clean), false, new Date()]);
    return {ok:true};
  });
}

function setChoreDone(key, id, done) {
  const p = authorized_(key);
  if (typeof done !== 'boolean' || typeof id !== 'string') throw new Error('Invalid chore.');
  return locked_(() => {
    const sheet = sheets_(p).chores;
    const i = rows_(sheet).findIndex(r => String(r[0]) === id);
    if (i < 0) throw new Error('Chore not found.');
    sheet.getRange(i+2,3,1,2).setValues([[done,new Date()]]);
    return {ok:true};
  });
}

function saveProfileName(key, name) {
  const p = authorized_(key);
  const clean = text_(name,40);
  return locked_(() => {
    sheets_(p).profile.getRange(2,1).setValue(safeCell_(clean));
    return {ok:true};
  });
}

function uploadProfilePhoto(key, jpegBase64) {
  const p = authorized_(key);
  if (typeof jpegBase64 !== 'string' || jpegBase64.length > 810000 ||
      !/^[A-Za-z0-9+/]+={0,2}$/.test(jpegBase64)) throw new Error('Invalid photo.');
  const bytes = Utilities.base64Decode(jpegBase64);
  if (bytes.length < 4 || bytes.length > CONFIG.MAX_PHOTO_BYTES ||
      (bytes[0] & 255) !== 255 || (bytes[1] & 255) !== 216) throw new Error('JPEG required.');
  return locked_(() => {
    const folder = DriveApp.getFolderById(p.getProperty('PHOTO_FOLDER_ID'));
    const f = folder.createFile(Utilities.newBlob(bytes,'image/jpeg','profile-'+Utilities.getUuid()+'.jpg'));
    // Do not make it public or alter the prior file. Keep a private copy in the photo folder.
    sheets_(p).profile.getRange(2,2).setValue(f.getId());
    return {ok:true};
  });
}
