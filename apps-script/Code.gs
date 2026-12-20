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
  MAX_PHOTO_BYTES: 600000,
  // Public city-centre coordinates, not a household address. Change these for another city.
  WEATHER_CITY: 'Chatham-Kent, ON',
  WEATHER_LAT: 42.421,
  WEATHER_LON: -82.147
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
  return {ss, chores: ss.getSheetByName('Chores'), profile: ss.getSheetByName('Profile')};
}

function safeCell_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function text_(value, max) {
  const clean = typeof value === 'string' ? value.trim() : '';
  if (!clean || clean.length > max || /[\x00-\x1f\x7f]/.test(clean)) throw new Error('Invalid text.');
  return clean;
}

function rows_(sheet, width = 5) {
  const last = sheet.getLastRow();
  return last < 2 ? [] : sheet.getRange(2, 1, last - 1, width).getValues();
}

// Adds missing tables and the assignment column without changing existing rows.
function ensureTables_(s) {
  if (s.ss.getSheetByName('Members') && s.ss.getSheetByName('Notes') &&
      s.chores.getRange('E1').getValue() === 'Member ID') return s;
  return locked_(() => {
    if (s.chores.getRange('E1').getValue() === '') {
      s.chores.getRange('E1').setValue('Member ID');
      s.chores.getRange('E:E').setNumberFormat('@');
    }
    if (s.chores.getRange('E1').getValue() !== 'Member ID') throw new Error('Unexpected Chores column E; please check the spreadsheet.');
    function ensure(name, header) {
      let sh = s.ss.getSheetByName(name);
      if (!sh) { sh = s.ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); sh.getRange(name === 'Notes' ? 'A:B' : 'A:C').setNumberFormat('@'); }
      return sh;
    }
    ensure('Members', ['ID','Name','Photo file ID','Archived']);
    ensure('Notes', ['ID','Text','Updated at','Archived']);
    return s;
  });
}
function members_(s) { return s.ss.getSheetByName('Members'); }
function notes_(s) { return s.ss.getSheetByName('Notes'); }
function validId_(id) { return typeof id === 'string' && /^[a-f0-9-]{32,36}$/i.test(id); }
function checkMember_(s, id) {
  if (id === '') return;
  if (!validId_(id) || !rows_(members_(s),4).some(r => String(r[0]) === id && r[3] !== true)) throw new Error('Profile not found.');
}
function photoData_(photoId) {
  const bytes = DriveApp.getFileById(photoId).getBlob().getBytes();
  if (bytes.length > CONFIG.MAX_PHOTO_BYTES) throw new Error('Photo too large');
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(bytes);
}
function photoBytes_(jpegBase64) {
  if (typeof jpegBase64 !== 'string' || jpegBase64.length > 810000 ||
      !/^[A-Za-z0-9+/]+={0,2}$/.test(jpegBase64)) throw new Error('Invalid photo.');
  const bytes = Utilities.base64Decode(jpegBase64);
  if (bytes.length < 4 || bytes.length > CONFIG.MAX_PHOTO_BYTES ||
      (bytes[0] & 255) !== 255 || (bytes[1] & 255) !== 216) throw new Error('JPEG required.');
  return bytes;
}
function storePhoto_(p, bytes) {
  const folder = DriveApp.getFolderById(p.getProperty('PHOTO_FOLDER_ID'));
  return folder.createFile(Utilities.newBlob(bytes,'image/jpeg','profile-'+Utilities.getUuid()+'.jpg')).getId();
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

function getDashboard(key, includePhoto, knownPhotoIds, separateCalendar) {
  const p = authorized_(key);
  const s = ensureTables_(sheets_(p));
  const profileRow = s.profile.getRange(2,1,1,2).getValues()[0];
  const name = String(profileRow[0] || 'Family');
  const photoId = String(profileRow[1] || '');
  const chores = readChores_(s);
  let photo = null, photoError = '';
  if (includePhoto === true && photoId) {
    try {
      const blob = DriveApp.getFileById(photoId).getBlob();
      const bytes = blob.getBytes();
      if (bytes.length > CONFIG.MAX_PHOTO_BYTES) throw new Error('Photo too large');
      photo = 'data:image/jpeg;base64,' + Utilities.base64Encode(bytes);
    } catch (_) { photoError = 'Profile photo could not be loaded.'; }
  }
  const known = Array.isArray(knownPhotoIds) ? knownPhotoIds.slice(0,24) : [];
  const members = rows_(members_(s),4).filter(r => r[0] && r[3] !== true).map(r => {
    const item = {id:String(r[0]), name:String(r[1]), photoId:String(r[2]||''), photo:null};
    if (item.photoId && !known.includes(item.photoId)) {
      try { item.photo = photoData_(item.photoId); }
      catch (_) { item.photoError = true; }
    }
    return item;
  });
  const notes = rows_(notes_(s),4).filter(r=>r[0] && r[3] !== true).map(r=>({id:String(r[0]),text:String(r[1]||'')}));
  let events = [], calendarName = '', calendarError = '';
  const now = new Date();
  if(separateCalendar !== true) try {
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
    name, photoId, photo, photoError, chores, members, notes, events, calendarName, calendarError,
    now: now.toISOString(), timeZone: CONFIG.TIME_ZONE
  };
}

// Each completed occurrence stays in Chores as history. Recurrences get
// a separate, dated next occurrence; no timer or daily trigger is needed.
const CHORE_HEADERS=['Repeat days','Due date','Rotation IDs','Series ID','Archived','Completed by ID','Completed by name','Next occurrence ID'];
function choreSheet_(s){
  const sh=s.chores;
  const ready=()=>{const h=sh.getRange(1,6,1,8).getValues()[0];return CHORE_HEADERS.every((v,i)=>h[i]===v);};
  if(ready())return sh;
  return locked_(()=>{
    const h=sh.getRange(1,6,1,8).getValues()[0];
    if(h.some((v,i)=>v&&v!==CHORE_HEADERS[i]))throw new Error('Unexpected extra Chores columns. Check the spreadsheet before upgrading.');
    sh.getRange(1,6,1,8).setValues([CHORE_HEADERS]);
    sh.getRange('G:I').setNumberFormat('@');sh.getRange('K:M').setNumberFormat('@');
    return sh;
  });
}
function choreToday_(){return Utilities.formatDate(new Date(),CONFIG.TIME_ZONE,'yyyy-MM-dd');}
function chorePeople_(s,includeArchived=false){
  return new Map(rows_(members_(s),4).filter(r=>r[0]&&(includeArchived||r[3]!==true)).map(r=>[String(r[0]),String(r[1]||'')]));
}
function choreRotation_(raw){return String(raw||'').split(',').filter(id=>validId_(id)).filter((id,i,a)=>a.indexOf(id)===i);}
function choreDate_(raw,sh){return mealRowDate_(raw,sh.getParent().getSpreadsheetTimeZone());}
function choreRecord_(r,sh,people){
  const done=r[2]===true,memberId=String(r[4]||''),repeatDays=Number(r[5])||0;
  let updated='';
  try{const d=new Date(r[3]);if(Number.isFinite(d.getTime()))updated=d.toISOString();}catch(_){}
  return {id:String(r[0]),title:String(r[1]||''),done,updated,memberId,repeatDays:repeatDays>=1&&repeatDays<=365?repeatDays:0,
    due:choreDate_(r[6],sh),rotation:choreRotation_(r[7]),seriesId:String(r[8]||''),
    completedById:done?String(r[10]||memberId):'',completedByName:done?String(r[11]||people.get(String(r[10]||memberId))||''):'',
    nextId:String(r[12]||'')};
}
function choreNextId_(id){
  // Deterministic ID means retries never create duplicate occurrences.
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,'chore-next:'+id,Utilities.Charset.UTF_8).slice(0,16).map(b=>(b&255).toString(16).padStart(2,'0')).join('');
}
function activeChoreRows_(sh){
  const rows=rows_(sh,13),orphans=new Set();
  // An interrupted write can append the next occurrence before completing
  // its predecessor. Never display that speculative successor as active.
  for(const r of rows)if(r[0]&&r[9]!==true&&r[2]!==true&&Number(r[5])>0)orphans.add(choreNextId_(String(r[0])));
  return rows.filter(r=>r[0]&&r[9]!==true&&!orphans.has(String(r[0])));
}
function readChores_(s){
  const sh=choreSheet_(s),people=chorePeople_(s,true),active=chorePeople_(s);
  const rows=activeChoreRows_(sh),byId=new Map(rows.map(r=>[String(r[0]),r]));
  return rows.map(r=>{
    const c=choreRecord_(r,sh,people);
    if(c.done){const next=byId.get(c.nextId);c.canUndo=!c.repeatDays||!!(next&&next[2]!==true);}
    else if(c.rotation.length){
      c.rotation=c.rotation.filter(id=>active.has(id));
      if(!c.rotation.includes(c.memberId))c.memberId=c.rotation[0]||'';
    }
    return c;
  });
}
function choreOptions_(s,memberId,options){
  const people=chorePeople_(s),repeatDays=options?.repeatDays==null?0:options.repeatDays;
  if(!Number.isInteger(repeatDays)||repeatDays<0||repeatDays>365)throw new Error('Choose an interval of 1–365 days.');
  let due='',rotation=[];
  if(repeatDays){
    due=calendarDate_(options.due||choreToday_());
    const ids=options.rotation||[];
    if(!Array.isArray(ids)||ids.length>24||new Set(ids).size!==ids.length||ids.some(id=>!people.has(id)))throw new Error('Choose existing family members for the rotation.');
    if(ids.length===1)throw new Error('Choose at least two people to rotate, or use a fixed assignment.');
    rotation=ids;
    if(rotation.length&&!rotation.includes(memberId))throw new Error('Choose who starts the rotation.');
  }
  if(memberId!==''&&!people.has(memberId))throw new Error('Choose an existing family member.');
  return {memberId,repeatDays,due,rotation};
}
function choreNextDue_(due,interval,today){
  const elapsed=Math.max(0,Math.floor((mealDate_(today)-mealDate_(due))/86400000));
  return calendarShift_(due,(Math.floor(elapsed/interval)+1)*interval);
}
function addChore(key,requestId,title,memberId='',options=null){
  const p=authorized_(key);if(!validId_(requestId))throw new Error('Invalid request ID.');
  const clean=text_(title,120),s=ensureTables_(sheets_(p)),sh=choreSheet_(s);
  return locked_(()=>{
    const rows=rows_(sh,13);
    if(rows.some(r=>String(r[0])===requestId))return {ok:true,id:requestId};
    if(rows.filter(r=>r[0]&&r[2]!==true&&r[9]!==true).length>=500)throw new Error('There are too many active chores.');
    const c=choreOptions_(s,memberId,options);
    sh.appendRow([requestId,safeCell_(clean),false,new Date(),c.memberId,c.repeatDays,c.due,c.rotation.join(','),c.repeatDays?requestId:'',false,'','','']);
    return {ok:true,id:requestId};
  });
}
function updateChore(key,id,title,memberId,options){
  const p=authorized_(key);if(!validId_(id))throw new Error('Invalid chore.');
  const clean=text_(title,120),s=ensureTables_(sheets_(p)),sh=choreSheet_(s);
  return locked_(()=>{
    const rows=rows_(sh,13),i=rows.findIndex(r=>String(r[0])===id&&r[9]!==true);
    if(i<0||rows[i][2]===true)throw new Error('Only pending chores can be edited.');
    const c=choreOptions_(s,memberId,options),series=c.repeatDays?(String(rows[i][8]||'')||id):'';
    // Discard a speculative successor from an interrupted completion.
    const child=rows.findIndex(r=>String(r[0])===choreNextId_(id)&&r[2]!==true&&r[9]!==true);
    if(child>=0)sh.getRange(child+2,10).setValue(true);
    sh.getRange(i+2,2,1,12).setValues([[safeCell_(clean),false,new Date(),c.memberId,c.repeatDays,c.due,c.rotation.join(','),series,false,'','','']]);
    return {ok:true};
  });
}
function setChoreDone(key,id,done,completedBy){
  const p=authorized_(key);if(!validId_(id)||typeof done!=='boolean')throw new Error('Invalid chore.');
  const s=ensureTables_(sheets_(p)),sh=choreSheet_(s);
  return locked_(()=>{
    const rows=rows_(sh,13),i=rows.findIndex(r=>String(r[0])===id&&r[9]!==true);
    if(i<0)throw new Error('Chore not found.');
    const r=rows[i],people=chorePeople_(s),c=choreRecord_(r,sh,people),today=choreToday_();
    if(c.done===done)return {ok:true};
    const nextId=c.repeatDays?choreNextId_(id):'';
    const nextIndex=nextId?rows.findIndex(row=>String(row[0])===nextId):-1;
    if(!done){
      if(c.repeatDays){
        if(nextIndex<0||rows[nextIndex][2]===true||rows[nextIndex][9]===true)throw new Error('The next occurrence has already been completed or removed. This completion cannot be undone.');
      }
      sh.getRange(i+2,3,1,2).setValues([[false,new Date()]]);
      sh.getRange(i+2,11,1,3).setValues([['','','']]);
      if(c.repeatDays)sh.getRange(nextIndex+2,10).setValue(true);
      return {ok:true};
    }
    if(c.repeatDays&&(!c.due||c.due>today))throw new Error('This chore is not due yet.');
    const rotation=c.rotation,available=rotation.filter(member=>people.has(member));
    let current=c.memberId;
    if(rotation.length&&!available.includes(current))current=available[0]||'';
    if(!people.has(current))current='';
    const person=completedBy===undefined?current:completedBy;
    if(typeof person!=='string'||(person!==''&&!people.has(person)))throw new Error('Choose an existing family member.');
    if(c.repeatDays){
      // Use the original rotation order, skipping any removed members.
      let nextMember=current;
      if(rotation.length){
        const index=rotation.indexOf(current);
        nextMember='';
        for(let step=1;step<=rotation.length;step++){
          const candidate=rotation[(index+step)%rotation.length];
          if(people.has(candidate)){nextMember=candidate;break;}
        }
      }
      const due=choreNextDue_(c.due,c.repeatDays,today);
      const line=[nextId,safeCell_(c.title),false,new Date(),nextMember,c.repeatDays,due,available.join(','),c.seriesId||id,false,'','',''];
      if(nextIndex<0)sh.appendRow(line);
      else if(rows[nextIndex][2]===true)throw new Error('The next occurrence is already completed.');
      else sh.getRange(nextIndex+2,1,1,13).setValues([line]);
      // The successor is durable before the predecessor moves to history.
      SpreadsheetApp.flush();
    }
    sh.getRange(i+2,3,1,11).setValues([[true,new Date(),current,c.repeatDays,c.due,c.rotation.join(','),c.seriesId,false,person,safeCell_(people.get(person)||''),nextId]]);
    return {ok:true};
  });
}
function archiveChore(key,id){
  const p=authorized_(key);if(!validId_(id))throw new Error('Invalid chore.');
  const s=ensureTables_(sheets_(p)),sh=choreSheet_(s);
  return locked_(()=>{
    const rows=rows_(sh,13),i=rows.findIndex(r=>String(r[0])===id);
    if(i<0||rows[i][9]===true)return {ok:true};
    if(rows[i][2]!==true&&Number(rows[i][5])>0){
      const child=rows.findIndex(r=>String(r[0])===choreNextId_(id)&&r[2]!==true&&r[9]!==true);
      if(child>=0)sh.getRange(child+2,10).setValue(true);
    }
    sh.getRange(i+2,10).setValue(true);
    return {ok:true};
  });
}
function clearCompletedChores(key,memberId=''){
  const p=authorized_(key);if(typeof memberId!=='string'||(memberId&&!validId_(memberId)))throw new Error('Invalid person.');
  const s=ensureTables_(sheets_(p)),sh=choreSheet_(s);
  return locked_(()=>{
    const rows=rows_(sh,13);
    if(rows.length)sh.getRange(2,10,rows.length,1).setValues(rows.map(r=>[r[9]===true||(r[2]===true&&(!memberId||String(r[10]||r[4]||'')===memberId))]));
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

// Every callable function authorizes the household key before touching data.
function saveMember(key, memberId, name, jpegBase64) {
  const p = authorized_(key);
  if (!validId_(memberId)) throw new Error('Invalid profile ID.');
  const clean = text_(name,40);
  const bytes = jpegBase64 ? photoBytes_(jpegBase64) : null;
  const s = ensureTables_(sheets_(p));
  return locked_(() => {
    const sh = members_(s), rows = rows_(sh,4);
    const i = rows.findIndex(r=>String(r[0])===memberId);
    if(i>=0 && rows[i][3]===true) throw new Error('This profile was removed.');
    if(i<0 && rows.filter(r=>r[3]!==true).length>=12) throw new Error('Up to 12 people are supported.');
    let photoId = i>=0 ? String(rows[i][2]||'') : '';
    if(bytes) photoId=storePhoto_(p,bytes);
    const line=[memberId,safeCell_(clean),photoId,false];
    if(i<0) sh.appendRow(line); else sh.getRange(i+2,1,1,4).setValues([line]);
    return {ok:true};
  });
}
function archiveMember(key, memberId) {
  const p=authorized_(key);
  if(!validId_(memberId)) throw new Error('Invalid profile ID.');
  const s=ensureTables_(sheets_(p));
  return locked_(()=>{
    const sh=members_(s), i=rows_(sh,4).findIndex(r=>String(r[0])===memberId);
    if(i<0) throw new Error('Profile not found.');
    sh.getRange(i+2,4).setValue(true); // No photo or chore is deleted.
    return {ok:true};
  });
}
function assignChore(key,choreId,memberId){
  const p=authorized_(key),s=ensureTables_(sheets_(p)),sh=choreSheet_(s);
  if(!validId_(choreId))throw new Error('Invalid chore.');
  return locked_(()=>{
    checkMember_(s,memberId);
    const rows=rows_(sh,13),i=rows.findIndex(r=>String(r[0])===choreId&&r[9]!==true);
    if(i<0)throw new Error('Chore not found.');
    if(choreRotation_(rows[i][7]).length)throw new Error('Edit the rotation in the chore editor.');
    sh.getRange(i+2,5).setValue(memberId);
    return {ok:true};
  });
}
function saveNote(key,noteId,body) {
  const p=authorized_(key);
  if(!validId_(noteId)) throw new Error('Invalid note ID.');
  const clean = typeof body==='string' ? body.trim() : '';
  if(!clean || clean.length>500 || /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/.test(clean)) throw new Error('Enter a note of 1–500 characters.');
  const s=ensureTables_(sheets_(p));
  return locked_(()=>{
    const sh=notes_(s), rows=rows_(sh,4), i=rows.findIndex(r=>String(r[0])===noteId);
    if(i>=0 && rows[i][3]===true) throw new Error('This note was removed.');
    if(i<0 && rows.filter(r=>r[3]!==true).length>=24) throw new Error('There are 24 active notes. Archive one first.');
    const line=[noteId,safeCell_(clean),new Date(),false];
    if(i<0) sh.appendRow(line); else sh.getRange(i+2,1,1,4).setValues([line]);
    return {ok:true};
  });
}
function archiveNote(key,noteId) {
  const p=authorized_(key);
  if(!validId_(noteId)) throw new Error('Invalid note ID.');
  const s=ensureTables_(sheets_(p));
  return locked_(()=>{
    const sh=notes_(s), i=rows_(sh,4).findIndex(r=>String(r[0])===noteId);
    if(i<0) throw new Error('Note not found.');
    sh.getRange(i+2,4).setValue(true);
    return {ok:true};
  });
}

// Public weather data only; this call is independent of the family dashboard.
// Results cached for 30 minutes. No family data or house address is sent.
function getWeather(key) {
  const p=authorized_(key);
  const lat=CONFIG.WEATHER_LAT, lon=CONFIG.WEATHER_LON;
  const cacheName='WEATHER_'+lat+'_'+lon;
  const cache=CacheService.getScriptCache(), cached=cache.get(cacheName);
  if(cached) return JSON.parse(cached);
  const base={city:CONFIG.WEATHER_CITY,temp:null,condition:'Weather unavailable',observedAt:'',stale:true};
  try {
    const bbox=[lon-.35,lat-.35,lon+.35,lat+.35].join(',');
    const url='https://api.weather.gc.ca/collections/citypageweather-realtime/items?f=json&limit=50&bbox='+encodeURIComponent(bbox);
    const res=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
    if(res.getResponseCode()!==200) throw new Error('Weather service unavailable');
    const weather=parseWeather_(JSON.parse(res.getContentText()),lat,lon,CONFIG.WEATHER_CITY);
    cache.put(cacheName,JSON.stringify(weather),1800);
    p.setProperty('LAST_WEATHER',JSON.stringify({lat,lon,weather}));
    return weather;
  } catch (_) {
    let previous=null; try { previous=JSON.parse(p.getProperty('LAST_WEATHER')||'null'); } catch (_) {}
    const fallback=previous && previous.lat===lat && previous.lon===lon ? Object.assign({},previous.weather,{stale:true}) : base;
    cache.put(cacheName,JSON.stringify(fallback),300);
    return fallback;
  }
}
function parseWeather_(json,lat,lon,city) {
  const features=Array.isArray(json.features)?json.features:[];
  const en=v=>v && typeof v==='object' ? v.en : v;
  const dist=f=>{const c=f.geometry.coordinates;return ((c[0]-lon)*Math.cos(lat*Math.PI/180))**2+(c[1]-lat)**2;};
  const candidates=features.filter(f=>f.geometry && Array.isArray(f.geometry.coordinates) && f.geometry.coordinates.length>=2 && f.properties && f.properties.currentConditions)
    .sort((a,b)=>dist(a)-dist(b));
  for(const f of candidates) {
    const cur=f.properties.currentConditions, raw=en(cur.temperature && cur.temperature.value);
    if(raw==null || raw==='' || !Number.isFinite(Number(raw))) continue;
    const name=en(f.properties.name) || en(f.properties.location && f.properties.location.name) || city;
    return {city:typeof name==='string'?name:city,temp:Math.round(Number(raw)),condition:String(en(cur.condition)||'Current conditions'),observedAt:new Date().toISOString(),stale:false};
  }
  throw new Error('No current observations available');
}

// Slideshow storage is isolated from profile photos. Existing deployments
// lazily create the sheet and photo folder only when needed.
function slideshowSheet_(p) {
  const s = sheets_(p);
  const existing = s.ss.getSheetByName('Slideshow');
  if (existing) return existing;
  return locked_(() => {
    const found = s.ss.getSheetByName('Slideshow');
    if (found) return found;
    const sh = s.ss.insertSheet('Slideshow');
    sh.appendRow(['ID','Name','Photo file ID','Thumbnail file ID','Archived']);
    sh.setFrozenRows(1);
    sh.getRange('A:D').setNumberFormat('@');
    return sh;
  });
}
function slideshowFolder_(p) {
  const stored = p.getProperty('SLIDESHOW_FOLDER_ID');
  if (stored) return DriveApp.getFolderById(stored);
  const folder = DriveApp.createFolder('Family Calendar — Slideshow');
  p.setProperty('SLIDESHOW_FOLDER_ID', folder.getId());
  return folder;
}
function getGallery(key) {
  const p = authorized_(key), sh = slideshowSheet_(p);
  return rows_(sh,5).filter(r=>r[0] && r[4] !== true).map(r=>({id:String(r[0]),name:String(r[1])}));
}
function uploadSlide(key, photoId, name, jpeg, thumb) {
  const p = authorized_(key);
  if (!validId_(photoId)) throw new Error('Invalid photo ID.');
  const label = text_(name,120), bytes = photoBytes_(jpeg), tiny = photoBytes_(thumb);
  if (tiny.length > 100000) throw new Error('Thumbnail too large.');
  const sh = slideshowSheet_(p);
  return locked_(() => {
    const rows = rows_(sh,5);
    if (rows.some(r=>String(r[0])===photoId)) return {ok:true};
    if (rows.filter(r=>r[0] && r[4]!==true).length >= 100) throw new Error('Gallery is full. Remove a photo first (100 active photos).');
    const folder = slideshowFolder_(p);
    const file = folder.createFile(Utilities.newBlob(bytes,'image/jpeg',photoId+'.jpg'));
    const thumbnail = folder.createFile(Utilities.newBlob(tiny,'image/jpeg',photoId+'-thumb.jpg'));
    sh.appendRow([photoId,safeCell_(label),file.getId(),thumbnail.getId(),false]);
    return {ok:true};
  });
}
function getSlidePhoto(key, photoId, thumbnail) {
  const p = authorized_(key);
  if (!validId_(photoId)) throw new Error('Invalid photo ID.');
  const row = rows_(slideshowSheet_(p),5).find(r=>String(r[0])===photoId && r[4]!==true);
  if (!row) throw new Error('Photo not found.');
  return photoData_(String(thumbnail===true ? row[3] : row[2]));
}
function archiveSlide(key, photoId) {
  const p = authorized_(key);
  if (!validId_(photoId)) throw new Error('Invalid photo ID.');
  const sh = slideshowSheet_(p);
  return locked_(() => {
    const i = rows_(sh,5).findIndex(r=>String(r[0])===photoId);
    if (i < 0) throw new Error('Photo not found.');
    sh.getRange(i+2,5).setValue(true);
    return {ok:true};
  });
}

// Forecast is separate from both current weather and the family dashboard.
// Only the configured public city centre is sent to Open-Meteo.
function getForecast(key) {
  authorized_(key);
  const lat=CONFIG.WEATHER_LAT, lon=CONFIG.WEATHER_LON, zone=CONFIG.TIME_ZONE;
  const cache=CacheService.getScriptCache();
  const cacheKey='FORECAST2_'+lat+'_'+lon+'_'+zone;
  const retryKey=cacheKey+'_retry';
  let previous=null;
  try { previous=JSON.parse(cache.get(cacheKey)||'null'); } catch (_) {}
  const today=Utilities.formatDate(new Date(),zone,'yyyy-MM-dd');
  if(previous && previous.days && previous.days[0] && previous.days[0].date===today &&
     Date.now()-Date.parse(previous.updatedAt)<1800000) return previous;
  function fallback(){
    if(previous && Array.isArray(previous.days)){
      const days=previous.days.filter(d=>d.date>=today);
      if(days.length) return Object.assign({},previous,{days,stale:true});
    }
    return {city:CONFIG.WEATHER_CITY,days:[],updatedAt:'',stale:true,error:'Forecast unavailable. Please try again later.'};
  }
  if(cache.get(retryKey)) return fallback();
  try {
    const daily=['weather_code','temperature_2m_max','temperature_2m_min','apparent_temperature_max','apparent_temperature_min','precipitation_probability_max','rain_sum','showers_sum','snowfall_sum','wind_speed_10m_max','wind_gusts_10m_max','sunrise','sunset','uv_index_max'];
    const hourly=['weather_code','temperature_2m','apparent_temperature','precipitation_probability','wind_speed_10m','relative_humidity_2m'];
    const params={latitude:lat,longitude:lon,timezone:zone,forecast_days:14,temperature_unit:'celsius',wind_speed_unit:'kmh',precipitation_unit:'mm',daily:daily.join(','),hourly:hourly.join(',')};
    const url='https://api.open-meteo.com/v1/forecast?'+Object.keys(params).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(params[k])).join('&');
    const response=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
    if(response.getResponseCode()!==200) throw new Error('Forecast service unavailable.');
    const result=parseForecast_(JSON.parse(response.getContentText()),CONFIG.WEATHER_CITY);
    if(result.days[0].date!==today) throw new Error('Forecast dates do not match the local day.');
    // Apps Script cache entries have a maximum size; keep the normalized
    // payload small and never let a cache write failure hide valid forecasts.
    try { cache.put(cacheKey,JSON.stringify(result),21600); } catch (_) {}
    return result;
  } catch (_) {
    try { cache.put(retryKey,'1',300); } catch (_) {}
    return fallback();
  }
}
function parseForecast_(raw,city) {
  if(!raw || !raw.daily || !Array.isArray(raw.daily.time) || !raw.daily.time.length) throw new Error('No forecast days received.');
  const d=raw.daily,h=raw.hourly||{};
  const numeric=(xs,i)=>Array.isArray(xs)&&typeof xs[i]==='number'&&Number.isFinite(xs[i])?xs[i]:null;
  const time=(xs,i)=>Array.isArray(xs)&&typeof xs[i]==='string'&&/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(xs[i])?xs[i].slice(11,16):'';
  const days=[];
  for(let i=0;i<Math.min(14,d.time.length);i++){
    const date=d.time[i];
    if(typeof date!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(date)) continue;
    const high=numeric(d.temperature_2m_max,i),low=numeric(d.temperature_2m_min,i);
    if(high===null&&low===null) continue;
    const rain=numeric(d.rain_sum,i),showers=numeric(d.showers_sum,i);
    const day={date,code:numeric(d.weather_code,i),high,low,
      feelsHigh:numeric(d.apparent_temperature_max,i),feelsLow:numeric(d.apparent_temperature_min,i),
      chance:numeric(d.precipitation_probability_max,i),rain:rain===null&&showers===null?null:(rain||0)+(showers||0),
      snow:numeric(d.snowfall_sum,i),wind:numeric(d.wind_speed_10m_max,i),gust:numeric(d.wind_gusts_10m_max,i),
      sunrise:time(d.sunrise,i),sunset:time(d.sunset,i),uv:numeric(d.uv_index_max,i),hours:[]};
    days.push(day);
  }
  const byDate=new Map(days.map(d=>[d.date,d]));
  if(Array.isArray(h.time)) for(let i=0;i<Math.min(h.time.length,400);i++){
    const stamp=h.time[i];if(typeof stamp!=='string'||!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(stamp)) continue;
    const day=byDate.get(stamp.slice(0,10));if(!day)continue;
    day.hours.push({time:stamp.slice(11,16),code:numeric(h.weather_code,i),temp:numeric(h.temperature_2m,i),feels:numeric(h.apparent_temperature,i),chance:numeric(h.precipitation_probability,i),wind:numeric(h.wind_speed_10m,i),humidity:numeric(h.relative_humidity_2m,i)});
  }
  if(!days.length) throw new Error('No usable forecast days received.');
  return {city,days,updatedAt:new Date().toISOString(),stale:false,error:''};
}

// The meal planner and grocery checklist are separate, optional tables.
// Existing profiles, chores, notes and photos are never modified.
function optionalTable_(p,name,headers,textRange) {
  const ss=sheets_(p).ss;
  const existing=ss.getSheetByName(name);
  if(existing)return existing;
  return locked_(()=>{
    const found=ss.getSheetByName(name);if(found)return found;
    const sh=ss.insertSheet(name);
    sh.getRange(textRange).setNumberFormat('@');
    sh.appendRow(headers);sh.setFrozenRows(1);
    return sh;
  });
}
function mealsSheet_(p){return optionalTable_(p,'Meals',['Date','Meal','Name','Notes','Recipe URL','Ingredients','Archived'],'A:F');}
function groceriesSheet_(p){return optionalTable_(p,'Groceries',['ID','Item','Purchased','Archived'],'A:B');}
function mealDate_(date){
  if(typeof date!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(date))throw new Error('Select a valid date.');
  const t=new Date(date+'T00:00:00Z');
  if(!Number.isFinite(t.getTime())||t.toISOString().slice(0,10)!==date)throw new Error('Select a valid date.');
  return t.getTime();
}
function mealSlot_(slot){if(!['breakfast','lunch','dinner','snack'].includes(slot))throw new Error('Select a meal.');return slot;}
function mealText_(value,max){
  const s=typeof value==='string'?value.trim():'';
  if(s.length>max||/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/.test(s))throw new Error('Text is too long or invalid.');
  return s;
}
function mealLink_(value){
  const s=mealText_(value,1000);
  // Only a normal web link is stored; the server does not open it.
  if(s&&!/^https?:\/\/[^\s<>]+$/i.test(s))throw new Error('Use a valid https:// or http:// recipe URL.');
  return s;
}
// Sheets may coerce an ISO date into a Date object (or a day serial).
// Normalize before comparison, using the spreadsheet's actual timezone.
function mealRowDate_(value,zone){
  let date='';
  if(Object.prototype.toString.call(value)==='[object Date]'&&Number.isFinite(value.getTime())){
    date=Utilities.formatDate(value,zone,'yyyy-MM-dd');
  }else if(typeof value==='number'&&Number.isFinite(value)&&value>=0&&value<100000){
    date=new Date(Date.UTC(1899,11,30)+Math.floor(value)*86400000).toISOString().slice(0,10);
  }else if(typeof value==='string'){
    date=value.trim().replace(/^'/,'');
  }
  try{mealDate_(date);return date;}catch(_){return '';}
}
function mealRows_(sh){
  const zone=sh.getParent().getSpreadsheetTimeZone();
  return rows_(sh,7).map((r,i)=>({r,row:i+2,date:mealRowDate_(r[0],zone),slot:String(r[1]||'').trim().toLowerCase()}));
}
function getMeals(key,from,to){
  const p=authorized_(key), a=mealDate_(from),b=mealDate_(to);
  if(b<a||b-a>30*86400000)throw new Error('Select up to 31 calendar days.');
  const found=new Map();
  for(const {r,date,slot} of mealRows_(mealsSheet_(p))){
    if(r[6]===true||!date||date<from||date>to||!['breakfast','lunch','dinner','snack'].includes(slot))continue;
    // Older retries may have created duplicate records. Show the last active one.
    found.set(date+'|'+slot,{date,slot,title:String(r[2]||''),notes:String(r[3]||''),recipe:String(r[4]||''),ingredients:String(r[5]||'')});
  }
  return [...found.values()];
}
function saveMeal(key,date,slot,title,notes,recipe,ingredients){
  const p=authorized_(key);mealDate_(date);mealSlot_(slot);
  const name=text_(title,120), memo=mealText_(notes,800), link=mealLink_(recipe), items=mealText_(ingredients,1200);
  const sh=mealsSheet_(p);
  return locked_(()=>{
    const matches=mealRows_(sh).filter(x=>x.date===date&&x.slot===slot);
    const existing=matches[matches.length-1];
    const line=[date,slot,safeCell_(name),safeCell_(memo),safeCell_(link),safeCell_(items),false];
    if(!existing)sh.appendRow(line);else{
      sh.getRange(existing.row,1,1,6).setNumberFormat('@');
      sh.getRange(existing.row,1,1,7).setValues([line]);
      // Preserve duplicate rows for recovery but hide them from the active plan.
      for(const entry of matches.slice(0,-1))if(entry.r[6]!==true)sh.getRange(entry.row,7).setValue(true);
    }
    return {ok:true};
  });
}
function removeMeal(key,date,slot){
  const p=authorized_(key);mealDate_(date);mealSlot_(slot);
  const sh=mealsSheet_(p);
  return locked_(()=>{
    for(const entry of mealRows_(sh))if(entry.date===date&&entry.slot===slot&&entry.r[6]!==true)sh.getRange(entry.row,7).setValue(true);
    return {ok:true};
  });
}
function getGroceries(key){
  const p=authorized_(key);
  return rows_(groceriesSheet_(p),4).filter(r=>r[0]&&r[3]!==true).map(r=>({id:String(r[0]),title:String(r[1]||''),done:r[2]===true}));
}
function addGroceries(key,items){
  const p=authorized_(key);
  if(!Array.isArray(items)||!items.length||items.length>30)throw new Error('Add 1–30 grocery items at a time.');
  const names=[...new Map(items.map(t=>{const n=text_(t,100);return [n.toLocaleLowerCase(),n];})).values()];
  const sh=groceriesSheet_(p);
  return locked_(()=>{
    const rows=rows_(sh,4),active=rows.map((r,i)=>({r,i})).filter(x=>x.r[0]&&x.r[3]!==true), additions=[],reopen=[];
    for(const title of names){
      const existing=active.find(x=>String(x.r[1]).trim().toLocaleLowerCase()===title.toLocaleLowerCase());
      if(existing){if(existing.r[2]===true)reopen.push(existing.i+2);continue;}
      additions.push([Utilities.getUuid(),safeCell_(title),false,false]);
    }
    if(active.length+additions.length>150)throw new Error('Shopping list is full. Clear purchased or remove items first.');
    for(const row of reopen)sh.getRange(row,3).setValue(false);
    if(additions.length)sh.getRange(sh.getLastRow()+1,1,additions.length,4).setValues(additions);
    return {ok:true,added:additions.length,reopened:reopen.length};
  });
}
function setGroceryDone(key,id,done){
  const p=authorized_(key);
  if(!validId_(id)||typeof done!=='boolean')throw new Error('Invalid grocery item.');
  const sh=groceriesSheet_(p);
  return locked_(()=>{
    const i=rows_(sh,4).findIndex(r=>String(r[0])===id&&r[3]!==true);
    if(i<0)throw new Error('Item not found.');
    sh.getRange(i+2,3).setValue(done);return {ok:true};
  });
}
function archiveGrocery(key,id){
  const p=authorized_(key);
  if(!validId_(id))throw new Error('Invalid grocery item.');
  const sh=groceriesSheet_(p);
  return locked_(()=>{
    const i=rows_(sh,4).findIndex(r=>String(r[0])===id);
    if(i>=0)sh.getRange(i+2,4).setValue(true);
    return {ok:true};
  });
}
function clearPurchased(key){
  const p=authorized_(key),sh=groceriesSheet_(p);
  return locked_(()=>{
    const rows=rows_(sh,4);
    for(let i=0;i<rows.length;i++)if(rows[i][2]===true&&rows[i][3]!==true)sh.getRange(i+2,4).setValue(true);
    return {ok:true};
  });
}

// Calendar access is confined to the one configured calendar.
function familyCalendar_(){
  const cal=CONFIG.CALENDAR_ID?CalendarApp.getCalendarById(CONFIG.CALENDAR_ID):CalendarApp.getDefaultCalendar();
  if(!cal)throw new Error('Calendar not found. Check its ID and sharing permissions.');
  return cal;
}
function calendarDate_(value){
  mealDate_(value);
  if(value<'2000-01-01'||value>'2100-12-31')throw new Error('Select a date from 2000 through 2100.');
  return value;
}
function calendarShift_(date,days){
  return new Date(mealDate_(date)+days*86400000).toISOString().slice(0,10);
}
function calendarLocal_(date,time){
  mealDate_(date);
  if(typeof time!=='string'||!/^([01]\d|2[0-3]):[0-5]\d$/.test(time))throw new Error('Enter a valid time.');
  const value=date+' '+time, parsed=Utilities.parseDate(value,CONFIG.TIME_ZONE,'yyyy-MM-dd HH:mm');
  if(Utilities.formatDate(parsed,CONFIG.TIME_ZONE,'yyyy-MM-dd HH:mm')!==value)throw new Error('That local time does not exist. Choose a different time.');
  return parsed;
}
function eventInput_(input){
  if(!input||typeof input!=='object'||typeof input.allDay!=='boolean')throw new Error('Invalid event.');
  const title=text_(input.title,160),date=calendarDate_(input.date),endDate=calendarDate_(input.endDate);
  const location=mealText_(input.location,250),description=mealText_(input.description,1500);
  if(endDate<date||mealDate_(endDate)-mealDate_(date)>366*86400000)throw new Error('Choose an end date within a year of the start date.');
  const start=input.allDay?calendarLocal_(date,'12:00'):calendarLocal_(date,input.startTime);
  const end=input.allDay?calendarLocal_(calendarShift_(endDate,1),'12:00'):calendarLocal_(endDate,input.endTime);
  if(end<=start)throw new Error('The end must be after the start.');
  return {title,location,description,allDay:input.allDay,start,end};
}
function eventEditable_(event){
  // Do not modify invitations, recurring series or special event types.
  try{return event.isOwnedByMe()&&!event.isRecurringEvent()&&event.getGuestList().length===0&&event.getEventType()===CalendarApp.EventType.DEFAULT;}
  catch(_){return false;}
}
function eventDto_(e){
  const allDay=e.isAllDayEvent(),start=allDay?e.getAllDayStartDate():e.getStartTime(),end=allDay?e.getAllDayEndDate():e.getEndTime();
  const date=Utilities.formatDate(start,CONFIG.TIME_ZONE,'yyyy-MM-dd');
  const lastDate=Utilities.formatDate(new Date(end.getTime()-1),CONFIG.TIME_ZONE,'yyyy-MM-dd');
  const endDate=allDay?lastDate:Utilities.formatDate(end,CONFIG.TIME_ZONE,'yyyy-MM-dd');
  let location='',description='',revision='';
  try{location=String(e.getLocation()||'');}catch(_){}
  try{description=String(e.getDescription()||'');}catch(_){}
  try{revision=e.getLastUpdated().toISOString();}catch(_){}
  return {id:e.getId(),title:e.getTitle()||'(Untitled)',date,lastDate,endDate,start:start.toISOString(),end:end.toISOString(),allDay,
    startTime:allDay?'':Utilities.formatDate(start,CONFIG.TIME_ZONE,'HH:mm'),endTime:allDay?'':Utilities.formatDate(end,CONFIG.TIME_ZONE,'HH:mm'),
    location,description,editable:!!revision&&eventEditable_(e),revision};
}
function getCalendarRange(key,from,to){
  authorized_(key);calendarDate_(from);calendarDate_(to);
  if(to<from||mealDate_(to)-mealDate_(from)>41*86400000)throw new Error('Select up to 42 calendar days.');
  // The one-day buffer covers all-day events on calendars in another timezone.
  const cal=familyCalendar_(),start=calendarLocal_(calendarShift_(from,-1),'00:00'),end=calendarLocal_(calendarShift_(to,2),'00:00');
  let skipped=0;const events=[];
  for(const item of cal.getEvents(start,end)){
    try{const event=eventDto_(item);if(event.date<=to&&event.lastDate>=from)events.push(event);}
    catch(_){skipped++;}
  }
  events.sort((a,b)=>a.start.localeCompare(b.start));
  return {from,to,events:events.slice(0,500),truncated:events.length>500,skipped};
}
function calendarEventId_(id){
  if(typeof id!=='string'||!id||id.length>1024||/[\x00-\x1f\x7f]/.test(id))throw new Error('Invalid event ID.');
  return id;
}
function calendarRequestSheet_(p){return optionalTable_(p,'Calendar Requests',['Request ID','Event ID','Created at'],'A:B');}
function createCalendarEvent(key,requestId,input){
  const p=authorized_(key);
  if(!validId_(requestId))throw new Error('Invalid request ID.');
  const args=eventInput_(input),cal=familyCalendar_(),sh=calendarRequestSheet_(p);
  return locked_(()=>{
    const rows=rows_(sh,3),existing=rows.find(r=>String(r[0])===requestId);
    if(existing){
      if(!existing[1])throw new Error('A previous save is unconfirmed. Check Google Calendar before creating another event.');
      const found=cal.getEventById(String(existing[1]));
      if(!found)throw new Error('This request was already used. Check Google Calendar before creating another event.');
      return eventDto_(found);
    }
    // Persist a pending marker before the external write: a retry cannot
    // accidentally create another event after a lost response.
    sh.appendRow([requestId,'',new Date()]);
    SpreadsheetApp.flush();
    const options={description:args.description,location:args.location};
    const event=args.allDay?cal.createAllDayEvent(args.title,args.start,args.end,options):cal.createEvent(args.title,args.start,args.end,options);
    sh.getRange(sh.getLastRow(),2).setValue(event.getId());
    return eventDto_(event);
  });
}
function requireEditableEvent_(cal,id,revision){
  const event=cal.getEventById(calendarEventId_(id));
  if(!event)throw new Error('Event not found. Refresh the calendar.');
  if(!eventEditable_(event))throw new Error('This event must be edited in Google Calendar.');
  if(typeof revision!=='string'||event.getLastUpdated().toISOString()!==revision)throw new Error('This event changed since you opened it. Close and reopen the latest event.');
  return event;
}
function updateCalendarEvent(key,id,revision,input){
  authorized_(key);const args=eventInput_(input),cal=familyCalendar_();
  return locked_(()=>{
    const event=requireEditableEvent_(cal,id,revision);
    if(args.allDay)event.setAllDayDates(args.start,args.end);else event.setTime(args.start,args.end);
    event.setTitle(args.title);event.setLocation(args.location);event.setDescription(args.description);
    return eventDto_(event);
  });
}
function deleteCalendarEvent(key,id,revision){
  authorized_(key);const cal=familyCalendar_();
  return locked_(()=>{
    const event=cal.getEventById(calendarEventId_(id));
    if(!event)return {ok:true};
    requireEditableEvent_(cal,id,revision).deleteEvent();
    return {ok:true};
  });
}
