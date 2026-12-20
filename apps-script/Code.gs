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
    now: now.toISOString(), timeZone: CONFIG.TIME_ZONE, theme: householdTheme_(p), weatherLocations: weatherLocations_(p)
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

// Saved public community centres, shared by the household. The first is home.
const WEATHER_LOCATIONS_KEY='WEATHER_LOCATIONS_V1';
function defaultWeatherLocation_(){
  return {id:'default',name:CONFIG.WEATHER_CITY,lat:CONFIG.WEATHER_LAT,lon:CONFIG.WEATHER_LON,zone:CONFIG.TIME_ZONE,provider:'eccc'};
}
function validWeatherPlace_(v){
  return v && typeof v.id==='string' && /^(default|geo-[0-9]{1,16}|ca-[A-Za-z0-9_-]{16})$/.test(v.id) &&
    typeof v.name==='string' && v.name.trim().length>0 && v.name.length<=120 && !/[\x00-\x1f\x7f]/.test(v.name) &&
    typeof v.lat==='number' && Number.isFinite(v.lat) && Math.abs(v.lat)<=90 &&
    typeof v.lon==='number' && Number.isFinite(v.lon) && Math.abs(v.lon)<=180 &&
    typeof v.zone==='string' && /^[A-Za-z0-9_+/-]{1,80}$/.test(v.zone) &&
    (v.provider==='model'||(v.id==='default'&&v.provider==='eccc'));
}
function weatherLocations_(p){
  try{
    const list=JSON.parse(p.getProperty(WEATHER_LOCATIONS_KEY)||'null');
    if(Array.isArray(list)&&list.length>=1&&list.length<=3&&list.every(v=>validWeatherPlace_(v)&&v.zone!=='auto')&&new Set(list.map(v=>v.id)).size===list.length)return list;
  }catch(_){}
  return [defaultWeatherLocation_()];
}
function weatherLocation_(p,id){
  const list=weatherLocations_(p);
  if(id===undefined||id===null||id==='')return list[0];
  const place=list.find(v=>v.id===id);
  if(!place)throw new Error('Weather location no longer saved. Refresh the dashboard.');
  return place;
}
// Normalize common Canadian search forms before passing them to geocoders.
const CANADIAN_PROVINCES_=[['Alberta','AB'],['British Columbia','BC'],['Manitoba','MB'],['New Brunswick','NB'],['Newfoundland and Labrador','NL'],['Nova Scotia','NS'],['Ontario','ON'],['Prince Edward Island','PE'],['Quebec','QC'],['Saskatchewan','SK'],['Northwest Territories','NT'],['Nunavut','NU'],['Yukon','YT']];
function weatherSearchText_(v){return String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim().toLowerCase();}
function weatherProvince_(v){const a=weatherSearchText_(v);return CANADIAN_PROVINCES_.find(p=>p.some(x=>weatherSearchText_(x)===a))?.[0]||'';}
function parseWeatherQuery_(input){
  const name=text_(input,80).replace(/\s+/g,' ');
  if(name.length<3)throw new Error('Enter at least three characters of a town, city or postal code.');
  const compact=name.replace(/[\s-]/g,'').toUpperCase();
  if(/^[ABCEGHJ-NPRSTVXY][0-9][ABCEGHJ-NPRSTV-Z](?:[0-9][ABCEGHJ-NPRSTV-Z][0-9])?$/.test(compact))return {name:compact.slice(0,3),postal:true,canada:true,province:''};
  // Accept "Stratford Ontario", "Stratford, ON", and "Stratford, Ontario, Canada".
  let town=name.replace(/(?:,\s*|\s+)Canada$/i,'').trim(), province='';
  const parts=town.split(',').map(v=>v.trim()).filter(Boolean);
  if(parts.length===2){province=weatherProvince_(parts[1]);if(province)town=parts[0];}
  if(!province&&parts.length===1)for(const [full,abbr] of CANADIAN_PROVINCES_){
    const suffix=[full,abbr].find(x=>weatherSearchText_(town).endsWith(' '+weatherSearchText_(x))&&town.length>x.length+1);
    if(suffix){province=full;town=town.slice(0,-suffix.length).trim();break;}
  }
  const canada=!!province||town!==name&&/Canada$/i.test(name);
  return {name:canada?town:name,postal:false,canada,province};
}
function weatherGeoFetch_(url){
  const response=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
  if(response.getResponseCode()!==200)throw new Error('Location service unavailable.');
  return JSON.parse(response.getContentText());
}
function openMeteoPlaces_(name,canada,province){
  const count=canada?50:25;
  const url='https://geocoding-api.open-meteo.com/v1/search?count='+count+'&language=en&format=json&name='+encodeURIComponent(name)+(canada?'&countryCode=CA':'');
  const raw=weatherGeoFetch_(url);
  if(!raw||typeof raw!=='object'||raw.error)throw new Error('Invalid location search response.');
  return (Array.isArray(raw.results)?raw.results:[]).filter(r=>!province||weatherProvince_(r.admin1)===province).map(r=>{
    const parts=[r.name,r.admin1,r.country].filter((v,i,a)=>typeof v==='string'&&v&&a.indexOf(v)===i);
    return {id:'geo-'+String(r.id),name:parts.join(', ').slice(0,120),lat:r.latitude,lon:r.longitude,zone:r.timezone,provider:'model'};
  }).filter(validWeatherPlace_);
}
function canadaWeatherPlaces_(search){
  // Public Canadian geolocator. For postal codes send only the first three
  // characters (FSA), never the household's full postal code.
  const url='https://geolocator.api.geo.ca/?lang=en&keys='+(search.postal?'fsa,locate':'geonames,locate')+'&q='+encodeURIComponent(search.name);
  const raw=weatherGeoFetch_(url);
  if(!Array.isArray(raw))throw new Error('Invalid Canadian location search response.');
  const desired=weatherSearchText_(search.name), seen=[];
  const matches=raw.filter(r=>{
    if(!r||typeof r.name!=='string'||typeof r.lat!=='number'||typeof r.lng!=='number')return false;
    if(search.postal)return ['fsa','locate'].includes(r.key)&&weatherSearchText_(r.name).split(/[ ,(]/)[0]===desired;
    if(!['geonames','locate'].includes(r.key)||search.province&&weatherProvince_(r.province)!==search.province)return false;
    const category=weatherSearchText_(r.category), place=weatherSearchText_(r.name).split(/[, (]/)[0];
    // Exclude geographic features, addresses and postal ranges returned by broad town searches.
    return !/(river|lake|creek|stream|mountain|island|bay|road|street|intersection|postal|address|park|school|building|railway|water|point|beach|hill|valley|forest|cemetery|bridge|airport)/.test(category)
      && (weatherSearchText_(r.name)===desired||weatherSearchText_(r.name).startsWith(desired+',')||weatherSearchText_(r.name).startsWith(desired+' (')||place===desired);
  });
  for(const r of matches){
    if(seen.some(v=>Math.abs(v.lat-r.lat)<0.08&&Math.abs(v.lon-r.lng)<0.08))continue;
    const province=weatherProvince_(r.province)||r.province||'';
    let label=search.postal?search.name.toUpperCase()+' · postal code area, Canada':r.name;
    if(!search.postal){label=[label,...(province&&!weatherSearchText_(label).includes(weatherSearchText_(province))?[province]:[]),'Canada'].join(', ');}
    const id='ca-'+hash_(String(r.lat.toFixed(4))+','+String(r.lng.toFixed(4))).slice(0,16);
    const place={id,name:label.slice(0,120),lat:r.lat,lon:r.lng,zone:'auto',provider:'model'};
    if(validWeatherPlace_(place))seen.push(place);
    if(seen.length>=10)break;
  }
  return seen;
}
function searchWeatherLocations(key,query){
  authorized_(key);
  const search=parseWeatherQuery_(query), cache=CacheService.getScriptCache(), cacheKey='GEOCODE91_'+hash_(JSON.stringify(search)).slice(0,32);
  try{const cached=JSON.parse(cache.get(cacheKey)||'null');if(Array.isArray(cached))return cached;}catch(_){}
  let results=[],ok=false,failed=false;
  const attempt=fn=>{try{const list=fn();ok=true;for(const p of list)if(!results.some(x=>x.id===p.id))results.push(p);}catch(_){failed=true;}};
  if(search.postal){
    attempt(()=>canadaWeatherPlaces_(search));
    if(!results.length)attempt(()=>openMeteoPlaces_(search.name,true,'').map(p=>({...p,name:search.name+' · '+p.name})).filter(validWeatherPlace_));
  }else if(search.canada){
    attempt(()=>openMeteoPlaces_(search.name,true,search.province));
    if(!results.length)attempt(()=>canadaWeatherPlaces_(search));
  }else{
    // Keep unqualified global search, but give Canadian towns priority.
    attempt(()=>openMeteoPlaces_(search.name,false,''));
    if(!search.name.includes(',')&&!results.some(p=>/\bCanada$/.test(p.name))){
      attempt(()=>openMeteoPlaces_(search.name,true,''));
      if(!results.some(p=>/\bCanada$/.test(p.name)))attempt(()=>canadaWeatherPlaces_(search));
    }
    results.sort((a,b)=>Number(/\bCanada$/.test(b.name))-Number(/\bCanada$/.test(a.name)));
  }
  if(!ok||failed&&!results.length)throw new Error('Location search unavailable. Try again.');
  results=results.slice(0,10);
  // Cache positive results only, so a temporary upstream outage cannot stick.
  if(results.length)try{cache.put(cacheKey,JSON.stringify(results),3600);}catch(_){}
  return results;
}
function resolveWeatherZone_(place){
  if(place.zone!=='auto')return place.zone;
  // The Canadian service does not provide a time zone. Let the weather API
  // resolve it from coordinates (including DST and provincial boundary cases).
  const url='https://api.open-meteo.com/v1/forecast?latitude='+place.lat+'&longitude='+place.lon+'&current=temperature_2m&timezone=auto&forecast_days=1';
  const raw=weatherGeoFetch_(url),zone=raw?.timezone;
  if(typeof zone!=='string'||zone==='auto'||!/^[A-Za-z0-9_+/-]{1,80}$/.test(zone))throw new Error('Could not determine this location’s time zone. Try again.');
  return zone;
}
function changeWeatherLocations(key,action,value){
  const p=authorized_(key);
  if(action==='add'){
    if(!validWeatherPlace_(value)||!(/^(geo-|ca-)/.test(value.id))||value.provider!=='model')throw new Error('Choose a location from the search results.');
    if(weatherLocations_(p).some(v=>v.id===value.id))return weatherLocations_(p);
    if(weatherLocations_(p).length>=3)throw new Error('Save up to three locations. Remove one first.');
    value=Object.assign({},value,{zone:resolveWeatherZone_(value)});
    Utilities.formatDate(new Date(),value.zone,'yyyy-MM-dd');
  }
  return locked_(()=>{
    let list=weatherLocations_(p);
    if(action==='add'){
      if(!list.some(v=>v.id===value.id)){
        if(list.length>=3)throw new Error('Save up to three locations. Remove one first.');
        list.push({id:value.id,name:value.name.trim(),lat:value.lat,lon:value.lon,zone:value.zone,provider:'model'});
      }
    }else if(action==='home'){
      const found=list.find(v=>v.id===value);
      if(!found)throw new Error('Location not found.');
      list=[found,...list.filter(v=>v.id!==value)];
    }else if(action==='remove'){
      if(list.length===1)throw new Error('Keep at least one weather location.');
      if(list[0].id===value)throw new Error('Choose another home location before removing this one.');
      list=list.filter(v=>v.id!==value);
    }else throw new Error('Invalid weather setting.');
    p.setProperty(WEATHER_LOCATIONS_KEY,JSON.stringify(list));
    return list;
  });
}
function weatherCodeText_(code){
  if(code===0)return 'Clear'; if(code===1)return 'Mainly clear'; if(code===2)return 'Partly cloudy'; if(code===3)return 'Overcast';
  if([45,48].includes(code))return 'Fog'; if([51,53,55].includes(code))return 'Drizzle'; if([56,57].includes(code))return 'Freezing drizzle';
  if([61,63,65].includes(code))return 'Rain'; if([66,67].includes(code))return 'Freezing rain'; if([71,73,75,77].includes(code))return 'Snow';
  if([80,81,82].includes(code))return 'Rain showers'; if([85,86].includes(code))return 'Snow showers'; if([95,96,99].includes(code))return 'Thunderstorms';
  return 'Current conditions';
}
// New locations use Open-Meteo modelled current conditions at their community
// coordinates. The original configured station weather is retained.
function getWeather(key,locationId) {
  const p=authorized_(key),place=weatherLocation_(p,locationId);
  const lat=place.lat, lon=place.lon;
  const cacheName='WEATHER3_'+lat+'_'+lon+'_'+place.provider;
  const cache=CacheService.getScriptCache();let previous=null;
  try{previous=JSON.parse(cache.get(cacheName)||'null');}catch(_){}
  if(!previous&&place.provider==='eccc')try{
    const saved=JSON.parse(p.getProperty('LAST_WEATHER')||'null');
    if(saved&&saved.lat===lat&&saved.lon===lon&&saved.weather)previous=Object.assign({},saved.weather,{source:'Environment Canada · '+saved.weather.city});
  }catch(_){}
  const label=w=>Object.assign({},w,{city:place.name,locationId:place.id});
  if(previous&&Date.now()-Date.parse(previous.fetchedAt)<1800000)return label(previous);
  const base=label({temp:null,condition:'Weather unavailable',observedAt:'',stale:true,source:''});
  if(cache.get(cacheName+'_retry'))return previous?label(Object.assign({},previous,{stale:true})):base;
  try {
    let weather;
    if(place.provider==='eccc'){
      const bbox=[lon-.35,lat-.35,lon+.35,lat+.35].join(',');
      const url='https://api.weather.gc.ca/collections/citypageweather-realtime/items?f=json&limit=50&bbox='+encodeURIComponent(bbox);
      const res=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
      if(res.getResponseCode()!==200)throw new Error('Weather service unavailable');
      weather=parseWeather_(JSON.parse(res.getContentText()),lat,lon,place.name);
      weather.source='Environment Canada · '+weather.city;
    }else{
      const url='https://api.open-meteo.com/v1/forecast?latitude='+lat+'&longitude='+lon+'&current=temperature_2m,weather_code&temperature_unit=celsius&timezone=GMT&timeformat=unixtime';
      const res=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
      if(res.getResponseCode()!==200)throw new Error('Weather service unavailable');
      const current=JSON.parse(res.getContentText()).current;
      if(!current||!Number.isFinite(current.temperature_2m)||!Number.isFinite(current.time))throw new Error('No current conditions');
      weather={temp:Math.round(current.temperature_2m),condition:weatherCodeText_(current.weather_code),observedAt:new Date(current.time*1000).toISOString(),stale:false,source:'Open-Meteo · estimated'};
    }
    weather.fetchedAt=new Date().toISOString();
    try{cache.put(cacheName,JSON.stringify(weather),21600);}catch(_){}
    if(place.provider==='eccc')try{p.setProperty('LAST_WEATHER',JSON.stringify({lat,lon,weather}));}catch(_){}
    return label(weather);
  } catch (_) {
    try{cache.put(cacheName+'_retry','1',300);}catch(_){}
    return previous?label(Object.assign({},previous,{stale:true})):base;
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
function getForecast(key,locationId) {
  const place=weatherLocation_(authorized_(key),locationId);
  const lat=place.lat, lon=place.lon, zone=place.zone;
  const cache=CacheService.getScriptCache();
  const cacheKey='FORECAST3_'+lat+'_'+lon+'_'+zone;
  const label=f=>Object.assign({},f,{city:place.name,locationId:place.id,zone});
  const retryKey=cacheKey+'_retry';
  let previous=null;
  try { previous=JSON.parse(cache.get(cacheKey)||'null'); } catch (_) {}
  const today=Utilities.formatDate(new Date(),zone,'yyyy-MM-dd');
  if(previous && previous.days && previous.days[0] && previous.days[0].date===today &&
     Date.now()-Date.parse(previous.updatedAt)<1800000) return label(previous);
  function fallback(){
    if(previous && Array.isArray(previous.days)){
      const days=previous.days.filter(d=>d.date>=today);
      if(days.length) return label(Object.assign({},previous,{days,stale:true}));
    }
    return label({days:[],updatedAt:'',stale:true,error:'Forecast unavailable. Please try again later.'});
  }
  if(cache.get(retryKey)) return fallback();
  try {
    const daily=['weather_code','temperature_2m_max','temperature_2m_min','apparent_temperature_max','apparent_temperature_min','precipitation_probability_max','rain_sum','showers_sum','snowfall_sum','wind_speed_10m_max','wind_gusts_10m_max','sunrise','sunset','uv_index_max'];
    const hourly=['weather_code','temperature_2m','apparent_temperature','precipitation_probability','wind_speed_10m','relative_humidity_2m'];
    const params={latitude:lat,longitude:lon,timezone:zone,forecast_days:14,temperature_unit:'celsius',wind_speed_unit:'kmh',precipitation_unit:'mm',daily:daily.join(','),hourly:hourly.join(',')};
    const url='https://api.open-meteo.com/v1/forecast?'+Object.keys(params).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(params[k])).join('&');
    const response=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
    if(response.getResponseCode()!==200) throw new Error('Forecast service unavailable.');
    const result=parseForecast_(JSON.parse(response.getContentText()),place.name);
    if(result.days[0].date!==today) throw new Error('Forecast dates do not match the local day.');
    // Apps Script cache entries have a maximum size; keep the normalized
    // payload small and never let a cache write failure hide valid forecasts.
    try { cache.put(cacheKey,JSON.stringify(result),21600); } catch (_) {}
    return label(result);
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
// Calendar settings are private script properties. Subscription URLs are never
// returned to the browser, and are not written into the GitHub repository.
const SOURCE_PREF='CALENDAR_SOURCES_V1',SOURCE_COLORS=['#527ac0','#b36a40','#8b65b4','#397d8d','#b45378','#6a843b','#1e6e62'];
const THEMES=['sage','blue','sand','rose'];
function getSources_(p){
  let list=[];try{list=JSON.parse(p.getProperty(SOURCE_PREF)||'[]');}catch(_){throw new Error('Calendar settings could not be read.');}
  if(!Array.isArray(list))throw new Error('Calendar settings could not be read.');
  return list;
}
function sourcePublic_(s){return {id:s.id,kind:s.kind,name:s.name,color:s.color,memberId:s.memberId||'',busyOnly:!!s.busyOnly,googleId:s.kind==='google'?s.target:'',hasLink:s.kind==='ical'};}
function householdTheme_(p){const t=p.getProperty('HOUSEHOLD_THEME_V1');return THEMES.includes(t)?t:'sage';}
function saveHouseholdTheme(key,theme){
  const p=authorized_(key);if(!THEMES.includes(theme))throw new Error('Choose an available theme.');
  p.setProperty('HOUSEHOLD_THEME_V1',theme);return {ok:true};
}
function sourceUrl_(raw){
  if(typeof raw!=='string'||raw.length>1200)throw new Error('Enter a valid calendar subscription link.');
  const url=raw.trim().replace(/^webcal:\/\//i,'https://');
  // Restrict server fetches to known provider calendar publication endpoints.
  // No credentials, arbitrary hosts, ports, fragments, or redirects.
  const m=/^https:\/\/([a-z0-9.-]+)(\/[^\s#\\]*)$/i.exec(url);
  if(!m||/[^\x21-\x7e]/.test(url))throw new Error('Use an HTTPS or webcal subscription link.');
  const host=m[1].toLowerCase(),path=m[2];
  const allowed=(/^(?:p\d+-)?caldav\.icloud\.com$/.test(host)&&/^\/published\//i.test(path))||
    (['outlook.office365.com','outlook.office.com','outlook.live.com','outlook.com'].includes(host)&&/^\/owa\/calendar\//i.test(path))||
    (['calendar.google.com','www.google.com'].includes(host)&&/^\/calendar\/ical\//i.test(path));
  if(!allowed)throw new Error('Direct links support iCloud, Outlook and Google iCal publication links. Other feeds can be subscribed to in Google Calendar first.');
  return url;
}
function availableGoogle_(primary){
  const own=primary.getId();
  return CalendarApp.getAllCalendars().filter(c=>c.getId()!==own).slice(0,200).map(c=>({id:c.getId(),name:String(c.getName()||'Calendar')}));
}
function getCalendarSources(key){
  const p=authorized_(key),sources=getSources_(p).map(sourcePublic_);let google=[],googleError='';
  try{google=availableGoogle_(familyCalendar_());}catch(_){googleError='Google calendar list unavailable. Check sharing permissions.';}
  return {sources,google,googleError};
}
function saveCalendarSource(key,id,input){
  const p=authorized_(key);
  if(!validId_(id)||!input||!['google','ical'].includes(input.kind)||!SOURCE_COLORS.includes(input.color)||typeof input.busyOnly!=='boolean')throw new Error('Invalid calendar settings.');
  const name=text_(input.name,60),memberId=String(input.memberId||'');
  if(memberId)checkMember_(ensureTables_(sheets_(p)),memberId);
  return locked_(()=>{
    const sources=getSources_(p),index=sources.findIndex(s=>s.id===id),old=sources[index];
    if(index<0&&sources.length>=6)throw new Error('Up to six extra calendars are supported.');
    let target;
    if(input.kind==='google'){
      if(typeof input.googleId!=='string'||!availableGoogle_(familyCalendar_()).some(c=>c.id===input.googleId))throw new Error('Choose a calendar shared with the Google account hosting the app.');
      target=input.googleId;
    }else{
      target=input.url?sourceUrl_(input.url):old?.kind==='ical'?old.target:'';
      if(!target)throw new Error('Paste a calendar subscription link.');
    }
    if(sources.some(s=>s.id!==id&&s.kind===input.kind&&s.target===target))throw new Error('This calendar is already connected.');
    const record={id,kind:input.kind,name,memberId,color:input.color,busyOnly:input.busyOnly,target};
    if(index<0)sources.push(record);else sources[index]=record;
    const encoded=JSON.stringify(sources),bytes=encodeURIComponent(encoded).replace(/%[\da-f]{2}/gi,'x').length;
    if(bytes>8500)throw new Error('Calendar settings are too large. Try shorter links or fewer calendars.');
    p.setProperty(SOURCE_PREF,encoded);return {ok:true};
  });
}
function removeCalendarSource(key,id){
  const p=authorized_(key);if(!validId_(id))throw new Error('Invalid calendar.');
  return locked_(()=>{p.setProperty(SOURCE_PREF,JSON.stringify(getSources_(p).filter(s=>s.id!==id)));return {ok:true};});
}
function sourceEvent_(event,source){
  // An event from a secondary calendar must not be editable via the primary
  // calendar mutation endpoints, even when its provider ID happens to match.
  const e={...event,id:'source:'+source.id+':'+hash_(event.id+'|'+event.start).slice(0,40),sourceId:source.id,sourceName:source.name,color:source.color,
    memberId:source.memberId||'',editable:false,revision:''};
  if(source.busyOnly){e.title='Busy';e.location='';e.description='';}
  return e;
}
function readGoogleRange_(cal,from,to){
  const start=calendarLocal_(calendarShift_(from,-1),'00:00'),end=calendarLocal_(calendarShift_(to,2),'00:00'),events=[];let skipped=0;
  for(const item of cal.getEvents(start,end)){
    try{const event=eventDto_(item);if(event.date<=to&&event.lastDate>=from)events.push(event);}catch(_){skipped++;}
  }
  return {events,skipped};
}
function calendarRangeGuard_(from,to){
  calendarDate_(from);calendarDate_(to);
  if(to<from||mealDate_(to)-mealDate_(from)>41*86400000)throw new Error('Select up to 42 calendar days.');
}
function getCalendarRange(key,from,to){
  const p=authorized_(key);calendarRangeGuard_(from,to);
  const sources=getSources_(p),warnings=[],events=[];let primaryReady=false,skipped=0;
  try{
    const r=readGoogleRange_(familyCalendar_(),from,to);events.push(...r.events.map(e=>({...e,sourceId:'family',sourceName:'Family calendar',color:'#1e6e62',memberId:''})));skipped+=r.skipped;primaryReady=true;
  }catch(_){warnings.push('Family calendar unavailable. Check Google permissions.');}
  for(const source of sources.filter(s=>s.kind==='google')){
    try{
      const cal=CalendarApp.getCalendarById(source.target);if(!cal)throw new Error('Unavailable');
      const r=readGoogleRange_(cal,from,to);events.push(...r.events.map(e=>sourceEvent_(e,source)));
      if(r.skipped)warnings.push(source.name+': some events could not be read.');
    }catch(_){warnings.push(source.name+': calendar unavailable. Check sharing permissions.');}
  }
  events.sort((a,b)=>a.start.localeCompare(b.start));
  return {from,to,events:events.slice(0,500),truncated:events.length>500,skipped,warnings,primaryReady,sources:sources.map(sourcePublic_)};
}
function getSubscribedCalendarRange(key,id,from,to){
  const p=authorized_(key);calendarRangeGuard_(from,to);
  const source=getSources_(p).find(s=>s.id===id&&s.kind==='ical');
  if(!source)throw new Error('Subscription not found.');
  const url=sourceUrl_(source.target),cacheKey='ics8:'+hash_(JSON.stringify(source)+'|'+from+'|'+to),cache=CacheService.getScriptCache();
  let cached=null;try{cached=JSON.parse(cache.get(cacheKey)||'null');}catch(_){}
  if(cached&&Date.now()-cached.fetched<5*60000)return cached;
  try{
    const response=UrlFetchApp.fetch(url,{muteHttpExceptions:true,followRedirects:false,validateHttpsCertificates:true,headers:{Accept:'text/calendar'}});
    if(response.getResponseCode()!==200)throw new Error('Calendar feed unavailable');
    const body=response.getContentText();
    if(body.length>2000000)throw new Error('Calendar feed too large');
    const result=icalRange_(body,from,to);
    const data={id,from,to,events:result.events.slice(0,250).map(e=>sourceEvent_(e,source)),warning:result.issues||result.events.length>250?'Some subscription events could not be displayed. Check the original calendar.':'',fetched:Date.now()};
    try{const json=JSON.stringify(data);if(encodeURIComponent(json).replace(/%[\da-f]{2}/gi,'x').length<95000)cache.put(cacheKey,json,21600);}catch(_){}
    return data;
  }catch(_){
    if(cached)return {...cached,warning:'Subscription refresh failed; showing last downloaded events.'};
    return {id,from,to,events:[],warning:'Subscription unavailable. Check the link or use Google Calendar’s From URL subscription.',fetched:0};
  }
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

// Bounded iCalendar reader. Unsupported recurrence/timezone forms are
// reported as incomplete instead of inventing appointments.
const ICAL_DAY=86400000,ICAL_WEEKDAYS=['SU','MO','TU','WE','TH','FR','SA'];
const ICAL_WINDOWS={'Eastern Standard Time':'America/Toronto','Central Standard Time':'America/Chicago','Mountain Standard Time':'America/Denver','Pacific Standard Time':'America/Los_Angeles','Atlantic Standard Time':'America/Halifax','Newfoundland Standard Time':'America/St_Johns','GMT Standard Time':'Europe/London','W. Europe Standard Time':'Europe/Berlin','UTC':'UTC'};
function icalProperty_(line){
  let quote=false,index=-1;
  for(let i=0;i<line.length;i++){if(line[i]==='"')quote=!quote;if(line[i]===':'&&!quote){index=i;break;}}
  if(index<1)return null;
  const bits=line.slice(0,index).match(/(?:[^;"]|"[^"]*")+/g)||[],name=String(bits.shift()||'').toUpperCase(),params={};
  for(const b of bits){const j=b.indexOf('=');if(j>0)params[b.slice(0,j).toUpperCase()]=b.slice(j+1).replace(/^"|"$/g,'');}
  return {name,params,value:line.slice(index+1)};
}
function icalText_(v){return String(v||'').replace(/\\([nN,;\\])/g,(_,c)=>c==='n'||c==='N'?'\n':c);}
function icalFirst_(event,name){return event[name]?.[0];}
function icalZone_(raw){
  let zone=ICAL_WINDOWS[raw]||raw||CONFIG.TIME_ZONE;
  if(zone==='Etc/UTC'||zone==='GMT')zone='UTC';
  if(zone!=='UTC'&&!/^[A-Za-z][A-Za-z0-9_+\-]+(?:\/[A-Za-z0-9_+\-]+)+$/.test(zone))throw new Error('Unsupported timezone');
  // Validate known IANA names when Intl is available; never silently use
  // an unknown Windows or custom VTIMEZONE identifier.
  if(typeof Intl!=='undefined')new Intl.DateTimeFormat('en-CA',{timeZone:zone});
  return zone;
}
function icalStamp_(prop,defaultZone){
  if(!prop)throw new Error('Missing date');
  const m=/^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})(Z)?)?$/.exec(prop.value);
  if(!m)throw new Error('Unsupported date');
  const y=+m[1],mon=+m[2],day=+m[3],h=+(m[4]||0),min=+(m[5]||0),sec=+(m[6]||0);
  const wall=Date.UTC(y,mon-1,day,h,min,sec),d=new Date(wall);
  if(y<1900||y>2200||d.getUTCFullYear()!==y||d.getUTCMonth()!==mon-1||d.getUTCDate()!==day||h>23||min>59||sec>59)throw new Error('Invalid date');
  const allDay=!m[4];return {wall,allDay,zone:allDay?CONFIG.TIME_ZONE:m[7]?'UTC':icalZone_(prop.params.TZID||defaultZone)};
}
function icalInstant_(stamp){
  if(stamp.zone==='UTC'&&!stamp.allDay)return stamp.wall;
  const value=new Date(stamp.wall).toISOString().slice(0,19).replace('T',' ');
  const date=Utilities.parseDate(value,stamp.zone,'yyyy-MM-dd HH:mm:ss');
  if(!Number.isFinite(date.getTime()))throw new Error('Invalid timezone conversion');
  return date.getTime();
}
function icalKey_(stamp){return stamp.allDay?'D:'+new Date(stamp.wall).toISOString().slice(0,10):'T:'+icalInstant_(stamp);}
function icalDuration_(event,start,zone){
  const finish=icalFirst_(event,'DTEND'),duration=icalFirst_(event,'DURATION');let ms;
  if(finish){const end=icalStamp_(finish,zone);if(end.allDay!==start.allDay)throw new Error('Mixed event dates');ms=start.allDay?end.wall-start.wall:icalInstant_(end)-icalInstant_(start);}
  else if(duration){
    const m=/^P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/.exec(duration.value);
    if(!m)throw new Error('Unsupported duration');ms=(+(m[1]||0)*7+ +(m[2]||0))*ICAL_DAY+(+(m[3]||0)*3600+ +(m[4]||0)*60+ +(m[5]||0))*1000;
  }else ms=start.allDay?ICAL_DAY:1000;
  if(!Number.isFinite(ms)||ms<0||ms>366*ICAL_DAY||(start.allDay&&ms%ICAL_DAY))throw new Error('Unsupported event duration');
  return Math.max(ms,start.allDay?ICAL_DAY:1000);
}
function icalDto_(event,stamp,duration,uid,from,to){
  const start=icalInstant_(stamp),end=stamp.allDay?icalInstant_({...stamp,wall:stamp.wall+duration}):start+duration;
  const date=stamp.allDay?new Date(stamp.wall).toISOString().slice(0,10):Utilities.formatDate(new Date(start),CONFIG.TIME_ZONE,'yyyy-MM-dd');
  const lastDate=stamp.allDay?new Date(stamp.wall+duration-1).toISOString().slice(0,10):Utilities.formatDate(new Date(end-1),CONFIG.TIME_ZONE,'yyyy-MM-dd');
  if(date>to||lastDate<from)return null;
  return {id:uid+'|'+icalKey_(stamp),title:icalText_(icalFirst_(event,'SUMMARY')?.value).slice(0,200)||'(Untitled)',date,lastDate,
    endDate:stamp.allDay?lastDate:Utilities.formatDate(new Date(end),CONFIG.TIME_ZONE,'yyyy-MM-dd'),start:new Date(start).toISOString(),end:new Date(end).toISOString(),allDay:stamp.allDay,
    startTime:stamp.allDay?'':Utilities.formatDate(new Date(start),CONFIG.TIME_ZONE,'HH:mm'),endTime:stamp.allDay?'':Utilities.formatDate(new Date(end),CONFIG.TIME_ZONE,'HH:mm'),
    location:icalText_(icalFirst_(event,'LOCATION')?.value).slice(0,250),description:icalText_(icalFirst_(event,'DESCRIPTION')?.value).slice(0,1500),editable:false,revision:''};
}
function icalRule_(value){
  const r={};for(const pair of value.toUpperCase().split(';')){const [k,v,...more]=pair.split('=');if(!k||!v||more.length||r[k])throw new Error('Unsupported recurrence');r[k]=v;}
  if(!['DAILY','WEEKLY','MONTHLY','YEARLY'].includes(r.FREQ)||Object.keys(r).some(k=>!['FREQ','INTERVAL','COUNT','UNTIL','BYDAY','BYMONTH','BYMONTHDAY','BYSETPOS','WKST'].includes(k)))throw new Error('Unsupported recurrence');
  const nums=(key,min,max,nonzero=false)=>{if(!r[key])return [];const a=r[key].split(',').map(Number);if(a.some(v=>!Number.isInteger(v)||v<min||v>max||(nonzero&&v===0)))throw new Error('Unsupported recurrence');return a;};
  const one=(k,max)=>{if(!r[k])return null;if(!/^\d+$/.test(r[k])||+r[k]<1||+r[k]>max)throw new Error('Unsupported recurrence');return +r[k];};
  const byday=(r.BYDAY||'').split(',').filter(Boolean).map(v=>{const m=/^([+-]?\d{1,2})?(SU|MO|TU|WE|TH|FR|SA)$/.exec(v);if(!m||(m[1]&&(!+m[1]||Math.abs(+m[1])>53||!['MONTHLY','YEARLY'].includes(r.FREQ))))throw new Error('Unsupported weekday');return {n:+(m[1]||0),day:ICAL_WEEKDAYS.indexOf(m[2])};});
  const wkst=ICAL_WEEKDAYS.indexOf(r.WKST||'MO');if(wkst<0)throw new Error('Unsupported week start');
  if(r.COUNT&&r.UNTIL)throw new Error('Unsupported recurrence');
  return {freq:r.FREQ,interval:one('INTERVAL',10000)||1,count:one('COUNT',1000000),until:r.UNTIL,byday,months:nums('BYMONTH',1,12),monthdays:nums('BYMONTHDAY',-31,31,true),positions:nums('BYSETPOS',-366,366,true),wkst};
}
function icalMonthLen_(y,m){return new Date(Date.UTC(y,m+1,0)).getUTCDate();}
function icalRuleDates_(start,rule,from,to,duration,emit,budget){
  const first=new Date(start.wall),base=Date.UTC(first.getUTCFullYear(),first.getUTCMonth(),first.getUTCDate()),time=start.wall-base;
  const endLimit=mealDate_(to)+3*ICAL_DAY,lower=mealDate_(from)-duration-3*ICAL_DAY;
  let origin=base;
  if(rule.freq==='WEEKLY')origin=base-((first.getUTCDay()-rule.wkst+7)%7)*ICAL_DAY;
  if(rule.freq==='MONTHLY')origin=Date.UTC(first.getUTCFullYear(),first.getUTCMonth(),1);
  if(rule.freq==='YEARLY')origin=Date.UTC(first.getUTCFullYear(),0,1);
  const period=(k)=>{
    const n=k*rule.interval,d=new Date(origin);
    if(rule.freq==='DAILY')return [origin+n*ICAL_DAY,origin+(n+1)*ICAL_DAY];
    if(rule.freq==='WEEKLY')return [origin+n*7*ICAL_DAY,origin+(n+1)*7*ICAL_DAY];
    if(rule.freq==='MONTHLY')return [Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+n,1),Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+n+1,1)];
    return [Date.UTC(d.getUTCFullYear()+n,0,1),Date.UTC(d.getUTCFullYear()+n+1,0,1)];
  };
  let until=null;if(rule.until)until=icalStamp_({value:rule.until,params:{}},start.zone);
  let count=1,k=0;
  // With no COUNT, skip whole periods before the requested range. COUNT
  // rules must count from DTSTART, including earlier occurrences.
  if(!rule.count&&lower>origin){
    const d=new Date(lower),o=new Date(origin),delta=rule.freq==='DAILY'?(lower-origin)/ICAL_DAY:rule.freq==='WEEKLY'?(lower-origin)/(7*ICAL_DAY):rule.freq==='MONTHLY'?(d.getUTCFullYear()-o.getUTCFullYear())*12+d.getUTCMonth()-o.getUTCMonth():d.getUTCFullYear()-o.getUTCFullYear();
    k=Math.max(0,Math.floor(delta/rule.interval)-1);
  }
  for(;k<100000;k++){
    const [lo,hi]=period(k);if(lo>endLimit||!Number.isFinite(lo)||rule.count&&count>=rule.count)break;
    if(until&&lo>until.wall+2*ICAL_DAY)break;
    const candidates=[];
    for(let day=lo;day<hi;day+=ICAL_DAY){
      if(--budget.left<0)throw new Error('Recurrence expansion limit');
      const d=new Date(day),y=d.getUTCFullYear(),m=d.getUTCMonth(),dom=d.getUTCDate(),wd=d.getUTCDay(),ml=icalMonthLen_(y,m);
      if(rule.months.length&&!rule.months.includes(m+1))continue;
      if(rule.monthdays.length&&!rule.monthdays.some(n=>n>0?n===dom:ml+1+n===dom))continue;
      if(rule.byday.length){
        const match=rule.byday.some(x=>{
          if(x.day!==wd)return false;if(!x.n)return true;
          if(rule.freq==='YEARLY'&&!rule.months.length){const doy=Math.floor((day-Date.UTC(y,0,1))/ICAL_DAY)+1,len=(Date.UTC(y+1,0,1)-Date.UTC(y,0,1))/ICAL_DAY;return x.n>0?Math.ceil(doy/7)===x.n:-Math.ceil((len-doy+1)/7)===x.n;}
          return x.n>0?Math.ceil(dom/7)===x.n:-Math.ceil((ml-dom+1)/7)===x.n;
        });if(!match)continue;
      }else if(rule.freq==='WEEKLY'&&wd!==first.getUTCDay())continue;
      else if(['MONTHLY','YEARLY'].includes(rule.freq)&&!rule.monthdays.length&&dom!==first.getUTCDate())continue;
      if(rule.freq==='YEARLY'&&!rule.months.length&&!rule.monthdays.length&&!rule.byday.length&&m!==first.getUTCMonth())continue;
      candidates.push(day+time);
    }
    const dates=rule.positions.length?Array.from(new Set(rule.positions.map(n=>candidates[n>0?n-1:candidates.length+n]).filter(n=>n!==undefined))).sort((a,b)=>a-b):candidates;
    for(const wall of dates){
      if(wall<=start.wall)continue;
      const stamp={...start,wall};
      if(until&&(until.zone==='UTC'&&!until.allDay?icalInstant_(stamp)>icalInstant_(until):wall>until.wall+(until.allDay?ICAL_DAY-1:0)))return;
      if(rule.count&&count>=rule.count)return;
      count++;
      if(wall>=lower&&wall<=endLimit)emit(stamp);
    }
  }
}
function icalRange_(body,from,to){
  if(typeof body!=='string'||!/^\s*(?:\uFEFF)?BEGIN:VCALENDAR\b/i.test(body))throw new Error('Not an iCalendar feed');
  const events=[],stack=[],budget={left:200000},groups=new Map();let zone=CONFIG.TIME_ZONE,current=null,issues=0;
  for(const line of body.replace(/\r\n|\r/g,'\n').replace(/\n[ \t]/g,'').split('\n')){
    const p=icalProperty_(line);if(!p)continue;
    if(p.name==='BEGIN'){stack.push(p.value.toUpperCase());if(p.value.toUpperCase()==='VEVENT'&&stack.length===2)current={};continue;}
    if(p.name==='END'){if(stack.pop()!==p.value.toUpperCase())throw new Error('Malformed iCalendar');if(p.value.toUpperCase()==='VEVENT'&&current){const uid=icalFirst_(current,'UID')?.value;if(uid){if(!groups.has(uid))groups.set(uid,[]);groups.get(uid).push(current);}else issues++;current=null;}continue;}
    if(stack.length===1&&p.name==='X-WR-TIMEZONE')zone=p.value;
    if(current&&stack.length===2)(current[p.name]||(current[p.name]=[])).push(p);
  }
  if(stack.length)throw new Error('Incomplete iCalendar');
  const cancelled=e=>icalFirst_(e,'STATUS')?.value.toUpperCase()==='CANCELLED';
  const seq=e=>Number(icalFirst_(e,'SEQUENCE')?.value)||0;
  for(const [uid,items] of groups){
    if(events.length>=500||budget.left<0){issues++;break;}
    const masters=items.filter(e=>!e['RECURRENCE-ID']).sort((a,b)=>seq(b)-seq(a)),master=masters[0];
    if(master&&cancelled(master))continue;
    const overrides=new Map();
    for(const e of items.filter(e=>e['RECURRENCE-ID'])){
      try{const p=icalFirst_(e,'RECURRENCE-ID');if(p.params.RANGE)issues++;const key=icalKey_(icalStamp_(p,icalFirst_(master||e,'DTSTART')?.params.TZID||zone));if(!overrides.has(key)||seq(e)>=seq(overrides.get(key)))overrides.set(key,e);}catch(_){issues++;}
    }
    if(master){
      try{
        const start=icalStamp_(icalFirst_(master,'DTSTART'),zone),duration=icalDuration_(master,start,zone),excluded=new Set(),seen=new Set();
        for(const prop of master.EXDATE||[])for(const v of prop.value.split(',')){try{excluded.add(icalKey_(icalStamp_({...prop,value:v},start.zone)));}catch(_){issues++;}}
        const emit=stamp=>{
          if(events.length>=500){issues++;return;}
          const key=icalKey_(stamp);if(seen.has(key)||excluded.has(key)||overrides.has(key))return;seen.add(key);
          const ev=icalDto_(master,stamp,duration,uid,from,to);if(ev)events.push(ev);
        };
        emit(start);
        for(const prop of master.RDATE||[])for(const v of prop.value.split(',')){try{emit(icalStamp_({...prop,value:v},start.zone));}catch(_){issues++;}}
        for(const prop of master.RRULE||[]){try{icalRuleDates_(start,icalRule_(prop.value),from,to,duration,emit,budget);}catch(_){issues++;}}
        if(master.EXRULE)issues++;
      }catch(_){issues++;}
    }
    for(const e of overrides.values()){
      if(cancelled(e))continue;
      try{const stamp=icalStamp_(icalFirst_(e,'DTSTART'),zone),duration=icalDuration_(e,stamp,zone),ev=icalDto_(e,stamp,duration,uid,from,to);if(ev)events.push(ev);}catch(_){issues++;}
    }
  }
  return {events:events.sort((a,b)=>a.start.localeCompare(b.start)),issues};
}

// TEMPORARY INSTALLATION HELPER — run once in the Apps Script editor.
// Copy the access key from the execution log, then DELETE this function
// before deploying the web app. Keep setupFamilyCalendar_ above unchanged.
function adminSetup() {
  setupFamilyCalendar_();
}
