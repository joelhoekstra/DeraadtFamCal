const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto');
process.env.TZ='America/Toronto';
const props=new Map([['SHEET_ID','calendar-data']]),sheets=new Map();
function sheet(){
  return {data:[],getLastRow(){return this.data.length},appendRow(row){this.data.push(row.slice())},setFrozenRows(){},
    getRange(r,c,h=1,w=1){const self=this;return {setNumberFormat(){},getValues(){return self.data.slice(r-1,r-1+h).map(row=>row.slice(c-1,c-1+w))},setValue(v){self.data[r-1][c-1]=v}}}};
}
const ss={getSheetByName:n=>sheets.get(n)||null,insertSheet:n=>{const sh=sheet();sheets.set(n,sh);return sh}};
let locked=false,counter=0,revision=Date.now(),failCreate=false;const events=new Map();
function midnight(d){return new Date(d.getFullYear(),d.getMonth(),d.getDate());}
function makeEvent(title,start,end,options={},allDay=false){
  const id='event-'+(++counter)+'@google.com';
  const obj={title,start:allDay?midnight(start):start,end:allDay?midnight(end):end,allDay,loc:options.location||'',desc:options.description||'',owned:true,repeat:false,guests:[],type:'DEFAULT',updated:new Date(++revision),
    getId:()=>id,getTitle(){return this.title},getStartTime(){return this.start},getEndTime(){return this.end},isAllDayEvent(){return this.allDay},
    getAllDayStartDate(){return this.start},getAllDayEndDate(){return this.end},getLocation(){return this.loc},getDescription(){return this.desc},
    isOwnedByMe(){return this.owned},isRecurringEvent(){return this.repeat},getGuestList(){return this.guests},getEventType(){return this.type},getLastUpdated(){return this.updated},
    setAllDayDates(s,e){this.allDay=true;this.start=midnight(s);this.end=midnight(e);this.updated=new Date(++revision)},
    setTime(s,e){this.allDay=false;this.start=s;this.end=e;this.updated=new Date(++revision)},
    setTitle(v){this.title=v;this.updated=new Date(++revision)},setLocation(v){this.loc=v;this.updated=new Date(++revision)},setDescription(v){this.desc=v;this.updated=new Date(++revision)},deleteEvent(){events.delete(id)}};
  events.set(id,obj);return obj;
}
const calendar={getEvents:(s,e)=>[...events.values()].filter(x=>x.start<e&&x.end>s),getEventById:id=>events.get(id)||null,
  createEvent:(...args)=>{if(failCreate)throw new Error('Calendar unavailable');return makeEvent(...args)},
  createAllDayEvent:(...args)=>makeEvent(...args,true)};
function formatDate(d,zone,format){
  const parts=Object.fromEntries(new Intl.DateTimeFormat('en-CA',{timeZone:zone,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).formatToParts(d).map(x=>[x.type,x.value]));
  return format.replace('yyyy',parts.year).replace('MM',parts.month).replace('dd',parts.day).replace('HH',parts.hour).replace('mm',parts.minute);
}
const ctx=vm.createContext({
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)})},
  SpreadsheetApp:{openById:id=>{assert.equal(id,'calendar-data');return ss},flush(){}},
  LockService:{getScriptLock:()=>({tryLock(){assert.equal(locked,false);locked=true;return true},releaseLock(){locked=false}})},
  CalendarApp:{getDefaultCalendar:()=>calendar,EventType:{DEFAULT:'DEFAULT'}},
  Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()],parseDate:(date,zone,fmt)=>new Date(date.replace(' ','T')+':00'),formatDate}
});
new vm.Script(fs.readFileSync(path.join(__dirname,'../apps-script/Code.gs'),'utf8')).runInContext(ctx);
const key='a'.repeat(64),bad='b'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));
for(const name of ['getCalendarRange','createCalendarEvent','updateCalendarEvent','deleteCalendarEvent'])assert.throws(()=>ctx[name](bad),/ACCESS_DENIED/);
assert.equal(sheets.size,0);
const input={title:'Appointment',date:'2026-12-20',endDate:'2026-12-20',startTime:'09:00',endTime:'10:30',allDay:false,location:'Office',description:'Bring paperwork'};
const request=crypto.randomUUID(),created=ctx.createCalendarEvent(key,request,input);
assert.equal(created.date,input.date);assert.equal(created.startTime,input.startTime);assert.equal(created.endTime,input.endTime);
assert.equal(created.start,'2026-12-20T14:00:00.000Z');assert.equal(created.editable,true);
assert.equal(ctx.createCalendarEvent(key,request,input).id,created.id);assert.equal(events.size,1);
assert.equal(ctx.getCalendarRange(key,'2026-12-01','2026-12-31').events.length,1);
assert.equal(ctx.getCalendarRange(key,'2026-12-21','2026-12-21').events.length,0);
assert.throws(()=>ctx.getCalendarRange(key,'2026-12-01','2027-01-31'),/42 calendar days/);
assert.throws(()=>ctx.createCalendarEvent(key,crypto.randomUUID(),{...input,endTime:'08:00'}),/end must be after/);
assert.throws(()=>ctx.createCalendarEvent(key,crypto.randomUUID(),{...input,date:'2027-03-14',endDate:'2027-03-14',startTime:'02:30',endTime:'04:00'}),/local time does not exist/);
const updated=ctx.updateCalendarEvent(key,created.id,created.revision,{...input,title:'New title',date:'2026-12-24',endDate:'2026-12-25',allDay:true});
assert.equal(updated.title,'New title');assert.equal(updated.date,'2026-12-24');assert.equal(updated.lastDate,'2026-12-25');assert.equal(updated.endDate,'2026-12-25');assert.equal(updated.allDay,true);
assert.equal(ctx.getCalendarRange(key,'2026-12-25','2026-12-25').events[0].id,created.id);
assert.equal(ctx.getCalendarRange(key,'2026-12-26','2026-12-26').events.length,0);
assert.throws(()=>ctx.updateCalendarEvent(key,created.id,created.revision,input),/changed since/);
events.get(created.id).repeat=true;
assert.equal(ctx.getCalendarRange(key,'2026-12-25','2026-12-25').events[0].editable,false);
assert.throws(()=>ctx.deleteCalendarEvent(key,created.id,updated.revision),/Google Calendar/);
events.get(created.id).repeat=false;events.get(created.id).guests=['guest'];
assert.throws(()=>ctx.updateCalendarEvent(key,created.id,updated.revision,input),/Google Calendar/);
events.get(created.id).guests=[];events.get(created.id).owned=false;
assert.throws(()=>ctx.deleteCalendarEvent(key,created.id,updated.revision),/Google Calendar/);
events.get(created.id).owned=true;
assert.equal(ctx.deleteCalendarEvent(key,created.id,updated.revision).ok,true);assert.equal(events.size,0);
assert.equal(ctx.deleteCalendarEvent(key,created.id,updated.revision).ok,true);
const pending=crypto.randomUUID();failCreate=true;
assert.throws(()=>ctx.createCalendarEvent(key,pending,input),/Calendar unavailable/);failCreate=false;
assert.throws(()=>ctx.createCalendarEvent(key,pending,input),/previous save is unconfirmed/);
assert.equal(events.size,0);
assert.equal(props.get('ACCESS_HASH'),ctx.hash_(key));
console.log('PASS: calendar auth, localized dates, DST validation, range, all-day exclusive end, create/retry, edit, delete, conflict and invited/recurring protection');
