const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),crypto=require('node:crypto'),path=require('node:path');
const props=new Map(),cache=new Map(),primary={getId:()=> 'family-id',getName:()=> 'Family',getEvents:()=>[]},work={getId:()=> 'work-id',getName:()=> 'Work',getEvents:()=>[{
  getId:()=> 'private-event',getTitle:()=> 'Confidential meeting',isAllDayEvent:()=>false,getStartTime:()=>new Date('2026-12-20T15:00:00Z'),getEndTime:()=>new Date('2026-12-20T16:00:00Z'),
  getLocation:()=> 'Private location',getDescription:()=> 'Secret notes',getLastUpdated:()=>new Date(),isOwnedByMe:()=>true,isRecurringEvent:()=>false,getGuestList:()=>[],getEventType:()=> 'DEFAULT'
}]};
function parts(d,z){return Object.fromEntries(new Intl.DateTimeFormat('en-CA',{timeZone:z,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'}).formatToParts(d).map(p=>[p.type,p.value]));}
function formatDate(d,z,f){const p=parts(d,z);return f.replace('yyyy',p.year).replace('MM',p.month).replace('dd',p.day).replace('HH',p.hour).replace('mm',p.minute).replace('ss',p.second);}
function parseDate(v,z){const desired=Date.parse(v.replace(' ','T')+(v.length===16?':00':'')+'Z');let t=desired;for(let i=0;i<4;i++){const p=parts(new Date(t),z),observed=Date.UTC(+p.year,+p.month-1,+p.day,+p.hour,+p.minute,+p.second);t+=desired-observed;}return new Date(t);}
let body='',fetches=0,fail=false;
const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},
  LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},SpreadsheetApp:{flush(){}},
  CalendarApp:{getDefaultCalendar:()=>primary,getAllCalendars:()=>[primary,work],getCalendarById:id=>id==='work-id'?work:null,EventType:{DEFAULT:'DEFAULT'}},
  CacheService:{getScriptCache:()=>({get:k=>cache.get(k),put:(k,v)=>cache.set(k,v)})},
  UrlFetchApp:{fetch:(url,opts)=>{assert.match(url,/^https:\/\/p12-caldav\.icloud\.com\/published\//);assert.equal(opts.followRedirects,false);fetches++;if(fail)throw Error('Network error');return {getResponseCode:()=>200,getContentText:()=>body};}},
  Utilities:{formatDate,parseDate,DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()]}
});
new vm.Script(fs.readFileSync(path.join(__dirname,'../apps-script/Code.gs'),'utf8')).runInContext(ctx);
const key='a'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));const bad='b'.repeat(64);
for(const f of ['getCalendarSources','saveCalendarSource','removeCalendarSource','getSubscribedCalendarRange','saveHouseholdTheme'])assert.throws(()=>ctx[f](bad),/ACCESS_DENIED/);
const feed=(events)=>['BEGIN:VCALENDAR','VERSION:2.0',...events.flatMap(e=>['BEGIN:VEVENT',...e,'END:VEVENT']),'END:VCALENDAR'].join('\r\n');
body=feed([
  ['UID:daily','DTSTART;TZID=America/Toronto:20261219T090000','DTEND;TZID=America/Toronto:20261219T100000','RRULE:FREQ=DAILY;COUNT=4','EXDATE;TZID=America/Toronto:20261220T090000','SUMMARY:Daily'],
  ['UID:daily','RECURRENCE-ID;TZID=America/Toronto:20261221T090000','DTSTART;TZID=America/Toronto:20261221T110000','DTEND;TZID=America/Toronto:20261221T120000','SUMMARY:Moved'],
  ['UID:daily','RECURRENCE-ID;TZID=America/Toronto:20261222T090000','STATUS:CANCELLED'],
  ['UID:holiday','DTSTART;VALUE=DATE:20261224','DTEND;VALUE=DATE:20261226','SUMMARY:Two-day holiday'],
  ['UID:weekly','DTSTART:20261214T150000Z','DTEND:20261214T160000Z','RRULE:FREQ=WEEKLY;BYDAY=MO,WE;COUNT=5','SUMMARY:Weekly'],
  ['UID:monthly','DTSTART:20261030T150000Z','RRULE:FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1','SUMMARY:Last weekday'],
  ['UID:extra','DTSTART:20261205T150000Z','RDATE:20261223T150000Z','SUMMARY:Additional date']
]);
let result=ctx.icalRange_(body,'2026-12-19','2026-12-31');
assert.equal(result.issues,0);
assert.deepEqual(Array.from(result.events.filter(e=>/Daily|Moved/.test(e.title)),e=>e.date+' '+e.startTime),['2026-12-19 09:00','2026-12-21 11:00']);
assert.equal(result.events.find(e=>e.title==='Two-day holiday').lastDate,'2026-12-25');
assert.deepEqual(Array.from(result.events.filter(e=>e.title==='Weekly'),e=>e.date),['2026-12-21','2026-12-23','2026-12-28']);
assert.equal(result.events.find(e=>e.title==='Last weekday').date,'2026-12-31');
assert.equal(result.events.find(e=>e.title==='Additional date').date,'2026-12-23');
const dst=ctx.icalRange_(feed([['UID:dst','DTSTART;TZID=America/Toronto:20270307T090000','RRULE:FREQ=WEEKLY;COUNT=3','SUMMARY:Same wall clock']]),'2027-03-07','2027-03-22');
assert.deepEqual(Array.from(dst.events,e=>e.start),['2027-03-07T14:00:00.000Z','2027-03-14T13:00:00.000Z','2027-03-21T13:00:00.000Z']);
assert.ok(ctx.icalRange_(feed([['UID:unsupported','DTSTART:20261220T090000Z','RRULE:FREQ=HOURLY','SUMMARY:X']]),'2026-12-20','2026-12-21').issues>0);
for(const url of ['http://p12-caldav.icloud.com/published/a','https://evil.example/calendar.ics','https://p12-caldav.icloud.com@evil.example/published/a','https://p12-caldav.icloud.com:443/published/a','https://p12-caldav.icloud.com/other/a'])assert.throws(()=>ctx.sourceUrl_(url));
const src=crypto.randomUUID(),ical=crypto.randomUUID();
assert.throws(()=>ctx.saveCalendarSource(key,src,{kind:'google',name:'Primary',googleId:'family-id',color:'#527ac0',busyOnly:false}),/Choose a calendar/);
ctx.saveCalendarSource(key,src,{kind:'google',name:'Work',googleId:'work-id',color:'#527ac0',busyOnly:true});
ctx.saveCalendarSource(key,ical,{kind:'ical',name:'Apple',url:'webcal://p12-caldav.icloud.com/published/secret-token',color:'#b36a40',busyOnly:true});
const settings=ctx.getCalendarSources(key);assert.equal(settings.sources.length,2);assert.ok(!JSON.stringify(settings).includes('secret-token'));
const range=ctx.getCalendarRange(key,'2026-12-20','2026-12-20');assert.equal(range.events[0].title,'Busy');assert.equal(range.events[0].description,'');assert.equal(range.events[0].location,'');assert.equal(range.events[0].editable,false);assert.ok(range.primaryReady);
const subscription=ctx.getSubscribedCalendarRange(key,ical,'2026-12-19','2026-12-31');assert.ok(subscription.events.length>0);assert.ok(subscription.events.every(e=>e.title==='Busy'&&!e.description&&!e.location&&!e.editable));assert.equal(fetches,1);
ctx.getSubscribedCalendarRange(key,ical,'2026-12-19','2026-12-31');assert.equal(fetches,1);
for(const [k,v] of cache){const x=JSON.parse(v);x.fetched-=360000;cache.set(k,JSON.stringify(x));}fail=true;
assert.match(ctx.getSubscribedCalendarRange(key,ical,'2026-12-19','2026-12-31').warning,/last downloaded/);
ctx.removeCalendarSource(key,ical);assert.throws(()=>ctx.getSubscribedCalendarRange(key,ical,'2026-12-19','2026-12-31'),/not found/);
ctx.saveHouseholdTheme(key,'rose');assert.equal(ctx.householdTheme_(ctx.authorized_(key)),'rose');assert.throws(()=>ctx.saveHouseholdTheme(key,'invalid'));
assert.equal(props.get('ACCESS_HASH'),ctx.hash_(key));
console.log('PASS: calendar source authorization, provider URL safety, private links, Google read-only/busy redaction, iCal recurring events, cancellations, exceptions, DST, all-day, cache and stale warnings, theme persistence');
