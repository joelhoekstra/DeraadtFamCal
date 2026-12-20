const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),crypto=require('node:crypto'),path=require('node:path');
const props=new Map([['SHEET_ID','calendar']]),sheets=new Map();
function sheet(){
  return {data:[],getParent(){return ss},getLastRow(){return this.data.length},appendRow(r){this.data.push(r.slice())},setFrozenRows(){},
    getRange(r,c,h=1,w=1){
      const self=this;
      if(typeof r==='string'){if(r==='E1'){r=1;c=5;}else return {setNumberFormat(){}};}
      return {setNumberFormat(){},getValues(){return Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>self.data[r-1+i]?.[c-1+j]??''))},
        setValues(values){values.forEach((row,i)=>{const dst=self.data[r-1+i]||(self.data[r-1+i]=[]);row.forEach((v,j)=>dst[c-1+j]=v)})},
        getValue(){return self.data[r-1]?.[c-1]??''},setValue(v){self.data[r-1][c-1]=v}};
    }};
}
const old=sheet();old.appendRow(['ID','Title','Completed','Updated at','Member ID']);const legacy=crypto.randomUUID();old.appendRow([legacy,'Laundry',false,'2026-12-20T12:00:00Z','']);sheets.set('Chores',old);
const profile=sheet();profile.appendRow(['Name','Photo file ID']);profile.appendRow(['Family','profile-picture']);sheets.set('Profile',profile);
const ss={getSpreadsheetTimeZone:()=> 'America/Toronto',getSheetByName:n=>sheets.get(n)||null,insertSheet:n=>{const sh=sheet();sheets.set(n,sh);return sh}};
const ids=Array.from({length:4},()=>crypto.randomUUID()),[a,b,c,parent]=ids;
const memberSheet=sheet();memberSheet.appendRow(['ID','Name','Photo file ID','Archived']);ids.forEach((x,i)=>memberSheet.appendRow([x,['Alex','Sam','Riley','Parent'][i],'',false]));sheets.set('Members',memberSheet);
const notes=sheet();notes.appendRow(['ID','Text','Updated at','Archived']);sheets.set('Notes',notes);
let locked=false;
const ctx=vm.createContext({
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},
  SpreadsheetApp:{openById:id=>{assert.equal(id,'calendar');return ss;},flush(){}},
  LockService:{getScriptLock:()=>({tryLock(){assert.equal(locked,false);locked=true;return true},releaseLock(){locked=false}})},
  Utilities:{formatDate:(date,zone)=>{
    const parts=new Intl.DateTimeFormat('en-CA',{timeZone:zone,year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(date);
    return ['year','month','day'].map(k=>parts.find(x=>x.type===k).value).join('-');
  },getUuid:()=>crypto.randomUUID(),DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()]}
});
new vm.Script(fs.readFileSync(path.join(__dirname,'../apps-script/Code.gs'),'utf8')).runInContext(ctx);
const key='b'.repeat(64),bad='a'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));

for(const name of ['addChore','updateChore','setChoreDone','archiveChore','clearCompletedChores'])assert.throws(()=>ctx[name](bad),/ACCESS_DENIED/);
assert.equal(old.data[0].length,5);
let today='2026-12-20';ctx.choreToday_=()=>today;
const dashboard=()=>ctx.getDashboard(key,false,[],true).chores;
const get=id=>dashboard().find(x=>x.id===id);
assert.equal(get(legacy).title,'Laundry');assert.equal(get(legacy).repeatDays,0);assert.equal(old.data[0].length,13);
ctx.setChoreDone(key,legacy,true,parent);
assert.equal(get(legacy).completedByName,'Parent');
ctx.setChoreDone(key,legacy,false);assert.equal(get(legacy).done,false);
const dish=crypto.randomUUID(),opts={repeatDays:1,due:today,rotation:[a,b,c]};
assert.throws(()=>ctx.addChore(key,dish,'Dishes',parent,opts),/starts/);
ctx.addChore(key,dish,'Dishes',a,opts);ctx.addChore(key,dish,'Dishes',a,opts);
assert.equal(dashboard().filter(x=>x.title==='Dishes').length,1);
ctx.setChoreDone(key,dish,true);ctx.setChoreDone(key,dish,true);
const next=get(dish).nextId;assert.equal(get(dish).completedByName,'Alex');assert.equal(get(next).memberId,b);assert.equal(get(next).due,'2026-12-21');
assert.equal(get(dish).canUndo,true);assert.throws(()=>ctx.setChoreDone(key,next,true),/not due/);
ctx.setChoreDone(key,dish,false);assert.equal(get(dish).done,false);assert.equal(get(next),undefined);
ctx.setChoreDone(key,dish,true);assert.equal(get(dish).nextId,next);assert.equal(get(next).memberId,b);
today='2026-12-23';ctx.setChoreDone(key,next,true);
const third=get(next).nextId;assert.equal(get(third).memberId,c);assert.equal(get(third).due,'2026-12-24');assert.equal(get(dish).canUndo,false);
assert.throws(()=>ctx.setChoreDone(key,dish,false),/cannot be undone/);
today='2026-12-24';ctx.setChoreDone(key,third,true);
const fourth=get(third).nextId;assert.equal(get(fourth).memberId,a);assert.equal(get(fourth).due,'2026-12-25');
ctx.archiveChore(key,dish);assert.equal(get(dish),undefined);assert.equal(get(fourth).done,false);
ctx.clearCompletedChores(key,b);assert.equal(get(next),undefined);assert.equal(get(third).done,true);assert.equal(get(fourth).done,false);
ctx.updateChore(key,fourth,'Kitchen',a,{repeatDays:3,due:'2026-12-25',rotation:[a,c]});assert.equal(get(fourth).repeatDays,3);
today='2026-12-25';ctx.setChoreDone(key,fourth,true);const fifth=get(fourth).nextId;assert.equal(get(fifth).due,'2026-12-28');assert.equal(get(fifth).memberId,c);
ctx.archiveChore(key,fifth);assert.equal(get(fifth),undefined);assert.equal(get(fourth).done,true);assert.equal(get(fourth).canUndo,false);
ctx.clearCompletedChores(key);assert.equal(dashboard().length,1);assert.equal(get(legacy).title,'Laundry');
assert.equal(props.get('ACCESS_HASH'),ctx.hash_(key));assert.equal(sheets.get('Profile').data[1][0],'Family');assert.equal(locked,false);
console.log('PASS: legacy-safe migration, auth, rotating daily and multi-day recurrence, overdue scheduling, idempotency, undo, specific-person history, archive and stop recurring, existing key and data preserved');
