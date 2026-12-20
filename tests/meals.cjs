const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),crypto=require('node:crypto'),path=require('node:path');
const props=new Map([['SHEET_ID','calendar']]),sheets=new Map();
function sheet(){
  return {data:[],getParent(){return ss},getLastRow(){return this.data.length},appendRow(r){this.data.push(r.slice())},setFrozenRows(){},
    getRange(r,c,h=1,w=1){
      const self=this;
      return {setNumberFormat(){},getValues(){return self.data.slice(r-1,r-1+h).map(row=>row.slice(c-1,c-1+w))},
        setValues(values){values.forEach((row,i)=>{const dst=self.data[r-1+i]||(self.data[r-1+i]=[]);row.forEach((v,j)=>dst[c-1+j]=v)})},
        setValue(v){self.data[r-1][c-1]=v}};
    }};
}
const old=sheet();old.appendRow(['ID','Title','Completed','Updated at','Member ID']);old.appendRow(['unchanged','Laundry',false,'today','']);sheets.set('Chores',old);
const profile=sheet();profile.appendRow(['Name','Photo file ID']);profile.appendRow(['Family','profile-picture']);sheets.set('Profile',profile);
const ss={getSpreadsheetTimeZone:()=> 'America/Toronto',getSheetByName:n=>sheets.get(n)||null,insertSheet:n=>{const sh=sheet();sheets.set(n,sh);return sh}};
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
for(const name of ['getMeals','saveMeal','removeMeal','getGroceries','addGroceries','setGroceryDone','archiveGrocery','clearPurchased'])assert.throws(()=>ctx[name](bad),/ACCESS_DENIED/);
assert.deepEqual([...sheets.keys()],['Chores','Profile']);
assert.throws(()=>ctx.getMeals(key,'2026-02-30','2026-03-01'),/valid date/);
assert.throws(()=>ctx.getMeals(key,'2026-01-01','2026-02-02'),/31 calendar days/);
assert.equal(ctx.getMeals(key,'2026-12-19','2026-12-25').length,0);
assert.equal(sheets.has('Groceries'),false);
ctx.saveMeal(key,'2026-12-19','dinner','Chicken tacos','Prep ahead','https://example.com/tacos','Chicken\nTortillas');
ctx.saveMeal(key,'2026-12-19','dinner','Beef tacos','Prep ahead','https://example.com/tacos','Beef\nTortillas');
ctx.saveMeal(key,'2027-01-03','breakfast','Pancakes','','','');
assert.equal(ctx.getMeals(key,'2026-12-19','2026-12-25').length,1);
const meal=ctx.getMeals(key,'2026-12-19','2026-12-19')[0];
assert.equal(meal.title,'Beef tacos');assert.equal(meal.ingredients,'Beef\nTortillas');assert.equal(meal.recipe,'https://example.com/tacos');
assert.equal(sheets.get('Meals').data.length,3);
assert.equal(ctx.getMeals(key,'2027-01-01','2027-01-07')[0].title,'Pancakes');
assert.throws(()=>ctx.saveMeal(key,'2026-12-19','dinner','Unsafe','','javascript:alert(1)',''),/recipe URL/);
ctx.removeMeal(key,'2026-12-19','dinner');assert.equal(ctx.getMeals(key,'2026-12-19','2026-12-19').length,0);
ctx.saveMeal(key,'2026-12-19','dinner','=text','','','');assert.equal(sheets.get('Meals').data[1][2],"'=text");
// Actual Sheets can return a Date, rather than the input string. Use a
// timestamp near midnight UTC to ensure the sheet timezone is respected.
const mealsSheet=sheets.get('Meals');
mealsSheet.appendRow([new Date('2026-12-20T02:00:00Z'),'lunch','Saved before patch','Test note','','Milk\nBread',false]);
mealsSheet.appendRow([new Date('2026-12-20T03:00:00Z'),'lunch','Retried save','','','Bread',false]);
const recovered=ctx.getMeals(key,'2026-12-19','2026-12-19').filter(m=>m.slot==='lunch');
assert.equal(recovered.length,1);assert.equal(recovered[0].title,'Retried save');
assert.equal(ctx.getMeals(key,'2026-12-20','2026-12-20').length,0);
ctx.saveMeal(key,'2026-12-19','lunch','Updated recovered meal','','','Milk\nBread');
assert.equal(mealsSheet.data.length,5);
assert.equal(mealsSheet.data[3][6],true);
assert.equal(ctx.getMeals(key,'2026-12-19','2026-12-19').find(m=>m.slot==='lunch').ingredients,'Milk\nBread');
ctx.removeMeal(key,'2026-12-19','lunch');assert.equal(ctx.getMeals(key,'2026-12-19','2026-12-19').filter(m=>m.slot==='lunch').length,0);
const serial=(Date.UTC(2026,11,21)-Date.UTC(1899,11,30))/86400000;
mealsSheet.appendRow([serial,'dinner','Serial date','','','',false]);
assert.equal(ctx.getMeals(key,'2026-12-21','2026-12-21')[0].title,'Serial date');
mealsSheet.appendRow(["'2026-12-22",'dinner','Text date','','','',false]);
assert.equal(ctx.getMeals(key,'2026-12-22','2026-12-22')[0].title,'Text date');
ctx.addGroceries(key,['Beef','Tortillas','beef']);
assert.equal(ctx.getGroceries(key).length,2);
const item=ctx.getGroceries(key).find(x=>x.title.toLowerCase()==='beef');
ctx.setGroceryDone(key,item.id,true);assert.equal(ctx.getGroceries(key).find(x=>x.id===item.id).done,true);
ctx.addGroceries(key,['BEEF']);assert.equal(ctx.getGroceries(key).find(x=>x.id===item.id).done,false);
ctx.setGroceryDone(key,item.id,true);ctx.clearPurchased(key);assert.equal(ctx.getGroceries(key).length,1);
ctx.archiveGrocery(key,ctx.getGroceries(key)[0].id);assert.equal(ctx.getGroceries(key).length,0);
assert.equal(old.data[1][1],'Laundry');assert.equal(profile.data[1][1],'profile-picture');assert.equal(props.get('ACCESS_HASH'),ctx.hash_(key));
console.log('PASS: meal and grocery authorization, lazy sheet creation, date filters, coerced dates, duplicate recovery, upsert, removal, URL and formula protection, deduplication, checklist, key/data preservation');
