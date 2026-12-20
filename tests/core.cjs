const assert=require('assert/strict'),fs=require('fs'),vm=require('vm'),crypto=require('crypto'),path=require('path');
const root=path.resolve(__dirname,'..');
const html=fs.readFileSync(path.join(root,'apps-script/Index.html'),'utf8');
const js=html.match(/<script>([\s\S]*?)<\/script>/)[1];
const stored=new Map(), elements=new Map();
const el=id=>{if(!elements.has(id))elements.set(id,{textContent:'',hidden:false,disabled:false});return elements.get(id);};
const context=vm.createContext({
  window:{addEventListener(){}},navigator:{onLine:true},
  document:{getElementById:el,querySelectorAll:()=>[]},crypto:crypto.webcrypto,
  setInterval(){},localStorage:{getItem:k=>stored.get(k)||null,setItem:(k,v)=>stored.set(k,v),removeItem:k=>stored.delete(k)}
});
// Run declarations without invoking actual DOM rendering in this core test.
new vm.Script(js.replace(/\n  start\(\);\s*$/, '')).runInContext(context);
(async()=>{
  const api=context.demoApi;
  let d=await api('getDashboard','demo',true);
  assert.equal(d.events.length,2);
  assert.equal(d.chores.length,3);
  const id=crypto.randomUUID();
  await api('addChore','demo',id,'Water plants');
  await api('addChore','demo',id,'Water plants');
  await api('setChoreDone','demo',id,true);
  await api('saveProfileName','demo','Example family');
  await api('uploadProfilePhoto','demo','dGVzdA==');
  d=await api('getDashboard','demo',true);
  assert.equal(d.chores.length,4);
  assert.equal(d.chores.find(c=>c.id===id).done,true);
  assert.equal(d.name,'Example family');
  assert.equal(d.photo,'data:image/jpeg;base64,dGVzdA==');
  assert.equal(JSON.parse(stored.get('family-calendar-poc-demo-v1')).name,'Example family');
  assert.equal(d.members.length,3);
  const member=crypto.randomUUID(), note=crypto.randomUUID();
  await api('saveMember','demo',member,'Taylor','dGVzdA==');
  await api('assignChore','demo',id,member);
  await api('saveNote','demo',note,'Bring lunch');
  await api('saveNote','demo',note,'Bring lunch and shoes');
  d=await api('getDashboard','demo',true);
  assert.equal(d.members.find(m=>m.id===member).photo,'data:image/jpeg;base64,dGVzdA==');
  assert.equal(d.chores.find(c=>c.id===id).memberId,member);
  assert.equal(d.notes.filter(n=>n.id===note).length,1);
  assert.equal(d.notes.find(n=>n.id===note).text,'Bring lunch and shoes');
  await api('archiveMember','demo',member);
  await api('archiveNote','demo',note);
  d=await api('getDashboard','demo',true);
  assert.ok(!d.members.some(m=>m.id===member)&&!d.notes.some(n=>n.id===note));
  assert.equal(d.chores.find(c=>c.id===id).memberId,member);
  assert.equal((await api('getWeather','demo')).temp,2);
  const photo=crypto.randomUUID();
  assert.equal((await api('getGallery','demo')).length,0);
  await api('uploadSlide','demo',photo,'Holiday','full','tiny');
  await api('uploadSlide','demo',photo,'Holiday','full','tiny');
  assert.equal((await api('getGallery','demo')).length,1);
  assert.equal(await api('getSlidePhoto','demo',photo,true),'data:image/jpeg;base64,tiny');
  assert.equal(await api('getSlidePhoto','demo',photo,false),'data:image/jpeg;base64,full');
  await api('archiveSlide','demo',photo);
  assert.equal((await api('getGallery','demo')).length,0);
  await assert.rejects(api('getSlidePhoto','demo',photo,false),/Photo not found/);
  assert.deepEqual(JSON.parse(JSON.stringify(context.slidePrefs('{"auto":true,"idle":3,"duration":60}'))),{auto:true,idle:3,duration:60});
  assert.deepEqual(JSON.parse(JSON.stringify(context.slidePrefs('{"auto":"true","idle":0,"duration":1}'))),{auto:false,idle:5,duration:30});
  const forecast=await api('getForecast','demo');
  assert.equal(forecast.days.length,14);assert.equal(forecast.days[0].hours.length,24);
  assert.equal(context.conditionFor(71)[1],'Snow');
  assert.equal(context.forecastNum(0,'%'),'0%');assert.equal(context.forecastNum(null,'%'),'—');
  assert.equal(context.forecastTime('00:00'),'12:00 AM');assert.equal(context.forecastTime('12:00'),'12:00 PM');
  const props=new Map();
  const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)})},
    Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()]}});
  new vm.Script(fs.readFileSync(path.join(root,'apps-script/Code.gs'),'utf8')).runInContext(ctx);
  const key='a'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));
  assert.ok(ctx.authorized_(key));
  for(const name of ['getDashboard','addChore','setChoreDone','saveProfileName','uploadProfilePhoto','saveMember','archiveMember','assignChore','saveNote','archiveNote','getWeather','getGallery','uploadSlide','getSlidePhoto','archiveSlide','getForecast'])assert.throws(()=>ctx[name]('b'.repeat(64)),/ACCESS_DENIED/);
  assert.equal(ctx.safeCell_('=SUM(1,2)'),"'=SUM(1,2)");
  const weather=ctx.parseWeather_({features:[{geometry:{coordinates:[-82.147,42.421]},properties:{name:{en:'Chatham-Kent'},currentConditions:{temperature:{value:{en:0}},condition:{en:'Cloudy'}}}}]},42.421,-82.147,'Chatham-Kent');
  assert.equal(weather.temp,0);assert.equal(weather.condition,'Cloudy');
  assert.throws(()=>ctx.parseWeather_({features:[]},42,-82,'Chatham'),/No current observations/);
  for(const [,script] of fs.readFileSync(path.join(root,'docs/index.html'),'utf8').matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g))new vm.Script(script);
  new vm.Script(fs.readFileSync(path.join(root,'docs/sw.js'),'utf8'));
  console.log('PASS: demo storage, chore completion/idempotency, name/photo, member assignments, sticky notes, gallery persistence, slideshow preferences, weather parsing, authorization gates, syntax and formula protection');
})().catch(err=>{console.error(err);process.exitCode=1});
