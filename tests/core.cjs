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
  const props=new Map();
  const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)})},
    Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()]}});
  new vm.Script(fs.readFileSync(path.join(root,'apps-script/Code.gs'),'utf8')).runInContext(ctx);
  const key='a'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));
  assert.ok(ctx.authorized_(key));
  for(const name of ['getDashboard','addChore','setChoreDone','saveProfileName','uploadProfilePhoto'])assert.throws(()=>ctx[name]('b'.repeat(64)),/ACCESS_DENIED/);
  assert.equal(ctx.safeCell_('=SUM(1,2)'),"'=SUM(1,2)");
  for(const [,script] of fs.readFileSync(path.join(root,'docs/index.html'),'utf8').matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g))new vm.Script(script);
  new vm.Script(fs.readFileSync(path.join(root,'docs/sw.js'),'utf8'));
  console.log('PASS: demo storage, chore completion/idempotency, name and photo data persistence, authorization gates, syntax and formula protection');
})().catch(err=>{console.error(err);process.exitCode=1});
