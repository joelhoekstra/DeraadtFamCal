const {chromium}=require('playwright');
const fs=require('fs'), path=require('path'), http=require('http'), assert=require('assert/strict'), vm=require('vm'), crypto=require('crypto');
const root=path.resolve(__dirname,'..');
const server=http.createServer((req,res)=>{
  const name=path.join(root,decodeURIComponent(req.url.split('?')[0]));
  let file=name;
  if(fs.existsSync(file)&&fs.statSync(file).isDirectory())file=path.join(file,'index.html');
  if(!fs.existsSync(file)){res.writeHead(404);return res.end();}
  const ext=path.extname(file);
  res.setHeader('Content-Type',({'.html':'text/html','.js':'text/javascript','.png':'image/png','.webmanifest':'application/manifest+json'})[ext]||'text/plain');
  res.end(fs.readFileSync(file));
});
function syntax(){
  for(const f of ['apps-script/Index.html','docs/index.html']){
    const html=fs.readFileSync(path.join(root,f),'utf8');
    for(const [,js] of html.matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g))new vm.Script(js);
  }
  const props=new Map();
  const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)})},
    Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:bytes=>Buffer.from(bytes).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()]}});
  new vm.Script(fs.readFileSync(path.join(root,'apps-script/Code.gs'),'utf8')).runInContext(ctx);
  const key='a'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));
  assert.ok(ctx.authorized_(key));
  for(const name of ['getDashboard','addChore','setChoreDone','saveProfileName','uploadProfilePhoto'])assert.throws(()=>ctx[name]('b'.repeat(64)),/ACCESS_DENIED/);
  assert.equal(ctx.safeCell_('=SUM(1,2)'),"'=SUM(1,2)");
  console.log('PASS: syntax, wrong-key rejection, formula protection');
}
async function run(){
 syntax();
 await new Promise(r=>server.listen(0,'127.0.0.1',r));
 const base='http://127.0.0.1:'+server.address().port;
 const browser=await chromium.launch({executablePath:process.env.CHROMIUM_PATH||'/usr/bin/chromium',headless:true,args:['--no-sandbox']});
 try{
  const context=await browser.newContext({viewport:{width:1080,height:1920}});
  const page=await context.newPage();
  const errors=[];page.on('pageerror',err=>errors.push(err.message));
  await page.goto(base+'/apps-script/Index.html');
  await page.locator('#app').waitFor({state:'visible'});
  assert.equal(await page.locator('.day').count(),7);
  assert.equal(await page.locator('.event').count(),2);
  await page.screenshot({path:'/tmp/family-calendar-demo.png'});
  await page.locator('#choreTitle').fill('Water the plants');
  await page.locator('#addButton').click();
  await page.getByRole('button',{name:'Complete: Water the plants'}).click();
  await page.getByRole('button',{name:'Mark incomplete: Water the plants'}).waitFor();
  await page.locator('#settingsButton').click();
  await page.locator('#editProfile').click();
  await page.locator('#profileName').fill('Test household');
  await page.locator('#photoInput').setInputFiles(path.join(root,'docs/icon-512.png'));
  await page.locator('#preview').waitFor({state:'visible'});
  await page.locator('#saveProfile').click();
  await page.locator('#profileDialog').waitFor({state:'hidden'});
  await page.locator('#avatar img').waitFor();
  await page.locator('#settingsClose').click();
  await page.locator('#addMember').click();
  await page.locator('#profileName').fill('Taylor');
  await page.locator('#photoInput').setInputFiles(path.join(root,'docs/icon-512.png'));
  await page.locator('#preview').waitFor({state:'visible'});
  await page.locator('#saveProfile').click();
  await page.locator('#profileDialog').waitFor({state:'hidden'});
  await page.getByRole('button',{name:'Taylor',exact:true}).locator('img').waitFor();
  await page.locator('#choreTitle').fill('Taylor chore');
  await page.locator('#addButton').click();
  await page.getByRole('button',{name:'Complete: Taylor chore'}).waitFor();
  assert.equal(await page.getByRole('button',{name:'Mark incomplete: Water the plants'}).count(),0);
  await page.locator('#addNote').click();
  await page.locator('#noteText').fill('Bring lunch and shoes');
  await page.locator('#noteSave').click();
  await page.getByRole('button',{name:'Bring lunch and shoes'}).waitFor();
  await page.locator('#planMeals').click();
  await page.getByRole('button',{name:'+ Add dinner',exact:true}).click();
  await page.locator('#mealTitle').fill('Chicken tacos');
  await page.locator('#mealIngredients').fill('Chicken\nTortillas');
  assert.equal(await page.locator('#mealAddToShopping').isChecked(),false);
  await page.locator('#mealAddToShopping').check();
  await page.locator('#mealSave').click();
  await page.locator('#mealEditDialog').waitFor({state:'hidden'});
  await page.getByText('Meal saved and ingredients added to shopping list.').waitFor();
  await page.locator('#plannerShopping').click();
  await page.getByRole('button',{name:'Mark purchased: Chicken'}).click();
  await page.getByRole('button',{name:'Mark needed: Chicken'}).waitFor();
  await page.locator('#groceryClose').click();
  await page.locator('#mealPlannerClose').click();
  await page.getByText('Chicken tacos',{exact:true}).waitFor();
  await page.reload();
  await page.locator('#avatar img').waitFor();
  await page.getByRole('button',{name:'Taylor',exact:true}).locator('img').waitFor();
  await page.getByRole('button',{name:'Bring lunch and shoes'}).waitFor();
  await page.getByText('Sample weather · demo').waitFor();
  assert.equal(await page.locator('#personName').textContent(),'Test household');
  assert.equal(await page.getByRole('button',{name:'Mark incomplete: Water the plants'}).count(),1);
  await page.setViewportSize({width:390,height:844});
  assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
  assert.deepEqual(errors,[]);
  console.log('PASS: portrait and phone layout, sample events, add/complete chore, name/photo upload, profile filter, sticky notes, sample weather, reload persistence');
  await page.goto(base+'/docs/');
  await page.locator('#setup').waitFor({state:'visible'});
  await page.locator('#url').fill('https://example.com/');
  await page.getByRole('button',{name:'Connect'}).click();
  assert.match(await page.locator('#message').textContent(),/\/exec/);
  await page.evaluate(()=>navigator.serviceWorker.ready);
  await page.waitForFunction(()=>!!navigator.serviceWorker.controller);
  await context.setOffline(true);
  await page.reload();
  await page.locator('#setup').waitFor({state:'visible'});
  assert.equal(await page.locator('#offline').isVisible(),true);
  console.log('PASS: wrapper URL validation and offline shell');
  assert.deepEqual(errors,[]);
 }finally{await browser.close();server.close();}
}
run().catch(e=>{console.error(e);server.close();process.exitCode=1});
