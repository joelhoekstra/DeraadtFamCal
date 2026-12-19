const assert=require('node:assert/strict'), vm=require('node:vm'), fs=require('node:fs'), crypto=require('node:crypto');
const path=require('node:path');
const props=new Map([['SHEET_ID','calendar'],['PHOTO_FOLDER_ID','profiles']]), sheets=new Map(), folders=new Map(), files=new Map();
function sheet(){
  return {data:[], getLastRow(){return this.data.length}, appendRow(row){this.data.push(row.slice())},setFrozenRows(){},
    getRange(r,c,h,w){const self=this;return {setNumberFormat(){},getValues(){return self.data.slice(r-1,r-1+h).map(row=>row.slice(c-1,c-1+w))},setValue(v){self.data[r-1][c-1]=v;}}}};
}
const old=sheet();old.appendRow(['ID','Title','Completed','Updated at','Member ID']);old.appendRow(['unchanged','Laundry',false,'today','']);sheets.set('Chores',old);
const profile=sheet();profile.appendRow(['Name','Photo file ID']);profile.appendRow(['Family','profile-picture']);sheets.set('Profile',profile);
const ss={getSheetByName:n=>sheets.get(n)||null,insertSheet:n=>{const sh=sheet();sheets.set(n,sh);return sh}};
const drive={createFolder(name){const id=crypto.randomUUID();const folder={name,getId:()=>id,createFile(blob){const id=crypto.randomUUID(),f={getId:()=>id,getBlob:()=>blob};files.set(id,f);return f;}};folders.set(id,folder);return folder;},getFolderById:id=>folders.get(id),getFileById:id=>files.get(id)};
const ctx=vm.createContext({
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},
  SpreadsheetApp:{openById:id=>{assert.equal(id,'calendar');return ss;},flush(){}},
  LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},DriveApp:drive,
  Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()],base64Encode:b=>Buffer.from(b).toString('base64'),base64Decode:s=>[...Buffer.from(s,'base64')],newBlob:(bytes,mime,name)=>({getBytes:()=>bytes,mime,name})}
});
new vm.Script(fs.readFileSync(path.join(__dirname,'../apps-script/Code.gs'),'utf8')).runInContext(ctx);
const key='b'.repeat(64), bad='a'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));
const id=crypto.randomUUID(),jpeg=Buffer.from([255,216,255,217]).toString('base64');
for(const name of ['getGallery','uploadSlide','getSlidePhoto','archiveSlide'])assert.throws(()=>ctx[name](bad,id),/ACCESS_DENIED/);
assert.equal(sheets.has('Slideshow'),false);
assert.equal(ctx.getGallery(key).length,0);
assert.equal(folders.size,0);
assert.equal(ctx.getGallery(key).length,0);
assert.throws(()=>ctx.uploadSlide(key,id,'test','bad',jpeg),/JPEG required/);
ctx.uploadSlide(key,id,'=Family photo',jpeg,jpeg);
ctx.uploadSlide(key,id,'=Family photo',jpeg,jpeg);
assert.equal(folders.size,1);assert.equal(files.size,2);
const gallery=ctx.getGallery(key);assert.equal(gallery.length,1);assert.equal(gallery[0].id,id);assert.equal(Object.keys(gallery[0]).sort().join(','),'id,name');
assert.equal(ctx.getSlidePhoto(key,id,false),'data:image/jpeg;base64,'+jpeg);
assert.equal(ctx.getSlidePhoto(key,id,true),'data:image/jpeg;base64,'+jpeg);
assert.throws(()=>ctx.getSlidePhoto(key,crypto.randomUUID(),false),/Photo not found/);
assert.equal(sheets.get('Slideshow').data[1][1],"'=Family photo");
ctx.archiveSlide(key,id);assert.equal(ctx.getGallery(key).length,0);assert.equal(files.size,2);
assert.throws(()=>ctx.getSlidePhoto(key,id,false),/Photo not found/);
assert.equal(ss.getSheetByName('Chores').data[1][1],'Laundry');
assert.equal(ss.getSheetByName('Profile').data[1][1],'profile-picture');
assert.equal(props.get('ACCESS_HASH'),ctx.hash_(key));
console.log('PASS: authenticated gallery, isolated lazy migration, private file lookup, duplicate upload ID, archive and preservation of existing data/key');
