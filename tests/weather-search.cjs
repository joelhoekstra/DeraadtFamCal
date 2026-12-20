const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),crypto=require('node:crypto'),path=require('node:path');
const props=new Map(),cache=new Map(),requests=[];
let failure=false;
const openPlace=(id,name,admin1,country,latitude,longitude,timezone='America/Toronto')=>({id,name,admin1,country,latitude,longitude,timezone});
const pain=openPlace(21,'Pain Court','Ontario','Canada',42.38,-82.22);
const stratford=openPlace(22,'Stratford','Ontario','Canada',43.37,-80.98);
const ctx=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},CacheService:{getScriptCache:()=>({get:k=>cache.get(k)||null,put:(k,v)=>cache.set(k,v)})},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},SpreadsheetApp:{flush(){}},
UrlFetchApp:{fetch(url){const u=new URL(url);requests.push(u);let response;
if(u.hostname==='geocoding-api.open-meteo.com'){
const name=u.searchParams.get('name');response={results:name==='Pain Court'?[pain]:name==='Stratford'?[stratford,openPlace(23,'Stratford','Prince Edward Island','Canada',46.21,-63.09)]:name==='London, England'?[openPlace(24,'London','England','United Kingdom',51.50,-.12,'Europe/London')]:[]};
}else if(u.hostname==='geolocator.api.geo.ca'){
const q=u.searchParams.get('q');response=q==='Mitchell'?[{key:'geonames',name:'Mitchell',province:'Ontario',category:'Community',lat:43.47,lng:-81.2},{key:'geonames',name:'Mitchell',province:'Manitoba',category:'Community',lat:49.54,lng:-96.77},{key:'geonames',name:'Mitchell',province:'Ontario',category:'Lake',lat:46,lng:-80},{key:'locate',name:'Mitchell, Perth, Ontario (Community)',province:'Ontario',category:'Community',lat:43.47,lng:-81.21}]:q==='N5A'?[{key:'fsa',name:'N5A',province:null,category:'PostalCode',lat:43.37,lng:-80.98}]:[];
}else if(u.hostname==='api.open-meteo.com'){response={timezone:'America/Toronto'};}
return {getResponseCode:()=>failure?503:200,getContentText:()=>JSON.stringify(response)};
}},
Utilities:{formatDate:()=> '2026-12-20',DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()]}});
new vm.Script(fs.readFileSync(path.join(__dirname,'../apps-script/Code.gs'),'utf8')).runInContext(ctx);
const key='b'.repeat(64);props.set('ACCESS_HASH',ctx.hash_(key));const p=ctx.authorized_(key);
assert.throws(()=>ctx.searchWeatherLocations('a'.repeat(64),'Stratford'),/ACCESS_DENIED/);
assert.equal(requests.length,0);
const old=ctx.searchWeatherLocations(key,'Pain Court')[0];ctx.changeWeatherLocations(key,'add',old);
for(const q of ['Stratford Ontario','Stratford, ON','Stratford, Ontario, Canada','Stratford ON','Stratford, Ontario']){
const found=ctx.searchWeatherLocations(key,q);assert.equal(found.length,1);assert.equal(found[0].name,'Stratford, Ontario, Canada');
}
const stratQuery=requests.find(u=>u.searchParams.get('name')==='Stratford');assert.equal(stratQuery.searchParams.get('countryCode'),'CA');
const mitchell=ctx.searchWeatherLocations(key,'Mitchell Ontario');assert.equal(mitchell.length,1);assert.equal(mitchell[0].name,'Mitchell, Ontario, Canada');assert.match(mitchell[0].id,/^ca-/);assert.equal(mitchell[0].zone,'auto');
const postal=ctx.searchWeatherLocations(key,'N5A 1A1');assert.equal(postal.length,1);assert.match(postal[0].name,/N5A.*postal code area/);
assert.ok(requests.some(u=>u.hostname==='geolocator.api.geo.ca'&&u.searchParams.get('q')==='N5A'));assert.ok(!requests.some(u=>u.href.includes('1A1')));
assert.equal(ctx.searchWeatherLocations(key,'n5a1a1')[0].id,postal[0].id);
ctx.changeWeatherLocations(key,'add',mitchell[0]);assert.equal(ctx.weatherLocations_(p)[2].zone,'America/Toronto');assert.equal(ctx.weatherLocations_(p)[1].id,old.id);
assert.ok(requests.some(u=>u.searchParams.get('timezone')==='auto'));
ctx.changeWeatherLocations(key,'remove',mitchell[0].id);ctx.changeWeatherLocations(key,'add',postal[0]);
assert.equal(ctx.weatherLocations_(p)[2].zone,'America/Toronto');
assert.equal(ctx.searchWeatherLocations(key,'London, England')[0].name,'London, England, United Kingdom');
assert.equal(ctx.searchWeatherLocations(key,'Imaginary Ontario').length,0);
failure=true;assert.throws(()=>ctx.searchWeatherLocations(key,'Different Ontario'),/unavailable/);
assert.equal(ctx.weatherLocations_(p)[1].id,old.id);
assert.equal(props.get('ACCESS_HASH'),ctx.hash_(key));
console.log('PASS: Canadian province names and abbreviations, fallback geocoding, province filtering, FSA truncation, timezone resolution, existing location and key preservation');
