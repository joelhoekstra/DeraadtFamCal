const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),crypto=require('node:crypto'),path=require('node:path');
const props=new Map(),cache=new Map(),requests=[];let fail=false;
const date='2026-12-20';
const places=[{id:1,name:'Pain Court',admin1:'Ontario',country:'Canada',latitude:42.38,longitude:-82.22,timezone:'America/Toronto'},{id:2,name:'Amsterdam',admin1:'North Holland',country:'Netherlands',latitude:52.37,longitude:4.89,timezone:'Europe/Amsterdam'},{id:3,name:'London',latitude:42.98,longitude:-81.25,timezone:'America/Toronto'}];
const context=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},CacheService:{getScriptCache:()=>({get:k=>cache.get(k)||null,put:(k,v)=>cache.set(k,v)})},
LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},SpreadsheetApp:{flush(){}},
UrlFetchApp:{fetch(url){const u=new URL(url);requests.push(u);let response;
if(u.hostname==='geocoding-api.open-meteo.com')response={results:places};
else if(u.searchParams.has('current'))response={current:{temperature_2m:u.searchParams.get('latitude')==='42.38'?1:8,weather_code:3,time:1797720000}};
else if(u.hostname==='api.weather.gc.ca')response={features:[{geometry:{coordinates:[-82.147,42.421]},properties:{name:{en:'Chatham-Kent'},currentConditions:{temperature:{value:2},condition:{en:'Cloudy'}}}}]};
else response={daily:{time:[date],temperature_2m_max:[u.searchParams.get('latitude')==='42.38'?3:10],temperature_2m_min:[0]},hourly:{time:[]}};
return {getResponseCode:()=>fail?503:200,getContentText:()=>JSON.stringify(response)};}},
Utilities:{formatDate:()=>date,DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),computeDigest:(alg,v)=>[...crypto.createHash(alg).update(v).digest()]}});
new vm.Script(fs.readFileSync(path.join(__dirname,'../apps-script/Code.gs'),'utf8')).runInContext(context);
const key='b'.repeat(64),bad='a'.repeat(64);props.set('ACCESS_HASH',context.hash_(key));const p=context.authorized_(key);
for(const method of ['getWeather','getForecast','searchWeatherLocations','changeWeatherLocations'])assert.throws(()=>context[method](bad),/ACCESS_DENIED/);
assert.equal(requests.length,0);assert.equal(context.weatherLocations_(p)[0].id,'default');assert.equal(context.getWeather(key).temp,2);
const found=context.searchWeatherLocations(key,'Pain Court');assert.equal(requests.at(-1).searchParams.get('name'),'Pain Court');assert.equal(found[0].name,'Pain Court, Ontario, Canada');
assert.throws(()=>context.changeWeatherLocations(key,'add',{...found[0],lat:101}),/Choose a location/);
context.changeWeatherLocations(key,'add',found[0]);context.changeWeatherLocations(key,'add',found[1]);context.changeWeatherLocations(key,'add',found[0]);assert.equal(context.weatherLocations_(p).length,3);
assert.throws(()=>context.changeWeatherLocations(key,'add',found[2]),/up to three/);
context.changeWeatherLocations(key,'home',found[0].id);assert.equal(context.weatherLocations_(p)[0].id,found[0].id);
assert.throws(()=>context.changeWeatherLocations(key,'remove',found[0].id),/another home/);
assert.equal(context.getWeather(key).temp,1);assert.equal(context.getWeather(key,found[1].id).temp,8);
assert.equal(context.getForecast(key,found[0].id).days[0].high,3);
assert.equal(context.getForecast(key,found[1].id).days[0].high,10);assert.equal(requests.at(-1).searchParams.get('timezone'),'Europe/Amsterdam');
assert.equal(context.getForecast(key,found[0].id).city,found[0].name);
assert.ok(requests.every(u=>!u.searchParams.has('key')));
fail=true;for(const [k,v] of cache){if(k.startsWith('WEATHER3_'))cache.set(k,JSON.stringify({...JSON.parse(v),fetchedAt:'2020-01-01T00:00:00Z'}))}
assert.equal(context.getWeather(key,found[0].id).temp,1);assert.equal(context.getWeather(key,found[0].id).stale,true);assert.equal(context.getWeather(key,found[1].id).temp,8);
context.changeWeatherLocations(key,'remove',found[1].id);assert.throws(()=>context.getWeather(key,found[1].id),/no longer saved/);
assert.equal(props.get('ACCESS_HASH'),context.hash_(key));assert.equal(context.weatherLocations_(p).length,2);
console.log('PASS: authenticated location search, validation, max three, home and removal, separate current/forecast caches, location timezone and stale fallback');
