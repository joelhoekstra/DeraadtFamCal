const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),crypto=require('node:crypto'),path=require('node:path');
const props=new Map(), cache=new Map();
let fetches=0,fail=false;
const date='2026-12-19';
const input={daily:{time:[date,'2026-12-20'],weather_code:[71,0],temperature_2m_max:[0,5],temperature_2m_min:[-5,0],apparent_temperature_max:[-2,3],apparent_temperature_min:[-8,-2],precipitation_probability_max:[70,0],rain_sum:[0,0],showers_sum:[0,null],snowfall_sum:[3.5,0],wind_speed_10m_max:[22,12],wind_gusts_10m_max:[45,20],sunrise:[date+'T07:54','2026-12-20T07:55'],sunset:[date+'T16:57','2026-12-20T16:57'],uv_index_max:[0,1]},hourly:{time:[date+'T00:00',date+'T01:00','2026-12-20T01:00'],weather_code:[71,71,0],temperature_2m:[-2,0,5],apparent_temperature:[-5,-2,4],precipitation_probability:[70,0,null],wind_speed_10m:[21,12,0],relative_humidity_2m:[80,70,60]}};
const context=vm.createContext({PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)})},
  CacheService:{getScriptCache:()=>({get:k=>cache.get(k)||null,put:(k,v)=>cache.set(k,v)})},
  UrlFetchApp:{fetch(url){fetches++;const u=new URL(url);assert.equal(u.hostname,'api.open-meteo.com');assert.equal(u.searchParams.get('forecast_days'),'14');assert.equal(u.searchParams.get('timezone'),'America/Toronto');assert.ok(!u.searchParams.has('key'));return {getResponseCode:()=>fail?503:200,getContentText:()=>JSON.stringify(input)};}},
  Utilities:{formatDate:()=>date,DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url'),computeDigest:(alg,v,enc)=>[...crypto.createHash(alg).update(v,enc).digest()]}
});
new vm.Script(fs.readFileSync(path.join(__dirname,'../apps-script/Code.gs'),'utf8')).runInContext(context);
const key='b'.repeat(64),bad='a'.repeat(64);props.set('ACCESS_HASH',context.hash_(key));
assert.throws(()=>context.getForecast(bad),/ACCESS_DENIED/);assert.equal(fetches,0);
const x=context.getForecast(key);assert.equal(x.days.length,2);assert.equal(x.days[0].high,0);assert.equal(x.days[0].snow,3.5);assert.equal(x.days[0].sunrise,'07:54');assert.equal(x.days[0].hours.length,2);assert.equal(x.days[0].hours[1].chance,0);assert.equal(x.days[1].hours[0].chance,null);assert.equal(x.days[1].hours[0].wind,0);
assert.equal(context.getForecast(key).days.length,2);assert.equal(fetches,1);
const ck=[...cache.keys()][0];cache.set(ck,JSON.stringify({...x,updatedAt:new Date(Date.now()-3600000).toISOString()}));
fail=true;const fallback=context.getForecast(key);assert.equal(fallback.stale,true);assert.equal(fallback.days.length,2);assert.equal(fetches,2);
context.getForecast(key);assert.equal(fetches,2);
cache.clear();const missing=context.getForecast(key);assert.equal(missing.days.length,0);assert.equal(missing.stale,true);assert.ok(missing.error);
assert.throws(()=>context.parseForecast_({daily:{time:[]}},'Test'),/No forecast/);
console.log('PASS: forecast authentication, query parameters, zero/null values, hourly grouping, cache, stale fallback and expiry failure handling');
