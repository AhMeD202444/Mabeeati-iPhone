(function(){
'use strict';
const invoke=(method, ...args)=>{const r=JSON.parse(NativeStorage[method](...args));if(!r.ok)throw Error(r.message);return r.value};
class DatabaseSync {exec(s){invoke('exec',s)} prepare(s){return {all:(...a)=>invoke('query',s,JSON.stringify(a)),get:(...a)=>invoke('query',s,JSON.stringify(a))[0],run:(...a)=>invoke('run',s,JSON.stringify(a))}} close(){}}
const bytesHex=a=>Array.from(a,x=>Number(x).toString(16).padStart(2,'0')).join('');
const bytes64=a=>btoa(String.fromCharCode(...a)).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');
const crypto={randomUUID:()=>invoke('uuid'),randomBytes:n=>{const a=invoke('random',n);return Object.assign(a,{toString:(encoding)=>encoding==='hex'?bytesHex(a):bytes64(a)})},createHash:()=>({update:s=>({digest:enc=>{const a=invoke('digest',String(s));return enc==='hex'?bytesHex(a):a}})}),createHmac:(alg,key)=>({update:s=>({digest:enc=>{const a=invoke('hmac',String(s),String(key));return enc==='hex'?bytesHex(a):a}})}),timingSafeEqual:(a,b)=>{if(a.length!==b.length)return false;let d=0;for(let i=0;i<a.length;i++)d|=a[i]^b[i];return d===0}};
const Buffer={byteLength:s=>new TextEncoder().encode(String(s)).length,from:(s,encoding)=>{const a=encoding==='hex'?Array.from(String(s).match(/../g)||[],v=>parseInt(v,16)):Array.from(s);return Object.assign(a,{toString:e=>e==='hex'?bytesHex(a):bytes64(a)})}};
const vm={createContext:s=>{Object.assign(globalThis,s);return globalThis},runInContext:s=>(0,eval)(s)};
globalThis.MabRuntime={DatabaseSync,crypto,Buffer,vm};})();
