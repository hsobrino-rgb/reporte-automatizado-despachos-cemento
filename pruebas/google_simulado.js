// Imitación mínima de los servicios de Google Apps Script. La usan simulador.js y la demo.
function crearGoogle(Date, registrar) {
const assert=(c,m)=>{if(!c)throw Error('Simulador: '+(m||'condición no cumplida'))};assert.equal=(a,b)=>assert(a===b,a+' != '+b);
const G={pdfFalla:false,carpetas:[]};
class Sheet{constructor(n){this.n=n;this.d=[];this.max=1000}
 setName(n){this.n=n;return this} getName(){return this.n} getLastRow(){let l=this.d.length;while(l&&!(this.d[l-1]||[]).some(x=>x!==''&&x!==undefined))l--;return l}
 getMaxRows(){return this.max} insertRowsAfter(a,k){this.max+=k} hideColumns(){} setFrozenRows(){}
 getDataRange(){return this.getRange(1,1,this.getLastRow(),Math.max(...this.d.map(r=>r.length)))}
 getRange(r,c,h=1,w=1){const s=this;if(typeof r==='string'){const m=/^([A-Z])(\d+)/.exec(r);c=m[1].charCodeAt(0)-64;r=+m[2]}
  assert(r+h-1<=s.max,'fuera de rango');assert(h>0&&w>0,'rango vacio');
  const R={setNumberFormat:()=>R,setFontWeight:()=>R,setBackground:()=>R,setFontColor:()=>R,
  getValues:()=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>{const v=(s.d[r-1+i]||[])[c-1+j];return v===undefined?'':v})),
  setValues(v){assert.equal(v.length,h);v.forEach((f,i)=>{assert.equal(f.length,w);f.forEach((x,j)=>{assert(x!==undefined&&!Number.isNaN(x));assert(!/^=/.test(x),'formula');(s.d[r-1+i]=s.d[r-1+i]||[])[c-1+j]=typeof x==='string'?x.replace(/^'/,''):x})});return R},
  setValue:v=>R.setValues([[v]]),clearContent(){R.setValues(Array.from({length:h},()=>Array(w).fill('')))},
  offset:(a,b)=>s.getRange(r+a,c+b),
  createTextFinder:t=>({matchEntireCell:()=>({findAll:()=>{const o=[];for(let i=0;i<h;i++)if(String((s.d[r-1+i]||[])[c-1])===t)o.push(s.getRange(r+i,c));return o}})})};return R}}
const sheets=[new Sheet('Hoja 1')];
const ss={quitar:n=>sheets.splice(sheets.findIndex(s=>s.n===n),1),getId:()=>'S',getUrl:()=>'u',setSpreadsheetTimeZone(){},getSheets:()=>sheets,insertSheet(n){const s=new Sheet(n);sheets.push(s);return s},getSheetByName:n=>sheets.find(s=>s.n===n)};
const props={},cache={};
const iter=a=>{let i=0;return{hasNext:()=>i<a.length,next:()=>a[i++]}};
const archivos={};
class Folder{constructor(){this.f=[];this.s={}}getUrl(){return'u'}isTrashed(){return false}getId(){return'F'}getFoldersByName(n){return iter(this.s[n]?[this.s[n]]:[])}createFolder(n){return this.s[n]=new Folder()}
 getFilesByName(n){return iter(this.f.filter(x=>x.n===n&&!x.t))}createFile(b){const a={isTrashed(){return !!this.t},n:b.n,html:b.html,getId:()=>a.id,getUrl:()=>'https://drive.google.com/file/d/'+a.id,getSize:()=>b.peso||1000,getMimeType:()=>b.tipo||'image/jpeg',getBlob:()=>({getBytes:()=>b.bytes,getContentType:()=>'image/jpeg'}),getThumbnail:()=>b.mini===null?null:({getBytes:()=>[1,2,3],getContentType:()=>'image/png'}),setTrashed(){this.t=true}};a.id='archivo'+Object.keys(archivos).length;archivos[a.id]=a;this.f.push(a);return a}}
const root=new Folder();
const fmt=(d)=>new Intl.DateTimeFormat('en-CA',{timeZone:'America/Lima'}).format(d);
const ctx={Date,console:{error:m=>registrar(m)},Logger:{log(){}},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k],setProperties:o=>Object.assign(props,o),setProperty:(k,v)=>{props[k]=String(v)}})},
 CacheService:{getScriptCache:()=>({get:k=>cache[k]||null,put:(k,v)=>cache[k]=v})},
 LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
 SpreadsheetApp:{create:()=>{G.creadas=(G.creadas||0)+1;return ss},openById:()=>ss,flush(){}},
 DriveApp:{createFolder:()=>{G.carpetas.push(root);return root},getFoldersByName:()=>iter(G.carpetas),getFolderById:()=>root,getFileById:i=>archivos[i]||{moveTo(){}}},
 Utilities:{formatDate:fmt,parseDate:s=>{const[y,m,d]=s.split('-').map(Number);return new Date(Date.UTC(y,m-1,d,5))},
  base64Decode:s=>Array.from(atob(s),c=>c.charCodeAt(0)<<24>>24),base64Encode:b=>btoa(Array.from(b,x=>String.fromCharCode(x&255)).join('')),
  newBlob:(h,tipo,n)=>({n,bytes:h,getAs(){if(G.pdfFalla)throw Error('pdf');return{html:h,setName(n){this.n=n;return this}}}})}};
return Object.assign(G,{ctx,ss,root});
}
if(typeof module!=='undefined')module.exports=crearGoogle;
