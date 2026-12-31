const fs=require('fs'),vm=require('vm'),assert=require('assert'),{chromium}=require('playwright');
// Simula los servicios de Google y recorre el formulario en Chromium. Uso: node pruebas/simulador.js (requiere playwright)
const D=__dirname+'/../',T=fs.mkdtempSync(require('os').tmpdir()+'/reporte-')+'/';
process.env.TZ='America/Lima';
const RD=Date;let AHORA=RD.parse('2027-01-05T17:00:00-05:00');Date=class extends RD{constructor(...a){a.length?super(...a):super(AHORA)}static now(){return AHORA}};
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
const ss={getId:()=>'S',getUrl:()=>'u',setSpreadsheetTimeZone(){},getSheets:()=>sheets,insertSheet(n){const s=new Sheet(n);sheets.push(s);return s},getSheetByName:n=>sheets.find(s=>s.n===n)};
const props={},cache={};let pdfFail=false;
const iter=a=>{let i=0;return{hasNext:()=>i<a.length,next:()=>a[i++]}};
class Folder{constructor(){this.f=[];this.s={}}getUrl(){return'u'}getId(){return'F'}getFoldersByName(n){return iter(this.s[n]?[this.s[n]]:[])}createFolder(n){return this.s[n]=new Folder()}
 getFilesByName(n){return iter(this.f.filter(x=>x.n===n&&!x.t))}createFile(b){this.f.push({n:b.n,html:b.html,setTrashed(){this.t=true}})}}
const root=new Folder();
const fmt=(d)=>new Intl.DateTimeFormat('en-CA',{timeZone:'America/Lima'}).format(d);
const ctx={Date,console:{error:m=>console.log('  [log]',m)},Logger:{log(){}},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k],setProperties:o=>Object.assign(props,o)})},
 CacheService:{getScriptCache:()=>({get:k=>cache[k]||null,put:(k,v)=>cache[k]=v})},
 LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
 SpreadsheetApp:{create:()=>ss,openById:()=>ss,flush(){}},
 DriveApp:{createFolder:()=>root,getFolderById:()=>root,getFileById:()=>({moveTo(){}})},
 Utilities:{formatDate:fmt,parseDate:s=>{const[y,m,d]=s.split('-').map(Number);return new Date(y,m-1,d)},
  newBlob:h=>({getAs(){if(pdfFail)throw Error('pdf');return{html:h,setName(n){this.n=n;return this}}}})}};
vm.createContext(ctx);for(const f of['Codigo.gs','Logos.gs'])vm.runInContext(fs.readFileSync(D+f,'utf8'),ctx);
const run=(f,...a)=>JSON.parse(JSON.stringify(vm.runInContext(f,ctx)(...a)??null));
const S=n=>ss.getSheetByName(n).d;
run('configurar');const pin=S('Config')[1][1];const hoy=fmt(new Date()),dia=k=>fmt(new Date(Date.now()+k*864e5));
const R=(o={})=>({id:'id-'+Math.random().toString(36).slice(2,12),fecha:hoy,turno:'A',reporta:'Juan Pérez',obs:'',ubicacion:'APT',items:[{s:'bigbag',c:'I',p:'161',v:10}],...o});
const bad=(re,...a)=>assert.throws(()=>run('enviarReporte',...a),re);
bad(/PIN/,'0',R(),'');bad(/futura/,pin,R({fecha:dia(1)}),'');bad(/últimos/,pin,R({fecha:dia(-9)}),'');bad(/Fecha inv/,pin,R({fecha:'2026-02-31'}),'');
bad(/inválido/,pin,R({items:[{s:'bigbag',c:'I',p:'161',v:1.5}]}),'');bad(/inválido/,pin,R({items:[{s:'bigbag',c:'I',p:'161',v:-1}]}),'');bad(/opciones/,pin,R({items:[{s:'__proto__',c:'I',p:'',v:1}]}),'');
bad(/opciones/,pin,R({items:[{s:'gen',c:'X',p:'',v:1}]}),'');bad(/No hay/,pin,R({items:[]}),'');bad(/repetido/,pin,R({items:[{s:'gen',c:'Lavado',v:1},{s:'gen',c:'Lavado',v:1}]}),'');
const a=R({fecha:dia(-1),reporta:'=HACK()',items:[{s:'gen',c:'Lavado',v:8},{s:'stock',c:'HE',p:'161',v:4}]});
assert.equal(run('enviarReporte',pin,a,'').estado,'ok');assert.equal(run('enviarReporte',pin,a,'').estado,'ok');
assert.equal(S('Registro').length,3);assert.equal(S('Reportes').length,2);
assert.equal(run('enviarReporte',pin,R({fecha:dia(-1)}),'').estado,'existe');
assert.equal(run('enviarReporte',pin,R({fecha:dia(-1),items:[{s:'avance',c:'Avance',v:3}]}),'sumar').estado,'ok');
let z=S('Resumen diario')[1];assert.deepEqual(z.slice(1),['A',0,0,0,0,4,0,0,6,8,3,5]);
run('enviarReporte',pin,R({fecha:dia(-1),items:[{s:'bigbag',c:'GU',p:'083',v:7}]}),'reemplazar');
z=S('Resumen diario')[1];assert.deepEqual(z.slice(1),['A',0,7,0,0,0,7,10.85,0,0,0,0]);
assert.deepEqual(S('Registro').slice(1).map(r=>r[11]),['ANULADO','ANULADO','ANULADO','VIGENTE']);
pdfFail=true;let q=run('enviarReporte',pin,R({fecha:dia(-2)}),'');assert.equal(q.pdf,false);pdfFail=false;
run('rehacerReportes');bad(/no empieza/,pin,R({turno:'C'}),'');
console.log('servidor OK');
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:390,height:844},deviceScaleFactor:2});const errs=[];p.on('pageerror',e=>errs.push(e.message));p.on('console',m=>m.type()==='error'&&errs.push(m.text()));
 await p.exposeFunction('_srv',async(f,a)=>{try{return{r:run(f,...a)}}catch(e){return{e:e.message}}});
 await p.clock.setFixedTime(new RD(AHORA));await p.addInitScript(()=>{const mk=(o={})=>new Proxy({},{get:(_,k)=>k==='withSuccessHandler'?f=>mk({...o,s:f}):k==='withFailureHandler'?f=>mk({...o,x:f}):(...a)=>{_srv(k,a).then(r=>r.e?o.x({message:'Error: '+r.e}):o.s(r.r))}});window.google={script:{run:mk()}}});
 const html=fs.readFileSync(D+'Pagina.html','utf8').replace(/<\?!= (\w+) \?>/g,(_,k)=>vm.runInContext(k==='logoPacasmayo'?'LOGO_PACASMAYO':'LOGO_MANPOWER',ctx));
 await p.route('http://app.test/',r=>r.fulfill({contentType:'text/html',body:html}));
 await p.goto('http://app.test/');await p.fill('#pin','111');await p.click('#bPin');await p.waitForFunction(()=>ePin.textContent);
 await p.screenshot({path:T+'1.png'});
 await p.fill('#pin',pin);await p.click('#bPin');await p.waitForSelector('#form:not([hidden])');
 await p.click('.turnos label:nth-of-type(3)');assert.equal(await p.inputValue('#fecha'),dia(-1));await p.screenshot({path:T+'7.png'});await p.fill('#fecha',hoy);await p.fill('#reporta','Prueba');await p.click('.barra button');assert.match(await p.textContent('#eForm'),/no empieza/);await p.evaluate(()=>{document.querySelector('[name=turno]:checked').checked=false});
 const btn=()=>p.click('.barra button');
 await btn();assert.match(await p.textContent('#eForm'),/turno/);
 await p.click('.turnos label:nth-of-type(2)');await p.fill('#reporta','Operador de prueba');
 const f=(s,c,q,v)=>p.fill(`input[data-s="${s}"][data-c="${c}"][data-p="${q}"]`,v);
 await f('granel','Manga central','','1,250');await btn();assert.match(await p.textContent('#eForm'),/decimales/);await p.screenshot({path:T+'2.png'});
 await f('granel','Manga central','','125,5');await f('granel','Manga máquina 3','','88.25');await f('bigbag','ULTRA-ARM','083','14');await f('bigbag','HE','161','22');await f('stock','MS','161','6');await f('gen','Estiba','','3');await f('gen','Lluvia','','2');await f('avance','Avance','','4');await f('personal','Frente mangas','Operarios','2');await f('personal','Reproceso','Ayudantes','3');
 await p.fill('#obs','Demora de 20 min por lluvia <b>');
 await p.reload();await p.waitForSelector('#form:not([hidden])');assert.equal(await p.inputValue('input[data-c="ULTRA-ARM"][data-p="083"]'),'14');
 await p.screenshot({path:T+'3.png',fullPage:true});
 assert.equal(await p.evaluate(()=>document.documentElement.scrollWidth),390);
 await btn();await p.waitForSelector('dialog[open]');await p.screenshot({path:T+'4.png'});
 await p.click('#dB .p');await p.waitForSelector('#listo:not([hidden])');await p.screenshot({path:T+'5.png'});
 await p.click('#otro');await p.click('.turnos label:nth-of-type(2)');assert(await p.isVisible('#ya'));await f('gen','Lavado','','1');await btn();await p.click('#dB .p');await p.waitForFunction(()=>/ya tiene/.test(dT.textContent));await p.screenshot({path:T+'6.png'});
 await p.click('#dB button:nth-child(2)');await p.waitForSelector('#listo:not([hidden])');
 const d=await b.newPage();await p.close();const pdf=root.s[hoy.slice(0,7)].f.filter(x=>x.n.includes(hoy)&&!x.t);assert.equal(pdf.length,1);
 await d.setContent(pdf[0].html);await d.pdf({path:T+'r.pdf',preferCSSPageSize:true});
 console.log(S('Resumen diario').at(-1).join(' | '));console.log('errores consola:',errs);
 for(let i=0;i<40;i++)try{run('iniciar','x')}catch(e){q=e.message}assert.match(q,/Demasiados/);console.log('web OK');await b.close()})().catch(e=>{console.error(e);process.exit(1)});
