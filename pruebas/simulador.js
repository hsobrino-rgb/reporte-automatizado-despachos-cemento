const fs=require('fs'),vm=require('vm'),assert=require('assert'),{chromium}=require('playwright');
// Simula los servicios de Google y recorre el formulario en Chromium. Uso: node pruebas/simulador.js (requiere playwright)
const D=__dirname+'/../',T=fs.mkdtempSync(require('os').tmpdir()+'/reporte-')+'/';
process.env.TZ='America/Lima';
const RD=Date;let AHORA=RD.parse('2027-01-05T17:00:00-05:00');Date=class extends RD{constructor(...a){a.length?super(...a):super(AHORA)}static now(){return AHORA}};
const G=require('./google_simulado.js')(Date,m=>console.log('  [log]',m)),{ctx,ss,root}=G;
const fmt=d=>ctx.Utilities.formatDate(d);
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
let z=S('Resumen diario')[1];assert.deepEqual(z.slice(1,15),['A',0,0,0,0,4,0,0,6,8,3,5,0,0]);
run('enviarReporte',pin,R({fecha:dia(-1),items:[{s:'bigbag',c:'GU',p:'083',v:7}]}),'reemplazar');
z=S('Resumen diario')[1];assert.deepEqual(z.slice(1,15),['A',0,7,0,'','',7,10.85,'',0,0,0,0,0]);
assert.deepEqual(S('Registro').slice(1).map(r=>r[11]),['ANULADO','ANULADO','ANULADO','VIGENTE']);
G.pdfFalla=true;let q=run('enviarReporte',pin,R({fecha:dia(-2)}),'');assert.equal(q.pdf,false);G.pdfFalla=false;
run('rehacerReportes');bad(/no empieza/,pin,R({turno:'C'}),'');
{// stock: conteo, no suma
const f=dia(-4),fila=()=>S('Resumen diario').find(x=>+x[0]===+new Date(f+'T00:00:00-05:00')),st=v=>({s:'stock',c:'I',p:'161',v}),pr=v=>({s:'bigbag',c:'I',p:'161',v});
run('enviarReporte',pin,R({fecha:f,turno:'A',items:[pr(10),st(20)]}),'');run('enviarReporte',pin,R({fecha:f,turno:'B',items:[pr(5),st(12)]}),'');
assert.deepEqual(fila().slice(3,10),[0,15,0,12,15,22.5,18]);
run('enviarReporte',pin,R({fecha:f,turno:'C',items:[pr(3)]}),'');assert.equal(fila()[6],12);assert.equal(fila()[4],18); // C no contó
run('enviarReporte',pin,R({fecha:f,turno:'B',items:[pr(1),st(9)]}),'sumar');assert.equal(fila()[6],9);assert.equal(fila()[4],19);
run('enviarReporte',pin,R({fecha:f,turno:'C',items:[],sinStock:true}),'sumar');assert.equal(fila()[6],0);
assert.deepEqual(S('Por turno').filter(x=>+x[0]===+fila()[0]).map(x=>[x[1],x[5],x[9]]),[['A',10,20],['B',6,9],['C',3,0]]);
bad(/no había stock/,pin,R({sinStock:true,items:[st(1)]}),'');}
{// despacho = inicio + produccion - reproceso - inicio del siguiente
const f=dia(-6),g=dia(-5),T=(x,t)=>S('Por turno').find(r=>+r[0]===+new Date(x+'T00:00:00-05:00')&&r[1]===t).slice(-3),D=x=>S('Resumen diario').find(r=>+r[0]===+new Date(x+'T00:00:00-05:00')).slice(-2);
const E=(fecha,turno,st,pr,gen,modo='')=>run('enviarReporte',pin,R({fecha,turno,sinStock:st===0,items:[...(st?[{s:'stock',c:'I',p:'161',v:st}]:[]),{s:'bigbag',c:'GU',p:'083',v:pr},{s:'gen',c:'Lluvia',v:gen}]}),modo);
E(f,'A',20,10,2);assert.deepEqual(T(f,'A'),['','','Pendiente del turno B']);
E(f,'B',12,5,0);assert.deepEqual(T(f,'A'),[12,16,'Calculado']);
E(f,'C',null,4,0);assert.equal(T(f,'B')[2],'Falta conteo del turno C');assert.equal(T(f,'C')[2],'Falta conteo del turno C');
E(f,'C',7,4,0,'reemplazar');assert.equal(T(f,'B')[1],10);assert.deepEqual(D(f),['','Incompleto: turno C']);
const viejo=root.s[f.slice(0,7)].f.find(x=>x.n.includes(f)&&!x.t);assert(/Pendiente del turno A/.test(viejo.html));
E(g,'A',0,1,0);assert.deepEqual(T(f,'C'),[0,11,'Calculado']);assert.deepEqual(D(f),[37,'Calculado']);
const nuevo=root.s[f.slice(0,7)].f.find(x=>x.n.includes(f)&&!x.t);assert(!/Pendiente/.test(nuevo.html)&&/<td>37<\/td>/.test(nuevo.html));
E(g,'B',9,1,0);assert.deepEqual(T(g,'A'),[9,-8,'Revisar: sale negativo']);}
{// fotos
const fr='Frente silo 6 / 7',jpg=Buffer.from([255,216,255,1]).toString('base64'),r=R({fecha:dia(-3),items:[{s:'orden',c:fr,v:1}]});
run('enviarReporte',pin,r,'');const F=(id,f=fr,d=jpg)=>run('adjuntarFoto',pin,r.id,{id,frente:f,datos:d});
F('foto-0001');F('foto-0001');F('foto-0002');F('foto-0003');assert.equal(S('Fotos').length,4);
assert.throws(()=>F('foto-0004'),/Máximo/);assert.throws(()=>F('foto-0005','Frente APT'),/frente/);assert.throws(()=>F('foto-0006',fr,btoa('hola')),/válida/);
assert.throws(()=>run('adjuntarFoto','0',r.id,{}),/PIN/);assert.throws(()=>run('adjuntarFoto',pin,'otro',{id:'foto-0007',frente:fr,datos:jpg}),/no existe/);
run('terminarFotos',pin,r.id);assert.deepEqual(S('Resumen diario').find(f=>+f[0]===+new Date(dia(-3)+'T00:00:00-05:00')).slice(-4,-2),[1,3]);
// instalación anterior sin la columna ni la pestaña nuevas
const L=S('Listas');L.forEach(f=>f.length=5);L[1][0]='Cemento editado';ss.quitar('Fotos');run('configurar');assert.equal(S('Listas')[0][5],'Frentes de limpieza');assert.equal(S('Listas')[3][5],fr);assert.equal(S('Listas')[1][0],'Cemento editado');S('Listas')[1][0]='I';run('configurar');assert.equal(S('Listas')[0].length,6);}
{// carpeta y hoja preparadas de antemano: se reutilizan y conservan sus datos
const P=require('./google_simulado.js')(Date,()=>{});P.carpetas.push(P.root);P.root.f.push({n:'Registro - Reporte de Despachos Manpower',isTrashed:()=>false,getId:()=>'S'});
P.ss.getSheets()[0].setName('Config').d=[['Parámetro','Valor','Nota'],['PIN','',''],['Peso bolsón 083 (TM)',1.6,'']];
vm.createContext(P.ctx);vm.runInContext(fs.readFileSync(D+'Codigo.gs','utf8')+';configurar();configurar();',P.ctx);
const c=P.ss.getSheetByName('Config').d;assert.equal(P.creadas,undefined);assert.match(c[1][1],/^\d{6}$/);assert.equal(c[2][1],1.6);assert.equal(c.length,6);assert.equal(P.ss.getSheets().length,7);assert.equal(P.ss.getSheetByName('Listas').d[0].length,6);}
console.log('servidor OK');
let falla=0;
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:390,height:844},deviceScaleFactor:2});const errs=[];p.on('pageerror',e=>errs.push(e.message));p.on('console',m=>m.type()==='error'&&errs.push(m.text()));
 await p.exposeFunction('_srv',async(f,a)=>{try{if(f==='adjuntarFoto'&&falla&&--falla===0)throw Error('Sin conexión');return{r:run(f,...a)}}catch(e){return{e:e.message}}});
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
 const foto=await p.evaluate(()=>{const c=document.createElement('canvas');c.width=3000;c.height=2000;const g=c.getContext('2d');g.fillStyle='#8aa';g.fillRect(0,0,3000,2000);g.fillStyle='#c96';g.fillRect(400,900,1500,900);return c.toDataURL('image/png').split(',')[1]}),arch=n=>({name:n+'.png',mimeType:'image/png',buffer:Buffer.from(foto,'base64')});
 await p.check('input[data-s=orden][data-c="Frente APT"]');
 await p.fill('#obs','Demora de 20 min por lluvia <b>');
 await p.reload();await p.waitForSelector('#form:not([hidden])');assert.equal(await p.inputValue('input[data-c="ULTRA-ARM"][data-p="083"]'),'14');
 await p.screenshot({path:T+'3.png',fullPage:true});
 assert.equal(await p.evaluate(()=>document.documentElement.scrollWidth),390);
 await p.fill('input[data-s="stock"][data-c="MS"][data-p="161"]','');await p.check('#sinStock');await f('stock','MS','161','6');assert.equal(await p.isChecked('#sinStock'),false);
 const gal=n=>p.locator('.frente').nth(n).locator('input[type=file]').nth(1);
 await gal(0).setInputFiles({name:'x.jpg',mimeType:'image/jpeg',buffer:Buffer.from('no')});await p.waitForFunction(()=>/No se pudo/.test(document.querySelector('.frente .error').textContent));
 await gal(0).setInputFiles([1,2,3,4].map(arch));await p.waitForFunction(()=>/Máximo/.test(document.querySelector('.frente .error').textContent));await p.locator('.frente').nth(0).locator('.fotos button').first().click();await gal(2).setInputFiles([arch(1)]);await p.waitForFunction(()=>document.querySelectorAll('.fotos img').length===3);
 await p.locator('.frente').first().scrollIntoViewIfNeeded();await p.screenshot({path:T+'fotos.png',fullPage:true});
 await btn();await p.waitForSelector('dialog[open]');await p.screenshot({path:T+'4.png'});
 falla=2;await p.click('#dB .p');await p.waitForFunction(()=>/Faltan fotos/.test(dT.textContent));await p.screenshot({path:T+'falla.png'});await p.click('#dB .p');await p.waitForSelector('#listo:not([hidden])');assert.equal(S('Fotos').filter(f=>f[0]).length,4);await p.screenshot({path:T+'5.png'});
 await p.click('#otro');await p.click('.turnos label:nth-of-type(2)');assert(await p.isVisible('#ya'));await f('gen','Lavado','','1');await btn();await p.click('#dB .p');await p.waitForFunction(()=>/ya tiene/.test(dT.textContent));await p.screenshot({path:T+'6.png'});
 await p.click('#dB button:nth-child(2)');await p.waitForSelector('#listo:not([hidden])');
 const d=await b.newPage();await p.close();const pdf=root.s[hoy.slice(0,7)].f.filter(x=>x.n.includes(hoy)&&!x.t);assert.equal(pdf.length,1);
 await d.setContent(pdf[0].html);await d.pdf({path:T+'r.pdf',preferCSSPageSize:true});
 console.log(S('Resumen diario').at(-1).join(' | '));console.log('errores consola:',errs);
 for(let i=0;i<40;i++)try{run('iniciar','x')}catch(e){q=e.message}assert.match(q,/Demasiados/);console.log('web OK, capturas en '+T);await b.close()})().catch(e=>{console.error(e);process.exit(1)});
