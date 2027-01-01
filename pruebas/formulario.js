// Prueba del formulario de Google con servicios simulados. Uso: node pruebas/formulario.js
const fs=require('fs'),vm=require('vm'),assert=require('assert');
const RD=Date;let AHORA=RD.parse('2027-01-05T07:20:00-05:00');
class Dia extends RD{constructor(...a){a.length?super(...a):super(AHORA)}static now(){return AHORA}}
const {ctx,ss,root}=require('./google_simulado.js')(Dia,m=>{if(!/foto borrado/.test(m))throw Error(m)});
let sig=0;const disparos=[],correos=[],log=[];
class Item{constructor(t){this.tipo=t;this.id=++sig}getId(){return this.id}getType(){return this.tipo}getTitle(){return this.Title}getIndex(){return form.items.indexOf(this)}setChoiceValues(v){assert(v.length&&new Set(v).size===v.length);this.op=v;return this}}
Item.prototype.createChoice=(v,d)=>{assert.equal(d.tipo,'PageBreak');return{v,d}};Item.prototype.setChoices=function(c){this.op=c.map(x=>x.v);this.saltos=c;return this};Item.prototype.asMultipleChoiceItem=function(){return this};
for(const m of['setTitle','setHelpText','setRequired','setValidation','setWidth','setImage','setAlignment'])Item.prototype[m]=function(v){assert(v!==undefined);this[m.slice(3)]=v;return this};
const form={items:[],resp:[],getId:()=>'FORM',getItems(t){return t?this.items.filter(i=>i.tipo===t):this.items},deleteItem(i){const x=this.items[i];assert(!this.items.some(o=>o.op&&o.saltos&&o.op[0]!=='-'&&o.saltos.some(c=>c.d===x)),'sección con saltos');this.items.splice(i,1)},moveItem(a,b){this.items.splice(b,0,this.items.splice(a,1)[0])},getPublishedUrl:()=>'pub',getEditUrl:()=>'edit',setPublished(v){this.pub=v;return this},
 setRequireLogin(){throw Error('bloqueado')},getResponses(d){return this.resp.filter(r=>r.getTimestamp()>=d)}};
for(const m of['setTitle','setDescription','setConfirmationMessage','setCollectEmail','setAllowResponseEdits','setLimitOneResponsePerUser','setShowLinkToRespondAgain','setProgressBar'])form[m]=()=>form;
for(const t of['Text','PageBreak','SectionHeader','Image','Date','MultipleChoice','List','Checkbox','ParagraphText'])form['add'+t+'Item']=()=>{const i=new Item(t);form.items.push(i);return i};
const val=()=>({setHelpText(){return this},requireTextMatchesPattern(p){this.p=new RegExp(p);return this},build(){return this}});
Object.assign(ctx,{Logger:{log:m=>log.push(m)},FormApp:{create:()=>{form.creado=(form.creado||0)+1;return form},openById:()=>form,createTextValidation:val,ItemType:{MULTIPLE_CHOICE:'MultipleChoice',FILE_UPLOAD:'FileUpload'},Alignment:{CENTER:'C'}},MailApp:{sendEmail:(...a)=>correos.push(a)},Session:{getEffectiveUser:()=>({getEmail:()=>'yo'})},
 ScriptApp:{getProjectTriggers:()=>disparos,newTrigger:f=>({forForm:()=>({onFormSubmit:()=>({create:()=>disparos.push({getHandlerFunction:()=>f})})})})}});
vm.createContext(ctx);vm.runInContext(fs.readFileSync(__dirname+'/../Instalador_un_solo_archivo.gs','utf8'),ctx);const run=f=>vm.runInContext(f+'()',ctx);
run('crearFormulario');
// preguntas de fotos agregadas a mano, con los títulos tal como los escribió el usuario: se conservan y quedan bajo la limpieza
const FT=['  Fotos - Frente mangas  ','  Fotos - Frente Silo Metalico','  Fotos - Frente Silo 6/7','  Fotos - Frente APT'];FT.forEach(t=>form.items.push(new Item('FileUpload').setTitle(t)));
const antes=form.items.length;run('crearFormulario');
assert.equal(form.creado,1);assert.equal(form.items.length,antes);assert.equal(disparos.length,1);assert(form.pub);assert(log.some(l=>/FORMULARIO LISTO/.test(l)));
const tit=form.items.filter(i=>!['Image','SectionHeader','PageBreak'].includes(i.tipo)).map(i=>i.Title);assert.equal(new Set(tit).size,tit.length);
let n=0;const envia=(o,ts=AHORA)=>{const ir=Object.entries(o).map(([t,v])=>{const i=form.items.find(x=>x.Title===t);assert(i,t);if(i.op)[].concat(v).forEach(x=>assert(i.op.includes(x),x));if(i.Validation)assert(i.Validation.p.test(v),v);return{getItem:()=>i,getResponse:()=>v}});
 const rid='2_ABaOnu_resp-'+String(++n).padStart(40,'0');form.resp.push({getId:()=>rid,getTimestamp:()=>new Dia(ts),getItemResponses:()=>ir})};
const S=x=>(ss.getSheetByName(x)||{d:[]}).d,fila=t=>S('Por turno').find(r=>r[1]===t);
// los saltos van hacia adelante y las preguntas de detalle quedan en secciones evitables
form.items.forEach((i,k)=>i.saltos&&i.saltos.forEach(c=>assert(form.items.indexOf(c.d)>k)));assert.equal(form.items.filter(i=>i.saltos).length,4);
const visibles=o=>{let k=0,n=0;const it=form.items;while(k<it.length){let ir=null;for(;k<it.length&&it[k].tipo!=='PageBreak';k++){if(it[k].op||['Text','Date','ParagraphText'].includes(it[k].tipo))n++;if(it[k].saltos)ir=it[k].saltos[o].d}k=(ir?it.indexOf(ir):k)+1}return n};
console.log('preguntas que se ven: todo',visibles(0),'| sin movimiento',visibles(1));
const C='¿Contaste el stock al empezar el turno?',M='¿Ya se envió un reporte de este mismo turno?',[m0,m1,m2]=['No, es el primero','Sí, quiero corregirlo: este reemplaza al anterior','Sí, agrego lo que faltaba: se suma al anterior'];
const base={'Fecha del turno':'2027-01-04',Turno:'B (3 - 11 pm)','Tu nombre':'=Ana',[M]:m0,[C]:'Sí, y lo anoto'};
envia({...base,'Manga central (TM)':'125,5','HE en 161':'22','MS en 161 (stock)':'4','Frente mangas: operarios':'2','Generados por lluvia':'2','Frentes donde se realizó orden y limpieza':['Frente APT','Frente silo 6 / 7']});
// la primera respuesta no disparó el aviso: se recupera con la segunda
envia({...base,'Fecha del turno':'2027-01-05',Turno:'C (11 pm - 7 am)',[C]:'Sí, y no había stock','GU en 083':'5'});
run('procesarRespuestas');run('procesarRespuestas');
assert.equal(S('Reportes').length,3);assert.equal(fila('B')[3],125.5);assert.equal(fila('B')[5],22);assert.equal(fila('B')[9],4);
assert.equal(fila('C')[0].getDate?ctx.Utilities.formatDate(fila('C')[0]):'', '2027-01-04');assert.equal(fila('B')[13],24);assert.equal(fila('B')[14],'Calculado');
envia({...base,'HE en 161':'1'});run('procesarRespuestas');run('procesarRespuestas');
assert.equal(S('Por revisar').length,2);assert.match(S('Por revisar')[1][1],/ya tenía reporte/);assert.equal(correos.length,1);assert.equal(fila('B')[5],22);assert.equal(fila('B')[9],4);
envia({...base,[M]:m1,'HE en 161':'10'});run('procesarRespuestas');assert.equal(fila('B')[5],10);
envia({...base,[M]:m2,[C]:'No lo conté','HE en 161':'3'});run('procesarRespuestas');assert.equal(fila('B')[5],13);
envia({...base,'Fecha del turno':'2027-01-20'});run('procesarRespuestas');assert.match(S('Por revisar')[2][1],/futura/);
assert(root.s['2027-01'].f.some(f=>f.n==='Reporte_2027-01-04.pdf'&&!f.t));
const pone=(o)=>root.createFile({n:'x',bytes:[255,216],...o}).getId();
const [p1,p2,p3]=[pone({}),pone({peso:5e6}),pone({tipo:'image/heif',mini:null})];
envia({...base,'Fecha del turno':'2027-01-03',Turno:'A (7 am - 3 pm)',[FT[2]]:[p1,p2],[FT[1]]:[p3,'borrado'],'Frentes donde se realizó orden y limpieza':['Frente silo 6 / 7']});
const gf=ctx.DriveApp.getFileById;ctx.DriveApp.getFileById=i=>{if(i==='borrado')throw Error('no existe');return gf(i)};
run('procesarRespuestas');run('procesarRespuestas');
assert.deepEqual([...S('Fotos').slice(1)].map(r=>r[4]),['Frente silo 6 / 7','Frente silo 6 / 7','Frente silo metálico']);
assert.equal(S('Registro').filter(r=>r[3]==='Orden y limpieza'&&r[1].getTime()===S('Fotos')[1][2].getTime()).length,2);
const pdf=root.s['2027-01'].f.find(f=>f.n==='Reporte_2027-01-03.pdf'&&!f.t).html;
assert(/data:image\/jpeg/.test(pdf)&&/data:image\/png;base64,AQID/.test(pdf)&&/Ver foto en Drive/.test(pdf));
assert.equal(S('Resumen diario').find(r=>r[0].getTime&&r[0].getTime()===S('Fotos')[1][2].getTime())[14],3);
run('crearFormulario');const io=form.items.findIndex(i=>/realizó orden/.test(i.Title));assert.deepEqual(form.items.slice(io+1,io+5).map(i=>i.Title),FT);assert.equal(form.items.length,antes);
console.log('formulario OK,',tit.length,'preguntas');
