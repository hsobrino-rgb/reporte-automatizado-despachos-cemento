// Genera los archivos listos para usar a partir del código fuente. Uso: node construir.js
const fs = require('fs');
const leer = f => fs.readFileSync(__dirname + '/' + f, 'utf8');
const uno = (s, a, b) => { if (s.split(a).length !== 2) throw Error('No encontrado: ' + a); return s.replace(a, () => b); };
const codigo = leer('Codigo.gs'), logos = leer('Logos.gs'), pagina = leer('Pagina.html');

// 1. Instalador: todo el proyecto en un solo archivo para pegar en Apps Script.
fs.writeFileSync(__dirname + '/Instalador_un_solo_archivo.gs',
  uno(codigo, "createTemplateFromFile('Pagina')", 'createTemplate(PAGINA)') +
  '\n/* ---------- Generado por construir.js: logos y página ---------- */\n' + logos +
  'const PAGINA = ' + JSON.stringify(pagina) + ';\n');

// 2. Demo: la misma página y el mismo código, con Google simulado en el navegador.
const logo = n => new RegExp('const LOGO_' + n + " = '([^']+)'").exec(logos)[1];
const servidor = 'const G=crearGoogle(Date,m=>console.error(m));' +
  'const {Logger,PropertiesService,CacheService,LockService,SpreadsheetApp,DriveApp,Utilities}=G.ctx;\n' +
  codigo + '\n' + logos.replace(/^const LOGO_FORMULARIO.*$/m, '') + "\nconfigurar();G.ss.getSheetByName('Config').getRange(2,2).setValue('123456');" +
  'return {G,api:{iniciar,enviarReporte,adjuntarFoto,terminarFotos}};';
const barra = `<style>#demo{background:#fff6dd;border-bottom:1px solid #c98a00;padding:8px 16px;text-align:center;font-size:15px}
#demo button{padding:6px 12px;margin:4px}#ver{width:min(1100px,calc(100vw - 24px));max-width:none}#ver .t{overflow:auto;max-height:62vh;margin:12px 0}
#ver table{font-size:13px;width:auto}#ver td,#ver th{white-space:nowrap;text-align:left;padding:4px 10px;border-bottom:1px solid #d5d5da;font-weight:400}
#ver th{font-weight:600}#ver iframe{width:100%;height:60vh;border:1px solid #d5d5da}#ver button{padding:8px 12px;margin:0 4px 4px 0}#ver button[aria-pressed=true]{background:#2f2d30;color:#fff}</style>
<div id="demo"><b>DEMO</b> - PIN: 123456. Los datos se borran al recargar y no llegan a Drive. <button type="button" id="abrir">Ver lo registrado</button></div>
<dialog id="ver" aria-label="Lo registrado"><div id="tabs"></div><div class="t" id="cont"></div><button type="button" id="cerrarVer">Cerrar</button></dialog>`;
const visor = `const {G,api}=new Function('crearGoogle',${JSON.stringify(servidor)})(crearGoogle);
const mk=(o={})=>new Proxy({},{get:(_,k)=>k==='withSuccessHandler'?f=>mk({...o,s:f}):k==='withFailureHandler'?f=>mk({...o,x:f}):
 (...a)=>setTimeout(()=>{let r;try{r=JSON.parse(JSON.stringify(api[k](...JSON.parse(JSON.stringify(a)))))}catch(e){return o.x(e)}o.s(r)},350)});
window.google={script:{run:mk()}};
document.addEventListener('DOMContentLoaded',()=>{const q=i=>document.getElementById(i);
 const pdfs=()=>Object.values(G.root.s).flatMap(c=>c.f).filter(f=>!f.t).sort((a,b)=>a.n<b.n?1:-1);
 const f=v=>v instanceof Date?v.toLocaleDateString('es-PE',{timeZone:'America/Lima'}):v;
 function ver(n){[...q('tabs').children].forEach(b=>b.setAttribute('aria-pressed',b.textContent===n));q('cont').replaceChildren();
  if(n==='PDF diario'){if(!pdfs().length)return q('cont').textContent='Aún no hay reportes. Envía uno primero.';
   return pdfs().forEach(p=>{const h=document.createElement('p'),i=document.createElement('iframe');h.textContent=p.n;i.title=p.n;i.srcdoc=p.html;q('cont').append(h,i)})}
  const d=G.ss.getSheetByName(n).d,t=document.createElement('table');
  d.forEach((r,i)=>{if(i&&!r.some(x=>x!==''))return;const tr=t.insertRow();(n==='Reportes'?r.slice(0,-1):r).forEach(v=>{const c=document.createElement(i?'td':'th');c.textContent=f(v);tr.append(c)})});q('cont').append(t)}
 ['Resumen diario','Por turno','PDF diario','Registro','Reportes','Fotos'].forEach(n=>{const b=document.createElement('button');b.type='button';b.textContent=n;b.onclick=()=>ver(n);q('tabs').append(b)});
 q('abrir').onclick=()=>{ver('Resumen diario');q('ver').showModal()};q('cerrarVer').onclick=()=>q('ver').close()});`;
let demo = pagina.replace('<?!= logoPacasmayo ?>', () => logo('PACASMAYO')).replace('<?!= logoManpower ?>', () => logo('MANPOWER'));
demo = uno(demo, '<meta charset="utf-8">', '<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Demo - Reporte de Despachos</title>');
demo = demo.split("'rd_'").join("'rd_demo_'");
demo = uno(demo, '<body>', '<body>\n' + barra + '\n<script>\n' + (leer('pruebas/google_simulado.js') + visor).replace(/<\/script/g, '<\\/script') + '\n</script>');
fs.writeFileSync(__dirname + '/ejemplos/Demo_para_probar.html', demo);
