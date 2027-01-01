// Dibuja los banners del formulario y los guarda en Imagenes.gs. Uso: node imagenes/generar.js (requiere playwright)
const fs = require('fs'), { chromium } = require('playwright');
const logos = fs.readFileSync(__dirname + '/../Logos.gs', 'utf8');
const logo = n => new RegExp('const LOGO_' + n + " = '([^']+)'").exec(logos)[1];
const B = '#fff', T = '#2f2d30';
// Big bag: cuerpo, asas y pliegues. (x, y) es la base izquierda.
const bolsa = (x, y, s, c, txt = '') => `<g transform="translate(${x} ${y}) scale(${s})"><path d="M14 -98 Q8 -132 30 -128 Q44 -124 36 -98 M64 -98 Q56 -124 70 -128 Q92 -132 86 -98" fill="none" stroke="${B}" stroke-width="7"/>
<path d="M6 -98 H94 Q104 -50 97 -4 Q50 6 3 -4 Q-4 -50 6 -98Z" fill="${B}"/><path d="M6 -98 H94 L95 -84 H5Z" fill="${c}" opacity=".35"/><path d="M26 -78 Q22 -40 26 -8 M74 -78 Q78 -40 74 -8" stroke="${c}" stroke-width="3" opacity=".35" fill="none"/>
<text x="50" y="-36" font-size="24" font-weight="700" text-anchor="middle" fill="${c}">${txt}</text></g>`;
const persona = (x, y, s, c) => `<g transform="translate(${x} ${y}) scale(${s})"><path d="M-38 0 V-44 Q-38 -76 0 -76 Q38 -76 38 -44 V0Z" fill="${B}"/><path d="M-14 -76 L0 -50 L14 -76 M-38 -28 H38" stroke="${c}" stroke-width="6" fill="none" opacity=".55"/><circle cy="-100" r="21" fill="${B}"/><path d="M-27 -104 Q-24 -134 0 -134 Q24 -134 27 -104Z" fill="${c}"/><path d="M-32 -104 H32" stroke="${c}" stroke-width="7" stroke-linecap="round"/><path d="M-27 -104 Q-24 -134 0 -134 Q24 -134 27 -104" fill="none" stroke="${B}" stroke-width="4"/></g>`;
const suelo = '<path d="M560 206 H1160" stroke="#fff" stroke-width="5" stroke-linecap="round" opacity=".7"/>';
const arte = {
  granel: c => `${suelo}<g fill="${B}"><path d="M620 92 Q620 74 640 74 H900 Q920 74 920 92 V126 Q920 166 880 166 H660 Q620 166 620 126Z"/><path d="M640 166 H1010 V180 H640Z"/><path d="M940 96 H994 Q1006 96 1012 108 L1030 140 V180 H940Z"/></g><path d="M956 110 H990 L1006 138 H956Z" fill="${c}"/><path d="M700 74 V166 M770 74 V166 M840 74 V166" stroke="${c}" stroke-width="4" opacity=".4"/><path d="M770 74 V46 M740 46 H800" stroke="${B}" stroke-width="10" stroke-linecap="round"/>${[680, 740, 900, 985].map(x => `<circle cx="${x}" cy="184" r="21" fill="${T}" stroke="${B}" stroke-width="6"/>`).join('')}`,
  bigbag: c => `${suelo}${bolsa(640, 204, 1.25, c, '083')}${bolsa(810, 204, 1.25, c, '161')}<path d="M1010 60 V160 M960 110 H1060" stroke="${B}" stroke-width="18" stroke-linecap="round"/>`,
  stock: c => `${suelo}<path d="M600 206 V92 L860 30 L1120 92 V206" fill="none" stroke="${B}" stroke-width="12" stroke-linejoin="round"/>${[680, 770, 860, 950].map(x => bolsa(x, 202, .72, c)).join('')}${[725, 815, 905].map(x => bolsa(x, 134, .5, c)).join('')}`,
  reproceso: c => `${suelo}${bolsa(790, 180, .95, c)}<g fill="none" stroke="${B}" stroke-width="13" stroke-linecap="round"><path d="M730 168 A118 100 0 0 1 800 32"/><path d="M945 52 A118 100 0 0 1 915 184"/></g><path d="M792 8 L834 30 L796 58Z M926 210 L886 190 L922 160Z" fill="${B}"/>`,
  personal: c => `${suelo}${persona(700, 204, 1.05, c)}${persona(860, 204, 1.25, c)}${persona(1020, 204, 1.05, c)}`,
  orden: c => `${suelo}<path d="M890 24 L800 132" stroke="${B}" stroke-width="13" stroke-linecap="round"/><path d="M776 118 L822 156 L790 204 H676 Q744 176 776 118Z" fill="${B}"/><path d="M712 196 L766 146 M748 200 L792 158" stroke="${c}" stroke-width="5" opacity=".5"/><rect x="940" y="50" width="130" height="154" rx="10" fill="${B}"/><rect x="975" y="38" width="60" height="24" rx="6" fill="${T}"/>${[92, 130, 168].map(y => `<path d="M958 ${y} l9 9 l16 -19" stroke="${c}" stroke-width="7" fill="none" stroke-linecap="round" stroke-linejoin="round"/><path d="M998 ${y} H1050" stroke="${c}" stroke-width="6" opacity=".45"/>`).join('')}`
};
// Colores tomados de los logos de Manpower y Pacasmayo, oscurecidos para que el texto blanco se lea.
const datos = { granel: ['2f6aa3', 'Granel y bombona'], bigbag: ['c4242c', 'Producción big bag'], stock: ['3f7368', 'Stock en APT'],
  reproceso: ['b4560f', 'Reprocesos'], personal: ['8f3146', 'Personal'], orden: ['2c7a86', 'Orden y limpieza'] };
const franjas = (c, o) => [0, 1, 2, 3, 4].map(i => `<path d="M${470 + i * 30} 240 L${560 + i * 30} 0 h14 L${484 + i * 30} 240Z" fill="${c}" opacity="${o}"/>`).join('');
const pag = s => `<body style="margin:0"><svg id="b" xmlns="http://www.w3.org/2000/svg" width="1200" height="240" viewBox="0 0 1200 240" font-family="Inter,Roboto,Arial,sans-serif">${s}</svg>`;
(async () => {
  const b = await chromium.launch(), p = await b.newPage({ viewport: { width: 1200, height: 300 } });
  const sacar = async (n, s) => { await p.setContent(pag(s)); await p.locator('#b').screenshot({ path: __dirname + '/' + n + '.png' }); };
  const colores = Object.values(datos).map(d => '#' + d[0]);
  await sacar('inicio', `<rect width="1200" height="240" fill="#fff"/><image href="${logo('PACASMAYO')}" x="44" y="62" width="430"/><image href="${logo('MANPOWER')}" x="1020" y="56" width="140"/>` +
    `<path d="M600 54 V186" stroke="#d5d5da" stroke-width="3"/><text x="640" y="112" font-size="38" font-weight="700" fill="${T}">Reporte de turno</text><text x="640" y="156" font-size="28" fill="#66646a">Big bag y granel</text>` +
    colores.map((c, i) => `<rect x="${i * 200}" y="226" width="200" height="14" fill="${c}"/>`).join(''));
  for (const [n, [c, t]] of Object.entries(datos)) {
    await sacar(n, `<rect width="1200" height="240" fill="#${c}"/>${franjas('#fff', .1)}<text x="48" y="136" font-size="46" font-weight="700" fill="#fff">${t}</text>${arte[n]('#' + c)}`);
  }
  await b.close();
})();
