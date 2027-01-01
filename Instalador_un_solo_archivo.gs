/**
 * REPORTE DIARIO DE DESPACHOS Y REPROCESOS - Cementos Pacasmayo / Manpower
 *
 * 1. Ejecuta configurar() una sola vez: crea la carpeta de Drive y la hoja de registro.
 * 2. Implementar > Nueva implementación > Aplicación web.
 * Los productos, mangas, frentes, etc. se cambian en la pestaña "Listas" y el PIN en "Config".
 */
const TZ = 'America/Lima';
const NOMBRE = 'Reporte de Despachos Manpower';
const TURNOS = ['A', 'B', 'C'];
/** Hora de inicio (Lima, UTC-5). El turno C (11 pm a 7 am) pertenece a la fecha en que empieza. */
const INICIO_TURNO = { A: '07:00', B: '15:00', C: '23:00' };
const BOLSONES = ['083', '161'];
const ROLES = ['Operarios', 'Ayudantes', 'Ayudante bombona'];
const LISTAS = {
  'Cementos': ['I', 'MS', 'V', 'HE', 'GU', 'ULTRA-ARM'],
  'Mangas': ['Manga central', 'Manga máquina 3', 'Manga máquina 6'],
  'Ubicaciones': ['APT'],
  'Frentes': ['Frente mangas', 'Frente silo metálico', 'Reproceso'],
  'Causas de reproceso': ['Estiba', 'Lavado', 'Lluvia'],
  'Frentes de limpieza': ['Frente mangas', 'Frente silo metálico', 'Frente silo 6 / 7', 'Frente APT']
};
const FOTOS_POR_FRENTE = 3;
const PARAMETROS = [
  ['PIN', '', 'Clave que usan los operadores para entrar. Cámbiala cuando rote el personal.'],
  ['Peso bolsón 083 (TM)', 1.55, 'Peso promedio.'],
  ['Peso bolsón 161 (TM)', 1.5, ''],
  ['Saldo inicial de reproceso', 0, 'Bolsones pendientes de reproceso al iniciar el sistema.'],
  ['Días hacia atrás permitidos', 7, 'Antigüedad máxima de la fecha que se puede reportar.']
];
const SECCIONES = {
  granel:   { nombre: 'Granel / Bombona',        unidad: 'TM',       max: 5000 },
  bigbag:   { nombre: 'Producción Big Bag',      unidad: 'bolsones', max: 2000 },
  stock:    { nombre: 'Stock Big Bag en APT',    unidad: 'bolsones', max: 2000 },
  personal: { nombre: 'Personal',                unidad: 'personas', max: 100 },
  gen:      { nombre: 'Generación de reprocesos', unidad: 'bolsones', max: 2000 },
  avance:   { nombre: 'Avance de reproceso',     unidad: 'bolsones', max: 2000 },
  orden:    { nombre: 'Orden y limpieza',        unidad: 'realizado', max: 1 }
};
const COL_REPORTES = ['ID', 'Enviado', 'Fecha', 'Turno', 'Reportado por', 'Estado', 'Granel (TM)',
  'Big Bag 083', 'Big Bag 161', 'Stock 083', 'Stock 161', 'Reproceso generado', 'Reproceso avanzado',
  'Personal', 'Observaciones', 'Datos (no editar)'];
const COL_REGISTRO = ['ID', 'Fecha', 'Turno', 'Sección', 'Concepto', 'Bolsón / Rol', 'Ubicación',
  'Cantidad', 'Unidad', 'TM', 'Reportado por', 'Estado'];
const COL_RESUMEN = ['Fecha', 'Turnos reportados', 'Granel (TM)', 'Producción 083', 'Producción 161',
  'Stock APT 083 (último conteo)', 'Stock APT 161 (último conteo)', 'Total producido (bolsones)', 'TM producción Big Bag (aprox.)',
  'TM stock APT (aprox.)', 'Reproceso generado', 'Reproceso avanzado', 'Saldo de reproceso',
  'Limpiezas realizadas', 'Fotos', 'Despacho calculado (bolsones)', 'Estado del despacho'];
const COL_TURNOS = ['Fecha', 'Turno', 'Reportado por', 'Granel (TM)', 'Producción 083', 'Producción 161',
  'Total producido (bolsones)', 'TM producción Big Bag (aprox.)', 'Stock APT 083', 'Stock APT 161', 'TM stock APT (aprox.)',
  'Reproceso generado', 'Stock que recibe el turno siguiente', 'Despacho calculado (bolsones)', 'Estado del despacho'];
const COL_FOTOS = ['ID foto', 'ID reporte', 'Fecha', 'Turno', 'Frente', 'Enlace', 'Reportado por', 'ID archivo'];

/* ---------- Instalación ---------- */

/** Se puede ejecutar más de una vez: usa la carpeta y la hoja que ya existan y solo agrega lo que falte. */
function configurar() {
  const props = PropertiesService.getScriptProperties();
  const nombreHoja = 'Registro - ' + NOMBRE;
  let ss;
  if (props.getProperty('SS_ID')) {
    ss = libro_();
  } else {
    const carpeta = primero_(DriveApp.getFoldersByName(NOMBRE)) || DriveApp.createFolder(NOMBRE);
    const archivo = primero_(carpeta.getFilesByName(nombreHoja));
    if (archivo) {
      ss = SpreadsheetApp.openById(archivo.getId());
    } else {
      ss = SpreadsheetApp.create(nombreHoja);
      DriveApp.getFileById(ss.getId()).moveTo(carpeta);
      ss.getSheets()[0].setName('Resumen diario');
    }
    props.setProperties({ SS_ID: ss.getId(), CARPETA_ID: carpeta.getId() });
  }
  ss.setSpreadsheetTimeZone(TZ);
  completarEstructura_(ss);
  Logger.log('LISTO\nCarpeta: ' + DriveApp.getFolderById(props.getProperty('CARPETA_ID')).getUrl() +
    '\nRegistro: ' + ss.getUrl() + '\nPIN: ' + config_().pin);
}

function primero_(it) {
  while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) return x; }
  return null;
}

/** Crea pestañas, columnas de Listas y parámetros de Config que falten, sin tocar lo existente. */
function completarEstructura_(ss) {
  const asegurar = function (nombre, titulos, formatos) {
    const hoja = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
    if (hoja.getLastRow() > 0) return hoja;
    encabezar_(hoja, titulos);
    Object.keys(formatos).forEach(function (r) { hoja.getRange(r).setNumberFormat(formatos[r]); });
    return hoja;
  };
  const F = 'dd/mm/yyyy';
  asegurar('Resumen diario', COL_RESUMEN, { 'A2:A': F });
  asegurar('Por turno', COL_TURNOS, { 'A2:A': F });
  const habiaReportes = ss.getSheetByName('Reportes');
  const reportes = asegurar('Reportes', COL_REPORTES, { 'B2:B': F + ' hh:mm', 'C2:C': F });
  if (!habiaReportes) reportes.hideColumns(COL_REPORTES.length);
  asegurar('Registro', COL_REGISTRO, { 'B2:B': F, 'F2:F': '@' });
  asegurar('Fotos', COL_FOTOS, { 'C2:C': F });

  const listas = asegurar('Listas', Object.keys(LISTAS), {});
  let titulos = listas.getDataRange().getValues()[0].filter(String);
  const recien = listas.getLastRow() === 1;
  Object.keys(LISTAS).forEach(function (t) {
    let c = titulos.indexOf(t);
    if (c >= 0 && !recien) return;
    if (c < 0) { titulos = titulos.concat(t); c = titulos.length - 1; encabezar_(listas, titulos); }
    listas.getRange(2, c + 1, LISTAS[t].length, 1).setValues(LISTAS[t].map(function (v) { return [v]; }));
  });

  const config = asegurar('Config', ['Parámetro', 'Valor', 'Nota'], {});
  const actuales = config.getDataRange().getValues().map(function (f) { return f[0]; });
  const faltan = PARAMETROS.filter(function (p) { return actuales.indexOf(p[0]) < 0; });
  if (faltan.length) agregar_(config, faltan);
  const filaPin = config.getDataRange().getValues().map(function (f) { return f[0]; }).indexOf('PIN') + 1;
  const celdaPin = config.getRange(filaPin, 2);
  if (String(celdaPin.getValues()[0][0]).trim() === '') {
    celdaPin.setNumberFormat('@').setValue(String(100000 + Math.floor(Math.random() * 900000)));
  }
}

/** Ejecútala a mano si anulas o corriges un reporte en la hoja: rehace el resumen y los PDF recientes. */
function rehacerReportes() {
  const cfg = config_();
  const reportes = leerReportes_();
  escribirResumen_(reportes, cfg);
  const desde = fechaTexto_(new Date(Date.now() - cfg.dias * 864e5));
  const fechas = {};
  reportes.forEach(function (r) { if (r.datos.fecha >= desde) fechas[r.datos.fecha] = true; });
  Object.keys(fechas).forEach(function (f) { crearPdf_(f, reportes, cfg); });
}

/* ---------- Página web ---------- */

function doGet() {
  if (!PropertiesService.getScriptProperties().getProperty('SS_ID')) {
    return HtmlService.createHtmlOutput('Falta ejecutar la función configurar() en el editor.');
  }
  const t = HtmlService.createTemplate(PAGINA);
  t.logoPacasmayo = LOGO_PACASMAYO;
  t.logoManpower = LOGO_MANPOWER;
  return t.evaluate().setTitle('Reporte de Despachos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Valida el PIN y entrega lo necesario para armar el formulario. */
function iniciar(pin) {
  const cfg = validarPin_(pin);
  const minima = fechaTexto_(new Date(Date.now() - cfg.dias * 864e5));
  const enviados = {};
  leerReportes_().forEach(function (r) {
    if (r.estado !== 'VIGENTE' || r.datos.fecha < minima) return;
    const k = r.datos.fecha + r.datos.turno;
    (enviados[k] = enviados[k] || []).push(r.datos.reporta);
  });
  return { listas: listas_(), bolsones: BOLSONES, roles: ROLES, inicio: INICIO_TURNO,
    ahora: Date.now(), dias: cfg.dias,
    maxFotos: FOTOS_POR_FRENTE, enviados: enviados };
}

/** Guarda un reporte. modo: '' | 'sumar' | 'reemplazar' (cuando el turno ya tiene reporte). */
function enviarReporte(pin, bruto, modo) {
  return guardar_(bruto, modo, validarPin_(pin));
}

function guardar_(bruto, modo, cfg) {
  const d = validar_(bruto, cfg);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('El sistema está ocupado. Vuelve a intentar en unos segundos.');
  try {
    const ss = libro_();
    const hoja = ss.getSheetByName('Reportes');
    const reportes = leerReportes_();
    const yaGuardado = reportes.some(function (r) { return r.id === d.id; });

    if (!yaGuardado) {
      const previos = reportes.filter(function (r) {
        return r.estado === 'VIGENTE' && r.datos.fecha === d.fecha && r.datos.turno === d.turno;
      });
      if (previos.length && modo !== 'sumar' && modo !== 'reemplazar') {
        return { estado: 'existe', por: previos.map(function (r) { return r.datos.reporta; }) };
      }
      const t = totales_(d);
      agregar_(hoja, [[d.id, new Date(), aFecha_(d.fecha), d.turno, seguro_(d.reporta), 'VIGENTE', t.granel,
        t.bb['083'], t.bb['161'], t.st['083'], t.st['161'], t.gen, t.avance, t.personal,
        seguro_(d.obs), JSON.stringify(d)]]);
      if (modo === 'reemplazar') {
        previos.forEach(function (r) {
          hoja.getRange(r.fila, COL_REPORTES.indexOf('Estado') + 1).setValue('ANULADO');
          anularDetalle_(ss, r.id);
        });
      }
    }
    // En un reintento, el detalle solo se escribe si faltaba.
    const registro = ss.getSheetByName('Registro');
    if (d.items.length && !(yaGuardado && filasDe_(registro, d.id).length)) agregar_(registro, detalle_(d));
    SpreadsheetApp.flush();

    // El dato ya está guardado: un fallo del resumen o el PDF no debe hacer que el operador reenvíe.
    return { estado: 'ok', id: d.id, pdf: publicar_(d.id, d.fecha, cfg, d.turno === 'A') };
  } finally {
    lock.releaseLock();
  }
}

/** Rehace resumen y PDF. El conteo del turno A cierra el despacho del turno C de ayer: ese PDF también se rehace. */
function publicar_(id, fecha, cfg, conAyer) {
  try {
    const reportes = leerReportes_();
    escribirResumen_(reportes, cfg);
    crearPdf_(fecha, reportes, cfg);
    if (conAyer) crearPdf_(fechaTexto_(new Date(aFecha_(fecha).getTime() - 864e5)), reportes, cfg);
    return true;
  } catch (e) {
    console.error('Reporte ' + id + ' guardado, pero falló el resumen o el PDF: ' + e);
    return false;
  }
}

/** Guarda una foto (JPEG en base64) de un reporte ya enviado. Reintentar la misma foto no la duplica. */
function adjuntarFoto(pin, idReporte, foto) {
  validarPin_(pin);
  const id = String(foto && foto.id || ''), frente = String(foto && foto.frente || ''), b64 = String(foto && foto.datos || '');
  if (!/^[A-Za-z0-9-]{8,40}$/.test(id)) throw new Error('Foto inválida.');
  if (b64.length > 2e6) throw new Error('La foto es demasiado pesada.');
  const bytes = Utilities.base64Decode(b64);
  if ((bytes[0] & 255) !== 0xFF || (bytes[1] & 255) !== 0xD8) throw new Error('El archivo no es una foto válida.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('El sistema está ocupado. Vuelve a intentar en unos segundos.');
  try {
    const d = reporteVigente_(idReporte);
    if (!d.items.some(function (i) { return i.s === 'orden' && i.c === frente; })) throw new Error('Ese frente no está en el reporte.');
    const previas = leerFotos_().filter(function (f) { return f.reporte === d.id && f.frente === frente; });
    if (previas.some(function (f) { return f.id === id; })) return true;
    if (previas.length >= FOTOS_POR_FRENTE) throw new Error('Máximo ' + FOTOS_POR_FRENTE + ' fotos por frente.');
    const nombre = d.fecha + ' Turno ' + d.turno + ' - ' + frente.replace(/\s*\/\s*/g, '-') + ' - ' + id + '.jpg';
    const archivo = subcarpeta_(carpetaMes_(d.fecha), 'Fotos').createFile(Utilities.newBlob(bytes, 'image/jpeg', nombre));
    agregar_(libro_().getSheetByName('Fotos'), [[id, d.id, aFecha_(d.fecha), d.turno, seguro_(frente), archivo.getUrl(),
      seguro_(d.reporta), archivo.getId()]]);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/** Se llama al terminar de subir fotos, para incluirlas en el resumen y el PDF. */
function terminarFotos(pin, idReporte) {
  const cfg = validarPin_(pin);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('El sistema está ocupado. Vuelve a intentar en unos segundos.');
  try {
    SpreadsheetApp.flush();
    const d = reporteVigente_(idReporte);
    return { pdf: publicar_(d.id, d.fecha, cfg) };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Formulario de Google (alternativa a la página web) ---------- */

const MODOS = { 'No, es el primero': '', 'Sí, quiero corregirlo: este reemplaza al anterior': 'reemplazar',
  'Sí, agrego lo que faltaba: se suma al anterior': 'sumar' };
const COL_REVISAR = ['Recibido', 'Motivo', 'Fecha', 'Turno', 'Reportado por', 'Datos', 'ID'];

/**
 * Crea el formulario con las mismas preguntas de la página y lo conecta a esta hoja.
 * Si ya existe, lo rehace con las Listas actuales y conserva el enlace.
 * Google no permite recibir fotos de personas sin cuenta: aquí solo se marca qué frentes se limpiaron.
 */
function crearFormulario() {
  configurar();
  const props = PropertiesService.getScriptProperties();
  const L = listas_();
  const titulo = 'Reporte de despachos y reprocesos - Big Bag';
  let form;
  if (props.getProperty('FORM_ID')) {
    form = FormApp.openById(props.getProperty('FORM_ID'));
    for (let i = form.getItems().length - 1; i >= 0; i--) form.deleteItem(i);
  } else {
    form = FormApp.create(titulo);
    DriveApp.getFileById(form.getId()).moveTo(DriveApp.getFolderById(props.getProperty('CARPETA_ID')));
    props.setProperty('FORM_ID', form.getId());
  }
  form.setTitle(titulo)
    .setDescription('Llénalo al terminar el turno. Deja en blanco lo que no tuvo movimiento.')
    .setConfirmationMessage('Reporte recibido. Si te equivocaste, envía otro completo y elige "este reemplaza al anterior".')
    .setCollectEmail(false).setAllowResponseEdits(false).setLimitOneResponsePerUser(false)
    .setShowLinkToRespondAgain(true).setProgressBar(true);

  const mapa = {};
  const guardar = function (item, clave) { mapa[item.getId()] = clave; return item; };
  const entero = FormApp.createTextValidation().setHelpText('Solo números enteros, sin puntos ni comas.')
    .requireTextMatchesPattern('^[0-9]{1,4}$').build();
  const decimal = FormApp.createTextValidation().setHelpText('Solo números, máximo 2 decimales y sin separador de miles.')
    .requireTextMatchesPattern('^[0-9]{1,4}([.,][0-9]{1,2})?$').build();
  const numero = function (texto, clave, validacion) {
    guardar(form.addTextItem().setTitle(texto).setValidation(validacion || entero), clave);
  };
  const pagina = function (t, ayuda) { form.addPageBreakItem().setTitle(t).setHelpText(ayuda || ''); };
  const porBolson = function (s) {
    BOLSONES.forEach(function (p) {
      form.addSectionHeaderItem().setTitle('Bolsón ' + p + (p === '161' ? ' (1,5 TM)' : ''));
      L['Cementos'].forEach(function (c) { numero((s === 'stock' ? 'Stock ' : 'Producción ') + c + ' - bolsón ' + p, [s, c, p]); });
    });
  };

  form.addImageItem().setTitle(' ').setWidth(600)
    .setImage(Utilities.newBlob(Utilities.base64Decode(LOGO_FORMULARIO.split(',')[1]), 'image/png', 'logos.png'));
  guardar(form.addDateItem().setTitle('Fecha').setHelpText('El turno C se registra con la fecha en que empezó (11 pm).').setRequired(true), 'fecha');
  guardar(form.addMultipleChoiceItem().setTitle('Turno')
    .setChoiceValues(['A (7 am - 3 pm)', 'B (3 - 11 pm)', 'C (11 pm - 7 am)']).setRequired(true), 'turno');
  guardar(form.addTextItem().setTitle('Nombre de quien reporta').setRequired(true), 'reporta');
  guardar(form.addMultipleChoiceItem().setTitle('¿Ya se envió un reporte de este mismo turno?')
    .setChoiceValues(Object.keys(MODOS)).setRequired(true), 'modo');

  pagina('Granel / Bombona', 'Toneladas despachadas por manga.');
  L['Mangas'].forEach(function (c) { numero(c + ' (TM)', ['granel', c, ''], decimal); });

  pagina('Producción Big Bag', 'Bolsones producidos en este turno, por tipo de cemento.');
  porBolson('bigbag');

  pagina('Stock Big Bag', 'Bolsones que había en el almacén al empezar tu turno, antes de producir. No cuentes los separados para reproceso.');
  guardar(form.addMultipleChoiceItem().setTitle('¿Contaste el stock al empezar el turno?')
    .setChoiceValues(['Sí, y lo anoto abajo', 'Sí, y no había stock', 'No lo conté']).setRequired(true), 'conteo');
  if (L['Ubicaciones'].length > 1) {
    guardar(form.addListItem().setTitle('Ubicación del stock').setChoiceValues(L['Ubicaciones']), 'ubicacion');
  }
  porBolson('stock');

  pagina('Reprocesos', 'En bolsones.');
  L['Causas de reproceso'].forEach(function (c) { numero('Generados por ' + c.toLowerCase(), ['gen', c, '']); });
  numero('Avance: bolsones ya reprocesados en el turno', ['avance', 'Avance', '']);

  pagina('Personal', 'Número de personas por frente.');
  L['Frentes'].forEach(function (c) {
    form.addSectionHeaderItem().setTitle(c);
    ROLES.forEach(function (p) { numero(c + ' - ' + p.toLowerCase(), ['personal', c, p]); });
  });

  pagina('Orden y limpieza y observaciones');
  guardar(form.addCheckboxItem().setTitle('Frentes donde se realizó orden y limpieza').setChoiceValues(L['Frentes de limpieza']), 'orden');
  guardar(form.addParagraphTextItem().setTitle('Observaciones')
    .setHelpText('Paradas, demoras o incidentes. Si no hubo movimiento, indícalo aquí.'), 'obs');

  props.setProperty('FORM_MAPA', JSON.stringify(mapa));
  if (!props.getProperty('FORM_DESDE')) props.setProperty('FORM_DESDE', String(Date.now()));
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'procesarRespuestas'; })) {
    ScriptApp.newTrigger('procesarRespuestas').forForm(form).onFormSubmit().create();
  }
  // Estas opciones dependen de la cuenta y de la política de la empresa; si fallan, se ajustan a mano.
  try { form.setRequireLogin(false); } catch (e) { Logger.log('AVISO: no se pudo quitar el inicio de sesión: ' + e.message); }
  try { if (form.setPublished) form.setPublished(true); } catch (e) { Logger.log('AVISO: publícalo desde el formulario: ' + e.message); }
  Logger.log('FORMULARIO LISTO\nPara quien registra: ' + form.getPublishedUrl() + '\nPara editarlo (solo tú): ' + form.getEditUrl());
}

/**
 * Se ejecuta con cada envío del formulario. Revisa todas las respuestas recientes, no solo la última,
 * por si Google no avisó de alguna. Las ya procesadas se saltan. También se puede ejecutar a mano.
 */
function procesarRespuestas() {
  const props = PropertiesService.getScriptProperties();
  const cfg = config_(), mapa = JSON.parse(props.getProperty('FORM_MAPA'));
  const desde = Math.max(Number(props.getProperty('FORM_DESDE')), Date.now() - cfg.dias * 864e5);
  const ss = libro_();
  const revisar = ss.getSheetByName('Por revisar') || ss.insertSheet('Por revisar');
  encabezar_(revisar, COL_REVISAR);
  const hechos = {};
  leerReportes_().forEach(function (r) { hechos[r.id] = true; });
  revisar.getDataRange().getValues().forEach(function (f) { hechos[f[COL_REVISAR.length - 1]] = true; });

  FormApp.openById(props.getProperty('FORM_ID')).getResponses(new Date(desde)).forEach(function (resp) {
    const id = 'f-' + resp.getId().replace(/[^A-Za-z0-9]/g, '').slice(-36);
    if (hechos[id]) return;
    let r = {};
    try {
      r = leerRespuesta_(resp, mapa, id);
      const res = guardar_(r.bruto, r.modo, cfg);
      if (res.estado === 'existe') {
        throw new Error('Ese turno ya tenía reporte de ' + res.por.join(', ') + ' y marcaron que era el primero.');
      }
    } catch (e) {
      if (/está ocupado/.test(e.message)) return; // se recupera con el siguiente envío
      const b = r.bruto || {};
      agregar_(revisar, [[new Date(), seguro_(e.message), b.fecha || '', b.turno || '', seguro_(b.reporta || ''), JSON.stringify(r), id]]);
      avisar_(e.message, b, ss.getUrl());
    }
  });
}

function leerRespuesta_(resp, mapa, id) {
  const b = { id: id, fecha: '', turno: '', reporta: '', obs: '', ubicacion: listas_()['Ubicaciones'][0], sinStock: false, items: [] };
  let modo = '', conteo = '';
  resp.getItemResponses().forEach(function (ir) {
    const k = mapa[ir.getItem().getId()], v = ir.getResponse();
    if (!k || v === null || v === '') return;
    if (Array.isArray(k)) b.items.push({ s: k[0], c: k[1], p: k[2], v: Number(String(v).replace(',', '.')) });
    else if (k === 'turno') b.turno = String(v).charAt(0);
    else if (k === 'modo') modo = MODOS[v] || '';
    else if (k === 'conteo') conteo = String(v);
    else if (k === 'orden') v.forEach(function (c) { b.items.push({ s: 'orden', c: c, p: '', v: 1 }); });
    else b[k] = String(v);
  });
  // Si anotó cantidades, valen las cantidades aunque haya marcado otra cosa.
  const hayStock = b.items.some(function (i) { return i.s === 'stock' && i.v > 0; });
  b.sinStock = !hayStock && conteo === 'Sí, y no había stock';
  // Turno C llenado a las 7 am con la fecha de hoy: corresponde a ayer.
  const enviado = resp.getTimestamp();
  if (INICIO_TURNO[b.turno] && b.fecha === fechaTexto_(enviado) &&
      Date.parse(b.fecha + 'T' + INICIO_TURNO[b.turno] + ':00-05:00') > enviado.getTime()) {
    b.fecha = fechaTexto_(new Date(enviado.getTime() - 864e5));
    b.obs = (b.obs + ' [Fecha ajustada al día en que empezó el turno]').trim();
  }
  return { bruto: b, modo: modo };
}

/** El operador ya vio "Reporte recibido", así que el rechazo se avisa por correo al dueño del script. */
function avisar_(motivo, b, url) {
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Reporte de big bag por revisar',
      'Un reporte del formulario no se registró.\n\nMotivo: ' + motivo + '\nFecha: ' + (b.fecha || '-') + '\nTurno: ' + (b.turno || '-') +
      '\nReportado por: ' + (b.reporta || '-') + '\n\nLos datos están en la pestaña "Por revisar": ' + url);
  } catch (e) { console.error('No se pudo enviar el aviso: ' + e); }
}

/* ---------- Validación ---------- */

function validarPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fallos = Number(cache.get('fallos') || 0);
  if (fallos >= 30) throw new Error('Demasiados intentos fallidos. Espera 10 minutos.');
  const cfg = config_();
  if (!cfg.pin || String(pin || '').trim() !== cfg.pin) {
    cache.put('fallos', String(fallos + 1), 600);
    throw new Error('PIN incorrecto.');
  }
  return cfg;
}

function validar_(b, cfg) {
  if (!b || typeof b !== 'object') throw new Error('Reporte vacío.');
  const d = {
    id: String(b.id || ''), fecha: String(b.fecha || ''), turno: String(b.turno || ''),
    reporta: String(b.reporta || '').trim().slice(0, 80), obs: String(b.obs || '').trim().slice(0, 500),
    ubicacion: '', items: [], pesos: cfg.pesos, conteo: b.sinStock === true
  };
  if (!/^[A-Za-z0-9-]{8,40}$/.test(d.id)) throw new Error('Identificador de envío inválido. Recarga la página.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.fecha) || fechaTexto_(aFecha_(d.fecha)) !== d.fecha) throw new Error('Fecha inválida.');
  if (d.fecha > fechaTexto_(new Date())) throw new Error('La fecha no puede ser futura.');
  if (d.fecha < fechaTexto_(new Date(Date.now() - cfg.dias * 864e5))) {
    throw new Error('Solo se pueden reportar los últimos ' + cfg.dias + ' días.');
  }
  if (TURNOS.indexOf(d.turno) < 0) throw new Error('Selecciona el turno.');
  if (Date.parse(d.fecha + 'T' + INICIO_TURNO[d.turno] + ':00-05:00') > Date.now()) {
    throw new Error('El turno ' + d.turno + ' de esa fecha todavía no empieza. Revisa la fecha.');
  }
  if (d.reporta.length < 3) throw new Error('Escribe el nombre de quien reporta.');

  const L = listas_();
  const conceptos = { granel: L['Mangas'], bigbag: L['Cementos'], stock: L['Cementos'], personal: L['Frentes'],
    gen: L['Causas de reproceso'], avance: ['Avance'], orden: L['Frentes de limpieza'] };
  const subtipos = { bigbag: BOLSONES, stock: BOLSONES, personal: ROLES };
  const vistos = {};
  (Array.isArray(b.items) ? b.items : []).forEach(function (i) {
    const s = String(i.s), c = String(i.c), p = String(i.p || ''), v = Number(i.v);
    const sec = Object.prototype.hasOwnProperty.call(SECCIONES, s) ? SECCIONES[s] : null;
    if (!sec || conceptos[s].indexOf(c) < 0 || (subtipos[s] || ['']).indexOf(p) < 0) {
      throw new Error('Las opciones del formulario cambiaron. Recarga la página.');
    }
    const clave = [s, c, p].join('|');
    if (vistos[clave]) throw new Error('Dato repetido: ' + c);
    vistos[clave] = true;
    if (!isFinite(v) || v < 0 || v > sec.max || (s !== 'granel' && v % 1 !== 0)) {
      throw new Error('Valor inválido en ' + sec.nombre + ' - ' + c + '.');
    }
    if (v > 0) d.items.push({ s: s, c: c, p: p, v: Math.round(v * 100) / 100 });
  });
  if (d.items.some(function (i) { return i.s === 'stock'; })) {
    if (d.conteo) throw new Error('Marcaste que no había stock, pero hay cantidades en esa sección.');
    d.conteo = true;
    d.ubicacion = String(b.ubicacion || '');
    if (L['Ubicaciones'].indexOf(d.ubicacion) < 0) throw new Error('Selecciona la ubicación del stock.');
  }
  if (!d.items.length && !d.obs && !d.conteo) throw new Error('No hay datos. Si no hubo movimiento, indícalo en Observaciones.');
  return d;
}

/* ---------- Lectura y escritura ---------- */

function libro_() {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SS_ID'));
}

function config_() {
  const m = {};
  libro_().getSheetByName('Config').getDataRange().getValues().forEach(function (f) { m[f[0]] = f[1]; });
  const num = function (v) { return Number(String(v).replace(',', '.')) || 0; };
  return {
    pin: String(m['PIN'] || '').trim(),
    pesos: { '083': num(m['Peso bolsón 083 (TM)']), '161': num(m['Peso bolsón 161 (TM)']) },
    saldo: num(m['Saldo inicial de reproceso']),
    dias: num(m['Días hacia atrás permitidos']) || 7
  };
}

function listas_() {
  const v = libro_().getSheetByName('Listas').getDataRange().getValues();
  const r = {};
  Object.keys(LISTAS).forEach(function (t) {
    const c = v[0].indexOf(t);
    if (c < 0) throw new Error('Falta la columna "' + t + '" en la pestaña Listas.');
    r[t] = v.slice(1).map(function (f) { return String(f[c]).trim(); })
      .filter(function (x, i, a) { return x && a.indexOf(x) === i; });
  });
  return r;
}

function leerReportes_() {
  const v = libro_().getSheetByName('Reportes').getDataRange().getValues();
  const cE = COL_REPORTES.indexOf('Estado'), cD = COL_REPORTES.length - 1;
  const r = [];
  for (let i = 1; i < v.length; i++) {
    if (v[i][cD]) r.push({ fila: i + 1, id: String(v[i][0]), estado: v[i][cE], datos: JSON.parse(v[i][cD]) });
  }
  return r;
}

function reporteVigente_(id) {
  const r = leerReportes_().filter(function (x) { return x.id === String(id) && x.estado === 'VIGENTE'; })[0];
  if (!r) throw new Error('El reporte no existe o fue reemplazado.');
  return r.datos;
}

function leerFotos_() {
  return libro_().getSheetByName('Fotos').getDataRange().getValues().slice(1)
    .filter(function (f) { return f[0]; })
    .map(function (f) { return { id: String(f[0]), reporte: String(f[1]), turno: f[3], frente: String(f[4]), archivo: String(f[7]) }; });
}

function detalle_(d) {
  return d.items.map(function (i) {
    const esBolson = i.s === 'bigbag' || i.s === 'stock';
    const tm = i.s === 'granel' ? i.v : (esBolson && d.pesos[i.p] ? Math.round(i.v * d.pesos[i.p] * 100) / 100 : '');
    return [d.id, aFecha_(d.fecha), d.turno, SECCIONES[i.s].nombre, seguro_(i.c), i.p,
      i.s === 'stock' ? seguro_(d.ubicacion) : '', i.v, SECCIONES[i.s].unidad, tm, seguro_(d.reporta), 'VIGENTE'];
  });
}

function filasDe_(hoja, id) {
  return hoja.getRange(1, 1, hoja.getLastRow(), 1).createTextFinder(id).matchEntireCell(true).findAll();
}

function anularDetalle_(ss, id) {
  filasDe_(ss.getSheetByName('Registro'), id).forEach(function (c) {
    c.offset(0, COL_REGISTRO.length - 1).setValue('ANULADO');
  });
}

function agregar_(hoja, filas) {
  const inicio = hoja.getLastRow() + 1;
  asegurarFilas_(hoja, inicio + filas.length);
  hoja.getRange(inicio, 1, filas.length, filas[0].length).setValues(filas);
}

function asegurarFilas_(hoja, necesarias) {
  const max = hoja.getMaxRows();
  if (necesarias > max) hoja.insertRowsAfter(max, necesarias - max + 500);
}

function totales_(d) {
  const t = { granel: 0, bb: { '083': 0, '161': 0 }, st: { '083': 0, '161': 0 }, gen: 0, avance: 0, personal: 0, orden: 0 };
  d.items.forEach(function (i) {
    if (i.s === 'bigbag') t.bb[i.p] += i.v;
    else if (i.s === 'stock') t.st[i.p] += i.v;
    else t[i.s] = Math.round((t[i.s] + i.v) * 100) / 100;
  });
  return t;
}

/**
 * El stock es un conteo, no un flujo: no se suma entre turnos ni entre envíos.
 * Devuelve el reporte con el último conteo del turno o, sin turno, el último del día (C, B, A). null = sin conteo.
 */
function conteoStock_(datos, turno) {
  if (!turno) return conteoStock_(datos, 'C') || conteoStock_(datos, 'B') || conteoStock_(datos, 'A');
  return datos.filter(function (d) {
    return d.turno === turno && (d.conteo || d.items.some(function (i) { return i.s === 'stock'; }));
  }).pop() || null;
}

/** Datos vigentes agrupados por fecha + turno. */
function agruparTurnos_(reportes) {
  const g = {};
  reportes.forEach(function (r) {
    if (r.estado !== 'VIGENTE') return;
    const k = r.datos.fecha + r.datos.turno;
    (g[k] = g[k] || []).push(r.datos);
  });
  return g;
}

/**
 * Despacho = stock al iniciar + producción - reproceso generado - stock que recibe el turno siguiente.
 * Solo en total de bolsones: el reproceso no se reporta por tipo de bolsón.
 */
function despacho_(grupos, fecha, turno) {
  const datos = grupos[fecha + turno];
  if (!datos) return { valor: '', recibe: '', estado: 'Sin reporte' };
  const sig = turno === 'C' ? { f: fechaTexto_(new Date(aFecha_(fecha).getTime() + 864e5)), t: 'A' }
    : { f: fecha, t: TURNOS[TURNOS.indexOf(turno) + 1] };
  const siguientes = grupos[sig.f + sig.t];
  const bolsones = function (d) { const st = totales_(d).st; return st['083'] + st['161']; };
  const inicio = conteoStock_(datos, turno), fin = siguientes ? conteoStock_(siguientes, sig.t) : null;
  const recibe = fin ? bolsones(fin) : '';
  if (!inicio) return { valor: '', recibe: recibe, estado: 'Falta conteo del turno ' + turno };
  if (!siguientes) return { valor: '', recibe: '', estado: 'Pendiente del turno ' + sig.t };
  if (!fin) return { valor: '', recibe: '', estado: 'Falta conteo del turno ' + sig.t };
  let v = bolsones(inicio) - recibe;
  datos.forEach(function (d) { const t = totales_(d); v += t.bb['083'] + t.bb['161'] - t.gen; });
  return { valor: v, recibe: recibe, estado: v < 0 ? 'Revisar: sale negativo' : 'Calculado' };
}

/** Despacho del día: solo si los tres turnos se pudieron calcular. */
function despachoDia_(grupos, fecha) {
  const r = TURNOS.map(function (t) { return despacho_(grupos, fecha, t); });
  const faltan = TURNOS.filter(function (t, i) { return r[i].valor === ''; });
  if (faltan.length) return { valor: '', estado: 'Incompleto: turno ' + faltan.join(', ') };
  return { valor: r[0].valor + r[1].valor + r[2].valor,
    estado: r.some(function (x) { return x.valor < 0; }) ? 'Revisar: un turno sale negativo' : 'Calculado' };
}

/** [083, 161, TM] del último conteo; vacíos si nadie contó. */
function filaStock_(datos, turno, pesos) {
  const d = conteoStock_(datos, turno);
  if (!d) return ['', '', ''];
  const st = totales_(d).st;
  return [st['083'], st['161'], tmBigBag_(st['083'], st['161'], pesos)];
}

/** TM de big bag; vacío si falta el peso de un bolsón que sí tuvo despacho. */
function tmBigBag_(n083, n161, pesos) {
  if ((n083 && !pesos['083']) || (n161 && !pesos['161'])) return '';
  return Math.round((n083 * pesos['083'] + n161 * pesos['161']) * 100) / 100;
}

function escribirResumen_(reportes, cfg) {
  const dias = {}, porReporte = {};
  leerFotos_().forEach(function (f) { porReporte[f.reporte] = (porReporte[f.reporte] || 0) + 1; });
  reportes.forEach(function (r) {
    if (r.estado !== 'VIGENTE') return;
    const f = dias[r.datos.fecha] = dias[r.datos.fecha] || { turnos: {}, items: [], datos: [], fotos: 0 };
    f.datos.push(r.datos);
    f.fotos += porReporte[r.id] || 0;
    f.turnos[r.datos.turno] = true;
    f.items = f.items.concat(r.datos.items);
  });
  const grupos = agruparTurnos_(reportes);
  let saldo = cfg.saldo;
  const filas = Object.keys(dias).sort().map(function (k) {
    const t = totales_(dias[k]);
    saldo += t.gen - t.avance;
    const st = filaStock_(dias[k].datos, '', cfg.pesos), desp = despachoDia_(grupos, k);
    return [aFecha_(k), Object.keys(dias[k].turnos).sort().join(', '), t.granel, t.bb['083'], t.bb['161'], st[0], st[1], t.bb['083'] + t.bb['161'], tmBigBag_(t.bb['083'], t.bb['161'], cfg.pesos),
      st[2], t.gen, t.avance, saldo, t.orden, dias[k].fotos, desp.valor, desp.estado];
  });
  reescribir_('Resumen diario', COL_RESUMEN, filas);

  const porTurno = [];
  Object.keys(dias).sort().forEach(function (k) {
    Object.keys(dias[k].turnos).sort().forEach(function (turno) {
      const datos = grupos[k + turno], desp = despacho_(grupos, k, turno);
      const t = totales_({ items: [].concat.apply([], datos.map(function (d) { return d.items; })) });
      porTurno.push([aFecha_(k), turno, seguro_(datos.map(function (d) { return d.reporta; }).join(', ')), t.granel,
        t.bb['083'], t.bb['161'], t.bb['083'] + t.bb['161'], tmBigBag_(t.bb['083'], t.bb['161'], cfg.pesos)]
        .concat(filaStock_(datos, turno, cfg.pesos), [t.gen, desp.recibe, desp.valor, desp.estado]));
    });
  });
  reescribir_('Por turno', COL_TURNOS, porTurno);
}

/** Reemplaza el contenido de una pestaña calculada; la crea si falta. */
function reescribir_(nombre, titulos, filas) {
  const ss = libro_();
  const hoja = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  encabezar_(hoja, titulos);
  if (hoja.getLastRow() > 1) hoja.getRange(2, 1, hoja.getLastRow() - 1, titulos.length).clearContent();
  asegurarFilas_(hoja, filas.length + 2);
  if (!filas.length) return;
  hoja.getRange(2, 1, filas.length, 1).setNumberFormat('dd/mm/yyyy');
  hoja.getRange(2, 1, filas.length, titulos.length).setValues(filas);
}

/* ---------- PDF diario ---------- */

function subcarpeta_(padre, nombre) {
  const it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}
function carpetaMes_(fecha) {
  return subcarpeta_(DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('CARPETA_ID')), fecha.slice(0, 7));
}

/** Un PDF por fecha con los tres turnos; cada envío nuevo lo reemplaza. */
function crearPdf_(fecha, reportes, cfg) {
  const nombre = 'Reporte_' + fecha + '.pdf';
  const carpeta = carpetaMes_(fecha);
  const delDia = reportes.filter(function (r) { return r.estado === 'VIGENTE' && r.datos.fecha === fecha; });
  const viejos = [];
  const it = carpeta.getFilesByName(nombre);
  while (it.hasNext()) viejos.push(it.next());
  if (delDia.length) {
    const html = htmlPdf_(fecha, delDia.map(function (r) { return r.datos; }), cfg, agruparTurnos_(reportes));
    carpeta.createFile(Utilities.newBlob(html, 'text/html', 'r.html').getAs('application/pdf').setName(nombre));
  }
  viejos.forEach(function (f) { f.setTrashed(true); });
}

function htmlPdf_(fecha, datos, cfg, grupos) {
  const L = listas_();
  const suma = function (s, c, p, turno) {
    let n = 0;
    (s === 'stock' ? [].concat(conteoStock_(datos, turno) || []) : datos).forEach(function (d) {
      if (turno && d.turno !== turno) return;
      d.items.forEach(function (i) {
        if (i.s === s && (c === null || i.c === c) && (p === null || i.p === p)) n += i.v;
      });
    });
    return Math.round(n * 100) / 100;
  };
  // Lista vigente más cualquier concepto que ya se retiró pero aparece en los datos.
  const conceptos = function (s, lista) {
    const r = lista.slice();
    datos.forEach(function (d) { d.items.forEach(function (i) { if (i.s === s && r.indexOf(i.c) < 0) r.push(i.c); }); });
    return r;
  };
  const n = function (v) { return v ? String(v) : '-'; };
  const th = function (a, cs) { return '<th' + (cs ? ' colspan="' + cs + '"' : '') + '>' + a + '</th>'; };
  const fila = function (nombre, vals, total) {
    return '<tr' + (total ? ' class="t"' : '') + '><td class="n">' + esc_(nombre) + '</td>' +
      vals.map(function (v) { return '<td>' + n(v) + '</td>'; }).join('') + '</tr>';
  };
  const simple = function (titulo, s, lista) {
    const vals = function (c) { return TURNOS.concat(['']).map(function (t) { return suma(s, c, null, t); }); };
    return '<h2>' + titulo + '</h2><table class="g"><tr><th class="n">Concepto</th>' +
      TURNOS.map(function (t) { return th('Turno ' + t); }).join('') + th('Total') + '</tr>' +
      conceptos(s, lista).map(function (c) { return fila(c, vals(c)); }).join('') +
      (s === 'avance' ? '' : fila('Total', vals(null), true)) + '</table>';
  };
  const doble = function (titulo, s, lista, subs, abrev) {
    const vals = function (c) {
      const r = [];
      TURNOS.concat(['']).forEach(function (t) { subs.forEach(function (p) { r.push(suma(s, c, p, t)); }); });
      return r;
    };
    return '<h2>' + titulo + '</h2><table class="g"><tr><th class="n" rowspan="2">Concepto</th>' +
      TURNOS.map(function (t) { return th('Turno ' + t, subs.length); }).join('') + th(s === 'stock' ? 'Último conteo' : 'Total', subs.length) + '</tr><tr>' +
      TURNOS.concat(['']).map(function () { return abrev.map(function (a) { return th(a); }).join(''); }).join('') + '</tr>' +
      conceptos(s, lista).map(function (c) { return fila(c, vals(c)); }).join('') + fila('Total', vals(null), true) + '</table>';
  };
  const n083 = suma('bigbag', null, '083');
  const n161 = suma('bigbag', null, '161');
  const tm = tmBigBag_(n083, n161, cfg.pesos);
  const conteo = conteoStock_(datos, '');
  const kpi = function (t, v) { return '<td class="k"><b>' + v + '</b><br>' + t + '</td>'; };
  const ubic = datos.map(function (d) { return d.ubicacion; })
    .filter(function (u, i, a) { return u && a.indexOf(u) === i; }).join(', ');
  const fotos = leerFotos_().filter(function (f) { return datos.some(function (d) { return d.id === f.reporte; }); });
  const limpieza = conceptos('orden', L['Frentes de limpieza']).map(function (c) {
    return '<tr><td class="n">' + esc_(c) + '</td>' + TURNOS.map(function (t) {
      const k = fotos.filter(function (f) { return f.frente === c && f.turno === t; }).length;
      return '<td>' + (suma('orden', c, null, t) ? 'Sí' + (k ? ' (' + k + (k > 1 ? ' fotos)' : ' foto)') : '') : '-') + '</td>';
    }).join('') + '</tr>';
  }).join('');
  const faltan = TURNOS.filter(function (t) { return !datos.some(function (d) { return d.turno === t; }); });

  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    '@page{size:A4;margin:9mm}body{font-family:Arial,sans-serif;font-size:8pt;color:#2f2d30;margin:0}' +
    'table{width:100%;border-collapse:collapse}h1{font-size:13pt;margin:4px 0 2px}p{margin:3px 0 5px}' +
    'h2{font-size:10pt;margin:5px 0 1px;page-break-after:avoid}table.g th{color:#2f2d30;border-bottom:2px solid #2f2d30;font-size:7.5pt;padding:2px}' +
    'table.g td{border-bottom:1px solid #d9d9dc;text-align:center;padding:1px 2px}' +
    'table.g .n{text-align:left;width:24%}tr.t td{font-weight:bold;background:#f1f1f3}' +
    '.k{border:1px solid #d9d9dc;text-align:center;padding:4px;font-size:7.5pt;width:16%}.k b{font-size:13pt}' +
    '</style></head><body><table><tr><td><img src="' + LOGO_PACASMAYO + '" width="150"></td>' +
    '<td style="text-align:right"><img src="' + LOGO_MANPOWER + '" width="64"></td></tr></table>' +
    '<h1>Reporte diario de despachos y reprocesos</h1><p>Fecha: <b>' + fecha.split('-').reverse().join('/') + '</b>' +
    (faltan.length ? ' &nbsp; Turnos sin reporte: <b>' + faltan.join(', ') + '</b>' : '') + '</p>' +
    '<table><tr>' + kpi('TM granel / bombona', suma('granel', null, null)) + kpi('Big bags producidos', n083 + n161) +
    kpi('TM en big bag (aprox.)', tm === '' ? 'Falta peso' : tm) +
    kpi('Big bags en stock APT', conteo ? suma('stock', null, null) : 'Sin conteo') + kpi('Reproceso generado', suma('gen', null, null)) +
    kpi('Reproceso avanzado', suma('avance', null, null)) + '</tr></table>' +
    simple('Granel / Bombona (TM)', 'granel', L['Mangas']) +
    doble('Producción Big Bag (bolsones)', 'bigbag', L['Cementos'], BOLSONES, BOLSONES) +
    doble('Stock Big Bag al iniciar el turno (bolsones)' + (ubic ? ' - Ubicación: ' + esc_(ubic) : '') +
      (conteo ? ' - Último conteo: turno ' + conteo.turno : ' - Sin conteo'), 'stock', L['Cementos'], BOLSONES, BOLSONES) +
    '<h2>Despacho Big Bag calculado (bolsones)</h2><table class="g"><tr><th class="n">Stock inicial + producción - reproceso - stock siguiente</th>' +
    TURNOS.map(function (t) { return th('Turno ' + t); }).join('') + th('Total') + '</tr><tr class="t"><td class="n">Despacho</td>' +
    TURNOS.map(function (t) { return celdaDespacho_(despacho_(grupos, fecha, t)); }).join('') + celdaDespacho_(despachoDia_(grupos, fecha)) + '</tr></table>' +
    simple('Generación de reprocesos (bolsones)', 'gen', L['Causas de reproceso']) +
    simple('Avance de reproceso (bolsones)', 'avance', ['Avance']) +
    doble('Personal', 'personal', L['Frentes'], ROLES, ['Oper.', 'Ayud.', 'Ay. bomb.']) +
    '<h2>Orden y limpieza</h2><table class="g"><tr><th class="n">Frente</th>' +
    TURNOS.map(function (t) { return th('Turno ' + t); }).join('') + '</tr>' + limpieza + '</table>' +
    '<h2>Reportado por</h2><table class="g">' + datos.slice().sort(function (a, b) { return a.turno < b.turno ? -1 : 1; })
      .map(function (d) {
        return '<tr><td style="width:12%">Turno ' + d.turno + '</td><td class="n">' + esc_(d.reporta) +
          '</td><td style="text-align:left">' + (esc_(d.obs) || '-') + '</td></tr>';
      }).join('') + '</table>' + htmlFotos_(fotos) + '</body></html>';
}

function celdaDespacho_(d) {
  return '<td>' + (d.valor === '' ? d.estado : d.valor + (d.estado === 'Calculado' ? '' : ' (revisar)')) + '</td>';
}

/** Fotos en filas de tres, Se limita a 36 para no exceder lo que Google convierte a PDF. */
function htmlFotos_(fotos) {
  const celdas = [];
  fotos.slice().sort(function (a, b) { return (a.turno + a.frente) < (b.turno + b.frente) ? -1 : 1; }).slice(0, 36).forEach(function (f) {
    try {
      const b64 = Utilities.base64Encode(DriveApp.getFileById(f.archivo).getBlob().getBytes());
      celdas.push('<td style="width:33%;text-align:center;vertical-align:top;padding:4px"><img src="data:image/jpeg;base64,' + b64 +
        '" style="max-width:215px;max-height:215px"><br>Turno ' + f.turno + ' - ' + esc_(f.frente) + '</td>');
    } catch (e) { console.error('No se pudo leer la foto ' + f.id + ': ' + e); }
  });
  if (!celdas.length) return '';
  let filas = '';
  for (let i = 0; i < celdas.length; i += 3) {
    filas += '<tr style="page-break-inside:avoid">' + celdas.slice(i, i + 3).join('') + '<td></td>'.repeat(Math.max(0, i + 3 - celdas.length)) + '</tr>';
  }
  return '<h2>Fotos de orden y limpieza</h2><table>' + filas + '</table>' +
    (fotos.length > 36 ? '<p>Hay más fotos en la carpeta de Drive.</p>' : '');
}

/* ---------- Utilitarios ---------- */

function aFecha_(s) { return Utilities.parseDate(s, TZ, 'yyyy-MM-dd'); }
function fechaTexto_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
/** Evita que un texto escrito por el usuario se ejecute como fórmula en la hoja. */
function seguro_(s) { return /^[=+\-@']/.test(s) ? "'" + s : s; }
function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function encabezar_(hoja, titulos) {
  hoja.getRange(1, 1, 1, titulos.length).setValues([titulos])
    .setFontWeight('bold').setBackground('#383639').setFontColor('#ffffff');
  hoja.setFrozenRows(1);
}

/* ---------- Generado por construir.js: logos y página ---------- */
// Logos incrustados: los usan la página y el PDF.
const LOGO_PACASMAYO = 'data:image/png;base64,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';
const LOGO_MANPOWER = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAIAAAABsCAIAAAAt2i1lAAA0KklEQVR42u29WZBlx3km9uVy1rvfquraq7q6em/0CqDRABoAAYKgSIJahxTFEUeUhpZjxmNHzIvtsV/0NLZi7Ajb45AXjT0akxqNqBC1UBIpACR2EEADve/Vte/L3e/ZMk9m+qG6uquABgGCJEiR/Uc9VFSdrJvn/zL/5fv/zCLGGNyVn5zQuyq4C8BdAO7KDysaUB9uJP95U5UEKMC26I4CgNSAgsUBBSlhee/9NwRgAwIIgRiVWXR0Am2gA9j2g6qU/Lw5YQPoLQAA7QSXr8699dbFK+fbMhras2P3PYeL9z+JorX++xBoAd1b/kaA1hhmrzdnJpqT4xmb5wY6+eg+jDwANgIwwADqXWDod5sccjcKWvyTv/zOn/15c3U1k3NhkdSm1PUOH33w2Kc+jX0jABJAAtmbj6dAiOql2sXvLVy/FK/MZ5URcYisZfUMbDvwePn4x4GBDXXzuybofeTN//0Pp06daa9Uyo5fyuaFEo0kUiJ49ZvfmJ+f+uy/+R9BmQ04t0fESKZrbzy7MndZrC04aTLaNxyFbDWs1xYmxiPCbTd/5JNA+QP6159vJzy78Maz3xWV2mCxvM31dT1I1hp2lOaV7nWsYGYcl64AIFuMTxtX3l66/JrTnOlgTS+t6HAxqc12ebqDRrQ6uXj5TSxfBz6oXfm5BmDmzbc6/GwGTDbaYaVuS70tV8hTO6k2C9AFRr73/PNbR6RQVTF2Nq1M5k2jwxFlJ1VhFUnDtJY7HdnjStpcCJamgfhuFPR+EianX/ueareZIflshqdapUqHiedYuc7u6vIk5WxuYvqd8c/yXGtposSSrImpSDNZF6nxyplWbTnrMUaJSduiXc8gAry7O+D7AxBMXr/mWlyGYRi0CSGe6xDD0lgqIUr5olImny8CaIlbYxRWFkS7ui3vWojjsAGZRGFLxWHO59BSRy2StKhWMPquCXofeeWrf+xTZqRwHdtxuEyTMAk1BTiTyihm5Tt79hw4jBA5+zYAN777rENBVGLS1LcdKRJGqYKBn5WNpmdbSqnCzp0gHeth0F0AbntPsWX5h2vzcy4hzBgCpYk2BIZAU6QEktJqrFcDuf3AQfibRjWXqU6ZSdcjeE2IgWXAQSxoapjdjtNSVx+87LrnJncBuJ3vAMFm/Z+9sDoz6xDKjVpfqZrqlCElUASCcuFlrY4u7N6+aVCCsXPcJCAGoBqWhpMSlhJujA3FlZWtCSe3Yz9y5VsfetcJ3xZ30/dnX30dQehaDtOaGQ1AE6oBRWAIJKXI5A8/+vimjFlBLU5eeNMyMdFpCsIIVyAgNoGlCUmUVnYmgoeRI2Add8m4O8jtoGS1Mf72mZLt2TK1tOZmXQs3rZABUYTXpRp58kmkaiOnDbA01lqZ4CYm0IYQBcvAhuFEEwMeay6cstO9C/27bmfNdwG4AxUHpGcvNRdXS5ZLpbI1mNJ0a9CiCGgui94MHLbBBq3I8TMZEttKUC2NpgZMgxPCOBiDLYwl7GL3nnvBerZutnd4op9zACwgwJlXXnfBqJCWSLnSzIDom4ogZl1P5MlPf3ojiBFADa3JhevnMkxwxNwYABoMoAClZt0/WJJn/D3HgMx7G3/5bgx+XD7ge+fHJyenJ6YmKbV27dp19MihHT2Z7492I8XV67Mzc7NRIgvF3GBfX1dnebBgv+9nvfDGKzNzs1pr13O/8PSvvc/Ta/Wpy1cKnhdGIYGmjFENZihJKRiLGYk5bdt05AtPoSZQsoEKTB2N1dbCjYIDpmPAaHCAMJNyGAooSiNkYefRPfx91zT78TrhdXBXUvzRV1+6eH1caKJhE7DvjV/9+vPXP/7I8c89ve+93NObc3jjzJVrUzOWm3VzpXCtLS9dyrv42PEjj+3vuGNOqYFXr5558aWXAhnniwWpVLAWvP1v//XBPfsfPH58V7HvTtpvJG+9gXabKBk7RHPmZPOr0/N9PG9rYmesNtSCjvc8/gQAlGygDRAQd/HFlwazFmstEK0SQ0yuS0mRsw0smlRakZ+tsNz99z8BuIDeKBh85ADEQN3gm98euzpZaaWOgm2Yy7inIOpR8/TlWWbzLz+1y3o3IRzhrfOT48tR0+QyTkdK/TZhCgxKnbs21d1RPtp9h019ZvbamUsX6nE7JVBRoGEk0dRiNxZnyRnmn/D6vdJmtCgAihuXLltau7bTpLEEmjLOFgs5kxOtKIpTmrelg/uefCK9qRoCaNTn7LhNlaQwruu2o4QYDZ3KOLaoBU4irTO9w8h0AtYHp+F+9D7AAFNT0bPPPFNvNghhANFaa60459qY6ampF777nfHKO0t3KXD+wvz45FQ7CBm1jKFSKp2CglCDhYWl02fOvLvcFyC9fPnK5NQUpdS2LJmmioBwxi1eqVavXLv6+ltv3uE9a41LZ89zQyzKqAE1iIKQUirSVGilGTGc5kuljr2j7LbTACYum6SujJLMpW5WA56JHR1GSQLNCOdSqcHhUVbsABhu+oaPHAAN2MDFy1frzVY2m7E459zSCqmQjLBcJsO5FQTBlcuX3zGwnuDa+KRlu5lM3nMzWqZxGEEbhzuWxX3Hu3Ht2kr4zo9bbaysrq0aYzK5HOVMa805Y4waY1zXAXBjfDx51ySXTp1prq1xmDQRHMQmjAAiEc2wDdtyC7lI6UPHjmzNoRrR+HkSVaUyijvacgFYJMoQqbSWhknqKuYWt+9CoWujcMB/AgBEQAxcvHg1l88z25UaoJxSaowhhPi+n89mc5ns0sLKOwYuL4tKtW27WdtxKKNawxg4zOGMamE8z202m0kk3jHq7JnzrWbT9z1KaZwkqVaUMq1NolLb8yjna5VK22zFLYxOvfRq3vWZgQja3BCbsqztAhQW41lPcFIX4QNPPYXbVcIIS7PNxTFLtlKjJXcDDTACRCAh5zwmPKGOU9qG7gGgBPAf1Kr/KHfA2IKam1+0Xb9Wa4gkNYYwZjHGiIFJJXQKbTLeFofaAsZnlqSxWkEcxzKVGoDDLMviRCMVIm4HWS+X8d/p0y5evCikdB03VUprzRijlFqWpbUWSZIkCQBGtugiOnd5fny8w/dpmkJpy1CitNGa2Zz5bswwX6uwjI9dIyC3NkBTTV5JgwojIjVaUxaKlFoUOoaOXI+lIMLye0b2wevc8LHsJwOAAp57/iXDbAmayBSUahittdYmVUkqRJokWso9u0Y3W/9GgBtTi5p5QhoplVaAIetpKTWwKYna4WB/f2ZrGHRjcbYdhpxzAFIIx7Zty0pTCYBSKtPUsqzh4eHs5lBE4ewLLxWYS7TRUmVdj+pUJzKOE8q4YKydirpKjj/+yBbyJ1pbHD9rG2FRAmhCiFKpYztQCklscSoMYjtn7T36Adn/HwsA0c3J4tSp8/lilzbE8T3LdSmlqUyTJNEyVamkUJyRnTu6AYT6ZtQUJFhcbWricMdllgPGjDFSCCViSuC7nsVJT3fXO9b/W+fOc9e2LVtIIYTgnBtj2u0gjmOHcZuxjlJ5965dW9a/MhPnLvV2lEUQG6WyfoYbyEQSbZhtCaJjTt1y6dAvfXaT/QmQ1KKlaUYNGKVIOdUw0nI4NKQECJTRMc9jYM9Nd/0TAcADUuCb3zybyZWXV6r5coch1LKtWq3muJbrcM6IUWkchscO3lNyAIBRAMgCf/P3p+Bk45TYjteOQtfzfN+nACNUi1gmEQUeuH//5iC0CTM7N2dZllCSEGLbtjGGUpp1PYdxo3Q+m1tbWXnw8InNk2w++9084/WVlY5C3hhTra7ZzFJJkstlAxHZ+exSs9Yx3I/hXii1QT+g/crfkWDZtu0oSTKug7iZYapVr4G61sCwEFKBDR88Ad773vTDjx8AA0TA1MyiMowyq9lqayCOk0KpmMlkAK1E6FhwOB579GG6iaedE0gUUurAdhOtjTFKpalMqTEWJ4zApsh5Vi6zxaxOL87Vw5Ym0OvcGdlS93Adp1at7RzZQbfG4+MXLie1JhIppSCccMYoSN7PSimjRAZasnxu55GDAMA5YAADvWgaiz5JYKg23Ia2jSRp5Lt2qLkRzNiZRFve9n2A88G45x8DAAYwwNwSJqcWlGbc9hrtEJQHUUgphIxNKijAGUrF7MER69anGuDajWYoVQpqmCPT1FBtjFJKEmoYFNOKEbNjeCi3dY5Xrl9N0lS/S/XrTI7NuAjCYwcOZja/Wj28cf6ijiJqdCJizpimRkrheR4AqXVTJsWB7v0PHt/k0QQmL4jaYoZzAMoQG8o1CU9jy3bilLWUE8Gzir3oOwDkPrQC6Q8f/FDg7TMTYahEapjlG1DCKDiN46DZqDGOQikDLe49eohsSslbwPjUtEghwVJAGcK5xRijTFsc0KmUMTPpfccOsE2fNR3UbkxN2p5lyDtVTwwooBKxrVg+Orx3Mz2yfOpMVG9mHY9zKxGC2pQyGseJ1ooxZntOS0RD+3djdORWxApUk+vnw0bFthgFmFFECQvaNgpKGWYncOvSGTzwAND1wyiQftiQR92KZACcevuCny0JCcYsL5MxhGR8XxNDmPY8h1Mj4uATT94bqdv1qdVqurJaUYRKQ0UKwqjtcmZRxgnjRKWJllE244x2rVPIN+d67sLZlbUVZtsa0LhpgujGb4mBiJND+w9sybOBUy+/ahOWdWzKiVCCcM4daz1Ik8pwxxHE7Ni7H5zfxro23Zwd0yKl1IZKbaKJTAgMZ0xHkWW5mmearEyPPfGDcg8/4h3AgGvLmJ1f8P1sqqDAbMs1BBqKW9S2udJydXUll/FHiuCbbPnE5GQrDAi3NEgKYygopSCaGjCCNBW2wwcG+iggN73g9YlrqZHKyDu+BjGwCdsCgIG5MT9x9bpFKIwxxhgCzQi1bcexCSFJIrQhXb19PXtGt7zWxKWkOm9ZrjQcUjpE6SQBARhLhbQY18QuDBxAZs+WtrmPCgB9q+LPgeefP8WZlcQpDDXGSK201kIkjFEDlSSRkNGjj518R4Y+dmMsTVPGGGUWodxopVIpRCJErFIFowu57P692xXgb1ibmWCpUlnL5HzCmdnwwJutEAU6SqXRrsEtPOvLr4oggtJxkmiAOZZUqdSpoURoRRk1BIeOHEZf7+YMIBq/SqOW4+eFZkQLTrSUCQiBMQzEgpGKDh9+GMj/kCuYfthRtwd+79TpXL6jGcaGMg0SJ7ExRlPCLa5TSU3aVcj88id3bCZY1lLMLlcSwwy1KOGcc62YSomMRSoSrUKCqJCzR7q3dN3fuHEjEkmukOMOBzSBJuvl3I3lQAzKucKWdQJMvHWmk1pMqTRVlDNu2VJIESVKpEksLT+XOnzo4AHwTQs5qLVXZpiOXcdWWiltQLnQBuDQFJYjQYXS2Htga6n/I90BN63J85fabqGzEspcsTMWabPZLOZzQRD4Xi6JFNU6w3Bo56C10Zi/Lt945pWQZjPl/qW1MJstiwiOlfecItHG92jWVUZUTp7Yl9lKq7/+5umubdtWG5Uoaadx7FNOpOKgtaBpZ31tiMvdL332c5teTmF8jM+vdTQTIkVTBIlODNEE2mHMszIwVkuhzuzSyYdvu1/ZCF/8DgmDbMYVzWVOUuIVBMn4xZ5IGNiZtbbUXrHYOwgjAB8/HAgfrh5gAWgDGeDU2fOr1VAbD4y7GV9Daa1tywqC2ILyGLGI3L2z37+d3SMCAkkVdVNtUQ6VpjZjSsKyGQEYtIyb2zpyhewW2zo2O280EVpzxkA0o1SnymIsNYZSliqj0rSnb2jrPMWl029bzSCTqsRnsFzL5gTK6NRoQqihzDKWffTkIwCTSC1wQMKyW4uLqt20WcAsmxgOwhSoNlDGhPU2zxQjuJ3HHgRzgRSw3J+IEybAgsaly9eESIwxSRxzzgkxSqSu42qpqCGALpZyBw/uuTXKBq5O18MwZdRLlXFsSyQhZ0alMYhmMISaJImHBwdKhS2s1vXxG8roVErGmUnBGEtSCddWxHDOtZBUmb2ju7ZMsdo8/errSitu2wRwLIcTapSGoQAUBXVsO+M//MTHAPCba9EA1mpljRDjMHhE8TSkos3S0IailGpq8Uw5YT72HQF8QP5ETBAUYAFvvj6eJMLP5QilrVY7TVNjtJTCsS2H25xyGYU7RgaHylvK0leuTgchIcSTKSzbTmSLWWmqE2I0ZcSiYAQ7RobzW1v7JqZuKKRSSkbpTdJNKcpZQgxjTAmZ9zIP7zu8pf44PlOdXXRsy/ZclaZG6VQKJVNucUJ5oo2kZttAH0a2b5S+EoBBhcx3nUzWth1GwYxmKqEqIYQw7rnFbbGdzfbtBM8DzroJin8iACjgtddPEWZ7vk8ZE0oyxizLNsYYaWxiEZlCy/17d/BN2l9JMDtbEYKDZLWihBilIsYkQ6qN5EQzY7qKhcG+0mZy6/z4xHKlYoxRShFCiDaEEA0TQxtGGGPMYLi3/x2TnD570UsNI1BGMs4ZIWkiTao4Y4lRzSQMtN5z6NAtHWgA8BG0t+/bFxMepkikppTaFlsvbEjwespbJFc49hiEdSsApT8REzTfxOz8aiKUEMpQ4jq25zq+63JqSSGMTHUiBno6d4z0ppsczth4vRkaqX0D12iqlAIRBhFlyqSxzYFU7Bju73K2nKcam5pcJ3+UMUQbYqC1BqORVpoRxqhDrQM7d2+Z38zs/IWrecKUlkEc25blcIsaEAMwGqcy1MouZPruPQJlNqbnAAyMefccS/3OmvHrigvLh1vQzA2MHRKvphyrczuGjsMuYaNv1PvInTBS4LU3LklwZXgsJKjDHJ6qlGhDKVVC8JRwah68/95yHhIgQAqkwLXx2dR4hvowtiGplolFU2IEZ8RobRFlVLJzaCiD2w32k7W1qfkpN+snJjbGaK0JITo1jNuBEJbr0lR5lnVsz6b8S6U3Xn8znFt2UkWU0pzJNKXUYgaGUkqZIIQX/eF9+zA0BLqV1sjk4PcMHX10ecxtLUwRqhRBgjjhjslu6+7Z2334JGADmR9JHeXDAJAAAnj7zGXL8mG5UhECrbUJ2iFl1OaMgzjUeJzfe2SPDQBKQXNYqxrzS3Vm5Qx1JTgBVypk1BgTWcxTQjBKtUl7OrxbyyoBGkF7rV4tdJTjICGEmBTEYJ2CTlNhE8YUbHvrVm4Fsxeusijhccpcy3GsRq0O+FprTjkIg81yXR3D+/fCezeL6YMEeOizOVhLbRNF9UALYSzLK7ql4e6HfgG994Zrq35n4ScDQAoIYHoRq9UgUSw1mnFHqFRJY9k2MUYkiQ1iM9PXmRvpgQVQMAltA6feGhOaauqmhmtCCWcWsQgnUCoMGhnHlWH7waOHNsefCfRLr70kKRphU6TKdTyj5LoJMkpt6+qqVus0Ur/xG1/aMst2PHbmwnZqESIUMdSiSSq7c/m1KKCMrjZqme7O1SjofvLRO50cXT8S6fgP/drh+x7HyhQqC6BA7zA6t6/bfb9z5EdVSeQfwv1Kg7PnJ+KEKMood5lt85Rqsx5WgDJuU2Oi4IGjx+2NE80arAHMLa5pcEW4AjVkvYVeUwMCbXHqOpSL9PCBwcIm/7tcXwrTyFCjKdWUEEapJoAhjGpjtJBMqL6ubf2Z8hb2/7nvelLpWLiEWY7VioJMIR/GoeM6qVGZbKaWhP1HDsP37+QELcC6uQPtIga60NdAEoFZ0A5oAVuODGDj4IH9ETlhB2gGeOvMZU1tamWEhiaUsJtAUsosZjkW5zQ6+eAwuZ000IVGurBSE5SnlBqi17/WBxENxg0xqevw4eyW8svYxFgrCGAxxQBKKLv5S8IsY4wJYp6afSO73pGnn37hlbLjqiSRKgFDEIe261QbDVAWhJFmNJDpPQ/c//3LiPom2VgEHYK3E3YfaP5d2v9h5YMDEN36bnIqmp1fY9wHdROhY5HGUmgYxjhjjBACnQ71lzpzN09KrZ+zvXZjNk6ZAdeAolqTmxQO0RSgvuOkItw5PPyOT52YnAhEqDlVBGCUUgpjCCGUM2MIYtVhZ/aNbCIyowjXbqS1RtH1GCNSiTgJKYeC0RQaOjVoiaTc191775HvzyQnQDO9lXRywHsPx2t/6OX/AwAg9E3Cow28deaCTI02dqrAua2UkakkhFBKlVIyimUcPvTAQQDrrlECIXDlygyjniJEU22IMkyam73IlGpGCDilx+8b3ZxZVsXq6tqy1IoyKGhQQgiB0gzEUBADT5HRrt7R7v4txffX3sxRS7YCz/VczxZpYtu20CpXKoExN+MpgsP33Yfuvi0E3J1q3XkOCSjAbFQ+fuTyQQEgG60yM0t6cnLW8XOEcRhquz5jjFHKLU4IRJKkaeo4/IH79m92ahOzanm1JQw3BJoaxQSQgioAxHBqaNgOuzqLQ1nEYnP31ZkklaCQxEiZAtBaK6UYZVppSmmOuwdGdm71UebS22eZUI2VCmXUy+fWV0YkYmpzmUrCWa5Y2HXk0GavtpVif6dDWO+2FZuNwEcPgLXR5HTt6vV2EDHCtTKgfD0xYozajg1AKZXJZkeGh8rZzUE5Ll64ls+VU6k0YKgESRVNb76xoQAFUfv37wmwqScKOHP2NOec2ZYyRmplCIwxqUwppVIZTmjOdg/fe2xzbS6ZmFyamSNSObYdi0RqpaAUlDYmiONUKQ0zvGMEA/3rNI64ZYbMOwxSG6jfcrJivQB3J83IH44P+uA+oLDOu47dmBJChWEcR7GSMk5iKSVALcooNKOmo5zduXNosytTBJMz8129/RocoMQA0AwaJAWMIQB0V8E7uidbb8Hb5BjXak3bcR1uUW2I0sRAK6W0XnczhBDbdd4Rz109d0YEAbXott7utkyqzUYiFdEk5zgQgrqWtO2ePbtRLkMm6/abb+YXt9T66DrT7GE9RYb+Ce6ApoYE6gmuTy0rEN93KYFtcYcwk6iil68srVpIPcesrk185qmh9cbYegoKvH5hOQSdnl2k3DapMYnOMNehNA5DoSLiEcLiLj8tALmMuRUC/R9/+u8zXV1hnNKUuBIFy3VSQJtssZRoU8rnZqbH73/y4S2zXFx49VvPFPPZyIjFsGHlfer5tp9lmqLazGldb7crOun51C/AsmFl8W6Fb3UB616XAjbgvcfRL+tD92T9QAD4FBHw9pnldpBQbjmeyy2axKFtO7lMRgsJYyzOVdJ+4tEH8hu7knM0gKVKS4ILQxj3YKxSoUNJrVPjWDa0BkwYN48e3OkBJUo0UIeeCmsrrXYkDUCJoWy92AYAdP00kQiiHUPDpc7S7Z0WtJbfPudITY3WN6uV6z3olAA52/a5Yxgf3r8Pjg3Lfu9MU+EjlA8KAAMihTdPnVJKaW1SrQzjBjSRCSiJ4timxOiEQz3+6D0GoIAEXGChipmpeQJHaYdyXyjOeVYmSgrj2T4Fo9rkXf/g6OAtU6yhZ2Zmwihcr6FvNJfctNLrP5GBOLL3YK9Vvt1+0gjPvXHa0rA0bAVLwVLKUrCUZhqW52vHNi6/9+GHYfHvm5qyn0YAAkAJTI2P244dS1lvtjVguV4k0kQIA1XIezJq7xjq3V5EBFgAASiwtthYWa1xyzPgWlsgvN5oE9gq1Ywyl9kmFgf37c9sQtoGH7sx5jguY/yW9tfZUE1gABjGDN03uvf2/OIEQs5PTTNDLQ2uYSs4KWylHQVmEBjdIsbK57qPHfloNfwjAmD9/ol6vc4sizJGGAUhQqee74MYzmnGd5KgfuLeQy7ANCyAAwoIwziVhnCHMidRJpMtVqtN1/M4mEmkA5gkOnpPf7Q1sVlZXM64rtYbIeIm97j+fVehY+/QJkImThHKZqXBFZgGV+BacaO5BlcaQD0JW1Rv27Ed/X34abok7AP7AAZKQZhO08TzHT+fIRYNwrbr25QiVXEStVxuDuwa0cCt45BCwfecbMbXWhPOlJKuYxFiHMtyHUuLmOi4q+D35SGSLQD4rqOUklKS99DVztGt7L8BlLEsSxOy+aUINAU0QQs6zXgHThwHoT+ecObHDAAFMh6G+nsJUqUSxgxjhnOSxAFlWidhmrR27xzq3cY3ezej0dVZLJazcVjnzFCi22GtWHSTqJ6xlYXQNsmxA7tsoLA1J923f3/YDmzLWg8O6TthoJ/52GNbYxEXhfzI3r0phaSQDCllKaEppSmDpFBZ19pW7n/sESgBJ/cPDwAJ5ICRkQGLkyhshe06pbJQcGTc8G1qW8q1yH0HDxS3BhdZCx0l5HwmkgZnMWdxbW22mGNxe9nhwuXSpcnhfeV3m4R9u/fKWGQ9f72GtY7Bra87iGuhu3P34XsEpTGjCaehRWKLxZxGjIac6nzOLpVQKEEI4B+gD1jvv/78rzy9Y7BXRQ2OOGMZyHZvZ7a6MkVUcvLBe4/fe2Br4QAASg5OPnx0x3BnszIto5WuEtWiUvBVY3Uy7+nHHj6cdZF5V1FkMFf+5V/8RWLAQaC0bdm+4wbNdnV1bXhg8Ld+80t3apQxo599urxjIM3YS0lYNTLJOknWa3Csapnt7/2Vr/wOAHjZnyoA2O/93u/9AE876Ozsz+WLzVZ9aWkxDGpRqz6wrfDJxx/8xV840n27NipN0gARhLoU8PK82NHturZJw6xH2/UlldR39nc+cuLw4d1dufdorHcL2UKhEMVx0G7XqlVisK2zc9forgP79o10Db5XK86+Rx+lQavSqNv5bKDF+OIsLxce+OSTT33hC2RgED998oPdG7p+ArwJXJ4Kl1br3HY7ysVilvaWkAdiDf/WjlJ1MHudPRcAA5aB6bnQENZq1DIO37W9s/v9wsEQSCCn52YrlbVMNtvb01vMFDMg7xnGKwXG0A4xOTV1Y0wlonewz98+jEIe2Tx+KuXDXNyqN+6FVQAF+J0PBgaAf4teWUdOb7TQ+D++F2o24WfB6U08iAZd72QlP50A0A83hq0r1KDZFu07k4FbLg2xNwb6P1btA8jnwSnCCAAYTWoVgP3Uah93ry7+B7kDACmai6K5+OMpUXzAKfwAJHxVJz9bO8CEMAaEgPyQXOxduWuC/mGaoLtyF4C7ANyVuwDcBeCu3AXgZwoAg7ZB+4MP1mhptO4q8W4ecNcE3ZUPJuJdfYx3AfjopBqpREEDdWHeCcD6j251qm5+4r1EAukGng15V73vI+ttsOn6qQ92mx7nAFoKlJEEOD9eSaXsLBXSJCwOved/ITDAQl3OL6+JVAM4cqBfG1QjU/bIXUXfUSKg3U4XV5aMJsWOcj7r3aphcQAegwJqCZ75+5fGxsaGhwY6y9nSrz7dk7uzgaoLvPr66bPnrwZRbHHe2/NPt3WA467239NUNJrRxNT0ytJaotLedu+eXaO32iM5gGTdEhEsLK5FsVpZrYVhKwhj5O5cvAoiPT45Mz4xQ5mdiPVtgLux1HuJBaTatFsRtTlNjJRpNsO3+IBWqBIga6PQ2c3sbDsyS6uNepCsRXfoIJttyXpLVmtRrHmu1JkvlrMZIEX6UbmBwCD4h4B2y6BlMLXW1EAcxUqLQi6T830YvbmEQiPUPT9SQAxEUhAnP7zzYJiyP/vLv3M8Wt3aqj0bJv0560+/8eyFy/P3n3yiFide1kpC5BjyFmZazQUVyQ2rtz60CawBk4kEoMxSozUeoZ0A00AALCeiBazJFEBFqwawpAGgWr/5L+wqIVpADWgAlQALbYQEawa1jfaqtfZcG2sKwdWFiwA0sCgwXkMNWAXmFBrAVLC2/vBypGtAFVgKFQAja9BNAAttmQDz8n2yyoZETZrFIA2A2ZZc0wiBsUq0OXdtASEw1oQh0ATFzvxyZPp7y5965AGipGfj48cPbu5e4xSKwgBCwTYECrjvxEPzC5PLq5V6hOLWaxBc35mQqDfau/Ye2NY/6IxfX1yedm0YAeLAz2U5aANoNcTKfKVeqUZhe/v+fbmBPLPXmwxt14GD7LeuLSrmPr2zVNf2lRvLKysLjMaZfGfv6K6cgyak3GjLNQyVNrqzmKs2m4vRfDU8P7/45CceIhaIQtGDl82FsiG5GezbD6ABTEw0q/V6rpCtt1c7usuHh7ps92YXO3Xo5Zm2MWbfcA5A0Gxly2UAsSLnlxORyPuG3tm2dWNqeblSffjefXUJDbgWuXR9mVBWb7aNJjv3jvpZb8utLvMVQV0Friyn6GFxob08Pd5Tzh/ZM/Lo8WPvBpVvtGxQBhCDsNU+sNdSn/3Uf/rav3v9jTNPPnpU09vJgg+8cHq6urby2V/6tW3b+956w5O27zgIY2QcCIE3rpx/4ZnnVpdqYQW+k+eM0O+cVdmOB48f++JTO3xadmxcmaz/6X989v6HHjttl55/5tuzs3P16nIub+JU94w8cPKRB586kM+XdwD45je/+/VnXv+FX/6l/h7/j/7ff2fa2LH70JsTU9cuXnto75EjB4b3HyoXWKFlJNKMa9HXLian3jhXb9ZOX3zZz7Hunq7FxZXB/n2f/YUn+w51AVheib761T9pt9v/4itf6hjtzHbcPEr1+punvv3Ca67rel/+4rHBEgCpEad49dXL3/72s/l8/sD+fZ6HxWX86TMvnz53tlJrcG7n83nLfXlkx8iXvvBY3gOAALhxY+I7r5566lNPA71//7evnHnjVY+qJ06eOLLnzofrOQwBuXUHHPFct97Akye6v/4f6YsvvvDxjx1dbqN3Y1ko4MzpC1HSOnyoX3IoqR3uhSE6SgAwPb343DOvTE9M7Rgcfewzn8zY+SiK37x87W9fPRtH8QMjXaP9OT+LWj2oVNtXLl8//9Jzlo4fOH7C97nFw9feOPfaq2/PzS53/+efOTLUASBOrWakX3rlzbWV6x2++4lPf2JgcHRg78Jrr5999tlX5qZn7NyJe3Z2W7zEKbtyA3/ytb9bWljxsuTJJx498fDBa1evvdo63ViN/6//7f9j//TpA8f2dGzz8oXy/MLKymojGe10NpzKwvJardH0hFxYWlkHoBWhnMF3Xnil2mw9/uQnqYvlKr7+538zv7Tsuu6v/soTI6M7zp8/f+b0uRtXr/3hHy7/F7/zuY4soYAQZmJ8ZnZmvrJaO/3WW5yQwb6+oYGB9zJr3CFFB6iu71CDbV3b5mfaO/qyQ0NDM5OXKmuilLGbCfIOAMxVMT0521nK93Rivo6oHRlh4o37ip555qVr1+c+9fjHv/jrv9TBEBhojd337ohcd3ZyfGlt7uCefQByebd/oDw1c6XXl7/5Tz5/Yt/NjsEdo0f437597dq1q9fmBno6CjasTGd37+hqpbJnz/7f+tyv7u3NALgH3SeOH/2TP3r27Lkz/W/l8uViZ9lpBXj15bPLi5VyR+m//m8/39cNBdy/vfeh+x75xte/d65+/u+eebF3ZLS3h9977MT83MrY+PRjx0ejBGma2jk+NT1fKnalqTh/8crH7t+jJFoiYRlnavF6T0/PI0/uJQTPvvzCqfMvDw8P/+t/9c8lMLMm/9mvP/Dm8d1/8Ad/MD6x+PaZM489cqwagjvZHTt3nTt3HsqcfPjRxx+6L2eR7jz9QFwQNSxstyjDSgOPPXrSsZ1vfevvXQ9pCgC1CBfOzcSROnpoLweSNpJIWJbvbHSWu3bx5MNPPvLIYx7DfEtFAh5DRxkd5S5CrTi8GScR8CCIRSy+9I//8Yl9g1WhGxLtBAPd3s7tezw/LxUVCm2BlWo4t1K1/dxv/faXdvdmVhdTKJgUA1343Bc/wTycuXhpdqFCganp8K3Tb/cNdP5X//Lz+Twk0E5aAHo72W/+xskd2wfmFis3ppZWEuRzpTCM3jx1emE5zXqQhM/MhxNTcyMjI/l84ez5i40IhsMvOK+fnuCO5+cKicJKAy+9/PLA0NB/96/++XwLMTDUaY3XzZGR0r/5/f8+TeWLL7+6VFXMQiZblEIvLCzvP3Dgk0890NPBvo/2bwNAN26erVdruYzvcBy7d7hULr355qnlRWQzAJBInD5zOevnTj70gNaQAjaztDK3WjW/+Juf+mdffmL3YLHSEK7DOhwI4MYNrKwESnpBaK8tAUC+UGhUje92Hdzfo4CgmXgWLAoCNFv1peXVdhBRG76NQte2nXv3D2zfThhSoKuLgyHP0WzJoX7sPzq01qxPz62FGnOLK7Gs9Qw6A4Po8JAHepwcAA8gwMmTh0SqLlwZIwT33OPv23uAwL58baqukGhcuT5VKpa/9KXPPP3005lMfrXSbgskKU69Nd7Vs+/jT/16lmNhIaqtaYd3lQGRYG0NHOCUVAVEjI7S4MpKq9GMMhZcL9NqR4V86Tc+/0jOwdz8+9D7fIOVBggokM240Cmnts+wrasrbAXjEzN9PUMNiURhenq2o7N0cDhfTwCpfNdqNpvrfHY9QoeHJjA11UDSOn360vJqfeLGTGqXAtrJmc94xs2g2UCtAs/L9Az0pBIzq9Fgn8cBWJAEpVK+u3dbtphNBGoM7TC4dPXql3/7i76PCLA3kPZchMDhY/tuTEzOzi+tVg7Fsezt7yqWHUNQU4HDYIPa8AB0l1Aoul29/TPzKyJBl42OYmnOcabnl1Ky08vh6thEq9XO2bAoa7das4ur2/qyjKCyFlZXg6GBfD3CxQs3cvltYZD+7n/z/wwMDLRaLQqTJMLirLOzq14LKCGxVNPLqFTrneWuZrPJgWYbI/3ZD0pHRyEYgRIRQWpbqAd48hNPRFH0xhtv15swDH/2l3/tZTL/6Fd++dLkQtFBR5ERqGI+H4QAEMl0fBFf++q5//l/+l++9rWvvv76y5OT13fu3v7EEyeL5UKYtAk3yiCXA7PhuLTdrmmDrm3eraTQYlA6piytt6q2C8sGt3mzXXNzrtSINh2s6LSsMAxKpZIQ0vW8zg7Mz88TQlzXMQY28yIR2RsXiYUCHeUuyq0wjjtzaAR44pHjrUZ9bHxSKAiFq2Pje3bulALD/Z2c0FOnz8cJ5hYQheH2ke35PDwPQgillBBCpun09PRapbK2uhbHURTF4+M3tNZhLKqV+q5upEm6sLBw8NCBSh2WBfF+V0zcfH2bQBBIEROotdV5MbJrOAPe1+04zvzComVDEVy7NqbMtuFhviPXB2B5cTFsriWa2DZCwM/y//vf/lWrHQz29z3x6H33HT+qDHI22kCd+JcuRK6vFcFKDRqJ62nGYwpk+ZYC2+rKfLW6CtOtNTRBJuceuGdPtbqaJAOZrT3prVrabkjP8YJW06Lo7+19/ZVXd47sUBKpIV1O562wTaZYXG1eH58Y2TVKgJ4MqMFg77YgSZIUYYRWK+i5Z9+AjcBGIZOdmZ7VQKMWKBPsv+cBy0KcoGtb3nXNjtHB3/3Kx5VBIqAEGIfnwQVsgAETVSw2kcv6WslGrdpVhA2Q9wPg5g4QAhaHY7FC3stlXEJNABCGI0eOGEKm58zyKoJEDW7vSzbaLAsZp1z2Bwa7KYcBzpydmpmbdmzrv/wX/9kTDx8tWei0oYHIYLU5Ob1wYa0+Uc6huwOW2w7ixXY8b9lpglo7ml6PwhwGx2E920p9PV02Q6NuwlatUatOjo8BoOw2AgFwT3/hr77+3aGegYHejihCNuPt333f5LUWBTyHTNeiieoqgFBhbQ3nz80MDo8eOXqwUkE7gRG4Z99ODVWrY2kpLJfL+3fvrCRoNHFg725CGKGYm7tqsebhewZgIBIMDPhBOF+pjccKGnAcZHPIeaDAWojL8+HYkpISjCOb8XK+By0toFbTWf4BAYiQtZDL+EGrblmKc53AFGw8/vjHjCF/+vU//09/9hftKH7woXtvHXSgRCSisbQ0HcRohZicns8XcwPbe/tyqDb0zFoDAAPWVsJqpW40uXU3njFGiEjGwhhAGZlomdw0L5xb7aBZWV2p11pQIu/7nGJ1aXlmZs6m9BYfEKZ4+xIcZOYmJu89vNekePDE0MrSihTslRdls4nOkpfPd9UMbIZQYHxqYa26MjzYTY3MOSh4OLh/R9CsPvfcS8899xyH2bdrRMdwKe4/eihotL/36o3XXnqBQed8W8bIeNi9u7+vr29+bu7q5RmlYAPVBtZaEAZjN2a+9rWv/f7v/w+OBdvCwtwsJcrm1ADl4vvXu24+4XqgQLtZz2VdmxuDJEpaChjoz/T09Far9cmpuVJHeXi0eOsfrOs08lwaJc2RbiQS/QMj80uzc/OTr55bUJIWMgUJXB5PnvnW2+PX64XC9p6uPbUEy01I6fnOQM4fYuAOK5eKI5bTs07bMkKhDbQqZnMdeYeD5r3cytLaN/7sr986O1apolKFNJiaEf/+D/+YCLlzpH90uOjYacHHoSO7w7Dx4gsvXzgvWwI+RzvCqUvVl16/eGnsYqGU27Wzu7Nk2UDBw8hQV3d3aXZ2enV1pZDPlnKkq4ByFgM9PUkSXb5wuV6Jjh8+2Z2Dz+ESZDkO7rqPCO/v/vqlG1eaBMj4oECrjvmZ4OqVmUP3HO4tw6bwXFYuZjnSONlyHaNKKt/PB7gWmiGq1ZVaa1XppGB5q8FKC7ToZPfv3zMzt6wYOXz4kJ9BW2D9KKRWSbOx4tlWVaCQx67dfScevO+Vl174D5W5x0883GinK6vV+eVVv6uvt29oeXH2uedfWJnu+Y3PPTE+F9frzVwmG4XIexu38ALVRtoOAmIoVfAs2EDcDoJmsHt0T6N64y++8a3n2Usd5e5sX/ept8+FYTy6ved3v/IrBcA4aq0W/suvPPBv/k9x+eLE3377r145xTt78ktLcxOTs1l/2/Cu7t/6yhd2bLruqidv79u948U3znHu7Dq059a/Kct7pLujc+z69bLvHz6w1wESDZFAMRy//z5O6F/89Tf/18nJkR07t4+MNhqNS1evAjh08Mjnfu2z66S8y8nq4qJnE6NQrwd+MbOufUO+rxMOAoBg357db12op6mwQToypfWDLbt3737+xTfcrL/vngOE4NYOMCrJZWzPyl28OHPi6FBnAb/15U8rGVTHxl544QW/UNaGjO4eevrznw1cfPVrz09feE42b/yTzz3BHNE/WMplsqkwyJBbgVgqlWv72zq2ySRZW270lQu+43FqnXz4Y52lx1//7nfGz4zVaotysbG4Vv3Fjz34j37pkVIGADzoYinfAL78O4/8h68Gcwur18YWZ5d8RZJcZ/bRR48dOLCvt8uuA0VAthetbAHwd+3a8cb5axazdu0csTa0k/dx5NDh77395uiODs8NgWLeQU3B8XBo1N4zemL7ru7vvvji5NT1IFkViRRp++TJk7/9hY9ngUAiDtFuNbO+PTTQ53ko+JmN8MK81/H8LW0pE3NB/0BmPbFdTesuz8cJ7XIwXYfmGMxiOlKDHtvMpi4L022TxRZyOcw1MFhAdTXViWi2o56+DmbB8bAMjI01up34yFA3gBCYbsFhGPG3VNFaEdoGlg0lkPUg2/ibb7/xje+89tSnn/7iL+6ygHYda2tYaNSPHiuWN40M0FyrVobLN9muBjAzp2KZaBP7eXugM7t+SjBqtgbzOS0qcZz4+T4ASwphgOH8ljNulQQpQfedblMJsX6/OlZq4dLSsuN5w8M9HkEoEVabQ935dooo1q5PKUVlrTH0Ae4W/aB9QS0JQ5D/vj69LkzRvsNOqyYgFCXr/R9uJzAMzabwszZhePGlC3/89W985jOffvKJ+8s+dAKbg1Kwn6Hq5we9NzT3AQ7C3FH7AMrOB314/cpWYVuMIUoRJkGp4BSzLOfAwve/Yu9uY9aPUnSaIo7SNBX1erVer7TbqcLPpvw0AtCRZVqBUXSWi3t37yyXClor52cUgJ/S3tCGBLWwvNZyHDeXsRz6Q10RfxeAD9nMFCuU2J2u174LwF352XbCP0fy/wMf3O6Pu1H4JQAAAABJRU5ErkJggg==';
const LOGO_FORMULARIO = 'data:image/png;base64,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';
const PAGINA = "<!DOCTYPE html>\n<html lang=\"es\">\n<head>\n<base target=\"_top\">\n<meta charset=\"utf-8\">\n<style>\n:root{--tinta:#2f2d30;--gris:#66646a;--linea:#d5d5da;--fondo:#f0f0f2;--rojo:#d4242b;--azul:#2f5f9e}\n*{box-sizing:border-box}\n[hidden]{display:none!important}\nbody{margin:0;background:var(--fondo);color:var(--tinta);font:16px/1.4 \"Segoe UI\",Roboto,Arial,sans-serif}\nheader{background:#fff;border-bottom:3px solid var(--rojo)}\nheader div{max-width:720px;margin:auto;padding:10px 16px;display:flex;justify-content:space-between;align-items:center}\nheader img:first-child{height:40px}header img:last-child{height:58px}\nmain{max-width:720px;margin:auto;padding:16px 16px 110px}\nh1{font-size:22px;margin:4px 0 16px}\nsection{background:#fff;border:1px solid var(--linea);border-radius:8px;padding:16px;margin-bottom:14px}\nh2{font-size:18px;margin:0}\n.nota{color:var(--gris);font-size:14px;margin:2px 0 10px}\nlabel.c{display:block;font-weight:600;margin:12px 0 4px}\ninput,select,textarea{width:100%;font:inherit;padding:11px;border:1px solid #8d8b92;border-radius:6px;background:#fff;color:inherit}\n:focus-visible{outline:3px solid #8db4e6;outline-offset:1px}\ninput.mal{border:2px solid var(--rojo);background:#fff3f3}\ntable{width:100%;border-collapse:collapse}\nth{font-size:14px;text-align:center;color:var(--gris);font-weight:600;padding:4px;vertical-align:bottom}\ntd{padding:4px}td:first-child,th:first-child{text-align:left;padding-left:0}td:last-child,th:last-child{padding-right:0}\ntd:first-child{font-weight:600}\ntd input{text-align:center;min-width:64px}\n.dos td:not(:first-child){width:30%}.tres td:not(:first-child){width:23%}.uno td:not(:first-child){width:40%}\n.turnos{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;border:0;padding:0;margin:0}\n.turnos input{position:absolute;opacity:0;width:1px}\n.turnos label span{display:block;text-align:center;padding:12px;border:1px solid #8d8b92;border-radius:6px;font-weight:600;cursor:pointer}\n.turnos small{display:block;font-weight:400;font-size:13px}\n.turnos input:checked+span{background:var(--tinta);color:#fff;border-color:var(--tinta)}\n.turnos input:focus-visible+span{outline:3px solid #8db4e6}\n.aviso{background:#fff6dd;border-left:4px solid #c98a00;padding:10px;margin-top:12px;font-size:15px}\n.error{color:#a5141a;font-weight:600;margin:10px 0 0}\nbutton{font:inherit;font-weight:600;padding:13px 18px;border-radius:6px;border:1px solid var(--tinta);background:#fff;color:var(--tinta);cursor:pointer}\nbutton.p{background:var(--rojo);border-color:var(--rojo);color:#fff}\nbutton:disabled{opacity:.55;cursor:default}\n.barra{position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:1px solid var(--linea)}\n.barra div{max-width:720px;margin:auto;padding:10px 16px}.barra button{width:100%}\ndialog{border:0;border-radius:10px;padding:20px;width:min(480px,calc(100vw - 24px));max-height:88vh;color:inherit}\ndialog::backdrop{background:rgba(30,30,34,.55)}\ndl{display:grid;grid-template-columns:1fr auto;gap:6px 12px;margin:14px 0}dt{color:var(--gris)}dd{margin:0;font-weight:600;text-align:right}\n.frente{border-top:1px solid var(--linea);padding:12px 0}.frente:last-child{padding-bottom:0}\n.hecho{display:flex;align-items:center;gap:10px;font-weight:600;min-height:32px}.hecho input{width:24px;height:24px;margin:0;accent-color:var(--tinta)}\n.fotos{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px}.fotos div{width:96px}\n.fotos img{width:96px;height:96px;object-fit:cover;border-radius:6px;display:block}.fotos button{width:96px;padding:6px;font-size:14px;margin-top:4px}\n.subir{display:flex;gap:8px;margin-top:8px}.subir button{flex:1;padding:10px;font-size:15px}\n.bot{display:flex;flex-direction:column;gap:8px;margin-top:16px}\n</style>\n</head>\n<body>\n<header><div><img src=\"<?!= logoPacasmayo ?>\" alt=\"Cementos Pacasmayo\"><img src=\"<?!= logoManpower ?>\" alt=\"Manpower\"></div></header>\n\n<main>\n  <section id=\"acceso\">\n    <h1>Reporte de despachos y reprocesos</h1>\n    <form id=\"fPin\">\n      <label class=\"c\" for=\"pin\">PIN de acceso</label>\n      <input id=\"pin\" inputmode=\"numeric\" autocomplete=\"off\" required>\n      <p class=\"error\" id=\"ePin\" role=\"alert\"></p>\n      <button class=\"p\" id=\"bPin\">Entrar</button>\n    </form>\n  </section>\n\n  <form id=\"form\" hidden novalidate>\n    <h1>Reporte de despachos y reprocesos</h1>\n    <section>\n      <h2>Datos del turno</h2>\n      <label class=\"c\" for=\"fecha\">Fecha</label>\n      <input type=\"date\" id=\"fecha\">\n      <p class=\"nota\">El turno C se registra con la fecha en que empezó (11 pm).</p>\n      <fieldset class=\"turnos\"><legend class=\"c\" style=\"font-weight:600;margin-bottom:4px\">Turno</legend>\n        <label><input type=\"radio\" name=\"turno\" value=\"A\"><span>A<small>7 am - 3 pm</small></span></label>\n        <label><input type=\"radio\" name=\"turno\" value=\"B\"><span>B<small>3 - 11 pm</small></span></label>\n        <label><input type=\"radio\" name=\"turno\" value=\"C\"><span>C<small>11 pm - 7 am</small></span></label>\n      </fieldset>\n      <label class=\"c\" for=\"reporta\">Nombre de quien reporta</label>\n      <input id=\"reporta\" maxlength=\"80\" autocomplete=\"name\">\n      <div class=\"aviso\" id=\"cambio\" role=\"status\" hidden></div>\n      <div class=\"aviso\" id=\"ya\" hidden></div>\n    </section>\n    <div id=\"secciones\"></div>\n    <section>\n      <h2><label for=\"obs\">Observaciones</label></h2>\n      <p class=\"nota\">Paradas, demoras o incidentes. Si no hubo movimiento, indícalo aquí.</p>\n      <textarea id=\"obs\" rows=\"3\" maxlength=\"500\"></textarea>\n    </section>\n    <div class=\"barra\"><div><button class=\"p\">Revisar reporte</button><p class=\"error\" id=\"eForm\" role=\"alert\" hidden></p></div></div>\n  </form>\n\n  <section id=\"listo\" hidden>\n    <h1>Reporte enviado</h1>\n    <p id=\"msgListo\"></p>\n    <button id=\"otro\">Llenar otro reporte</button>\n  </section>\n</main>\n\n<dialog id=\"dlg\" aria-labelledby=\"dT\">\n  <h2 id=\"dT\"></h2><div id=\"dC\"></div>\n  <p class=\"error\" id=\"eDlg\" role=\"alert\"></p>\n  <div class=\"bot\" id=\"dB\"></div>\n</dialog>\n\n<script>\nconst $ = id => document.getElementById(id);\nconst memoria = {\n  leer(k) { try { return localStorage.getItem('rd_' + k) || ''; } catch (e) { return ''; } },\n  poner(k, v) { try { localStorage.setItem('rd_' + k, v); } catch (e) {} },\n  quitar(k) { try { localStorage.removeItem('rd_' + k); } catch (e) {} }\n};\nconst servidor = (fn, ...a) => new Promise((ok, mal) => google.script.run\n  .withSuccessHandler(ok).withFailureHandler(e => mal(new Error(String(e && e.message || e).replace(/^(\\w*Error|Exception): /, '')))) [fn](...a));\nconst crear = (tag, props, ...hijos) => { const e = Object.assign(document.createElement(tag), props); e.append(...hijos); return e; };\nconst nuevoId = () => Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 10);\nlet pin = '', base = null, envioId = nuevoId(), ocupado = false, desfase = 0;\n\n/* ---- Fechas en hora de Lima (UTC-5), según el reloj del servidor ---- */\nconst fechaLima = dias => new Date(Date.now() + desfase - 5 * 36e5 - dias * 864e5).toISOString().slice(0, 10);\nconst hoy = () => fechaLima(0), minima = () => fechaLima(base.dias);\nconst noEmpieza = (f, t) => Date.parse(f + 'T' + base.inicio[t] + ':00-05:00') > Date.now() + desfase;\n\n/* ---- Acceso ---- */\nasync function entrar(p) {\n  $('bPin').disabled = true; $('bPin').textContent = 'Entrando…'; $('ePin').textContent = '';\n  try {\n    base = await servidor('iniciar', p);\n    desfase = base.ahora - Date.now();\n    pin = p; memoria.poner('pin', p);\n    armar(); restaurar(); avisoYa();\n    $('acceso').hidden = true; $('form').hidden = false;\n  } catch (e) { $('ePin').textContent = e.message; }\n  $('bPin').disabled = false; $('bPin').textContent = 'Entrar';\n}\n$('fPin').onsubmit = e => { e.preventDefault(); entrar($('pin').value.trim()); };\n\n/* ---- Formulario ---- */\nfunction tabla(s, conceptos, subs, cabeceras) {\n  const cols = subs || [''];\n  const t = crear('table', { className: ['', 'uno', 'dos', 'tres'][cols.length] });\n  if (cabeceras) t.append(crear('tr', {}, crear('th', {}), ...cabeceras.map(c => crear('th', { textContent: c, scope: 'col' }))));\n  conceptos.forEach(c => t.append(crear('tr', {}, crear('td', { textContent: s === 'avance' ? 'Bolsones reprocesados' : c }), ...cols.map((p, i) => {\n    const inp = crear('input', { inputMode: s === 'granel' ? 'decimal' : 'numeric', placeholder: '0', autocomplete: 'off' });\n    Object.assign(inp.dataset, { s, c, p });\n    inp.setAttribute('aria-label', c + (cabeceras ? ', ' + cabeceras[i] : ''));\n    return crear('td', {}, inp);\n  }))));\n  return t;\n}\n/* ---- Orden y limpieza: casilla y fotos por frente ---- */\nlet fotos = []; // { id, frente, datos (base64), subida }\nfunction limpieza(frente) {\n  const casilla = crear('input', { type: 'checkbox' });\n  Object.assign(casilla.dataset, { s: 'orden', c: frente, p: '' });\n  const lista = crear('div', { className: 'fotos' }), err = crear('p', { className: 'error' }), botones = crear('div', { className: 'subir' });\n  err.setAttribute('role', 'alert');\n  const pintar = () => {\n    const mias = fotos.filter(f => f.frente === frente);\n    lista.replaceChildren(...mias.map((f, i) => crear('div', {}, crear('img', { src: 'data:image/jpeg;base64,' + f.datos, alt: 'Foto ' + (i + 1) + ' de ' + frente }),\n      crear('button', { type: 'button', textContent: 'Quitar', onclick: () => { fotos = fotos.filter(x => x !== f); err.textContent = ''; pintar(); } }))));\n    if (mias.length) casilla.checked = true;\n    casilla.disabled = mias.length > 0; // para desmarcar, primero se quitan las fotos\n    botones.hidden = mias.length >= base.maxFotos;\n    guardar();\n  };\n  const boton = (texto, camara) => {\n    const arch = crear('input', { type: 'file', accept: 'image/*', hidden: true, multiple: !camara });\n    if (camara) arch.setAttribute('capture', 'environment');\n    arch.onchange = async () => {\n      const elegidas = [...arch.files]; arch.value = ''; err.textContent = '';\n      for (const a of elegidas) {\n        if (fotos.filter(f => f.frente === frente).length >= base.maxFotos) { err.textContent = 'Máximo ' + base.maxFotos + ' fotos por frente.'; break; }\n        try { const datos = await reducir(a); fotos.push({ id: nuevoId(), frente, datos }); } catch (e) { err.textContent = 'No se pudo leer esa foto. Prueba con otra.'; }\n      }\n      pintar();\n    };\n    const b = crear('button', { type: 'button', textContent: texto, onclick: () => arch.click() });\n    b.setAttribute('aria-label', texto + ', ' + frente);\n    return [b, arch];\n  };\n  botones.append(...boton('Tomar foto', true), ...boton('Elegir de galería', false));\n  return crear('div', { className: 'frente' }, crear('label', { className: 'hecho' }, casilla, frente), lista, botones, err);\n}\n/** Reduce la foto a 1024 px para que suba rápido con datos móviles. */\nasync function reducir(archivo) {\n  const url = URL.createObjectURL(archivo), img = new Image();\n  try {\n    img.src = url; await img.decode();\n    const k = Math.min(1, 1024 / Math.max(img.naturalWidth, img.naturalHeight)), c = document.createElement('canvas');\n    c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);\n    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);\n    return c.toDataURL('image/jpeg', .65).split(',')[1];\n  } finally { URL.revokeObjectURL(url); }\n}\nfunction armar() {\n  fotos = [];\n  const L = base.listas, bol = ['Bolsón 083', 'Bolsón 161 (1,5 TM)'];\n  const sec = (titulo, nota, ...cont) => crear('section', {}, crear('h2', { textContent: titulo }), crear('p', { className: 'nota', textContent: nota }), ...cont);\n  const ubi = crear('select', { id: 'ubicacion' }, ...L['Ubicaciones'].map(u => crear('option', { value: u, textContent: u })));\n  $('secciones').replaceChildren(\n    sec('Granel / Bombona', 'Toneladas despachadas por manga.', tabla('granel', L['Mangas'], null, ['Toneladas'])),\n    sec('Producción Big Bag', 'Bolsones producidos en este turno, por tipo de cemento.', tabla('bigbag', L['Cementos'], base.bolsones, bol)),\n    sec('Stock Big Bag', 'Bolsones que había en el almacén al empezar tu turno, antes de producir. Con este conteo se calcula el despacho.',\n      crear('label', { className: 'c', htmlFor: 'ubicacion', textContent: 'Ubicación' }), ubi, tabla('stock', L['Cementos'], base.bolsones, bol),\n      crear('label', { className: 'hecho', style: 'margin-top:10px' }, crear('input', { type: 'checkbox', id: 'sinStock' }), 'Conté y no había stock')),\n    sec('Generación de reprocesos', 'Bolsones que pasaron a reproceso en el turno, según la causa.', tabla('gen', L['Causas de reproceso'], null, ['Bolsones'])),\n    sec('Avance de reproceso', 'Bolsones ya reprocesados en el turno.', tabla('avance', ['Avance'])),\n    sec('Personal', 'Número de personas por frente.', tabla('personal', L['Frentes'], base.roles, base.roles)),\n    sec('Orden y limpieza', 'Marca los frentes donde se realizó y adjunta hasta ' + base.maxFotos + ' fotos por frente.', ...L['Frentes de limpieza'].map(limpieza)));\n  $('fecha').min = minima(); $('fecha').max = hoy(); $('fecha').value = hoy(); $('cambio').hidden = true;\n}\nconst campos = () => [...document.querySelectorAll('#secciones input[data-s]')];\nconst turno = () => (document.querySelector('[name=turno]:checked') || {}).value || '';\nfunction valor(i) { // null = inválido\n  if (i.type === 'checkbox') return i.checked ? 1 : 0;\n  const t = i.value.trim();\n  if (!t) return 0;\n  if (i.dataset.s === 'granel') return /^\\d{1,4}([.,]\\d{1,2})?$/.test(t) ? Number(t.replace(',', '.')) : null;\n  return /^\\d{1,4}$/.test(t) ? Number(t) : null;\n}\nfunction marcar(i) { const mal = valor(i) === null; i.classList.toggle('mal', mal); i.setAttribute('aria-invalid', mal); return mal; }\nfunction avisoYa() {\n  const por = base.enviados[$('fecha').value + turno()];\n  $('ya').hidden = !por;\n  if (por) $('ya').textContent = 'Este turno ya tiene reporte de ' + por.join(', ') + '. Al enviar podrás corregirlo o agregar lo que falta.';\n}\nfunction guardar() {\n  memoria.poner('nombre', $('reporta').value);\n  memoria.poner('borrador', JSON.stringify({ id: envioId, fecha: $('fecha').value, turno: turno(), obs: $('obs').value, ubi: $('ubicacion').value, sinStock: $('sinStock').checked,\n    v: campos().filter(i => i.type === 'checkbox' ? i.checked : i.value).map(i => [i.dataset.s, i.dataset.c, i.dataset.p, i.value]) }));\n}\nfunction restaurar() {\n  $('reporta').value = memoria.leer('nombre');\n  let b; try { b = JSON.parse(memoria.leer('borrador')); } catch (e) { return; }\n  if (b.fecha < minima() || b.fecha > hoy()) return memoria.quitar('borrador');\n  envioId = b.id; $('fecha').value = b.fecha; $('obs').value = b.obs; $('sinStock').checked = b.sinStock === true;\n  if ([...$('ubicacion').options].some(o => o.value === b.ubi)) $('ubicacion').value = b.ubi;\n  const r = document.querySelector('[name=turno][value=\"' + b.turno + '\"]'); if (r) r.checked = true;\n  campos().forEach(i => { const x = b.v.find(v => v[0] === i.dataset.s && v[1] === i.dataset.c && v[2] === i.dataset.p); if (x && i.type === 'checkbox') i.checked = true; else if (x) i.value = x[3]; });\n}\nfunction ajustarFecha() { // ej.: turno C reportado a las 7 am corresponde a ayer\n  const mueve = $('fecha').value === hoy() && turno() && noEmpieza(hoy(), turno());\n  $('cambio').hidden = !mueve;\n  if (!mueve) return;\n  $('fecha').value = fechaLima(1);\n  $('cambio').textContent = 'El turno ' + turno() + ' de hoy aún no empieza. Se puso la fecha de ayer, ' + fechaPe(fechaLima(1)) + '.';\n}\n$('form').addEventListener('input', e => { if (e.target.name === 'turno') ajustarFecha(); if (e.target.dataset.s) marcar(e.target); if (e.target.dataset.s === 'stock' && valor(e.target)) $('sinStock').checked = false; error(''); avisoYa(); guardar(); });\nfunction error(m, foco) { $('eForm').textContent = m; $('eForm').hidden = !m; if (foco) { foco.focus(); foco.scrollIntoView({ block: 'center' }); } }\n\n/* ---- Revisión y envío ---- */\n$('form').onsubmit = e => {\n  e.preventDefault();\n  const f = $('fecha').value;\n  if (!f || f < minima() || f > hoy()) return error('Revisa la fecha.', $('fecha'));\n  if (!turno()) return error('Selecciona el turno.', document.querySelector('[name=turno]'));\n  if (noEmpieza(f, turno())) return error('El turno ' + turno() + ' de esa fecha todavía no empieza. Revisa la fecha.', $('fecha'));\n  if ($('reporta').value.trim().length < 3) return error('Escribe el nombre de quien reporta.', $('reporta'));\n  const mal = campos().filter(marcar)[0];\n  if (mal) return error(mal.dataset.s === 'granel' ? 'Usa solo números, con máximo 2 decimales y sin separador de miles.' : 'Usa solo números enteros.', mal);\n  const items = campos().map(i => ({ s: i.dataset.s, c: i.dataset.c, p: i.dataset.p, v: valor(i) })).filter(i => i.v > 0);\n  const sinStock = $('sinStock').checked;\n  if (sinStock && items.some(i => i.s === 'stock')) return error('Marcaste que no había stock, pero hay cantidades en esa sección.', $('sinStock'));\n  if (!items.length && !sinStock && !$('obs').value.trim()) return error('No hay datos. Si no hubo movimiento, indícalo en Observaciones.', $('obs'));\n  error('');\n  revisar({ id: envioId, fecha: f, turno: turno(), reporta: $('reporta').value, obs: $('obs').value, ubicacion: $('ubicacion').value, sinStock, items });\n};\nfunction dialogo(titulo, contenido, botones) {\n  $('dT').textContent = titulo; $('dC').replaceChildren(...contenido); $('eDlg').textContent = '';\n  $('dB').replaceChildren(...botones.map(([t, fn, p]) => crear('button', { type: 'button', textContent: t, className: p ? 'p' : '', onclick: fn })));\n  if (!$('dlg').open) $('dlg').showModal();\n}\nconst cerrar = () => $('dlg').close();\n$('dlg').addEventListener('cancel', e => { if (ocupado) e.preventDefault(); });\nconst fechaPe = f => f.split('-').reverse().join('/');\nfunction revisar(d) {\n  const tot = (s, p) => Math.round(d.items.filter(i => i.s === s && (!p || i.p === p)).reduce((a, i) => a + i.v, 0) * 100) / 100;\n  const filas = [['Fecha y turno', fechaPe(d.fecha) + ' - ' + d.turno], ['Granel / Bombona', tot('granel') + ' TM'],\n    ['Producción 083', tot('bigbag', '083')], ['Producción 161', tot('bigbag', '161')],\n    ...(d.sinStock || tot('stock') ? [['Stock inicial 083', tot('stock', '083')], ['Stock inicial 161', tot('stock', '161')]] : [['Stock inicial', 'Sin conteo']]),\n    ['Reproceso generado', tot('gen')], ['Reproceso avanzado', tot('avance')], ['Personal', tot('personal')],\n    ['Orden y limpieza', tot('orden') + (tot('orden') === 1 ? ' frente, ' : ' frentes, ') + fotos.length + (fotos.length === 1 ? ' foto' : ' fotos')]];\n  dialogo('Confirma los totales', [crear('dl', {}, ...filas.flatMap(([a, b]) => [crear('dt', { textContent: a }), crear('dd', { textContent: b })]))],\n    [['Enviar reporte', () => enviar(d, ''), true], ['Volver a editar', cerrar]]);\n}\nasync function enviar(d, modo) {\n  if (ocupado) return;\n  ocupado = true;\n  const bs = [...$('dB').children], txt = bs[0].textContent;\n  bs.forEach(b => b.disabled = true); bs[0].textContent = 'Enviando…'; $('eDlg').textContent = '';\n  try {\n    const r = await servidor('enviarReporte', pin, d, modo);\n    ocupado = false;\n    if (r.estado === 'existe') {\n      return dialogo('Este turno ya tiene reporte', [crear('p', { textContent: 'Lo envió: ' + r.por.join(', ') + '. ¿Qué quieres hacer con el tuyo?' }),\n        crear('p', { className: 'nota', textContent: 'Reemplazar anula todo lo enviado antes en este turno, también sus fotos. Sumar agrega tus cantidades a las que ya existen, salvo el stock: ahí vale tu conteo si lo llenaste.' })],\n        [['Reemplazar el anterior', () => enviar(d, 'reemplazar'), true], ['Sumar al anterior', () => enviar(d, 'sumar')], ['Volver a editar', cerrar]]);\n    }\n    const k = d.fecha + d.turno;\n    base.enviados[k] = modo === 'sumar' ? (base.enviados[k] || []).concat(d.reporta) : [d.reporta];\n    memoria.quitar('borrador'); envioId = nuevoId();\n    subirFotos(d, r);\n  } catch (e) {\n    ocupado = false;\n    bs.forEach(b => b.disabled = false); bs[0].textContent = txt;\n    $('eDlg').textContent = e.message + ' Tus datos siguen aquí; puedes reintentar.';\n  }\n}\n/** El reporte ya está guardado: si una foto falla, solo se reintentan las que faltan. */\nasync function subirFotos(d, r) {\n  const faltan = fotos.filter(f => !f.subida);\n  if (!fotos.length) return final(d, r, 0);\n  ocupado = true;\n  const avance = crear('p', {});\n  avance.setAttribute('role', 'status');\n  dialogo('Subiendo fotos', [avance], []);\n  try {\n    for (const [i, f] of faltan.entries()) {\n      avance.textContent = 'Foto ' + (i + 1) + ' de ' + faltan.length + '. No cierres la página.';\n      await servidor('adjuntarFoto', pin, r.id, { id: f.id, frente: f.frente, datos: f.datos });\n      f.subida = true;\n    }\n    avance.textContent = 'Generando el PDF…';\n    r.pdf = (await servidor('terminarFotos', pin, r.id)).pdf;\n    final(d, r, 0);\n  } catch (e) {\n    const n = fotos.filter(f => !f.subida).length;\n    dialogo(n ? 'Faltan fotos por subir' : 'Falta actualizar el PDF', [crear('p', { textContent: 'El reporte ya está guardado' + (n ? ', pero faltan ' + n + ' de ' + fotos.length + ' fotos.' : ' con sus fotos.') })],\n      [['Reintentar', () => subirFotos(d, r), true], ['Terminar así', async () => {\n        $('dB').querySelectorAll('button').forEach(b => b.disabled = true);\n        if (n < fotos.length) await servidor('terminarFotos', pin, r.id).then(x => { r.pdf = x.pdf; }, () => { r.pdf = false; });\n        final(d, r, n);\n      }]]);\n    $('eDlg').textContent = e.message;\n  }\n}\nfunction final(d, r, sinSubir) {\n  ocupado = false; cerrar();\n  $('msgListo').textContent = 'Turno ' + d.turno + ' del ' + fechaPe(d.fecha) + ' registrado. Código: ' + r.id +\n    (r.pdf ? '' : '. Los datos quedaron guardados, pero el PDF no se generó: avisa a Pacasmayo.') + (sinSubir ? ' Quedaron ' + sinSubir + ' fotos sin subir.' : '');\n  $('form').hidden = true; $('listo').hidden = false; scrollTo(0, 0);\n}\n$('otro').onclick = () => {\n  const n = $('reporta').value; $('form').reset(); armar(); $('reporta').value = n; avisoYa();\n  $('listo').hidden = true; $('form').hidden = false; scrollTo(0, 0);\n};\nif (memoria.leer('pin')) { $('pin').value = memoria.leer('pin'); entrar($('pin').value); }\n</script>\n</body>\n</html>\n";
