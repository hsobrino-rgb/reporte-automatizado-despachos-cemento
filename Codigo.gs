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
  const t = HtmlService.createTemplateFromFile('Pagina');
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

/** fotos: las que llegan por el formulario, [{ frente, archivo }]. */
function guardar_(bruto, modo, cfg, fotos) {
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
    if (fotos && fotos.length) registrarFotos_(d, fotos);
    SpreadsheetApp.flush();

    // El dato ya está guardado: un fallo del resumen o el PDF no debe hacer que el operador reenvíe.
    return { estado: 'ok', id: d.id, pdf: publicar_(d.id, d.fecha, cfg, d.turno === 'A') };
  } finally {
    lock.releaseLock();
  }
}

/** Anota las fotos del formulario, que Google ya guardó en Drive. Una foto con problemas no detiene el reporte. */
function registrarFotos_(d, fotos) {
  const filas = [];
  fotos.forEach(function (f) {
    try {
      filas.push([seguro_(f.archivo), d.id, aFecha_(d.fecha), d.turno, seguro_(f.frente), DriveApp.getFileById(f.archivo).getUrl(),
        seguro_(d.reporta), seguro_(f.archivo)]);
    } catch (e) { console.error('No se pudo registrar la foto ' + f.archivo + ': ' + e); }
  });
  if (filas.length) agregar_(libro_().getSheetByName('Fotos'), filas);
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
    // Las respuestas pendientes se leen con las preguntas actuales, antes de cambiarlas.
    if (props.getProperty('FORM_MAPA')) procesarRespuestas();
    // Google no deja borrar una sección a la que salta otra pregunta: primero se quitan los saltos.
    form.getItems(FormApp.ItemType.MULTIPLE_CHOICE).forEach(function (i) { i.asMultipleChoiceItem().setChoiceValues(['-']); });
    // Las preguntas de fotos se agregan a mano (Google no deja crearlas por código): se conservan.
    for (let i = form.getItems().length - 1; i >= 0; i--) {
      if (form.getItems()[i].getType() !== FormApp.ItemType.FILE_UPLOAD) form.deleteItem(i);
    }
  } else {
    form = FormApp.create(titulo);
    DriveApp.getFileById(form.getId()).moveTo(DriveApp.getFolderById(props.getProperty('CARPETA_ID')));
    props.setProperty('FORM_ID', form.getId());
  }
  form.setTitle(titulo)
    .setDescription('Toma unos 3 minutos. Solo verás las secciones que tuvieron movimiento.')
    .setConfirmationMessage('¡Listo! Tu reporte fue recibido. Si te equivocaste, envía otro completo y elige "este reemplaza al anterior".')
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
  const banner = function (n) {
    form.addImageItem().setTitle(' ').setWidth(600).setAlignment(FormApp.Alignment.CENTER)
      .setImage(Utilities.newBlob(Utilities.base64Decode(BANNERS[n]), 'image/png', n + '.png'));
  };
  const pagina = function (t, ayuda, imagen) {
    const p = form.addPageBreakItem().setTitle(t).setHelpText(ayuda || '');
    if (imagen) banner(imagen);
    return p;
  };
  const opcion = function (t, ayuda) { return form.addMultipleChoiceItem().setTitle(t).setHelpText(ayuda || '').setRequired(true); };
  // Cada opción lleva a una sección; sin movimiento, se salta la sección de detalle.
  const saltos = function (item, destinos) {
    item.setChoices(destinos.map(function (d) { return item.createChoice(d[0], d[1]); }));
  };
  const porBolson = function (s, sufijo) {
    BOLSONES.forEach(function (p) {
      form.addSectionHeaderItem().setTitle('BOLSÓN ' + p + (p === '161' ? ' (1,5 TM)' : '')).setHelpText('Deja en blanco los que no tuvieron.');
      L['Cementos'].forEach(function (c) { numero(c + ' en ' + p + sufijo, [s, c, p]); });
    });
  };

  banner('inicio');
  guardar(form.addDateItem().setTitle('Fecha del turno').setHelpText('El turno C se registra con la fecha en que empezó (11 pm).').setRequired(true), 'fecha');
  guardar(opcion('Turno').setChoiceValues(['A (7 am - 3 pm)', 'B (3 - 11 pm)', 'C (11 pm - 7 am)']), 'turno');
  guardar(form.addTextItem().setTitle('Tu nombre').setRequired(true), 'reporta');
  guardar(opcion('¿Ya se envió un reporte de este mismo turno?').setChoiceValues(Object.keys(MODOS)), 'modo');
  const hayGranel = opcion('¿Hubo despacho a granel o en bombona?');

  const pGranel = pagina('Granel / Bombona', 'Toneladas despachadas por manga.', 'granel');
  L['Mangas'].forEach(function (c) { numero(c + ' (TM)', ['granel', c, ''], decimal); });

  const qBigbag = pagina('Big bag', 'Producción del turno.');
  const hayBigbag = opcion('¿Se produjeron big bags en este turno?');
  const pBigbag = pagina('Producción Big Bag', 'Bolsones producidos en este turno, por tipo de cemento.', 'bigbag');
  porBolson('bigbag', '');

  const qStock = pagina('Stock en almacén', 'Bolsones que había al empezar tu turno, antes de producir. No cuentes los separados para reproceso.');
  const conteo = guardar(opcion('¿Contaste el stock al empezar el turno?', 'Con este conteo se calcula el despacho.'), 'conteo');
  const pStock = pagina('Stock Big Bag', 'Lo que contaste al empezar el turno.', 'stock');
  if (L['Ubicaciones'].length > 1) {
    guardar(form.addListItem().setTitle('Ubicación del stock').setChoiceValues(L['Ubicaciones']), 'ubicacion');
  }
  porBolson('stock', ' (stock)');

  const qReproceso = pagina('Reprocesos');
  const hayReproceso = opcion('¿Se generaron o se avanzaron reprocesos?');
  const pReproceso = pagina('Detalle de reprocesos', 'En bolsones.', 'reproceso');
  L['Causas de reproceso'].forEach(function (c) { numero('Generados por ' + c.toLowerCase(), ['gen', c, '']); });
  numero('Avance: bolsones ya reprocesados en el turno', ['avance', 'Avance', '']);

  const pPersonal = pagina('Personal', 'Número de personas por frente.', 'personal');
  L['Frentes'].forEach(function (c) {
    form.addSectionHeaderItem().setTitle(c.toUpperCase());
    ROLES.forEach(function (p) { numero(c + ': ' + p.toLowerCase(), ['personal', c, p]); });
  });

  pagina('Orden y limpieza', 'Último paso.', 'orden');
  const limpieza = guardar(form.addCheckboxItem().setTitle('Frentes donde se realizó orden y limpieza').setChoiceValues(L['Frentes de limpieza']), 'orden');
  guardar(form.addParagraphTextItem().setTitle('Observaciones')
    .setHelpText('Paradas, demoras o incidentes. Si no hubo movimiento, indícalo aquí.'), 'obs');

  // Las preguntas de fotos quedaron al inicio: se llevan debajo de la limpieza, en el mismo orden.
  form.getItems(FormApp.ItemType.FILE_UPLOAD).forEach(function (i) { form.moveItem(i.getIndex(), limpieza.getIndex()); });

  saltos(hayGranel, [['Sí', pGranel], ['No', qBigbag]]);
  saltos(hayBigbag, [['Sí', pBigbag], ['No', qStock]]);
  saltos(conteo, [['Sí, y lo anoto', pStock], ['Sí, y no había stock', qReproceso], ['No lo conté', qReproceso]]);
  saltos(hayReproceso, [['Sí', pReproceso], ['No', pPersonal]]);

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
      const res = guardar_(r.bruto, r.modo, cfg, r.fotos);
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
  const frentes = listas_()['Frentes de limpieza'], fotos = [];
  let modo = '', conteo = '';
  resp.getItemResponses().forEach(function (ir) {
    const k = mapa[ir.getItem().getId()], v = ir.getResponse();
    if (ir.getItem().getType() === FormApp.ItemType.FILE_UPLOAD) {
      const frente = frenteDe_(ir.getItem().getTitle(), frentes);
      [].concat(v || []).forEach(function (a) { fotos.push({ frente: frente, archivo: String(a) }); });
      return;
    }
    if (!k || v === null || v === '') return;
    if (Array.isArray(k)) b.items.push({ s: k[0], c: k[1], p: k[2], v: Number(String(v).replace(',', '.')) });
    else if (k === 'turno') b.turno = String(v).charAt(0);
    else if (k === 'modo') modo = MODOS[v] || '';
    else if (k === 'conteo') conteo = String(v);
    else if (k === 'orden') v.forEach(function (c) { b.items.push({ s: 'orden', c: c, p: '', v: 1 }); });
    else b[k] = String(v);
  });
  // Si subió fotos de un frente, ese frente se limpió aunque no lo haya marcado.
  fotos.forEach(function (f) {
    if (frentes.indexOf(f.frente) >= 0 && !b.items.some(function (i) { return i.s === 'orden' && i.c === f.frente; })) {
      b.items.push({ s: 'orden', c: f.frente, p: '', v: 1 });
    }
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
  return { bruto: b, modo: modo, fotos: fotos };
}

/** Reconoce el frente por el título de la pregunta, sin importar tildes, mayúsculas ni espacios. */
function frenteDe_(titulo, frentes) {
  const n = function (s) { return s.normalize('NFD').toLowerCase().replace(/[^a-z0-9]/g, ''); };
  return frentes.filter(function (f) { return n(titulo).indexOf(n(f)) >= 0; })[0] || titulo.trim();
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
      // Una foto original del celular pesa demasiado para el PDF: se usa su miniatura.
      const a = DriveApp.getFileById(f.archivo);
      const img = a.getSize() <= 6e5 && /^image\/(jpeg|png)$/.test(a.getMimeType()) ? a.getBlob() : a.getThumbnail();
      celdas.push('<td style="width:33%;text-align:center;vertical-align:top;padding:4px">' + (img ?
        '<img src="data:' + img.getContentType() + ';base64,' + Utilities.base64Encode(img.getBytes()) + '" style="max-width:215px;max-height:215px">' :
        '<a href="' + esc_(a.getUrl()) + '">Ver foto en Drive</a>') + '<br>Turno ' + f.turno + ' - ' + esc_(f.frente) + '</td>');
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
