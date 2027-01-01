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

/* ---------- Generado por construir.js: logos, banners y página ---------- */
// Logos incrustados: los usan la página y el PDF.
const LOGO_PACASMAYO = 'data:image/png;base64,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';
const LOGO_MANPOWER = 'data:image/png;base64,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';
// Banners del formulario. Los generan imagenes/generar.js y imagenes/empaquetar.py.
const BANNERS = {
  inicio: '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',
  granel: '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',
  bigbag: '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',
  stock: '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',
  reproceso: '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',
  personal: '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',
  orden: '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',
};
const PAGINA = "<!DOCTYPE html>\n<html lang=\"es\">\n<head>\n<base target=\"_top\">\n<meta charset=\"utf-8\">\n<style>\n:root{--tinta:#2f2d30;--gris:#66646a;--linea:#d5d5da;--fondo:#f0f0f2;--rojo:#d4242b;--azul:#2f5f9e}\n*{box-sizing:border-box}\n[hidden]{display:none!important}\nbody{margin:0;background:var(--fondo);color:var(--tinta);font:16px/1.4 \"Segoe UI\",Roboto,Arial,sans-serif}\nheader{background:#fff;border-bottom:3px solid var(--rojo)}\nheader div{max-width:720px;margin:auto;padding:10px 16px;display:flex;justify-content:space-between;align-items:center}\nheader img:first-child{height:40px}header img:last-child{height:58px}\nmain{max-width:720px;margin:auto;padding:16px 16px 110px}\nh1{font-size:22px;margin:4px 0 16px}\nsection{background:#fff;border:1px solid var(--linea);border-radius:8px;padding:16px;margin-bottom:14px}\nh2{font-size:18px;margin:0}\n.nota{color:var(--gris);font-size:14px;margin:2px 0 10px}\nlabel.c{display:block;font-weight:600;margin:12px 0 4px}\ninput,select,textarea{width:100%;font:inherit;padding:11px;border:1px solid #8d8b92;border-radius:6px;background:#fff;color:inherit}\n:focus-visible{outline:3px solid #8db4e6;outline-offset:1px}\ninput.mal{border:2px solid var(--rojo);background:#fff3f3}\ntable{width:100%;border-collapse:collapse}\nth{font-size:14px;text-align:center;color:var(--gris);font-weight:600;padding:4px;vertical-align:bottom}\ntd{padding:4px}td:first-child,th:first-child{text-align:left;padding-left:0}td:last-child,th:last-child{padding-right:0}\ntd:first-child{font-weight:600}\ntd input{text-align:center;min-width:64px}\n.dos td:not(:first-child){width:30%}.tres td:not(:first-child){width:23%}.uno td:not(:first-child){width:40%}\n.turnos{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;border:0;padding:0;margin:0}\n.turnos input{position:absolute;opacity:0;width:1px}\n.turnos label span{display:block;text-align:center;padding:12px;border:1px solid #8d8b92;border-radius:6px;font-weight:600;cursor:pointer}\n.turnos small{display:block;font-weight:400;font-size:13px}\n.turnos input:checked+span{background:var(--tinta);color:#fff;border-color:var(--tinta)}\n.turnos input:focus-visible+span{outline:3px solid #8db4e6}\n.aviso{background:#fff6dd;border-left:4px solid #c98a00;padding:10px;margin-top:12px;font-size:15px}\n.error{color:#a5141a;font-weight:600;margin:10px 0 0}\nbutton{font:inherit;font-weight:600;padding:13px 18px;border-radius:6px;border:1px solid var(--tinta);background:#fff;color:var(--tinta);cursor:pointer}\nbutton.p{background:var(--rojo);border-color:var(--rojo);color:#fff}\nbutton:disabled{opacity:.55;cursor:default}\n.barra{position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:1px solid var(--linea)}\n.barra div{max-width:720px;margin:auto;padding:10px 16px}.barra button{width:100%}\ndialog{border:0;border-radius:10px;padding:20px;width:min(480px,calc(100vw - 24px));max-height:88vh;color:inherit}\ndialog::backdrop{background:rgba(30,30,34,.55)}\ndl{display:grid;grid-template-columns:1fr auto;gap:6px 12px;margin:14px 0}dt{color:var(--gris)}dd{margin:0;font-weight:600;text-align:right}\n.frente{border-top:1px solid var(--linea);padding:12px 0}.frente:last-child{padding-bottom:0}\n.hecho{display:flex;align-items:center;gap:10px;font-weight:600;min-height:32px}.hecho input{width:24px;height:24px;margin:0;accent-color:var(--tinta)}\n.fotos{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px}.fotos div{width:96px}\n.fotos img{width:96px;height:96px;object-fit:cover;border-radius:6px;display:block}.fotos button{width:96px;padding:6px;font-size:14px;margin-top:4px}\n.subir{display:flex;gap:8px;margin-top:8px}.subir button{flex:1;padding:10px;font-size:15px}\n.bot{display:flex;flex-direction:column;gap:8px;margin-top:16px}\n</style>\n</head>\n<body>\n<header><div><img src=\"<?!= logoPacasmayo ?>\" alt=\"Cementos Pacasmayo\"><img src=\"<?!= logoManpower ?>\" alt=\"Manpower\"></div></header>\n\n<main>\n  <section id=\"acceso\">\n    <h1>Reporte de despachos y reprocesos</h1>\n    <form id=\"fPin\">\n      <label class=\"c\" for=\"pin\">PIN de acceso</label>\n      <input id=\"pin\" inputmode=\"numeric\" autocomplete=\"off\" required>\n      <p class=\"error\" id=\"ePin\" role=\"alert\"></p>\n      <button class=\"p\" id=\"bPin\">Entrar</button>\n    </form>\n  </section>\n\n  <form id=\"form\" hidden novalidate>\n    <h1>Reporte de despachos y reprocesos</h1>\n    <section>\n      <h2>Datos del turno</h2>\n      <label class=\"c\" for=\"fecha\">Fecha</label>\n      <input type=\"date\" id=\"fecha\">\n      <p class=\"nota\">El turno C se registra con la fecha en que empezó (11 pm).</p>\n      <fieldset class=\"turnos\"><legend class=\"c\" style=\"font-weight:600;margin-bottom:4px\">Turno</legend>\n        <label><input type=\"radio\" name=\"turno\" value=\"A\"><span>A<small>7 am - 3 pm</small></span></label>\n        <label><input type=\"radio\" name=\"turno\" value=\"B\"><span>B<small>3 - 11 pm</small></span></label>\n        <label><input type=\"radio\" name=\"turno\" value=\"C\"><span>C<small>11 pm - 7 am</small></span></label>\n      </fieldset>\n      <label class=\"c\" for=\"reporta\">Nombre de quien reporta</label>\n      <input id=\"reporta\" maxlength=\"80\" autocomplete=\"name\">\n      <div class=\"aviso\" id=\"cambio\" role=\"status\" hidden></div>\n      <div class=\"aviso\" id=\"ya\" hidden></div>\n    </section>\n    <div id=\"secciones\"></div>\n    <section>\n      <h2><label for=\"obs\">Observaciones</label></h2>\n      <p class=\"nota\">Paradas, demoras o incidentes. Si no hubo movimiento, indícalo aquí.</p>\n      <textarea id=\"obs\" rows=\"3\" maxlength=\"500\"></textarea>\n    </section>\n    <div class=\"barra\"><div><button class=\"p\">Revisar reporte</button><p class=\"error\" id=\"eForm\" role=\"alert\" hidden></p></div></div>\n  </form>\n\n  <section id=\"listo\" hidden>\n    <h1>Reporte enviado</h1>\n    <p id=\"msgListo\"></p>\n    <button id=\"otro\">Llenar otro reporte</button>\n  </section>\n</main>\n\n<dialog id=\"dlg\" aria-labelledby=\"dT\">\n  <h2 id=\"dT\"></h2><div id=\"dC\"></div>\n  <p class=\"error\" id=\"eDlg\" role=\"alert\"></p>\n  <div class=\"bot\" id=\"dB\"></div>\n</dialog>\n\n<script>\nconst $ = id => document.getElementById(id);\nconst memoria = {\n  leer(k) { try { return localStorage.getItem('rd_' + k) || ''; } catch (e) { return ''; } },\n  poner(k, v) { try { localStorage.setItem('rd_' + k, v); } catch (e) {} },\n  quitar(k) { try { localStorage.removeItem('rd_' + k); } catch (e) {} }\n};\nconst servidor = (fn, ...a) => new Promise((ok, mal) => google.script.run\n  .withSuccessHandler(ok).withFailureHandler(e => mal(new Error(String(e && e.message || e).replace(/^(\\w*Error|Exception): /, '')))) [fn](...a));\nconst crear = (tag, props, ...hijos) => { const e = Object.assign(document.createElement(tag), props); e.append(...hijos); return e; };\nconst nuevoId = () => Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 10);\nlet pin = '', base = null, envioId = nuevoId(), ocupado = false, desfase = 0;\n\n/* ---- Fechas en hora de Lima (UTC-5), según el reloj del servidor ---- */\nconst fechaLima = dias => new Date(Date.now() + desfase - 5 * 36e5 - dias * 864e5).toISOString().slice(0, 10);\nconst hoy = () => fechaLima(0), minima = () => fechaLima(base.dias);\nconst noEmpieza = (f, t) => Date.parse(f + 'T' + base.inicio[t] + ':00-05:00') > Date.now() + desfase;\n\n/* ---- Acceso ---- */\nasync function entrar(p) {\n  $('bPin').disabled = true; $('bPin').textContent = 'Entrando…'; $('ePin').textContent = '';\n  try {\n    base = await servidor('iniciar', p);\n    desfase = base.ahora - Date.now();\n    pin = p; memoria.poner('pin', p);\n    armar(); restaurar(); avisoYa();\n    $('acceso').hidden = true; $('form').hidden = false;\n  } catch (e) { $('ePin').textContent = e.message; }\n  $('bPin').disabled = false; $('bPin').textContent = 'Entrar';\n}\n$('fPin').onsubmit = e => { e.preventDefault(); entrar($('pin').value.trim()); };\n\n/* ---- Formulario ---- */\nfunction tabla(s, conceptos, subs, cabeceras) {\n  const cols = subs || [''];\n  const t = crear('table', { className: ['', 'uno', 'dos', 'tres'][cols.length] });\n  if (cabeceras) t.append(crear('tr', {}, crear('th', {}), ...cabeceras.map(c => crear('th', { textContent: c, scope: 'col' }))));\n  conceptos.forEach(c => t.append(crear('tr', {}, crear('td', { textContent: s === 'avance' ? 'Bolsones reprocesados' : c }), ...cols.map((p, i) => {\n    const inp = crear('input', { inputMode: s === 'granel' ? 'decimal' : 'numeric', placeholder: '0', autocomplete: 'off' });\n    Object.assign(inp.dataset, { s, c, p });\n    inp.setAttribute('aria-label', c + (cabeceras ? ', ' + cabeceras[i] : ''));\n    return crear('td', {}, inp);\n  }))));\n  return t;\n}\n/* ---- Orden y limpieza: casilla y fotos por frente ---- */\nlet fotos = []; // { id, frente, datos (base64), subida }\nfunction limpieza(frente) {\n  const casilla = crear('input', { type: 'checkbox' });\n  Object.assign(casilla.dataset, { s: 'orden', c: frente, p: '' });\n  const lista = crear('div', { className: 'fotos' }), err = crear('p', { className: 'error' }), botones = crear('div', { className: 'subir' });\n  err.setAttribute('role', 'alert');\n  const pintar = () => {\n    const mias = fotos.filter(f => f.frente === frente);\n    lista.replaceChildren(...mias.map((f, i) => crear('div', {}, crear('img', { src: 'data:image/jpeg;base64,' + f.datos, alt: 'Foto ' + (i + 1) + ' de ' + frente }),\n      crear('button', { type: 'button', textContent: 'Quitar', onclick: () => { fotos = fotos.filter(x => x !== f); err.textContent = ''; pintar(); } }))));\n    if (mias.length) casilla.checked = true;\n    casilla.disabled = mias.length > 0; // para desmarcar, primero se quitan las fotos\n    botones.hidden = mias.length >= base.maxFotos;\n    guardar();\n  };\n  const boton = (texto, camara) => {\n    const arch = crear('input', { type: 'file', accept: 'image/*', hidden: true, multiple: !camara });\n    if (camara) arch.setAttribute('capture', 'environment');\n    arch.onchange = async () => {\n      const elegidas = [...arch.files]; arch.value = ''; err.textContent = '';\n      for (const a of elegidas) {\n        if (fotos.filter(f => f.frente === frente).length >= base.maxFotos) { err.textContent = 'Máximo ' + base.maxFotos + ' fotos por frente.'; break; }\n        try { const datos = await reducir(a); fotos.push({ id: nuevoId(), frente, datos }); } catch (e) { err.textContent = 'No se pudo leer esa foto. Prueba con otra.'; }\n      }\n      pintar();\n    };\n    const b = crear('button', { type: 'button', textContent: texto, onclick: () => arch.click() });\n    b.setAttribute('aria-label', texto + ', ' + frente);\n    return [b, arch];\n  };\n  botones.append(...boton('Tomar foto', true), ...boton('Elegir de galería', false));\n  return crear('div', { className: 'frente' }, crear('label', { className: 'hecho' }, casilla, frente), lista, botones, err);\n}\n/** Reduce la foto a 1024 px para que suba rápido con datos móviles. */\nasync function reducir(archivo) {\n  const url = URL.createObjectURL(archivo), img = new Image();\n  try {\n    img.src = url; await img.decode();\n    const k = Math.min(1, 1024 / Math.max(img.naturalWidth, img.naturalHeight)), c = document.createElement('canvas');\n    c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);\n    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);\n    return c.toDataURL('image/jpeg', .65).split(',')[1];\n  } finally { URL.revokeObjectURL(url); }\n}\nfunction armar() {\n  fotos = [];\n  const L = base.listas, bol = ['Bolsón 083', 'Bolsón 161 (1,5 TM)'];\n  const sec = (titulo, nota, ...cont) => crear('section', {}, crear('h2', { textContent: titulo }), crear('p', { className: 'nota', textContent: nota }), ...cont);\n  const ubi = crear('select', { id: 'ubicacion' }, ...L['Ubicaciones'].map(u => crear('option', { value: u, textContent: u })));\n  $('secciones').replaceChildren(\n    sec('Granel / Bombona', 'Toneladas despachadas por manga.', tabla('granel', L['Mangas'], null, ['Toneladas'])),\n    sec('Producción Big Bag', 'Bolsones producidos en este turno, por tipo de cemento.', tabla('bigbag', L['Cementos'], base.bolsones, bol)),\n    sec('Stock Big Bag', 'Bolsones que había en el almacén al empezar tu turno, antes de producir. Con este conteo se calcula el despacho.',\n      crear('label', { className: 'c', htmlFor: 'ubicacion', textContent: 'Ubicación' }), ubi, tabla('stock', L['Cementos'], base.bolsones, bol),\n      crear('label', { className: 'hecho', style: 'margin-top:10px' }, crear('input', { type: 'checkbox', id: 'sinStock' }), 'Conté y no había stock')),\n    sec('Generación de reprocesos', 'Bolsones que pasaron a reproceso en el turno, según la causa.', tabla('gen', L['Causas de reproceso'], null, ['Bolsones'])),\n    sec('Avance de reproceso', 'Bolsones ya reprocesados en el turno.', tabla('avance', ['Avance'])),\n    sec('Personal', 'Número de personas por frente.', tabla('personal', L['Frentes'], base.roles, base.roles)),\n    sec('Orden y limpieza', 'Marca los frentes donde se realizó y adjunta hasta ' + base.maxFotos + ' fotos por frente.', ...L['Frentes de limpieza'].map(limpieza)));\n  $('fecha').min = minima(); $('fecha').max = hoy(); $('fecha').value = hoy(); $('cambio').hidden = true;\n}\nconst campos = () => [...document.querySelectorAll('#secciones input[data-s]')];\nconst turno = () => (document.querySelector('[name=turno]:checked') || {}).value || '';\nfunction valor(i) { // null = inválido\n  if (i.type === 'checkbox') return i.checked ? 1 : 0;\n  const t = i.value.trim();\n  if (!t) return 0;\n  if (i.dataset.s === 'granel') return /^\\d{1,4}([.,]\\d{1,2})?$/.test(t) ? Number(t.replace(',', '.')) : null;\n  return /^\\d{1,4}$/.test(t) ? Number(t) : null;\n}\nfunction marcar(i) { const mal = valor(i) === null; i.classList.toggle('mal', mal); i.setAttribute('aria-invalid', mal); return mal; }\nfunction avisoYa() {\n  const por = base.enviados[$('fecha').value + turno()];\n  $('ya').hidden = !por;\n  if (por) $('ya').textContent = 'Este turno ya tiene reporte de ' + por.join(', ') + '. Al enviar podrás corregirlo o agregar lo que falta.';\n}\nfunction guardar() {\n  memoria.poner('nombre', $('reporta').value);\n  memoria.poner('borrador', JSON.stringify({ id: envioId, fecha: $('fecha').value, turno: turno(), obs: $('obs').value, ubi: $('ubicacion').value, sinStock: $('sinStock').checked,\n    v: campos().filter(i => i.type === 'checkbox' ? i.checked : i.value).map(i => [i.dataset.s, i.dataset.c, i.dataset.p, i.value]) }));\n}\nfunction restaurar() {\n  $('reporta').value = memoria.leer('nombre');\n  let b; try { b = JSON.parse(memoria.leer('borrador')); } catch (e) { return; }\n  if (b.fecha < minima() || b.fecha > hoy()) return memoria.quitar('borrador');\n  envioId = b.id; $('fecha').value = b.fecha; $('obs').value = b.obs; $('sinStock').checked = b.sinStock === true;\n  if ([...$('ubicacion').options].some(o => o.value === b.ubi)) $('ubicacion').value = b.ubi;\n  const r = document.querySelector('[name=turno][value=\"' + b.turno + '\"]'); if (r) r.checked = true;\n  campos().forEach(i => { const x = b.v.find(v => v[0] === i.dataset.s && v[1] === i.dataset.c && v[2] === i.dataset.p); if (x && i.type === 'checkbox') i.checked = true; else if (x) i.value = x[3]; });\n}\nfunction ajustarFecha() { // ej.: turno C reportado a las 7 am corresponde a ayer\n  const mueve = $('fecha').value === hoy() && turno() && noEmpieza(hoy(), turno());\n  $('cambio').hidden = !mueve;\n  if (!mueve) return;\n  $('fecha').value = fechaLima(1);\n  $('cambio').textContent = 'El turno ' + turno() + ' de hoy aún no empieza. Se puso la fecha de ayer, ' + fechaPe(fechaLima(1)) + '.';\n}\n$('form').addEventListener('input', e => { if (e.target.name === 'turno') ajustarFecha(); if (e.target.dataset.s) marcar(e.target); if (e.target.dataset.s === 'stock' && valor(e.target)) $('sinStock').checked = false; error(''); avisoYa(); guardar(); });\nfunction error(m, foco) { $('eForm').textContent = m; $('eForm').hidden = !m; if (foco) { foco.focus(); foco.scrollIntoView({ block: 'center' }); } }\n\n/* ---- Revisión y envío ---- */\n$('form').onsubmit = e => {\n  e.preventDefault();\n  const f = $('fecha').value;\n  if (!f || f < minima() || f > hoy()) return error('Revisa la fecha.', $('fecha'));\n  if (!turno()) return error('Selecciona el turno.', document.querySelector('[name=turno]'));\n  if (noEmpieza(f, turno())) return error('El turno ' + turno() + ' de esa fecha todavía no empieza. Revisa la fecha.', $('fecha'));\n  if ($('reporta').value.trim().length < 3) return error('Escribe el nombre de quien reporta.', $('reporta'));\n  const mal = campos().filter(marcar)[0];\n  if (mal) return error(mal.dataset.s === 'granel' ? 'Usa solo números, con máximo 2 decimales y sin separador de miles.' : 'Usa solo números enteros.', mal);\n  const items = campos().map(i => ({ s: i.dataset.s, c: i.dataset.c, p: i.dataset.p, v: valor(i) })).filter(i => i.v > 0);\n  const sinStock = $('sinStock').checked;\n  if (sinStock && items.some(i => i.s === 'stock')) return error('Marcaste que no había stock, pero hay cantidades en esa sección.', $('sinStock'));\n  if (!items.length && !sinStock && !$('obs').value.trim()) return error('No hay datos. Si no hubo movimiento, indícalo en Observaciones.', $('obs'));\n  error('');\n  revisar({ id: envioId, fecha: f, turno: turno(), reporta: $('reporta').value, obs: $('obs').value, ubicacion: $('ubicacion').value, sinStock, items });\n};\nfunction dialogo(titulo, contenido, botones) {\n  $('dT').textContent = titulo; $('dC').replaceChildren(...contenido); $('eDlg').textContent = '';\n  $('dB').replaceChildren(...botones.map(([t, fn, p]) => crear('button', { type: 'button', textContent: t, className: p ? 'p' : '', onclick: fn })));\n  if (!$('dlg').open) $('dlg').showModal();\n}\nconst cerrar = () => $('dlg').close();\n$('dlg').addEventListener('cancel', e => { if (ocupado) e.preventDefault(); });\nconst fechaPe = f => f.split('-').reverse().join('/');\nfunction revisar(d) {\n  const tot = (s, p) => Math.round(d.items.filter(i => i.s === s && (!p || i.p === p)).reduce((a, i) => a + i.v, 0) * 100) / 100;\n  const filas = [['Fecha y turno', fechaPe(d.fecha) + ' - ' + d.turno], ['Granel / Bombona', tot('granel') + ' TM'],\n    ['Producción 083', tot('bigbag', '083')], ['Producción 161', tot('bigbag', '161')],\n    ...(d.sinStock || tot('stock') ? [['Stock inicial 083', tot('stock', '083')], ['Stock inicial 161', tot('stock', '161')]] : [['Stock inicial', 'Sin conteo']]),\n    ['Reproceso generado', tot('gen')], ['Reproceso avanzado', tot('avance')], ['Personal', tot('personal')],\n    ['Orden y limpieza', tot('orden') + (tot('orden') === 1 ? ' frente, ' : ' frentes, ') + fotos.length + (fotos.length === 1 ? ' foto' : ' fotos')]];\n  dialogo('Confirma los totales', [crear('dl', {}, ...filas.flatMap(([a, b]) => [crear('dt', { textContent: a }), crear('dd', { textContent: b })]))],\n    [['Enviar reporte', () => enviar(d, ''), true], ['Volver a editar', cerrar]]);\n}\nasync function enviar(d, modo) {\n  if (ocupado) return;\n  ocupado = true;\n  const bs = [...$('dB').children], txt = bs[0].textContent;\n  bs.forEach(b => b.disabled = true); bs[0].textContent = 'Enviando…'; $('eDlg').textContent = '';\n  try {\n    const r = await servidor('enviarReporte', pin, d, modo);\n    ocupado = false;\n    if (r.estado === 'existe') {\n      return dialogo('Este turno ya tiene reporte', [crear('p', { textContent: 'Lo envió: ' + r.por.join(', ') + '. ¿Qué quieres hacer con el tuyo?' }),\n        crear('p', { className: 'nota', textContent: 'Reemplazar anula todo lo enviado antes en este turno, también sus fotos. Sumar agrega tus cantidades a las que ya existen, salvo el stock: ahí vale tu conteo si lo llenaste.' })],\n        [['Reemplazar el anterior', () => enviar(d, 'reemplazar'), true], ['Sumar al anterior', () => enviar(d, 'sumar')], ['Volver a editar', cerrar]]);\n    }\n    const k = d.fecha + d.turno;\n    base.enviados[k] = modo === 'sumar' ? (base.enviados[k] || []).concat(d.reporta) : [d.reporta];\n    memoria.quitar('borrador'); envioId = nuevoId();\n    subirFotos(d, r);\n  } catch (e) {\n    ocupado = false;\n    bs.forEach(b => b.disabled = false); bs[0].textContent = txt;\n    $('eDlg').textContent = e.message + ' Tus datos siguen aquí; puedes reintentar.';\n  }\n}\n/** El reporte ya está guardado: si una foto falla, solo se reintentan las que faltan. */\nasync function subirFotos(d, r) {\n  const faltan = fotos.filter(f => !f.subida);\n  if (!fotos.length) return final(d, r, 0);\n  ocupado = true;\n  const avance = crear('p', {});\n  avance.setAttribute('role', 'status');\n  dialogo('Subiendo fotos', [avance], []);\n  try {\n    for (const [i, f] of faltan.entries()) {\n      avance.textContent = 'Foto ' + (i + 1) + ' de ' + faltan.length + '. No cierres la página.';\n      await servidor('adjuntarFoto', pin, r.id, { id: f.id, frente: f.frente, datos: f.datos });\n      f.subida = true;\n    }\n    avance.textContent = 'Generando el PDF…';\n    r.pdf = (await servidor('terminarFotos', pin, r.id)).pdf;\n    final(d, r, 0);\n  } catch (e) {\n    const n = fotos.filter(f => !f.subida).length;\n    dialogo(n ? 'Faltan fotos por subir' : 'Falta actualizar el PDF', [crear('p', { textContent: 'El reporte ya está guardado' + (n ? ', pero faltan ' + n + ' de ' + fotos.length + ' fotos.' : ' con sus fotos.') })],\n      [['Reintentar', () => subirFotos(d, r), true], ['Terminar así', async () => {\n        $('dB').querySelectorAll('button').forEach(b => b.disabled = true);\n        if (n < fotos.length) await servidor('terminarFotos', pin, r.id).then(x => { r.pdf = x.pdf; }, () => { r.pdf = false; });\n        final(d, r, n);\n      }]]);\n    $('eDlg').textContent = e.message;\n  }\n}\nfunction final(d, r, sinSubir) {\n  ocupado = false; cerrar();\n  $('msgListo').textContent = 'Turno ' + d.turno + ' del ' + fechaPe(d.fecha) + ' registrado. Código: ' + r.id +\n    (r.pdf ? '' : '. Los datos quedaron guardados, pero el PDF no se generó: avisa a Pacasmayo.') + (sinSubir ? ' Quedaron ' + sinSubir + ' fotos sin subir.' : '');\n  $('form').hidden = true; $('listo').hidden = false; scrollTo(0, 0);\n}\n$('otro').onclick = () => {\n  const n = $('reporta').value; $('form').reset(); armar(); $('reporta').value = n; avisoYa();\n  $('listo').hidden = true; $('form').hidden = false; scrollTo(0, 0);\n};\nif (memoria.leer('pin')) { $('pin').value = memoria.leer('pin'); entrar($('pin').value); }\n</script>\n</body>\n</html>\n";
