/**
 * ============================================================
 *  08_Inscripciones.gs — MÓDULO DE ACTIVIDADES GRUPALES
 *  (Clases mensuales · Cursos · Talleres)
 *
 *  No toca el motor de turnos. Agrega 3 pestañas:
 *    • Catálogo      — actividades publicadas (con cupo y cobro)
 *    • Inscripciones — quién se anotó a qué
 *    • Cobros        — un renglón por pago (mensual / cuota / único)
 * ============================================================
 */

// Nombres de las pestañas del módulo (no chocan con las de turnos)
const NOM_MOD = {
  CATALOGO: 'Catálogo',
  INSCRIPCIONES: 'Inscripciones',
  COBROS: 'Cobros'
};

const TIPOS_ACT = ['Clase', 'Curso', 'Taller'];
const COBRO = ['Mensual', 'Cuotas', 'Único'];

const COLS_CATALOGO = [
  'ID', 'Tipo', 'Actividad', 'Profesor', 'Espacio',
  'Día', 'Hora', 'Duración (min)', 'Fecha inicio', 'Fecha fin',
  'Cupo', 'Cobro', 'Precio', 'Activo', 'EventoID', 'Notas', 'Link'
];

const COLS_INSCRIPCIONES = [
  'ID', 'Creado', 'ActividadID', 'Actividad', 'Tipo',
  'Cliente', 'Email', 'Teléfono', 'Estado', 'Origen', 'Notas'
];

const COLS_COBROS = [
  'ID', 'Fecha', 'InscripciónID', 'Cliente', 'Actividad', 'Período', 'Monto $', 'Medio', 'Notas'
];

const ESTADOS_INS = {
  ACTIVA: 'Activa',
  ESPERA: 'Lista de espera',
  BAJA: 'Baja',
  FINALIZADA: 'Finalizada'
};

/* ============================================================
 *  Setup de las pestañas del módulo
 * ============================================================ */

function setupModuloActividades() {
  const ss = ss_();
  crearPestaniaMod_(ss, NOM_MOD.CATALOGO, COLS_CATALOGO, [
    ['', 'Clase', 'Yoga integral', 'Javiera Weingreen', 'Sala 2', 'Lunes', '18:00', 60, '', '', 12, 'Mensual', 45000, 'SI', '', '', 'https://centrokaylash.ar/yoga/'],
    ['', 'Taller', 'Mindfulness', 'Carina Zof', 'Sala 1', '', '', 90, '2026-07-05', '', 15, 'Único', 8000, 'SI', '', '', 'https://centrokaylash.ar/mindfulness/'],
    ['', 'Curso', 'Tarot evolutivo', 'Ivana Zappettini', 'Sala 1', 'Miércoles', '19:00', 120, '2026-08-01', '2026-12-01', 20, 'Cuotas', 80000, 'SI', '', '4 meses', 'https://centrokaylash.ar/tarot-curso/']
  ]);
  crearPestaniaMod_(ss, NOM_MOD.INSCRIPCIONES, COLS_INSCRIPCIONES, []);
  crearPestaniaMod_(ss, NOM_MOD.COBROS, COLS_COBROS, []);

  // Asignar IDs a las filas de ejemplo del catálogo que no lo tengan
  asignarIdsCatalogo_();

  SpreadsheetApp.getUi().alert(
    'Módulo de Actividades creado ✅\n\n' +
    'Pestañas nuevas: Catálogo, Inscripciones, Cobros.\n\n' +
    '1) Cargá tus clases/cursos/talleres en "Catálogo" (las filas de ejemplo se editan o borran).\n' +
    '2) Desde el menú podés generar los eventos en Calendar y abrir la vista de inscripción.\n\n' +
    'El cliente se inscribe en: <URL de la web app>?vista=actividades'
  );
}

function crearPestaniaMod_(ss, nombre, headers, ejemplos) {
  let sh = ss.getSheetByName(nombre);
  if (sh) return;
  sh = ss.insertSheet(nombre);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#E1F5E1');
  if (ejemplos.length) {
    sh.getRange(2, 1, ejemplos.length, headers.length).setValues(
      ejemplos.map(f => { while (f.length < headers.length) f.push(''); return f; })
    );
  }
  sh.setFrozenRows(1);
  if (nombre === NOM_MOD.CATALOGO) {
    sh.getRange('G:G').setNumberFormat('@');      // Hora como texto
    sh.getRange('I:J').setNumberFormat('@');      // Fecha inicio y fin como texto
  }
}

/** Pone un ID a cada fila del catálogo que no tenga (ej: ACT-0001). */
function asignarIdsCatalogo_() {
  const sh = hoja_(NOM_MOD.CATALOGO);
  const datos = sh.getDataRange().getValues();
  let max = 0;
  for (let i = 1; i < datos.length; i++) {
    const m = String(datos[i][0]).match(/ACT-(\d+)/);
    if (m) max = Math.max(max, Number(m[1]));
  }
  for (let i = 1; i < datos.length; i++) {
    if (datos[i][2] && !datos[i][0]) { // tiene Actividad pero no ID
      max++;
      sh.getRange(i + 1, 1).setValue('ACT-' + ('000' + max).slice(-4));
    }
  }
}

/* ============================================================
 *  Lógica de catálogo, cupos e inscripciones
 * ============================================================ */

function actividadPorId_(id) {
  return leerTabla_(NOM_MOD.CATALOGO).find(a => String(a['ID']).trim() === String(id).trim());
}

/** Inscripciones activas (cuentan para el cupo) de una actividad. */
function inscriptosActivos_(actividadId) {
  return leerTabla_(NOM_MOD.INSCRIPCIONES).filter(i =>
    String(i['ActividadID']).trim() === String(actividadId).trim() &&
    i['Estado'] === ESTADOS_INS.ACTIVA);
}

function cuposRestantes_(actividad) {
  const cupo = Number(actividad['Cupo']) || 0;
  if (!cupo) return 9999; // sin cupo definido = sin límite
  return Math.max(0, cupo - inscriptosActivos_(actividad['ID']).length);
}

/**
 * Inscribe a un cliente. datos = { actividadId, cliente, email, telefono, notas, origen }
 * Si no hay cupo, queda en lista de espera. Devuelve {id, estado, actividad}.
 */
function inscribir_(datos, esAdmin) {
  ['actividadId', 'cliente'].forEach(k => {
    if (!datos[k] || !String(datos[k]).trim()) throw new Error('Falta el dato: ' + k);
  });
  if (!esAdmin && !validarEmail_(datos.email)) throw new Error('Necesitamos un email válido para confirmar la inscripción.');
  if (datos.email && !validarEmail_(datos.email)) throw new Error('El email no parece válido.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('El sistema está ocupado, probá de nuevo en unos segundos.');
  try {
    const act = actividadPorId_(datos.actividadId);
    if (!act) throw new Error('Actividad no encontrada.');
    if (String(act['Activo']).toUpperCase() !== 'SI') throw new Error('Esa actividad no está disponible para inscripción.');

    // Evitar doble inscripción activa del mismo email a la misma actividad
    if (datos.email) {
      const yaAnotado = leerTabla_(NOM_MOD.INSCRIPCIONES).some(i =>
        String(i['ActividadID']).trim() === String(act['ID']).trim() &&
        String(i['Email']).trim().toLowerCase() === String(datos.email).trim().toLowerCase() &&
        [ESTADOS_INS.ACTIVA, ESTADOS_INS.ESPERA].includes(i['Estado']));
      if (yaAnotado) throw new Error('Ya figurás inscripto/a en esta actividad.');
    }

    const hayCupo = cuposRestantes_(act) > 0;
    const estado = hayCupo ? ESTADOS_INS.ACTIVA : ESTADOS_INS.ESPERA;
    const id = 'INS-' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMdd') + '-' + Math.random().toString(36).slice(2, 6).toUpperCase();

    hoja_(NOM_MOD.INSCRIPCIONES).appendRow([
      id, new Date(), act['ID'], act['Actividad'], act['Tipo'],
      datos.cliente, datos.email || '', datos.telefono || '', estado,
      datos.origen || 'web', datos.notas || ''
    ]);

    notificarInscripcion_(act, datos, estado);
    log_('inscripcion', id + ' | ' + datos.cliente + ' → ' + act['Actividad'] + ' (' + estado + ')');
    return { id: id, estado: estado, actividad: act['Actividad'], tipo: act['Tipo'] };
  } finally {
    lock.releaseLock();
  }
}

function notificarInscripcion_(act, datos, estado) {
  const centro = configVal_('NOMBRE_CENTRO', 'el centro');
  // Aviso a la dueña
  const mailD = configVal_('MAIL_DUENIA', '');
  if (validarEmail_(mailD) && datos.origen !== 'admin') {
    try {
      MailApp.sendEmail(mailD, '📝 Inscripción: ' + datos.cliente + ' → ' + act['Actividad'] + ' (' + estado + ')',
        act['Tipo'] + ': ' + act['Actividad'] + '\nProfesor: ' + act['Profesor'] +
        '\nCliente: ' + datos.cliente + ' | ' + (datos.email || 's/mail') + ' | ' + (datos.telefono || 's/tel') +
        '\nEstado: ' + estado);
    } catch (e) { log_('error_mail_insc', String(e)); }
  }
  // Confirmación al cliente
  if (validarEmail_(datos.email)) {
    try {
      const cuando = act['Día'] ? (act['Día'] + ' ' + act['Hora']) : (act['Fecha inicio'] ? normFecha_(act['Fecha inicio']) : 'a coordinar');
      const txtEstado = estado === ESTADOS_INS.ACTIVA
        ? 'Quedaste inscripto/a 🎉'
        : 'Por el momento no hay cupo: quedaste en lista de espera. Te avisamos si se libera un lugar.';
      MailApp.sendEmail({
        to: datos.email,
        subject: 'Inscripción a ' + act['Actividad'] + ' — ' + centro,
        htmlBody:
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6">' +
          '<p>Hola ' + escaparHtml_(String(datos.cliente).split(' ')[0]) + ',</p>' +
          '<p>' + txtEstado + '</p>' +
          '<p><b>' + escaparHtml_(act['Tipo']) + ': ' + escaparHtml_(act['Actividad']) + '</b><br>' +
          'Profesor/a: ' + escaparHtml_(act['Profesor']) + '<br>' +
          'Cuándo: ' + escaparHtml_(cuando) + '</p>' +
          '<p style="color:#888;font-size:12px">' + escaparHtml_(centro) + '</p></div>'
      });
    } catch (e) { log_('error_mail_insc_cli', String(e)); }
  }
}

/* ============================================================
 *  Eventos en Calendar para las actividades del catálogo
 * ============================================================ */

function generarEventosCatalogo() {
  const ui = SpreadsheetApp.getUi();
  // Calendario propio para actividades grupales
  let calId = configVal_('CALENDARIO_ACTIVIDADES_ID', '');
  if (!calId) {
    const cal = CalendarApp.createCalendar(configVal_('NOMBRE_CENTRO', 'Centro') + ' — Actividades (Clases/Cursos/Talleres)');
    calId = cal.getId();
    setConfigVal_('CALENDARIO_ACTIVIDADES_ID', calId);
  }
  const cal = CalendarApp.getCalendarById(calId);
  const sh = hoja_(NOM_MOD.CATALOGO);
  let creados = 0;

  leerTabla_(NOM_MOD.CATALOGO).forEach(a => {
    if (String(a['Activo']).toUpperCase() !== 'SI') return;
    if (a['EventoID']) return; // ya tiene evento
    try {
      const dur = Number(a['Duración (min)']) || 60;
      let ev = null;

      if (a['Tipo'] === 'Clase' && a['Día'] && a['Hora']) {
        // Evento recurrente semanal
        const diaIdx = DIAS.indexOf(String(a['Día']).trim());
        if (diaIdx < 0) return;
        const arranque = a['Fecha inicio'] ? parseFecha_(normFecha_(a['Fecha inicio'])) : proximoDia_(diaIdx);
        arranque.setMinutes(aMinutos_(a['Hora']));
        const fin = new Date(arranque); fin.setMinutes(fin.getMinutes() + dur);
        const dowMap = [CalendarApp.Weekday.SUNDAY, CalendarApp.Weekday.MONDAY, CalendarApp.Weekday.TUESDAY,
                        CalendarApp.Weekday.WEDNESDAY, CalendarApp.Weekday.THURSDAY, CalendarApp.Weekday.FRIDAY, CalendarApp.Weekday.SATURDAY];
        const rec = CalendarApp.newRecurrence().addWeeklyRule().onlyOnWeekday(dowMap[diaIdx]);
        if (a['Fecha fin']) {
          try { rec.until(parseFecha_(normFecha_(a['Fecha fin']))); } catch (e) { log_('error_fechafin', String(e)); }
        }
        ev = cal.createEventSeries(a['Tipo'] + ': ' + a['Actividad'] + ' (' + a['Profesor'] + ')', arranque, fin, rec,
          { location: a['Espacio'] || '', description: 'Cupo: ' + a['Cupo'] + ' · ' + (a['Notas'] || '') });
      } else if (a['Fecha inicio']) {
        // Taller o curso: evento único en la fecha de inicio
        const ini = parseFecha_(normFecha_(a['Fecha inicio']));
        if (a['Hora']) ini.setMinutes(aMinutos_(a['Hora']));
        else ini.setHours(10, 0);
        const fin = new Date(ini); fin.setMinutes(fin.getMinutes() + dur);
        ev = cal.createEvent(a['Tipo'] + ': ' + a['Actividad'] + ' (' + a['Profesor'] + ')', ini, fin,
          { location: a['Espacio'] || '', description: 'Cupo: ' + a['Cupo'] + ' · ' + (a['Notas'] || '') });
      }

      if (ev) {
        sh.getRange(a._fila, COLS_CATALOGO.indexOf('EventoID') + 1).setValue(ev.getId());
        creados++;
      }
    } catch (e) { log_('error_evento_act', a['ID'] + ' | ' + String(e)); }
  });

  ui.alert(creados + ' evento(s) creados en el calendario "Actividades" ✅\n\n(Las clases quedan como evento recurrente semanal; talleres y cursos como evento en su fecha de inicio.)');
}

function proximoDia_(diaIdx) {
  const d = new Date(); d.setHours(0, 0, 0, 0);
  while (d.getDay() !== diaIdx) d.setDate(d.getDate() + 1);
  return d;
}

/* ============================================================
 *  Acciones internas (menú) sobre Inscripciones
 * ============================================================ */

function inscripcionDeFilaActiva_() {
  const sh = ss_().getActiveSheet();
  if (sh.getName() !== NOM_MOD.INSCRIPCIONES) throw new Error('Tenés que estar parado en una fila de la pestaña "Inscripciones".');
  const fila = sh.getActiveCell().getRow();
  if (fila < 2) throw new Error('Seleccioná una fila de datos.');
  const id = sh.getRange(fila, 1).getValue();
  if (!id) throw new Error('Esa fila no tiene inscripción.');
  return { fila: fila, id: id, sh: sh };
}

function registrarCobroInscripcionMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ins = inscripcionDeFilaActiva_();
    const datos = leerTabla_(NOM_MOD.INSCRIPCIONES).find(i => String(i['ID']).trim() === String(ins.id).trim());
    const rMonto = ui.prompt('Cobro — ' + datos['Actividad'], 'Monto ($):', ui.ButtonSet.OK_CANCEL);
    if (rMonto.getSelectedButton() !== ui.Button.OK) return;
    const monto = Number(String(rMonto.getResponseText()).replace(/[^\d.,]/g, '').replace(',', '.'));
    if (!monto) { ui.alert('Monto inválido.'); return; }
    const rPer = ui.prompt('Cobro — período', 'Ej: 2026-06 (mes), "Cuota 1/8", o "Pago único"', ui.ButtonSet.OK_CANCEL);
    if (rPer.getSelectedButton() !== ui.Button.OK) return;
    const rMedio = ui.prompt('Cobro — medio', 'Efectivo / Transferencia / MP / Tarjeta…', ui.ButtonSet.OK_CANCEL);
    if (rMedio.getSelectedButton() !== ui.Button.OK) return;

    const idCobro = 'COB-' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMdd') + '-' + Math.random().toString(36).slice(2, 5).toUpperCase();
    hoja_(NOM_MOD.COBROS).appendRow([
      idCobro, new Date(), datos['ID'], datos['Cliente'], datos['Actividad'],
      rPer.getResponseText(), monto, rMedio.getResponseText(), ''
    ]);
    log_('cobro_actividad', idCobro + ' | ' + datos['Cliente'] + ' | $' + monto + ' | ' + rPer.getResponseText());
    ui.alert('Cobro registrado ✅');
  } catch (e) { ui.alert(String(e.message || e)); }
}

function darDeBajaInscripcionMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ins = inscripcionDeFilaActiva_();
    if (ui.alert('¿Dar de baja la inscripción ' + ins.id + '?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    ins.sh.getRange(ins.fila, COLS_INSCRIPCIONES.indexOf('Estado') + 1).setValue(ESTADOS_INS.BAJA);
    // Promover al primero en lista de espera de esa actividad
    const actId = ins.sh.getRange(ins.fila, COLS_INSCRIPCIONES.indexOf('ActividadID') + 1).getValue();
    promoverListaEspera_(actId);
    log_('baja_inscripcion', ins.id);
    ui.alert('Inscripción dada de baja. Si había lista de espera, se promovió al siguiente ✅');
  } catch (e) { ui.alert(String(e.message || e)); }
}

function promoverListaEspera_(actividadId) {
  const sh = hoja_(NOM_MOD.INSCRIPCIONES);
  const enEspera = leerTabla_(NOM_MOD.INSCRIPCIONES)
    .filter(i => String(i['ActividadID']).trim() === String(actividadId).trim() && i['Estado'] === ESTADOS_INS.ESPERA)
    .sort((a, b) => new Date(a['Creado']) - new Date(b['Creado']));
  if (!enEspera.length) return;
  const prim = enEspera[0];
  sh.getRange(prim._fila, COLS_INSCRIPCIONES.indexOf('Estado') + 1).setValue(ESTADOS_INS.ACTIVA);
  const act = actividadPorId_(actividadId);
  if (act && validarEmail_(prim['Email'])) {
    try {
      MailApp.sendEmail(prim['Email'], '¡Se liberó un lugar en ' + act['Actividad'] + '! 🎉',
        'Hola ' + String(prim['Cliente']).split(' ')[0] + ', se liberó un cupo y quedaste inscripto/a en ' +
        act['Actividad'] + '. Te esperamos en ' + configVal_('NOMBRE_CENTRO', 'el centro') + '.');
    } catch (e) { log_('error_mail_promo', String(e)); }
  }
}

function verCuposMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const acts = leerTabla_(NOM_MOD.CATALOGO).filter(a => String(a['Activo']).toUpperCase() === 'SI');
    if (!acts.length) { ui.alert('No hay actividades activas en el Catálogo.'); return; }
    let html = '<div style="font-family:Arial;font-size:13px;line-height:1.7">';
    TIPOS_ACT.forEach(tipo => {
      const delTipo = acts.filter(a => a['Tipo'] === tipo);
      if (!delTipo.length) return;
      html += '<b style="color:#5E35B1">' + tipo + 's</b><br>';
      delTipo.forEach(a => {
        const rest = cuposRestantes_(a);
        const cupo = Number(a['Cupo']) || 0;
        const espera = leerTabla_(NOM_MOD.INSCRIPCIONES).filter(i => String(i['ActividadID']).trim() === String(a['ID']).trim() && i['Estado'] === ESTADOS_INS.ESPERA).length;
        html += '• ' + a['Actividad'] + ' — ' + (cupo ? (rest + '/' + cupo + ' libres') : 'sin límite') +
          (espera ? ' · ' + espera + ' en espera' : '') + '<br>';
      });
      html += '<br>';
    });
    html += '</div>';
    ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(420), 'Cupos por actividad');
  } catch (e) { ui.alert(String(e.message || e)); }
}

/* ============================================================
 *  Recordatorios de pago (actividades Mensual / Cuotas)
 *  Trigger mensual: avisa a quienes no registraron pago del mes.
 * ============================================================ */

function enviarRecordatoriosPago() {
  const centro = configVal_('NOMBRE_CENTRO', 'el centro');
  const periodo = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM');  // mes actual
  const periodoTxt = Utilities.formatDate(new Date(), tz_(), 'MM/yyyy');

  // Catálogo: actividades con cobro recurrente
  const recurrentes = {};
  leerTabla_(NOM_MOD.CATALOGO).forEach(a => {
    if (['Mensual', 'Cuotas'].includes(String(a['Cobro']).trim())) recurrentes[String(a['ID']).trim()] = a;
  });

  // Cobros ya registrados este período (por inscripción)
  const pagadas = {};
  leerTabla_(NOM_MOD.COBROS).forEach(c => {
    const per = String(c['Período'] || '').trim();
    if (per === periodo || per.indexOf(periodo) === 0) pagadas[String(c['InscripciónID']).trim()] = true;
  });

  let enviados = 0;
  const pendientesDuenia = [];
  leerTabla_(NOM_MOD.INSCRIPCIONES).forEach(i => {
    try {
      if (i['Estado'] !== ESTADOS_INS.ACTIVA) return;
      const act = recurrentes[String(i['ActividadID']).trim()];
      if (!act) return;                                  // no es actividad recurrente
      if (pagadas[String(i['ID']).trim()]) return;       // ya pagó este mes
      pendientesDuenia.push(i['Cliente'] + ' — ' + i['Actividad']);
      if (!validarEmail_(i['Email'])) return;
      MailApp.sendEmail({
        to: String(i['Email']).trim(),
        subject: 'Recordatorio de pago — ' + i['Actividad'] + ' (' + periodoTxt + ')',
        htmlBody:
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6">' +
          '<p>Hola ' + escaparHtml_(String(i['Cliente']).split(' ')[0]) + ',</p>' +
          '<p>Te recordamos el pago de <b>' + escaparHtml_(i['Actividad']) + '</b> correspondiente a <b>' + periodoTxt + '</b>' +
          (act['Precio'] ? ' (' + escaparHtml_(String(act['Precio'])) + ')' : '') + '.</p>' +
          '<p>Si ya lo abonaste, ignorá este mensaje. ¡Gracias! 🌿</p>' +
          '<p style="color:#888;font-size:12px">' + escaparHtml_(centro) + '</p></div>'
      });
      enviados++;
    } catch (e) { log_('error_recordatorio_pago', i['ID'] + ' | ' + String(e)); }
  });

  // Resumen a la dueña
  const mailD = configVal_('MAIL_DUENIA', '');
  if (validarEmail_(mailD) && pendientesDuenia.length) {
    try {
      MailApp.sendEmail(mailD, '💰 Pagos pendientes ' + periodoTxt + ' (' + pendientesDuenia.length + ')',
        'Inscripciones activas sin pago registrado para ' + periodoTxt + ':\n\n• ' + pendientesDuenia.join('\n• '));
    } catch (e) { log_('error_mail_duenia_pagos', String(e)); }
  }
  if (enviados) log_('recordatorios_pago', enviados + ' enviados | período ' + periodo);
  return enviados;
}

function enviarRecordatoriosPagoMenu() {
  const n = enviarRecordatoriosPago();
  SpreadsheetApp.getUi().alert(n + ' recordatorio(s) de pago enviado(s) ✅');
}
