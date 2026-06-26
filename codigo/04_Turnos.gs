/**
 * ============================================================
 *  04_Turnos.gs — Reservar, cancelar, pagos, pestaña semanal
 * ============================================================
 */

/**
 * Crea un turno. datos = {
 *   servicio, terapeuta, fecha:'yyyy-MM-dd', inicio:'HH:mm',
 *   cliente, email, telefono, notas, origen:'web'|'admin',
 *   seniaMonto?, seniaMedio?   (solo admin)
 * }
 * Usa LockService para que dos reservas simultáneas no choquen.
 */
function reservarTurno_(datos, esAdmin) {
  ['servicio', 'terapeuta', 'fecha', 'inicio', 'cliente'].forEach(k => {
    if (!datos[k] || !String(datos[k]).trim()) throw new Error('Falta el dato: ' + k);
  });
  if (!esAdmin && !validarEmail_(datos.email)) {
    throw new Error('Necesitamos un email válido para confirmarte el turno.');
  }
  if (datos.email && !validarEmail_(datos.email)) throw new Error('El email no parece válido.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('El sistema está ocupado, probá de nuevo en unos segundos.');

  try {
    // Re-verificar que el slot siga libre (anti doble reserva)
    const slots = obtenerSlots_(datos.servicio, datos.terapeuta, datos.fecha, esAdmin);
    const slot = slots.find(s => s.inicio === datos.inicio);
    if (!slot) throw new Error('Ese horario acaba de ocuparse o ya no está disponible. Elegí otro.');

    const servicio = leerTabla_(NOMBRES.SERVICIOS).find(s => String(s['Servicio']).trim() === datos.servicio.trim());
    const terapeuta = leerTabla_(NOMBRES.TERAPEUTAS).find(t => String(t['Terapeuta']).trim() === datos.terapeuta.trim());
    const espacio = leerTabla_(NOMBRES.ESPACIOS).find(e => String(e['Espacio']).trim() === slot.espacio);

    const id = nuevoIdTurno_(datos.fecha);
    const iniDate = fechaHora_(datos.fecha, aMinutos_(slot.inicio));
    const finDate = fechaHora_(datos.fecha, aMinutos_(slot.fin));

    // El turno nace PENDIENTE: reserva el lugar pero todavía no se notifica al cliente.
    // Los eventos se crean con prefijo "⏳ A CONFIRMAR" y SIN invitados, para que el
    // motor vea el horario ocupado (anti doble-reserva) sin avisar como confirmado.
    const tituloBase = datos.servicio + ' — ' + datos.cliente + ' (' + datos.terapeuta + ')';
    const titulo = '⏳ A CONFIRMAR: ' + tituloBase;
    const descripcion =
      'Turno ' + id + ' [PENDIENTE DE CONFIRMACIÓN]\nServicio: ' + datos.servicio +
      '\nTerapeuta: ' + datos.terapeuta + '\nEspacio: ' + slot.espacio +
      '\nCliente: ' + datos.cliente + (datos.telefono ? ' — ' + datos.telefono : '') +
      (datos.notas ? '\nNotas: ' + datos.notas : '');

    const calGeneral = CalendarApp.getCalendarById(configVal_('CALENDARIO_GENERAL_ID', ''));
    if (!calGeneral) throw new Error('Calendario general no configurado. Ejecutá el paso 2 del menú.');
    const evGeneral = calGeneral.createEvent(titulo, iniDate, finDate, {
      description: descripcion, location: slot.espacio   // sin guests todavía
    });

    const evEspacio = crearEspejo_(espacio && espacio['CalendarID'], titulo, iniDate, finDate, descripcion);
    const evTerapeuta = crearEspejo_(terapeuta['CalendarID'], titulo, iniDate, finDate, descripcion);

    // Fila en Turnos (estado Pendiente)
    const semana = fmtFecha_(lunesDe_(iniDate));
    hoja_(NOMBRES.TURNOS).appendRow([
      id, new Date(), semana, datos.fecha, slot.inicio, slot.fin,
      datos.servicio, datos.terapeuta, slot.espacio,
      datos.cliente, datos.email || '', datos.telefono || '',
      ESTADOS.PENDIENTE,
      datos.seniaMonto || '', datos.seniaMedio || '', datos.seniaMonto ? new Date() : '',
      '', '', '',
      '', datos.origen || 'web', datos.notas || '',
      evGeneral.getId(), evEspacio, evTerapeuta
    ]);

    // Historia clínica del cliente
    const cliente = obtenerOCrearCliente_(datos.cliente, datos.email, datos.telefono);
    agregarAHistoria_(cliente, {
      id: id, fecha: datos.fecha, inicio: slot.inicio, servicio: datos.servicio,
      terapeuta: datos.terapeuta, espacio: slot.espacio, estado: ESTADOS.PENDIENTE,
      senia: datos.seniaMonto || '', notas: datos.notas || ''
    });

    actualizarPestaniaSemanal_(semana);
    avisarSolicitud_(id, datos, slot, terapeuta);  // avisa al terapeuta y a la dueña
    log_('reserva_pendiente', id + ' | ' + datos.cliente + ' | ' + datos.fecha + ' ' + slot.inicio + ' | origen: ' + (datos.origen || 'web'));

    return {
      id: id, fecha: datos.fecha, inicio: slot.inicio, fin: slot.fin,
      espacio: slot.espacio, estado: ESTADOS.PENDIENTE,
      precio: servicio ? servicio['Precio'] : '',
      senia: servicio ? servicio['Seña sugerida'] : ''
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Confirma un turno pendiente: limpia el prefijo de los 3 eventos, invita al
 * cliente y terapeuta (dispara la invitación de Calendar) y pasa a "Reservado".
 * La puede ejecutar el terapeuta (su vista) o la dueña (menú).
 */
function confirmarTurnoPorId_(id) {
  const t = leerTabla_(NOMBRES.TURNOS).find(x => String(x['ID']).trim() === String(id).trim());
  if (!t) throw new Error('No encontré el turno ' + id);
  if (t['Estado'] === ESTADOS.RESERVADO) throw new Error('Ese turno ya estaba confirmado.');
  if (t['Estado'] !== ESTADOS.PENDIENTE) throw new Error('Solo se pueden confirmar turnos pendientes (este está "' + t['Estado'] + '").');

  const terapeuta = leerTabla_(NOMBRES.TERAPEUTAS).find(x => String(x['Terapeuta']).trim() === String(t['Terapeuta']).trim());
  const tituloBase = t['Servicio'] + ' — ' + t['Cliente'] + ' (' + t['Terapeuta'] + ')';

  // Evento general: renombrar e invitar (esto manda la invitación con recordatorio)
  try {
    const calG = CalendarApp.getCalendarById(configVal_('CALENDARIO_GENERAL_ID', ''));
    const ev = calG && calG.getEventById(t['EventoGeneral']);
    if (ev) {
      ev.setTitle(tituloBase);
      [t['Email'], terapeuta && terapeuta['Email']].filter(validarEmail_).forEach(m => {
        try { ev.addGuest(m); } catch (e) { log_('error_guest', String(e)); }
      });
      try { ev.removeAllReminders(); ev.addEmailReminder(24 * 60); ev.addPopupReminder(60); } catch (e) {}
    }
  } catch (e) { log_('error_confirmar_general', String(e)); }

  // Espejos: solo renombrar
  renombrarEvento_(espacioCalId_(t['Espacio']), t['EventoEspacio'], tituloBase);
  renombrarEvento_(terapeuta && terapeuta['CalendarID'], t['EventoTerapeuta'], tituloBase);

  setEstadoTurno_(t, ESTADOS.RESERVADO);
  actualizarEstadoEnHistoria_(t['Email'], t['ID'], ESTADOS.RESERVADO);
  actualizarPestaniaSemanal_(normFecha_(t['Semana']));
  notificarCliuenteConfirmacion_(t, true);
  log_('turno_confirmado', id);
}

/** Rechaza un turno pendiente: borra los 3 eventos (libera el horario) y avisa al cliente. */
function rechazarTurnoPorId_(id, motivo) {
  const t = leerTabla_(NOMBRES.TURNOS).find(x => String(x['ID']).trim() === String(id).trim());
  if (!t) throw new Error('No encontré el turno ' + id);
  if (t['Estado'] !== ESTADOS.PENDIENTE) throw new Error('Solo se pueden rechazar turnos pendientes.');

  borrarEvento_(configVal_('CALENDARIO_GENERAL_ID', ''), t['EventoGeneral']);
  borrarEvento_(espacioCalId_(t['Espacio']), t['EventoEspacio']);
  const ter = leerTabla_(NOMBRES.TERAPEUTAS).find(x => String(x['Terapeuta']).trim() === String(t['Terapeuta']).trim());
  borrarEvento_(ter && ter['CalendarID'], t['EventoTerapeuta']);

  setEstadoTurno_(t, ESTADOS.RECHAZADO);
  if (motivo) {
    const sh = hoja_(NOMBRES.TURNOS), colNotas = COLS_TURNOS.indexOf('Notas') + 1;
    const prev = sh.getRange(t._fila, colNotas).getValue();
    sh.getRange(t._fila, colNotas).setValue((prev ? prev + ' | ' : '') + 'Rechazado: ' + motivo);
  }
  actualizarEstadoEnHistoria_(t['Email'], t['ID'], ESTADOS.RECHAZADO);
  actualizarPestaniaSemanal_(normFecha_(t['Semana']));
  notificarCliuenteConfirmacion_(t, false);
  log_('turno_rechazado', id + (motivo ? ' | ' + motivo : ''));
}

function setEstadoTurno_(t, estado) {
  hoja_(NOMBRES.TURNOS).getRange(t._fila, COLS_TURNOS.indexOf('Estado') + 1).setValue(estado);
}

function espacioCalId_(nombreEspacio) {
  const e = leerTabla_(NOMBRES.ESPACIOS).find(x => String(x['Espacio']).trim() === String(nombreEspacio).trim());
  return e && e['CalendarID'];
}

function renombrarEvento_(calendarId, eventId, nuevoTitulo) {
  if (!calendarId || !eventId) return;
  try {
    const cal = CalendarApp.getCalendarById(calendarId);
    const ev = cal && cal.getEventById(eventId);
    if (ev) ev.setTitle(nuevoTitulo);
  } catch (e) { log_('error_renombrar', String(e)); }
}

/** Avisa al terapeuta (y a la dueña) que hay una solicitud pendiente de confirmar. */
function avisarSolicitud_(id, datos, slot, terapeuta) {
  const centro = configVal_('NOMBRE_CENTRO', 'el centro');
  const fechaTxt = datos.fecha.split('-').reverse().join('/');
  // Al terapeuta, con su link para confirmar
  if (terapeuta && validarEmail_(terapeuta['Email'])) {
    let link = '';
    const base = String(configVal_('WEBAPP_URL', '')).trim();
    if (base && terapeuta['Token']) link = base + '?vista=terapeuta&token=' + terapeuta['Token'];
    try {
      MailApp.sendEmail({
        to: terapeuta['Email'],
        subject: '🔔 Nueva solicitud de turno para confirmar — ' + fechaTxt + ' ' + slot.inicio,
        htmlBody:
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6">' +
          '<p>Hola ' + escaparHtml_(String(datos.terapeuta).split(' ')[0]) + ', tenés una solicitud de turno:</p>' +
          '<p><b>' + escaparHtml_(datos.servicio) + '</b><br>' + fechaTxt + ' de ' + slot.inicio + ' a ' + slot.fin +
          ' · ' + escaparHtml_(slot.espacio) + '<br>Cliente: ' + escaparHtml_(datos.cliente) + '</p>' +
          '<p>Confirmala o rechazala desde tu panel' +
          (link ? ': <a href="' + link + '">abrir mi panel</a>' : ' de disponibilidad.') + '</p>' +
          '<p style="color:#888;font-size:12px">' + escaparHtml_(centro) + ' · Turno ' + id + '</p></div>'
      });
    } catch (e) { log_('error_mail_terapeuta', String(e)); }
  }
  // A la dueña, resumen
  const mailD = configVal_('MAIL_DUENIA', '');
  if (validarEmail_(mailD)) {
    try {
      MailApp.sendEmail(mailD, '🔔 Solicitud de turno (pendiente): ' + fechaTxt + ' ' + slot.inicio + ' — ' + datos.cliente,
        'Turno ' + id + ' PENDIENTE de confirmación del terapeuta.\n' +
        datos.servicio + ' con ' + datos.terapeuta + ' en ' + slot.espacio +
        '\nCliente: ' + datos.cliente + ' | ' + (datos.email || 's/mail') + ' | ' + (datos.telefono || 's/tel'));
    } catch (e) { log_('error_mail_duenia', String(e)); }
  }
  // Al cliente, acuse (NO es confirmación todavía)
  if (validarEmail_(datos.email)) {
    try {
      MailApp.sendEmail({
        to: datos.email,
        subject: 'Recibimos tu solicitud de turno — ' + centro,
        htmlBody:
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6">' +
          '<p>Hola ' + escaparHtml_(String(datos.cliente).split(' ')[0]) + ',</p>' +
          '<p>Recibimos tu solicitud de <b>' + escaparHtml_(datos.servicio) + '</b> con ' + escaparHtml_(datos.terapeuta) +
          ' para el ' + fechaTxt + ' a las ' + slot.inicio + '.</p>' +
          '<p>Está <b>pendiente de confirmación</b>. Te llega otro mail en cuanto el terapeuta la confirme. 🌿</p>' +
          '<p style="color:#888;font-size:12px">' + escaparHtml_(centro) + ' · Solicitud ' + id + '</p></div>'
      });
    } catch (e) { log_('error_mail_cliente', String(e)); }
  }
}

/** Avisa al cliente que su turno fue confirmado (ok=true) o no se pudo (ok=false). */
function notificarCliuenteConfirmacion_(t, ok) {
  if (!validarEmail_(t['Email'])) return;
  const centro = configVal_('NOMBRE_CENTRO', 'el centro');
  const fechaTxt = normFecha_(t['Fecha']).split('-').reverse().join('/');
  try {
    if (ok) {
      MailApp.sendEmail({
        to: t['Email'],
        subject: '✅ Tu turno fue confirmado — ' + centro,
        htmlBody:
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6">' +
          '<p>Hola ' + escaparHtml_(String(t['Cliente']).split(' ')[0]) + ', ¡tu turno quedó confirmado! 🎉</p>' +
          '<p><b>' + escaparHtml_(t['Servicio']) + '</b> con ' + escaparHtml_(t['Terapeuta']) + '<br>' +
          fechaTxt + ' a las ' + t['Inicio'] + ' · ' + escaparHtml_(t['Espacio']) + '</p>' +
          '<p>Te llegó la invitación de Google Calendar con un recordatorio.</p>' +
          '<p style="color:#888;font-size:12px">' + escaparHtml_(centro) + '</p></div>'
      });
    } else {
      MailApp.sendEmail({
        to: t['Email'],
        subject: 'Sobre tu solicitud de turno — ' + centro,
        htmlBody:
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6">' +
          '<p>Hola ' + escaparHtml_(String(t['Cliente']).split(' ')[0]) + ',</p>' +
          '<p>Lamentablemente no pudimos confirmar tu turno de ' + escaparHtml_(t['Servicio']) + ' del ' +
          fechaTxt + ' a las ' + t['Inicio'] + '. Te invitamos a reservar otro horario. 🙏</p>' +
          '<p style="color:#888;font-size:12px">' + escaparHtml_(centro) + '</p></div>'
      });
    }
  } catch (e) { log_('error_mail_confirm', String(e)); }
}

function crearEspejo_(calendarId, titulo, ini, fin, desc) {
  if (!calendarId) return '';
  try {
    const cal = CalendarApp.getCalendarById(calendarId);
    if (!cal) return '';
    return cal.createEvent(titulo, ini, fin, { description: desc }).getId();
  } catch (e) {
    log_('error_espejo', String(e));
    return '';
  }
}

function validarEmail_(s) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(s || '').trim());
}

function avisarDuenia_(id, datos, slot) {
  const mail = configVal_('MAIL_DUENIA', '');
  if (!validarEmail_(mail) || datos.origen === 'admin') return;
  try {
    MailApp.sendEmail(mail,
      '🧘 Nueva reserva web: ' + datos.fecha + ' ' + slot.inicio + ' — ' + datos.cliente,
      'Turno ' + id + '\n' + datos.servicio + ' con ' + datos.terapeuta + ' en ' + slot.espacio +
      '\nCliente: ' + datos.cliente + ' | ' + (datos.email || 's/mail') + ' | ' + (datos.telefono || 's/tel') +
      (datos.notas ? '\nNotas: ' + datos.notas : ''));
  } catch (e) { log_('error_mail_duenia', String(e)); }
}

/* ============================================================
 *  Cancelación
 * ============================================================ */

function cancelarTurnoPorId_(id, motivo) {
  const turnos = leerTabla_(NOMBRES.TURNOS);
  const t = turnos.find(x => String(x['ID']).trim() === String(id).trim());
  if (!t) throw new Error('No encontré el turno ' + id);
  if (t['Estado'] === ESTADOS.CANCELADO) throw new Error('El turno ya está cancelado.');

  // Borrar los 3 eventos (lo que falle queda logueado, no frena)
  borrarEvento_(configVal_('CALENDARIO_GENERAL_ID', ''), t['EventoGeneral']);
  const esp = leerTabla_(NOMBRES.ESPACIOS).find(e => String(e['Espacio']).trim() === String(t['Espacio']).trim());
  borrarEvento_(esp && esp['CalendarID'], t['EventoEspacio']);
  const ter = leerTabla_(NOMBRES.TERAPEUTAS).find(x => String(x['Terapeuta']).trim() === String(t['Terapeuta']).trim());
  borrarEvento_(ter && ter['CalendarID'], t['EventoTerapeuta']);

  const sh = hoja_(NOMBRES.TURNOS);
  sh.getRange(t._fila, COLS_TURNOS.indexOf('Estado') + 1).setValue(ESTADOS.CANCELADO);
  if (motivo) {
    const colNotas = COLS_TURNOS.indexOf('Notas') + 1;
    const prev = sh.getRange(t._fila, colNotas).getValue();
    sh.getRange(t._fila, colNotas).setValue((prev ? prev + ' | ' : '') + 'Cancelado: ' + motivo);
  }

  actualizarEstadoEnHistoria_(t['Email'], t['ID'], ESTADOS.CANCELADO);
  actualizarPestaniaSemanal_(normFecha_(t['Semana']));
  log_('cancelacion', id + (motivo ? ' | ' + motivo : ''));
}

function borrarEvento_(calendarId, eventId) {
  if (!calendarId || !eventId) return;
  try {
    const cal = CalendarApp.getCalendarById(calendarId);
    const ev = cal && cal.getEventById(eventId);
    if (ev) ev.deleteEvent();
  } catch (e) { log_('error_borrar_evento', eventId + ' | ' + String(e)); }
}

/* ============================================================
 *  Acciones de menú sobre la fila seleccionada en "Turnos"
 * ============================================================ */

function turnoDeFilaActiva_() {
  const sh = ss_().getActiveSheet();
  if (sh.getName() !== NOMBRES.TURNOS) throw new Error('Pará: tenés que estar parado en una fila de la pestaña "Turnos".');
  const fila = sh.getActiveCell().getRow();
  if (fila < 2) throw new Error('Seleccioná una fila de datos (no el encabezado).');
  const id = sh.getRange(fila, 1).getValue();
  if (!id) throw new Error('Esa fila no tiene turno.');
  return { fila: fila, id: id, sh: sh };
}

function cancelarTurnoMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const t = turnoDeFilaActiva_();
    const r = ui.prompt('Cancelar turno ' + t.id, 'Motivo (opcional):', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    cancelarTurnoPorId_(t.id, r.getResponseText());
    ui.alert('Turno cancelado y eventos eliminados de los 3 calendarios ✅');
  } catch (e) { ui.alert(String(e.message || e)); }
}

function confirmarTurnoMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const t = turnoDeFilaActiva_();
    confirmarTurnoPorId_(t.id);
    ui.alert('Turno confirmado ✅ Se invitó al cliente y al terapeuta (les llega la invitación de Calendar).');
  } catch (e) { ui.alert(String(e.message || e)); }
}

function registrarSeniaMenu() { registrarCobro_('Seña'); }
function registrarPagoMenu() { registrarCobro_('Pago'); }

function registrarCobro_(tipo) {
  const ui = SpreadsheetApp.getUi();
  try {
    const t = turnoDeFilaActiva_();
    const rMonto = ui.prompt(tipo + ' — turno ' + t.id, 'Monto ($):', ui.ButtonSet.OK_CANCEL);
    if (rMonto.getSelectedButton() !== ui.Button.OK) return;
    const monto = Number(String(rMonto.getResponseText()).replace(/[^\d.,]/g, '').replace(',', '.'));
    if (!monto) { ui.alert('Monto inválido.'); return; }
    const rMedio = ui.prompt(tipo + ' — medio de pago', 'Efectivo / Transferencia / MP / Tarjeta…', ui.ButtonSet.OK_CANCEL);
    if (rMedio.getSelectedButton() !== ui.Button.OK) return;

    const base = tipo === 'Seña' ? 'Seña $' : 'Pago $';
    t.sh.getRange(t.fila, COLS_TURNOS.indexOf(base) + 1).setValue(monto);
    t.sh.getRange(t.fila, COLS_TURNOS.indexOf(base) + 2).setValue(rMedio.getResponseText());
    t.sh.getRange(t.fila, COLS_TURNOS.indexOf(base) + 3).setValue(new Date());

    const email = t.sh.getRange(t.fila, COLS_TURNOS.indexOf('Email') + 1).getValue();
    actualizarCobroEnHistoria_(email, t.id, tipo, monto);
    log_(tipo.toLowerCase(), t.id + ' | $' + monto + ' | ' + rMedio.getResponseText());
    ui.alert(tipo + ' registrada ✅');
  } catch (e) { ui.alert(String(e.message || e)); }
}

function marcarAsistioMenu() { marcarEstado_(ESTADOS.ASISTIO); }
function marcarNoAsistioMenu() { marcarEstado_(ESTADOS.NO_ASISTIO); }

function marcarEstado_(estado) {
  const ui = SpreadsheetApp.getUi();
  try {
    const t = turnoDeFilaActiva_();
    t.sh.getRange(t.fila, COLS_TURNOS.indexOf('Estado') + 1).setValue(estado);
    const email = t.sh.getRange(t.fila, COLS_TURNOS.indexOf('Email') + 1).getValue();
    actualizarEstadoEnHistoria_(email, t.id, estado);
    ui.alert('Estado actualizado a "' + estado + '" ✅');
  } catch (e) { ui.alert(String(e.message || e)); }
}

/* ============================================================
 *  Pestaña semanal — snapshot regenerado de la pestaña Turnos
 * ============================================================ */

function actualizarSemanaActualMenu() {
  actualizarPestaniaSemanal_(fmtFecha_(lunesDe_(new Date())));
  SpreadsheetApp.getUi().alert('Pestaña semanal actualizada ✅');
}

function actualizarPestaniaSemanal_(lunesStr) {
  if (!lunesStr) return;
  try {
    const nombre = 'Semana ' + lunesStr;
    const ss = ss_();
    let sh = ss.getSheetByName(nombre);
    if (!sh) {
      sh = ss.insertSheet(nombre, ss.getSheets().length);
      sh.setTabColor('#9575CD');
    }
    sh.clearContents();
    const visibles = COLS_TURNOS.slice(0, COLS_TURNOS.indexOf('Notas') + 1); // sin IDs de eventos
    const filas = leerTabla_(NOMBRES.TURNOS)
      .filter(t => normFecha_(t['Semana']) === lunesStr)
      .sort((a, b) => (normFecha_(a['Fecha']) + a['Inicio']).localeCompare(normFecha_(b['Fecha']) + b['Inicio']))
      .map(t => visibles.map(c => {
        if (c === 'Fecha' || c === 'Semana') return normFecha_(t[c]);
        return t[c] != null ? t[c] : '';
      }));
    sh.getRange(1, 1, 1, visibles.length).setValues([visibles]).setFontWeight('bold').setBackground('#EDE7F6');
    if (filas.length) sh.getRange(2, 1, filas.length, visibles.length).setValues(filas);
    sh.setFrozenRows(1);
  } catch (e) { log_('error_semana', String(e)); }
}
