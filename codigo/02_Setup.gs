/**
 * ============================================================
 *  02_Setup.gs — Menú, creación de estructura e infraestructura
 * ============================================================
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🧘 Centro Holístico')
    .addItem('1. Crear estructura (pestañas)', 'setupEstructura')
    .addItem('2. Crear calendarios, carpetas y triggers', 'setupInfraestructura')
    .addSeparator()
    .addItem('💲 Registrar seña (fila seleccionada)', 'registrarSeniaMenu')
    .addItem('💰 Registrar pago (fila seleccionada)', 'registrarPagoMenu')
    .addItem('✔️ Confirmar turno (fila seleccionada)', 'confirmarTurnoMenu')
    .addItem('✅ Marcar "Asistió" (fila seleccionada)', 'marcarAsistioMenu')
    .addItem('🚫 Marcar "No asistió" (fila seleccionada)', 'marcarNoAsistioMenu')
    .addItem('❌ Cancelar turno (fila seleccionada)', 'cancelarTurnoMenu')
    .addSeparator()
    .addItem('📅 Actualizar pestaña de esta semana', 'actualizarSemanaActualMenu')
    .addItem('📧 Enviar encuestas pendientes ahora', 'enviarEncuestasPendientes')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('🎓 Actividades (clases/cursos/talleres)')
      .addItem('Crear módulo (pestañas)', 'setupModuloActividades')
      .addItem('Generar eventos en Calendar', 'generarEventosCatalogo')
      .addItem('Asignar IDs faltantes del Catálogo', 'asignarIdsCatalogo_')
      .addSeparator()
      .addItem('💳 Registrar cobro (fila de Inscripciones)', 'registrarCobroInscripcionMenu')
      .addItem('🚪 Dar de baja inscripción (fila seleccionada)', 'darDeBajaInscripcionMenu')
      .addItem('📨 Enviar recordatorios de pago ahora', 'enviarRecordatoriosPagoMenu')
      .addItem('👥 Ver cupos por actividad', 'verCuposMenu'))
    .addSeparator()
    .addItem('🔗 Ver links del sistema', 'mostrarLinks')
    .addToUi();
}

/* ============================================================
 *  PASO 1 — Crear pestañas con encabezados y ejemplos
 * ============================================================ */

function setupEstructura() {
  const ss = ss_();

  crearPestania_(ss, NOMBRES.CONFIG, ['Clave', 'Valor', 'Descripción'], [
    ['NOMBRE_CENTRO', 'Centro Holístico', 'Nombre que ven clientes en mails y web'],
    ['PASO_MINUTOS', 30, 'Grilla de horarios (cada cuántos minutos arranca un turno)'],
    ['DIAS_RESERVA_WEB', 21, 'Hasta cuántos días a futuro puede reservar un cliente'],
    ['ANTICIPACION_MIN', 120, 'Minutos mínimos de anticipación para reservar (vista cliente)'],
    ['FORM_ENCUESTA_URL', '', 'Link al Google Form de encuesta post-atención'],
    ['FORM_ENCUESTA_ENTRY', '', 'Opcional: nro de campo del Form para prellenar el ID (ej: entry.123456)'],
    ['MAIL_DUENIA', '', 'Mail de la dueña: recibe copia de cada reserva web'],
    ['RECORDATORIO_PAGO_DIA', 3, 'Día del mes en que se envían los recordatorios de pago de actividades'],
    ['ADMIN_TOKEN', '', 'Se genera solo en el paso 2'],
    ['CALENDARIO_GENERAL_ID', '', 'Se genera solo en el paso 2'],
    ['CARPETA_CLIENTES_ID', '', 'Se genera solo en el paso 2']
  ]);

  crearPestania_(ss, NOMBRES.SERVICIOS, ['Servicio', 'Duración (min)', 'Precio', 'Seña sugerida', 'Activo'], [
    ['Masaje descontracturante', 60, 25000, 10000, 'SI'],
    ['Reiki', 45, 18000, 8000, 'SI'],
    ['Yoga individual', 60, 20000, 8000, 'SI']
  ]);

  crearPestania_(ss, NOMBRES.TERAPEUTAS, ['Terapeuta', 'Email', 'Servicios', 'CalendarID', 'Token', 'Activo'], [
    ['María López', 'maria@gmail.com', 'Masaje descontracturante, Reiki', '', '', 'SI'],
    ['Juan Pérez', 'juan@gmail.com', 'Yoga individual', '', '', 'SI']
  ]);

  crearPestania_(ss, NOMBRES.ESPACIOS, ['Espacio', 'Servicios permitidos', 'CalendarID', 'Activo'], [
    ['Sala 1', '', '', 'SI'],
    ['Sala 2', 'Yoga individual', '', 'SI']
  ]);

  crearPestania_(ss, NOMBRES.HORARIOS, ['Día', 'Apertura', 'Cierre'], [
    ['Lunes', '09:00', '20:00'],
    ['Martes', '09:00', '20:00'],
    ['Miércoles', '09:00', '20:00'],
    ['Jueves', '09:00', '20:00'],
    ['Viernes', '09:00', '20:00'],
    ['Sábado', '09:00', '13:00']
  ]);

  crearPestania_(ss, NOMBRES.DISPONIBILIDAD, ['Terapeuta', 'SemanaDel', 'Día', 'Desde', 'Hasta'], [
    ['María López', '', 'Lunes', '09:00', '13:00'],
    ['María López', '', 'Miércoles', '14:00', '20:00']
  ]);

  crearPestania_(ss, NOMBRES.TURNOS, COLS_TURNOS, []);
  crearPestania_(ss, NOMBRES.CLIENTES, COLS_CLIENTES, []);
  crearPestania_(ss, NOMBRES.LOG, ['Fecha', 'Acción', 'Detalle'], []);

  SpreadsheetApp.getUi().alert(
    'Estructura creada ✅\n\n' +
    'Ahora completá las pestañas Servicios, Terapeutas, Espacios y Horarios con los datos reales ' +
    '(las filas de ejemplo se pueden borrar o editar).\n\n' +
    'Cuando estén listas, ejecutá el paso 2 del menú.'
  );
}

function crearPestania_(ss, nombre, encabezados, ejemplos) {
  let sh = ss.getSheetByName(nombre);
  if (sh) return; // no pisar datos existentes
  sh = ss.insertSheet(nombre);
  sh.getRange(1, 1, 1, encabezados.length).setValues([encabezados])
    .setFontWeight('bold').setBackground('#EDE7F6');
  if (ejemplos.length) sh.getRange(2, 1, ejemplos.length, encabezados[0] ? encabezados.length : 1).setValues(
    ejemplos.map(f => { while (f.length < encabezados.length) f.push(''); return f; })
  );
  sh.setFrozenRows(1);
  // Columnas de hora como texto plano para evitar autoconversión rara
  if (nombre === NOMBRES.DISPONIBILIDAD || nombre === NOMBRES.HORARIOS) {
    sh.getRange('B:E').setNumberFormat('@');
  }
}

/* ============================================================
 *  PASO 2 — Calendarios, tokens, carpeta de clientes, triggers
 * ============================================================ */

function setupInfraestructura() {
  const ui = SpreadsheetApp.getUi();

  // Calendario general
  if (!configVal_('CALENDARIO_GENERAL_ID', '')) {
    const cal = CalendarApp.createCalendar(configVal_('NOMBRE_CENTRO', 'Centro') + ' — Turnos (General)');
    setConfigVal_('CALENDARIO_GENERAL_ID', cal.getId());
  }

  // Calendario por espacio
  const shEsp = hoja_(NOMBRES.ESPACIOS);
  leerTabla_(NOMBRES.ESPACIOS).forEach(e => {
    if (!e['CalendarID'] && e['Espacio']) {
      const cal = CalendarApp.createCalendar('Espacio — ' + e['Espacio']);
      shEsp.getRange(e._fila, 3).setValue(cal.getId());
    }
  });

  // Calendario + token por terapeuta
  const shTer = hoja_(NOMBRES.TERAPEUTAS);
  leerTabla_(NOMBRES.TERAPEUTAS).forEach(t => {
    if (!t['CalendarID'] && t['Terapeuta']) {
      const cal = CalendarApp.createCalendar('Terapeuta — ' + t['Terapeuta']);
      shTer.getRange(t._fila, 4).setValue(cal.getId());
    }
    if (!t['Token'] && t['Terapeuta']) {
      shTer.getRange(t._fila, 5).setValue(nuevoToken_());
    }
  });

  // Token admin
  if (!configVal_('ADMIN_TOKEN', '')) setConfigVal_('ADMIN_TOKEN', nuevoToken_());

  // Carpeta raíz de clientes en Drive
  if (!configVal_('CARPETA_CLIENTES_ID', '')) {
    const carpeta = DriveApp.createFolder(configVal_('NOMBRE_CENTRO', 'Centro') + ' — Clientes (Historias Clínicas)');
    setConfigVal_('CARPETA_CLIENTES_ID', carpeta.getId());
  }

  instalarTriggers_();
  log_('setup', 'Infraestructura creada/verificada');

  ui.alert(
    'Infraestructura lista ✅\n\n' +
    '• Calendarios creados (general, por espacio y por terapeuta)\n' +
    '• Carpeta de clientes creada en Drive\n' +
    '• Triggers de encuestas y pestaña semanal instalados\n\n' +
    'Falta un solo paso manual: publicar la Web App (Implementar → Nueva implementación → Aplicación web, ' +
    'ejecutar como vos, acceso "Cualquier usuario"). Después usá "🔗 Ver links del sistema".'
  );
}

function instalarTriggers_() {
  // Evitar duplicados
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['enviarEncuestasPendientes', 'triggerSemanal_', 'enviarRecordatoriosPago'].includes(t.getHandlerFunction())) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('enviarEncuestasPendientes').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('triggerSemanal_').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(5).create();
  // Recordatorios de pago: día configurable de cada mes (default 3) a las 9am
  const dia = Math.min(28, Math.max(1, Number(configVal_('RECORDATORIO_PAGO_DIA', 3)) || 3));
  ScriptApp.newTrigger('enviarRecordatoriosPago').timeBased().onMonthDay(dia).atHour(9).create();
}

function triggerSemanal_() {
  actualizarPestaniaSemanal_(fmtFecha_(lunesDe_(new Date())));
}

/* ============================================================
 *  Links del sistema (para compartir)
 * ============================================================ */

function mostrarLinks() {
  // Prioridad: URL pegada a mano en Config (WEBAPP_URL); si no, la que detecta el sistema.
  let url = String(configVal_('WEBAPP_URL', '')).trim() || ScriptApp.getService().getUrl();
  if (!url) {
    SpreadsheetApp.getUi().alert('La Web App todavía no está publicada, o falta cargar WEBAPP_URL en Config.\n\nEn el editor: Implementar → Nueva implementación → Aplicación web, y pegá la URL /exec en Config → WEBAPP_URL.');
    return;
  }
  let html = '<div style="font-family:Arial;font-size:13px;line-height:1.6">';
  html += '<b>Link para clientes (reservas):</b><br><a target="_blank" href="' + url + '">' + url + '</a><br><br>';
  html += '<b>Link de actividades (clases/cursos/talleres):</b><br><a target="_blank" href="' + url + '?vista=actividades">' + url + '?vista=actividades</a><br><br>';
  html += '<b>Link admin (dueña):</b><br><a target="_blank" href="' + url + '?vista=admin&token=' + configVal_('ADMIN_TOKEN', '') + '">Abrir panel admin</a><br><br>';
  html += '<b>Links por terapeuta (cada uno carga su disponibilidad y confirma sus turnos):</b><br>';
  leerTabla_(NOMBRES.TERAPEUTAS).forEach(t => {
    if (String(t['Activo']).toUpperCase() !== 'SI') return;
    html += '• ' + t['Terapeuta'] + ': <a target="_blank" href="' + url + '?vista=terapeuta&token=' + t['Token'] + '">link</a><br>';
  });
  html += '</div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(560).setHeight(440), 'Links del sistema');
}
