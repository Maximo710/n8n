/**
 * ============================================================
 *  07_WebApp.gs — Web App (3 vistas) + API
 *
 *  • (sin parámetros)            → vista CLIENTE (pública)
 *  • ?vista=admin&token=...      → vista ADMIN (dueña)
 *  • ?vista=terapeuta&token=...  → vista TERAPEUTA (disponibilidad)
 * ============================================================
 */

function doGet(e) {
  const p = (e && e.parameter) || {};
  const vista = p.vista || 'cliente';
  const nombreCentro = configVal_('NOMBRE_CENTRO', 'Centro Holístico');

  if (vista === 'actividades') {
    const tpl = HtmlService.createTemplateFromFile('actividades');
    tpl.nombreCentro = nombreCentro;
    return tpl.evaluate().setTitle('Inscripciones — ' + nombreCentro)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  if (vista === 'terapeuta') {
    const t = terapeutaPorToken_(p.token);
    if (!t) return paginaError_('Link inválido o vencido. Pedile a la administración tu link de disponibilidad.');
    const tpl = HtmlService.createTemplateFromFile('terapeuta');
    tpl.nombreCentro = nombreCentro;
    tpl.terapeuta = t['Terapeuta'];
    tpl.token = p.token;
    return tpl.evaluate().setTitle('Mi disponibilidad — ' + nombreCentro)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  const esAdmin = vista === 'admin' && esTokenAdmin_(p.token);
  if (vista === 'admin' && !esAdmin) return paginaError_('Token de administración inválido.');

  const tpl = HtmlService.createTemplateFromFile('reserva');
  tpl.nombreCentro = nombreCentro;
  tpl.esAdmin = esAdmin;
  tpl.token = esAdmin ? p.token : '';
  return tpl.evaluate().setTitle((esAdmin ? 'Admin — ' : 'Reservá tu turno — ') + nombreCentro)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function paginaError_(msj) {
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;padding:40px;text-align:center;color:#555">' + msj + '</div>');
}

function esTokenAdmin_(token) {
  const t = String(configVal_('ADMIN_TOKEN', '')).trim();
  return !!t && String(token || '').trim() === t;
}

function terapeutaPorToken_(token) {
  if (!token) return null;
  return leerTabla_(NOMBRES.TERAPEUTAS).find(t =>
    String(t['Token']).trim() === String(token).trim() &&
    String(t['Activo']).toUpperCase() === 'SI') || null;
}

/* ============================================================
 *  API — reservas (cliente y admin)
 * ============================================================ */

/** Datos iniciales para la vista de reservas. */
function apiInit(token) {
  const esAdmin = esTokenAdmin_(token);
  const servicios = leerTabla_(NOMBRES.SERVICIOS)
    .filter(s => String(s['Activo']).toUpperCase() === 'SI')
    .map(s => ({
      nombre: String(s['Servicio']),
      duracion: Number(s['Duración (min)']),
      precio: s['Precio'] || '',
      senia: s['Seña sugerida'] || ''
    }));

  const terapeutas = leerTabla_(NOMBRES.TERAPEUTAS)
    .filter(t => String(t['Activo']).toUpperCase() === 'SI')
    .map(t => ({
      nombre: String(t['Terapeuta']),
      servicios: String(t['Servicios'] || '').split(',').map(x => x.trim()).filter(Boolean)
    }));

  return {
    servicios: servicios,
    terapeutas: terapeutas,
    maxDias: esAdmin ? 365 : Number(configVal_('DIAS_RESERVA_WEB', 21)),
    esAdmin: esAdmin,
    hoy: fmtFecha_(new Date())
  };
}

function apiSlots(servicio, terapeuta, fecha, token) {
  return obtenerSlots_(servicio, terapeuta, fecha, esTokenAdmin_(token));
}

function apiReservar(datos, token) {
  const esAdmin = esTokenAdmin_(token);
  datos.origen = esAdmin ? 'admin' : 'web';
  if (!esAdmin) { delete datos.seniaMonto; delete datos.seniaMedio; }
  return reservarTurno_(datos, esAdmin);
}

/* ============================================================
 *  API — disponibilidad del terapeuta
 * ============================================================ */

function apiDispListar(token) {
  const t = terapeutaPorToken_(token);
  if (!t) throw new Error('Sesión inválida.');

  // Próximos 6 lunes para el selector
  const semanas = [];
  let lunes = lunesDe_(new Date());
  for (let i = 0; i < 6; i++) {
    semanas.push(fmtFecha_(lunes));
    lunes = new Date(lunes); lunes.setDate(lunes.getDate() + 7);
  }

  const hoyLunes = semanas[0];
  const filas = leerTabla_(NOMBRES.DISPONIBILIDAD)
    .filter(d => String(d['Terapeuta']).trim() === String(t['Terapeuta']).trim())
    .map(d => ({
      fila: d._fila,
      semana: normFecha_(d['SemanaDel']) || '',
      dia: String(d['Día']),
      desde: d['Desde'] instanceof Date ? deMinutos_(aMinutos_(d['Desde'])) : String(d['Desde']),
      hasta: d['Hasta'] instanceof Date ? deMinutos_(aMinutos_(d['Hasta'])) : String(d['Hasta'])
    }))
    .filter(f => !f.semana || f.semana >= hoyLunes); // ocultar semanas pasadas

  return { terapeuta: t['Terapeuta'], filas: filas, semanas: semanas };
}

function apiDispAgregar(token, semanaDel, dia, desde, hasta) {
  const t = terapeutaPorToken_(token);
  if (!t) throw new Error('Sesión inválida.');
  if (!DIAS.includes(dia)) throw new Error('Día inválido.');
  const a = aMinutos_(desde), b = aMinutos_(hasta);
  if (a < 0 || b < 0 || b <= a) throw new Error('Revisá las horas: "hasta" tiene que ser mayor que "desde".');
  if (semanaDel && !normFecha_(semanaDel)) throw new Error('Semana inválida.');

  hoja_(NOMBRES.DISPONIBILIDAD).appendRow([
    t['Terapeuta'], semanaDel ? normFecha_(semanaDel) : '', dia, deMinutos_(a), deMinutos_(b)
  ]);
  log_('disponibilidad', t['Terapeuta'] + ' agregó ' + (semanaDel || 'recurrente') + ' ' + dia + ' ' + deMinutos_(a) + '-' + deMinutos_(b));
  return apiDispListar(token);
}

function apiDispBorrar(token, filaNum) {
  const t = terapeutaPorToken_(token);
  if (!t) throw new Error('Sesión inválida.');
  const sh = hoja_(NOMBRES.DISPONIBILIDAD);
  const duenio = String(sh.getRange(filaNum, 1).getValue()).trim();
  if (duenio !== String(t['Terapeuta']).trim()) throw new Error('Esa fila no es tuya.');
  sh.deleteRow(Number(filaNum));
  log_('disponibilidad', t['Terapeuta'] + ' borró fila ' + filaNum);
  return apiDispListar(token);
}

/* ============================================================
 *  API — turnos del terapeuta (confirmar / rechazar / seña)
 * ============================================================ */

/** Turnos del terapeuta: pendientes primero, luego confirmados a futuro. */
function apiTerTurnos(token) {
  const t = terapeutaPorToken_(token);
  if (!t) throw new Error('Sesión inválida.');
  const hoy = fmtFecha_(new Date());
  const filas = leerTabla_(NOMBRES.TURNOS)
    .filter(x => String(x['Terapeuta']).trim() === String(t['Terapeuta']).trim())
    .filter(x => [ESTADOS.PENDIENTE, ESTADOS.RESERVADO].includes(x['Estado']))
    .filter(x => normFecha_(x['Fecha']) >= hoy)
    .map(x => ({
      id: String(x['ID']),
      fecha: normFecha_(x['Fecha']),
      inicio: String(x['Inicio']), fin: String(x['Fin']),
      servicio: String(x['Servicio']), espacio: String(x['Espacio']),
      cliente: String(x['Cliente']), telefono: String(x['Teléfono'] || ''),
      estado: String(x['Estado']),
      senia: x['Seña $'] || ''
    }))
    .sort((a, b) => {
      if (a.estado !== b.estado) return a.estado === ESTADOS.PENDIENTE ? -1 : 1;
      return (a.fecha + a.inicio).localeCompare(b.fecha + b.inicio);
    });
  return { terapeuta: t['Terapeuta'], turnos: filas };
}

function apiTerConfirmar(token, idTurno) {
  const t = terapeutaPorToken_(token);
  if (!t) throw new Error('Sesión inválida.');
  exigirTurnoDelTerapeuta_(t, idTurno);
  confirmarTurnoPorId_(idTurno);
  return apiTerTurnos(token);
}

function apiTerRechazar(token, idTurno, motivo) {
  const t = terapeutaPorToken_(token);
  if (!t) throw new Error('Sesión inválida.');
  exigirTurnoDelTerapeuta_(t, idTurno);
  rechazarTurnoPorId_(idTurno, motivo || '');
  return apiTerTurnos(token);
}

function apiTerSenia(token, idTurno, monto, medio) {
  const t = terapeutaPorToken_(token);
  if (!t) throw new Error('Sesión inválida.');
  const turno = exigirTurnoDelTerapeuta_(t, idTurno);
  const m = Number(String(monto).replace(/[^\d.,]/g, '').replace(',', '.'));
  if (!m) throw new Error('Monto inválido.');
  const sh = hoja_(NOMBRES.TURNOS);
  sh.getRange(turno._fila, COLS_TURNOS.indexOf('Seña $') + 1).setValue(m);
  sh.getRange(turno._fila, COLS_TURNOS.indexOf('Seña medio') + 1).setValue(medio || '');
  sh.getRange(turno._fila, COLS_TURNOS.indexOf('Seña fecha') + 1).setValue(new Date());
  actualizarCobroEnHistoria_(turno['Email'], idTurno, 'Seña', m);
  log_('senia_terapeuta', idTurno + ' | ' + t['Terapeuta'] + ' | $' + m);
  return apiTerTurnos(token);
}

function exigirTurnoDelTerapeuta_(t, idTurno) {
  const turno = leerTabla_(NOMBRES.TURNOS).find(x => String(x['ID']).trim() === String(idTurno).trim());
  if (!turno) throw new Error('Turno no encontrado.');
  if (String(turno['Terapeuta']).trim() !== String(t['Terapeuta']).trim()) throw new Error('Ese turno no es tuyo.');
  return turno;
}
