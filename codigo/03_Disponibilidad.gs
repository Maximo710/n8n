/**
 * ============================================================
 *  03_Disponibilidad.gs — Motor de disponibilidad
 *
 *  Un horario está libre si cumple LAS CUATRO capas:
 *   1) Está dentro del horario del centro (pestaña Horarios)
 *   2) Está dentro de la disponibilidad del terapeuta
 *      (pestaña Disponibilidad: filas de esa semana si existen,
 *       si no, las filas recurrentes con SemanaDel vacío)
 *   3) El calendario del terapeuta está libre
 *   4) Al menos un espacio apto para el servicio está libre
 * ============================================================
 */

/** Rangos [desde,hasta] en minutos del horario del centro para una fecha. */
function rangosCentro_(fecha) {
  const dia = DIAS[fecha.getDay()];
  return leerTabla_(NOMBRES.HORARIOS)
    .filter(h => String(h['Día']).trim() === dia)
    .map(h => [aMinutos_(h['Apertura']), aMinutos_(h['Cierre'])])
    .filter(r => r[0] >= 0 && r[1] > r[0]);
}

/**
 * Rangos de disponibilidad del terapeuta para una fecha.
 * Regla: si el terapeuta cargó CUALQUIER fila para esa semana específica,
 * esa semana se rige SOLO por sus filas específicas (pisa lo recurrente).
 */
function rangosTerapeuta_(terapeuta, fecha) {
  const dia = DIAS[fecha.getDay()];
  const lunes = fmtFecha_(lunesDe_(fecha));
  const todas = leerTabla_(NOMBRES.DISPONIBILIDAD)
    .filter(d => String(d['Terapeuta']).trim() === String(terapeuta).trim());

  const tieneSemana = todas.some(d => normFecha_(d['SemanaDel']) === lunes);
  const filtradas = todas.filter(d => {
    const sem = normFecha_(d['SemanaDel']);
    return tieneSemana ? sem === lunes : sem === '';
  });

  return filtradas
    .filter(d => String(d['Día']).trim() === dia)
    .map(d => [aMinutos_(d['Desde']), aMinutos_(d['Hasta'])])
    .filter(r => r[0] >= 0 && r[1] > r[0]);
}

/** Intersección de dos listas de rangos de minutos. */
function interseccionRangos_(a, b) {
  const out = [];
  a.forEach(ra => b.forEach(rb => {
    const ini = Math.max(ra[0], rb[0]);
    const fin = Math.min(ra[1], rb[1]);
    if (fin > ini) out.push([ini, fin]);
  }));
  return out;
}

/** Espacios activos aptos para un servicio. */
function espaciosParaServicio_(servicio) {
  return leerTabla_(NOMBRES.ESPACIOS).filter(e => {
    if (String(e['Activo']).toUpperCase() !== 'SI') return false;
    const permitidos = String(e['Servicios permitidos'] || '').trim();
    if (!permitidos) return true; // vacío = sirve para todo
    return permitidos.split(',').map(s => s.trim().toLowerCase()).includes(String(servicio).trim().toLowerCase());
  });
}

/** Intervalos ocupados [iniMin, finMin] de un calendario en una fecha. */
function ocupadosDelDia_(calendarId, fecha) {
  if (!calendarId) return [];
  const cal = CalendarApp.getCalendarById(calendarId);
  if (!cal) return [];
  const ini = new Date(fecha); ini.setHours(0, 0, 0, 0);
  const fin = new Date(fecha); fin.setHours(23, 59, 59, 0);
  return cal.getEvents(ini, fin).map(ev => {
    const a = Math.max(0, (ev.getStartTime() - ini) / 60000);
    const b = Math.min(24 * 60, (ev.getEndTime() - ini) / 60000);
    return [a, b];
  }).filter(r => r[1] > r[0]);
}

function chocaCon_(iniMin, finMin, ocupados) {
  return ocupados.some(o => iniMin < o[1] && finMin > o[0]);
}

/**
 * Slots disponibles para servicio + terapeuta + fecha.
 * Devuelve [{inicio:'10:00', fin:'11:00', espacio:'Sala 1'}, ...]
 * esAdmin=true ignora la ventana de reserva y la anticipación mínima.
 */
function obtenerSlots_(servicioNombre, terapeutaNombre, fechaStr, esAdmin) {
  const servicio = leerTabla_(NOMBRES.SERVICIOS).find(s =>
    String(s['Servicio']).trim() === String(servicioNombre).trim() &&
    String(s['Activo']).toUpperCase() === 'SI');
  if (!servicio) throw new Error('Servicio no encontrado o inactivo: ' + servicioNombre);
  const dur = Number(servicio['Duración (min)']);
  if (!dur || dur <= 0) throw new Error('El servicio "' + servicioNombre + '" no tiene duración válida.');

  const terapeuta = leerTabla_(NOMBRES.TERAPEUTAS).find(t =>
    String(t['Terapeuta']).trim() === String(terapeutaNombre).trim() &&
    String(t['Activo']).toUpperCase() === 'SI');
  if (!terapeuta) throw new Error('Terapeuta no encontrado o inactivo: ' + terapeutaNombre);

  const fecha = parseFecha_(fechaStr);
  const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  if (fecha < hoy) return [];

  if (!esAdmin) {
    const maxDias = Number(configVal_('DIAS_RESERVA_WEB', 21));
    const limite = new Date(hoy); limite.setDate(limite.getDate() + maxDias);
    if (fecha > limite) return [];
  }

  // Capas 1 y 2
  const base = interseccionRangos_(rangosCentro_(fecha), rangosTerapeuta_(terapeutaNombre, fecha));
  if (!base.length) return [];

  // Capa 3: agenda del terapeuta
  const ocupadoTer = ocupadosDelDia_(terapeuta['CalendarID'], fecha);

  // Capa 4: agendas de espacios aptos
  const espacios = espaciosParaServicio_(servicioNombre);
  if (!espacios.length) return [];
  const ocupadoEsp = {};
  espacios.forEach(e => { ocupadoEsp[e['Espacio']] = ocupadosDelDia_(e['CalendarID'], fecha); });

  // Anticipación mínima si la fecha es hoy
  const paso = Number(configVal_('PASO_MINUTOS', 30));
  const ahora = new Date();
  const esHoy = fmtFecha_(ahora) === fechaStr;
  const minDesde = esHoy ? (ahora.getHours() * 60 + ahora.getMinutes() + (esAdmin ? 0 : Number(configVal_('ANTICIPACION_MIN', 120)))) : 0;

  const slots = [];
  base.forEach(rango => {
    let t = Math.ceil(rango[0] / paso) * paso; // alinear a la grilla
    for (; t + dur <= rango[1]; t += paso) {
      if (t < minDesde) continue;
      if (chocaCon_(t, t + dur, ocupadoTer)) continue;
      const espacioLibre = espacios.find(e => !chocaCon_(t, t + dur, ocupadoEsp[e['Espacio']]));
      if (!espacioLibre) continue;
      slots.push({ inicio: deMinutos_(t), fin: deMinutos_(t + dur), espacio: espacioLibre['Espacio'] });
    }
  });
  return slots;
}
