/**
 * ============================================================
 *  SISTEMA DE TURNOS — CENTRO HOLÍSTICO
 *  01_Config.gs — Constantes y helpers compartidos
 * ============================================================
 */

const NOMBRES = {
  CONFIG: 'Config',
  SERVICIOS: 'Servicios',
  TERAPEUTAS: 'Terapeutas',
  ESPACIOS: 'Espacios',
  HORARIOS: 'Horarios',
  DISPONIBILIDAD: 'Disponibilidad',
  TURNOS: 'Turnos',
  CLIENTES: 'Clientes',
  LOG: 'Log'
};

const DIAS = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];

// Columnas de la pestaña Turnos (el orden importa: no cambiar sin migrar datos)
const COLS_TURNOS = [
  'ID', 'Creado', 'Semana', 'Fecha', 'Inicio', 'Fin',
  'Servicio', 'Terapeuta', 'Espacio',
  'Cliente', 'Email', 'Teléfono',
  'Estado', 'Seña $', 'Seña medio', 'Seña fecha',
  'Pago $', 'Pago medio', 'Pago fecha',
  'Encuesta', 'Origen', 'Notas',
  'EventoGeneral', 'EventoEspacio', 'EventoTerapeuta'
];

const COLS_CLIENTES = ['Email', 'Nombre', 'Teléfono', 'CarpetaID', 'HistoriaID', 'Primera visita', 'Última visita', 'Cant. turnos'];

const ESTADOS = {
  PENDIENTE: 'Pendiente',      // reservado, esperando confirmación del terapeuta
  RESERVADO: 'Reservado',      // confirmado
  RECHAZADO: 'Rechazado',      // el terapeuta no lo tomó
  CANCELADO: 'Cancelado',
  ASISTIO: 'Asistió',
  NO_ASISTIO: 'No asistió',
  FINALIZADO: 'Finalizado'
};

/* ---------- Acceso al Spreadsheet ---------- */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }

function hoja_(nombre) {
  const sh = ss_().getSheetByName(nombre);
  if (!sh) throw new Error('Falta la pestaña "' + nombre + '". Ejecutá "1. Crear estructura" desde el menú.');
  return sh;
}

/** Lee una pestaña como array de objetos {Encabezado: valor}. */
function leerTabla_(nombre) {
  const sh = hoja_(nombre);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values.shift().map(h => String(h).trim());
  return values
    .filter(r => r.some(c => c !== '' && c !== null))
    .map((r, i) => {
      const o = { _fila: i + 2 }; // número de fila real en la hoja
      headers.forEach((h, j) => { if (h) o[h] = r[j]; });
      return o;
    });
}

/* ---------- Config clave-valor ---------- */

function configVal_(clave, porDefecto) {
  const filas = leerTabla_(NOMBRES.CONFIG);
  const f = filas.find(r => String(r['Clave']).trim() === clave);
  return (f && f['Valor'] !== '' && f['Valor'] != null) ? f['Valor'] : porDefecto;
}

function setConfigVal_(clave, valor) {
  const sh = hoja_(NOMBRES.CONFIG);
  const datos = sh.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim() === clave) {
      sh.getRange(i + 1, 2).setValue(valor);
      return;
    }
  }
  sh.appendRow([clave, valor]);
}

/* ---------- Fechas y horas ---------- */

/** Date -> 'yyyy-MM-dd' en la zona horaria del sheet */
function fmtFecha_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }

/** 'yyyy-MM-dd' -> Date a las 00:00 hora local */
function parseFecha_(s) {
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) throw new Error('Fecha inválida: ' + s);
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 0, 0, 0);
}

/** Normaliza un valor de celda (Date o texto) a 'yyyy-MM-dd'. Devuelve '' si está vacío. */
function normFecha_(v) {
  if (v === '' || v == null) return '';
  if (v instanceof Date) return fmtFecha_(v);
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); // dd/mm/yyyy
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}

/** Celda de hora (Date o 'HH:mm') -> minutos desde medianoche. -1 si inválida. */
function aMinutos_(v) {
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);
  if (!m) return -1;
  const h = Number(m[1]), min = Number(m[2]);
  if (h > 23 || min > 59) return -1;
  return h * 60 + min;
}

/** Minutos desde medianoche -> 'HH:mm' */
function deMinutos_(min) {
  return ('0' + Math.floor(min / 60)).slice(-2) + ':' + ('0' + (min % 60)).slice(-2);
}

/** Lunes de la semana de una fecha (Date) -> Date */
function lunesDe_(fecha) {
  const d = new Date(fecha);
  d.setDate(d.getDate() - ((d.getDay() + 6) % 7));
  d.setHours(0, 0, 0, 0);
  return d;
}

/** Combina 'yyyy-MM-dd' + minutos -> Date */
function fechaHora_(fechaStr, minutos) {
  const d = parseFecha_(fechaStr);
  d.setMinutes(minutos);
  return d;
}

/* ---------- Log ---------- */

function log_(accion, detalle) {
  try {
    hoja_(NOMBRES.LOG).appendRow([new Date(), accion, detalle]);
  } catch (e) { /* el log nunca rompe el flujo */ }
}

/* ---------- Varios ---------- */

function nuevoIdTurno_(fechaStr) {
  return 'T-' + fechaStr.replace(/-/g, '') + '-' + Math.random().toString(36).slice(2, 6).toUpperCase();
}

function nuevoToken_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 20);
}
