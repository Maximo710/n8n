/**
 * ============================================================
 *  05_HistoriaClinica.gs — Carpeta + registro histórico por cliente
 *
 *  Flujo: al reservar, si el cliente (por email, o por nombre si
 *  no tiene email) no existe, se crea su carpeta en Drive con un
 *  spreadsheet "Historia Clínica" de dos pestañas:
 *    • Turnos  — se alimenta automáticamente
 *    • Notas de sesión — para que la dueña/terapeuta escriba a mano
 * ============================================================
 */

const COLS_HISTORIA = ['ID Turno', 'Fecha', 'Hora', 'Servicio', 'Terapeuta', 'Espacio', 'Estado', 'Seña $', 'Pago $', 'Notas'];

/** Busca el cliente en la pestaña Clientes; si no existe lo crea con carpeta + historia. */
function obtenerOCrearCliente_(nombre, email, telefono) {
  const clave = claveCliente_(nombre, email);
  const clientes = leerTabla_(NOMBRES.CLIENTES);
  let c = clientes.find(x => claveCliente_(x['Nombre'], x['Email']) === clave);
  const sh = hoja_(NOMBRES.CLIENTES);

  if (c) {
    // Actualizar última visita y contador
    sh.getRange(c._fila, COLS_CLIENTES.indexOf('Última visita') + 1).setValue(new Date());
    const colCant = COLS_CLIENTES.indexOf('Cant. turnos') + 1;
    sh.getRange(c._fila, colCant).setValue(Number(sh.getRange(c._fila, colCant).getValue() || 0) + 1);
    if (telefono && !c['Teléfono']) sh.getRange(c._fila, COLS_CLIENTES.indexOf('Teléfono') + 1).setValue(telefono);
    return c;
  }

  // Cliente nuevo → carpeta + historia clínica
  const raiz = DriveApp.getFolderById(configVal_('CARPETA_CLIENTES_ID', ''));
  const carpeta = raiz.createFolder(nombre + (email ? ' — ' + email : ''));
  const historia = SpreadsheetApp.create('Historia Clínica — ' + nombre);
  DriveApp.getFileById(historia.getId()).moveTo(carpeta);

  const shT = historia.getSheets()[0];
  shT.setName('Turnos');
  shT.getRange(1, 1, 1, COLS_HISTORIA.length).setValues([COLS_HISTORIA]).setFontWeight('bold').setBackground('#EDE7F6');
  shT.setFrozenRows(1);
  const shN = historia.insertSheet('Notas de sesión');
  shN.getRange(1, 1, 1, 3).setValues([['Fecha', 'Terapeuta', 'Nota']]).setFontWeight('bold').setBackground('#EDE7F6');
  shN.setFrozenRows(1);

  sh.appendRow([email || '', nombre, telefono || '', carpeta.getId(), historia.getId(), new Date(), new Date(), 1]);
  log_('cliente_nuevo', nombre + ' | ' + (email || 's/mail'));

  return { 'Email': email || '', 'Nombre': nombre, 'CarpetaID': carpeta.getId(), 'HistoriaID': historia.getId() };
}

function claveCliente_(nombre, email) {
  const e = String(email || '').trim().toLowerCase();
  return e ? 'e:' + e : 'n:' + String(nombre || '').trim().toLowerCase();
}

/** Agrega una fila al histórico del cliente. */
function agregarAHistoria_(cliente, datos) {
  try {
    const historia = SpreadsheetApp.openById(cliente['HistoriaID']);
    historia.getSheetByName('Turnos').appendRow([
      datos.id, datos.fecha, datos.inicio, datos.servicio, datos.terapeuta,
      datos.espacio, datos.estado, datos.senia || '', '', datos.notas || ''
    ]);
  } catch (e) { log_('error_historia', String(e)); }
}

/** Actualiza el Estado de un turno en la historia del cliente. */
function actualizarEstadoEnHistoria_(email, idTurno, estado) {
  actualizarHistoria_(email, idTurno, fila => { fila[COLS_HISTORIA.indexOf('Estado')] = estado; });
}

/** Vuelca seña o pago en la historia del cliente. */
function actualizarCobroEnHistoria_(email, idTurno, tipo, monto) {
  const col = tipo === 'Seña' ? COLS_HISTORIA.indexOf('Seña $') : COLS_HISTORIA.indexOf('Pago $');
  actualizarHistoria_(email, idTurno, fila => { fila[col] = monto; });
}

function actualizarHistoria_(email, idTurno, mutador) {
  try {
    // Localizar al cliente: primero por email, después por el turno
    let cliente = null;
    const clientes = leerTabla_(NOMBRES.CLIENTES);
    if (email) cliente = clientes.find(c => String(c['Email']).trim().toLowerCase() === String(email).trim().toLowerCase());
    if (!cliente) {
      const turno = leerTabla_(NOMBRES.TURNOS).find(t => String(t['ID']).trim() === String(idTurno).trim());
      if (turno) cliente = clientes.find(c => claveCliente_(c['Nombre'], c['Email']) === claveCliente_(turno['Cliente'], turno['Email']));
    }
    if (!cliente || !cliente['HistoriaID']) return;

    const sh = SpreadsheetApp.openById(cliente['HistoriaID']).getSheetByName('Turnos');
    const datos = sh.getDataRange().getValues();
    for (let i = 1; i < datos.length; i++) {
      if (String(datos[i][0]).trim() === String(idTurno).trim()) {
        mutador(datos[i]);
        sh.getRange(i + 1, 1, 1, datos[i].length).setValues([datos[i]]);
        return;
      }
    }
  } catch (e) { log_('error_historia_update', String(e)); }
}
