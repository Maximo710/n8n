/**
 * ============================================================
 *  09_ApiActividades.gs — API de la vista web de actividades
 *
 *  La ruta se conecta desde doGet (ver snippet en INSTALACION):
 *    ?vista=actividades  → vista pública de inscripción
 * ============================================================
 */

/** Lista de actividades activas con cupos calculados, para la web. */
function apiActividadesListar() {
  const acts = leerTabla_(NOM_MOD.CATALOGO).filter(a =>
    String(a['Activo']).toUpperCase() === 'SI' && a['Actividad']);
  return acts.map(a => {
    const cupo = Number(a['Cupo']) || 0;
    const rest = cuposRestantes_(a);
    let cuando = '';
    if (a['Día'] && a['Hora']) cuando = a['Día'] + ' ' + a['Hora'] + ' hs';
    else if (a['Fecha inicio']) cuando = normFecha_(a['Fecha inicio']).split('-').reverse().join('/');
    const hasta = a['Fecha fin'] ? normFecha_(a['Fecha fin']).split('-').reverse().join('/') : '';
    return {
      id: String(a['ID']),
      tipo: String(a['Tipo']),
      actividad: String(a['Actividad']),
      profesor: String(a['Profesor'] || ''),
      cuando: cuando,
      hasta: hasta,
      duracion: a['Duración (min)'] || '',
      cobro: String(a['Cobro'] || ''),
      precio: a['Precio'] || '',
      cupoTotal: cupo,
      cupoRestante: rest,
      lleno: cupo > 0 && rest <= 0,
      notas: String(a['Notas'] || ''),
      link: String(a['Link'] || '')
    };
  });
}

function apiInscribir(datos) {
  datos.origen = 'web';
  return inscribir_(datos, false);
}
