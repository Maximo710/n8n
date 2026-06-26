/**
 * ============================================================
 *  06_Encuestas.gs — Encuesta post-atención
 *
 *  Trigger horario: busca turnos cuya hora de fin ya pasó,
 *  que no estén cancelados y que no hayan recibido encuesta,
 *  les manda el mail y los marca. Si el estado seguía en
 *  "Reservado", lo pasa a "Finalizado".
 * ============================================================
 */

function enviarEncuestasPendientes() {
  const urlForm = String(configVal_('FORM_ENCUESTA_URL', '')).trim();
  if (!urlForm) { log_('encuestas', 'FORM_ENCUESTA_URL vacío en Config: no se envían encuestas.'); return; }

  const entry = String(configVal_('FORM_ENCUESTA_ENTRY', '')).trim();
  const nombreCentro = configVal_('NOMBRE_CENTRO', 'el centro');
  const ahora = new Date();
  const sh = hoja_(NOMBRES.TURNOS);
  const colEstado = COLS_TURNOS.indexOf('Estado') + 1;
  const colEncuesta = COLS_TURNOS.indexOf('Encuesta') + 1;

  let enviadas = 0;
  leerTabla_(NOMBRES.TURNOS).forEach(t => {
    try {
      if (t['Encuesta']) return;
      if (t['Estado'] === ESTADOS.CANCELADO) return;
      const fecha = normFecha_(t['Fecha']);
      const finMin = aMinutos_(t['Fin']);
      if (!fecha || finMin < 0) return;
      if (fechaHora_(fecha, finMin) > ahora) return; // todavía no terminó
      if (!validarEmail_(t['Email'])) {
        sh.getRange(t._fila, colEncuesta).setValue('sin email');
        return;
      }

      let link = urlForm;
      if (entry) link += (link.includes('?') ? '&' : '?') + 'usp=pp_url&' + entry + '=' + encodeURIComponent(t['ID']);

      MailApp.sendEmail({
        to: String(t['Email']).trim(),
        subject: '¿Cómo fue tu experiencia en ' + nombreCentro + '? 🌿',
        htmlBody:
          '<div style="font-family:Arial,sans-serif;font-size:14px;color:#333;line-height:1.6">' +
          '<p>Hola ' + escaparHtml_(String(t['Cliente']).split(' ')[0]) + ',</p>' +
          '<p>Gracias por visitarnos. Nos encantaría saber cómo fue tu sesión de <b>' +
          escaparHtml_(t['Servicio']) + '</b> con ' + escaparHtml_(t['Terapeuta']) + '.</p>' +
          '<p>Te toma menos de un minuto:</p>' +
          '<p><a href="' + link + '" style="background:#7E57C2;color:#fff;padding:12px 24px;border-radius:24px;text-decoration:none;display:inline-block">Responder la encuesta</a></p>' +
          '<p style="color:#888;font-size:12px">' + escaparHtml_(nombreCentro) + ' · Turno ' + t['ID'] + '</p>' +
          '</div>'
      });

      sh.getRange(t._fila, colEncuesta).setValue(new Date());
      if (t['Estado'] === ESTADOS.RESERVADO) sh.getRange(t._fila, colEstado).setValue(ESTADOS.FINALIZADO);
      enviadas++;
    } catch (e) { log_('error_encuesta', t['ID'] + ' | ' + String(e)); }
  });

  if (enviadas) log_('encuestas', enviadas + ' encuesta(s) enviada(s)');
}

function escaparHtml_(s) {
  return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
