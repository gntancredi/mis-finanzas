/**
 * LOS SOLES - SEGUIMIENTO RRHH - V10
 * Automatización: vacaciones → REQ. PARA EMPLEOS  +  aviso de conflictos
 *
 * QUÉ HACE (todos los días a las 7 AM, sin usar Claude):
 *   1) Lee 'VAC - TABLERO' y, para cada persona que sale de vacaciones
 *      en 15 días o menos (y todavía no volvió), agrega UNA fila nueva
 *      al final de 'REQ. PARA EMPLEOS' si aún no existe (control por CLAVE).
 *   2) Le manda un mail a la cuenta que instaló el script con:
 *      - los REQ nuevos generados hoy
 *      - las próximas salidas (30 días) con CONFLICTO (licencia, ART,
 *        maternidad, vacaciones a reprogramar, baja).
 *
 * REGLA DURA: nunca borra ni modifica filas existentes. Solo agrega filas
 * nuevas y escribe únicamente las columnas A:G y O:T (las columnas
 * H:K son manuales y L:N son fórmulas automáticas).
 *
 * INSTALACIÓN (una sola vez):
 *   Extensiones → Apps Script → archivo nuevo (+) → pegar todo esto →
 *   Guardar → elegir la función VACREQ_instalar → Ejecutar → Autorizar.
 */

const VACREQ = {
  HOJA_TABLERO: 'VAC - TABLERO',
  HOJA_REQ: 'REQ. PARA EMPLEOS',
  HOJA_NOMBRES: '_NOMBRES SEXO',
  FILA_INICIO_TABLERO: 7,   // datos desde fila 7 (A:N)
  FILA_INICIO_REQ: 4,       // datos desde fila 4 (A:T)
  DIAS_ANTICIPO: 15,        // las vacaciones se cargan 15 días antes
  DIAS_AVISO: 30,           // ventana para el mail de conflictos
  RESPONSABLE: 'CESAR -GERMAN',
  ENVIAR_MAIL: true,
  HORA_TRIGGER: 7,
  TURNOS: { 'MAÑANA': '06 A 14', 'MANANA': '06 A 14', 'TARDE': '14 A 22', 'NOCHE': '22 A 06' }
};

/** Generación diaria. Puede ejecutarse a mano cuantas veces se quiera (no duplica). */
function VACREQ_generar() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return;
  try {
    const ss = SpreadsheetApp.getActive();
    const tz = ss.getSpreadsheetTimeZone();
    const shT = ss.getSheetByName(VACREQ.HOJA_TABLERO);
    const shR = ss.getSheetByName(VACREQ.HOJA_REQ);
    if (!shT || !shR) throw new Error('Faltan las hojas VAC - TABLERO o REQ. PARA EMPLEOS');

    const hoy = VACREQ_serial_(new Date(), tz);
    const sexo = VACREQ_mapaSexo_(ss);

    // Claves ya cargadas en REQ (columna S)
    const ultR = shR.getLastRow();
    const claves = new Set();
    if (ultR >= VACREQ.FILA_INICIO_REQ) {
      shR.getRange(VACREQ.FILA_INICIO_REQ, 19, ultR - VACREQ.FILA_INICIO_REQ + 1, 1)
        .getValues().forEach(r => { if (r[0]) claves.add(String(r[0]).trim()); });
    }

    // Tablero A:N
    const ultT = shT.getLastRow();
    if (ultT < VACREQ.FILA_INICIO_TABLERO) return;
    const datos = shT.getRange(VACREQ.FILA_INICIO_TABLERO, 1, ultT - VACREQ.FILA_INICIO_TABLERO + 1, 14).getValues();

    const nuevas = [];      // filas para REQ
    const resumen = [];     // para el mail
    const conflictos = [];  // para el mail

    datos.forEach(r => {
      const leg = String(r[0] || '').trim();
      if (!leg || !(r[4] instanceof Date) || !(r[5] instanceof Date)) return;
      const nombre = String(r[1] || '').trim();
      const servicio = String(r[2] || '').trim();
      const turno = String(r[3] || '').trim().toUpperCase();
      const dDesde = VACREQ_serial_(r[4], tz);
      const dHasta = VACREQ_serial_(r[5], tz);
      const supervisor = String(r[7] || '').trim();
      const cobertura = String(r[11] || '').trim();
      const conflicto = String(r[12] || '').trim();
      const faltan = dDesde - hoy;

      if (conflicto && !/^⛔/.test(String(r[8] || '')) && dHasta >= hoy && faltan <= VACREQ.DIAS_AVISO) {
        conflictos.push([leg, nombre, servicio, Utilities.formatDate(r[4], tz, 'dd/MM/yyyy'), conflicto]);
      }

      if (faltan > VACREQ.DIAS_ANTICIPO || dHasta < hoy) return;
      // Cruce con bajas: una persona dada de baja no sale de vacaciones → no se pide reemplazo
      if (/^⛔/.test(String(r[8] || '')) || /Dado de baja/.test(conflicto)) return;
      if (typeof SYNC_esBaja === 'function' && SYNC_esBaja(leg, nombre, null)) return;
      const clave = leg + '|' + dDesde;
      if (claves.has(clave)) return;
      // Si ya tiene cobertor cargado en VAC - COBERTORES no hace falta REQ
      if (cobertura && !/^📝|^🔴|^🟠/.test(cobertura)) return;

      const salida = Utilities.formatDate(r[4], tz, 'dd/MM/yyyy');
      const fila = new Array(20).fill(null);
      fila[0] = servicio;                                   // A SERVICIO
      fila[1] = 1;                                          // B Cantidad
      fila[2] = VACREQ.TURNOS[turno] || r[3];               // C TURNO
      fila[3] = VACREQ_sexo_(nombre, sexo);                 // D Sexo
      fila[4] = VACREQ.RESPONSABLE;                         // E Responsable
      fila[5] = VACREQ_fecha_(hoy);                         // F Fecha Solicitud
      fila[6] = 'X VACACIONES ' + nombre + ' ' + leg + ' SALE ' + salida; // G Motivo
      fila[14] = leg;                                       // O LEGAJO QUE SALE
      fila[15] = VACREQ_fecha_(dDesde);                     // P VAC. DESDE
      fila[16] = VACREQ_fecha_(dHasta);                     // Q VAC. HASTA
      fila[17] = supervisor;                                // R SUPERVISOR
      fila[18] = clave;                                     // S CLAVE
      fila[19] = '🤖 AUTO ' + Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm'); // T ORIGEN
      nuevas.push(fila);
      claves.add(clave);
      resumen.push([leg, nombre, servicio, salida, conflicto || '—']);
    });

    if (nuevas.length) {
      // Primera fila libre según la columna A (no toca filas con datos)
      const colA = shR.getRange(VACREQ.FILA_INICIO_REQ, 1, Math.max(shR.getLastRow(), VACREQ.FILA_INICIO_REQ) - VACREQ.FILA_INICIO_REQ + 1, 1).getValues();
      let libre = VACREQ.FILA_INICIO_REQ;
      for (let i = colA.length - 1; i >= 0; i--) { if (colA[i][0] !== '') { libre = VACREQ.FILA_INICIO_REQ + i + 1; break; } }
      if (libre + nuevas.length - 1 > shR.getMaxRows()) {
        shR.insertRowsAfter(shR.getMaxRows(), libre + nuevas.length - 1 - shR.getMaxRows());
      }
      shR.getRange(libre, 1, nuevas.length, 7).setValues(nuevas.map(f => f.slice(0, 7)));   // A:G
      shR.getRange(libre, 15, nuevas.length, 6).setValues(nuevas.map(f => f.slice(14, 20))); // O:T
      shR.getRange(libre, 6, nuevas.length, 1).setNumberFormat('dd/MM/yyyy');
      shR.getRange(libre, 16, nuevas.length, 2).setNumberFormat('dd/MM/yyyy');
    }

    if (VACREQ.ENVIAR_MAIL && (resumen.length || conflictos.length)) {
      VACREQ_mail_(ss, resumen, conflictos);
    }
  } finally {
    lock.releaseLock();
  }
}

/** Instala el disparador diario (7 AM) y ejecuta una vez. */
function VACREQ_instalar() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'VACREQ_generar')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('VACREQ_generar').timeBased().everyDays(1).atHour(VACREQ.HORA_TRIGGER).create();
  VACREQ_generar();
}

/** Quita el disparador diario (por si se quiere pausar). */
function VACREQ_desinstalar() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'VACREQ_generar')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// ───────────────────────── helpers ─────────────────────────

/** Fecha → número de serie de Sheets (días desde 30/12/1899) en la zona horaria de la planilla. */
function VACREQ_serial_(d, tz) {
  const p = Utilities.formatDate(d, tz, 'yyyy-M-d').split('-').map(Number);
  return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
}

/** Serie → Date (mediodía, evita corrimientos de zona horaria). */
function VACREQ_fecha_(serial) {
  const ms = Date.UTC(1899, 11, 30) + serial * 86400000;
  const u = new Date(ms);
  return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), 12, 0, 0);
}

function VACREQ_mapaSexo_(ss) {
  const m = {};
  const sh = ss.getSheetByName(VACREQ.HOJA_NOMBRES);
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
    if (r[0]) m[String(r[0]).trim().toUpperCase()] = String(r[1]).trim().toUpperCase();
  });
  return m;
}

/** Busca el sexo por los nombres de pila (formato APELLIDO NOMBRE): primero las palabras después del apellido. */
function VACREQ_sexo_(nombre, mapa) {
  const pal = String(nombre).toUpperCase().split(/\s+/).filter(Boolean);
  for (let i = 1; i < pal.length; i++) if (mapa[pal[i]]) return mapa[pal[i]];
  if (pal.length && mapa[pal[0]]) return mapa[pal[0]];
  return 'REVISAR';
}

function VACREQ_mail_(ss, nuevos, conflictos) {
  const tabla = (titulo, filas, cab) => !filas.length ? '' :
    '<h3>' + titulo + ' (' + filas.length + ')</h3><table border="1" cellpadding="4" style="border-collapse:collapse;font-family:Arial;font-size:12px">' +
    '<tr style="background:#1f4e78;color:#fff">' + cab.map(c => '<th>' + c + '</th>').join('') + '</tr>' +
    filas.map(f => '<tr>' + f.map(c => '<td>' + c + '</td>').join('') + '</tr>').join('') + '</table>';
  const html =
    '<p>Resumen automático de <b>' + ss.getName() + '</b>.</p>' +
    tabla('📝 REQ nuevos en REQ. PARA EMPLEOS — definir si se cubre INTERNO o se CONTRATA', nuevos, ['Legajo', 'Nombre', 'Servicio', 'Sale', 'Conflicto']) +
    tabla('⚠ Próximas salidas de vacaciones con CONFLICTO (30 días)', conflictos, ['Legajo', 'Nombre', 'Servicio', 'Sale', 'Conflicto']) +
    '<p><a href="' + ss.getUrl() + '">Abrir la planilla</a></p>';
  const asunto = '🏖️ Vacaciones: ' + nuevos.length + ' REQ nuevos · ' + conflictos.length + ' con conflicto';
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: asunto, htmlBody: html });
}
