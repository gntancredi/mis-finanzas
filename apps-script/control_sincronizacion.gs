/**
 * LOS SOLES - SEGUIMIENTO RRHH - V10
 * CONTROL DE SINCRONIZACIÓN ENTRE SOLAPAS ("reloj suizo")
 *
 * QUÉ HACE (todos los días 6:30 AM y cuando lo ejecutes a mano, sin usar Claude):
 *   Cruza TODAS las solapas contra las fuentes oficiales y escribe el
 *   resultado en la hoja "🔄 CONTROL SINCRONIZACIÓN" (la crea el script;
 *   es la ÚNICA hoja que el script reescribe).
 *
 *   CIRCUITO DE BAJA:  1) V10 (CD - SEGUIMIENTO con motivo BAJA / DESPIDO /
 *   RENUNCIA, o PERÍODO DE PRUEBA "⚫ BAJA")  →  2) Sistema RRHH (aparece en
 *   BASE - BAJAS y sale de BASE - NOMINA ACTIVA)  →  3) Liquidaciones (deja de
 *   estar activo en BASE DE DATOS - BAS / ARCA).
 *   La baja cuenta DESDE EL PASO 1: no hay que esperar a RRHH ni a Liquidaciones.
 *
 *   Cruces que hace:
 *    1. Baja que sigue apareciendo como activa en: _AUSENTES, TABLERO
 *       (licencia en curso / vencida sin alta), ART VIGENTES, MATERNIDAD,
 *       VAC A REPROGRAMAR, VAC - TABLERO, REQ. PARA EMPLEOS, COBERTURAS,
 *       VAC - COBERTORES (como cobertor), BASE - NOMINA ACTIVA y BAS.
 *    2. Circuito de baja trabado: falta el paso 2 (+7 días) o el paso 3
 *       (+10 días), o baja vieja de V10 que sigue activa (¿reingreso?).
 *    3. Bajas cargadas SIN legajo en BASE - BAJAS → busca el legajo por DNI.
 *    4. REQ. PARA EMPLEOS abiertos cuya vacación ya no existe.
 *    5. Ausentes / licencias de personas que no están en la nómina activa.
 *
 *   Si hay casos nuevos respecto del día anterior, manda un mail.
 *
 * REGLA DURA: no borra ni modifica datos cargados en ninguna solapa.
 *
 * INSTALACIÓN: en el mismo proyecto de Apps Script (Extensiones → Apps Script),
 *   archivo nuevo → pegar → guardar → ejecutar SYNC_instalar → autorizar.
 *
 * PARA TU SCRIPT ACTUAL (el que llena _AUSENTES y carga "🤖 AUTO" en
 * REQUERIMIENTOS): antes de agregar a alguien, preguntá
 *     if (SYNC_esBaja(legajo, nombre, fechaDesde)) continue;
 * así nunca vuelve a escribir a una persona dada de baja.
 */

const SYNC = {
  HOJA_SALIDA: '🔄 CONTROL SINCRONIZACIÓN',
  HORA: 6, MINUTO: 30,
  ENVIAR_MAIL: true,
  SIN_FECHA: new Date(2099, 11, 31)
};

// ───────────────────────── API para otros scripts ─────────────────────────

let SYNC_cache_ = null;

/**
 * true si la persona está dada de baja con fecha >= fechaDesde
 * (si no se pasa fecha, cualquier baja cuenta).
 */
function SYNC_esBaja(legajo, nombre, fechaDesde) {
  const b = SYNC_bajas_();
  const leg = String(legajo || '').trim().toUpperCase();
  let f = leg && b.porLegajo[leg];
  if (!f && nombre) f = b.porNombre[SYNC_norm_(nombre)];
  if (!f) return false;
  if (!(fechaDesde instanceof Date)) return true;
  return f.getTime() >= SYNC_dia_(fechaDesde).getTime();
}

// ───────────────────────── auditoría ─────────────────────────

function SYNC_auditar() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return;
  try {
    const ss = SpreadsheetApp.getActive();
    const tz = ss.getSpreadsheetTimeZone();
    const hoy = SYNC_dia_(new Date());
    SYNC_cache_ = null;
    const B = SYNC_bajas_();
    const nom = SYNC_nomina_(ss);
    const bas = SYNC_bas_(ss);
    const out = [];
    const add = (tipo, leg, nombre, solapa, detalle, accion) =>
      out.push([tipo, leg, nombre, solapa, detalle, accion]);
    const fbaja = l => B.porLegajo[String(l || '').trim().toUpperCase()];
    const fmt = d => (d instanceof Date) ? (d.getFullYear() >= 2099 ? 's/fecha' : Utilities.formatDate(d, tz, 'dd/MM/yyyy')) : String(d || '');
    // baja posterior o igual al inicio del evento → la fila ya no corresponde
    const bajaDesde = (l, desde) => {
      const f = fbaja(l);
      if (!f) return null;
      if (desde instanceof Date && f.getTime() < SYNC_dia_(desde).getTime()) return null; // reingreso
      return f;
    };

    // 1a) _AUSENTES
    SYNC_filas_(ss, '_AUSENTES', 2).forEach(r => {
      const f = bajaDesde(r[0], r[6]) || (SYNC_esBaja('', r[1], r[6]) ? B.porNombre[SYNC_norm_(r[1])] : null);
      if (f) add('🔻 BAJA ACTIVA EN OTRA SOLAPA', r[0], r[1], '_AUSENTES (Dashboard: Ausentes +3 días)',
        'Baja ' + fmt(f) + ' – figura ausente desde ' + fmt(r[6]),
        'El Dashboard ya la oculta. Corregir el script que llena _AUSENTES (usar SYNC_esBaja).');
      else if (r[0] && !nom.leg[r[0]] && !bas[r[0]]) add('❓ NO ESTÁ EN NÓMINA', r[0], r[1], '_AUSENTES', 'Ausente pero no figura activo en nómina ni BAS', 'Verificar si es baja no cargada');
    });

    // 1b) TABLERO licencias
    SYNC_filas_(ss, 'TABLERO', 6).forEach(r => {
      const abierta = (r[10] === 'En curso' && r[14] !== 'ALTA') || (r[10] === 'Vencida' && r[14] === '');
      if (!abierta || !r[0]) return;
      const f = bajaDesde(r[0], r[4]);
      if (f) add('🔻 BAJA ACTIVA EN OTRA SOLAPA', r[0], r[1], 'TABLERO (licencias)', r[10] + ' – baja ' + fmt(f), 'Cerrar la licencia (cargar ALTA / baja en CARGA)');
    });

    // 1c) ART VIGENTES (nuestros)
    SYNC_filas_(ss, 'ART VIGENTES (AUTO)', 2).forEach(r => {
      if (r[16] !== 'SÍ' || !r[0]) return;
      const f = bajaDesde(r[0], r[4]);
      if (f) add('🔻 BAJA ACTIVA EN OTRA SOLAPA', r[0], r[1], 'ART VIGENTES', 'ART desde ' + fmt(r[4]) + ' – baja ' + fmt(f), 'Verificar con la ART / cerrar siniestro');
    });

    // 1d) MATERNIDAD (protección especial → avisar siempre)
    SYNC_filas_(ss, 'MATERNIDAD - LCT', 5).forEach(r => {
      const f = r[0] && fbaja(r[0]);
      if (f) add('⚠ BAJA CON PROTECCIÓN (MATERNIDAD)', r[0], r[1], 'MATERNIDAD - LCT', 'Baja ' + fmt(f) + ' – ' + r[9], 'Consultar con Jefe de Personal: despido con protección por maternidad');
    });

    // 1e) VAC A REPROGRAMAR sin tildar
    SYNC_filas_(ss, 'VAC A REPROGRAMAR', 2).forEach(r => {
      const f = r[0] && r[12] !== true && bajaDesde(r[0], null);
      if (f) add('🔻 BAJA ACTIVA EN OTRA SOLAPA', r[0], r[1], 'VAC A REPROGRAMAR', 'Vac. ' + fmt(r[7]) + ' – baja ' + fmt(f), 'Tildar "ya reprogramada" (no corresponde: es baja)');
    });

    // 1f) VAC - TABLERO futuras
    SYNC_filas_(ss, 'VAC - TABLERO', 7).forEach(r => {
      if (!r[0] || !(r[5] instanceof Date) || SYNC_dia_(r[5]) < hoy) return;
      const f = fbaja(r[0]);
      const vigente = f && (B.oficial[String(r[0]).trim().toUpperCase()] || (hoy - f) / 86400000 <= 30);
      if (vigente) add('🔻 BAJA CON VACACIONES CARGADAS', r[0], r[1], 'VAC - TABLERO / BASE - VACACIONES', 'Vac. ' + fmt(r[4]) + ' al ' + fmt(r[5]) + ' – baja ' + fmt(f), 'Pedir que den de baja las vacaciones en el sistema');
    });

    // 1g + 4) REQ. PARA EMPLEOS abiertos
    const claveVac = new Set(SYNC_filas_(ss, 'VAC - TABLERO', 7).filter(r => r[0] && r[4] instanceof Date)
      .map(r => r[0] + '|' + SYNC_serial_(r[4], tz)));
    SYNC_filas_(ss, 'REQ. PARA EMPLEOS', 4).forEach(r => {
      const leg = r[14], estado = String(r[11] || '');
      if (!leg || /^⚪|^⚫|^✅/.test(estado)) return;
      const f = fbaja(leg);
      if (f) add('🔻 REQ DE UNA BAJA', leg, r[6], 'REQ. PARA EMPLEOS', 'Baja ' + fmt(f) + ' – ' + estado, 'Marcar "¿CÓMO SE CUBRE?" = CANCELADA (o pasar a reemplazo por baja)');
      else if (r[18] && !claveVac.has(String(r[18])) && r[16] instanceof Date && SYNC_dia_(r[16]) >= hoy)
        add('❓ REQ SIN VACACIÓN', leg, r[6], 'REQ. PARA EMPLEOS', 'La vacación ya no figura en BASE - VACACIONES', 'Confirmar si se canceló o cambió de fecha');
    });

    // 1h) COBERTURAS y VAC - COBERTORES (el cobertor no puede ser baja)
    SYNC_filas_(ss, 'COBERTURAS', 4).forEach(r => {
      if (!r[0] || /FINALIZADA/i.test(r[11])) return;
      [[r[7], r[8], 'cobertor'], [r[0], r[1], 'ausente']].forEach(([l, n, rol]) => {
        const leg = SYNC_legDe_(l, nom), f = leg && fbaja(leg);
        if (f) add('🔻 BAJA ACTIVA EN OTRA SOLAPA', leg, n, 'COBERTURAS', 'Es ' + rol + ' en una cobertura activa – baja ' + fmt(f), 'Reasignar la cobertura');
      });
    });
    SYNC_filas_(ss, 'VAC - COBERTORES', 4).forEach(r => {
      if (!r[2] || !(r[7] instanceof Date) || SYNC_dia_(r[7]) < hoy) return;
      const leg = SYNC_legDe_(r[2], nom), f = leg && fbaja(leg);
      if (f) add('🔻 COBERTOR DADO DE BAJA', leg, r[8], 'VAC - COBERTORES', 'Cubre a ' + r[4] + ' hasta ' + fmt(r[7]) + ' – baja ' + fmt(f), 'Asignar otro cobertor o pedir REQ');
    });

    // 2) Circuito de baja (V10 → Sistema RRHH → Liquidaciones)
    Object.keys(B.porLegajo).forEach(l => {
      const f = B.porLegajo[l];
      const dias = f.getFullYear() >= 2099 ? null : Math.round((hoy - f) / 86400000);
      const enRRHH = !!B.oficial[l], enNom = !!nom.leg[l], enBAS = !!bas[l];
      if (!enNom && !enBAS) return; // circuito completo
      const nombre = nom.leg[l] || '';
      if (!enRRHH && dias !== null && dias > 30)
        add('⚖ BAJA VIEJA QUE SIGUE ACTIVA', l, nombre, 'BAJAS - CIRCUITO', 'Baja en V10 del ' + fmt(f) + ' (' + dias + ' d) y sigue activo en ' + (enNom ? 'nómina ' : '') + (enBAS ? 'BAS' : ''),
          'Si REINGRESÓ: corregir la BAJA en Período de Prueba (col. U/W). Si es BAJA: cargarla en el Sistema RRHH y avisar a Liquidaciones');
      else if ((!enRRHH || enNom) && dias !== null && dias > 7)
        add('🔴 CIRCUITO TRABADO – SISTEMA RRHH', l, nombre, 'BAJAS - CIRCUITO', 'Baja ' + fmt(f) + ' hace ' + dias + ' d – ' + (enRRHH ? 'sigue en nómina' : 'no está en el reporte de BAJAS'), 'Cargar / verificar la baja en el Sistema RRHH');
      else if (enRRHH && !enNom && enBAS && dias !== null && dias > 10)
        add('🔴 CIRCUITO TRABADO – LIQUIDACIONES', l, nombre, 'BAJAS - CIRCUITO', 'Baja ' + fmt(f) + ' hace ' + dias + ' d – sigue ACTIVO en BAS', 'Reclamar a Liquidaciones la baja en ARCA y BAS');
    });

    // 3) Bajas sin legajo
    SYNC_filas_(ss, 'BASE - BAJAS', 2).forEach(r => {
      if (String(r[4] || '').trim()) return;
      const dni = String(r[3] || '').replace(/\D/g, '');
      const leg = nom.dni[dni] || '';
      add('🆔 BAJA SIN LEGAJO', leg || '—', r[2], 'BASE - BAJAS', 'DNI ' + dni + ' – baja ' + fmt(r[0]) + (leg ? ' → legajo encontrado por DNI: ' + leg : ''), leg ? 'Completar el legajo en el reporte de BAJAS' : 'Buscar el legajo en el sistema');
    });

    SYNC_escribir_(ss, out, tz);
  } finally {
    lock.releaseLock();
  }
}

function SYNC_instalar() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'SYNC_auditar').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('SYNC_auditar').timeBased().everyDays(1).atHour(SYNC.HORA).nearMinute(SYNC.MINUTO).create();
  SYNC_auditar();
}

// ───────────────────────── helpers ─────────────────────────

function SYNC_bajas_() {
  if (SYNC_cache_) return SYNC_cache_;
  const ss = SpreadsheetApp.getActive();
  const porLegajo = {}, porNombre = {}, oficial = {};
  const put = (m, k, f) => { if (k && (!m[k] || f > m[k])) m[k] = f; };
  SYNC_filas_(ss, 'BASE - BAJAS', 2).forEach(r => {
    const f = SYNC_fecha_(r[0]);
    const l = String(r[4] || '').trim().toUpperCase();
    put(porLegajo, l, f); put(oficial, l, f);
    if (r[2]) put(porNombre, SYNC_norm_(r[2]), f);
  });
  SYNC_filas_(ss, 'PERIODO DE PRUEBA - SEGUIMIENTO', 3).forEach(r => {
    const l = String(r[0] || '').trim().toUpperCase();
    if (l && /^⚫ BAJA/.test(String(r[23] || ''))) put(porLegajo, l, SYNC_fecha_(r[20]));
  });
  // CD - SEGUIMIENTO: bajas cargadas en V10 en los últimos 60 días
  const limite = new Date(); limite.setDate(limite.getDate() - 60);
  SYNC_filas_(ss, 'CD - SEGUIMIENTO', 2).forEach(r => {
    const m = String(r[1] || '').toUpperCase().match(/MA?\d+/);
    const mot = String(r[7] || '').toUpperCase();
    if (!m || !/\bBAJA\b|DESPID|RENUNC|JUBILAC|DESVINCUL/.test(mot)) return;
    const fcd = SYNC_fecha_(r[0]);
    if (fcd < limite) return;
    let f = fcd;
    const d = mot.match(/(\d{1,2})[\/-](\d{1,2})/);
    if (d && fcd.getFullYear() < 2099) f = new Date(fcd.getFullYear(), +d[2] - 1, +d[1]);
    put(porLegajo, m[0], f);
  });
  SYNC_cache_ = { porLegajo, porNombre, oficial };
  return SYNC_cache_;
}

function SYNC_nomina_(ss) {
  const leg = {}, dni = {};
  SYNC_filas_(ss, 'BASE - NOMINA ACTIVA', 2).forEach(r => {
    const l = String(r[3] || '').trim().toUpperCase();
    if (!l) return;
    leg[l] = r[1];
    const d = String(r[2] || '').replace(/\D/g, '');
    if (d) dni[d] = l;
  });
  return { leg, dni };
}

function SYNC_bas_(ss) {
  const m = {};
  SYNC_filas_(ss, 'BASE DE DATOS - BAS', 2).forEach(r => {
    if (r[9] === 'SÍ') m[String(r[1] || '').trim().toUpperCase()] = true;
  });
  return m;
}

/** Acepta legajo (M12345 / MA1234) o DNI. */
function SYNC_legDe_(x, nom) {
  const s = String(x || '').trim().toUpperCase();
  if (/^M/.test(s)) return s;
  const d = s.replace(/\D/g, '');
  return nom.dni[d] || '';
}

function SYNC_filas_(ss, hoja, filaInicio) {
  const sh = ss.getSheetByName(hoja);
  if (!sh || sh.getLastRow() < filaInicio) return [];
  return sh.getRange(filaInicio, 1, sh.getLastRow() - filaInicio + 1, sh.getLastColumn()).getValues();
}

function SYNC_norm_(s) {
  return String(s).toUpperCase().replace(/[^A-ZÑÁÉÍÓÚÜ0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
}

function SYNC_fecha_(v) {
  if (v instanceof Date) return SYNC_dia_(v);
  const m = String(v || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  const i = String(v || '').match(/(\d{4})-(\d{2})-(\d{2})/);
  if (i) return new Date(+i[1], +i[2] - 1, +i[3]);
  return SYNC.SIN_FECHA;
}

function SYNC_dia_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }

function SYNC_serial_(d, tz) {
  const p = Utilities.formatDate(d, tz, 'yyyy-M-d').split('-').map(Number);
  return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
}

function SYNC_escribir_(ss, out, tz) {
  let sh = ss.getSheetByName(SYNC.HOJA_SALIDA);
  if (!sh) sh = ss.insertSheet(SYNC.HOJA_SALIDA);
  const props = PropertiesService.getDocumentProperties();
  const previas = new Set(JSON.parse(props.getProperty('SYNC_claves') || '[]'));
  const claves = out.map(r => r[0] + '|' + r[1] + '|' + r[3]);
  const nuevos = out.filter((r, i) => !previas.has(claves[i]));
  props.setProperty('SYNC_claves', JSON.stringify(claves));

  sh.clear();
  sh.getRange(1, 1).setValue('🔄 CONTROL DE SINCRONIZACIÓN · ' + Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm') +
    ' · ' + out.length + ' casos (' + nuevos.length + ' nuevos)').setFontWeight('bold').setFontSize(13);
  const cab = [['TIPO', 'LEGAJO', 'NOMBRE', 'SOLAPA', 'DETALLE', '👉 QUÉ HACER']];
  sh.getRange(3, 1, 1, 6).setValues(cab).setFontWeight('bold').setBackground('#1f4e78').setFontColor('#ffffff');
  if (out.length) {
    out.sort((a, b) => a[0].localeCompare(b[0]) || String(a[1]).localeCompare(String(b[1])));
    sh.getRange(4, 1, out.length, 6).setValues(out).setWrap(true).setVerticalAlignment('top');
  } else {
    sh.getRange(4, 1).setValue('✅ Todo sincronizado: no hay inconsistencias.');
  }
  sh.setFrozenRows(3);
  [260, 80, 230, 230, 380, 380].forEach((w, i) => sh.setColumnWidth(i + 1, w));

  if (SYNC.ENVIAR_MAIL && nuevos.length) {
    const html = '<p><b>' + nuevos.length + ' inconsistencias nuevas</b> en ' + ss.getName() + ':</p>' +
      '<table border="1" cellpadding="4" style="border-collapse:collapse;font-family:Arial;font-size:12px"><tr style="background:#1f4e78;color:#fff">' +
      cab[0].map(c => '<th>' + c + '</th>').join('') + '</tr>' +
      nuevos.map(r => '<tr>' + r.map(c => '<td>' + c + '</td>').join('') + '</tr>').join('') +
      '</table><p><a href="' + ss.getUrl() + '#gid=' + sh.getSheetId() + '">Ver CONTROL SINCRONIZACIÓN</a></p>';
    MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: '🔄 Control RRHH: ' + nuevos.length + ' inconsistencias nuevas', htmlBody: html });
  }
}
