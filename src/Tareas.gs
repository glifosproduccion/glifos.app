/**
 * Glifos · Tareas por zona y perfiles de artista
 *
 * Tareas: las de "Tareas modelo" aparecen como sugeridas en cada zona (y las del conversatorio aparte).
 * Cada director agrega las de su área al plan, crea las suyas, asigna responsable y fecha.
 * Quien tiene una tarea asignada la marca: Pendiente · En curso · Bloqueada · Lista.
 */

// Columnas de Tareas (1 = A)
const T = { ID: 1, ORIGEN: 2, CODIGO: 3, ZONA: 4, ETAPA: 5, NIVEL: 6, TAREA: 7, AREA: 8, RESPONSABLE: 9,
            FECHA: 10, DEPENDE: 11, ESTADO: 12, MOTIVO: 13, EVIDENCIA: 14, ACTUALIZADA: 15 };
const COLS_TAREA = 15;
const ESTADOS_TAREA = ['Pendiente', 'En curso', 'Bloqueada', 'Lista'];
const ZONAS_TAREA = ['Zona 1', 'Zona 2', 'Zona 3', 'Zona 4', 'Zona 5'];
const ZONA_CONVERSATORIO = 'Conversatorio';
const ZONA_GENERAL = 'General';
const MESES = { ene: 0, feb: 1, mar: 2, abr: 3, may: 4, jun: 5, jul: 6, ago: 7, sep: 8, oct: 9, nov: 10, dic: 11 };

/* ───────────── Lo que ve cada quien ───────────── */

function opcionesTareas(token) {
  const yo = sesion_(token);
  const personas = hoja_('Personas').getRange(2, 1, Math.max(hoja_('Personas').getLastRow() - 1, 1), 7).getValues()
    .filter(function (f) { return f[2] && f[5] && f[5] !== 'Sin acceso' && f[6] !== 'Inactivo'; })
    .map(function (f) { return { nombre: f[1] || f[2], correo: normalizar_(f[2]), area: f[4] }; });
  const areas = hoja_('App_Listas').getRange(2, 4, 20, 1).getValues().map(function (f) { return f[0]; }).filter(String);
  return {
    zonas: ZONAS_TAREA.concat([ZONA_CONVERSATORIO, ZONA_GENERAL]),
    areas: areas, estados: ESTADOS_TAREA, personas: personas,
    puedeOrganizar: puedeOrganizar_(yo), miArea: yo.area
  };
}

function listarTareas(token) {
  const yo = sesion_(token);
  const plan = leerTareas_();
  const visibles = plan.filter(function (t) { return puedeVer_(yo, t); });

  // Sugeridas: tareas modelo × zona que todavía no están en el plan
  let sugeridas = [];
  if (puedeOrganizar_(yo)) {
    const enPlan = {};
    plan.forEach(function (t) { if (t.codigo) enPlan[t.codigo + '|' + t.zona] = true; });
    leerModelo_().forEach(function (m) {
      const zonas = m.codigo.charAt(0) === 'C' ? [ZONA_CONVERSATORIO] : ZONAS_TAREA;
      zonas.forEach(function (z) {
        if (enPlan[m.codigo + '|' + z]) return;
        if (yo.nivel !== NIVEL_DIRECCION && m.area !== yo.area) return;
        sugeridas.push({ codigo: m.codigo, zona: z, etapa: m.etapa, nivel: m.nivel, tarea: m.tarea, area: m.area,
                         limite: m.limite, fecha: m.fecha, hecha: m.hecha, nota: m.nota });
      });
    });
  }
  const hoy = Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd');
  visibles.forEach(function (t) { t.atrasada = t.estado !== 'Lista' && t.fecha && t.fecha < hoy; });
  return { plan: visibles, sugeridas: sugeridas };
}

/** Agrega al plan una o varias tareas sugeridas: [{codigo, zona}] */
function agregarSugeridas(token, items) {
  const yo = sesion_(token);
  if (!puedeOrganizar_(yo)) throw new Error('Solo Dirección y directores de área organizan tareas.');
  const modelo = {};
  leerModelo_().forEach(function (m) { modelo[m.codigo] = m; });
  return conBloqueo_(function () {
    const enPlan = {};
    leerTareas_().forEach(function (t) { if (t.codigo) enPlan[t.codigo + '|' + t.zona] = true; });
    const filas = [];
    (items || []).forEach(function (it) {
      const m = modelo[it.codigo];
      if (!m || enPlan[it.codigo + '|' + it.zona]) return;
      if (yo.nivel !== NIVEL_DIRECCION && m.area !== yo.area) return;
      const f = new Array(COLS_TAREA).fill('');
      f[T.ID - 1] = nuevoIdTarea_(filas.length);
      f[T.ORIGEN - 1] = 'Modelo'; f[T.CODIGO - 1] = m.codigo; f[T.ZONA - 1] = it.zona;
      f[T.ETAPA - 1] = m.etapa; f[T.NIVEL - 1] = m.nivel; f[T.TAREA - 1] = m.tarea; f[T.AREA - 1] = m.area;
      f[T.FECHA - 1] = m.fecha ? new Date(m.fecha + 'T12:00:00') : '';
      f[T.ESTADO - 1] = 'Pendiente'; f[T.ACTUALIZADA - 1] = new Date();
      filas.push(f);
      enPlan[it.codigo + '|' + it.zona] = true;
    });
    if (filas.length) {
      const h = hoja_('Tareas');
      h.getRange(h.getLastRow() + 1, 1, filas.length, COLS_TAREA).setValues(filas);
    }
    return { ok: true, agregadas: filas.length };
  });
}

function crearTarea(token, d) {
  const yo = sesion_(token);
  if (!puedeOrganizar_(yo)) throw new Error('Solo Dirección y directores de área crean tareas.');
  if (!String(d.tarea || '').trim()) throw new Error('Escribe la tarea.');
  if (!d.zona) throw new Error('Elige la zona.');
  const area = yo.nivel === NIVEL_DIRECCION ? (d.area || yo.area) : yo.area;
  const f = new Array(COLS_TAREA).fill('');
  f[T.ID - 1] = nuevoIdTarea_(0);
  f[T.ORIGEN - 1] = 'Propia'; f[T.ZONA - 1] = d.zona; f[T.ETAPA - 1] = d.etapa || '';
  f[T.TAREA - 1] = String(d.tarea).trim(); f[T.AREA - 1] = area;
  f[T.RESPONSABLE - 1] = normalizar_(d.responsable);
  f[T.FECHA - 1] = d.fecha ? new Date(d.fecha + 'T12:00:00') : '';
  f[T.DEPENDE - 1] = d.depende || '';
  f[T.ESTADO - 1] = 'Pendiente'; f[T.ACTUALIZADA - 1] = new Date();
  conBloqueo_(function () { hoja_('Tareas').appendRow(f); });
  if (f[T.RESPONSABLE - 1] && f[T.RESPONSABLE - 1] !== yo.correo) avisarAsignacion_(f);
  return { ok: true };
}

/** Cambia estado, responsable, fecha o dependencia. Quien no organiza solo cambia el estado de lo suyo. */
function actualizarTarea(token, id, c, archivo) {
  const yo = sesion_(token);
  let avisar = null;
  conBloqueo_(function () {
    const h = hoja_('Tareas');
    const fila = filaTarea_(id);
    const f = h.getRange(fila, 1, 1, COLS_TAREA).getValues()[0];
    const t = filaATarea_(f);
    const organiza = puedeOrganizar_(yo) && (yo.nivel === NIVEL_DIRECCION || t.area === yo.area);
    if (!organiza && t.responsable !== yo.correo) throw new Error('Esta tarea no está a tu cargo.');

    if (c.estado) {
      if (ESTADOS_TAREA.indexOf(c.estado) < 0) throw new Error('Estado no válido.');
      if (c.estado === 'Bloqueada' && !String(c.motivo || '').trim()) throw new Error('Escribe por qué está bloqueada.');
      f[T.ESTADO - 1] = c.estado;
      f[T.MOTIVO - 1] = c.estado === 'Bloqueada' ? String(c.motivo).trim() : '';
    }
    if (archivo && archivo.base64) {
      f[T.EVIDENCIA - 1] = guardarArchivo_(archivo, '05 Zonas', t.zona || ZONA_GENERAL, 'Evidencia ' + (t.codigo || t.id));
    }
    if (organiza) {
      if (c.responsable !== undefined) {
        const nuevo = normalizar_(c.responsable);
        if (nuevo && nuevo !== t.responsable) avisar = true;
        f[T.RESPONSABLE - 1] = nuevo;
      }
      if (c.fecha !== undefined) f[T.FECHA - 1] = c.fecha ? new Date(c.fecha + 'T12:00:00') : '';
      if (c.depende !== undefined) f[T.DEPENDE - 1] = c.depende;
    }
    f[T.ACTUALIZADA - 1] = new Date();
    h.getRange(fila, 1, 1, COLS_TAREA).setValues([f]);
    if (avisar) avisar = f;
  });
  if (avisar && avisar[T.RESPONSABLE - 1] !== yo.correo) avisarAsignacion_(avisar);
  if (c.estado === 'Bloqueada') {
    const t = leerTareas_().filter(function (x) { return x.id === id; })[0];
    avisar_(correosDireccion_(), 'Glifos · Tarea bloqueada: ' + t.tarea, t.zona + ' · ' + t.area + '\nMotivo: ' + t.motivo);
  }
  return { ok: true };
}

/** Resumen para el Inicio de Dirección. */
function resumenTareas_() {
  const hoy = Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd');
  const r = { total: 0, listas: 0, atrasadas: 0, bloqueadas: 0, porZona: {} };
  leerTareas_().forEach(function (t) {
    r.total++;
    const z = r.porZona[t.zona] = r.porZona[t.zona] || { total: 0, listas: 0, atrasadas: 0, bloqueadas: 0 };
    z.total++;
    if (t.estado === 'Lista') { r.listas++; z.listas++; }
    if (t.estado === 'Bloqueada') { r.bloqueadas++; z.bloqueadas++; }
    if (t.estado !== 'Lista' && t.fecha && t.fecha < hoy) { r.atrasadas++; z.atrasadas++; }
  });
  return r;
}

/* ───────────── Perfiles de artista ───────────── */

const AREAS_PERFILES = ['Artistas', 'Comunicaciones', 'Registro Audiovisual'];

function listarPerfiles(token) {
  const yo = sesion_(token);
  if (yo.nivel !== NIVEL_DIRECCION && AREAS_PERFILES.indexOf(yo.area) < 0) throw new Error('Esta sección es para Dirección, Artistas, Comunicaciones y Registro.');
  const h = hoja_('Perfiles de artista');
  const n = h.getLastRow() - 1;
  const encab = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0];
  const col = function (nombre) { return encab.indexOf(nombre); };
  const iFotos = encab.findIndex(function (x) { return /foto/i.test(x); });
  const carpetas = {};
  try {
    const it = carpetaDeConfig_('06 Artistas').getFolders();
    while (it.hasNext()) { const c = it.next(); carpetas[c.getName()] = c.getUrl(); }
  } catch (e) {}
  const filas = n > 0 ? h.getRange(2, 1, n, encab.length).getValues() : [];
  const perfiles = filas.filter(function (f) { return f[col('Nombre artístico')]; }).map(function (f) {
    const v = function (nombre) { const i = col(nombre); return i >= 0 ? String(f[i] || '').trim() : ''; };
    const p = {
      nombre: v('Nombre artístico'), correo: v('Correo'), ciudad: (v('Ciudad y país donde vives') || [v('Ciudad'), v('Estado'), v('País donde vives')].filter(String).join(', ')),
      bioCorta: v('Biografía corta'), bioLarga: v('Biografía larga (opcional)'),
      instagram: v('Instagram'), otraRed: v('Otra red social'), web: v('Página web'),
      prensa: v('Contacto para prensa (si es otra persona)'), autorizacion: v('Autorización de uso'),
      fotos: iFotos >= 0 ? String(f[iFotos] || '').split(',').map(function (s) { return s.trim(); }).filter(String) : [],
      recibido: f[0] instanceof Date ? Utilities.formatDate(f[0], 'America/Caracas', 'dd/MM/yyyy') : ''
    };
    p.carpeta = carpetas[p.nombre] || '';
    const checks = [['Biografía corta', p.bioCorta], ['Biografía larga', p.bioLarga], ['Redes', p.instagram || p.otraRed],
                    ['Página web', p.web], ['Contacto de prensa', p.prensa || p.correo], ['Autorización', p.autorizacion],
                    ['Fotos', p.fotos.length]];
    p.completos = checks.filter(function (c) { return c[1]; }).length;
    p.faltan = checks.filter(function (c) { return !c[1]; }).map(function (c) { return c[0]; });
    return p;
  });
  let formulario = '';
  try {
    const cf = hoja_('Config').getRange(2, 1, 40, 3).getValues().filter(function (f) { return f[0] === 'Formulario de artistas · enlace para enviar'; })[0];
    formulario = cf ? cf[2] : '';
  } catch (e) {}
  return { perfiles: perfiles.reverse(), formulario: formulario };
}

/* ───────────── Datos ───────────── */

function puedeOrganizar_(yo) { return yo.nivel === NIVEL_DIRECCION || yo.nivel === 'Director de área'; }

function puedeVer_(yo, t) {
  if (yo.nivel === NIVEL_DIRECCION) return true;
  if (yo.nivel === 'Director de área' && t.area === yo.area) return true;
  return t.responsable === yo.correo;
}

function leerTareas_() {
  const h = hoja_('Tareas');
  const n = h.getLastRow() - 1;
  if (n < 1) return [];
  return h.getRange(2, 1, n, COLS_TAREA).getValues().filter(function (f) { return f[0]; }).map(filaATarea_);
}

function filaATarea_(f) {
  const iso = function (d) { return d instanceof Date ? Utilities.formatDate(d, 'America/Caracas', 'yyyy-MM-dd') : ''; };
  return { id: f[0], origen: f[1], codigo: f[2], zona: f[3], etapa: f[4], nivel: f[5], tarea: f[6], area: f[7],
           responsable: normalizar_(f[8]), fecha: iso(f[9]), depende: f[10], estado: f[11] || 'Pendiente',
           motivo: f[12], evidencia: f[13], actualizada: iso(f[14]) };
}

function leerModelo_() {
  const filas = hoja_('Tareas modelo').getRange(5, 1, 60, 9).getValues();
  return filas.filter(function (f) { return /^[TC]\d+$/.test(String(f[0])); }).map(function (f) {
    return { codigo: f[0], etapa: f[1], limite: f[2], nivel: f[3], tarea: f[4], area: f[5], categoria: f[6],
             hecha: f[7], nota: f[8], fecha: fechaDeLimite_(f[2]) };
  });
}

/** "F1 · 15 feb" → "2027-02-15". Sin fecha clara → "". */
function fechaDeLimite_(texto) {
  const m = String(texto || '').match(/(\d{1,2})\s+(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)/i);
  if (!m) return '';
  const mes = MESES[m[2].toLowerCase()];
  const anio = mes >= 6 ? 2026 : 2027;
  return anio + '-' + ('0' + (mes + 1)).slice(-2) + '-' + ('0' + m[1]).slice(-2);
}

function nuevoIdTarea_(desfase) {
  return 'T-' + Utilities.formatDate(new Date(), 'America/Caracas', 'yyMMdd-HHmmss') + '-' + ('0' + desfase).slice(-2);
}

function filaTarea_(id) {
  const h = hoja_('Tareas');
  const ids = h.getRange(2, 1, Math.max(h.getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  throw new Error('No encontré la tarea.');
}

function avisarAsignacion_(f) {
  const fecha = f[T.FECHA - 1] instanceof Date ? Utilities.formatDate(f[T.FECHA - 1], 'America/Caracas', 'dd/MM/yyyy') : 'sin fecha';
  avisar_([f[T.RESPONSABLE - 1]], 'Glifos · Tienes una tarea: ' + f[T.TAREA - 1],
    'Te asignaron una tarea en ' + f[T.ZONA - 1] + ':\n' + f[T.TAREA - 1] + '\nFecha límite: ' + fecha +
    '\n\nEntra a la app para verla y marcar su estado:\n' + APP_URL);
}
