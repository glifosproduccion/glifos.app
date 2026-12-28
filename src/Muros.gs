/** Muros: pestaña Muros + tareas ligadas por la columna P "Muro" de Tareas. */
try { API_PUBLICA.push('listarMuros', 'guardarMuro', 'crearTareaMuro', 'precargarMuros', 'inicioDatos'); } catch (e) {}

const ETAPAS_MURO = ['Sin empezar', 'Boceto', 'Listo para pintar', 'Pintando', 'Pintado'];
const COL_MURO = 16;

/**
 * Tareas esenciales por muro. Fechas contadas hacia atrás desde el día en que se pinta:
 * fachadas desde el 22 feb, murales de calle desde el 1 mar.
 * [código, camino, área, tarea, días antes de pintar, solo para]
 */
const MODELO_MURO = [
  ['ML01', 'lugar', 'Producción', 'Visita técnica: medidas, m², estado de la superficie, accesos, toma eléctrica y baño cercano', 38, ''],
  ['ML02', 'lugar', 'Trámites y comunidades', 'Autorización firmada del propietario o condominio', 31, ''],
  ['ML03', 'lugar', 'Trámites y comunidades', 'Permiso de la alcaldía o del municipio', 17, ''],
  ['ML04', 'lugar', 'Producción', 'Definir y reservar equipo de altura (grúa, andamio, escalera o ninguno) según la visita', 14, ''],
  ['ML05', 'lugar', 'Producción', 'Pedido de pintura y materiales según ficha técnica y m²', 12, ''],
  ['ML06', 'lugar', 'Producción', 'Asesor de trabajo en altura y seguro de accidentes y responsabilidad civil', 7, 'Fachada'],
  ['ML07', 'lugar', 'Producción', 'Preparación de la superficie: limpieza, reparación y fondo', 2, ''],
  ['ML08', 'lugar', 'Producción', 'Seguridad del muro durante la pintura (y vigilancia nocturna si queda equipo montado)', 2, ''],
  ['MA01', 'artistas', 'Artistas', 'Confirmar ciudad de origen y fechas de llegada y salida', 45, ''],
  ['MA02', 'artistas', 'Artistas', 'Acuerdo de pago enviado y confirmado', 38, ''],
  ['MA03', 'artistas', 'Artistas', 'Boceto enviado y aprobado por la Dirección artística', 22, ''],
  ['MA04', 'artistas', 'Artistas', 'Ficha técnica: colores, litros, asistentes, equipo y horario', 22, ''],
  ['MA05', 'artistas', 'Artistas', 'Vuelo o pasaje comprado (si no vive en Caracas)', 22, ''],
  ['MA06', 'artistas', 'Artistas', 'Hospedaje reservado de la llegada a la salida', 17, ''],
  ['MA07', 'artistas', 'Artistas', 'Traslados: aeropuerto y diario al muro', 7, ''],
  ['MA08', 'artistas', 'Artistas', 'Viáticos y comidas por persona y día', 7, '']
];

function inicioPintura_(tipo) {
  return tipo === 'Calle' ? new Date('2027-03-01T12:00:00') : new Date('2027-02-22T12:00:00');
}

function filasMuros_() {
  const hm = hoja_('Muros');
  const n = hm.getLastRow() - 1;
  return n > 0 ? hm.getRange(2, 1, n, 9).getValues().map(function (f, i) { f.fila = i + 2; return f; }).filter(function (f) { return f[0]; }) : [];
}

function listarMuros(token) {
  const yo = sesion_(token);
  const filas = filasMuros_();
  const ht = hoja_('Tareas');
  const nt = ht.getLastRow() - 1;
  const tareas = nt > 0 ? ht.getRange(2, 1, nt, COL_MURO).getValues().filter(function (f) { return f[0] && f[COL_MURO - 1]; }) : [];
  const hoy = Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd');
  const muros = filas.map(function (f) {
    const propias = tareas.filter(function (t) { return String(t[COL_MURO - 1]).trim() === String(f[0]).trim(); }).map(function (t) {
      const fecha = t[9] instanceof Date ? Utilities.formatDate(t[9], 'America/Caracas', 'yyyy-MM-dd') : '';
      const estado = t[11] || 'Pendiente';
      return { id: t[0], codigo: t[2], tarea: t[6], area: t[7], responsable: t[8], camino: t[7] === 'Artistas' ? 'artistas' : 'lugar',
               estado: estado, motivo: t[12], fecha: fecha, atrasada: estado !== 'Lista' && !!fecha && fecha < hoy };
    }).sort(function (a, b) { return (a.fecha || '9') < (b.fecha || '9') ? -1 : 1; });
    return { id: f[0], tipo: f[1], artista: f[2], zona: f[3], lugar: f[4], pinta: f[5],
             etapa: Math.max(0, ETAPAS_MURO.indexOf(f[6] || 'Sin empezar')), frena: f[7], notas: f[8], tareas: propias };
  });
  return { muros: muros, puedeOrganizar: puedeOrganizar_(yo), esDireccion: yo.nivel === NIVEL_DIRECCION,
           zonas: ZONAS_TAREA, etapas: ETAPAS_MURO };
}

/** Dirección cambia zona, lugar, etapa, lo que lo frena o notas de un muro. */
function guardarMuro(token, id, c) {
  const yo = sesion_(token);
  if (!puedeOrganizar_(yo)) throw new Error('Solo Dirección y directores de área editan muros.');
  const f = filasMuros_().filter(function (x) { return x[0] === id; })[0];
  if (!f) throw new Error('Muro no encontrado.');
  if (c.etapa !== undefined && ETAPAS_MURO.indexOf(c.etapa) < 0) throw new Error('Etapa no válida.');
  const h = hoja_('Muros');
  const v = [c.zona !== undefined ? c.zona : f[3], c.lugar !== undefined ? String(c.lugar).trim() : f[4], f[5],
             c.etapa !== undefined ? c.etapa : f[6], c.frena !== undefined ? String(c.frena).trim() : f[7],
             c.notas !== undefined ? String(c.notas).trim() : f[8]];
  conBloqueo_(function () { h.getRange(f.fila, 4, 1, 6).setValues([v]); });
  if (c.zona !== undefined && c.zona) {
    // Las tareas del muro siguen a su zona.
    const ht = hoja_('Tareas'); const n = ht.getLastRow() - 1;
    if (n > 0) {
      const col = ht.getRange(2, 1, n, COL_MURO).getValues();
      col.forEach(function (t, i) { if (t[COL_MURO - 1] === id) ht.getRange(i + 2, 4).setValue(c.zona); });
    }
  }
  return { ok: true };
}

/** Crea una tarea ligada a un muro. */
function crearTareaMuro(token, d) {
  const yo = sesion_(token);
  if (!puedeOrganizar_(yo)) throw new Error('Solo Dirección y directores de área crean tareas.');
  if (!String(d.tarea || '').trim()) throw new Error('Escribe la tarea.');
  const m = filasMuros_().filter(function (x) { return x[0] === d.muro; })[0];
  if (!m) throw new Error('Muro no encontrado.');
  const area = d.camino === 'artistas' ? 'Artistas' : (d.area || 'Producción');
  const f = new Array(COL_MURO).fill('');
  f[0] = nuevoIdTarea_(0); f[1] = 'Propia'; f[3] = m[3] || ZONA_GENERAL; f[4] = 'Muro';
  f[6] = String(d.tarea).trim(); f[7] = area; f[8] = normalizar_(d.responsable || '');
  f[9] = d.fecha ? new Date(d.fecha + 'T12:00:00') : ''; f[11] = 'Pendiente'; f[14] = new Date(); f[COL_MURO - 1] = m[0];
  conBloqueo_(function () { hoja_('Tareas').appendRow(f); });
  if (f[8] && f[8] !== yo.correo) avisarAsignacion_(f);
  return { ok: true };
}

/** Agrega a cada muro las tareas esenciales que le falten. Se puede repetir: no duplica. */
function precargarMuros(token, soloMuro) {
  const yo = sesion_(token);
  if (yo.nivel !== NIVEL_DIRECCION) throw new Error('Solo Dirección precarga tareas.');
  const ht = hoja_('Tareas');
  const n = ht.getLastRow() - 1;
  const existentes = {};
  if (n > 0) ht.getRange(2, 1, n, COL_MURO).getValues().forEach(function (t) { if (t[COL_MURO - 1]) existentes[t[COL_MURO - 1] + '|' + t[2]] = true; });
  const sello = Utilities.formatDate(new Date(), 'America/Caracas', 'yyMMdd-HHmmss');
  const nuevas = [];
  filasMuros_().forEach(function (m) {
    if (soloMuro && m[0] !== soloMuro) return;
    if (!esPared_(m)) return;
    const inicio = inicioPintura_(m[1]);
    MODELO_MURO.forEach(function (x) {
      if (x[5] && x[5] !== m[1]) return;
      if (existentes[m[0] + '|' + x[0]]) return;
      const f = new Array(COL_MURO).fill('');
      f[0] = 'T-' + sello + '-' + ('00' + nuevas.length).slice(-3); f[1] = 'Modelo muro'; f[2] = x[0];
      f[3] = m[3] || ZONA_GENERAL; f[4] = 'Muro'; f[5] = '1 · Muro'; f[6] = x[3]; f[7] = x[2];
      f[9] = new Date(inicio.getTime() - x[4] * 864e5); f[11] = 'Pendiente'; f[14] = new Date(); f[COL_MURO - 1] = m[0];
      nuevas.push(f);
    });
  });
  if (nuevas.length) conBloqueo_(function () { ht.getRange(ht.getLastRow() + 1, 1, nuevas.length, COL_MURO).setValues(nuevas); });
  return { agregadas: nuevas.length };
}

/** Datos del Inicio según quién entra. El presupuesto no va aquí: solo Dirección lo recibe en iniciar. */
function inicioDatos(token) {
  const yo = sesion_(token);
  const dir = yo.nivel === NIVEL_DIRECCION;
  const jefe = yo.nivel === 'Director de área';
  const nombres = {};
  filasMuros_().forEach(function (m) { nombres[m[0]] = m[2] || m[0]; });
  const ht = hoja_('Tareas'); const n = ht.getLastRow() - 1;
  const hoy = Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd');
  const todas = n > 0 ? ht.getRange(2, 1, n, COL_MURO).getValues().filter(function (f) { return f[0]; }).map(function (t) {
    const fecha = t[9] instanceof Date ? Utilities.formatDate(t[9], 'America/Caracas', 'yyyy-MM-dd') : '';
    const estado = t[11] || 'Pendiente';
    return { id: t[0], tarea: t[6], area: t[7], responsable: normalizar_(t[8]), estado: estado, motivo: t[12], fecha: fecha,
             zona: t[3], muro: t[COL_MURO - 1] || '', donde: t[COL_MURO - 1] ? (nombres[t[COL_MURO - 1]] || t[COL_MURO - 1]) : (t[3] || ''),
             atrasada: estado !== 'Lista' && !!fecha && fecha < hoy };
  }) : [];
  const abiertas = todas.filter(function (t) { return t.estado !== 'Lista'; });
  const r = { hoy: hoy, mias: abiertas.filter(function (t) { return t.responsable === yo.correo; }) };
  if (dir || jefe) {
    const visibles = dir ? abiertas : abiertas.filter(function (t) { return t.area === yo.area; });
    r.bloqueadas = visibles.filter(function (t) { return t.estado === 'Bloqueada'; });
    r.atrasadas = visibles.filter(function (t) { return t.atrasada && t.estado !== 'Bloqueada'; });
    r.area = visibles;
    r.sinDueno = visibles.filter(function (t) { return !t.responsable; }).length;
  }
  const sol = leerSolicitudes_();
  if (dir) {
    r.porAprobar = sol.filter(function (s) { return s.estado === 'Solicitada'; }).map(function (s) {
      return { id: s.id, proveedor: s.proveedor, monto: s.monto, descripcion: s.descripcion, area: s.area, fecha: s.fecha }; });
    const muros = filasMuros_();
    const paredes = muros.filter(esPared_);
    r.muros = { total: paredes.length, listos: paredes.filter(function (m) { return ETAPAS_MURO.indexOf(m[6]) >= 2; }).length };
  } else {
    r.pedidos = sol.filter(function (s) { return normalizar_(s.correo) === yo.correo; }).slice(-5).reverse().map(function (s) {
      return { proveedor: s.proveedor, descripcion: s.descripcion, monto: s.monto, estado: s.estado, fecha: s.fecha }; });
  }
  return r;
}

/** Para correr desde el editor de Apps Script (sin sesión): precarga las tareas esenciales de todos los muros. */
function precargarMurosDesdeEditor() {
  const nivel = NIVEL_DIRECCION;
  const original = sesion_;
  sesion_ = function () { return { nivel: nivel, correo: '', area: '' }; };
  try { Logger.log(precargarMuros('')); } finally { sesion_ = original; }
}


/* ───────────── Frentes, artistas, cartas y comentarios ───────────── */
try { API_PUBLICA.push('listarArtistas', 'exportarCartas', 'comentariosTarea', 'comentarTarea'); } catch (e) {}

/** Fachadas y murales de calle. El conversatorio y la operación general viven en la misma pestaña, pero no son paredes. */
function esPared_(m) { return m[1] === 'Fachada' || m[1] === 'Calle'; }

function perfilesPorNombre_() {
  const out = {};
  try {
    const h = hoja_('Perfiles de artista'); const n = h.getLastRow() - 1;
    if (n < 1) return out;
    const encab = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0];
    const i = function (x) { return encab.indexOf(x); };
    const iFotos = encab.findIndex(function (x) { return /foto/i.test(x); });
    h.getRange(2, 1, n, encab.length).getValues().forEach(function (f) {
      const v = function (x) { return i(x) >= 0 ? String(f[i(x)] || '').trim() : ''; };
      const nombre = v('Nombre artístico');
      if (!nombre) return;
      out[nombre.toLowerCase()] = { ciudad: v('Ciudad y país donde vives'), bioCorta: v('Biografía corta'),
        redes: v('Instagram') || v('Otra red social'), autorizacion: v('Autorización de uso'),
        fotos: iFotos >= 0 && String(f[iFotos] || '').trim() ? String(f[iFotos]).split(',').length : 0 };
    });
  } catch (e) {}
  return out;
}

function listarArtistas(token) {
  const yo = sesion_(token);
  if (yo.nivel !== NIVEL_DIRECCION && !puedeOrganizar_(yo) && AREAS_PERFILES.indexOf(yo.area) < 0) throw new Error('Esta sección es para Dirección, directores de área, Artistas, Comunicaciones y Registro.');
  const h = hoja_('Artistas'); const n = h.getLastRow() - 1;
  const perfiles = perfilesPorNombre_();
  const filas = n > 0 ? h.getRange(2, 1, n, 8).getValues().filter(function (f) { return f[0] && f[1]; }) : [];
  let formulario = '';
  try {
    const cf = hoja_('Config').getRange(2, 1, 40, 3).getValues().filter(function (f) { return f[0] === 'Formulario de artistas · enlace para enviar'; })[0];
    formulario = cf ? cf[2] : '';
  } catch (e) {}
  return {
    artistas: filas.map(function (f) {
      return { id: f[0], nombre: String(f[1]).trim(), tipo: f[2], muro: f[3], carta: f[4] || 'Pendiente', notas: f[5], origen: f[6] || 'Por definir',
               pdf: f[7], perfil: perfiles[String(f[1]).trim().toLowerCase()] || null };
    }),
    formulario: formulario, puedeExportar: puedeOrganizar_(yo)
  };
}

function fechaCarta_(d) {
  const meses = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  return 'Caracas, ' + d.getDate() + ' de ' + meses[d.getMonth()] + ' de ' + d.getFullYear();
}

function htmlCarta_(nombre, ciudad, fecha) {
  const e = function (s) { return String(s || '').replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Helvetica,Arial,sans-serif;color:#1A1714;font-size:12pt;line-height:1.55;margin:56px 64px}' +
    '.marca{font-size:22pt;font-weight:bold;letter-spacing:2px;color:#0F6E74;margin-bottom:40px}p{margin:0 0 14px}' +
    '</style></head><body><div class="marca">GLYFOS</div>' +
    '<p>' + e(fecha) + '</p>' +
    '<p><b>' + e(nombre) + '</b>' + (ciudad ? '<br>' + e(ciudad) : '') + '</p>' +
    '<p><b>Asunto: Invitación a participar en GLYFOS</b></p>' +
    '<p>Estimado/a ' + e(nombre) + ':</p>' +
    '<p>Nos complace invitarle a participar como artista en GLYFOS, un festival de arte urbano que se realizará en Caracas, Venezuela, del 5 al 7 de marzo de 2027.</p>' +
    '<p>El festival reúne a artistas nacionales e internacionales para intervenir fachadas y muros de la ciudad, y su obra es parte de lo que queremos mostrar en esta edición.</p>' +
    '<p>Muy pronto nos pondremos en contacto con usted para compartirle los detalles de su participación.</p>' +
    '<p>Será un gusto contar con su obra en Caracas.</p>' +
    '<p style="margin-top:28px">Atentamente,</p><p style="margin-top:36px"><b>GLYFOS</b></p></body></html>';
}

/** Exporta la carta de invitación en PDF. ids vacío = todas. No se envía por correo. */
function exportarCartas(token, ids) {
  const yo = sesion_(token);
  if (!puedeOrganizar_(yo)) throw new Error('Solo Dirección y directores de área exportan cartas.');
  const h = hoja_('Artistas'); const n = h.getLastRow() - 1;
  if (n < 1) throw new Error('No hay artistas en la pestaña Artistas.');
  const filas = h.getRange(2, 1, n, 8).getValues();
  const perfiles = perfilesPorNombre_();
  const madre = carpetaDeConfig_('06 Artistas');
  const it = madre.getFoldersByName('Cartas de invitación');
  const carpeta = it.hasNext() ? it.next() : madre.createFolder('Cartas de invitación');
  const fecha = fechaCarta_(new Date());
  const hechas = [];
  filas.forEach(function (f, i) {
    if (!f[0] || !f[1]) return;
    if (ids && ids.length && ids.indexOf(f[0]) < 0) return;
    const nombre = String(f[1]).trim();
    const p = perfiles[nombre.toLowerCase()];
    const nombreArchivo = 'Carta de invitación · ' + nombre + '.pdf';
    const viejos = carpeta.getFilesByName(nombreArchivo);
    while (viejos.hasNext()) viejos.next().setTrashed(true);
    const pdf = carpeta.createFile(Utilities.newBlob(htmlCarta_(nombre, p ? p.ciudad : '', fecha), 'text/html', 'carta.html')
      .getAs('application/pdf').setName(nombreArchivo));
    h.getRange(i + 2, 5).setValue(f[4] === 'Enviada' ? 'Enviada' : 'Exportada');
    h.getRange(i + 2, 8).setValue(pdf.getUrl());
    hechas.push({ id: f[0], nombre: nombre, url: pdf.getUrl() });
  });
  return { cartas: hechas, carpeta: carpeta.getUrl() };
}

/* Comentarios y actividad de cada tarea (pestaña Comentarios). */
function tareaVisible_(yo, id) {
  const t = leerTareas_().filter(function (x) { return x.id === id; })[0];
  if (!t) throw new Error('Tarea no encontrada.');
  if (!puedeVer_(yo, t)) throw new Error('Esta tarea no está a tu cargo.');
  return t;
}

function comentariosTarea(token, id) {
  const yo = sesion_(token);
  tareaVisible_(yo, id);
  const h = hoja_('Comentarios'); const n = h.getLastRow() - 1;
  const filas = n > 0 ? h.getRange(2, 1, n, 7).getValues().filter(function (f) { return f[0] === id; }) : [];
  return filas.map(function (f) {
    return { fecha: f[1] instanceof Date ? Utilities.formatDate(f[1], 'America/Caracas', 'yyyy-MM-dd HH:mm') : String(f[1]),
             correo: f[2], nombre: f[3], tipo: f[4] || 'Comentario', texto: f[5], adjunto: f[6] };
  });
}

function comentarTarea(token, id, d, archivo) {
  const yo = sesion_(token);
  const t = tareaVisible_(yo, id);
  const texto = String((d && d.texto) || '').trim();
  const tipo = d && d.tipo === 'Actividad' ? 'Actividad' : 'Comentario';
  if (!texto && !(archivo && archivo.base64)) throw new Error('Escribe un comentario o adjunta un archivo.');
  let enlace = '';
  if (archivo && archivo.base64) enlace = guardarArchivo_(archivo, '05 Zonas', t.zona || ZONA_GENERAL, 'Adjunto ' + (t.codigo || t.id));
  conBloqueo_(function () { hoja_('Comentarios').appendRow([id, new Date(), yo.correo, yo.nombre, tipo, texto, enlace]); });
  return { ok: true };
}
