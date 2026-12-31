/**
 * Glifos · App web (primera parte: entrada y pagos)
 * Archivo de servidor. Va en el mismo proyecto de Apps Script que configurar_glifos.gs.
 *
 * Entrada: la persona escribe su correo, recibe un código y entra.
 * Solo entra quien está en la pestaña Personas con nivel distinto de "Sin acceso".
 * Niveles: Dirección · Director de área · Equipo.
 */

const NIVEL_DIRECCION = 'Dirección';
// Dirección pública de la app (GitHub Pages). Los correos llevan a esta dirección.
const APP_URL = 'https://glifosproduccion.github.io/glifos.app/';
// Funciones que las pantallas pueden llamar desde la web.
const API_PUBLICA = ['pedirCodigo', 'verificarCodigo', 'cerrarSesion', 'iniciar',
  'opcionesSolicitud', 'crearSolicitud', 'misSolicitudes', 'porAprobar', 'decidirSolicitud', 'porPagar', 'opcionesPago', 'registrarPago',
  'opcionesAcuerdo', 'listarAcuerdos', 'crearAcuerdo', 'reenviarAcuerdo', 'anularAcuerdo', 'verAcuerdo', 'confirmarAcuerdo',
  'opcionesTareas', 'listarTareas', 'agregarSugeridas', 'crearTarea', 'actualizarTarea', 'listarPerfiles'];
const DIAS_SESION = 30;
const FORMAS_DE_PAGO = ['Bolívares', 'USDT (Binance)'];
const TIPOS_DE_GASTO = ['Compra o servicio', 'Reembolso', 'Adelanto'];
const METODOS_SOLICITUD = ['Bolívares', 'USDT'];
// Estas categorías se pagan por acuerdo de pago, no por solicitud.
const CATEGORIAS_POR_ACUERDO = ['Pago a artistas', 'Equipo fijo', 'Equipo por día'];
const COLS_SOLICITUD = 19;

// Columnas de Solicitudes (1 = A)
const S = { ID: 1, FECHA: 2, CORREO: 3, AREA: 4, CATEGORIA: 5, ZONA: 6, ITEM: 7, DESCRIPCION: 8, PROVEEDOR: 9,
            MONTO: 10, NECESARIO: 11, FACTURA: 12, ESTADO: 13, APROBO: 14, FECHA_APROB: 15, NOTA: 16,
            TIPO: 17, METODO: 18, DATOS_PAGO: 19 };

/* ───────────── Página ───────────── */

function doGet(e) {
  if (e && e.parameter && e.parameter.acuerdo) {
    const pa = HtmlService.createTemplateFromFile('Acuerdo');
    pa.clave = String(e.parameter.acuerdo).replace(/[^a-f0-9]/gi, '');
    pa.appUrl = APP_URL;
    pa.datosJson = JSON.stringify(datosAcuerdoPublico_(pa.clave)).replace(/</g, '\\x3c');
    return pa.evaluate().setTitle('Glifos · Acuerdo de pago')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.tokenUrl = (e && e.parameter && e.parameter.s) ? String(e.parameter.s).replace(/[^a-f0-9-]/gi, '') : '';
  return t.evaluate()
    .setTitle('Glifos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Entrada para las pantallas publicadas en GitHub Pages: { fn, args } → { ok, data } o { ok: false, error }. */
function doPost(e) {
  let salida;
  try {
    const pedido = JSON.parse(e.postData.contents);
    if (API_PUBLICA.indexOf(pedido.fn) < 0) throw new Error('Función no disponible.');
    salida = { ok: true, data: llamarConMemoria_(pedido.fn, pedido.args || []) };
  } catch (err) {
    salida = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(salida)).setMimeType(ContentService.MimeType.JSON);
}

/* Memoria del servidor: presupuesto y pagos se guardan 5 minutos; cualquier cambio la borra. */
const EN_MEMORIA = ['presupuestoDatos', 'pagosResumen'];
const SOLO_LECTURA = /^(listar|opciones|iniciar|inicio|tasas|mis|por|comentarios|ver|presupuesto|pagos|pedir|verificar|exportar|generar|acuerdosPorEnviar)/;
function llamarConMemoria_(fn, args) {
  const cache = CacheService.getScriptCache();
  if (EN_MEMORIA.indexOf(fn) >= 0) {
    soloDireccion_(sesion_(args[0]));
    const guardado = cache.get('api_' + fn);
    if (guardado) return JSON.parse(guardado);
    const data = globalThis[fn].apply(null, args);
    try { cache.put('api_' + fn, JSON.stringify(data), 300); } catch (e) {}
    return data;
  }
  const data = globalThis[fn].apply(null, args);
  if (!SOLO_LECTURA.test(fn)) cache.removeAll(EN_MEMORIA.map(function (f) { return 'api_' + f; }));
  return data;
}

/** Lo que ve la persona al abrir su acuerdo desde la página pública. */
function verAcuerdo(clave) { return datosAcuerdoPublico_(clave); }

/* ───────────── Entrada con código ───────────── */

function pedirCodigo(correo) {
  correo = normalizar_(correo);
  const persona = buscarPersona_(correo);
  if (!persona) return { ok: false, msg: 'Este correo no tiene acceso todavía. Escribe a Dirección.' };

  const cache = CacheService.getScriptCache();
  if (cache.get('enviado_' + correo)) return { ok: true, msg: 'Te acabamos de enviar un código. Revisa tu correo (también Spam). Puedes pedir otro en 20 segundos.' };

  // Si hay un código vigente se reenvía el mismo, así no se invalida el que ya llegó.
  const codigo = cache.get('codigo_' + correo) || String(Math.floor(100000 + Math.random() * 900000));
  cache.put('codigo_' + correo, codigo, 900);
  cache.put('intentos_' + correo, '0', 900);
  cache.put('enviado_' + correo, '1', 20);
  MailApp.sendEmail({
    to: correo,
    subject: 'Glifos · Código ' + codigo,
    body: 'Tu código para entrar a Glifos es ' + codigo + '.\nVence en 15 minutos.',
    name: 'Glifos · Producción'
  });
  return { ok: true };
}

function verificarCodigo(correo, codigo) {
  correo = normalizar_(correo);
  const cache = CacheService.getScriptCache();
  const intentos = Number(cache.get('intentos_' + correo) || 0);
  if (intentos >= 5) return { ok: false, msg: 'Demasiados intentos. Pide un código nuevo.' };

  const guardado = cache.get('codigo_' + correo);
  if (!guardado || guardado !== String(codigo).trim()) {
    cache.put('intentos_' + correo, String(intentos + 1), 600);
    return { ok: false, msg: 'Código incorrecto o vencido.' };
  }
  cache.remove('codigo_' + correo);

  const persona = buscarPersona_(correo);
  if (!persona) return { ok: false, msg: 'Este correo no tiene acceso todavía.' };

  limpiarSesionesVencidas_();
  const token = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('tok_' + token,
    JSON.stringify({ c: correo, e: Date.now() + DIAS_SESION * 864e5 }));
  return { ok: true, token: token, usuario: publico_(persona) };
}

function cerrarSesion(token) {
  PropertiesService.getScriptProperties().deleteProperty('tok_' + token);
  return { ok: true };
}

/** Primera carga después de entrar: quién es y qué ve. */
function iniciar(token) {
  const yo = sesion_(token);
  const datos = { usuario: publico_(yo) };
  if (yo.nivel === NIVEL_DIRECCION) { datos.resumen = resumenDireccion_(); datos.resumen.tareas = resumenTareas_(); }
  datos.verArtistas = yo.nivel === NIVEL_DIRECCION || AREAS_PERFILES.indexOf(yo.area) >= 0;
  return datos;
}

/* ───────────── Solicitudes de pago ───────────── */

/** Lista de partidas e ítems de zona para pedir un pago, con su categoría. */
function opcionesSolicitud(token) {
  const yo = sesion_(token);
  const r = { partidas: mapaPartidas_(), tipos: TIPOS_DE_GASTO, metodos: METODOS_SOLICITUD };
  if (yo.nivel === NIVEL_DIRECCION) r.libre = mapaCategorias_(); // el presupuesto solo lo ve Dirección
  return r;
}

function crearSolicitud(token, datos, archivo) {
  const yo = sesion_(token);
  if (yo.nivel !== NIVEL_DIRECCION && yo.nivel !== 'Director de área') throw new Error('Solo Dirección y directores de área pueden pedir pagos.');
  const mapa = mapaPartidas_();
  const elegida = mapa.filter(function (p) { return p.nombre === datos.partida; })[0];
  if (TIPOS_DE_GASTO.indexOf(datos.tipo) < 0) throw new Error('Elige qué estás pagando.');
  if (!elegida) throw new Error('Elige la categoría y el ítem.');
  if (!String(datos.proveedor || '').trim()) throw new Error('Escribe a quién se le paga.');
  if (METODOS_SOLICITUD.indexOf(datos.metodo) < 0) throw new Error('Elige el método de pago.');
  if (datos.metodo !== 'Efectivo' && !String(datos.datosPago || '').trim()) throw new Error('Completa los datos para pagar.');
  const monto = Number(datos.monto);
  if (!(monto > 0)) throw new Error('El monto debe ser mayor que cero.');
  if (!String(datos.descripcion || '').trim()) throw new Error('Escribe el detalle del gasto.');
  if (datos.tipo !== 'Adelanto' && !(archivo && archivo.base64)) throw new Error('Sube la factura o cotización.');

  let enlace = '';
  if (archivo && archivo.base64) {
    enlace = guardarArchivo_(archivo, '04 Pagos y comprobantes', elegida.categoria || 'Sin categoría',
                             'Factura ' + elegida.nombre);
  }

  const id = 'S-' + Utilities.formatDate(new Date(), 'America/Caracas', 'yyMMdd-HHmmss');
  const fila = new Array(COLS_SOLICITUD).fill('');
  fila[S.ID - 1] = id;
  fila[S.FECHA - 1] = new Date();
  fila[S.CORREO - 1] = yo.correo;
  fila[S.AREA - 1] = yo.area;
  fila[S.CATEGORIA - 1] = elegida.categoria;
  fila[S.ZONA - 1] = elegida.zona;
  fila[S.ITEM - 1] = elegida.nombre;
  fila[S.DESCRIPCION - 1] = String(datos.descripcion).trim();
  fila[S.PROVEEDOR - 1] = String(datos.proveedor || '').trim();
  fila[S.MONTO - 1] = monto;
  fila[S.NECESARIO - 1] = datos.necesario ? new Date(datos.necesario + 'T12:00:00') : '';
  fila[S.FACTURA - 1] = enlace;
  fila[S.ESTADO - 1] = 'Solicitada';
  fila[S.TIPO - 1] = datos.tipo;
  fila[S.METODO - 1] = datos.metodo;
  fila[S.DATOS_PAGO - 1] = String(datos.datosPago || '').trim();

  conBloqueo_(function () { hoja_('Solicitudes').appendRow(fila); });

  avisar_(correosDireccion_(), 'Glifos · Nueva solicitud de pago: ' + elegida.nombre,
    yo.nombre + ' pide ' + monto + ' USD para ' + elegida.nombre + ' (' + datos.tipo + ', ' + datos.metodo + ').\n' + fila[S.DESCRIPCION - 1] +
    '\n\nEntra a la app para aprobarla.');
  return { ok: true, id: id };
}

/** Las solicitudes de la persona. Dirección ve todas. */
function misSolicitudes(token) {
  const yo = sesion_(token);
  const todas = leerSolicitudes_();
  const lista = yo.nivel === NIVEL_DIRECCION ? todas : todas.filter(function (s) { return s.correo === yo.correo; });
  return lista.reverse();
}

/** Dirección: solicitudes por aprobar, con lo libre de su categoría. */
function porAprobar(token) {
  soloDireccion_(sesion_(token));
  const cat = mapaCategorias_();
  return leerSolicitudes_()
    .filter(function (s) { return s.estado === 'Solicitada'; })
    .map(function (s) { s.categoriaInfo = cat[s.categoria] || null; return s; });
}

function decidirSolicitud(token, id, aprobar, nota) {
  const yo = soloDireccion_(sesion_(token));
  const s = conBloqueo_(function () {
    const fila = filaSolicitud_(id);
    const hoja = hoja_('Solicitudes');
    if (hoja.getRange(fila, S.ESTADO).getValue() !== 'Solicitada') throw new Error('Esta solicitud ya fue decidida.');
    hoja.getRange(fila, S.ESTADO).setValue(aprobar ? 'Aprobada' : 'Rechazada');
    hoja.getRange(fila, S.APROBO).setValue(yo.correo);
    hoja.getRange(fila, S.FECHA_APROB).setValue(new Date());
    if (nota) hoja.getRange(fila, S.NOTA).setValue(nota);
    return leerFila_(hoja, fila);
  });
  avisar_([s.correo], 'Glifos · Tu solicitud fue ' + (aprobar ? 'aprobada' : 'rechazada') + ': ' + s.item,
    'Solicitud ' + s.id + ' por ' + s.monto + ' USD.' + (nota ? '\nNota de Dirección: ' + nota : ''));
  return { ok: true };
}

/** Dirección: solicitudes aprobadas que falta pagar. */
function porPagar(token) {
  soloDireccion_(sesion_(token));
  activarCuotasDelDia_();
  return leerSolicitudes_().filter(function (s) { return s.estado === 'Aprobada'; });
}

function opcionesPago(token) {
  soloDireccion_(sesion_(token));
  return { formas: FORMAS_DE_PAGO };
}

/** Registra el pago en la pestaña Pagos, guarda el comprobante y cierra la solicitud. */
function registrarPago(token, id, pago, archivo) {
  const yo = soloDireccion_(sesion_(token));
  if (FORMAS_DE_PAGO.indexOf(pago.forma) < 0) throw new Error('Elige la forma de pago.');
  const usaTasa = pago.forma.indexOf('Bolívares') === 0 || pago.forma === 'USDT (Binance)';
  const tasa = Number(pago.tasa);
  if (usaTasa && !(tasa > 0)) throw new Error('Escribe la tasa del día.');
  if (!tieneArchivos_(archivo)) throw new Error('Sube el comprobante.');

  const s = leerFila_(hoja_('Solicitudes'), filaSolicitud_(id));
  if (s.estado !== 'Aprobada') throw new Error('Esta solicitud no está aprobada o ya se pagó.');
  const esCuota = s.tipo === TIPO_CUOTA;
  const monto = pago.monto === undefined || pago.monto === '' ? s.monto : Math.round(Number(pago.monto) * 100) / 100;
  if (!(monto > 0)) throw new Error('El monto debe ser mayor que cero.');
  if (monto > s.monto + 0.001) throw new Error('No puede ser mayor que lo que falta por pagar (' + s.monto + ' USD).');
  const abono = monto < s.monto - 0.001, resto = Math.round((s.monto - monto) * 100) / 100;

  const egr = siguienteEgreso_();
  const enlace = guardarEgreso_(archivo, egr, new Date(), (s.proveedor || s.item) + ' ' + String(s.descripcion || '').split(' · ')[0], s.categoria || 'Sin categoría');
  conBloqueo_(function () {
    const pagos = hoja_('Pagos');
    const fila = primeraFilaLibrePagos_(pagos);
    // Columnas con fórmula (C, H, L, M) no se tocan.
    pagos.getRange(fila, 1, 1, 2).setValues([[new Date(), s.item]]);              // A Fecha, B Partida
    pagos.getRange(fila, 4, 1, 4).setValues([['Salida', monto, pago.forma, usaTasa ? tasa : '']]); // D–G
    pagos.getRange(fila, 9, 1, 3).setValues([[s.aprobo || yo.correo, enlace, (abono ? 'Abono · ' : '') + 'Solicitud ' + s.id + ' · ' + s.descripcion]]); // I–K
    if (Number(pago.comision) > 0) pagos.getRange(fila, 14).setValue(Number(pago.comision)); // N
    pagos.getRange(fila, 15).setValue('EGR ' + egr); // O
    const hs = hoja_('Solicitudes');
    if (abono) {
      // Abono: la solicitud sigue aprobada por lo que falta y queda nota del abono.
      const fs = filaSolicitud_(id), nota = String(hs.getRange(fs, S.NOTA).getValue() || '');
      hs.getRange(fs, S.MONTO).setValue(resto);
      hs.getRange(fs, S.NOTA).setValue((nota ? nota + ' · ' : '') + 'Abono de ' + monto + ' USD el ' + Utilities.formatDate(new Date(), 'America/Caracas', 'dd/MM/yyyy') + ' (EGR ' + egr + ')');
      if (esCuota) registrarAbonoCuota_(id, monto, resto, enlace);
    } else {
      hs.getRange(filaSolicitud_(id), S.ESTADO).setValue('Pagada');
      if (esCuota) marcarCuotaPagada_(id, enlace);
    }
  });
  if (esCuota) {
    try {
      MailApp.sendEmail({ to: s.correo, name: 'Glifos · Producción', subject: 'Glifos · Recibiste un pago',
        body: 'Hola, ' + s.proveedor + '.\n\nSe registró ' + (abono ? 'un abono a' : 'el pago de') + ' tu ' + s.descripcion.split(' · ')[0].toLowerCase() +
          ' por ' + monto + ' USD (' + pago.forma + ').' + (abono ? ' Quedan ' + resto + ' USD pendientes de esta cuota.' : '') + '\nTe adjuntamos el comprobante.\n\nGlifos · Producción',
        attachments: [].concat(archivo).filter(function (a) { return a && a.base64; }).map(function (a) {
          return Utilities.newBlob(Utilities.base64Decode(a.base64), a.mime || 'application/octet-stream', 'Comprobante ' + (a.name || 'pago')); }) });
    } catch (e) { console.warn('No se pudo avisar el pago: ' + e.message); }
  } else {
    avisar_([s.correo], 'Glifos · Pago registrado: ' + s.item,
      (abono ? 'Se abonaron ' + monto + ' USD a la solicitud ' + s.id + '. Quedan ' + resto + ' USD.' : 'Se pagó la solicitud ' + s.id + ' por ' + monto + ' USD') + ' (' + pago.forma + ').');
  }
  return { ok: true };
}

/* ───────────── Datos de la hoja ───────────── */

function resumenDireccion_() {
  const cat = hoja_('Categorías');
  const filas = cat.getRange(5, 1, 40, 7).getValues();
  let total = null, porRepartir = 0;
  filas.forEach(function (f) {
    if (f[0] === 'Total' && total === null) total = { presupuesto: f[3], comprometido: f[4], pagado: f[5] };
    if (f[1] === 'Por repartir') porRepartir = f[3];
  });
  activarCuotasDelDia_();
  let adelanto = 0;
  const des = hoja_('Desembolsos').getRange(1, 1, 120, 2).getValues();
  des.forEach(function (f) { if (String(f[0]).indexOf('Hay que adelantar') === 0) adelanto = f[1]; });
  const sol = leerSolicitudes_();
  return {
    presupuesto: total ? total.presupuesto : 0,
    comprometido: total ? total.comprometido : 0,
    pagado: total ? total.pagado : 0,
    porRepartir: porRepartir,
    adelanto: adelanto,
    porAprobar: sol.filter(function (s) { return s.estado === 'Solicitada'; }).length,
    porPagar: sol.filter(function (s) { return s.estado === 'Aprobada'; }).length,
    acuerdosSinConfirmar: leerAcuerdos_().filter(function (a) { return a.estado === 'Enviado'; }).length
  };
}

/** Partidas (pestaña Partidas) e ítems de zona (pestaña Zonas), con su categoría y zona. */
function mapaPartidas_() {
  const lista = [];
  const p = hoja_('Partidas').getRange(5, 1, 33, 16).getValues();
  p.forEach(function (f) {
    const nombre = f[14]; // O
    const fuera = ['Por repartir', 'Fee de producción', 'Reserva general'];
    if (nombre && fuera.indexOf(f[2]) < 0 && CATEGORIAS_POR_ACUERDO.indexOf(f[2]) < 0) lista.push({ nombre: nombre, item: nombre, categoria: f[2], zona: '' });
  });
  const z = hoja_('Zonas').getRange(17, 1, 184, 17).getValues();
  z.forEach(function (f) {
    const nombre = f[16]; // Q
    if (nombre && CATEGORIAS_POR_ACUERDO.indexOf(f[14]) < 0) lista.push({ nombre: nombre, item: f[2], categoria: f[14], zona: f[0] }); // C, O, A
  });
  return lista;
}

/** Categoría → presupuestado y libre (pestaña Categorías). */
function mapaCategorias_() {
  const filas = hoja_('Categorías').getRange(5, 1, 19, 7).getValues();
  const mapa = {};
  filas.forEach(function (f) {
    if (f[1]) mapa[f[1]] = { grupo: f[0], presupuesto: f[3], comprometido: f[4], pagado: f[5], libre: f[6] };
  });
  return mapa;
}

function leerSolicitudes_() {
  const hoja = hoja_('Solicitudes');
  const n = hoja.getLastRow() - 1;
  if (n < 1) return [];
  return hoja.getRange(2, 1, n, COLS_SOLICITUD).getValues()
    .filter(function (f) { return f[0]; })
    .map(filaASolicitud_);
}

function leerFila_(hoja, fila) {
  return filaASolicitud_(hoja.getRange(fila, 1, 1, COLS_SOLICITUD).getValues()[0]);
}

function filaASolicitud_(f) {
  const fecha = function (d) { return d instanceof Date ? Utilities.formatDate(d, 'America/Caracas', 'dd/MM/yyyy') : ''; };
  return {
    id: f[0], fecha: fecha(f[1]), correo: f[2], area: f[3], categoria: f[4], zona: f[5], item: f[6],
    descripcion: f[7], proveedor: f[8], monto: Number(f[9]) || 0, necesario: fecha(f[10]), factura: f[11],
    estado: f[12], aprobo: f[13], fechaAprob: fecha(f[14]), nota: f[15],
    tipo: f[16] || '', metodo: f[17] || '', datosPago: f[18] || ''
  };
}

function filaSolicitud_(id) {
  const hoja = hoja_('Solicitudes');
  const ids = hoja.getRange(2, 1, Math.max(hoja.getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  throw new Error('No encontré la solicitud ' + id + '.');
}

function primeraFilaLibrePagos_(pagos) {
  const valores = pagos.getRange(10, 1, 491, 2).getValues();
  for (let i = 0; i < valores.length; i++) if (!valores[i][0] && !valores[i][1]) return i + 10;
  throw new Error('La pestaña Pagos está llena. Agrega filas.');
}

/* ───────────── Personas y permisos ───────────── */

function buscarPersona_(correo) {
  const hoja = hoja_('Personas');
  const n = hoja.getLastRow() - 1;
  if (n < 1) return null;
  // Personas: A ID · B Nombre · C Correo · D Teléfono · E Área · F Nivel de acceso · G Estado · H Carpeta
  const filas = hoja.getRange(2, 1, n, 8).getValues();
  for (let i = 0; i < filas.length; i++) {
    const f = filas[i];
    if (normalizar_(f[2]) === correo && f[5] && f[5] !== 'Sin acceso' && f[6] !== 'Inactivo') {
      return { id: f[0], nombre: f[1] || correo, correo: correo, area: f[4], zona: '', nivel: f[5] };
    }
  }
  return null;
}

function correosDireccion_() {
  const hoja = hoja_('Personas');
  const n = hoja.getLastRow() - 1;
  if (n < 1) return [];
  return hoja.getRange(2, 1, n, 7).getValues()
    .filter(function (f) { return f[5] === NIVEL_DIRECCION && f[2] && f[6] !== 'Inactivo'; })
    .map(function (f) { return normalizar_(f[2]); });
}

function sesion_(token) {
  const props = PropertiesService.getScriptProperties();
  const raw = token ? props.getProperty('tok_' + token) : null;
  if (!raw) throw new Error('SESION');
  const s = JSON.parse(raw);
  if (s.e < Date.now()) { props.deleteProperty('tok_' + token); throw new Error('SESION'); }
  const persona = buscarPersona_(s.c);
  if (!persona) { props.deleteProperty('tok_' + token); throw new Error('SESION'); }
  return persona;
}

function soloDireccion_(yo) {
  if (yo.nivel !== NIVEL_DIRECCION) throw new Error('Solo Dirección puede hacer esto.');
  return yo;
}

function limpiarSesionesVencidas_() {
  const props = PropertiesService.getScriptProperties();
  const todas = props.getProperties();
  Object.keys(todas).forEach(function (k) {
    if (k.indexOf('tok_') !== 0) return;
    try { if (JSON.parse(todas[k]).e < Date.now()) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

function publico_(p) {
  return { nombre: p.nombre, correo: p.correo, area: p.area, zona: p.zona, nivel: p.nivel };
}

/* ───────────── Utilidades ───────────── */

function hoja_(nombre) {
  const h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
  if (!h) throw new Error('Falta la pestaña ' + nombre + '.');
  return h;
}

function normalizar_(correo) {
  return String(correo || '').trim().toLowerCase();
}

function conBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function carpetaDeConfig_(clave) {
  const filas = hoja_('Config').getRange(2, 1, 40, 2).getValues();
  for (let i = 0; i < filas.length; i++) if (filas[i][0] === clave) return DriveApp.getFolderById(filas[i][1]);
  throw new Error('No encontré la carpeta ' + clave + ' en Config.');
}

/** Guarda un archivo subido desde la app y devuelve su enlace. */
function guardarArchivo_(archivo, clave, subcarpeta, prefijo) {
  const madre = carpetaDeConfig_(clave);
  const it = madre.getFoldersByName(subcarpeta);
  const carpeta = it.hasNext() ? it.next() : madre.createFolder(subcarpeta);
  const fecha = Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd HHmm');
  const extension = (String(archivo.name || '').match(/\.[A-Za-z0-9]+$/) || [''])[0];
  const blob = Utilities.newBlob(Utilities.base64Decode(archivo.base64), archivo.mime || 'application/octet-stream',
                                 prefijo + ' ' + fecha + extension);
  return carpeta.createFile(blob).getUrl();
}

function avisar_(destinatarios, asunto, cuerpo) {
  const lista = (destinatarios || []).filter(function (c) { return c; });
  if (!lista.length) return;
  try {
    MailApp.sendEmail({ to: lista.join(','), subject: asunto, body: cuerpo, name: 'Glifos · Producción' });
  } catch (e) {
    console.warn('No se pudo enviar el aviso: ' + e.message);
  }
}
