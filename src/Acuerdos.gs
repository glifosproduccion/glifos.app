/**
 * Glifos · Acuerdos de pago
 *
 * 1. Dirección precarga el acuerdo en la app → a la persona le llega un correo con un enlace.
 * 2. La persona abre el enlace, revisa, escribe su documento y datos de pago, sube su cotización y acepta.
 * 3. Al aceptar: el acuerdo queda congelado, se crea su carpeta y el PDF, se registran las 3 cuotas
 *    (50 · 25 · 25) y la persona queda en Personas con acceso a la app.
 * 4. Cada cuota aparece en Pagar cuando llega su fecha.
 */

// Columnas de Acuerdos (1 = A)
const A = { ID: 1, NOMBRE: 2, CORREO: 3, AREA: 4, ZONA: 5, NIVEL: 6, CARGO: 7, PARTIDA: 8, MONTO: 9, ALCANCE: 10,
            METODO: 11, DATOS_PAGO: 12, COTIZACION: 13, ESTADO: 14, ENVIADO: 15, CONFIRMADO: 16, PDF: 17, CLAVE: 18 };
const COLS_ACUERDO = 18;
const CUOTAS = [
  { n: 1, pct: 0.50, cuando: 'Al confirmar el acuerdo' },
  { n: 2, pct: 0.25, cuando: 'A mitad del trabajo · fecha estimada' },
  { n: 3, pct: 0.25, cuando: 'Al entregar o terminar el trabajo · fecha estimada' }
];
const TIPOS_DOCUMENTO = ['V', 'E', 'Pasaporte'];
const TIPO_CUOTA = 'Cuota de acuerdo';

/* ───────────── Textos del acuerdo ───────────── */

function textoAcuerdo_() {
  const ent = entidad_();
  const partes = ent.nombre
    ? ' Este acuerdo es con ' + ent.nombre + (ent.rif ? ' (RIF ' + ent.rif + ')' : '') +
      (ent.representante ? ', representada por ' + ent.representante : '') + '.'
    : '';
  return {
    secciones: [
      { t: 'El trabajo', p: 'Participas en GLYFOS, festival de Graffiti y Muralismo en Caracas, del 5 al 7 de marzo de 2027. El acuerdo termina al cierre del festival y no incluye ediciones futuras.' + partes },
      { t: 'Eres independiente', p: 'Trabajas con tus propios medios y criterio. No es una relación laboral. Tus impuestos corren por tu cuenta.' },
      { t: 'Pagos', p: 'El monto se acuerda en dólares y es el único pago. Se paga en bolívares, a la tasa Binance del día del pago, o en USDT por Binance. Los gastos extra solo se cubren si la producción los aprueba antes por escrito.' },
      { t: 'Cuotas', p: 'Cada cuota se paga cuando entregas el trabajo de esa etapa y tu recibo o factura. Las fechas son estimadas: dependen de los desembolsos del proyecto. Si cambian, te avisamos.' },
      { t: 'Seguridad', p: 'Usas el equipo de seguridad que te damos y sigues las normas de producción. Si no lo haces, la responsabilidad es tuya.' },
      { t: 'Conducta', p: 'No hablas, negocias ni cobras en nombre del festival. La violencia, el acoso o trabajar bajo efectos de alcohol o drogas terminan el acuerdo de inmediato.' },
      { t: 'Equipos', p: 'Lo que te prestemos se devuelve al terminar. Si se pierde o se daña por descuido, se descuenta de tu pago.' },
      { t: 'Imagen y material', p: 'El festival puede usar tu imagen y el material que produzcas para comunicar el proyecto, siempre con tu crédito. Si una marca quiere usarlos, te pedimos permiso.' },
      { t: 'Confidencialidad', p: 'Lo que sepas del festival (montos, artistas, lugares, planes) no se comparte ni se publica hasta que se anuncie oficialmente.' },
      { t: 'Si algo cambia', p: 'Si el festival se cancela o el acuerdo termina antes, se paga solo el trabajo entregado hasta ese momento.' },
      { t: 'Validez', p: 'Aceptar este acuerdo en línea vale como tu firma.' }
    ],
    cierre: 'Al aceptar confirmas que tus datos son correctos y que estás de acuerdo con estas condiciones.'
  };
}

/** Datos de la entidad legal, desde la pestaña Config (vacíos hasta que exista). */
function entidad_() {
  const filas = hoja_('Config').getRange(2, 1, 40, 2).getValues();
  const v = function (k) { const f = filas.filter(function (x) { return x[0] === k; })[0]; return f ? String(f[1] || '').trim() : ''; };
  return { nombre: v('Entidad legal'), rif: v('RIF de la entidad'), representante: v('Representante') };
}

/* ───────────── Dirección: precargar y seguir acuerdos ───────────── */

function opcionesAcuerdo(token) {
  soloDireccion_(sesion_(token));
  const l = hoja_('App_Listas').getRange(2, 3, 40, 3).getValues();
  const col = function (i) { return l.map(function (f) { return f[i]; }).filter(String); };
  const partidas = [];
  hoja_('Partidas').getRange(5, 1, 33, 16).getValues().forEach(function (f) {
    const fuera = ['Por repartir', 'Fee de producción', 'Reserva general'];
    if (f[14] && fuera.indexOf(f[2]) < 0) partidas.push({ nombre: f[14], categoria: f[2] });
  });
  return { zonas: col(0), areas: col(1), niveles: col(2).filter(function (n) { return n !== 'Sin acceso'; }),
           partidas: partidas, porAcuerdo: CATEGORIAS_POR_ACUERDO, cuotas: CUOTAS };
}

function listarAcuerdos(token) {
  soloDireccion_(sesion_(token));
  return leerAcuerdos_().reverse().map(function (a) {
    a.enlace = a.estado === 'Enviado' ? enlaceAcuerdo_(a.clave) : '';
    a.acceso = a.estado === 'Confirmado' ? !!buscarPersona_(normalizar_(a.correo)) : false;
    delete a.clave;
    return a;
  });
}

function crearAcuerdo(token, d) {
  const yo = soloDireccion_(sesion_(token));
  const correo = normalizar_(d.correo);
  if (!String(d.nombre || '').trim()) throw new Error('Escribe el nombre.');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(correo)) throw new Error('Revisa el correo.');
  if (!d.area) throw new Error('Elige el área.');
  if (!d.nivel) throw new Error('Elige el nivel de acceso.');
  if (!String(d.cargo || '').trim()) throw new Error('Escribe el cargo o servicio.');
  if (!d.partida) throw new Error('Elige la partida del presupuesto.');
  const monto = Number(d.monto);
  if (!(monto > 0)) throw new Error('El monto debe ser mayor que cero.');
  const plan = validarPlan_(d);
  const pPart = leerPartidas_().filter(function (x) { return x.nombre === d.partida; })[0];
  if (pPart && /negociaci/i.test(String(pPart.estado || ''))) throw new Error('El monto de esta partida está en negociación. Ciérralo primero en Por enviar.');
  if (pPart && CATS_MURO_.indexOf(pPart.categoria) < 0 && Math.abs(pPart.comprometido - monto) > 0.001) {
    conBloqueo_(function () { fijarComprometido_(yo, pPart, monto, 'Acuerdo de ' + String(d.nombre).trim() + ' por ' + monto + ' USD'); });
  }

  const abierto = leerAcuerdos_().filter(function (a) { return a.correo === correo && a.estado === 'Enviado'; })[0];
  if (abierto) throw new Error('Esta persona ya tiene un acuerdo enviado sin confirmar (' + abierto.id + '). Anúlalo o reenvíalo.');

  const id = 'A-' + Utilities.formatDate(new Date(), 'America/Caracas', 'yyMMdd-HHmmss');
  const clave = Utilities.getUuid().replace(/-/g, '');
  const fila = new Array(COLS_ACUERDO).fill('');
  fila[A.ID - 1] = id;
  fila[A.NOMBRE - 1] = String(d.nombre).trim();
  fila[A.CORREO - 1] = correo;
  fila[A.AREA - 1] = d.area;
  fila[A.ZONA - 1] = d.zona || '';
  fila[A.NIVEL - 1] = d.nivel;
  fila[A.CARGO - 1] = String(d.cargo).trim();
  fila[A.PARTIDA - 1] = d.partida;
  fila[A.MONTO - 1] = monto;
  fila[A.ALCANCE - 1] = String(d.alcance || '').trim();
  fila[A.ESTADO - 1] = 'Enviado';
  fila[A.ENVIADO - 1] = new Date();
  fila[A.CLAVE - 1] = clave;
  conBloqueo_(function () { hoja_('Acuerdos').appendRow(fila); });

  // Plan de cuotas (porcentajes y fechas), guardado hasta que la persona confirme.
  PropertiesService.getScriptProperties().setProperty('plan_' + id, JSON.stringify(plan));

  enviarAcuerdo_(id);
  return { ok: true, id: id, enlace: enlaceAcuerdo_(clave), creadoPor: yo.correo };
}

function reenviarAcuerdo(token, id) {
  soloDireccion_(sesion_(token));
  const a = leerAcuerdos_().filter(function (x) { return x.id === id; })[0];
  if (!a || a.estado !== 'Enviado') throw new Error('Solo se reenvían acuerdos sin confirmar.');
  enviarAcuerdo_(id);
  return { ok: true };
}

function anularAcuerdo(token, id) {
  soloDireccion_(sesion_(token));
  conBloqueo_(function () {
    const fila = filaAcuerdo_(id);
    const h = hoja_('Acuerdos');
    if (h.getRange(fila, A.ESTADO).getValue() !== 'Enviado') throw new Error('Un acuerdo confirmado no se anula: queda congelado.');
    h.getRange(fila, A.ESTADO).setValue('Anulado');
  });
  return { ok: true };
}

function enviarAcuerdo_(id) {
  const a = leerAcuerdos_(true).filter(function (x) { return x.id === id; })[0];
  const enlace = enlaceAcuerdo_(a.clave);
  MailApp.sendEmail({
    to: a.correo,
    subject: 'GLYFOS · Tu acuerdo de pago',
    name: 'GLYFOS · Producción',
    replyTo: 'glyfosfestival@gmail.com',
    body: 'Hola, ' + a.nombre + '.\n\n' +
      'Te enviamos el acuerdo de pago por tu participación en GLYFOS como ' + a.cargo + ', por ' + a.monto + ' USD en ' + textoCuotas_(planAcuerdo_(a).length) + '.\n\n' +
      'Revísalo y confírmalo aquí:\n' + enlace + '\n\nGLYFOS · Producción'
  });
}

/* ───────────── Página pública del acuerdo ───────────── */

/** Lo que ve la persona al abrir su enlace. */
function datosAcuerdoPublico_(clave) {
  const a = acuerdoPorClave_(clave);
  if (!a) return { error: 'Este enlace no es válido. Escribe a la producción para que te envíen uno nuevo.' };
  if (a.estado === 'Anulado') return { error: 'Este acuerdo fue anulado. Escribe a la producción.' };
  const plan = planAcuerdo_(a);
  return {
    estado: a.estado, nombre: a.nombre, correo: a.correo, cargo: a.cargo, area: a.area, monto: a.monto,
    alcance: a.alcance, id: a.id,
    cuotas: plan.map(function (c, i) {
      return { n: i + 1, pct: Math.round(c.pct * 100), monto: montoPlan_(a.monto, plan)[i], cuando: c.cuando, fecha: c.fecha || '' };
    }),
    texto: textoAcuerdo_(), metodos: METODOS_SOLICITUD, documentos: TIPOS_DOCUMENTO,
    confirmado: a.confirmado
  };
}

function confirmarAcuerdo(clave, d, archivo) {
  const a = acuerdoPorClave_(clave);
  if (!a) throw new Error('Este enlace no es válido.');
  if (a.estado !== 'Enviado') throw new Error(a.estado === 'Confirmado' ? 'Este acuerdo ya está confirmado.' : 'Este acuerdo fue anulado.');
  if (TIPOS_DOCUMENTO.indexOf(d.tipoDoc) < 0) throw new Error('Elige el tipo de documento.');
  if (!String(d.numeroDoc || '').trim()) throw new Error('Escribe tu número de documento.');
  if (METODOS_SOLICITUD.indexOf(d.metodo) < 0) throw new Error('Elige cómo quieres cobrar.');
  if (d.metodo !== 'Efectivo' && !String(d.datosPago || '').trim()) throw new Error('Completa tus datos para cobrar.');
  if (!d.aceptaCondiciones || !d.aceptaConfidencialidad) throw new Error('Para confirmar, acepta las condiciones y la confidencialidad.');

  const ahora = new Date();
  const plan = planAcuerdo_(a), montos = montoPlan_(a.monto, plan);

  // Carpeta de la persona
  const carpeta = carpetaDeConfig_('03 Acuerdos de pago').createFolder(a.nombre + ' · ' + a.id);
  let cotizacion = '';
  if (archivo && archivo.base64) {
    const ext = (String(archivo.name || '').match(/\.[A-Za-z0-9]+$/) || [''])[0];
    cotizacion = carpeta.createFile(Utilities.newBlob(Utilities.base64Decode(archivo.base64),
      archivo.mime || 'application/octet-stream', 'Cotización ' + a.nombre + ext)).getUrl();
  }

  const datos = {
    id: a.id, nombre: a.nombre, correo: a.correo, cargo: a.cargo, area: a.area, monto: a.monto, alcance: a.alcance,
    documento: d.tipoDoc + ' ' + String(d.numeroDoc).trim(), metodo: d.metodo, datosPago: String(d.datosPago || '').trim(),
    fecha: Utilities.formatDate(ahora, 'America/Caracas', 'dd/MM/yyyy HH:mm'),
    cuotas: plan.map(function (c, i) {
      return { n: i + 1, pct: Math.round(c.pct * 100), monto: montos[i], cuando: c.cuando,
               fecha: i === 0 ? Utilities.formatDate(ahora, 'America/Caracas', 'dd/MM/yyyy') : formatoFecha_(c.fecha) };
    })
  };
  const pdf = carpeta.createFile(Utilities.newBlob(htmlPdf_(datos), 'text/html', 'x.html')
    .getAs('application/pdf').setName('Acuerdo de pago · ' + a.nombre + ' · ' + a.id + '.pdf'));

  conBloqueo_(function () {
    const h = hoja_('Acuerdos');
    const fila = filaAcuerdo_(a.id);
    if (h.getRange(fila, A.ESTADO).getValue() !== 'Enviado') throw new Error('Este acuerdo ya no está pendiente.');
    h.getRange(fila, A.METODO, 1, 3).setValues([[d.metodo, datos.datosPago, cotizacion]]);
    h.getRange(fila, A.ESTADO).setValue('Confirmado');
    h.getRange(fila, A.CONFIRMADO).setValue(ahora);
    h.getRange(fila, A.PDF).setValue(pdf.getUrl());

    hoja_('Documentos').appendRow([a.correo, d.tipoDoc, String(d.numeroDoc).trim(), ahora]);

    // Cuotas y sus solicitudes de pago (la 1 queda aprobada; la 2 y la 3, programadas)
    const categoria = categoriaDePartida_(a.partida);
    const sol = hoja_('Solicitudes'), cuo = hoja_('Cuotas');
    plan.forEach(function (c, i) {
      const nC = i + 1;
      const idS = 'S-' + a.id.slice(2) + '-' + nC;
      const fechaPago = i === 0 ? ahora : new Date(c.fecha + 'T12:00:00');
      const s = new Array(COLS_SOLICITUD).fill('');
      s[S.ID - 1] = idS; s[S.FECHA - 1] = ahora; s[S.CORREO - 1] = a.correo; s[S.AREA - 1] = a.area;
      s[S.CATEGORIA - 1] = categoria; s[S.ZONA - 1] = a.zona; s[S.ITEM - 1] = a.partida;
      s[S.DESCRIPCION - 1] = 'Cuota ' + nC + ' de ' + plan.length + ' (' + Math.round(c.pct * 100) + '%) · ' + a.cargo + ' · Acuerdo ' + a.id;
      s[S.PROVEEDOR - 1] = a.nombre; s[S.MONTO - 1] = montos[i]; s[S.NECESARIO - 1] = fechaPago;
      s[S.FACTURA - 1] = cotizacion; s[S.ESTADO - 1] = i === 0 ? 'Aprobada' : 'Programada';
      s[S.APROBO - 1] = 'Acuerdo ' + a.id; s[S.FECHA_APROB - 1] = ahora;
      s[S.TIPO - 1] = TIPO_CUOTA; s[S.METODO - 1] = d.metodo; s[S.DATOS_PAGO - 1] = datos.datosPago;
      sol.appendRow(s);
      cuo.appendRow([a.id, nC, c.pct, fechaPago, montos[i], idS, 'Pendiente', '']);
    });

    darAcceso_(a, carpeta.getUrl());
  });
  PropertiesService.getScriptProperties().deleteProperty('fechas_' + a.id);
  PropertiesService.getScriptProperties().deleteProperty('plan_' + a.id);

  const app = APP_URL;
  MailApp.sendEmail({
    to: a.correo, name: 'GLYFOS · Producción', replyTo: 'glyfosfestival@gmail.com',
    subject: 'GLYFOS · Acuerdo confirmado',
    body: 'Hola, ' + a.nombre + '.\n\nTu acuerdo de pago quedó confirmado. Te adjuntamos una copia.\n\n' +
      'La producción te escribirá pronto con los siguientes pasos.\n\nGLYFOS · Producción',
    attachments: [pdf.getBlob()]
  });
  avisar_(correosDireccion_(), 'GLYFOS · ' + a.nombre + ' confirmó su acuerdo',
    a.nombre + ' (' + a.cargo + ') confirmó el acuerdo ' + a.id + ' por ' + a.monto + ' USD.\n' +
    'La cuota 1 (' + montos[0] + ' USD) ya está en Pagar.\nPDF: ' + pdf.getUrl());
  return { ok: true };
}

/* ───────────── Al pagar una cuota ───────────── */

/** Lo llama registrarPago cuando la solicitud es una cuota de acuerdo. */
function marcarCuotaPagada_(idSolicitud, enlace) {
  const h = hoja_('Cuotas');
  const n = h.getLastRow() - 1;
  if (n < 1) return;
  const ids = h.getRange(2, 6, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === idSolicitud) { h.getRange(i + 2, 7, 1, 2).setValues([['Pagada', enlace]]); return; }
  }
}

/** Abono parcial de una cuota: la cuota queda con lo que falta y se agrega una fila con el abono pagado. */
function registrarAbonoCuota_(idSolicitud, abono, resto, enlace) {
  const h = hoja_('Cuotas');
  const n = h.getLastRow() - 1;
  if (n < 1) return;
  const filas = h.getRange(2, 1, n, 8).getValues();
  for (let i = 0; i < filas.length; i++) {
    if (filas[i][5] !== idSolicitud) continue;
    const f = filas[i], montoAntes = Number(f[4]) || (abono + resto), pct = Number(f[2]) || 0;
    const pctAbono = Math.round(pct * abono / montoAntes * 10000) / 10000;
    h.getRange(i + 2, 3).setValue(Math.round((pct - pctAbono) * 10000) / 10000);
    h.getRange(i + 2, 5).setValue(resto);
    const k = filas.filter(function (x) { return String(x[5]).indexOf(idSolicitud + '-A') === 0; }).length + 1;
    h.getRange(h.getLastRow() + 1, 1, 1, 8).setValues([[f[0], f[1] + ' · abono ' + k, pctAbono, new Date(), abono, idSolicitud + '-A' + k, 'Pagada', enlace]]);
    return;
  }
}

/** Pasa a "Aprobada" las cuotas programadas cuya fecha ya llegó. */
function activarCuotasDelDia_() {
  const h = hoja_('Solicitudes');
  const n = h.getLastRow() - 1;
  if (n < 1) return;
  const filas = h.getRange(2, 1, n, COLS_SOLICITUD).getValues();
  const hoy = new Date(); hoy.setHours(23, 59, 59, 999);
  filas.forEach(function (f, i) {
    if (f[S.ESTADO - 1] === 'Programada' && f[S.NECESARIO - 1] instanceof Date && f[S.NECESARIO - 1] <= hoy) {
      h.getRange(i + 2, S.ESTADO).setValue('Aprobada');
    }
  });
}

/* ───────────── Datos ───────────── */

function enlaceAcuerdo_(clave) { return APP_URL + 'acuerdo.html?c=' + clave; }

function leerAcuerdos_(conClave) {
  const h = hoja_('Acuerdos');
  const n = h.getLastRow() - 1;
  if (n < 1) return [];
  const f2 = function (d) { return d instanceof Date ? Utilities.formatDate(d, 'America/Caracas', 'dd/MM/yyyy') : ''; };
  return h.getRange(2, 1, n, COLS_ACUERDO).getValues().filter(function (f) { return f[0]; }).map(function (f) {
    return {
      id: f[0], nombre: f[1], correo: normalizar_(f[2]), area: f[3], zona: f[4], nivel: f[5], cargo: f[6], partida: f[7],
      monto: Number(f[8]) || 0, alcance: f[9], metodo: f[10], datosPago: f[11], cotizacion: f[12], estado: f[13],
      enviado: f2(f[14]), confirmado: f2(f[15]), pdf: f[16], clave: f[17]
    };
  });
}

function acuerdoPorClave_(clave) {
  clave = String(clave || '').replace(/[^a-f0-9]/gi, '');
  if (!clave) return null;
  return leerAcuerdos_(true).filter(function (a) { return a.clave === clave; })[0] || null;
}

function filaAcuerdo_(id) {
  const h = hoja_('Acuerdos');
  const ids = h.getRange(2, 1, Math.max(h.getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  throw new Error('No encontré el acuerdo ' + id + '.');
}

/** Fechas de las 3 cuotas: [hoy o vacío, fecha2, fecha3] en formato yyyy-MM-dd. */
function fechasAcuerdo_(a) {
  const raw = PropertiesService.getScriptProperties().getProperty('fechas_' + a.id);
  if (raw) { const f = JSON.parse(raw); return ['', f[0], f[1]]; }
  // Ya confirmado: se leen de Cuotas
  const h = hoja_('Cuotas');
  const n = h.getLastRow() - 1;
  const out = ['', '', ''];
  if (n < 1) return out;
  h.getRange(2, 1, n, 4).getValues().forEach(function (f) {
    if (f[0] === a.id && f[3] instanceof Date) out[f[1] - 1] = Utilities.formatDate(f[3], 'America/Caracas', 'yyyy-MM-dd');
  });
  return out;
}

function montoCuota_(total, i) {
  const a = Math.round(total * CUOTAS[0].pct * 100) / 100;
  const b = Math.round(total * CUOTAS[1].pct * 100) / 100;
  return [a, b, Math.round((total - a - b) * 100) / 100][i];
}

function formatoFecha_(iso) {
  if (!iso) return '';
  const p = String(iso).split('-');
  return p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : iso;
}

function categoriaDePartida_(nombre) {
  const p = hoja_('Partidas').getRange(5, 1, 33, 16).getValues().filter(function (f) { return f[14] === nombre; })[0];
  if (p) return p[2];
  const z = hoja_('Zonas').getRange(17, 1, 184, 17).getValues().filter(function (f) { return f[16] === nombre; })[0];
  return z ? z[14] : '';
}

/** Agrega o activa a la persona en Personas con el nivel del acuerdo. */
function darAcceso_(a, carpeta) {
  const h = hoja_('Personas');
  const n = Math.max(h.getLastRow() - 1, 0);
  // Personas: A ID · B Nombre · C Correo · D Teléfono · E Área · F Nivel de acceso · G Estado · H Carpeta
  const filas = n ? h.getRange(2, 1, n, 8).getValues() : [];
  for (let i = 0; i < filas.length; i++) {
    if (normalizar_(filas[i][2]) === a.correo) {
      const f = filas[i];
      h.getRange(i + 2, 1, 1, 8).setValues([[f[0] || siguienteIdPersona_(filas), f[1] || a.nombre, f[2], f[3],
        f[4] || a.area, f[5] && f[5] !== 'Sin acceso' ? f[5] : a.nivel, f[6] === 'Activo' ? 'Activo' : 'Inactivo', f[7] || carpeta]]);
      return;
    }
  }
  // Primera fila sin correo (la pestaña tiene listas desplegables ya puestas)
  let libre = filas.findIndex(function (f) { return !f[2]; });
  const fila = libre >= 0 ? libre + 2 : n + 2;
  // Queda sin acceso hasta que Dirección lo active desde Acuerdos → Confirmados.
  h.getRange(fila, 1, 1, 8).setValues([[siguienteIdPersona_(filas), a.nombre, a.correo, '', a.area, a.nivel, 'Inactivo', carpeta]]);
}

try { API_PUBLICA.push('activarAcceso'); } catch (e) {}
/** Dirección activa el acceso a la plataforma de alguien con acuerdo confirmado. No envía correo. */
function activarAcceso(token, id) {
  soloDireccion_(sesion_(token));
  const a = leerAcuerdos_().filter(function (x) { return x.id === id; })[0];
  if (!a || a.estado !== 'Confirmado') throw new Error('El acuerdo tiene que estar confirmado.');
  const h = hoja_('Personas'), n = Math.max(h.getLastRow() - 1, 0);
  const filas = n ? h.getRange(2, 1, n, 8).getValues() : [];
  for (let i = 0; i < filas.length; i++) if (normalizar_(filas[i][2]) === normalizar_(a.correo)) { h.getRange(i + 2, 7).setValue('Activo'); return { ok: true }; }
  throw new Error('No encontré a ' + a.nombre + ' en Personas.');
}

function siguienteIdPersona_(filas) {
  let max = 0;
  filas.forEach(function (f) { const m = String(f[0]).match(/^P(\d+)$/); if (m) max = Math.max(max, Number(m[1])); });
  return 'P' + ('00' + (max + 1)).slice(-3);
}

function htmlPdf_(d) {
  const t = textoAcuerdo_();
  const e = function (s) { return String(s == null ? '' : s).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); };
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:11pt;color:#1A1714;line-height:1.5;margin:36px}' +
    'h1{font-size:20pt;margin:0 0 4px}h2{font-size:12pt;margin:22px 0 6px;color:#000;border-bottom:2px solid #FF4800;padding-bottom:3px}' +
    'table{border-collapse:collapse;width:100%}td,th{border:1px solid #D6CFC5;padding:6px 8px;text-align:left;font-size:10pt}' +
    '.sub{color:#6F6A64;font-size:10pt}</style></head><body>' +
    '<h1>Acuerdo de pago · GLYFOS</h1><div class="sub">' + e(d.id) + ' · Confirmado el ' + e(d.fecha) + '</div>' +
    '<h2>Datos</h2><table>' +
    '<tr><th>Nombre</th><td>' + e(d.nombre) + '</td></tr><tr><th>Documento</th><td>' + e(d.documento) + '</td></tr>' +
    '<tr><th>Correo</th><td>' + e(d.correo) + '</td></tr><tr><th>Cargo o servicio</th><td>' + e(d.cargo) + ' · ' + e(d.area) + '</td></tr>' +
    (d.alcance ? '<tr><th>Qué incluye</th><td>' + e(d.alcance) + '</td></tr>' : '') +
    '<tr><th>Monto total</th><td>' + e(d.monto) + ' USD</td></tr>' +
    '<tr><th>Cobro</th><td>' + e(d.metodo) + (d.datosPago ? ' · ' + e(d.datosPago) : '') + '</td></tr></table>' +
    '<h2>Cuotas</h2><table><tr><th>N.º</th><th>%</th><th>Monto USD</th><th>Cuándo</th><th>Fecha</th></tr>' +
    d.cuotas.map(function (c) { return '<tr><td>' + c.n + '</td><td>' + c.pct + '%</td><td>' + c.monto + '</td><td>' + e(c.cuando) + '</td><td>' + e(c.fecha) + '</td></tr>'; }).join('') +
    '</table>' + t.secciones.map(function (x) { return '<h2>' + e(x.t) + '</h2><p>' + e(x.p) + '</p>'; }).join('') +
    '<p>' + e(t.cierre) + '</p><p class="sub">Aceptado en línea por ' + e(d.nombre) + ' (' + e(d.correo) + ') el ' + e(d.fecha) + '.</p>' +
    '</body></html>';
}


/* ═════════════ Ejecutivo · planes de cuotas, pagos, presupuesto e informe ═════════════ */
try { API_PUBLICA.push('acuerdosPorEnviar', 'pagosResumen', 'presupuestoDatos', 'moverDinero', 'editarPartida', 'editarDesembolso', 'exportarInforme'); } catch (e) {}

/* ───── Plan de cuotas de cada acuerdo ───── */

/** Valida el plan que manda la app: [{pct: 50, cuando, fecha: 'yyyy-MM-dd'}]. Devuelve pct en fracción. */
function validarPlan_(d) {
  if (!d.plan) { // forma vieja: 50 · 25 · 25 con fecha2 y fecha3
    if (!d.fecha2 || !d.fecha3) throw new Error('Pon las fechas de la cuota 2 y la cuota 3.');
    if (d.fecha3 < d.fecha2) throw new Error('La cuota 3 no puede ir antes que la cuota 2.');
    return CUOTAS.map(function (c, i) { return { pct: c.pct, cuando: c.cuando, fecha: ['', d.fecha2, d.fecha3][i] }; });
  }
  const plan = d.plan;
  if (!plan.length || plan.length > 12) throw new Error('El acuerdo debe tener entre 1 y 12 cuotas.');
  let suma = 0, previa = '';
  const out = plan.map(function (c, i) {
    const pct = Number(c.pct);
    if (!(pct > 0)) throw new Error('Cada cuota debe tener un porcentaje mayor que cero.');
    suma += pct;
    const fecha = i === 0 ? '' : String(c.fecha || '');
    if (i > 0 && !/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('Pon la fecha de la cuota ' + (i + 1) + '.');
    if (i > 1 && fecha < previa) throw new Error('La cuota ' + (i + 1) + ' no puede ir antes que la anterior.');
    if (i > 0) previa = fecha;
    return { pct: pct / 100, cuando: String(c.cuando || (i === 0 ? 'Al confirmar el acuerdo' : 'Fecha estimada')).trim(), fecha: fecha };
  });
  if (Math.abs(suma - 100) > 0.01) throw new Error('Los porcentajes de las cuotas deben sumar 100% (ahora suman ' + suma + '%).');
  return out;
}

/** Cuotas de un acuerdo: plan guardado, o las de la pestaña Cuotas si ya se confirmó, o el 50 · 25 · 25 viejo. */
function planAcuerdo_(a) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty('plan_' + a.id);
  if (raw) return JSON.parse(raw);
  if (a.estado === 'Confirmado') {
    const h = hoja_('Cuotas'), n = h.getLastRow() - 1;
    if (n > 0) {
      const filas = h.getRange(2, 1, n, 5).getValues().filter(function (f) { return f[0] === a.id; })
        .sort(function (x, y) { return x[1] - y[1]; });
      if (filas.length) return filas.map(function (f, i) {
        return { pct: Number(f[2]) || 0, cuando: i === 0 ? 'Al confirmar el acuerdo' : 'Fecha estimada',
                 fecha: f[3] instanceof Date ? Utilities.formatDate(f[3], 'America/Caracas', 'yyyy-MM-dd') : '' };
      });
    }
  }
  const f = fechasAcuerdo_(a);
  return CUOTAS.map(function (c, i) { return { pct: c.pct, cuando: c.cuando, fecha: f[i] || '' }; });
}

function montoPlan_(total, plan) {
  let resto = Math.round(total * 100);
  return plan.map(function (c, i) {
    if (i === plan.length - 1) return resto / 100;
    const m = Math.round(total * c.pct * 100);
    resto -= m;
    return m / 100;
  });
}

function textoCuotas_(n) {
  const p = ['', 'un solo pago', 'dos cuotas', 'tres cuotas', 'cuatro cuotas', 'cinco cuotas', 'seis cuotas'];
  return p[n] || n + ' cuotas';
}

/** Plan sugerido a partir de la condición de pago escrita en Partidas. */
function planSugerido_(cond) {
  const c = String(cond || '').toLowerCase();
  const hoy = new Date();
  const iso = function (d) { return Utilities.formatDate(d, 'America/Caracas', 'yyyy-MM-dd'); };
  const meses = c.match(/(\d+)\s*mes/);
  if (meses && Number(meses[1]) >= 2 && Number(meses[1]) <= 12 && !/bono/.test(c)) {
    const n = Number(meses[1]), base = Math.floor(10000 / n) / 100;
    return Array.from({ length: n }, function (_, i) {
      const d = new Date(hoy.getFullYear(), hoy.getMonth() + i, 15);
      return { pct: i === n - 1 ? Math.round((100 - base * (n - 1)) * 100) / 100 : base, cuando: i === 0 ? 'Mes 1 · al confirmar' : 'Mes ' + (i + 1), fecha: i === 0 ? '' : iso(d) };
    });
  }
  if (/50\s*%[^0-9]*50\s*%|50\s*\/\s*50/.test(c)) return [{ pct: 50, cuando: 'Anticipo · al confirmar', fecha: '' }, { pct: 50, cuando: 'Contra entrega', fecha: '2027-03-10' }];
  if (/60\s*%/.test(c)) return [{ pct: 60, cuando: 'Anticipo · al confirmar', fecha: '' }, { pct: 40, cuando: 'Contra entrega', fecha: '2027-03-10' }];
  return [{ pct: 50, cuando: 'Al confirmar el acuerdo', fecha: '' }, { pct: 25, cuando: 'A mitad del trabajo', fecha: '2027-02-01' }, { pct: 25, cuando: 'Al terminar el trabajo', fecha: '2027-03-10' }];
}

/* ───── Acuerdos por enviar (salen de Partidas) ───── */

function leerPartidas_() {
  return hoja_('Partidas').getRange(5, 1, 33, 16).getValues().map(function (f, i) {
    return { fila: i + 5, id: f[0], grupo: f[1], categoria: f[2], responsable: f[3], concepto: f[4], proveedor: f[5],
             presupuesto: Number(f[6]) || 0, comprometido: Number(f[7]) || 0, pagado: Number(f[8]) || 0,
             libre: Number(f[10]) || 0, condicion: f[11], estado: f[12], nombre: f[14] };
  }).filter(function (p) { return p.id; });
}

function acuerdosPorEnviar(token) {
  soloDireccion_(sesion_(token));
  const tienen = {};
  leerAcuerdos_().forEach(function (a) { if (a.estado !== 'Anulado') tienen[a.partida] = true; });
  const cot = cotizadoPorPartida_();
  return leerPartidas_().filter(function (p) { return p.comprometido - (cot[p.id] || 0) > 0.001 && p.nombre && !tienen[p.nombre]; })
    .map(function (p) {
      return { id: p.id, grupo: p.grupo, categoria: p.categoria, concepto: p.concepto, proveedor: p.proveedor,
               monto: p.comprometido, condicion: p.condicion, partida: p.nombre, plan: planSugerido_(p.condicion),
               negociacion: /negociaci/i.test(String(p.estado || '')), presupuesto: p.presupuesto };
    });
}

try { API_PUBLICA.push('cambiarMontoPartida'); } catch (e) {}
const CATS_MURO_ = ['Fachadas', 'Reserva de fachadas', 'Murales de calle', 'Reserva de murales de calle', 'Reserva general de murales'];
/** Cambia lo comprometido de una partida (y su presupuesto para que calce). La diferencia sale de o vuelve a Por repartir. */
function fijarComprometido_(yo, p, monto, motivo) {
  if (CATS_MURO_.indexOf(p.categoria) >= 0) throw new Error('En los muros lo comprometido sale de las cotizaciones.');
  if (monto < p.pagado - 0.001) throw new Error('Ya se pagaron ' + p.pagado + ' USD de esta partida; el monto no puede ser menor.');
  const ps = leerPartidas_(), pr = ps.filter(function (x) { return x.categoria === 'Por repartir'; })[0];
  const delta = Math.round((monto - p.presupuesto) * 100) / 100;
  if (delta > 0.001) {
    if (!pr || delta > pr.presupuesto + 0.001) throw new Error('Por repartir solo tiene ' + (pr ? pr.presupuesto : 0) + ' USD. Mueve dinero desde otra partida.');
    ajustarPresupuesto_(p.fila, delta); ajustarPresupuesto_(pr.fila, -delta);
    registrarMovimiento_(yo, pr.id + ' · Por repartir', p.id + ' · ' + (p.proveedor || p.categoria), delta, motivo);
  } else if (delta < -0.001 && pr) {
    ajustarPresupuesto_(p.fila, delta); ajustarPresupuesto_(pr.fila, -delta);
    registrarMovimiento_(yo, p.id + ' · ' + (p.proveedor || p.categoria), pr.id + ' · Por repartir', -delta, motivo);
  }
  hoja_('Partidas').getRange(p.fila, 8).setValue(monto);
}

function cambiarMontoPartida(token, id, d) {
  const yo = soloDireccion_(sesion_(token));
  const monto = Math.round(Number(d.monto) * 100) / 100;
  if (!(monto > 0)) throw new Error('Revisa el monto.');
  conBloqueo_(function () {
    const p = leerPartidas_().filter(function (x) { return x.id === id; })[0];
    if (!p) throw new Error('No encontré la partida.');
    const neg = !!d.negociacion;
    fijarComprometido_(yo, p, monto, (neg ? 'En negociación: referencia ' : 'Monto cerrado: ') + monto + ' USD' + (d.motivo ? ' · ' + String(d.motivo).trim() : ''));
    hoja_('Partidas').getRange(p.fila, 13).setValue(neg ? 'En negociación' : 'Preaprobado');
  });
  SpreadsheetApp.flush();
  return acuerdosPorEnviar(token);
}

/* ───── Pagos ───── */

function pagosResumen(token) {
  soloDireccion_(sesion_(token));
  activarCuotasDelDia_();
  const h = hoja_('Solicitudes'), n = h.getLastRow() - 1;
  const crudo = n > 0 ? h.getRange(2, 1, n, COLS_SOLICITUD).getValues().filter(function (f) { return f[0]; }) : [];
  const cat = mapaCategorias_();
  const hoy = new Date(), en30 = new Date(hoy.getTime() + 30 * 864e5);
  const lista = crudo.map(function (f) {
    const s = filaASolicitud_(f);
    s.iso = f[S.NECESARIO - 1] instanceof Date ? Utilities.formatDate(f[S.NECESARIO - 1], 'America/Caracas', 'yyyy-MM-dd') : '';
    s.fechaObj = f[S.NECESARIO - 1] instanceof Date ? f[S.NECESARIO - 1] : null;
    return s;
  });
  const porAprobar = lista.filter(function (s) { return s.estado === 'Solicitada'; })
    .map(function (s) { s.categoriaInfo = cat[s.categoria] || null; return s; });
  const porPagarL = lista.filter(function (s) { return s.estado === 'Aprobada'; });
  const programadas = lista.filter(function (s) { return s.estado === 'Programada'; }).sort(function (a, b) { return a.iso < b.iso ? -1 : 1; });
  const proximos = programadas.filter(function (s) { return s.fechaObj && s.fechaObj <= en30; });
  const mapa = mapaNombres_();
  const historial = leerPagos_().reverse().map(function (p) {
    const k = mapa[p.partida] || {};
    p.grupo = k.grupo || ''; p.categoria = k.categoria || '';
    p.tipo = /^Gasto directo/.test(p.detalle) ? 'Gasto directo' : /Cuota \d/.test(p.detalle) ? 'Cuota' : 'Solicitud';
    return p;
  });
  const des = leerDesembolsos_();
  const recibido = des.reduce(function (t, d) { return t + (Number(d.recibido) || 0); }, 0);
  const pagado = historial.reduce(function (t, p) { return t + p.monto; }, 0);
  const limpiar = function (s) { delete s.fechaObj; return s; };
  return {
    recibido: recibido, pagado: pagado, caja: recibido - pagado, comisiones: historial.reduce(function (t, p) { return t + p.comision; }, 0),
    porAprobar: porAprobar.map(limpiar), porPagar: porPagarL.map(limpiar), programadas: programadas.map(limpiar),
    totalPorPagar: porPagarL.reduce(function (t, s) { return t + s.monto; }, 0),
    totalProximos: proximos.reduce(function (t, s) { return t + s.monto; }, 0), nProximos: proximos.length,
    historial: historial, formas: FORMAS_DE_PAGO
  };
}

function leerPagos_() {
  const h = hoja_('Pagos'), ult = h.getLastRow();
  if (ult < 10) return [];
  return h.getRange(10, 1, ult - 9, 15).getValues().filter(function (f) { return f[0] instanceof Date && f[3] === 'Salida'; })
    .map(function (f) {
      return { fecha: Utilities.formatDate(f[0], 'America/Caracas', 'dd/MM/yyyy'), partida: f[1], monto: Number(f[4]) || 0,
               forma: f[5], tasa: f[6], bs: f[7], aprobo: f[8], comprobante: f[9], detalle: f[10], comision: Number(f[13]) || 0, egr: f[14] || '' };
    });
}

/* ───── Presupuesto ───── */

function filaPorEtiqueta_(h, etiqueta) {
  const a = h.getRange(1, 1, 60, 1).getValues();
  for (let i = 0; i < a.length; i++) if (String(a[i][0]).indexOf(etiqueta) === 0) return i + 1;
  return 0;
}

function leerDesembolsos_() {
  const h = hoja_('Desembolsos');
  const fT = filaPorEtiqueta_(h, 'Total'), fF = filaPorEtiqueta_(h, 'Fecha propuesta'), fTa = filaPorEtiqueta_(h, 'Tasa BCV'),
        fB = filaPorEtiqueta_(h, 'Bolívares recibidos'), fU = filaPorEtiqueta_(h, 'Dólares recibidos');
  const v = function (f, c) { return f ? h.getRange(f, c).getValue() : ''; };
  return [7, 8, 9].map(function (c, i) {
    const tasa = v(fTa, c), bs = v(fB, c), usd = v(fU, c);
    return { n: i + 1, pedido: Number(v(fT, c)) || 0, fecha: String(v(fF, c) || ''), tasa: typeof tasa === 'number' && isFinite(tasa) ? tasa : '',
             bs: Number(bs) || 0, recibido: Number(usd) || 0, nota: fU ? String(h.getRange(fU, 10 + i).getValue() || '') : '' };
  });
}

function hojaMovimientos_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName('Movimientos');
  if (!h) {
    h = ss.insertSheet('Movimientos');
    h.getRange(1, 1, 1, 6).setValues([['Fecha', 'Quién', 'Sale de', 'Va a', 'Monto USD', 'Motivo']]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}

function leerMovimientos_() {
  const h = hojaMovimientos_(), n = h.getLastRow() - 1;
  if (n < 1) return [];
  return h.getRange(2, 1, n, 6).getValues().filter(function (f) { return f[0]; }).map(function (f) {
    return { fecha: f[0] instanceof Date ? Utilities.formatDate(f[0], 'America/Caracas', 'dd/MM/yyyy') : String(f[0]),
             quien: f[1], de: f[2], a: f[3], monto: Number(f[4]) || 0, motivo: f[5] };
  }).reverse();
}

function registrarMovimiento_(yo, de, a, monto, motivo) {
  hojaMovimientos_().appendRow([new Date(), (yo.nombre || yo.correo), de, a, monto, motivo]);
}

function presupuestoDatos(token) {
  soloDireccion_(sesion_(token));
  const cats = hoja_('Categorías').getRange(5, 1, 40, 7).getValues();
  const grupos = {}, orden = [];
  let total = null;
  cats.forEach(function (f) {
    if (f[0] === 'Total' && !total) { total = { presupuesto: Number(f[3]) || 0, comprometido: Number(f[4]) || 0, pagado: Number(f[5]) || 0 }; return; }
    if (!f[1] || !f[0] || f[0] === 'Total') return;
    if (!grupos[f[0]]) { grupos[f[0]] = { grupo: f[0], presupuesto: 0, comprometido: 0, pagado: 0, categorias: [] }; orden.push(f[0]); }
    const g = grupos[f[0]];
    g.presupuesto += Number(f[3]) || 0; g.comprometido += Number(f[4]) || 0; g.pagado += Number(f[5]) || 0;
    g.categorias.push({ categoria: f[1], que: typeof f[2] === 'number' ? Math.round(f[2] * 100) + '%' : String(f[2] || ''), presupuesto: Number(f[3]) || 0, comprometido: Number(f[4]) || 0, pagado: Number(f[5]) || 0 });
  });
  const lista = orden.map(function (k) { const g = grupos[k]; g.libre = g.presupuesto - g.comprometido; return g; })
    .sort(function (a, b) { return b.presupuesto - a.presupuesto; });
  if (!total) total = lista.reduce(function (t, g) { t.presupuesto += g.presupuesto; t.comprometido += g.comprometido; t.pagado += g.pagado; return t; }, { presupuesto: 0, comprometido: 0, pagado: 0 });
  const partidas = leerPartidas_().map(function (p) { delete p.fila; return p; });
  const pr = partidas.filter(function (p) { return p.categoria === 'Por repartir'; })[0];
  const hz = hoja_('Zonas'), nz = Math.max(0, hz.getLastRow() - 16);
  const zonas = nz ? hz.getRange(17, 1, nz, 15).getValues().map(function (f, i) { f.i = i; return f; }).filter(function (f) { return f[2] && f[14]; }).map(function (f) { const i = f.i;
    return { id: 'Z' + (i + 17), zona: f[0], item: f[2], monto: Number(f[12]) || 0, confirmado: f[10] !== '' && f[10] !== null, estado: f[9], nota: f[13], categoria: f[14] };
  }) : [];
  return { total: total, grupos: lista, partidas: partidas, porRepartir: pr ? pr.presupuesto : 0, zonas: zonas,
           desembolsos: leerDesembolsos_(), movimientos: leerMovimientos_(), cotizaciones: leerCotizaciones_() };
}

function ajustarPresupuesto_(fila, delta) {
  const c = hoja_('Partidas').getRange(fila, 7);
  const f = c.getFormula();
  if (f) c.setFormula(f + (delta < 0 ? '-' : '+') + Math.abs(delta));
  else c.setValue((Number(c.getValue()) || 0) + delta);
}

function moverDinero(token, deId, aId, monto, motivo) {
  const yo = soloDireccion_(sesion_(token));
  monto = Math.round(Number(monto) * 100) / 100;
  if (!(monto > 0)) throw new Error('El monto debe ser mayor que cero.');
  motivo = String(motivo || '').trim() || 'Movido desde la app';
  if (deId === aId) throw new Error('Elige dos partidas distintas.');
  if (String(deId).charAt(0) === 'Z') { moverDesdeZona_(yo, String(deId).split(','), aId, monto, String(motivo).trim()); SpreadsheetApp.flush(); return presupuestoDatos(token); }
  conBloqueo_(function () {
    const ps = leerPartidas_();
    const de = ps.filter(function (p) { return p.id === deId; })[0], a = ps.filter(function (p) { return p.id === aId; })[0];
    if (!de || !a) throw new Error('No encontré la partida.');
    const libre = de.presupuesto - Math.max(de.comprometido, de.pagado);
    if (monto > libre + 0.001) throw new Error(de.id + ' · ' + (de.concepto || de.categoria) + ' solo tiene ' + libre + ' USD libres.');
    ajustarPresupuesto_(de.fila, -monto);
    ajustarPresupuesto_(a.fila, monto);
    registrarMovimiento_(yo, de.id + ' · ' + de.categoria, a.id + ' · ' + a.categoria, monto, String(motivo).trim());
  });
  SpreadsheetApp.flush();
  return presupuestoDatos(token);
}

/** Baja un ítem de la hoja Zonas. Lo que baja entra solo a Por repartir (su fórmula resta Zonas); si el destino es otra partida, se pasa de Por repartir a ella. */
function moverDesdeZona_(yo, ids, aId, monto, motivo) {
  conBloqueo_(function () {
    const hz = hoja_('Zonas');
    const filas = ids.map(function (id) {
      const n = Number(String(id).trim().slice(1));
      if (!(n >= 17)) throw new Error('No encontré el ítem.');
      const f = hz.getRange(n, 1, 1, 15).getValues()[0];
      if (!f[2]) throw new Error('No encontré el ítem.');
      if (f[10] !== '' && f[10] !== null) throw new Error(f[2] + ' (' + f[0] + ') ya tiene un monto confirmado. Cámbialo en la hoja Zonas.');
      return { n: n, f: f, vigente: Number(f[12]) || 0 };
    });
    const total = filas.reduce(function (t, x) { return t + x.vigente; }, 0);
    if (monto > total + 0.001) throw new Error(filas[0].f[2] + ' solo tiene ' + total + ' USD.');
    const ps = leerPartidas_();
    const pr = ps.filter(function (p) { return p.categoria === 'Por repartir'; })[0];
    const a = ps.filter(function (p) { return p.id === aId; })[0];
    if (!a) throw new Error('Elige a dónde va el dinero.');
    let resto = monto;
    filas.forEach(function (x, k) {
      const parte = k === filas.length - 1 ? resto : Math.round(monto * (x.vigente / total) * 100) / 100;
      resto = Math.round((resto - parte) * 100) / 100;
      const f = x.f, nuevo = x.vigente - parte, cant = Number(f[3]) || 0, dias = Number(f[5]) || 0;
      const porDia = f[7] === 'Por persona al día' || f[7] === 'Por unidad al día';
      const divisor = (cant || 1) * (porDia ? (dias || 1) : 1);
      if (!cant) hz.getRange(x.n, 4).setValue(1);
      hz.getRange(x.n, 7).setValue(nuevo / divisor);
    });
    if (pr && a.id !== pr.id) { ajustarPresupuesto_(pr.fila, -monto); ajustarPresupuesto_(a.fila, monto); }
    const f0 = filas[0].f;
    registrarMovimiento_(yo, f0[14] + ' · ' + f0[2] + (filas.length > 1 ? ' (' + filas.length + ' lugares)' : ' (' + f0[0] + ')'),
      a.categoria === 'Por repartir' ? 'Sin asignar' : (a.concepto || a.categoria), monto, motivo);
  });
}

function editarPartida(token, id, d) {
  const yo = soloDireccion_(sesion_(token));
  conBloqueo_(function () {
    const ps = leerPartidas_();
    const p = ps.filter(function (x) { return x.id === id; })[0];
    if (!p) throw new Error('No encontré la partida ' + id + '.');
    const h = hoja_('Partidas');
    if (d.monto !== undefined && d.monto !== '' && Number(d.monto) !== p.presupuesto) {
      if (p.categoria === 'Por repartir') throw new Error('Por repartir se ajusta solo. Usa "Mover dinero".');
      const nuevo = Math.round(Number(d.monto) * 100) / 100;
      if (!(nuevo >= 0)) throw new Error('Revisa el monto.');
      if (nuevo < Math.max(p.comprometido, p.pagado)) throw new Error('No puede quedar por debajo de lo comprometido (' + Math.max(p.comprometido, p.pagado) + ' USD).');
      const delta = Math.round((nuevo - p.presupuesto) * 100) / 100;
      const pr = ps.filter(function (x) { return x.categoria === 'Por repartir'; })[0];
      if (!pr) throw new Error('Falta la partida Por repartir.');
      if (delta > pr.presupuesto + 0.001) throw new Error('Por repartir solo tiene ' + pr.presupuesto + ' USD. Mueve dinero desde otra partida.');
      if (!String(d.motivo || '').trim()) throw new Error('Escribe el motivo del cambio.');
      ajustarPresupuesto_(p.fila, delta);
      ajustarPresupuesto_(pr.fila, -delta);
      if (delta > 0) registrarMovimiento_(yo, pr.id + ' · Por repartir', p.id + ' · ' + p.categoria, delta, String(d.motivo).trim());
      else registrarMovimiento_(yo, p.id + ' · ' + p.categoria, pr.id + ' · Por repartir', -delta, String(d.motivo).trim());
    }
    if (d.proveedor !== undefined) h.getRange(p.fila, 6).setValue(String(d.proveedor).trim());
    if (d.condicion !== undefined) h.getRange(p.fila, 12).setValue(String(d.condicion).trim());
  });
  SpreadsheetApp.flush();
  return presupuestoDatos(token);
}

function editarDesembolso(token, n, d) {
  const yo = soloDireccion_(sesion_(token));
  n = Number(n);
  if ([1, 2, 3].indexOf(n) < 0) throw new Error('Desembolso no válido.');
  const usd = Number(d.recibido), bs = Number(d.bs);
  if (d.recibido !== '' && !(usd >= 0)) throw new Error('Revisa los dólares recibidos.');
  conBloqueo_(function () {
    const h = hoja_('Desembolsos'), col = 6 + n, L = String.fromCharCode(64 + col);
    const fF = filaPorEtiqueta_(h, 'Fecha propuesta'), fTa = filaPorEtiqueta_(h, 'Tasa BCV'),
          fB = filaPorEtiqueta_(h, 'Bolívares recibidos'), fU = filaPorEtiqueta_(h, 'Dólares recibidos');
    if (d.fecha !== undefined && fF) h.getRange(fF, col).setValue(String(d.fecha).trim());
    if (d.bs !== undefined && fB) h.getRange(fB, col).setValue(d.bs === '' ? '' : bs);
    if (d.recibido !== undefined && fU) h.getRange(fU, col).setValue(d.recibido === '' ? '' : usd);
    if (fTa && fB && fU) h.getRange(fTa, col).setFormula('=IFERROR(' + L + fB + '/' + L + fU + ';"")');
    if (d.nota !== undefined && fU) h.getRange(fU, 9 + n).setValue(String(d.nota).trim());
    registrarMovimiento_(yo, 'Desembolso ' + n, 'Caja', usd || 0, 'Monto del desembolso ' + n + ' actualizado' + (d.nota ? ' · ' + d.nota : ''));
  });
  SpreadsheetApp.flush();
  return presupuestoDatos(token);
}

/* ───── Informe del dinero en PDF ───── */

function exportarInforme(token, tipo) {
  const yo = soloDireccion_(sesion_(token));
  const P = presupuestoDatos(token);
  const pagos = leerPagos_();
  const interno = tipo === 'interno';
  const R = interno ? pagosResumen(token) : null;
  const e = function (s) { return String(s == null ? '' : s).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); };
  const n = function (x) { return String(Math.round(Number(x) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };
  const n2 = function (x) { return (Number(x) || 0).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };
  const hoy = Utilities.formatDate(new Date(), 'America/Caracas', 'dd/MM/yyyy');
  const recibido = P.desembolsos.reduce(function (t, d) { return t + d.recibido; }, 0);
  const th = 'style="text-align:right;border-bottom:1px solid #000;padding:4px 6px;font-size:8pt"';
  const thl = 'style="text-align:left;border-bottom:1px solid #000;padding:4px 6px;font-size:8pt"';
  const td = 'style="text-align:right;border-bottom:1px solid #ccc;padding:4px 6px"';
  const tdl = 'style="text-align:left;border-bottom:1px solid #ccc;padding:4px 6px"';
  const h2 = function (t) { return '<h2 style="font-size:10pt;letter-spacing:1px;text-transform:uppercase;border-bottom:2px solid #000;padding-bottom:3px;margin:20px 0 6px">' + t + '</h2>'; };
  let html = '<html><head><meta charset="utf-8"></head><body style="font-family:Arial,sans-serif;font-size:9.5pt;color:#000;margin:30px">' +
    '<div style="border-top:8px solid #FF4800;padding-top:10px"><table style="width:100%;border-collapse:collapse"><tr><td style="font-size:26pt;font-weight:bold;letter-spacing:2px">GLYFOS</td>' +
    '<td style="text-align:right;font-size:9pt">' + (interno ? 'INFORME INTERNO' : 'INFORME FINANCIERO') + '<br>AL ' + hoy + '</td></tr></table></div>' +
    '<h1 style="font-size:20pt;margin:16px 0 2px">Uso de los fondos</h1>' +
    '<div style="color:#555">GLYFOS · Festival de Graffiti y Muralismo · Caracas, 5 al 7 de marzo de 2027 · Montos en USD</div>' +
    '<table style="width:100%;border-collapse:collapse;border:1.5px solid #000;margin-top:12px"><tr>' +
    [['Aprobado', P.total.presupuesto], ['Recibido', recibido], ['Comprometido', P.total.comprometido], ['Pagado', P.total.pagado]].map(function (k) {
      return '<td style="border-left:1.5px solid #000;padding:8px 10px"><div style="font-size:7.5pt">' + k[0].toUpperCase() + '</div><div style="font-size:15pt;font-weight:bold">' + n(k[1]) + '</div></td>';
    }).join('') + '</tr></table>';
  html += h2('1. Desembolsos') + '<table style="width:100%;border-collapse:collapse"><tr><th ' + thl + '>Desembolso</th><th ' + thl + '>Fecha</th><th ' + th + '>Pedido</th><th ' + th + '>Recibido</th><th ' + th + '>Tasa BCV</th><th ' + th + '>Bolívares</th></tr>' +
    P.desembolsos.map(function (d) {
      return '<tr><td ' + tdl + '><b>' + d.n + '</b></td><td ' + tdl + '>' + e(d.fecha) + '</td><td ' + td + '>' + n(d.pedido) + '</td><td ' + td + '><b>' + (d.recibido ? n(d.recibido) : '—') + '</b></td><td ' + td + '>' + (d.tasa ? n2(d.tasa) : '—') + '</td><td ' + td + '>' + (d.bs ? n2(d.bs) : '—') + '</td></tr>';
    }).join('') + '</table>' + (P.desembolsos[0].nota ? '<p style="background:#FFE4D6;border-left:4px solid #FF4800;padding:6px 8px">' + e(P.desembolsos[0].nota) + '</p>' : '');
  html += h2('2. Presupuesto por grupo') + '<table style="width:100%;border-collapse:collapse"><tr><th ' + thl + '>Grupo</th><th ' + th + '>Presupuesto</th><th ' + th + '>Comprometido</th><th ' + th + '>Pagado</th><th ' + th + '>Libre</th></tr>' +
    P.grupos.map(function (g) { return '<tr><td ' + tdl + '><b>' + e(g.grupo) + '</b></td><td ' + td + '>' + n(g.presupuesto) + '</td><td ' + td + '>' + n(g.comprometido) + '</td><td ' + td + '>' + n(g.pagado) + '</td><td ' + td + '><b>' + n(g.libre) + '</b></td></tr>'; }).join('') +
    '<tr><td ' + tdl + '><b>Total</b></td><td ' + td + '><b>' + n(P.total.presupuesto) + '</b></td><td ' + td + '><b>' + n(P.total.comprometido) + '</b></td><td ' + td + '><b>' + n(P.total.pagado) + '</b></td><td ' + td + '><b>' + n(P.total.presupuesto - P.total.comprometido) + '</b></td></tr></table>';
  html += h2('3. Detalle de partidas') + '<table style="width:100%;border-collapse:collapse;font-size:8.5pt"><tr><th ' + thl + '>Grupo</th><th ' + thl + '>Concepto</th><th ' + thl + '>Proveedor o persona</th><th ' + th + '>Presupuesto</th><th ' + th + '>Comprometido</th><th ' + thl + '>Condición</th></tr>' +
    (function () {
      const pa = P.partidas.filter(function (p) { return (p.presupuesto || p.comprometido) && p.categoria !== 'Pago a artistas'; });
      const art = P.partidas.filter(function (p) { return p.categoria === 'Pago a artistas'; });
      if (art.length) {
        const fila = { grupo: art[0].grupo, concepto: 'Pago a artistas (fachadas y murales de calle)', proveedor: 'Artistas del festival',
          presupuesto: art.reduce(function (t, p) { return t + p.presupuesto; }, 0), comprometido: art.reduce(function (t, p) { return t + p.comprometido; }, 0), condicion: 'Honorarios por contrato' };
        const i = pa.findIndex(function (p) { return p.grupo !== art[0].grupo; }) ;
        pa.splice(i < 0 ? pa.length : Math.max(0, pa.filter(function (p) { return p.grupo === art[0].grupo; }).length), 0, fila);
      }
      return pa;
    })().map(function (p) {
      return '<tr><td ' + tdl + '>' + e(p.grupo) + '</td><td ' + tdl + '>' + e(p.concepto || p.categoria) + '</td><td ' + tdl + '>' + e(p.proveedor) + '</td><td ' + td + '>' + n(p.presupuesto) + '</td><td ' + td + '>' + n(p.comprometido) + '</td><td ' + tdl + '>' + e(p.condicion) + '</td></tr>';
    }).join('') + '</table><p style="color:#555">Las zonas (operación y público) están en la hoja Zonas y suman ' + n(P.total.presupuesto - P.partidas.reduce(function (t, p) { return t + p.presupuesto; }, 0)) + ' USD.</p>';
  html += h2('4. Pagos realizados') + (pagos.length ? '<table style="width:100%;border-collapse:collapse;font-size:8.5pt"><tr><th ' + thl + '>Fecha</th><th ' + thl + '>Partida</th><th ' + thl + '>Detalle</th><th ' + th + '>USD</th><th ' + thl + '>Forma</th><th ' + th + '>Tasa</th><th ' + thl + '>Comprobante</th></tr>' +
    pagos.map(function (p) { return '<tr><td ' + tdl + '>' + e(p.fecha) + '</td><td ' + tdl + '>' + e(p.partida) + '</td><td ' + tdl + '>' + e(p.detalle) + '</td><td ' + td + '>' + n2(p.monto) + '</td><td ' + tdl + '>' + e(p.forma) + '</td><td ' + td + '>' + (p.tasa ? n2(p.tasa) : '') + '</td><td ' + tdl + '>' + enlacesHtml_(p.comprobante, e, '') + '</td></tr>'; }).join('') + '</table>'
    : '<p style="border:1px dashed #999;padding:8px;color:#555">Todavía no hay pagos registrados.</p>');
  html += h2('5. Movimientos entre partidas') + (P.movimientos.length ? '<table style="width:100%;border-collapse:collapse;font-size:8.5pt"><tr><th ' + thl + '>Fecha</th><th ' + thl + '>Quién</th><th ' + thl + '>Sale de</th><th ' + thl + '>Va a</th><th ' + th + '>Monto</th><th ' + thl + '>Motivo</th></tr>' +
    P.movimientos.slice().reverse().map(function (m) { return '<tr><td ' + tdl + '>' + e(m.fecha) + '</td><td ' + tdl + '>' + e(m.quien) + '</td><td ' + tdl + '>' + e(m.de) + '</td><td ' + tdl + '>' + e(m.a) + '</td><td ' + td + '>' + n(m.monto) + '</td><td ' + tdl + '>' + e(m.motivo) + '</td></tr>'; }).join('') + '</table>'
    : '<p style="color:#555">No hay movimientos registrados desde la app.</p>');
  if (interno) {
    html += h2('6. Por pagar y próximas cuotas') + '<table style="width:100%;border-collapse:collapse;font-size:8.5pt"><tr><th ' + thl + '>Estado</th><th ' + thl + '>A quién</th><th ' + thl + '>Detalle</th><th ' + thl + '>Fecha</th><th ' + th + '>USD</th></tr>' +
      R.porPagar.concat(R.programadas).map(function (s) { return '<tr><td ' + tdl + '>' + (s.estado === 'Aprobada' ? 'Por pagar ya' : 'Programada') + '</td><td ' + tdl + '>' + e(s.proveedor) + '</td><td ' + tdl + '>' + e(s.descripcion) + '</td><td ' + tdl + '>' + e(s.necesario) + '</td><td ' + td + '>' + n2(s.monto) + '</td></tr>'; }).join('') + '</table>';
  }
  html += '<table style="width:100%;margin-top:40px"><tr><td style="border-top:1px solid #000;padding-top:4px;width:45%"><b>Isis Elinor</b><br>Dirección ejecutiva y de producción</td><td></td><td style="border-top:1px solid #000;padding-top:4px;width:45%"><b>Ronald</b><br>Dirección artística · CMS-Caribes</td></tr></table>' +
    '<p style="color:#555;font-size:8pt;margin-top:20px">GLYFOS © · glyfosfestival@gmail.com · Generado desde la app de producción por ' + e(yo.nombre || yo.correo) + ' el ' + hoy + '</p></body></html>';
  const nombre = (interno ? 'Informe interno' : 'Informe financiero') + ' GLYFOS · ' + Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd HHmm') + '.pdf';
  let carpeta;
  try { carpeta = carpetaDeConfig_('07 Registro'); } catch (err) { carpeta = DriveApp.getRootFolder(); }
  const pdf = carpeta.createFile(Utilities.newBlob(html, 'text/html', 'x.html').getAs('application/pdf').setName(nombre));
  return { url: pdf.getUrl(), nombre: nombre };
}


/* ═════════════ Festival · recursos, reportes y tasas del día ═════════════ */
try { API_PUBLICA.push('listarRecursos', 'agregarRecurso', 'borrarRecurso', 'generarReporte', 'tasasHoy', 'corregirTasas'); } catch (e) {}

const SECCIONES_RECURSO = ['Marca', 'Datos del festival', 'Normas', 'Artistas', 'Comunicaciones', 'Producción', 'Trámites y comunidades'];
const VER_RECURSO = ['Todo el equipo', 'Directivos de área', 'Solo Dirección'];

function hojaRecursos_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName('Recursos');
  if (!h) {
    h = ss.insertSheet('Recursos');
    h.getRange(1, 1, 1, 9).setValues([['ID', 'Sección', 'Título', 'Descripción', 'Tipo', 'Enlace', 'Quién lo ve', 'Agregado por', 'Fecha']]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}

/** Quién lo ve: "Todo el equipo", "Directivos de área", "Solo Dirección" o áreas separadas por coma. */
function puedeVerRecurso_(yo, ver) {
  if (yo.nivel === NIVEL_DIRECCION) return true;
  const v = String(ver || 'Solo Dirección').trim();
  if (v === 'Todo el equipo') return true;
  if (v === 'Solo Dirección') return false;
  if (v === 'Directivos de área') return yo.nivel === 'Director de área';
  return v.split(',').map(function (x) { return x.trim(); }).indexOf(yo.area) >= 0;
}

function listarRecursos(token) {
  const yo = sesion_(token);
  const h = hojaRecursos_(), n = h.getLastRow() - 1;
  const filas = n > 0 ? h.getRange(2, 1, n, 9).getValues().filter(function (f) { return f[0] && f[2]; }) : [];
  let areas = [];
  try { areas = hoja_('App_Listas').getRange(2, 4, 40, 1).getValues().map(function (f) { return f[0]; }).filter(String); } catch (e) {}
  return {
    recursos: filas.filter(function (f) { return puedeVerRecurso_(yo, f[6]); }).map(function (f) {
      return { id: f[0], seccion: f[1], titulo: f[2], descripcion: f[3], tipo: f[4], enlace: f[5], ver: f[6] };
    }),
    secciones: SECCIONES_RECURSO, opcionesVer: VER_RECURSO.concat(areas), areas: areas,
    puedeEditar: yo.nivel === NIVEL_DIRECCION
  };
}

function agregarRecurso(token, d, archivo) {
  const yo = soloDireccion_(sesion_(token));
  if (!String(d.titulo || '').trim()) throw new Error('Escribe el título.');
  if (SECCIONES_RECURSO.indexOf(d.seccion) < 0) throw new Error('Elige la sección.');
  const ver = (d.ver && d.ver.length ? [].concat(d.ver) : []).join(', ');
  if (!ver) throw new Error('Elige quién lo ve.');
  let enlace = String(d.enlace || '').trim(), tipo = 'Enlace';
  if (archivo && archivo.base64) { enlace = guardarArchivo_(archivo, '08 Plantillas', 'Recursos', d.titulo); tipo = 'Archivo'; }
  if (!enlace) throw new Error('Sube un archivo o pega un enlace.');
  if (/drive\.google\.com\/drive\/folders/.test(enlace)) tipo = 'Carpeta';
  const id = 'R-' + Utilities.formatDate(new Date(), 'America/Caracas', 'yyMMdd-HHmmss');
  conBloqueo_(function () { hojaRecursos_().appendRow([id, d.seccion, String(d.titulo).trim(), String(d.descripcion || '').trim(), tipo, enlace, ver, yo.nombre || yo.correo, new Date()]); });
  return listarRecursos(token);
}

function borrarRecurso(token, id) {
  soloDireccion_(sesion_(token));
  conBloqueo_(function () {
    const h = hojaRecursos_(), n = h.getLastRow() - 1;
    const ids = n > 0 ? h.getRange(2, 1, n, 1).getValues() : [];
    for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) { h.deleteRow(i + 2); return; }
    throw new Error('No encontré el recurso.');
  });
  return listarRecursos(token);
}

/** Ejecutar una vez: crea la carpeta 09 y carga los recursos de arranque. */
function prepararRecursos() {
  const cfg = hoja_('Config');
  const filas = cfg.getRange(2, 1, 40, 2).getValues();
  let id09 = (filas.filter(function (f) { return f[0] === '09 Archivos de tareas'; })[0] || [])[1];
  if (!id09) {
    const madre = DriveApp.getFolderById((filas.filter(function (f) { return f[0] === 'Carpeta Glifos'; })[0] || [])[1]);
    const it = madre.getFoldersByName('09 Archivos de tareas');
    const c = it.hasNext() ? it.next() : madre.createFolder('09 Archivos de tareas');
    id09 = c.getId();
    cfg.appendRow(['09 Archivos de tareas', id09]);
  }
  const h = hojaRecursos_();
  if (h.getLastRow() > 1) return 'Ya había recursos cargados.';
  const g = 'https://glifosproduccion.github.io/glifos.app/docs/marca/';
  const carpeta = function (k) { const f = filas.filter(function (x) { return x[0] === k; })[0]; return f ? 'https://drive.google.com/drive/folders/' + f[1] : ''; };
  const form = 'https://docs.google.com/forms/d/e/1FAIpQLSccW9ObqoPJj44x61tD2B7sAmeDiXDYyOnxPWV7n2vWDj2jqg/viewform';
  const ahora = new Date();
  const base = [
    ['Marca', 'Logo GLYFOS · negro', 'SVG · versión temporal con la Y de YUBIA', 'Enlace', g + 'glyfos-negro.svg', 'Todo el equipo'],
    ['Marca', 'Logo GLYFOS · plata', 'SVG · para fondos oscuros', 'Enlace', g + 'glyfos-plata.svg', 'Todo el equipo'],
    ['Marca', 'Fondo de líneas · naranja sobre plata', 'JPG', 'Enlace', g + 'patron-naranja.jpg', 'Todo el equipo'],
    ['Marca', 'Fondo de líneas · negro sobre naranja', 'JPG', 'Enlace', g + 'patron-negro.jpg', 'Todo el equipo'],
    ['Artistas', 'Formulario · Perfil de artista', 'Para mandar con la carta · las respuestas llegan a Artistas', 'Enlace', form, 'Artistas'],
    ['Artistas', 'Carpeta 06 Artistas', 'Cartas, fotos y perfiles', 'Carpeta', carpeta('06 Artistas'), 'Artistas'],
    ['Datos del festival', 'Carpeta 08 Plantillas', 'Documentos base del festival', 'Carpeta', carpeta('08 Plantillas'), 'Directivos de área'],
    ['Datos del festival', 'Carpeta 09 Archivos de tareas', 'Lo que se sube en cada tarea', 'Carpeta', 'https://drive.google.com/drive/folders/' + id09, 'Solo Dirección']
  ];
  base.forEach(function (b, i) { h.appendRow(['R-INI-' + (i + 1), b[0], b[1], b[2], b[3], b[4], b[5], 'Isis', ahora]); });
  return 'Listo';
}

/* ───── Reportes en PDF ───── */

function generarReporte(token, tipo, f) {
  const yo = sesion_(token);
  if (!puedeOrganizar_(yo)) throw new Error('Los reportes son para Dirección y directivos de área.');
  f = f || {};
  const area = yo.nivel === NIVEL_DIRECCION ? (f.area || '') : yo.area;
  const zona = f.zona || '';
  const hoy = new Date(), hoyIso = Utilities.formatDate(hoy, 'America/Caracas', 'yyyy-MM-dd');
  const e = function (s) { return String(s == null ? '' : s).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); };
  const fmt = function (iso) { if (!iso) return '—'; const p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; };
  const th = 'style="text-align:left;border-bottom:1px solid #000;padding:4px 6px;font-size:8pt"';
  const td = 'style="text-align:left;border-bottom:1px solid #ccc;padding:4px 6px;vertical-align:top"';
  const tdr = 'style="text-align:right;border-bottom:1px solid #ccc;padding:4px 6px"';
  const h2 = function (t) { return '<h2 style="font-size:10pt;letter-spacing:1px;text-transform:uppercase;border-bottom:2px solid #000;padding-bottom:3px;margin:20px 0 6px">' + t + '</h2>'; };
  const tabla = function (cab, filas) { return '<table style="width:100%;border-collapse:collapse;font-size:8.5pt"><tr>' + cab.map(function (c) { return '<th ' + th + '>' + c + '</th>'; }).join('') + '</tr>' + filas.join('') + '</table>'; };
  let tareas = leerTareas_();
  if (area) tareas = tareas.filter(function (t) { return t.area === area; });
  if (zona) tareas = tareas.filter(function (t) { return t.zona === zona; });
  const atrasada = function (t) { return t.estado !== 'Lista' && t.fecha && t.fecha < hoyIso; };
  const M = listarMuros(token).muros.filter(function (m) { return !zona || m.zona === zona; });
  const etapas = ETAPAS_MURO;
  const dias = Math.max(0, Math.ceil((new Date('2027-03-05T00:00:00') - hoy) / 864e5));
  let A = [];
  try { A = listarArtistas(token).artistas; } catch (err) {}
  const titulos = { avance: 'Avance del festival', muros: 'Muro por muro', artistas: 'Artistas', tareas: 'Tareas por área' };
  if (!titulos[tipo]) throw new Error('Reporte no válido.');
  let html = '<html><head><meta charset="utf-8"></head><body style="font-family:Arial,sans-serif;font-size:9.5pt;color:#000;margin:30px">' +
    '<div style="border-top:8px solid #FF4800;padding-top:10px"><table style="width:100%"><tr><td style="font-size:24pt;font-weight:bold;letter-spacing:2px">GLYFOS</td>' +
    '<td style="text-align:right;font-size:9pt">REPORTE · ' + e(titulos[tipo].toUpperCase()) + '<br>AL ' + fmt(hoyIso) + '</td></tr></table></div>' +
    '<h1 style="font-size:20pt;margin:14px 0 2px">' + e(titulos[tipo]) + '</h1>' +
    '<div style="color:#555">Festival de Graffiti y Muralismo · Caracas, 5 al 7 de marzo de 2027 · ' + (area ? 'Área: ' + e(area) : 'Todas las áreas') + (zona ? ' · ' + e(zona) : '') + '</div>';
  const kpis = function (k) { return '<table style="width:100%;border-collapse:collapse;border:1.5px solid #000;margin-top:12px"><tr>' + k.map(function (x) { return '<td style="border-left:1.5px solid #000;padding:8px 10px"><div style="font-size:7.5pt">' + x[0].toUpperCase() + '</div><div style="font-size:15pt;font-weight:bold">' + x[1] + '</div></td>'; }).join('') + '</tr></table>'; };
  if (tipo === 'avance') {
    const listos = M.filter(function (m) { return m.etapa >= 2; }).length;
    html += kpis([['Faltan', dias + ' días'], ['Muros listos para pintar', listos + ' de ' + M.length], ['Tareas listas', tareas.filter(function (t) { return t.estado === 'Lista'; }).length + ' de ' + tareas.length], ['Atrasadas', tareas.filter(atrasada).length]]);
    html += h2('Muros por etapa') + tabla(['Etapa', 'Muros'], etapas.map(function (et, i) { const l = M.filter(function (m) { return m.etapa === i; }); return '<tr><td ' + td + '><b>' + e(et) + '</b></td><td ' + td + '>' + (l.length ? l.map(function (m) { return e(m.artista || m.id); }).join(', ') : '—') + '</td></tr>'; }));
    const areas = {};
    tareas.forEach(function (t) { const a = areas[t.area] = areas[t.area] || { total: 0, listas: 0, atrasadas: 0, sinResp: 0 }; a.total++; if (t.estado === 'Lista') a.listas++; if (atrasada(t)) a.atrasadas++; if (!t.responsable) a.sinResp++; });
    html += h2('Tareas por área') + tabla(['Área', 'Total', 'Listas', 'Atrasadas', 'Sin responsable'], Object.keys(areas).sort().map(function (k) { const a = areas[k]; return '<tr><td ' + td + '><b>' + e(k) + '</b></td><td ' + tdr + '>' + a.total + '</td><td ' + tdr + '>' + a.listas + '</td><td ' + tdr + '>' + a.atrasadas + '</td><td ' + tdr + '>' + a.sinResp + '</td></tr>'; }));
    if (A.length) {
      const resp = function (a) { return a.perfil && a.perfil.interes; };
      html += h2('Artistas') + kpis([['Artistas', A.length], ['Dijeron sí', A.filter(function (a) { return resp(a) === 'Sí'; }).length], ['Dijeron no', A.filter(function (a) { return resp(a) === 'No'; }).length], ['Cartas exportadas o enviadas', A.filter(function (a) { return a.carta !== 'Pendiente'; }).length]]);
    }
    const prox = tareas.filter(function (t) { return t.estado !== 'Lista' && t.fecha; }).sort(function (a, b) { return a.fecha < b.fecha ? -1 : 1; }).slice(0, 15);
    html += h2('Lo que vence primero') + (prox.length ? tabla(['Fecha', 'Tarea', 'Área', 'Responsable', 'Estado'], prox.map(function (t) { return '<tr><td ' + td + '>' + fmt(t.fecha) + (atrasada(t) ? ' <b style="color:#B3261E">atrasada</b>' : '') + '</td><td ' + td + '>' + e(t.tarea) + '</td><td ' + td + '>' + e(t.area) + '</td><td ' + td + '>' + e(t.responsable || 'Sin responsable') + '</td><td ' + td + '>' + e(t.estado) + '</td></tr>'; })) : '<p style="color:#555">No hay tareas con fecha.</p>');
  }
  if (tipo === 'muros') {
    M.forEach(function (m, i) {
      const ts = m.tareas.filter(function (t) { return !area || t.area === area; });
      html += '<div style="' + (i ? 'page-break-before:always;' : '') + 'margin-top:16px">' + h2(e(m.id) + ' · ' + e(m.artista || 'Artista por definir')) +
        '<p><b>Tipo:</b> ' + e(m.tipo) + ' · <b>Zona:</b> ' + e(m.zona || 'Por definir') + ' · <b>Lugar:</b> ' + e(m.lugar || 'Por definir') + ' · <b>Etapa:</b> ' + e(etapas[m.etapa]) + (m.frena ? ' · <b>Lo frena:</b> ' + e(m.frena) : '') + '</p>' +
        (ts.length ? tabla(['Camino', 'Tarea', 'Área', 'Responsable', 'Fecha', 'Estado'], ts.map(function (t) { return '<tr><td ' + td + '>' + (t.camino === 'artistas' ? 'Artista' : 'Lugar') + '</td><td ' + td + '>' + e(t.tarea) + '</td><td ' + td + '>' + e(t.area) + '</td><td ' + td + '>' + e(t.responsable || 'Sin responsable') + '</td><td ' + td + '>' + fmt(t.fecha) + (t.atrasada ? ' <b style="color:#B3261E">atrasada</b>' : '') + '</td><td ' + td + '>' + e(t.estado) + '</td></tr>'; })) : '<p style="color:#555">Sin tareas.</p>') + '</div>';
    });
  }
  if (tipo === 'artistas') {
    if (!A.length) throw new Error('No tienes acceso a la lista de artistas.');
    html += tabla(['Artista', 'Muro', 'Origen', 'Formulario', 'Carta', 'Bio corta', 'Redes'], A.map(function (a) {
      const p = a.perfil || {};
      return '<tr><td ' + td + '><b>' + e(a.nombre) + '</b></td><td ' + td + '>' + e(a.tipo === 'Fachada' ? a.muro : 'Muro compartido') + '</td><td ' + td + '>' + e([a.origen, p.ciudad].filter(String).join(' · ')) + '</td><td ' + td + '>' + e(p.interes ? (p.interes === 'Sí' ? 'Dijo sí' : 'Dijo no') : 'Sin respuesta') + '</td><td ' + td + '>' + e(a.carta) + '</td><td ' + td + '>' + e(p.bioCorta || '—') + '</td><td ' + td + '>' + e(p.redes || '—') + '</td></tr>';
    }));
  }
  if (tipo === 'tareas') {
    const grupos = {};
    tareas.forEach(function (t) { (grupos[t.area] = grupos[t.area] || []).push(t); });
    Object.keys(grupos).sort().forEach(function (k) {
      const l = grupos[k].sort(function (a, b) { const x = atrasada(a) ? 0 : 1, y = atrasada(b) ? 0 : 1; return x - y || ((a.fecha || '9') < (b.fecha || '9') ? -1 : 1); });
      html += h2(e(k) + ' · ' + l.length + ' tareas') + tabla(['Fecha', 'Tarea', 'Zona', 'Responsable', 'Estado'], l.map(function (t) { return '<tr><td ' + td + '>' + fmt(t.fecha) + (atrasada(t) ? ' <b style="color:#B3261E">atrasada</b>' : '') + '</td><td ' + td + '>' + e(t.tarea) + '</td><td ' + td + '>' + e(t.zona) + '</td><td ' + td + '>' + e(t.responsable || 'Sin responsable') + '</td><td ' + td + '>' + e(t.estado) + (t.motivo ? ' · ' + e(t.motivo) : '') + '</td></tr>'; }));
    });
  }
  html += '<p style="color:#555;font-size:8pt;margin-top:24px">GLYFOS © · glyfosfestival@gmail.com · Generado por ' + e(yo.nombre || yo.correo) + ' el ' + fmt(hoyIso) + '</p></body></html>';
  const nombre = 'Reporte ' + titulos[tipo] + (area ? ' · ' + area : '') + ' · ' + Utilities.formatDate(hoy, 'America/Caracas', 'yyyy-MM-dd HHmm') + '.pdf';
  const madre = carpetaDeConfig_('07 Registro');
  const it = madre.getFoldersByName('Reportes');
  const carpeta = it.hasNext() ? it.next() : madre.createFolder('Reportes');
  const pdf = carpeta.createFile(Utilities.newBlob(html, 'text/html', 'x.html').getAs('application/pdf').setName(nombre));
  if (yo.nivel !== NIVEL_DIRECCION) { try { pdf.addViewer(yo.correo); } catch (err) {} }
  return { url: pdf.getUrl(), nombre: nombre };
}

/* ───── Tasas del día ───── */

function hojaTasas_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName('Tasas');
  if (!h) {
    h = ss.insertSheet('Tasas');
    h.getRange(1, 1, 1, 6).setValues([['Fecha', 'Dólar BCV', 'Euro BCV', 'USDT Binance', 'Fuente', 'Corregida por']]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}

function tasasHoy(token) {
  const yo = sesion_(token);
  const h = hojaTasas_(), n = h.getLastRow() - 1;
  const filas = n > 0 ? h.getRange(2, 1, n, 6).getValues().filter(function (f) { return f[0]; }) : [];
  const ultimo = function (col) {
    for (let i = filas.length - 1; i >= 0; i--) if (Number(filas[i][col]) > 0) return { valor: Number(filas[i][col]), fecha: filas[i][0] instanceof Date ? Utilities.formatDate(filas[i][0], 'America/Caracas', 'dd/MM/yyyy') : String(filas[i][0]), fuente: filas[i][4] };
    return null;
  };
  return { bcv: ultimo(1), euro: ultimo(2), usdt: ultimo(3), puedeCorregir: yo.nivel === NIVEL_DIRECCION };
}

function corregirTasas(token, d) {
  const yo = soloDireccion_(sesion_(token));
  const num = function (x) { const v = Number(String(x || '').replace(/\./g, '').replace(',', '.')); return v > 0 ? v : ''; };
  const fila = [new Date(), num(d.bcv), num(d.euro), num(d.usdt), 'Manual', yo.nombre || yo.correo];
  if (!fila[1] && !fila[2] && !fila[3]) throw new Error('Escribe al menos una tasa.');
  hojaTasas_().appendRow(fila);
  return tasasHoy(token);
}

/** Lo corre el activador cada mañana. */
function actualizarTasas() {
  let bcv = '', euro = '', usdt = '';
  try {
    const html = UrlFetchApp.fetch('https://www.bcv.org.ve/', { validateHttpsCertificates: false, muteHttpExceptions: true }).getContentText();
    const leer = function (id) { const m = html.match(new RegExp('id="' + id + '"[\\s\\S]*?<strong>\\s*([\\d.,]+)\\s*</strong>')); return m ? Number(m[1].replace(/\./g, '').replace(',', '.')) : ''; };
    bcv = leer('dolar'); euro = leer('euro');
  } catch (e) { console.warn('BCV: ' + e.message); }
  try {
    const r = UrlFetchApp.fetch('https://p2p.binance.com/bapi/c2c/v2/friendly/c2c/adv/search', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ asset: 'USDT', fiat: 'VES', tradeType: 'BUY', page: 1, rows: 10, payTypes: [], publisherType: null })
    });
    const precios = (JSON.parse(r.getContentText()).data || []).map(function (x) { return Number(x.adv.price); }).filter(function (x) { return x > 0; });
    if (precios.length) usdt = Math.round(precios.reduce(function (a, b) { return a + b; }, 0) / precios.length * 100) / 100;
  } catch (e) { console.warn('Binance: ' + e.message); }
  if (bcv || euro || usdt) hojaTasas_().appendRow([new Date(), bcv, euro, usdt, 'Automática', '']);
  return [bcv, euro, usdt].join(' · ');
}

/** Ejecutar una vez: activador diario a las 8 a. m. y primera carga. */
function crearActivadorTasas() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'actualizarTasas') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('actualizarTasas').timeBased().everyDays(1).atHour(8).inTimezone('America/Caracas').create();
  const h = hojaTasas_();
  if (h.getLastRow() < 2) h.appendRow([new Date('2026-12-23T12:00:00'), 1092.31, '', '', 'Desembolso 1', 'Isis']);
  return actualizarTasas();
}

/* ───── Gastos directos ───── */
try { API_PUBLICA.push('registrarGasto'); } catch (e) {}

function registrarGasto(token, d, archivo) {
  const yo = soloDireccion_(sesion_(token));
  const monto = Math.round(Number(d.monto) * 100) / 100;
  if (!String(d.concepto || '').trim()) throw new Error('Escribe qué se pagó.');
  if (!(monto > 0)) throw new Error('El monto debe ser mayor que cero.');
  if (FORMAS_DE_PAGO.indexOf(d.forma) < 0) throw new Error('Elige la forma de pago.');
  const tasa = Number(d.tasa);
  if (!(tasa > 0)) throw new Error('Escribe la tasa del día.');
  let nombre = '', carpeta = 'Gastos directos';
  if (d.origen === 'NUEVO') {
    const cat = String(d.categoria || '');
    if (!cat || !mapaCategorias_()[cat] || cat === 'Por repartir') throw new Error('Elige en qué categoría encaja el gasto.');
    const pr = leerPartidas_().filter(function (p) { return p.categoria === 'Por repartir'; })[0];
    if (pr && monto > pr.presupuesto + 0.001) throw new Error('Sin asignar solo tiene ' + pr.presupuesto + ' USD.');
    const item = String(d.concepto).trim();
    conBloqueo_(function () {
      const hz = hoja_('Zonas');
      const c = hz.getRange(17, 3, 184, 1).getValues();
      let ult = 16; for (let i = 0; i < c.length; i++) if (c[i][0] !== '') ult = 17 + i;
      const fila = ult + 1;
      hz.getRange(fila, 1, 1, 8).setValues([['Central', 'Operación', item, 1, 'unidad', '', monto, 'Por unidad']]);
      hz.getRange(fila, 10, 1, 3).setValues([['Confirmado', monto, new Date()]]);
      hz.getRange(fila, 14, 1, 2).setValues([['Creado al registrar un gasto (sale de Sin asignar)', cat]]);
    });
    SpreadsheetApp.flush();
    nombre = 'Central · ' + item; carpeta = cat;
    registrarMovimiento_(yo, 'Sin asignar', cat + ' · ' + item + ' (nuevo)', monto, 'Gasto nuevo fuera del presupuesto');
  } else if (String(d.origen).charAt(0) === 'Z') {
    const f = hoja_('Zonas').getRange(Number(String(d.origen).slice(1)), 1, 1, 15).getValues()[0];
    if (!f[2]) throw new Error('No encontré el ítem.');
    nombre = f[0] + ' · ' + f[2]; carpeta = f[14] || carpeta;
  } else {
    const p = leerPartidas_().filter(function (x) { return x.id === d.origen; })[0];
    if (!p || !p.nombre) throw new Error('Elige de dónde sale el gasto.');
    nombre = p.nombre; carpeta = p.categoria || carpeta;
  }
  const fecha = d.fecha ? new Date(d.fecha + 'T12:00:00') : new Date();
  const egr = siguienteEgreso_();
  const enlace = tieneArchivos_(archivo) ? guardarEgreso_(archivo, egr, fecha, String(d.concepto).trim(), carpeta) : '';
  conBloqueo_(function () {
    const pagos = hoja_('Pagos');
    const fila = primeraFilaLibrePagos_(pagos);
    pagos.getRange(fila, 1, 1, 2).setValues([[fecha, nombre]]);
    pagos.getRange(fila, 4, 1, 4).setValues([['Salida', monto, d.forma, tasa]]);
    pagos.getRange(fila, 9, 1, 3).setValues([[yo.correo, enlace, 'Gasto directo · ' + String(d.concepto).trim() + (d.nota ? ' · ' + String(d.nota).trim() : '')]]);
    if (Number(d.comision) > 0) pagos.getRange(fila, 14).setValue(Number(d.comision));
    pagos.getRange(fila, 15).setValue('EGR ' + egr);
    if (d.cotizacion) {
      const c = leerCotizaciones_().filter(function (x) { return x.id === d.cotizacion; })[0];
      if (c) { hoja_('Cotizaciones').getRange(c.fila, 7).setValue('Pagada'); hoja_('Cotizaciones').getRange(c.fila, 11).setValue('EGR ' + egr); }
    }
  });
  return pagosResumen(token);
}

/** Grupo y categoría de cada "nombre en lista" (partidas y zonas), para los egresos. */
function mapaNombres_() {
  const m = {};
  leerPartidas_().forEach(function (p) { if (p.nombre) m[p.nombre] = { grupo: p.grupo, categoria: p.categoria }; });
  const cat = mapaCategorias_();
  const hz = hoja_('Zonas'), nz = Math.max(0, hz.getLastRow() - 16);
  if (nz) hz.getRange(17, 1, nz, 15).getValues().forEach(function (f) {
    if (f[2] && f[14]) m[f[0] + ' · ' + f[2]] = { grupo: (cat[f[14]] || {}).grupo || '', categoria: f[14] };
  });
  return m;
}

/** Correlativo interno de egresos: EGR 1, EGR 2… (columna O de Pagos). */
function siguienteEgreso_() {
  const h = hoja_('Pagos'), ult = h.getLastRow();
  if (!h.getRange(9, 15).getValue()) h.getRange(9, 15).setValue('N.º de egreso');
  if (ult < 10) return 1;
  const v = h.getRange(10, 4, ult - 9, 12).getValues();
  let max = 0, salidas = 0;
  v.forEach(function (f) { if (f[0] === 'Salida') salidas++; const m = String(f[11] || '').match(/EGR\s*(\d+)/); if (m) max = Math.max(max, Number(m[1])); });
  return Math.max(max, salidas) + 1;
}

/** Guarda el comprobante como "EGR 1_28/12/26_Nombre del egreso_Categoría". */
function guardarEgreso_(archivo, n, fecha, nombre, categoria) {
  if (Array.isArray(archivo)) {
    const xs = archivo.filter(function (a) { return a && a.base64; });
    if (xs.length === 1) return guardarUnEgreso_(xs[0], n, fecha, nombre, categoria, '');
    return xs.map(function (a, i) { return guardarUnEgreso_(a, n, fecha, nombre, categoria, ' (' + (i + 1) + ' de ' + xs.length + ')'); }).join('\n');
  }
  return guardarUnEgreso_(archivo, n, fecha, nombre, categoria, '');
}
function tieneArchivos_(a) { return Array.isArray(a) ? a.some(function (x) { return x && x.base64; }) : !!(a && a.base64); }
function enlacesHtml_(texto, e, vacio) {
  const us = String(texto || '').split(/\s+/).filter(String);
  return us.length ? us.map(function (u, i) { return '<a href="' + e(u) + '">Ver' + (us.length > 1 ? ' ' + (i + 1) : '') + '</a>'; }).join(' ') : vacio;
}
function guardarUnEgreso_(archivo, n, fecha, nombre, categoria, sufijo) {
  const sub = function (padre, nombre) { const it = padre.getFoldersByName(nombre); return it.hasNext() ? it.next() : padre.createFolder(nombre); };
  const MESES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
  const mes = Utilities.formatDate(fecha, 'America/Caracas', 'yyyy-MM') + ' ' + MESES[Number(Utilities.formatDate(fecha, 'America/Caracas', 'M')) - 1];
  const carpeta = sub(sub(carpetaDeConfig_('04 Pagos y comprobantes'), 'Egresos'), mes);
  const ext = (String(archivo.name || '').match(/\.[A-Za-z0-9]+$/) || [''])[0];
  const limpio = function (t) { return String(t || '').replace(/[\\:*?"<>|_]+/g, ' ').replace(/\s+/g, ' ').trim(); };
  const base = 'EGR ' + n + '_' + Utilities.formatDate(fecha, 'America/Caracas', 'dd/MM/yy') + '_' + limpio(nombre).slice(0, 60) + '_' + limpio(categoria);
  const blob = Utilities.newBlob(Utilities.base64Decode(archivo.base64), archivo.mime || 'application/octet-stream', base + sufijo + ext);
  return carpeta.createFile(blob).getUrl();
}

/* ───── Reporte de gastos en PDF ───── */
try { API_PUBLICA.push('exportarGastos'); } catch (e) {}

function filtrarEgresos_(lista, f) {
  f = f || {};
  const t = String(f.texto || '').toLowerCase().trim();
  const iso = function (d) { const p = String(d).split('/'); return p.length === 3 ? p[2] + '-' + p[1] + '-' + p[0] : ''; };
  return lista.filter(function (p) {
    const fi = iso(p.fecha);
    if (f.grupo && p.grupo !== f.grupo) return false;
    if (f.mes && fi.slice(0, 7) !== f.mes) return false;
    if (f.desde && fi < f.desde) return false;
    if (f.hasta && fi > f.hasta) return false;
    if (t && [p.egr, p.detalle, p.partida, p.grupo, p.categoria, p.forma, p.tipo].join(' ').toLowerCase().indexOf(t) < 0) return false;
    return true;
  });
}

function exportarGastos(token, f) {
  const yo = soloDireccion_(sesion_(token));
  const R = pagosResumen(token);
  const lista = filtrarEgresos_(R.historial, f).slice().reverse();
  const e = function (s) { return String(s == null ? '' : s).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); };
  const n = function (v) { return (Number(v) || 0).toLocaleString('es-VE', { maximumFractionDigits: 2 }); };
  const hoy = Utilities.formatDate(new Date(), 'America/Caracas', 'dd/MM/yyyy');
  const total = lista.reduce(function (t, p) { return t + p.monto; }, 0), com = lista.reduce(function (t, p) { return t + p.comision; }, 0);
  const filtros = [f && f.texto ? 'Búsqueda: "' + f.texto + '"' : '', f && f.grupo ? 'Grupo: ' + f.grupo : '', f && f.mes ? 'Mes: ' + f.mes : '',
    f && (f.desde || f.hasta) ? 'Fechas: ' + (f.desde || '…') + ' a ' + (f.hasta || '…') : ''].filter(Boolean).join(' · ') || 'Todos los egresos';
  const th = 'style="text-align:left;border-bottom:1px solid #000;padding:4px 5px;font-size:7.5pt"', thr = 'style="text-align:right;border-bottom:1px solid #000;padding:4px 5px;font-size:7.5pt"';
  const td = 'style="border-bottom:1px solid #ccc;padding:4px 5px;vertical-align:top"', tdr = 'style="text-align:right;border-bottom:1px solid #ccc;padding:4px 5px;vertical-align:top"';
  const html = '<html><head><meta charset="utf-8"></head><body style="font-family:Arial,sans-serif;font-size:8.5pt;color:#000;margin:30px">' +
    '<div style="border-top:8px solid #FF4800;padding-top:10px"><table style="width:100%;border-collapse:collapse"><tr><td style="font-size:26pt;font-weight:bold;letter-spacing:2px">GLYFOS</td>' +
    '<td style="text-align:right;font-size:9pt">REPORTE DE EGRESOS<br>AL ' + hoy + '</td></tr></table></div>' +
    '<h1 style="font-size:20pt;margin:16px 0 2px">Egresos</h1><div style="color:#555">' + e(filtros) + ' · Montos en USD</div>' +
    '<table style="width:100%;border-collapse:collapse;border:1.5px solid #000;margin-top:12px"><tr>' +
    [['Recibido', R.recibido], ['Egresos en el reporte', total], ['Comisiones', com], ['En caja', R.caja]].map(function (k) {
      return '<td style="border-left:1.5px solid #000;padding:8px 10px"><div style="font-size:7pt">' + k[0].toUpperCase() + '</div><div style="font-size:14pt;font-weight:bold">' + n(k[1]) + '</div></td>'; }).join('') + '</tr></table>' +
    (lista.length ? '<table style="width:100%;border-collapse:collapse;margin-top:14px"><tr><th ' + th + '>N.º</th><th ' + th + '>Fecha</th><th ' + th + '>Concepto</th><th ' + th + '>Sale de</th><th ' + th + '>Tipo</th><th ' + thr + '>USD</th><th ' + th + '>Forma</th><th ' + thr + '>Tasa</th><th ' + thr + '>Bs</th><th ' + th + '>Comprobante</th></tr>' +
      lista.map(function (p) {
        return '<tr><td ' + td + '><b>' + e(p.egr) + '</b></td><td ' + td + '>' + e(p.fecha) + '</td><td ' + td + '>' + e(String(p.detalle || '').replace(/^Gasto directo · /, '')) + '</td><td ' + td + '>' + e(p.categoria || p.partida) + (p.grupo ? '<br><span style="color:#555">' + e(p.grupo) + '</span>' : '') + '</td><td ' + td + '>' + e(p.tipo) + '</td><td ' + tdr + '><b>' + n(p.monto) + '</b></td><td ' + td + '>' + e(p.forma) + '</td><td ' + tdr + '>' + (p.tasa ? n(p.tasa) : '') + '</td><td ' + tdr + '>' + (p.bs ? n(p.bs) : '') + '</td><td ' + td + '>' + enlacesHtml_(p.comprobante, e, '—') + '</td></tr>';
      }).join('') + '<tr><td colspan="5" style="padding:6px 5px;border-top:1.5px solid #000"><b>Total</b></td><td style="text-align:right;padding:6px 5px;border-top:1.5px solid #000"><b>' + n(total) + '</b></td><td colspan="4" style="border-top:1.5px solid #000"></td></tr></table>'
      : '<p style="border:1px dashed #999;padding:8px;color:#555;margin-top:14px">No hay egresos con estos filtros.</p>') +
    '<p style="color:#555;font-size:7.5pt;margin-top:20px">GLYFOS © · Generado desde la app de producción por ' + e(yo.nombre || yo.correo) + ' el ' + hoy + '</p></body></html>';
  const nombre = 'Reporte de egresos GLYFOS · ' + Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd HHmm') + '.pdf';
  const madre = carpetaDeConfig_('07 Registro');
  const it = madre.getFoldersByName('Egresos'), carpeta = it.hasNext() ? it.next() : madre.createFolder('Egresos');
  const pdf = carpeta.createFile(Utilities.newBlob(html, 'text/html', 'x.html').getAs('application/pdf').setName(nombre));
  return { url: pdf.getUrl(), nombre: nombre };
}


/* ───── Cotizaciones dentro de cada muro (reservan sin pagar) ───── */
try { API_PUBLICA.push('agregarCotizacion', 'editarCotizacion'); } catch (e) {}
const ESTADOS_COT = ['Por aprobar', 'Aprobada', 'Pagada', 'Rechazada'];

function hojaCotizaciones_() {
  const libro = hoja_('Partidas').getParent();
  let h = libro.getSheetByName('Cotizaciones');
  if (!h) { h = libro.insertSheet('Cotizaciones'); h.getRange(1, 1, 1, 12).setValues([['ID', 'Partida', 'Qué es', 'Proveedor', 'Detalle', 'Monto USD', 'Estado', 'Archivo', 'Fecha', 'Registró', 'N.º de egreso', 'Nota']]); }
  return h;
}

function leerCotizaciones_() {
  const h = hojaCotizaciones_(), n = Math.max(0, h.getLastRow() - 1);
  if (!n) return [];
  return h.getRange(2, 1, n, 12).getValues().map(function (f, i) {
    return { fila: i + 2, id: String(f[0]), partida: String(f[1]), tipo: f[2], proveedor: f[3], detalle: f[4], monto: Number(f[5]) || 0,
             estado: f[6] || 'Por aprobar', archivo: f[7], fecha: f[8] instanceof Date ? Utilities.formatDate(f[8], 'America/Caracas', 'dd/MM/yyyy') : String(f[8] || ''),
             quien: f[9], egreso: f[10], nota: f[11] };
  }).filter(function (c) { return c.id; });
}

function cotizadoPorPartida_() {
  const m = {};
  leerCotizaciones_().forEach(function (c) { if (c.estado !== 'Rechazada') m[c.partida] = (m[c.partida] || 0) + c.monto; });
  return m;
}

function nombreMuro_(p) { return p.categoria === 'Fachadas' ? p.proveedor : (p.concepto || p.categoria); }

function agregarCotizacion(token, d, archivo) {
  const yo = soloDireccion_(sesion_(token));
  const monto = Math.round(Number(d.monto) * 100) / 100;
  const p = leerPartidas_().filter(function (x) { return x.id === d.partida; })[0];
  if (!p) throw new Error('No encontré el muro.');
  if (!String(d.tipo || '').trim()) throw new Error('Elige qué es.');
  if (!String(d.proveedor || '').trim()) throw new Error('Escribe el proveedor.');
  if (!(monto > 0)) throw new Error('El monto debe ser mayor que cero.');
  const libre = p.presupuesto - Math.max(p.comprometido, p.pagado);
  if (monto > libre + 0.001) throw new Error('Al muro solo le quedan ' + libre + ' USD libres. Usa "Mover" para traer dinero de la reserva.');
  let id = '';
  conBloqueo_(function () {
    const h = hojaCotizaciones_(), lista = leerCotizaciones_();
    const n = lista.reduce(function (m, c) { const k = Number(String(c.id).replace(/\D/g, '')) || 0; return Math.max(m, k); }, 0) + 1;
    id = 'COT ' + n;
    let enlace = '';
    if (archivo && archivo.base64) {
      const sub = function (padre, nombre) { const it = padre.getFoldersByName(nombre); return it.hasNext() ? it.next() : padre.createFolder(nombre); };
      const carpeta = sub(sub(carpetaDeConfig_('04 Pagos y comprobantes'), 'Cotizaciones'), nombreMuro_(p));
      const limpio = function (t) { return String(t || '').replace(/[\\:*?"<>|_\/]+/g, ' ').replace(/\s+/g, ' ').trim(); };
      const ext = (String(archivo.name || '').match(/\.[A-Za-z0-9]+$/) || [''])[0];
      const base = id + '_' + limpio(nombreMuro_(p)) + '_' + limpio(d.tipo) + '_' + limpio(d.proveedor);
      enlace = carpeta.createFile(Utilities.newBlob(Utilities.base64Decode(archivo.base64), archivo.mime || 'application/octet-stream', base + ext)).getUrl();
    }
    h.getRange(h.getLastRow() + 1, 1, 1, 12).setValues([[id, p.id, String(d.tipo).trim(), String(d.proveedor).trim(), String(d.detalle || '').trim(), monto,
      'Por aprobar', enlace, new Date(), yo.correo, '', String(d.nota || '').trim()]]);
  });
  SpreadsheetApp.flush();
  return presupuestoDatos(token);
}

function editarCotizacion(token, id, c) {
  soloDireccion_(sesion_(token));
  const x = leerCotizaciones_().filter(function (k) { return k.id === id; })[0];
  if (!x) throw new Error('No encontré la cotización.');
  if (x.estado === 'Pagada') throw new Error('Esta cotización ya está pagada.');
  const estado = c.estado || x.estado;
  if (ESTADOS_COT.indexOf(estado) < 0 || estado === 'Pagada') throw new Error('Estado no válido.');
  const monto = c.monto === undefined || c.monto === '' ? x.monto : Math.round(Number(c.monto) * 100) / 100;
  if (!(monto > 0)) throw new Error('El monto debe ser mayor que cero.');
  const p = leerPartidas_().filter(function (k) { return k.id === x.partida; })[0];
  const antes = x.estado === 'Rechazada' ? 0 : x.monto, despues = estado === 'Rechazada' ? 0 : monto;
  if (p && despues - antes > 0.001) {
    const libre = p.presupuesto - Math.max(p.comprometido, p.pagado);
    if (despues - antes > libre + 0.001) throw new Error('Al muro solo le quedan ' + libre + ' USD libres.');
  }
  const h = hojaCotizaciones_();
  h.getRange(x.fila, 6, 1, 2).setValues([[monto, estado]]);
  if (c.nota !== undefined) h.getRange(x.fila, 12).setValue(String(c.nota || '').trim());
  SpreadsheetApp.flush();
  return presupuestoDatos(token);
}
