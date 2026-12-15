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
    ? 'Este acuerdo se celebra entre tú y ' + ent.nombre + (ent.rif ? ' (RIF ' + ent.rif + ')' : '') +
      (ent.representante ? ', representada por ' + ent.representante : '') + ', en adelante "la producción".'
    : 'Este acuerdo se celebra entre tú y la producción del festival Glifos, en adelante "la producción". Los datos de la entidad legal se agregarán cuando esté constituida.';
  return {
    secciones: [
      { t: 'El trabajo', p: partes + ' Confirma tu participación en Glifos (nombre provisional), festival de arte urbano en Caracas con actividades públicas del 5 al 7 de marzo de 2027 y fases de producción previas. El acuerdo sigue vigente con el nombre definitivo que adopte el festival. Termina al cierre del festival o con la entrega de tu último trabajo, y no implica renovación ni participación en ediciones futuras.' },
      { t: 'Cómo trabajas', p: 'Trabajas de forma independiente, con tus propios medios y criterio. Solo coordinas con la producción los tiempos de trabajo y las normas de seguridad. Este acuerdo no crea relación laboral, sociedad ni exclusividad. Eres responsable de tus obligaciones tributarias.' },
      { t: 'Pagos', p: 'El monto se acuerda en dólares y es el único pago por tu trabajo. Los gastos extra (traslados, materiales, comidas) solo se cubren si la producción los aprueba por escrito antes. Si cobras en bolívares, se usa la tasa Binance del día del pago: el promedio de los cinco primeros anuncios de venta de USDT en Binance P2P, consultado entre las 9:00 y las 10:00 a. m., hora de Caracas. La producción guarda una captura de esa consulta con cada comprobante. Lo pagado en bolívares cancela esa parte del monto, aunque la tasa cambie después.' },
      { t: 'Cuotas', p: 'Cada cuota se paga cuando la producción confirma que el trabajo de esa etapa está entregado. Las fechas son estimadas, porque los pagos dependen de los desembolsos que recibe el proyecto. Una cuota puede adelantarse o retrasarse según la llegada de esos fondos, y la producción te avisará si una fecha cambia. Por cada pago entregas un recibo o factura, y la producción puede retener el siguiente pago mientras falte ese documento.' },
      { t: 'Representación del festival', p: 'No puedes negociar, comprometer pagos ni firmar acuerdos a nombre del festival sin autorización escrita. Tampoco puedes recibir pagos, comisiones ni regalos de proveedores relacionados con tu trabajo, ni usar el nombre, el logo o las redes del festival para fines propios.' },
      { t: 'Seguridad y conducta', p: 'La producción entrega el equipo de seguridad necesario. Lo usas, sobre todo en trabajo en altura, y sigues las normas de producción y de convivencia con las comunidades. Si decides no usarlo o no sigues las instrucciones de seguridad, la responsabilidad por lo que pase es tuya. Avisas por escrito y de inmediato cualquier retraso o impedimento, y no cedes ni subcontratas tu trabajo sin autorización. La violencia, el acoso, la discriminación o el trabajo bajo efectos de alcohol o drogas son motivo para terminar el acuerdo de inmediato, y en ese caso solo se paga el trabajo entregado hasta ese momento.' },
      { t: 'Equipos y materiales', p: 'Los equipos, materiales, credenciales y radios que recibas son del festival y se devuelven al terminar. Si se pierden o dañan por descuido, su costo puede descontarse del pago pendiente.' },
      { t: 'Imagen y material', p: 'Autorizas el uso de tu nombre, imagen y voz en fotos, videos, entrevistas y registros del festival para documentarlo y promocionarlo, sin pago adicional. Si una marca o patrocinante quiere usarlos en su publicidad, se te pedirá permiso antes. El material que produzcas como parte de tu trabajo (registros, fotos, diseños, textos, piezas) queda para el festival. Siempre se reconoce tu autoría, y puedes mostrarlo en tu portafolio con crédito del festival una vez publicado.' },
      { t: 'Garantías', p: 'Garantizas que lo que entregas es original, que no infringe derechos de terceros y que nada te impide aceptar este acuerdo. Respondes por tus declaraciones públicas durante el festival.' },
      { t: 'Confidencialidad', p: 'Durante tu trabajo en Glifos vas a recibir información que todavía no es pública: presupuestos, financiadores, montos, nombres de artistas, ubicación de los muros, fechas, permisos, datos de personas y planes de producción. Esa información es solo para tu trabajo en el festival. No la compartas, no la publiques y no la uses para otros fines. Los datos de artistas, vecinos y proveedores no se guardan ni se comparten al terminar. Nada del festival se publica en redes ni en medios hasta que Comunicaciones lo haya anunciado, y tu participación puedes comunicarla cuando la producción la haya hecho pública. Este compromiso vale hasta el cierre del festival.' },
      { t: 'Al terminar', p: 'Entregas los archivos, accesos y contraseñas del festival que tengas, y dejas de usarlos.' },
      { t: 'Si algo cambia', p: 'El acuerdo puede terminar de mutuo acuerdo, o si una de las partes incumple algo grave y no lo corrige dentro de los cinco días hábiles siguientes al aviso. Si el festival se suspende o cancela por causas ajenas a la producción, se paga el trabajo hecho hasta ese momento, sin otra indemnización. La responsabilidad de la producción frente a ti no supera el monto de este acuerdo.' },
      { t: 'Validez y avisos', p: 'Aceptar este acuerdo en línea tiene el mismo valor que firmarlo. Queda registro de la fecha, la hora, el correo y el documento con que se aceptó. Las comunicaciones de este acuerdo se hacen al correo con que lo confirmaste.' }
    ],
    cierre: 'Al aceptar confirmas que los datos son correctos y que estás de acuerdo con estas condiciones.'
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
  const url = ScriptApp.getService().getUrl();
  return leerAcuerdos_().reverse().map(function (a) {
    a.enlace = a.estado === 'Enviado' ? url + '?acuerdo=' + a.clave : '';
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
  if (!d.fecha2 || !d.fecha3) throw new Error('Pon las fechas de la cuota 2 y la cuota 3.');
  if (d.fecha3 < d.fecha2) throw new Error('La cuota 3 no puede ir antes que la cuota 2.');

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

  // Fechas propuestas de las cuotas 2 y 3, guardadas hasta que la persona confirme.
  PropertiesService.getScriptProperties().setProperty('fechas_' + id, JSON.stringify([d.fecha2, d.fecha3]));

  enviarAcuerdo_(id);
  return { ok: true, id: id, enlace: ScriptApp.getService().getUrl() + '?acuerdo=' + clave, creadoPor: yo.correo };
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
  const enlace = ScriptApp.getService().getUrl() + '?acuerdo=' + a.clave;
  MailApp.sendEmail({
    to: a.correo,
    subject: 'Glifos · Tu acuerdo de pago',
    name: 'Glifos · Producción',
    body: 'Hola, ' + a.nombre + '.\n\n' +
      'Te enviamos el acuerdo de pago por tu participación en Glifos como ' + a.cargo + ', por ' + a.monto + ' USD en tres cuotas.\n\n' +
      'Revísalo y confírmalo aquí:\n' + enlace + '\n\n' +
      'Al confirmarlo tendrás acceso a la plataforma de producción con este correo.\n\nGlifos · Producción'
  });
}

/* ───────────── Página pública del acuerdo ───────────── */

/** Lo que ve la persona al abrir su enlace. */
function datosAcuerdoPublico_(clave) {
  const a = acuerdoPorClave_(clave);
  if (!a) return { error: 'Este enlace no es válido. Escribe a la producción para que te envíen uno nuevo.' };
  if (a.estado === 'Anulado') return { error: 'Este acuerdo fue anulado. Escribe a la producción.' };
  const fechas = fechasAcuerdo_(a);
  return {
    estado: a.estado, nombre: a.nombre, correo: a.correo, cargo: a.cargo, area: a.area, monto: a.monto,
    alcance: a.alcance, id: a.id,
    cuotas: CUOTAS.map(function (c, i) {
      return { n: c.n, pct: Math.round(c.pct * 100), monto: montoCuota_(a.monto, i), cuando: c.cuando, fecha: fechas[i] || '' };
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
  const fechas = fechasAcuerdo_(a);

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
    cuotas: CUOTAS.map(function (c, i) {
      return { n: c.n, pct: Math.round(c.pct * 100), monto: montoCuota_(a.monto, i), cuando: c.cuando,
               fecha: i === 0 ? Utilities.formatDate(ahora, 'America/Caracas', 'dd/MM/yyyy') : formatoFecha_(fechas[i]) };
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
    CUOTAS.forEach(function (c, i) {
      const idS = 'S-' + a.id.slice(2) + '-' + c.n;
      const fechaPago = i === 0 ? ahora : new Date(fechas[i] + 'T12:00:00');
      const s = new Array(COLS_SOLICITUD).fill('');
      s[S.ID - 1] = idS; s[S.FECHA - 1] = ahora; s[S.CORREO - 1] = a.correo; s[S.AREA - 1] = a.area;
      s[S.CATEGORIA - 1] = categoria; s[S.ZONA - 1] = a.zona; s[S.ITEM - 1] = a.partida;
      s[S.DESCRIPCION - 1] = 'Cuota ' + c.n + ' de 3 (' + Math.round(c.pct * 100) + '%) · ' + a.cargo + ' · Acuerdo ' + a.id;
      s[S.PROVEEDOR - 1] = a.nombre; s[S.MONTO - 1] = montoCuota_(a.monto, i); s[S.NECESARIO - 1] = fechaPago;
      s[S.FACTURA - 1] = cotizacion; s[S.ESTADO - 1] = i === 0 ? 'Aprobada' : 'Programada';
      s[S.APROBO - 1] = 'Acuerdo ' + a.id; s[S.FECHA_APROB - 1] = ahora;
      s[S.TIPO - 1] = TIPO_CUOTA; s[S.METODO - 1] = d.metodo; s[S.DATOS_PAGO - 1] = datos.datosPago;
      sol.appendRow(s);
      cuo.appendRow([a.id, c.n, c.pct, fechaPago, montoCuota_(a.monto, i), idS, 'Pendiente', '']);
    });

    darAcceso_(a, carpeta.getUrl());
  });
  PropertiesService.getScriptProperties().deleteProperty('fechas_' + a.id);

  const app = ScriptApp.getService().getUrl();
  MailApp.sendEmail({
    to: a.correo, name: 'Glifos · Producción',
    subject: 'Glifos · Acuerdo confirmado',
    body: 'Hola, ' + a.nombre + '.\n\nTu acuerdo de pago quedó confirmado. Te adjuntamos una copia.\n\n' +
      'Ya puedes entrar a la plataforma de producción con este correo:\n' + app + '\n\nGlifos · Producción',
    attachments: [pdf.getBlob()]
  });
  avisar_(correosDireccion_(), 'Glifos · ' + a.nombre + ' confirmó su acuerdo',
    a.nombre + ' (' + a.cargo + ') confirmó el acuerdo ' + a.id + ' por ' + a.monto + ' USD.\n' +
    'La cuota 1 (' + montoCuota_(a.monto, 0) + ' USD) ya está en Pagar.\nPDF: ' + pdf.getUrl());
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
  const filas = n ? h.getRange(2, 1, n, 9).getValues() : [];
  for (let i = 0; i < filas.length; i++) {
    if (normalizar_(filas[i][2]) === a.correo) {
      const f = filas[i];
      h.getRange(i + 2, 1, 1, 9).setValues([[f[0] || siguienteIdPersona_(filas), f[1] || a.nombre, f[2], f[3],
        f[4] || a.area, f[5] || a.zona, f[6] && f[6] !== 'Sin acceso' ? f[6] : a.nivel, 'Activo', f[8] || carpeta]]);
      return;
    }
  }
  // Primera fila sin correo (la pestaña tiene listas desplegables ya puestas)
  let libre = filas.findIndex(function (f) { return !f[2]; });
  const fila = libre >= 0 ? libre + 2 : n + 2;
  h.getRange(fila, 1, 1, 9).setValues([[siguienteIdPersona_(filas), a.nombre, a.correo, '', a.area, a.zona, a.nivel, 'Activo', carpeta]]);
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
    'h1{font-size:20pt;margin:0 0 4px}h2{font-size:12pt;margin:22px 0 6px;color:#0F6E74}' +
    'table{border-collapse:collapse;width:100%}td,th{border:1px solid #D6CFC5;padding:6px 8px;text-align:left;font-size:10pt}' +
    '.sub{color:#6F6A64;font-size:10pt}</style></head><body>' +
    '<h1>Acuerdo de pago · Glifos</h1><div class="sub">' + e(d.id) + ' · Confirmado el ' + e(d.fecha) + '</div>' +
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
