/**
 * Glifos · Configuración inicial
 * Se ejecuta UNA vez desde la hoja de Operación, con la cuenta del proyecto.
 * Crea las carpetas en Drive, mueve esta hoja a 02 Operación,
 * guarda los enlaces en la pestaña Config y agrega las pestañas que necesita la app.
 * Se puede volver a ejecutar: no duplica carpetas ni pestañas que ya existen.
 */

const SUBCARPETAS = [
  '01 Dirección',
  '02 Operación',
  '03 Acuerdos de pago',
  '04 Pagos y comprobantes',
  '05 Zonas',
  '06 Artistas',
  '07 Registro',
  '08 Plantillas'
];

const PESTANAS = {
  'Personas': ['ID', 'Nombre', 'Correo', 'Teléfono', 'Área', 'Zona', 'Nivel de acceso', 'Estado', 'Carpeta'],
  'Acuerdos': ['ID', 'Nombre', 'Correo', 'Área', 'Zona', 'Nivel de acceso', 'Cargo o servicio', 'Partida',
               'Monto total USD', 'Qué incluye el trabajo', 'Método de pago', 'Datos de pago', 'Cotización (enlace)',
               'Estado', 'Enviado el', 'Confirmado el', 'PDF (enlace)', 'Clave'],
  'Cuotas': ['ID del acuerdo', 'N.º', 'Porcentaje', 'Fecha', 'Monto USD', 'Solicitud', 'Estado', 'Comprobante (enlace)'],
  'Documentos': ['Correo de la persona', 'Tipo de documento', 'Número', 'Registrado el'],
  'Solicitudes': ['ID', 'Fecha', 'Correo de quien pide', 'Área', 'Categoría', 'Zona', 'Ítem', 'Descripción',
                  'A quién se le paga', 'Monto USD', 'Pagar antes del', 'Factura (enlace)', 'Estado', 'Aprobó',
                  'Fecha de aprobación', 'Nota', 'Tipo', 'Método de pago', 'Datos de pago'],
  'Tareas': ['ID', 'Origen', 'Código del modelo', 'Zona', 'Etapa', 'Nivel', 'Tarea', 'Área',
             'Correo del responsable', 'Fecha límite', 'Depende de', 'Estado', 'Motivo de bloqueo',
             'Evidencia (enlace)', 'Actualizada el']
};

function configurarGlifos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Carpetas
  const raiz = obtenerOCrearCarpeta_(DriveApp.getRootFolder(), 'Glifos');
  const carpetas = {};
  SUBCARPETAS.forEach(function (nombre) {
    carpetas[nombre] = obtenerOCrearCarpeta_(raiz, nombre);
  });

  // 2. Mover esta hoja a 02 Operación
  DriveApp.getFileById(ss.getId()).moveTo(carpetas['02 Operación']);

  // 3. Pestaña Config con los enlaces de cada carpeta
  const config = obtenerOCrearPestana_(ss, 'Config', ['Clave', 'Valor', 'Enlace']);
  const filas = [['Carpeta Glifos', raiz.getId(), raiz.getUrl()]];
  SUBCARPETAS.forEach(function (nombre) {
    filas.push([nombre, carpetas[nombre].getId(), carpetas[nombre].getUrl()]);
  });
  config.getRange(2, 1, config.getMaxRows() - 1, 3).clearContent();
  config.getRange(2, 1, filas.length, 3).setValues(filas);
  config.autoResizeColumns(1, 3);

  // 4. Pestañas de la app (no toca las que ya existen)
  Object.keys(PESTANAS).forEach(function (nombre) {
    obtenerOCrearPestana_(ss, nombre, PESTANAS[nombre]);
  });

  // 5. Formulario del perfil de artista (se crea una sola vez)
  const form = crearFormularioArtistas_(ss, carpetas['06 Artistas']);
  const ultima = config.getLastRow();
  config.getRange(ultima + 1, 1, 2, 3).setValues([
    ['Formulario de artistas · enlace para enviar', form.getId(), form.getPublishedUrl()],
    ['Formulario de artistas · enlace para editar', form.getId(), form.getEditUrl()]
  ]);
  activarAvisoDePerfiles_(ss);

  // 6. Documentos de identidad: solo la cuenta dueña puede editar
  protegerSoloDueno_(ss.getSheetByName('Documentos'), 'Documentos de identidad: solo Dirección');
  protegerSoloDueno_(config, 'Configuración: no editar');

  ss.toast('Carpetas creadas, hoja movida a 02 Operación y pestañas agregadas. Revisa la pestaña Config.', 'Glifos', 10);
  Logger.log('Listo. Carpeta Glifos: ' + raiz.getUrl());
}

/**
 * Crea el formulario "Glifos · Perfil de artista", lo guarda en 06 Artistas
 * y manda sus respuestas a la pestaña "Perfiles de artista".
 * La pregunta de subir fotos se agrega a mano: Google no deja crearla desde un script.
 */
function crearFormularioArtistas_(ss, carpetaArtistas) {
  const props = PropertiesService.getScriptProperties();
  const idGuardado = props.getProperty('FORM_ARTISTAS_ID');
  if (idGuardado) {
    try { return FormApp.openById(idGuardado); } catch (err) { /* se borró: se crea de nuevo */ }
  }

  const form = FormApp.create('Glifos · Perfil de artista');
  form.setDescription('Con esto preparamos las publicaciones y la información para prensa. Toma unos 5 minutos.');
  form.addTextItem().setTitle('Nombre artístico').setRequired(true);
  form.addTextItem().setTitle('Correo').setRequired(true);
  form.addTextItem().setTitle('Ciudad y país donde vives').setRequired(true);
  form.addParagraphTextItem().setTitle('Biografía corta')
    .setHelpText('Hasta 60 palabras. Es el texto que usamos en redes y prensa.').setRequired(true);
  form.addParagraphTextItem().setTitle('Biografía larga (opcional)');
  form.addTextItem().setTitle('Instagram').setHelpText('Ejemplo: @usuario');
  form.addTextItem().setTitle('Otra red social').setHelpText('Red y usuario');
  form.addTextItem().setTitle('Página web');
  form.addTextItem().setTitle('Contacto para prensa (si es otra persona)').setHelpText('Nombre y correo');
  form.addCheckboxItem().setTitle('Autorización de uso')
    .setChoiceValues(['Autorizo el uso de estas fotos y textos en prensa, redes e impresos de Glifos.'])
    .setRequired(true);

  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  DriveApp.getFileById(form.getId()).moveTo(carpetaArtistas);
  props.setProperty('FORM_ARTISTAS_ID', form.getId());

  // Renombrar la pestaña de respuestas
  SpreadsheetApp.flush();
  ss.getSheets().forEach(function (hoja) {
    const url = hoja.getFormUrl();
    if (!url) return;
    try {
      if (FormApp.openByUrl(url).getId() === form.getId()) hoja.setName('Perfiles de artista');
    } catch (err) { /* otra pestaña de formulario */ }
  });
  return form;
}

/** Activa el aviso que corre cada vez que un artista envía su perfil (sin duplicarlo). */
function activarAvisoDePerfiles_(ss) {
  const yaExiste = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'alRecibirPerfil';
  });
  if (!yaExiste) ScriptApp.newTrigger('alRecibirPerfil').forSpreadsheet(ss).onFormSubmit().create();
}

/** Cuando llega un perfil: crea la carpeta del artista y avisa al área de Artistas. */
function alRecibirPerfil(e) {
  const r = e.namedValues || {};
  const valor = function (campo) { return ((r[campo] || [''])[0] || '').toString().trim(); };
  const nombre = valor('Nombre artístico') || 'Sin nombre';

  const carpeta = crearCarpetaEn('06 Artistas', nombre);

  const faltan = [];
  if (!valor('Biografía larga (opcional)')) faltan.push('biografía larga');
  if (!valor('Instagram') && !valor('Otra red social')) faltan.push('redes sociales');
  if (!valor('Página web')) faltan.push('página web');

  const destinatarios = correosDeArea_('Artistas');
  if (destinatarios.length === 0) return;
  const cuerpo = 'Llegó el perfil de ' + nombre + '.\n\n' +
    (faltan.length ? 'Falta: ' + faltan.join(', ') + '.\n' : 'El perfil está completo.\n') +
    'Revisa que haya subido fotos y muévelas a su carpeta:\n' + carpeta.getUrl();
  MailApp.sendEmail(destinatarios.join(','), 'Glifos · Perfil de artista: ' + nombre, cuerpo);
}

/** Correos de los directores de un área, según la pestaña Personas. */
function correosDeArea_(area) {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Personas');
  if (!hoja || hoja.getLastRow() < 2) return [];
  const datos = hoja.getRange(2, 1, hoja.getLastRow() - 1, 7).getValues();
  return datos
    .filter(function (f) { return f[4] === area && f[6] === 'Director de área' && f[2]; })
    .map(function (f) { return f[2]; });
}

/** Para usar después desde las automatizaciones: crea la carpeta de una persona, zona o artista. */
function crearCarpetaEn(nombreSubcarpeta, nombreNueva) {
  const raiz = obtenerOCrearCarpeta_(DriveApp.getRootFolder(), 'Glifos');
  const madre = obtenerOCrearCarpeta_(raiz, nombreSubcarpeta);
  return obtenerOCrearCarpeta_(madre, nombreNueva);
}

function obtenerOCrearCarpeta_(madre, nombre) {
  const existentes = madre.getFoldersByName(nombre);
  return existentes.hasNext() ? existentes.next() : madre.createFolder(nombre);
}

function obtenerOCrearPestana_(ss, nombre, encabezados) {
  let hoja = ss.getSheetByName(nombre);
  if (!hoja) {
    hoja = ss.insertSheet(nombre);
    hoja.getRange(1, 1, 1, encabezados.length)
      .setValues([encabezados])
      .setFontWeight('bold')
      .setBackground('#0F6E74')
      .setFontColor('#FFFFFF')
      .setWrap(true);
    hoja.setFrozenRows(1);
  }
  return hoja;
}

function protegerSoloDueno_(hoja, descripcion) {
  if (!hoja) return;
  const yaProtegida = hoja.getProtections(SpreadsheetApp.ProtectionType.SHEET).length > 0;
  if (yaProtegida) return;
  const proteccion = hoja.protect().setDescription(descripcion);
  proteccion.removeEditors(proteccion.getEditors());
  if (proteccion.canDomainEdit()) proteccion.setDomainEdit(false);
}
