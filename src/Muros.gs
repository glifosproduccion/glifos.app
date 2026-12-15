/** Muros: lee la pestaña Muros y cuenta sus tareas (columna P "Muro" de Tareas). */
try { API_PUBLICA.push('listarMuros'); } catch (e) {}

const ETAPAS_MURO = ['Sin empezar', 'Boceto', 'Listo para pintar', 'Pintando', 'Pintado'];

function listarMuros(token) {
  const yo = sesion_(token);
  const hm = hoja_('Muros');
  const nm = hm.getLastRow() - 1;
  const filas = nm > 0 ? hm.getRange(2, 1, nm, 9).getValues().filter(function (f) { return f[0]; }) : [];
  const ht = hoja_('Tareas');
  const nt = ht.getLastRow() - 1;
  const tareas = nt > 0 ? ht.getRange(2, 1, nt, 16).getValues().filter(function (f) { return f[0] && f[15]; }) : [];
  const hoy = Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd');
  const muros = filas.map(function (f) {
    const propias = tareas.filter(function (t) { return String(t[15]).trim() === String(f[0]).trim(); }).map(function (t) {
      const fecha = t[9] instanceof Date ? Utilities.formatDate(t[9], 'America/Caracas', 'yyyy-MM-dd') : '';
      const estado = t[11] || 'Pendiente';
      return { id: t[0], tarea: t[6], area: t[7], camino: t[7] === 'Artistas' ? 'artistas' : 'lugar',
               estado: estado, motivo: t[12], fecha: fecha, atrasada: estado !== 'Lista' && fecha && fecha < hoy };
    });
    return { id: f[0], tipo: f[1], artista: f[2], zona: f[3], lugar: f[4], pinta: f[5],
             etapa: Math.max(0, ETAPAS_MURO.indexOf(f[6] || 'Sin empezar')), frena: f[7], notas: f[8], tareas: propias };
  });
  return { muros: muros, puedeOrganizar: puedeOrganizar_(yo) };
}
