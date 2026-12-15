# Glifos · app de producción

App web del festival Glifos (nombre provisional), hecha con Google Apps Script sobre la hoja **Operación · Glifos**. Corre con la cuenta de Google del proyecto, sin costo por usuario.

**Primera parte (lista):** entrada con código por correo, pedir pagos, aprobarlos, registrar el pago con su comprobante. Cada pago se escribe en la pestaña Pagos, así que Partidas, Zonas, Categorías y Desembolsos se actualizan solos.

**Segunda parte (pendiente):** acuerdos de pago, tareas por zona y sugeridas, perfiles de artista, recibos del equipo.

## Archivos

| Archivo | Qué es |
| --- | --- |
| `src/App.gs` | Servidor de la app: entrada, permisos, solicitudes, pagos, avisos por correo |
| `src/Index.html` | Las pantallas de la app |
| `src/configurar_glifos.gs` | Configuración inicial: carpetas en Drive, pestañas nuevas y formulario de artistas. Ya se ejecutó una vez |
| `src/appsscript.json` | Ajustes del proyecto: zona horaria de Caracas y app web pública con entrada por código |
| `.github/workflows/publicar.yml` | Publica en Apps Script cada cambio que llega a `main` |

## Ramas

- `develop`: aquí se trabaja. No afecta la app publicada.
- `main`: lo que está aquí es lo que usa el equipo. Cada cambio que llega a `main` se publica solo.

## Configurar la publicación automática (una sola vez)

Todo con la **cuenta de Google del proyecto**.

1. **Activa la API de Apps Script** en script.google.com → Configuración → API de Google Apps Script → Activada.
2. **ID del script:** en el editor de Apps Script → Configuración del proyecto → copia el **ID de la secuencia de comandos**.
3. **ID de la implementación:** Implementar → Gestionar implementaciones → copia el **ID de implementación** de la app web.
4. **Credencial de clasp:** en una computadora con Node instalado, ejecuta `npx @google/clasp login` y entra con la cuenta del proyecto. Se crea el archivo `~/.clasprc.json`. Copia todo su contenido.
5. En GitHub → este repositorio → Settings → Secrets and variables → Actions:
   - **Secret** `CLASPRC_JSON`: el contenido de `.clasprc.json`.
   - **Variable** `SCRIPT_ID`: el ID del paso 2.
   - **Variable** `DEPLOYMENT_ID`: el ID del paso 3.
6. Prueba en Actions → Publicar en Apps Script → Run workflow.

La credencial de clasp da acceso a los scripts de la cuenta del proyecto. Nunca se sube al repositorio: solo vive como secreto de GitHub.

## Instalación manual (sin GitHub)

1. En la hoja de Operación → Extensiones → Apps Script.
2. Crea los archivos `App` (script) e `Index` (HTML) y pega su contenido.
3. Implementar → Nueva implementación → Aplicación web. Ejecutar como: **Yo**. Acceso: **Cualquier persona**.
4. En la pestaña Personas, carga a cada persona con su correo y nivel: Dirección, Director de área, Equipo o Sin acceso.


## Cómo está publicada

- **Pantallas** (`docs/`): GitHub Pages, en https://glifosproduccion.github.io/glifos.app/ . Cada cambio en `main` se publica solo.
- **Servidor** (`src/`): Apps Script. Las pantallas lo llaman por `doPost` (lista `API_PUBLICA` en `App.gs`).
  Un cambio en `src/` necesita una nueva versión de la implementación (o el flujo `publicar.yml` con sus secretos).
