# App de Marcaje | Amigos for Christ

Control de asistencia: marcaje de entrada y salida con GPS, permisos, roles, reportes,
respaldo mensual y funcionamiento sin internet. Se instala en el celular como una app.

Creada por el área de Desarrollo Tecnológico. Autoría: Amigos for Christ, Inc.

## Estructura
- Raíz (`index.html`, `sw.js`, `manifest.webmanifest`, `icons/`, `config.js`): la app que se instala en los celulares. Se publica con GitHub Pages.
- `apps-script/`: el servidor. Se copia a Google Apps Script (no corre desde GitHub).
- Los datos viven solo en la hoja de Google del propietario; este repositorio no contiene datos.

## Puesta en marcha
1. **Apps Script:** pega `apps-script/Code.gs` (y opcionalmente `Index.html`) en el proyecto, ejecuta `autorizar`,
   y en Implementar → Gestionar implementaciones crea una **nueva versión** (Ejecutar como: Yo; Acceso: Cualquier usuario). Copia la URL `/exec`.
2. **config.js:** edítalo aquí en GitHub y pega la URL `/exec`.
3. **GitHub Pages:** Settings → Pages → Source: *Deploy from a branch* → Branch: `main`, carpeta `/ (root)` → Save.
   La app queda en `https://amigos-for-christ-inc.github.io/App_Marcaje_AFC/`.
4. En la hoja **Config** agrega `URL_APP` con ese enlace (para los correos de permisos).

## Líderes y aprobación de permisos
- En la hoja **Empleados**, columna **Lider**: el correo del líder de cada colaborador (o elígelo en el panel, pestaña Empleados).
- Flujo: el colaborador pide permiso → lo aprueba primero su **líder** (pestaña *Equipo* en la app) → luego **Administración** da la aprobación final. Sin líder asignado, va directo a Administración.
- El líder ve las horas trabajadas de la semana y del mes contra las esperadas (Config **HORAS_DIA**, 8 por defecto). Botón verde: cumple; rojo: le faltan horas.
- Al aprobar, el líder puede fijar un día de fin de semana para **reponer** horas; ese día le llega el recordatorio de entrada.

## Horarios, tardanzas y guardas
- Hoja **Config**: `HORA_ENTRADA` (08:00), `HORA_SALIDA` (17:00), `TOLERANCIA_MIN` (15), `HORAS_TURNO_GUARDA` (12), `HORAS_SEMANA_GUARDA` (48).
- Hoja **Empleados**, columna **Horario**: vacío = horario general; `Guarda 06:00` = turno de 12 h desde esa hora (también desde el panel, pestaña Empleados).
- Llegada tarde = entrada después de la hora oficial + tolerancia; se cuentan los minutos desde la hora oficial.
- Los guardas tienen meta semanal de 48 h, no reciben los recordatorios de las 8:00 y pueden marcar salida al día siguiente (turno de noche).

## Instalar en el celular
- **Android (Chrome):** abrir el enlace → menú ⋮ → **Instalar app** o **Agregar a pantalla principal**.
- **iPhone (Safari):** abrir el enlace → Compartir → **Agregar a inicio**.
- Entrar una vez con internet. Después abre y deja marcar aunque no haya señal.

## Actualizar
- Al cambiar la app, sube el número de `VERSION` en `sw.js` (ej. `asistencia-v2`) para que los celulares se actualicen.
- Al cambiar `apps-script/Code.gs`, pégalo en Apps Script y crea una nueva versión de la implementación.

## Seguridad
- No subas contraseñas, tokens ni la URL de la hoja de cálculo a este repositorio.
- Cambia el PIN de administrador `1234` en cuanto instales.
