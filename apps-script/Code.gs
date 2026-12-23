/**
 * MARCAJE DE ENTRADA Y SALIDA — Google Apps Script  (v2)
 * Creada por el área de Desarrollo Tecnológico. Autoría: Amigos for Christ, Inc.
 *
 * - Ingreso con correo y contraseña (guardada cifrada, nunca en texto).
 * - Cada empleado crea, cambia o recupera su contraseña con un código por correo.
 * - Solo se puede marcar dentro del lugar de trabajo asignado (geocerca).
 * - Jornada corrida: horas = salida - entrada (sin descontar almuerzo).
 * Hojas: Empleados, Lugares, Marcas, Permisos, Config (se crean solas).
 */

const H = { EMP: 'Empleados', LUG: 'Lugares', MAR: 'Marcas', PER: 'Permisos', CFG: 'Config', DIS: 'Dispositivos' };
const EMP_COLS = ['Correo', 'Nombre', 'Cargo', 'Lugar', 'Activo', 'Hash', 'Sal', 'DebeCambiar', 'Rol', 'Lider', 'Bienvenida', 'Horario'];
const MAR_COLS = ['ID', 'Fecha', 'Correo', 'Nombre', 'Entrada', 'Salida', 'Horas', 'LatEntrada', 'LngEntrada', 'MetrosEntrada', 'LatSalida', 'LngSalida', 'MetrosSalida', 'Lugar', 'Observacion', 'IdsCliente'];
const PER_COLS = ['ID', 'Solicitado', 'Correo', 'Nombre', 'Tipo', 'Desde', 'Hasta', 'HoraDesde', 'HoraHasta', 'Motivo', 'Estado', 'Respuesta', 'Revisado', 'RevisadoPor',
  'Lider', 'RevisadoLider', 'RevisadoLiderPor', 'RespuestaLider', 'ReponerFecha', 'ReponerHoras'];
// Estados de un permiso: 'Pendiente líder' (espera al líder) -> 'Pendiente' (espera a Administración) -> 'Aprobado' o 'Rechazado'
const PEND_LIDER = 'Pendiente líder';
// Roles: Empleado (solo marca), Supervisor (asistencia y permisos de su lugar),
// RRHH (todo el personal, crea empleados), Admin (todo, incluidos roles, lugares y PIN)
const ROLES = ['Empleado', 'Supervisor', 'RRHH', 'Admin'];
const TIPOS_PERMISO = ['Permiso personal', 'Cita médica', 'Vacaciones', 'Llegada tarde', 'Salida temprana', 'Otro'];
const LIBRE = 'LIBRE';             // Lugar = "Libre": puede marcar desde cualquier sitio (se guarda el GPS igual)

/* ================= Web app ================= */
function doGet(e) {
  // Regreso del inicio de sesión de Microsoft al conectar el correo (conectarCorreoMicrosoft)
  if (e && e.parameter && e.parameter.state && (e.parameter.code || e.parameter.error)) return regresoMicrosoftCorreo_(e.parameter);
  setupUnaVez_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Control de asistencia | Amigos for Christ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ================= API para la app instalable (Cloudflare Pages) =================
 * La app publicada fuera de Google llama aquí con POST {fn, args}.
 * Solo se pueden llamar las funciones de esta lista; todo lo demás se rechaza.
 */
function apiPublica_() {
  return {
    obtenerEmpresa, login, loginMicrosoft, sesion, cerrarSesion, pedirCodigo, restablecerClave, cambiarClave,
    marcar, sincronizarMarcas, misMarcas, solicitarPermiso, misPermisos, miAsistencia, equipoLider, responderPermisoLider, enviarBienvenida,
    adminLogin, adminResumen, responderPermiso, guardarEmpleado, guardarLugar, cambiarPinAdmin,
    reporte, reporteADrive, estadoRespaldo, respaldarAhora, activarRespaldoMensual,
    guardarAvisos, probarAviso,
    registrarDispositivo, quitarDispositivo, probarNotificacion, estadoRecordatorios, activarRecordatorios
  };
}

function doPost(e) {
  let res;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = String(req.fn || '');
    const api = apiPublica_();
    if (!Object.prototype.hasOwnProperty.call(api, fn)) throw new Error('Función no permitida.');
    const args = Array.isArray(req.args) ? req.args.slice(0, 10) : [];
    setupUnaVez_();
    res = { ok: true, data: api[fn].apply(null, args) };
  } catch (err) {
    res = { ok: false, error: (err && err.message) || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= Utilidades ================= */
/* Rendimiento: lo que se lee una vez se reutiliza durante la misma petición */
let _ss = null, _hojas = {}, _cfg = null, _emps = null, _lugs = null;
function olvidarMemoria_() { _cfg = null; _emps = null; _lugs = null; }

// Revisa/crea las hojas solo una vez cada 6 horas (no en cada petición)
function setupUnaVez_() {
  const c = cache_();
  if (c.get('SETUP_V11')) return;
  setup_();
  c.put('SETUP_V11', '1', 21600);
}

function ss_() {
  if (_ss) return _ss;
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SS_ID');
  if (id) return (_ss = SpreadsheetApp.openById(id));
  const ss = SpreadsheetApp.create('Marcaje - Base de datos');
  p.setProperty('SS_ID', ss.getId());
  return (_ss = ss);
}
function sh_(n) { return _hojas[n] || (_hojas[n] = ss_().getSheetByName(n)); }
function cache_() { return CacheService.getScriptCache(); }
function tz_() { return Session.getScriptTimeZone(); }
function hoy_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function hora_() { return Utilities.formatDate(new Date(), tz_(), 'HH:mm:ss'); }
function ahora_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'); }
function id_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase(); }
function correo_(c) { return String(c || '').trim().toLowerCase(); }

function setup_() {
  const ss = ss_();
  ensure_(ss, H.EMP, EMP_COLS);
  ensure_(ss, H.LUG, ['Nombre', 'Lat', 'Lng', 'RadioMetros']);
  ensure_(ss, H.MAR, MAR_COLS);
  ensure_(ss, H.PER, PER_COLS);
  ensure_(ss, H.DIS, ['Correo', 'Token', 'Plataforma', 'Actualizado']);
  migrar_(H.EMP, EMP_COLS);
  migrar_(H.PER, PER_COLS);
  migrar_(H.MAR, MAR_COLS);
  const cfg = ensure_(ss, H.CFG, ['Clave', 'Valor']);
  if (cfg.getLastRow() < 2) {
    writeText_(cfg, 2, [['PIN_ADMIN', '1234'], ['EMPRESA', 'Mi Empresa'], ['PRECISION_MAX_METROS', '100']]);
  }
  // Horario de los recordatorios (se pueden cambiar en la hoja Config)
  const claves = cfg.getRange(1, 1, Math.max(cfg.getLastRow(), 1), 1).getDisplayValues().map(r => r[0]);
  [['DIAS_LABORALES', '1,2,3,4,5'], ['AVISOS_ENTRADA', '08:00,08:15,08:30'], ['AVISOS_SALIDA', '17:00'], ['FERIADOS', ''], ['DOMINIO_MICROSOFT', 'amigosforchrist.org'], ['HORAS_DIA', '8'], ['HORA_ENTRADA', '08:00'], ['HORA_SALIDA', '17:00'], ['TOLERANCIA_MIN', '15'], ['HORAS_TURNO_GUARDA', '12'], ['HORAS_SEMANA_GUARDA', '48'], ['CORREO_REMITENTE', 'dt@amigosforchrist.org'], ['PREFIJO_CORREO', '[Marcaje]'], ['CARPETA_OUTLOOK', 'Marcaje']]
    .forEach(([k, v]) => { if (claves.indexOf(k) < 0) writeText_(cfg, cfg.getLastRow() + 1, [[k, v]]); });
  _cfg = null;
}

function ensure_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Agrega encabezados nuevos a hojas creadas con versiones anteriores
function migrar_(name, cols) {
  const sh = sh_(name);
  if (sh.getMaxColumns() < cols.length) sh.insertColumnsAfter(sh.getMaxColumns(), cols.length - sh.getMaxColumns());
  const h = sh.getRange(1, 1, 1, cols.length).getDisplayValues()[0];
  cols.forEach((c, i) => { if (!h[i]) sh.getRange(1, i + 1).setValue(c).setFontWeight('bold'); });
}

// Escribe como texto para que Sheets no convierta fechas ni horas
function writeText_(sh, row, values, col) {
  const rg = sh.getRange(row, col || 1, values.length, values[0].length);
  rg.setNumberFormat('@');
  rg.setValues(values.map(r => r.map(v => v === null || v === undefined ? '' : String(v))));
}

function rows_(name) {
  const v = sh_(name).getDataRange().getDisplayValues();
  v.shift();
  return v;
}

function cfg_(k) {
  if (!_cfg) { _cfg = {}; rows_(H.CFG).forEach(r => { if (r[0]) _cfg[r[0]] = String(r[1]).trim(); }); }
  return _cfg[k] || '';
}

function lock_(fn) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(30000)) throw new Error('Hay mucha gente marcando en este momento. Intenta de nuevo en unos segundos.');
  olvidarMemoria_();   // dentro del candado se trabaja con datos frescos
  try { return fn(); } finally { l.releaseLock(); olvidarMemoria_(); }
}

function difHoras_(a, b) {
  const s = t => { const p = String(t).split(':').map(Number); return p[0] * 3600 + p[1] * 60 + (p[2] || 0); };
  let d = s(b) - s(a);
  if (d < 0) d += 86400;
  return Math.round(d / 36) / 100;
}

function dist_(lat1, lng1, lat2, lng2) {
  const R = 6371000, r = x => x * Math.PI / 180;
  const a = Math.sin(r(lat2 - lat1) / 2) ** 2 + Math.cos(r(lat1)) * Math.cos(r(lat2)) * Math.sin(r(lng2 - lng1) / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}

/* ================= Contraseñas ================= */
function hash_(clave, sal) {
  let h = sal + '|' + clave;
  for (let i = 0; i < 300; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8));
  }
  return h;
}
function validarClave_(c) {
  c = String(c || '');
  if (c.length < 6) throw new Error('La contraseña debe tener al menos 6 caracteres.');
  return c;
}
function bloqueo_(k) { if (Number(cache_().get(k) || 0) >= 5) throw new Error('Demasiados intentos fallidos. Espera 15 minutos.'); }
function fallo_(k) { const c = cache_(); c.put(k, String(Number(c.get(k) || 0) + 1), 900); }

/* ================= Empleados y lugares ================= */
function empleados_() {
  if (_emps) return _emps;
  return _emps = rows_(H.EMP).map((r, i) => ({
    row: i + 2, correo: correo_(r[0]), nombre: r[1], cargo: r[2], lugar: r[3],
    activo: String(r[4]).trim().toUpperCase() === 'NO' ? 'NO' : 'SI', hash: r[5], sal: r[6],
    debeCambiar: String(r[7]).trim().toUpperCase() === 'SI', rol: normRol_(r[8]), liderTxt: String(r[9] || '').trim(), horarioTxt: String(r[11] || '').trim()
  })).filter(e => e.correo);
}
// Líder del empleado (columna Lider: su correo; también se acepta el nombre exacto).
// Devuelve el empleado líder activo, o null si no tiene o no es válido.
function liderDe_(e) {
  const t = String(e && e.liderTxt || '').trim();
  if (!t) return null;
  const c = correo_(t);
  const l = empleados_().find(x => x.correo === c) || empleados_().find(x => String(x.nombre).trim().toLowerCase() === t.toLowerCase());
  if (!l || l.activo === 'NO' || l.correo === e.correo) return null;
  return l;
}
// Correos de las personas que tienen a este empleado como líder
function equipoDe_(correoLider) {
  return empleados_().filter(x => x.activo === 'SI' && (liderDe_(x) || {}).correo === correoLider);
}
function normRol_(r) {
  r = String(r || '').trim().toUpperCase();
  return r === 'ADMIN' ? 'Admin' : r === 'RRHH' ? 'RRHH' : r === 'SUPERVISOR' ? 'Supervisor' : 'Empleado';
}
function empPorCorreo_(correo) {
  const c = correo_(correo);
  return empleados_().find(e => e.correo === c) || null;
}
function publico_(e) { return { correo: e.correo, nombre: e.nombre, cargo: e.cargo, lugar: e.lugar, debeCambiar: e.debeCambiar, rol: e.rol }; }

function lugares_() {
  if (_lugs) return _lugs;
  return _lugs = rows_(H.LUG).filter(r => r[0]).map(r => ({
    nombre: String(r[0]).trim(), lat: Number(String(r[1]).replace(',', '.')),
    lng: Number(String(r[2]).replace(',', '.')), radio: Number(r[3]) || 150
  }));
}
// "Oficina Central, Bodega" -> lista de lugares; "Libre" -> sin restricción
function lugaresDe_(texto) {
  const nombres = String(texto || '').split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
  if (nombres.indexOf(LIBRE) >= 0) return LIBRE;
  const todos = lugares_();
  return todos.filter(l => nombres.indexOf(l.nombre.toUpperCase()) >= 0);
}

function validarUbicacion_(e, lat, lng, prec) {
  lat = Number(lat); lng = Number(lng); prec = Number(prec) || 0;
  const sinGps = !isFinite(lat) || !isFinite(lng) || (lat === 0 && lng === 0);
  const ls = lugaresDe_(e.lugar);
  if (ls === LIBRE) return { nombre: 'Libre', d: '', lat: sinGps ? '' : lat, lng: sinGps ? '' : lng };
  if (!ls.length) throw new Error('No tienes un lugar de trabajo asignado. Avisa a administración.');
  if (sinGps) throw new Error('No se pudo obtener tu ubicación. Activa el GPS y permite el acceso a la ubicación.');
  const max = Number(cfg_('PRECISION_MAX_METROS')) || 100;
  if (prec > max) throw new Error('La señal GPS es débil (±' + Math.round(prec) + ' m). Espera unos segundos cerca de una ventana o al aire libre e intenta de nuevo.');
  let mejor = null;
  ls.forEach(l => {
    const d = dist_(lat, lng, l.lat, l.lng);
    if (!mejor || d - l.radio < mejor.d - mejor.radio) mejor = { nombre: l.nombre, d: d, radio: l.radio };
  });
  if (mejor.d > mejor.radio) {
    const txt = mejor.d >= 1000 ? (mejor.d / 1000).toFixed(1) + ' km' : Math.round(mejor.d) + ' m';
    throw new Error('Estás a ' + txt + ' de ' + mejor.nombre + '. Solo puedes marcar dentro de ' + mejor.radio + ' m de tu lugar de trabajo.');
  }
  return { nombre: mejor.nombre, d: Math.round(mejor.d), lat: lat.toFixed(6), lng: lng.toFixed(6) };
}

/* ================= Sesiones ================= */
// Empleados: sesión de 30 días en el teléfono (no tienen que entrar de nuevo para marcar la salida).
// Administración: 6 horas.
const DIAS_SESION = 30;
function props_() { return PropertiesService.getScriptProperties(); }

function crearSesionEmp_(correo, viaMicrosoft) {
  const t = Utilities.getUuid().replace(/-/g, '') + id_();
  props_().setProperty('S_' + t, correo + '|' + (Date.now() + DIAS_SESION * 86400000) + (viaMicrosoft ? '|ms' : ''));
  return t;
}
function limpiarSesiones_() {
  const p = props_(), todas = p.getProperties(), ya = Date.now();
  Object.keys(todas).forEach(k => {
    if (k.indexOf('S_') === 0 && Number(todas[k].split('|')[1]) < ya) p.deleteProperty(k);
  });
}
function sesionEmp_(token) {
  const v = token ? props_().getProperty('S_' + token) : null;
  if (!v || Number(v.split('|')[1]) < Date.now()) throw new Error('SESION: Tu sesión venció. Vuelve a entrar.');
  const e = empPorCorreo_(v.split('|')[0]);
  if (!e || e.activo === 'NO') throw new Error('SESION: Tu usuario está inactivo. Habla con administración.');
  // Quien entró con Microsoft no usa la contraseña de la app: no se le pide cambiar la temporal
  return v.split('|')[2] === 'ms' ? Object.assign({}, e, { debeCambiar: false }) : e;
}
function crearSesionAdmin_() {
  const t = Utilities.getUuid() + id_();
  cache_().put('A_' + t, '1', 21600);
  return t;
}
// Quién está usando el panel: el PIN (Admin total) o un empleado con rol
function actor_(token, roles) {
  let a;
  if (token && cache_().get('A_' + token)) {
    cache_().put('A_' + token, '1', 21600);
    a = { rol: 'Admin', nombre: 'Administrador (PIN)', correo: '', lugares: null };
  } else {
    const e = sesionEmp_(token);
    if (e.rol === 'Empleado') throw new Error('No tienes permisos de administración.');
    a = { rol: e.rol, nombre: e.nombre, correo: e.correo, lugares: e.rol === 'Supervisor' ? nombresLugar_(e.lugar) : null };
  }
  if (roles && roles.indexOf(a.rol) < 0) throw new Error('Tu rol (' + a.rol + ') no permite hacer esto.');
  return a;
}
function nombresLugar_(t) {
  return String(t || '').split(',').map(s => s.trim().toUpperCase()).filter(s => s && s !== LIBRE);
}
// El supervisor solo ve a quienes comparten alguno de sus lugares
function enAlcance_(a, lugarEmp) {
  if (!a.lugares) return true;
  return nombresLugar_(lugarEmp).some(l => a.lugares.indexOf(l) >= 0);
}

/* ================= Acceso del empleado ================= */
function datosInicio_(e, token) {
  const ls = lugaresDe_(e.lugar);
  return {
    token: token, emp: publico_(e), estado: estadoEmp_(e), hoy: hoy_(), horario: horarioDe_(e), tolerancia: tolerancia_(), empresa: cfg_('EMPRESA'),
    lugares: ls === LIBRE ? 'LIBRE' : ls, precisionMax: Number(cfg_('PRECISION_MAX_METROS')) || 100,
    ahoraMs: Date.now(), esLider: equipoDe_(e.correo).length > 0
  };
}

function login(correo, clave) {
  const k = 'F_' + correo_(correo);
  bloqueo_(k);
  const e = empPorCorreo_(correo);
  if (!e) { fallo_(k); throw new Error('Ese correo no está registrado. Pide a administración que te agregue.'); }
  if (e.activo === 'NO') throw new Error('Tu usuario está inactivo. Habla con administración.');
  if (!e.hash) throw new Error('Todavía no tienes contraseña. Toca "Crear o recuperar contraseña".');
  if (hash_(String(clave || ''), e.sal) !== e.hash) { fallo_(k); throw new Error('Contraseña incorrecta.'); }
  cache_().remove(k);
  limpiarSesiones_();
  return datosInicio_(e, crearSesionEmp_(e.correo));
}

// Entrar con la cuenta de Microsoft 365: el teléfono manda el permiso que Microsoft le dio,
// y el servidor le pregunta a Microsoft quién es esa persona (no se puede falsificar).
function loginMicrosoft(accessToken) {
  if (!accessToken || String(accessToken).length < 50) throw new Error('No se recibió la autorización de Microsoft.');
  const r = UrlFetchApp.fetch('https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName,displayName',
    { headers: { Authorization: 'Bearer ' + accessToken }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Microsoft no confirmó tu identidad. Intenta entrar de nuevo.');
  const me = JSON.parse(r.getContentText() || '{}');
  const opciones = [me.mail, me.userPrincipalName].map(correo_).filter(Boolean);
  if (!opciones.length) throw new Error('Tu cuenta de Microsoft no tiene un correo asignado.');
  const dominio = (cfg_('DOMINIO_MICROSOFT') || '').toLowerCase().replace(/^@/, '');
  if (dominio && !opciones.some(c => c.split('@')[1] === dominio)) throw new Error('Entra con tu cuenta de @' + dominio + '.');
  const e = opciones.map(empPorCorreo_).find(Boolean);
  if (!e) throw new Error('Tu cuenta ' + opciones[0] + ' no está registrada en la app. Pide a administración que te agregue.');
  if (e.activo === 'NO') throw new Error('Tu usuario está inactivo. Habla con administración.');
  limpiarSesiones_();
  const datos = datosInicio_(Object.assign({}, e, { debeCambiar: false }), crearSesionEmp_(e.correo, true));
  datos.viaMicrosoft = true;
  return datos;
}

function sesion(token) {
  const e = sesionEmp_(token);
  return datosInicio_(e, token);
}

function cerrarSesion(token) { if (token) props_().deleteProperty('S_' + token); return true; }

function pedirCodigo(correo) {
  const c = correo_(correo);
  const e = empPorCorreo_(c);
  if (!e) throw new Error('Ese correo no está registrado. Pide a administración que te agregue.');
  if (e.activo === 'NO') throw new Error('Tu usuario está inactivo. Habla con administración.');
  const cc = cache_();
  if (cc.get('E_' + c)) throw new Error('Ya te enviamos un código hace menos de un minuto. Revisa tu correo (y la carpeta de spam).');
  if (cupoCorreo_() < 1) throw new Error('Hoy ya no se pueden enviar más correos. Pide a administración una contraseña temporal.');
  const codigo = String(Math.floor(100000 + Math.random() * 900000));
  cc.put('C_' + c, JSON.stringify({ codigo: codigo, n: 0 }), 900);
  cc.put('E_' + c, '1', 60);
  const empresa = cfg_('EMPRESA') || 'Marcaje';
  enviarCorreo_({
    to: c, name: empresa, subject: 'Tu código para la app de marcaje: ' + codigo,
    htmlBody: plantillaCorreo_({ titulo: 'Tu código de acceso', estado: { texto: 'Código de seguridad', color: '#0A2240' },
      intro: 'Hola ' + e.nombre + ', usa este código en la App de Marcaje para crear o cambiar tu contraseña:',
      bloque: '<div style="margin:18px 0 4px;padding:18px;background:#F5EDEC;border-radius:10px;text-align:center;font-size:34px;font-weight:bold;letter-spacing:10px;color:#0A2240;font-family:Consolas,monospace">' + codigo + '</div>',
      nota: 'Vence en 15 minutos. Si no lo pediste, ignora este correo: tu cuenta sigue segura.' })
  });
  return 'Te enviamos un código a ' + c + '. Revisa también la carpeta de spam.';
}

function restablecerClave(correo, codigo, nueva) {
  const c = correo_(correo), cc = cache_();
  const raw = cc.get('C_' + c);
  if (!raw) throw new Error('El código venció o no existe. Pide uno nuevo.');
  const d = JSON.parse(raw);
  if (d.n >= 5) { cc.remove('C_' + c); throw new Error('Demasiados intentos. Pide un código nuevo.'); }
  if (String(codigo || '').trim() !== d.codigo) {
    d.n++; cc.put('C_' + c, JSON.stringify(d), 900);
    throw new Error('Código incorrecto.');
  }
  validarClave_(nueva);
  lock_(() => {
    const e = empPorCorreo_(c);
    const sal = id_();
    writeText_(sh_(H.EMP), e.row, [[hash_(nueva, sal), sal, 'NO']], 6);
  });
  cc.remove('C_' + c); cc.remove('F_' + c);
  return login(c, nueva);
}

function cambiarClave(token, actual, nueva) {
  const e = sesionEmp_(token);
  if (hash_(String(actual || ''), e.sal) !== e.hash) throw new Error('La contraseña actual no es correcta.');
  validarClave_(nueva);
  if (actual === nueva) throw new Error('La nueva contraseña debe ser distinta a la actual.');
  lock_(() => { const sal = id_(); writeText_(sh_(H.EMP), e.row, [[hash_(nueva, sal), sal, 'NO']], 6); });
  return 'Contraseña cambiada.';
}

/* ================= Horarios y puntualidad ================= */
// Columna Horario de Empleados: vacío o "General" = horario de Config (HORA_ENTRADA, HORA_SALIDA).
// "Guarda 06:00" = turno de HORAS_TURNO_GUARDA horas que empieza a esa hora; meta semanal HORAS_SEMANA_GUARDA.
function hhmm_(t) { const m = String(t || '').match(/(\d{1,2}):(\d{2})/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : ''; }
function minDe_(t) { const x = hhmm_(t); if (!x) return null; const p = x.split(':').map(Number); return p[0] * 60 + p[1]; }
function sumarMin_(t, min) { const m = ((minDe_(t) + min) % 1440 + 1440) % 1440; return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2); }
function tolerancia_() { const n = Number(cfg_('TOLERANCIA_MIN')); return String(cfg_('TOLERANCIA_MIN')) !== '' && n >= 0 && n <= 120 ? n : 15; }
function horarioDe_(e) {
  const t = String(e && e.horarioTxt || '').trim();
  if (/guarda|turno/i.test(t)) {
    const ini = hhmm_(t) || '06:00', ht = Number(cfg_('HORAS_TURNO_GUARDA')) || 12, sem = Number(cfg_('HORAS_SEMANA_GUARDA')) || 48;
    return { tipo: 'turno', inicio: ini, fin: sumarMin_(ini, ht * 60), horasTurno: ht, semana: sem,
      texto: 'Guarda: turno de ' + ht + ' h desde las ' + ini + ' (' + sem + ' h por semana)' };
  }
  const ini = hhmm_(cfg_('HORA_ENTRADA')) || '08:00', fin = hhmm_(cfg_('HORA_SALIDA')) || '17:00';
  return { tipo: 'general', inicio: ini, fin: fin, texto: 'De ' + ini + ' a ' + fin };
}
// Minutos tarde: 0 si llegó a tiempo o dentro de la tolerancia; si no, desde la hora oficial (como "+61 min")
function minutosTarde_(hor, entrada) {
  const a = minDe_(hor.inicio), b = minDe_(entrada);
  if (a === null || b === null) return 0;
  let d = b - a;
  if (d < -720) d += 1440; else if (d > 720) d -= 1440;
  return d > tolerancia_() ? d : 0;
}
// Guardas de noche: si ayer marcó entrada y no salida (máximo 16 h atrás), la salida de hoy cierra ese turno
function turnoAbierto_(e, fecha) {
  if (horarioDe_(e).tipo !== 'turno') return null;
  const f = filaDe_(e.correo, sumarDias_(fecha || hoy_(), -1));
  if (!f || !f.data[4] || f.data[5]) return null;
  return (!fecha || fecha === hoy_()) && difHoras_(f.data[4], hora_()) > 16 ? null : f;
}
function estadoEmp_(e) {
  const f = filaHoy_(e.correo);
  if (!f) { const a = turnoAbierto_(e); if (a) return Object.assign(estadoDeFila_(a), { turnoDeAyer: true }); }
  return estadoDeFila_(f);
}

// Estado de hoy de cada persona (para el líder y Administración)
function estadoHoy_(emps) {
  const h = hoy_(), ahoraMin = minDe_(hora_()), lab = esLaborable_(h, diasLaborales_(), listaFechas_(cfg_('FERIADOS')));
  const porCorreo = {};
  marcasDeHoy_().forEach(r => porCorreo[correo_(r[2])] = r);
  // turnos de noche que vienen de ayer
  const ayer = sumarDias_(h, -1), abiertos = {};
  const sh = sh_(H.MAR), last = sh.getLastRow();
  if (last >= 2 && emps.some(e => horarioDe_(e).tipo === 'turno')) {
    const n = Math.min(last - 1, 2500);
    sh.getRange(last - n + 1, 2, n, 5).getDisplayValues().forEach(r => { if (r[0] === ayer && r[3] && !r[4]) abiertos[correo_(r[1])] = r; });
  }
  const conPermiso = {};
  rows_(H.PER).filter(r => r[10] === 'Aprobado' && r[5] <= h && r[6] >= h).forEach(r => conPermiso[correo_(r[2])] = r[4]);
  const res = { presentes: 0, tarde: 0, ausentes: 0, salieron: 0, permiso: 0, pendientes: 0, sinTurno: 0 };
  const lista = emps.filter(e => e.activo === 'SI').map(e => {
    const hor = horarioDe_(e), m = porCorreo[e.correo], ab = abiertos[e.correo];
    let estado, tarde = 0, entrada = '', salida = '';
    if (m && m[4]) { entrada = m[4]; salida = m[5]; tarde = minutosTarde_(hor, m[4]); }
    if (m && m[5]) { estado = 'Salió'; res.salieron++; }
    else if (m && m[4]) { estado = tarde ? 'Llegó tarde' : 'Trabajando'; res.presentes++; if (tarde) res.tarde++; }
    else if (hor.tipo === 'turno' && ab) { estado = 'Trabajando'; entrada = ab[3]; res.presentes++; }
    else if (conPermiso[e.correo]) { estado = 'Con permiso'; res.permiso++; }
    else if (hor.tipo === 'turno') { estado = 'Sin turno hoy'; res.sinTurno++; }
    else if (!lab) { estado = 'Día libre'; }
    else if (ahoraMin !== null && ahoraMin > minDe_(hor.inicio) + tolerancia_()) { estado = 'Sin marcación'; res.ausentes++; }
    else { estado = 'Aún no marca'; res.pendientes++; }
    return { correo: e.correo, nombre: e.nombre, cargo: e.cargo, estado: estado, entrada: entrada, salida: salida, tarde: tarde,
      oficial: hor.inicio, turno: hor.tipo === 'turno', permiso: conPermiso[e.correo] || '' };
  });
  return { resumen: res, lista: lista, laborable: lab, tolerancia: tolerancia_() };
}

// Puntualidad por persona en un rango: días con marca, llegadas tarde, minutos tarde y ausencias (sin marca ni permiso)
function puntualidad_(emps, desde, hasta) {
  const hoy = hoy_(), ayer = sumarDias_(hoy, -1), dias = diasLaborales_(), fer = listaFechas_(cfg_('FERIADOS'));
  const acc = {};
  emps.forEach(e => acc[e.correo] = { e: e, hor: horarioDe_(e), dias: 0, tardes: 0, minutos: 0, ausencias: 0, horas: 0, conMarca: {}, primera: '' });
  const sh = sh_(H.MAR), last = sh.getLastRow();
  if (last >= 2) {
    const n = Math.min(last - 1, 40000), v = sh.getRange(last - n + 1, 2, n, 6).getDisplayValues();
    v.forEach(r => {
      const x = acc[correo_(r[1])];
      if (!x) return;
      if (r[3] && (!x.primera || r[0] < x.primera)) x.primera = r[0];
      if (r[0] < desde || r[0] > hasta) return;
      x.conMarca[r[0]] = true;
      if (r[3]) { x.dias++; const t = minutosTarde_(x.hor, r[3]); if (t) { x.tardes++; x.minutos += t; } }
      if (r[4]) x.horas += Number(String(r[5]).replace(',', '.')) || 0;
    });
  }
  const just = {};
  rows_(H.PER).forEach(r => { if (r[10] === 'Aprobado' && acc[correo_(r[2])] && r[6] >= desde && r[5] <= hasta) (just[correo_(r[2])] = just[correo_(r[2])] || []).push([r[5], r[6]]); });
  const fin = hasta < ayer ? hasta : ayer;
  Object.keys(acc).forEach(c => {
    const x = acc[c];
    if (x.hor.tipo === 'turno' || !x.primera) return;   // a los guardas no se les cuentan ausencias por día (rotan)
    let f = desde < x.primera ? x.primera : desde, k = 0;
    while (f <= fin && k++ < 400) {
      if (esLaborable_(f, dias, fer) && !x.conMarca[f] && !(just[c] || []).some(j => j[0] <= f && j[1] >= f)) x.ausencias++;
      f = sumarDias_(f, 1);
    }
  });
  Object.keys(acc).forEach(c => { const x = acc[c]; x.puntualidad = x.dias ? Math.round((x.dias - x.tardes) / x.dias * 100) : null; x.horas = r2_(x.horas); });
  return acc;
}

// Pestaña Historial del empleado: resumen del mes y sus marcas con hora oficial y diferencia
function miAsistencia(token) {
  const e = sesionEmp_(token), hor = horarioDe_(e), hoy = hoy_(), mes1 = hoy.slice(0, 8) + '01';
  const p = puntualidad_([e], mes1, hoy)[e.correo];
  const marcas = misMarcas(token).map(m => Object.assign(m, { oficial: hor.inicio, tarde: m.entrada ? minutosTarde_(hor, m.entrada) : 0 }));
  return { horario: hor, tolerancia: tolerancia_(), mes: mes1.slice(0, 7),
    resumen: { dias: p.dias, puntualidad: p.puntualidad, tardes: p.tardes, minutos: p.minutos, ausencias: hor.tipo === 'turno' ? null : p.ausencias, horas: p.horas },
    marcas: marcas };
}

/* ================= Marcaje ================= */
// Lee solo el final de la hoja (las marcas de hoy siempre están al final)
function filaHoy_(correo) { return filaDe_(correo, hoy_()); }

// Busca la marca de un empleado en una fecha (revisa las últimas 2000 filas;
// las marcas sin conexión pueden llegar fuera de orden)
// Para ir rápido recuerda en caché qué fila tiene la marca de cada persona en el día,
// y si no la tiene en caché revisa solo las columnas Fecha y Correo.
function filaDe_(correo, fecha) {
  const sh = sh_(H.MAR), c = cache_(), k = claveFila_(correo, fecha);
  const guardada = Number(c.get(k)) || 0;
  if (guardada >= 2) {
    const d = sh.getRange(guardada, 1, 1, MAR_COLS.length).getDisplayValues()[0];
    if (d[1] === fecha && correo_(d[2]) === correo) return { row: guardada, data: d };
  }
  const last = sh.getLastRow();
  if (last < 2) return null;
  const n = Math.min(last - 1, 2000), start = last - n + 1;
  const v = sh.getRange(start, 2, n, 2).getDisplayValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (v[i][0] === fecha && correo_(v[i][1]) === correo) {
      const row = start + i;
      c.put(k, String(row), 21600);
      return { row: row, data: sh.getRange(row, 1, 1, MAR_COLS.length).getDisplayValues()[0] };
    }
  }
  return null;
}
function claveFila_(correo, fecha) { return 'R_' + fecha + '|' + correo; }
function recordarFila_(correo, fecha, row) { cache_().put(claveFila_(correo, fecha), String(row), 21600); }
function estadoDeFila_(f) {
  if (!f) return { fase: 'entrada' };
  if (!f.data[5]) return { fase: 'salida', entrada: f.data[4] };
  return { fase: 'listo', entrada: f.data[4], salida: f.data[5], horas: f.data[6] };
}

function marcasDeHoy_() {
  const sh = sh_(H.MAR), last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(last - 1, 1500), start = last - n + 1;
  const h = hoy_();
  return sh.getRange(start, 1, n, MAR_COLS.length).getDisplayValues().filter(r => r[1] === h);
}

function estado_(correo) { return estadoDeFila_(filaHoy_(correo)); }

function marcar(token, lat, lng, prec) {
  const e = sesionEmp_(token);
  if (e.debeCambiar) throw new Error('Primero cambia tu contraseña temporal.');
  const u = validarUbicacion_(e, lat, lng, prec);   // fuera del candado: no frena a los demás
  return lock_(() => {
    const sh = sh_(H.MAR);
    const hoy = hoy_();
    let f = filaDe_(e.correo, hoy);
    if (!f) f = turnoAbierto_(e);   // guarda que entró ayer y sale hoy
    const st = estadoDeFila_(f);
    const h = hora_();
    let msg, nuevo;
    if (st.fase === 'entrada') {
      const row = sh.getLastRow() + 1;
      writeText_(sh, row, [[id_(), hoy, e.correo, e.nombre, h, '', '', u.lat, u.lng, u.d, '', '', '', u.nombre]]);
      recordarFila_(e.correo, hoy, row);
      const tarde = minutosTarde_(horarioDe_(e), h);
      msg = 'Entrada marcada a las ' + h.slice(0, 5) + (tarde ? ' (' + tarde + ' min tarde)' : '');
      nuevo = { fase: 'salida', entrada: h };
    } else if (st.fase === 'salida') {
      const horas = difHoras_(st.entrada, h).toFixed(2);
      writeText_(sh, f.row, [[h, horas, f.data[7], f.data[8], f.data[9], u.lat, u.lng, u.d]], 6);
      msg = 'Salida marcada a las ' + h.slice(0, 5);
      nuevo = { fase: 'listo', entrada: st.entrada, salida: h, horas: horas };
    } else {
      throw new Error('Ya marcaste entrada y salida hoy.');
    }
    return { msg: msg, estado: nuevo, ahoraMs: Date.now() };
  });
}

/* ================= Marcas hechas sin conexión ================= */
// El teléfono guarda las marcas cuando no hay internet y las manda aquí al reconectarse.
// Cada marca trae: id (único), tipo (entrada/salida), tCorr (hora del teléfono corregida con la
// diferencia que tenía con el servidor), tMono (hora calculada con el reloj interno del navegador),
// lat, lng, prec. Se guardan con la observación "Sin conexión" para que el Admin las pueda revisar.
function sincronizarMarcas(token, lista) {
  const e = sesionEmp_(token);
  if (!Array.isArray(lista) || !lista.length) return { ok: [], estado: estadoEmp_(e), ahoraMs: Date.now() };
  const ahora = Date.now(), ok = [];
  const fmt = (t, f) => Utilities.formatDate(new Date(t), tz_(), f);
  lock_(() => {
    const sh = sh_(H.MAR);
    const ids = idsSincronizados_();
    lista.slice(0, 20).sort((x, y) => Number(x.tCorr) - Number(y.tCorr)).forEach(m => {
      const id = String(m.id || '').replace(/[^\w-]/g, '').slice(0, 40);
      if (!id) return;
      if (ids[id]) { ok.push(id); return; }
      let t = Number(m.tCorr) || 0;
      if (!(t > 0)) return;
      const obs = [];
      if (t > ahora + 120000) { obs.push('hora del teléfono en el futuro, se usó la hora de llegada'); t = ahora; }
      if (ahora - t > 7 * 86400000) obs.push('marca de hace más de 7 días');
      const mono = Number(m.tMono) || 0;
      if (mono && Math.abs(mono - t) > 300000) obs.push('revisar: el reloj del teléfono difiere ' + Math.round(Math.abs(mono - t) / 60000) + ' min');
      let u;
      try { u = validarUbicacion_(e, m.lat, m.lng, m.prec); }
      catch (err) { u = { nombre: '', d: '', lat: m.lat || '', lng: m.lng || '' }; obs.push('ubicación: ' + err.message); }
      const fecha = fmt(t, 'yyyy-MM-dd'), hora = fmt(t, 'HH:mm:ss');
      const forma = m.motivo === 'ocupado' ? ' guardada en el teléfono (servidor ocupado), subida ' : ' sin conexión, subida ';
      const nota = (m.tipo === 'salida' ? 'Salida' : 'Entrada') + forma + fmt(ahora, 'dd/MM HH:mm') + (obs.length ? ' (' + obs.join('; ') + ')' : '');
      let f = filaDe_(e.correo, fecha);
      if (!f && m.tipo === 'salida') f = turnoAbierto_(e, fecha);   // turno de noche que empezó el día anterior
      if (m.tipo === 'entrada') {
        if (!f) { const row = sh.getLastRow() + 1; writeText_(sh, row, [[id_(), fecha, e.correo, e.nombre, hora, '', '', u.lat, u.lng, u.d, '', '', '', u.nombre, nota, id]]); recordarFila_(e.correo, fecha, row); }
      } else if (f && !f.data[5]) {
        writeText_(sh, f.row, [[hora, difHoras_(f.data[4], hora).toFixed(2), f.data[7], f.data[8], f.data[9], u.lat, u.lng, u.d, f.data[13],
          (f.data[14] ? f.data[14] + '. ' : '') + nota, ((f.data[15] || '') + ' ' + id).trim()]], 6);
      } else if (!f) {
        const row = sh.getLastRow() + 1;
        writeText_(sh, row, [[id_(), fecha, e.correo, e.nombre, '', hora, '', '', '', '', u.lat, u.lng, u.d, u.nombre, nota + ' (salida sin entrada)', id]]);
        recordarFila_(e.correo, fecha, row);
      }
      ids[id] = true;
      ok.push(id);
    });
  });
  return { ok: ok, estado: estadoEmp_(e), ahoraMs: Date.now() };
}

function idsSincronizados_() {
  const sh = sh_(H.MAR), last = sh.getLastRow(), mapa = {};
  if (last < 2) return mapa;
  const n = Math.min(last - 1, 3000);
  sh.getRange(last - n + 1, 16, n, 1).getDisplayValues().forEach(r => String(r[0]).split(' ').forEach(x => { if (x) mapa[x] = true; }));
  return mapa;
}

function misMarcas(token) {
  const e = sesionEmp_(token);
  const sh = sh_(H.MAR), last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(last - 1, 12000), start = last - n + 1;   // ~2 meses con 200 empleados
  const v = sh.getRange(start, 2, n, 6).getDisplayValues();     // Fecha..Horas
  const lug = sh.getRange(start, 14, n, 1).getDisplayValues();  // Lugar
  const out = [];
  for (let i = v.length - 1; i >= 0 && out.length < 45; i--) {
    if (correo_(v[i][1]) === e.correo) out.push({ fecha: v[i][0], entrada: v[i][3], salida: v[i][4], horas: v[i][5], lugar: lug[i][0] });
  }
  return out;
}

/* ================= Permisos ================= */
function permisoObj_(r) {
  return { id: r[0], solicitado: r[1], correo: r[2], nombre: r[3], tipo: r[4], desde: r[5], hasta: r[6],
    horaDesde: r[7], horaHasta: r[8], motivo: r[9], estado: r[10], respuesta: r[11], revisado: r[12], revisadoPor: r[13] || '',
    lider: r[14] || '', revisadoLider: r[15] || '', revisadoLiderPor: r[16] || '', respuestaLider: r[17] || '',
    reponerFecha: r[18] || '', reponerHoras: r[19] || '' };
}

function solicitarPermiso(token, p) {
  const e = sesionEmp_(token);
  if (TIPOS_PERMISO.indexOf(p.tipo) < 0) throw new Error('Elige el tipo de permiso.');
  if (!p.desde) throw new Error('Indica la fecha del permiso.');
  if (!String(p.motivo || '').trim()) throw new Error('Escribe el motivo.');
  if (p.hasta && p.hasta < p.desde) throw new Error('La fecha "hasta" no puede ser antes de "desde".');
  const lider = liderDe_(e);
  const estado = lider ? PEND_LIDER : 'Pendiente';
  const id = id_();
  lock_(() => {
    const sh = sh_(H.PER);
    writeText_(sh, sh.getLastRow() + 1, [[id, ahora_(), e.correo, e.nombre, p.tipo, p.desde, p.hasta || p.desde,
      p.horaDesde || '', p.horaHasta || '', String(p.motivo).trim().slice(0, 500), estado, '', '', '',
      lider ? lider.correo : '', '', '', '', '', '']]);
  });
  // Si el correo o la notificación fallan, la solicitud igual queda guardada
  if (lider) {
    avisarPermiso_(e, p, { para: [lider.correo], titulo: e.nombre + ' pidió un permiso', conHoras: true,
      intro: 'Como su líder, usted lo revisa primero. Después pasa a Administración para la aprobación final.',
      estado: { texto: 'Espera su aprobación', color: '#00758F' },
      asunto: 'Permiso por aprobar (líder): ', boton: 'Aprobar en la App de Marcaje', link: '#equipo' });
    pushA_([lider.correo], 'Permiso por aprobar', e.nombre + ' pidió ' + p.tipo.toLowerCase() + ' (' + rangoTxt_(p) + ').', 'permiso', '#equipo');
    avisarPermiso_(e, p, { titulo: 'Nueva solicitud de permiso', asunto: 'Permiso solicitado (espera al líder): ',
      intro: 'Primero la revisa el líder del colaborador. Le avisaremos cuando esté lista para su aprobación final.',
      estado: { texto: 'En revisión del líder', color: '#6D6E71' },
      filasExtra: [['Líder', lider.nombre]], boton: 'Abrir la app' });
    return 'Solicitud enviada. Primero la revisa tu líder (' + lider.nombre + ') y luego Administración.';
  }
  avisarPermiso_(e, p, { conHoras: true, intro: 'Este colaborador no tiene líder asignado, así que la solicitud llega directo a Administración.' });
  pushA_(correosAviso_(), 'Permiso por aprobar', e.nombre + ' pidió ' + p.tipo.toLowerCase() + ' (' + rangoTxt_(p) + ').', 'permiso');
  return 'Solicitud enviada. Queda pendiente de aprobación.';
}

// 2026-11-10 -> "martes 10 de noviembre de 2026"
function fechaTexto_(f) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(f))) return String(f || '');
  const d = new Date(fUTC_(f)), dias = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
  const meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  return dias[d.getUTCDay()] + ' ' + d.getUTCDate() + ' de ' + meses[d.getUTCMonth()] + ' de ' + d.getUTCFullYear();
}
function rangoTxt_(p) {
  const h = p.hasta || p.desde;
  return (!h || h === p.desde) ? p.desde : p.desde + ' al ' + h;
}

/* ================= Avisos por correo ================= */
function correosAviso_() {
  return cfg_('AVISO_PERMISOS').split(/[,;\s]+/).map(correo_).filter(c => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(c));
}

// o (opcional): { para, titulo, asunto, filasExtra: [[k, v]], boton, link }
// Sin "para" se envía a la lista AVISO_PERMISOS (Administración).
// Enlace de la app instalable (Config: URL_APP)
function urlApp_() {
  let u = (cfg_('URL_APP') || 'https://amigos-for-christ-inc.github.io/App_Marcaje_AFC/').replace(/#.*$/, '');
  if (!/\/$/.test(u)) u += '/';
  return u;
}

// Diseño único de los correos de la App de Marcaje (tablas y estilos en línea: se ve bien en Outlook, Gmail y celular)
// d: { titulo, intro, estado: {texto, color}, filas: [[etiqueta, valor]], horas, boton, url, bloque (HTML propio), nota }
function plantillaCorreo_(d) {
  const x = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const base = urlApp_(), F = 'Raleway,Segoe UI,Arial,sans-serif';
  const filas = (d.filas || []).filter(f => f[1] !== '' && f[1] != null).map((f, i) =>
    '<tr><td style="padding:10px 12px 10px 0;border-top:' + (i ? '1px solid #EDE8E7' : '0') + ';color:#6D6E71;font-size:13px;width:38%;vertical-align:top;font-family:' + F + '">' + x(f[0]) + '</td>' +
    '<td style="padding:10px 0;border-top:' + (i ? '1px solid #EDE8E7' : '0') + ';color:#0A2240;font-size:15px;font-weight:bold;vertical-align:top;font-family:' + F + '">' + x(f[1]) + '</td></tr>').join('');
  let horas = '';
  if (d.horas && d.horas.semana) {
    const h = d.horas, ok = h.semana.cumple, col = ok ? '#1E7B45' : '#B3261E';
    const n = v => String(Math.round((Number(v) || 0) * 10) / 10);
    horas = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:18px 0 0;background:#F5EDEC;border-radius:10px"><tr><td style="padding:14px 16px;font-family:' + F + '">' +
      '<div style="font-size:12px;letter-spacing:1px;text-transform:uppercase;color:#6D6E71;font-weight:bold">Horas trabajadas</div>' +
      '<div style="font-size:15px;color:#414042;margin-top:6px">Esta semana: <b>' + n(h.semana.trab) + ' de ' + n(h.semana.esp) + ' h</b></div>' +
      '<div style="font-size:15px;color:#414042;margin-top:2px">Este mes: <b>' + n(h.mes.trab) + ' de ' + n(h.mes.esp) + ' h</b></div>' +
      '<div style="font-size:15px;font-weight:bold;color:' + col + ';margin-top:6px">' + (ok ? '✓ Cumple sus horas de la semana' : 'Le faltan ' + n(h.semana.debe) + ' h esta semana') + '</div>' +
      '</td></tr></table>';
  }
  const estado = d.estado ? '<span style="display:inline-block;background:' + d.estado.color + ';color:#FFFFFF;font-size:12px;font-weight:bold;letter-spacing:.5px;padding:5px 12px;border-radius:20px;font-family:' + F + '">' + x(d.estado.texto) + '</span>' : '';
  const boton = d.url ? '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:24px 0 4px"><tr><td style="background:#00758F;border-radius:8px">' +
    '<a href="' + x(d.url) + '" style="display:inline-block;padding:13px 26px;font-family:' + F + ';font-size:15px;font-weight:bold;color:#FFFFFF;text-decoration:none">' + x(d.boton || 'Abrir la App de Marcaje') + ' &rarr;</a></td></tr></table>' : '';
  return '<!doctype html><html><body style="margin:0;padding:0;background:#F5EDEC">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#F5EDEC"><tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;background:#FFFFFF;border-radius:14px;overflow:hidden;font-family:' + F + '">' +
    '<tr><td style="background:#0A2240;padding:22px 28px">' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>' +
      '<td style="vertical-align:middle"><img src="' + base + 'icons/logo-correo.png" width="150" alt="Amigos for Christ" style="display:block;border:0;width:150px;height:auto;color:#FFFFFF;font-size:18px;font-weight:bold;font-family:' + F + '"></td>' +
      '<td align="right" style="vertical-align:middle;font-family:' + F + '"><div style="color:#96D1DE;font-size:11px;font-weight:bold;letter-spacing:2px;text-transform:uppercase">App de Marcaje</div>' +
      '<div style="color:#FFFFFF;font-size:13px;margin-top:3px">Control de asistencia</div></td>' +
      '</tr></table></td></tr>' +
    '<tr><td style="height:5px;background:#00758F;font-size:0;line-height:0">&nbsp;</td></tr>' +
    '<tr><td style="padding:28px 28px 8px">' + estado +
      '<h1 style="margin:14px 0 6px;font-family:' + F + ';font-size:22px;line-height:1.3;color:#0A2240">' + x(d.titulo) + '</h1>' +
      (d.intro ? '<p style="margin:0 0 6px;font-family:' + F + ';font-size:15px;line-height:1.5;color:#414042">' + x(d.intro) + '</p>' : '') +
      (d.bloque || '') +
      (filas ? '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-top:14px">' + filas + '</table>' : '') +
      horas + boton +
      (d.nota ? '<p style="margin:14px 0 0;font-family:' + F + ';font-size:13px;line-height:1.5;color:#6D6E71">' + x(d.nota) + '</p>' : '') +
    '</td></tr>' +
    '<tr><td style="padding:20px 28px 26px"><div style="border-top:1px solid #EDE8E7;padding-top:16px;font-family:' + F + ';font-size:12px;line-height:1.6;color:#6D6E71">' +
      'Aviso automático de la <b style="color:#0A2240">App de Marcaje AFC</b>. Para responder o aprobar, use la app.<br>' +
      'Desarrollo Tecnológico · Amigos for Christ, Inc.</div></td></tr>' +
    '</table></td></tr></table></body></html>';
}

function avisarPermiso_(e, p, o) {
  o = o || {};
  try {
    const para = (o.para || correosAviso_()).filter(c => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(c));
    if (!para.length || cupoCorreo_() < para.length) return;
    const x = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    const fechas = rangoTxt_(p);
    const horas = p.horaDesde ? (p.horaDesde + (p.horaHasta ? ' a ' + p.horaHasta : '')) : 'Todo el día';
    let url = urlApp_();
    if (url && o.link) url = url.replace(/#.*$/, '') + o.link;
    let horasEmp = null;
    if (o.conHoras && e.correo) { try { horasEmp = horasDe_([correo_(e.correo)]).porCorreo[correo_(e.correo)]; } catch (err) {} }
    const filas = [['Colaborador', e.nombre], ['Correo', e.correo], ['Lugar de trabajo', e.lugar], ['Tipo de permiso', p.tipo],
      ['Fecha', (!p.hasta || p.hasta === p.desde) ? fechaTexto_(p.desde) : 'Del ' + fechaTexto_(p.desde) + ' al ' + fechaTexto_(p.hasta)], ['Horario', horas], ['Motivo', String(p.motivo || '').trim()]].concat(o.filasExtra || []);
    const html = plantillaCorreo_({
      titulo: o.titulo || 'Nueva solicitud de permiso',
      intro: o.intro || '',
      estado: o.estado || { texto: 'Pendiente de aprobación', color: '#00758F' },
      filas: filas, horas: horasEmp,
      boton: o.boton || 'Abrir la App de Marcaje', url: url
    });
    enviarCorreo_({
      to: para.join(','), name: 'Control de asistencia',
      subject: (o.asunto || 'Permiso pendiente: ') + e.nombre + ' (' + p.tipo + ', ' + fechas + ')',
      htmlBody: html
    });
  } catch (err) {
    console.error('No se pudo enviar el aviso de permiso: ' + err);
  }
}

// Notificación al teléfono de estas personas (si tienen recordatorios activados). Nunca detiene el proceso.
function pushA_(correos, titulo, cuerpo, tipo, link) {
  try {
    if (!props_().getProperty('FCM_CUENTA_SERVICIO')) return;
    const dev = dispositivos_(), lista = [];
    (correos || []).map(correo_).filter((c, i, a) => c && a.indexOf(c) === i).forEach(c => (dev[c] || []).forEach(t =>
      lista.push({ token: t, titulo: titulo, cuerpo: cuerpo, tipo: tipo || 'permiso', link: link || '' })));
    if (lista.length) enviarPush_(lista);
  } catch (err) {
    console.error('No se pudo enviar la notificación: ' + err);
  }
}

function setCfg_(k, v) {
  const sh = sh_(H.CFG);
  const col = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getDisplayValues();
  _cfg = null;
  for (let i = 1; i < col.length; i++) if (col[i][0] === k) { writeText_(sh, i + 1, [[v]], 2); return; }
  writeText_(sh, sh.getLastRow() + 1, [[k, v]]);
}

function guardarAvisos(tok, texto) {
  actor_(tok, ['Admin']);
  const lista = String(texto || '').split(/[,;\s]+/).map(correo_).filter(Boolean);
  const malos = lista.filter(c => !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(c));
  if (malos.length) throw new Error('Correo no válido: ' + malos.join(', '));
  const unicos = lista.filter((c, i) => lista.indexOf(c) === i);
  if (unicos.length > 10) throw new Error('Máximo 10 correos.');
  setCfg_('AVISO_PERMISOS', unicos.join(', '));
  return unicos.length ? 'Los avisos de permisos llegarán a ' + unicos.length + ' correo(s).' : 'Avisos por correo desactivados.';
}

function probarAviso(tok) {
  actor_(tok, ['Admin']);
  const para = correosAviso_();
  if (!para.length) throw new Error('Primero guarda al menos un correo.');
  avisarPermiso_({ nombre: 'Empleado de prueba', correo: 'prueba@ejemplo.com', lugar: 'Oficina' },
    { tipo: 'Permiso personal', desde: hoy_(), hasta: hoy_(), motivo: 'Este es un correo de prueba.' });
  return 'Correo de prueba enviado a ' + para.join(', ') + '.';
}

// Ejecutar desde el editor si un aviso de permiso no llega. Muestra a quién se envió el último permiso y envía una copia de prueba.
function diagnosticoCorreo() {
  setup_();
  const yo = Session.getEffectiveUser().getEmail();
  Logger.log('Cuenta que ejecuta: ' + yo + ' | Remitente (Config CORREO_REMITENTE): ' + (remitente_() || '(vacío)'));
  Logger.log('Envío por: ' + (graphConfigurado_() ? 'Microsoft 365 (Graph)' : 'Google') + ' | Correos que quedan hoy (Google): ' + MailApp.getRemainingDailyQuota());
  const adm = correosAviso_();
  Logger.log('AVISO_PERMISOS (Administración): ' + (adm.length ? adm.join(', ') : '(VACÍO: Administración no recibe correos)'));
  const filas = rows_(H.PER).filter(r => r[0]);
  if (!filas.length) { Logger.log('No hay permisos en la hoja.'); return; }
  const p = permisoObj_(filas[filas.length - 1]);
  const emp = empPorCorreo_(p.correo) || { nombre: p.nombre, correo: p.correo, lugar: '' };
  const lider = emp.correo ? liderDe_(emp) : null;
  Logger.log('Último permiso: ' + p.nombre + ' (' + p.correo + '), ' + p.tipo + ' ' + p.desde + ', estado: ' + p.estado + ', solicitado: ' + p.solicitado);
  Logger.log('Líder de esa persona: ' + (lider ? lider.nombre + ' <' + lider.correo + '>' : '(sin líder: el aviso va solo a AVISO_PERMISOS)'));
  const para = (lider ? [lider.correo] : []).concat(adm);
  if (!para.length) { Logger.log('No hay a quién enviar. Agrega correos en AVISO_PERMISOS o asigna un líder.'); return; }
  // Envío directo, sin ocultar errores
  enviarCorreo_({ to: para.join(','), name: 'Control de asistencia', subject: 'Prueba de aviso de permiso (' + p.nombre + ')',
    htmlBody: '<p>Prueba del aviso de permisos enviada por ' + yo + '.</p>' });
  Logger.log('Enviado sin errores a: ' + para.join(', ') + '. Si no llega, revisa Correo no deseado y la Cuarentena de Microsoft 365.');
}

function misPermisos(token) {
  const e = sesionEmp_(token);
  return rows_(H.PER).filter(r => correo_(r[2]) === e.correo).slice(-25).reverse().map(permisoObj_);
}

/* ================= Líderes: horas del equipo y primera aprobación ================= */
// Fechas como texto yyyy-MM-dd; se calculan en UTC para no depender de la zona horaria.
function fUTC_(f) { const p = String(f).split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]); }
function sumarDias_(f, n) { return Utilities.formatDate(new Date(fUTC_(f) + n * 86400000), 'UTC', 'yyyy-MM-dd'); }
function diaSemana_(f) { const d = new Date(fUTC_(f)).getUTCDay(); return d === 0 ? 7 : d; }   // 1 = lunes ... 7 = domingo
function diasLaborales_() { return (cfg_('DIAS_LABORALES') || '1,2,3,4,5').split(/[,;\s]+/).map(x => Number(x.trim())).filter(Boolean); }
function horasDia_() { const h = Number(String(cfg_('HORAS_DIA') || '8').replace(',', '.')); return h > 0 && h <= 24 ? h : 8; }
function esLaborable_(f, dias, feriados) { return dias.indexOf(diaSemana_(f)) >= 0 && feriados.indexOf(f) < 0; }
function r2_(n) { return Math.round(n * 100) / 100; }

// Horas que cubre un permiso aprobado en un día laborable (permiso por horas o de día completo)
function horasPermisoDia_(p, hd) {
  if (p.horaDesde && p.horaHasta) return Math.min(hd, difHoras_(p.horaDesde, p.horaHasta));
  if (p.horaDesde || p.horaHasta) return 0;   // llegada tarde o salida temprana sin hora de fin: no se descuenta
  return hd;
}

// Duración de lo que pide un permiso, en horas laborables (sugerencia para la reposición)
function duracionPermiso_(p) {
  const dias = diasLaborales_(), fer = listaFechas_(cfg_('FERIADOS')), hd = horasDia_();
  let total = 0, f = p.desde, n = 0;
  const hasta = p.hasta || p.desde;
  while (f <= hasta && n++ < 400) {
    if (esLaborable_(f, dias, fer)) total += (p.horaDesde && p.horaHasta) ? Math.min(hd, difHoras_(p.horaDesde, p.horaHasta)) : (p.horaDesde || p.horaHasta) ? 0 : hd;
    f = sumarDias_(f, 1);
  }
  return r2_(total);
}

// Horas trabajadas y esperadas de la semana en curso y del mes, para una lista de correos.
// Trabajadas: horas completas (con salida) desde el lunes (o el día 1) hasta hoy.
// Esperadas: HORAS_DIA por cada día laborable desde el lunes (o el día 1) hasta AYER, sin contar feriados
// ni lo cubierto por permisos aprobados. Un permiso aprobado con reposición no se descuenta: esas horas se deben.
function horasDe_(correos) {
  const hoy = hoy_(), hd = horasDia_(), dias = diasLaborales_(), fer = listaFechas_(cfg_('FERIADOS'));
  const lunes = sumarDias_(hoy, 1 - diaSemana_(hoy)), mes1 = hoy.slice(0, 8) + '01';
  const desde = lunes < mes1 ? lunes : mes1, ayer = sumarDias_(hoy, -1);
  const quiere = {};
  correos.forEach(c => quiere[c] = { semana: { trab: 0, esp: 0 }, mes: { trab: 0, esp: 0 }, hoy: '' });
  // Marcas: se leen solo Fecha..Horas de las últimas filas
  const sh = sh_(H.MAR), last = sh.getLastRow();
  if (last >= 2) {
    const n = Math.min(last - 1, 15000), v = sh.getRange(last - n + 1, 2, n, 6).getDisplayValues();
    v.forEach(r => {
      const x = quiere[correo_(r[1])];
      if (!x || r[0] < desde || r[0] > hoy) return;
      const h = r[4] ? Number(String(r[5]).replace(',', '.')) || 0 : 0;
      if (r[0] >= lunes) x.semana.trab += h;
      if (r[0] >= mes1) x.mes.trab += h;
      if (r[0] === hoy) x.hoy = r[4] ? 'salió' : (r[3] ? 'presente' : '');
    });
  }
  // Permisos aprobados que excusan horas (sin reposición)
  const exc = {};
  rows_(H.PER).forEach(r => {
    const c = correo_(r[2]);
    if (!quiere[c] || r[10] !== 'Aprobado' || r[18] || r[6] < desde || r[5] > ayer) return;
    const p = permisoObj_(r), hp = horasPermisoDia_(p, hd);
    if (!hp) return;
    let f = p.desde < desde ? desde : p.desde, k = 0;
    while (f <= p.hasta && f <= ayer && k++ < 400) { const key = c + '|' + f; exc[key] = Math.min(hd, (exc[key] || 0) + hp); f = sumarDias_(f, 1); }
  });
  let f = desde, k = 0;
  while (f <= ayer && k++ < 62) {
    if (esLaborable_(f, dias, fer)) {
      correos.forEach(c => {
        const esp = Math.max(0, hd - (exc[c + '|' + f] || 0));
        if (f >= lunes) quiere[c].semana.esp += esp;
        if (f >= mes1) quiere[c].mes.esp += esp;
      });
    }
    f = sumarDias_(f, 1);
  }
  // Guardas: meta semanal (48 h) en vez de horas por día; se pueden completar en cualquier día de la semana
  const turnos = {};
  correos.forEach(c => { const e = empPorCorreo_(c); const hor = e ? horarioDe_(e) : null; if (hor && hor.tipo === 'turno') turnos[c] = hor; });
  if (Object.keys(turnos).length) {
    const dom = sumarDias_(lunes, 6), libres = {};
    rows_(H.PER).forEach(r => {
      const c = correo_(r[2]);
      if (!turnos[c] || r[10] !== 'Aprobado' || r[18] || r[6] < lunes || r[5] > dom) return;
      let f = r[5] < lunes ? lunes : r[5], k = 0;
      while (f <= r[6] && f <= dom && k++ < 8) { libres[c + '|' + f] = true; f = sumarDias_(f, 1); }
    });
    const diasMes = Math.max(0, Number(ayer.slice(8)) - (ayer.slice(0, 7) === hoy.slice(0, 7) ? 0 : 99));
    Object.keys(turnos).forEach(c => {
      const hor = turnos[c], q = quiere[c];
      let perm = 0; for (let i = 0; i < 7; i++) if (libres[c + '|' + sumarDias_(lunes, i)]) perm++;
      q.semana.esp = Math.max(0, hor.semana - perm * hor.horasTurno);
      q.mes.esp = Math.round(hor.semana / 7 * diasMes);
      q.turno = { horasTurno: hor.horasTurno, quedan: 8 - diaSemana_(hoy) };
    });
  }
  Object.keys(quiere).forEach(c => ['semana', 'mes'].forEach(t => {
    const o = quiere[c][t], tu = quiere[c].turno;
    o.trab = r2_(o.trab); o.esp = r2_(o.esp); o.debe = r2_(Math.max(0, o.esp - o.trab)); o.cumple = o.trab >= o.esp;
    if (t === 'semana') {
      if (tu) {
        const alcanza = o.trab + tu.horasTurno * tu.quedan >= o.esp;
        o.texto = o.cumple ? '✓ Completó sus ' + o.esp + ' h de la semana' : alcanza ? 'Lleva ' + o.trab + ' de ' + o.esp + ' h; aún puede completarlas' : 'Ya no alcanza las ' + o.esp + ' h: le faltan ' + o.debe + ' h';
        o.cumple = o.cumple || alcanza;
      } else o.texto = o.cumple ? '✓ Cumple sus horas de la semana' : 'Le faltan ' + o.debe + ' h esta semana';
    }
  }));
  return { porCorreo: quiere, lunes: lunes, mes1: mes1, horasDia: hd };
}

// Lo que ve el líder: su equipo con las horas de la semana y del mes, y los permisos que esperan su decisión
function equipoLider(token) {
  const yo = sesionEmp_(token);
  const equipo = equipoDe_(yo.correo);
  const H_ = horasDe_(equipo.map(e => e.correo));
  const enEquipo = {};
  equipo.forEach(e => enEquipo[e.correo] = true);
  const mios = rows_(H.PER).map(permisoObj_).filter(p => correo_(p.lider) === yo.correo);
  const pendientes = mios.filter(p => p.estado === PEND_LIDER).reverse().map(p => Object.assign(p, {
    horas: (H_.porCorreo[correo_(p.correo)] || horasDe_([correo_(p.correo)]).porCorreo[correo_(p.correo)]),
    duracion: duracionPermiso_(p) }));
  const HOY = estadoHoy_(equipo), porHoy = {};
  HOY.lista.forEach(x => porHoy[x.correo] = x);
  const P = puntualidad_(equipo, hoy_().slice(0, 8) + '01', hoy_());
  return {
    horasDia: H_.horasDia, lunes: H_.lunes, mes1: H_.mes1, hoy: hoy_(), diasLaborales: diasLaborales_(),
    resumenHoy: HOY.resumen, tolerancia: HOY.tolerancia,
    miembros: equipo.map(e => Object.assign({ correo: e.correo, nombre: e.nombre, cargo: e.cargo, estadoHoy: porHoy[e.correo],
      horario: horarioDe_(e).texto, puntualidad: { pct: P[e.correo].puntualidad, tardes: P[e.correo].tardes, minutos: P[e.correo].minutos, ausencias: horarioDe_(e).tipo === 'turno' ? null : P[e.correo].ausencias } }, H_.porCorreo[e.correo]))
      .sort((a, b) => String(a.nombre).localeCompare(String(b.nombre))),
    pendientes: pendientes,
    recientes: mios.filter(p => p.estado !== PEND_LIDER).slice(-20).reverse()
  };
}

// Decisión del líder. Aprobar pasa la solicitud a Administración; rechazar la cierra.
// reponerFecha (opcional): día NO laborable (fin de semana) en que el colaborador repone las horas.
function responderPermisoLider(token, id, decision, nota, reponerFecha, reponerHoras) {
  const yo = sesionEmp_(token);
  if (['Aprobado', 'Rechazado'].indexOf(decision) < 0) throw new Error('Decisión no válida.');
  nota = String(nota || '').trim().slice(0, 300);
  reponerFecha = String(reponerFecha || '').trim();
  let horasR = '';
  if (decision === 'Aprobado' && reponerFecha) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(reponerFecha)) throw new Error('Fecha de reposición no válida.');
    if (reponerFecha <= hoy_()) throw new Error('La reposición debe ser en un día futuro.');
    if (esLaborable_(reponerFecha, diasLaborales_(), [])) throw new Error('La reposición debe ser en un día no laboral (fin de semana).');
    horasR = Number(String(reponerHoras || '').replace(',', '.'));
    if (!(horasR >= 0.5 && horasR <= 12)) throw new Error('Las horas a reponer deben estar entre 0.5 y 12.');
    horasR = r2_(horasR);
  } else reponerFecha = '';
  const res = lock_(() => {
    const sh = sh_(H.PER), last = sh.getLastRow();
    if (last < 2) throw new Error('No se encontró la solicitud.');
    const v = sh.getRange(2, 1, last - 1, PER_COLS.length).getDisplayValues();
    for (let i = v.length - 1; i >= 0; i--) {
      if (v[i][0] !== id) continue;
      const p = permisoObj_(v[i]);
      if (correo_(p.lider) !== yo.correo) throw new Error('Esta solicitud no está a tu cargo como líder.');
      if (correo_(p.correo) === yo.correo) throw new Error('No puedes aprobar tu propio permiso.');
      if (p.estado !== PEND_LIDER) throw new Error('Esta solicitud ya fue respondida (' + p.estado + ').');
      const cuando = ahora_();
      if (decision === 'Aprobado') {
        writeText_(sh, i + 2, [['Pendiente']], 11);
      } else {
        writeText_(sh, i + 2, [['Rechazado', nota, cuando, yo.nombre + ' (líder)']], 11);
      }
      writeText_(sh, i + 2, [[cuando, yo.nombre, nota, reponerFecha, horasR]], 16);
      return p;
    }
    throw new Error('No se encontró la solicitud.');
  });
  // Avisos (fuera del candado)
  const emp = empPorCorreo_(res.correo) || { nombre: res.nombre, correo: res.correo, lugar: '' };
  const rep = reponerFecha ? 'Reponer el ' + reponerFecha + ' (' + horasR + ' h)' : '';
  if (decision === 'Aprobado') {
    pushA_([res.correo], 'Tu líder aprobó tu permiso', 'Ahora falta la aprobación de Administración.' + (rep ? ' ' + rep + '.' : ''), 'permiso');
    avisoAvanceLider_(emp, res, yo.nombre, nota, reponerFecha, horasR);
    avisarPermiso_(emp, res, { titulo: 'Listo para su aprobación final', asunto: 'Aprobado por el líder, falta Administración: ', conHoras: true,
      intro: yo.nombre + ' (líder) aprobó esta solicitud. Falta la decisión de Administración.',
      estado: { texto: 'Aprobado por el líder', color: '#1E7B45' }, boton: 'Abrir la App de Marcaje para decidir',
      filasExtra: [['Aprobado por', yo.nombre + ' (líder)'], ['Nota del líder', nota], ['Reposición', reponerFecha ? fechaTexto_(reponerFecha) + ' (' + horasR + ' h)' : '']] });
    pushA_(correosAviso_(), 'Permiso listo para aprobación final', emp.nombre + ': aprobado por su líder ' + yo.nombre + '.', 'permiso');
    return 'Aprobado. Pasó a Administración para la aprobación final.' + (rep ? ' ' + rep + '.' : '');
  }
  pushA_([res.correo], 'Tu líder rechazó tu permiso', nota || 'Abre la app para ver el detalle.', 'permiso');
  confirmarPermiso_(emp, res, 'Rechazado', yo.nombre, nota, true);
  avisarPermiso_(emp, res, { titulo: 'El líder rechazó esta solicitud', asunto: 'Rechazado por el líder: ',
    intro: 'La solicitud quedó cerrada. Este aviso es solo informativo.', estado: { texto: 'Rechazado por el líder', color: '#B3261E' },
    filasExtra: [['Rechazado por', yo.nombre + ' (líder)'], ['Motivo', nota]], boton: 'Abrir la app' });
  return 'Permiso rechazado.';
}

/* ================= Administración ================= */
function adminLogin(pin) {
  bloqueo_('F_ADMIN');
  if (String(pin || '').trim() !== cfg_('PIN_ADMIN')) { fallo_('F_ADMIN'); throw new Error('PIN de administrador incorrecto.'); }
  cache_().remove('F_ADMIN');
  return crearSesionAdmin_();
}

function adminResumen(tok) {
  const a = actor_(tok);
  const h = hoy_();
  const todos = empleados_();
  const emps = todos.filter(e => enAlcance_(a, e.lugar));
  const visibles = {};
  emps.forEach(e => visibles[e.correo] = true);
  const marcas = marcasDeHoy_();
  const porCorreo = {};
  marcas.forEach(r => porCorreo[correo_(r[2])] = r);
  const permisos = rows_(H.PER).map(permisoObj_).filter(p => visibles[correo_(p.correo)]);
  const conPermiso = {};
  permisos.filter(p => p.estado === 'Aprobado' && p.desde <= h && p.hasta >= h).forEach(p => conPermiso[correo_(p.correo)] = p.tipo);

  const HOY = estadoHoy_(emps), porHoy = {};
  HOY.lista.forEach(x => porHoy[x.correo] = x);
  const asistencia = emps.filter(e => e.activo === 'SI').map(e => {
    const m = porCorreo[e.correo];
    let estado = 'Sin marcar';
    if (m && m[5]) estado = 'Salió';
    else if (m) estado = 'Presente';
    else if (conPermiso[e.correo]) estado = 'Con permiso';
    return { correo: e.correo, nombre: e.nombre, cargo: e.cargo, estado: estado,
      entrada: m ? m[4] : '', salida: m ? m[5] : '', horas: m ? m[6] : '',
      latE: m ? m[7] : '', lngE: m ? m[8] : '', mE: m ? m[9] : '',
      latS: m ? m[10] : '', lngS: m ? m[11] : '', mS: m ? m[12] : '',
      lugar: m ? m[13] : e.lugar, permiso: conPermiso[e.correo] || '', sinConexion: m ? !!m[14] : false,
      tarde: (porHoy[e.correo] || {}).tarde || 0, oficial: (porHoy[e.correo] || {}).oficial || '', estadoHoy: (porHoy[e.correo] || {}).estado || '' };
  });

  // Para decidir: horas de la semana y del mes de quienes tienen permisos por aprobar
  const pend = permisos.filter(p => p.estado === 'Pendiente').reverse();
  if (pend.length) {
    const hs = horasDe_(pend.map(p => correo_(p.correo)).filter((c, i, x) => x.indexOf(c) === i)).porCorreo;
    pend.forEach(p => { p.horas = hs[correo_(p.correo)]; p.duracion = duracionPermiso_(p); });
  }
  return {
    yo: { rol: a.rol, nombre: a.nombre, correo: a.correo }, horasDia: horasDia_(),
    avisos: a.rol === 'Admin' ? cfg_('AVISO_PERMISOS') : '',
    hoy: h, empresa: cfg_('EMPRESA'), url: a.rol === 'Supervisor' ? '' : ss_().getUrl(),
    asistencia: asistencia, resumenHoy: HOY.resumen, tolerancia: HOY.tolerancia,
    pendientes: pend,
    esperandoLider: permisos.filter(p => p.estado === PEND_LIDER).reverse(),
    resueltos: permisos.filter(p => p.estado !== 'Pendiente' && p.estado !== PEND_LIDER).slice(-30).reverse(),
    empleados: a.rol === 'Supervisor' ? [] : emps.map(e => {
      const l = liderDe_(e);
      return { correo: e.correo, nombre: e.nombre, cargo: e.cargo, lugar: e.lugar, activo: e.activo,
        tieneClave: !!e.hash, debeCambiar: e.debeCambiar, rol: e.rol, lider: l ? l.correo : '', liderNombre: l ? l.nombre : '',
        horario: e.horarioTxt || '', horarioTexto: horarioDe_(e).texto };
    }),
    lugares: lugares_()
  };
}

function responderPermiso(tok, id, estado, respuesta) {
  const a = actor_(tok);
  if (['Aprobado', 'Rechazado'].indexOf(estado) < 0) throw new Error('Estado no válido.');
  const r = lock_(() => {
    const sh = sh_(H.PER);
    const v = sh.getRange(1, 1, sh.getLastRow(), 3).getDisplayValues();
    for (let i = v.length - 1; i >= 1; i--) {
      if (v[i][0] === id) {
        const quien = correo_(v[i][2]);
        if (a.correo && quien === a.correo) throw new Error('No puedes aprobar ni rechazar tu propio permiso.');
        const emp = empPorCorreo_(quien);
        if (!emp || !enAlcance_(a, emp.lugar)) throw new Error('Este empleado no está a tu cargo.');
        const fila = permisoObj_(sh.getRange(i + 1, 1, 1, PER_COLS.length).getDisplayValues()[0]);
        if (fila.estado === PEND_LIDER && a.rol !== 'Admin') throw new Error('Esta solicitud todavía espera la aprobación del líder.');
        if (fila.estado !== 'Pendiente' && fila.estado !== PEND_LIDER) throw new Error('Esta solicitud ya fue respondida (' + fila.estado + ').');
        writeText_(sh, i + 1, [[estado, String(respuesta || '').slice(0, 300), ahora_(), a.nombre + (fila.estado === PEND_LIDER ? ' (sin esperar al líder)' : '')]], 11);
        return { p: fila, emp: emp };
      }
    }
    throw new Error('No se encontró la solicitud.');
  });
  // Avisos: al colaborador y a su líder
  const p = r.p, rep = p.reponerFecha ? ' Reponer el ' + p.reponerFecha + ' (' + p.reponerHoras + ' h).' : '';
  pushA_([p.correo], 'Tu permiso fue ' + estado.toLowerCase(), (respuesta ? String(respuesta).slice(0, 120) : rangoTxt_(p)) + (estado === 'Aprobado' ? rep : ''), 'permiso');
  if (p.lider) pushA_([p.lider], 'Permiso ' + estado.toLowerCase() + ' por Administración', p.nombre + ' (' + rangoTxt_(p) + ').' + (estado === 'Aprobado' ? rep : ''), 'permiso', '#equipo');
  // Correo de confirmación al colaborador (con copia a su líder)
  confirmarPermiso_(r.emp, p, estado, a.nombre, respuesta);
  return 'Permiso ' + estado.toLowerCase() + '. Se envió la confirmación por correo a ' + p.nombre + '.';
}

// Correo al colaborador cuando su líder aprueba (falta Administración). Nunca detiene el proceso.
function avisoAvanceLider_(emp, p, lider, nota, reponerFecha, horasR) {
  try {
    const fecha = (!p.hasta || p.hasta === p.desde) ? fechaTexto_(p.desde) : 'Del ' + fechaTexto_(p.desde) + ' al ' + fechaTexto_(p.hasta);
    const filas = [['Tipo de permiso', p.tipo], ['Fecha', fecha], ['Aprobado por su líder', lider], ['Nota del líder', nota]];
    if (reponerFecha) filas.push(['Reposición', fechaTexto_(reponerFecha) + ' (' + horasR + ' h)']);
    enviarCorreo_({
      to: correo_(p.correo), name: 'App de Marcaje AFC',
      subject: 'Su líder aprobó su permiso: falta Administración (' + p.tipo + ', ' + rangoTxt_(p) + ')',
      htmlBody: plantillaCorreo_({
        titulo: 'Su líder aprobó su permiso', estado: { texto: 'Falta Administración', color: '#00758F' },
        intro: 'Hola ' + (emp && emp.nombre || p.nombre) + ', su solicitud pasó a Administración para la aprobación final. Le avisaremos cuando la decidan.',
        filas: filas, boton: 'Ver en la App de Marcaje', url: urlApp_()
      })
    });
  } catch (err) {
    console.error('No se pudo enviar el aviso al colaborador: ' + err);
  }
}

// Correo al colaborador con la decisión (final, o rechazo del líder). Nunca detiene el proceso.
function confirmarPermiso_(emp, p, estado, quien, respuesta, esLider) {
  try {
    const para = [correo_(p.correo)];
    if (!esLider && p.lider && correo_(p.lider) !== correo_(p.correo)) para.push(correo_(p.lider));
    const ok = estado === 'Aprobado';
    const fecha = (!p.hasta || p.hasta === p.desde) ? fechaTexto_(p.desde) : 'Del ' + fechaTexto_(p.desde) + ' al ' + fechaTexto_(p.hasta);
    const horario = p.horaDesde ? (p.horaDesde + (p.horaHasta ? ' a ' + p.horaHasta : '')) : 'Todo el día';
    const filas = [['Tipo de permiso', p.tipo], ['Fecha', fecha], ['Horario', horario], ['Motivo', String(p.motivo || '').trim()]];
    if (p.revisadoLiderPor && !esLider) filas.push(['Aprobado por su líder', p.revisadoLiderPor + (p.respuestaLider ? ' — ' + p.respuestaLider : '')]);
    if (ok && p.reponerFecha) filas.push(['Reposición', fechaTexto_(p.reponerFecha) + ' (' + p.reponerHoras + ' h)']);
    filas.push([esLider ? 'Rechazado por' : (ok ? 'Aprobado por' : 'Rechazado por'), quien + (esLider ? ' (líder)' : ' (Administración)')]);
    if (respuesta) filas.push(['Comentario', String(respuesta).slice(0, 300)]);
    enviarCorreo_({
      to: para.join(','), name: 'App de Marcaje AFC',
      subject: (ok ? 'Permiso aprobado: ' : 'Permiso rechazado: ') + p.tipo + ' (' + rangoTxt_(p) + ')',
      htmlBody: plantillaCorreo_({
        titulo: ok ? 'Su permiso fue aprobado' : 'Su permiso fue rechazado',
        intro: 'Hola ' + (emp && emp.nombre || p.nombre) + ', ' + (ok
          ? 'su solicitud tiene la aprobación final.' + (p.reponerFecha ? ' Recuerde marcar entrada y salida el día de la reposición.' : '')
          : 'su solicitud no fue aprobada. Si tiene dudas, consulte con ' + (esLider ? 'su líder.' : 'Administración.')),
        estado: ok ? { texto: 'Aprobado', color: '#1E7B45' } : { texto: 'Rechazado', color: '#B3261E' },
        filas: filas, boton: 'Ver en la App de Marcaje', url: urlApp_()
      })
    });
  } catch (err) {
    console.error('No se pudo enviar la confirmación del permiso: ' + err);
  }
}

function guardarEmpleado(tok, d) {
  const a = actor_(tok, ['Admin', 'RRHH']);
  const rol = normRol_(d.rol);
  if (a.rol === 'RRHH' && (rol === 'Admin' || rol === 'RRHH')) throw new Error('Solo un Admin puede asignar el rol ' + rol + '.');
  const correo = correo_(d.correo);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(correo)) throw new Error('Escribe un correo válido.');
  if (!String(d.nombre || '').trim()) throw new Error('Escribe el nombre.');
  const lugar = String(d.lugar || '').trim();
  if (!lugar) throw new Error('Asigna al menos un lugar de trabajo (o "Libre").');
  if (lugaresDe_(lugar) !== LIBRE) {
    const validos = lugares_().map(l => l.nombre.toUpperCase());
    const malos = lugar.split(',').map(s => s.trim()).filter(s => s && validos.indexOf(s.toUpperCase()) < 0);
    if (malos.length) throw new Error('No existe el lugar: ' + malos.join(', '));
  }
  const temporal = String(d.claveTemporal || '');
  if (temporal) validarClave_(temporal);
  let lider = d.lider === undefined ? null : correo_(d.lider);
  if (lider) {
    if (lider === correo) throw new Error('Una persona no puede ser su propio líder.');
    const l = empPorCorreo_(lider);
    if (!l) throw new Error('El líder elegido no está registrado como empleado.');
    if (l.activo === 'NO') throw new Error('El líder elegido está inactivo.');
  }
  const res = lock_(() => {
    const sh = sh_(H.EMP);
    const ex = empPorCorreo_(d.original || correo);
    if (ex && a.rol === 'RRHH' && (ex.rol === 'Admin' || ex.rol === 'RRHH')) throw new Error('Solo un Admin puede modificar a este usuario.');
    if (ex && a.correo && ex.correo === a.correo && ex.rol === 'Admin' && rol !== 'Admin') throw new Error('No puedes quitarte tu propio rol de Admin.');
    if (!ex || correo !== ex.correo) {
      if (empPorCorreo_(correo)) throw new Error('Ya existe un empleado con ese correo.');
    }
    let hash = ex ? ex.hash : '', sal = ex ? ex.sal : '', debe = ex && ex.debeCambiar ? 'SI' : 'NO';
    if (temporal) { sal = id_(); hash = hash_(temporal, sal); debe = 'SI'; }
    if (lider === null) lider = ex ? ex.liderTxt : '';
    const fila = [[correo, String(d.nombre).trim(), String(d.cargo || '').trim(), lugar, d.activo === 'NO' ? 'NO' : 'SI', hash, sal, debe, rol, lider]];
    let horario = d.horario === undefined ? (ex ? ex.horarioTxt : '') : String(d.horario || '').trim();
    if (horario && !/^General$/i.test(horario)) {
      if (!/guarda/i.test(horario) || !hhmm_(horario)) throw new Error('Horario no válido. Usa "General" o "Guarda HH:MM".');
      horario = 'Guarda ' + hhmm_(horario);
    } else horario = '';
    const filaN = ex ? ex.row : sh.getLastRow() + 1;
    writeText_(sh, filaN, fila);
    writeText_(sh, filaN, [[horario]], EMP_COLS.indexOf('Horario') + 1);
    return ex ? 'Empleado actualizado' : 'Empleado agregado';
  });
  // Empleado nuevo y activo: correo de bienvenida con las indicaciones de la app
  if (res === 'Empleado agregado' && d.activo !== 'NO') {
    olvidarMemoria_();
    const nuevo = empPorCorreo_(correo);
    if (nuevo && bienvenida_(nuevo)) return 'Empleado agregado. Se le envió un correo de bienvenida a ' + correo + '.';
  }
  return res;
}

/* ================= Correo de bienvenida ================= */
function bienvenida_(e) {
  try {
    const url = urlApp_(), F = 'Raleway,Segoe UI,Arial,sans-serif';
    const lider = liderDe_(e);
    const x = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    const titulo = t => '<div style="margin:22px 0 8px;font-family:' + F + ';font-size:13px;font-weight:bold;letter-spacing:1px;text-transform:uppercase;color:#00758F">' + t + '</div>';
    const paso = (n, t, d) => '<tr><td style="vertical-align:top;padding:6px 12px 6px 0;width:30px"><div style="width:26px;height:26px;line-height:26px;border-radius:13px;background:#0A2240;color:#FFFFFF;text-align:center;font-family:' + F + ';font-size:13px;font-weight:bold">' + n + '</div></td>' +
      '<td style="padding:6px 0;font-family:' + F + ';font-size:15px;line-height:1.5;color:#414042"><b style="color:#0A2240">' + t + '</b><br>' + d + '</td></tr>';
    const punto = t => '<tr><td style="vertical-align:top;padding:4px 10px 4px 0;color:#00758F;font-size:16px;font-weight:bold">✓</td><td style="padding:4px 0;font-family:' + F + ';font-size:15px;line-height:1.5;color:#414042">' + t + '</td></tr>';
    const libre = lugaresDe_(e.lugar) === LIBRE;
    const bloque =
      titulo('¿Para qué sirve?') +
      '<table role="presentation" cellpadding="0" cellspacing="0">' +
        punto('<b>Marcar su entrada y salida</b> desde el celular' + (libre ? '.' : ', estando en su lugar de trabajo (la app verifica la ubicación por GPS).')) +
        punto('<b>Ver su historial</b> de marcas y horas trabajadas.') +
        punto('<b>Pedir permisos</b> (citas, vacaciones, trámites) y ver si fueron aprobados.') +
        punto('<b>Recibir recordatorios</b> si se le olvida marcar.') +
        punto('Funciona aunque no haya señal: la marca se guarda y se envía al volver el internet.') +
      '</table>' +
      titulo('Cómo empezar') +
      '<table role="presentation" cellpadding="0" cellspacing="0">' +
        paso(1, 'Abra la app en su celular', 'Use el botón de abajo o este enlace: <a href="' + x(url) + '" style="color:#00758F">' + x(url.replace(/^https:\/\//, '')) + '</a>') +
        paso(2, 'Entre con su cuenta de Microsoft', 'Toque <b>"Entrar con Microsoft"</b> y use su correo de trabajo <b>' + x(e.correo) + '</b> con la misma contraseña de su Outlook.') +
        paso(3, 'Instálela como app', '<b>Android (Chrome):</b> menú ⋮ → <i>Instalar app</i> o <i>Agregar a pantalla principal</i>.<br><b>iPhone (Safari):</b> botón Compartir → <i>Agregar a inicio</i>.') +
        paso(4, 'Permita la ubicación y los recordatorios', 'Cuando la app lo pida, toque <b>Permitir</b> la ubicación. En la pestaña <b>Cuenta</b> active los recordatorios.') +
        paso(5, 'Marque su entrada', 'En la pestaña <b>Marcar</b>, toque el botón grande al llegar y al salir.') +
      '</table>';
    const filas = [['Su correo', e.correo], ['Lugar de trabajo', libre ? 'Libre (puede marcar desde cualquier lugar)' : e.lugar], ['Cargo', e.cargo], ['Su líder', lider ? lider.nombre : '']];
    enviarCorreo_({
      to: e.correo, name: 'App de Marcaje AFC',
      subject: 'Bienvenido a la App de Marcaje de Amigos for Christ',
      htmlBody: plantillaCorreo_({
        titulo: 'Bienvenido, ' + String(e.nombre).split(' ')[0],
        estado: { texto: 'Nuevo usuario', color: '#00758F' },
        intro: 'Ya tiene acceso a la App de Marcaje de Amigos for Christ, donde registrará su asistencia y pedirá sus permisos. Aquí le explicamos cómo empezar.',
        filas: filas, bloque: bloque, boton: 'Abrir la App de Marcaje', url: url,
        nota: '¿Dudas o problemas para entrar? Consulte con ' + (lider ? 'su líder (' + lider.nombre + ') o con ' : '') + 'Administración.'
      })
    });
    // Marca la fecha de envío (columna Bienvenida)
    const sh = sh_(H.EMP), col = EMP_COLS.indexOf('Bienvenida') + 1;
    if (e.row && col > 0) writeText_(sh, e.row, [[ahora_()]], col);
    return true;
  } catch (err) {
    console.error('No se pudo enviar la bienvenida a ' + e.correo + ': ' + err);
    return false;
  }
}

// Botón "Reenviar bienvenida" del panel de Empleados
function enviarBienvenida(tok, correo) {
  actor_(tok, ['Admin', 'RRHH']);
  const e = empPorCorreo_(correo_(correo));
  if (!e) throw new Error('No se encontró ese empleado.');
  if (e.activo === 'NO') throw new Error('El empleado está inactivo.');
  if (!bienvenida_(e)) throw new Error('No se pudo enviar el correo. Revisa diagnosticoCorreo.');
  return 'Correo de bienvenida enviado a ' + e.correo + '.';
}

// Ejecutar desde el editor: envía la bienvenida a los empleados activos que nunca la recibieron
// (por ejemplo, los que se cargaron pegándolos en la hoja). Hasta 150 por ejecución.
function enviarBienvenidaPendientes() {
  setup_(); olvidarMemoria_();
  const col = EMP_COLS.indexOf('Bienvenida');
  const sh = sh_(H.EMP), v = sh.getDataRange().getDisplayValues();
  let n = 0, faltan = 0;
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0] || String(v[i][4]).toUpperCase() === 'NO' || v[i][col]) continue;
    if (n >= 150) { faltan++; continue; }
    const e = empPorCorreo_(correo_(v[i][0]));
    if (e && bienvenida_(e)) n++;
  }
  Logger.log('Bienvenidas enviadas: ' + n + (faltan ? '. Faltan ' + faltan + ': vuelve a ejecutar.' : '. No queda nadie pendiente.'));
}

function guardarLugar(tok, l) {
  actor_(tok, ['Admin']);
  const nombre = String(l.nombre || '').trim();
  const lat = Number(l.lat), lng = Number(l.lng), radio = Math.round(Number(l.radio));
  if (!nombre || nombre.indexOf(',') >= 0) throw new Error('Escribe un nombre para el lugar (sin comas).');
  if (nombre.toUpperCase() === LIBRE) throw new Error('"Libre" es un nombre reservado.');
  if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180 || (!lat && !lng)) throw new Error('Coordenadas no válidas.');
  if (!(radio >= 20 && radio <= 5000)) throw new Error('El radio debe estar entre 20 y 5000 metros.');
  return lock_(() => {
    const sh = sh_(H.LUG);
    const v = sh.getDataRange().getDisplayValues();
    const buscar = String(l.original || nombre).toUpperCase();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]).trim().toUpperCase() === buscar) {
        writeText_(sh, i + 1, [[nombre, lat.toFixed(6), lng.toFixed(6), radio]]);
        return 'Lugar actualizado';
      }
    }
    writeText_(sh, sh.getLastRow() + 1, [[nombre, lat.toFixed(6), lng.toFixed(6), radio]]);
    return 'Lugar agregado';
  });
}

function cambiarPinAdmin(tok, nuevo) {
  actor_(tok, ['Admin']);
  if (!/^\d{4,8}$/.test(String(nuevo || ''))) throw new Error('El PIN debe tener de 4 a 8 números.');
  const sh = sh_(H.CFG);
  const v = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === 'PIN_ADMIN') { writeText_(sh, i + 1, [[nuevo]], 2); return 'PIN de administrador cambiado'; }
}

/* ================= Reportes (solo Admin) ================= */
const TIPOS_REPORTE = {
  resumen: 'Resumen por empleado',
  marcas: 'Detalle de marcas',
  puntualidad: 'Puntualidad y ausencias',
  incompletas: 'Marcas sin salida',
  permisos: 'Permisos'
};

// Filtro de lugar: '' = todos, 'LIBRE' = empleados libres, o el nombre de un lugar
function enLugar_(lugarEmp, filtro) {
  if (!filtro) return true;
  const f = String(filtro).trim().toUpperCase();
  const ls = String(lugarEmp || '').split(',').map(x => x.trim().toUpperCase());
  return ls.indexOf(f) >= 0;
}

function generarReporte_(a, tipo, desde, hasta, lugar) {
  if (!TIPOS_REPORTE[tipo]) throw new Error('Tipo de reporte no válido.');
  if (!desde || !hasta || hasta < desde) throw new Error('Revisa el rango de fechas.');
  const emps = {};
  empleados_().filter(e => enAlcance_(a, e.lugar) && enLugar_(e.lugar, lugar)).forEach(e => emps[e.correo] = e);
  const titulo = TIPOS_REPORTE[tipo] + ' del ' + desde + ' al ' + hasta + (lugar ? ' (' + lugar + ')' : '');
  // Lee solo hasta la columna que el reporte necesita (Observación = 15; el resumen solo hasta Horas = 7)
  const marcas = () => {
    const sh = sh_(H.MAR), last = sh.getLastRow();
    if (last < 2) return [];
    const cols = tipo === 'resumen' ? 7 : 15;
    return sh.getRange(2, 1, last - 1, cols).getDisplayValues().filter(r => r[1] >= desde && r[1] <= hasta && emps[correo_(r[2])]);
  };

  if (tipo === 'marcas') {
    return { titulo: titulo, encabezados: ['Fecha', 'Empleado', 'Correo', 'Entrada oficial', 'Entrada', 'Minutos tarde', 'Salida', 'Horas', 'Lugar', 'Metros entrada', 'Metros salida', 'Observación'],
      filas: marcas().map(r => { const e = emps[correo_(r[2])], hor = horarioDe_(e), t = r[4] ? minutosTarde_(hor, r[4]) : 0;
        return [r[1], e.nombre, correo_(r[2]), hor.inicio, r[4], t || '', r[5], r[6] ? Number(r[6]) : '', r[13], r[9], r[12], r[14] || '']; }) };
  }
  if (tipo === 'puntualidad') {
    const P = puntualidad_(Object.keys(emps).map(c => emps[c]), desde, hasta);
    return { titulo: titulo, encabezados: ['Empleado', 'Correo', 'Lugar', 'Horario', 'Días con marca', 'Llegadas tarde', 'Minutos tarde', 'Puntualidad %', 'Ausencias sin permiso', 'Horas trabajadas'],
      filas: Object.keys(P).map(c => { const x = P[c];
        return [x.e.nombre, c, x.e.lugar, x.hor.texto, x.dias, x.tardes, x.minutos, x.puntualidad === null ? '' : x.puntualidad, x.hor.tipo === 'turno' ? 'No aplica (turnos)' : x.ausencias, x.horas]; })
        .sort((p, q) => String(p[0]).localeCompare(String(q[0]))) };
  }
  if (tipo === 'incompletas') {
    return { titulo: titulo, encabezados: ['Fecha', 'Empleado', 'Correo', 'Entrada', 'Lugar'],
      filas: marcas().filter(r => !r[5]).map(r => [r[1], emps[correo_(r[2])].nombre, correo_(r[2]), r[4], r[13]]) };
  }
  if (tipo === 'permisos') {
    return { titulo: titulo, encabezados: ['Solicitado', 'Empleado', 'Correo', 'Tipo', 'Desde', 'Hasta', 'Hora inicio', 'Hora fin', 'Motivo', 'Estado',
        'Líder', 'Líder revisó el', 'Nota del líder', 'Reponer el', 'Horas a reponer', 'Respuesta', 'Revisado por', 'Revisado el'],
      filas: rows_(H.PER).filter(r => r[5] <= hasta && r[6] >= desde && emps[correo_(r[2])])
        .map(r => [r[1], emps[correo_(r[2])].nombre, correo_(r[2]), r[4], r[5], r[6], r[7], r[8], r[9], r[10],
          r[16] || r[14] || '', r[15] || '', r[17] || '', r[18] || '', r[19] ? Number(r[19]) : '', r[11], r[13] || '', r[12]]) };
  }
  // resumen
  const acc = {};
  Object.keys(emps).forEach(c => acc[c] = { e: emps[c], dias: 0, horas: 0, inc: 0, perm: 0 });
  marcas().forEach(r => {
    const x = acc[correo_(r[2])];
    x.dias++;
    if (r[5]) x.horas += Number(r[6]) || 0; else x.inc++;
  });
  rows_(H.PER).filter(r => r[10] === 'Aprobado' && r[5] <= hasta && r[6] >= desde).forEach(r => {
    const x = acc[correo_(r[2])]; if (x) x.perm++;
  });
  const filas = Object.keys(acc).map(c => {
    const x = acc[c], completos = x.dias - x.inc;
    return [x.e.nombre, c, x.e.lugar, x.dias, Math.round(x.horas * 100) / 100,
      completos ? Math.round(x.horas / completos * 100) / 100 : 0, x.inc, x.perm];
  }).sort((p, q) => String(p[0]).localeCompare(String(q[0])));
  return { titulo: titulo, encabezados: ['Empleado', 'Correo', 'Lugar', 'Días con marca', 'Horas totales', 'Promedio horas/día', 'Sin salida', 'Permisos aprobados'], filas: filas };
}

function reporte(tok, desde, hasta, tipo, lugar) {
  const a = actor_(tok, ['Admin']);
  return generarReporte_(a, tipo || 'resumen', desde, hasta, lugar || '');
}

// Crea el reporte como hoja de Google en la carpeta "Marcaje - Reportes"
function reporteADrive(tok, desde, hasta, tipo, lugar) {
  const a = actor_(tok, ['Admin']);
  const r = generarReporte_(a, tipo || 'resumen', desde, hasta, lugar || '');
  const ss = SpreadsheetApp.create(r.titulo);
  const sh = ss.getSheets()[0];
  sh.setName('Reporte');
  const datos = [r.encabezados].concat(r.filas);
  sh.getRange(1, 1, datos.length, r.encabezados.length).setValues(datos);
  sh.getRange(1, 1, 1, r.encabezados.length).setFontWeight('bold').setBackground('#0A2240').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, r.encabezados.length);
  const archivo = DriveApp.getFileById(ss.getId());
  archivo.moveTo(carpeta_('CARPETA_REPORTES', 'Marcaje - Reportes'));
  if (a.correo) { try { archivo.addEditor(a.correo); } catch (e) { /* el correo no es cuenta de Google */ } }
  return { url: ss.getUrl(), filas: r.filas.length };
}

/* ================= Respaldo mensual ================= */
// ¿La cuenta que ejecuta puede escribir en esta carpeta? (las carpetas viejas pueden ser de otra cuenta)
function puedoEscribir_(f) {
  try {
    const yo = Session.getEffectiveUser().getEmail();
    if (f.getOwner() && f.getOwner().getEmail() === yo) return true;
    const acc = f.getAccess(yo);
    return acc === DriveApp.Permission.EDIT || acc === DriveApp.Permission.OWNER;
  } catch (e) { return false; }
}
// Carpeta principal "Marcaje" de la cuenta dueña (si existe); ahí se crean las subcarpetas nuevas
function carpetaMarcaje_() {
  const p = props_(), id = p.getProperty('CARPETA_MARCAJE');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed() && puedoEscribir_(f)) return f; } catch (e) {} }
  try {
    const it = DriveApp.getFoldersByName('Marcaje');
    while (it.hasNext()) { const f = it.next(); if (!f.isTrashed() && puedoEscribir_(f)) { p.setProperty('CARPETA_MARCAJE', f.getId()); return f; } }
  } catch (e) {}
  return null;
}
function carpeta_(prop, nombre) {
  const p = props_(), id = p.getProperty(prop);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed() && puedoEscribir_(f)) return f; } catch (e) {} }
  const madre = carpetaMarcaje_();
  const f = madre ? madre.createFolder(nombre) : DriveApp.createFolder(nombre);
  p.setProperty(prop, f.getId());
  return f;
}

// Ejecutar desde el editor si fallan reportes o respaldos: prueba cada paso con Drive y dice cuál falla
function diagnosticoDrive() {
  const yo = Session.getEffectiveUser().getEmail(), paso = (t, fn) => {
    try { const r = fn(); Logger.log('OK   ' + t + (r ? ': ' + r : '')); return true; }
    catch (e) { Logger.log('FALLA ' + t + ': ' + e.message); return false; } };
  Logger.log('Cuenta que ejecuta: ' + yo);
  paso('Leer la base de datos', () => { const f = DriveApp.getFileById(ss_().getId()); return f.getName() + ' (dueño: ' + f.getOwner().getEmail() + ')'; });
  paso('Carpeta "Marcaje"', () => { const m = carpetaMarcaje_(); return m ? m.getName() + ' (se usará para las carpetas nuevas)' : 'no hay; las carpetas se crean en Mi unidad'; });
  ['CARPETA_REPORTES', 'CARPETA_RESPALDOS'].forEach(k => paso('Carpeta guardada ' + k, () => {
    const id = props_().getProperty(k); if (!id) return 'ninguna (se creará)';
    const f = DriveApp.getFolderById(id); return f.getName() + ' | dueño: ' + f.getOwner().getEmail() + ' | puedo escribir: ' + (puedoEscribir_(f) ? 'sí' : 'NO, se creará otra');
  }));
  paso('Crear y mover un archivo de prueba', () => { const t = SpreadsheetApp.create('Prueba Marcaje (se borra sola)'); const f = DriveApp.getFileById(t.getId());
    f.moveTo(carpeta_('CARPETA_REPORTES', 'Marcaje - Reportes')); f.setTrashed(true); return 'bien'; });
  paso('Copiar la base (respaldo)', () => { const c = DriveApp.getFileById(ss_().getId()).makeCopy('Prueba respaldo (se borra sola)', carpeta_('CARPETA_RESPALDOS', 'Marcaje - Respaldos')); c.setTrashed(true); return 'bien'; });
}

// La ejecuta el activador automático el día 1 de cada mes (y el botón "Hacer respaldo ahora")
function respaldoMensual() {
  SpreadsheetApp.flush();
  const carpeta = carpeta_('CARPETA_RESPALDOS', 'Marcaje - Respaldos');
  const nombre = 'Respaldo Marcaje ' + Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HHmm');
  const copia = DriveApp.getFileById(ss_().getId()).makeCopy(nombre, carpeta);
  props_().setProperty('ULTIMO_RESPALDO', ahora_() + '|' + copia.getUrl());
  // Conserva solo los últimos N respaldos (Config: RESPALDOS_A_GUARDAR, 12 por defecto)
  const guardar = Number(cfg_('RESPALDOS_A_GUARDAR')) || 12;
  const lista = [], it = carpeta.getFiles();
  while (it.hasNext()) lista.push(it.next());
  lista.sort((x, y) => y.getDateCreated() - x.getDateCreated());
  lista.slice(guardar).forEach(f => f.setTrashed(true));
  return copia.getUrl();
}

function respaldoActivo_() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'respaldoMensual');
}

function activarRespaldo_() {
  if (respaldoActivo_()) return;
  ScriptApp.newTrigger('respaldoMensual').timeBased().onMonthDay(1).atHour(2).create();
}

function estadoRespaldo(tok) {
  actor_(tok, ['Admin']);
  const u = props_().getProperty('ULTIMO_RESPALDO') || '';
  const idc = props_().getProperty('CARPETA_RESPALDOS');
  return { activo: respaldoActivo_(), ultimo: u.split('|')[0] || '', urlUltimo: u.split('|')[1] || '',
    urlCarpeta: idc ? 'https://drive.google.com/drive/folders/' + idc : '' };
}

function respaldarAhora(tok) {
  actor_(tok, ['Admin']);
  return respaldoMensual();
}

function activarRespaldoMensual(tok) {
  actor_(tok, ['Admin']);
  activarRespaldo_();
  return 'Respaldo automático activado: el día 1 de cada mes a las 2 a. m.';
}

function obtenerEmpresa() { return cfg_('EMPRESA'); }

/* Ejecuta esto una vez desde el editor: autoriza correos y Drive, y activa el respaldo mensual */
/* ================= Envío de correos =================
 * Los correos salen desde CORREO_REMITENTE (hoja Config, por defecto dt@amigosforchrist.org).
 * Para eso esa dirección debe estar agregada como "Enviar como" (alias) en el Gmail de la cuenta dueña del script.
 * Si todavía no lo está, el correo sale desde la cuenta dueña, con "Responder a" = CORREO_REMITENTE.
 */
function remitente_() { return correo_(cfg_('CORREO_REMITENTE')); }
function aliasDisponible_(r) {
  if (!r) return false;
  const k = 'ALIAS_' + r, cc = cache_(), v = cc.get(k);
  if (v) return v === '1';
  let ok = false;
  try { ok = GmailApp.getAliases().map(correo_).indexOf(r) >= 0; } catch (e) { console.error('No se pudieron leer los alias de Gmail: ' + e); }
  cc.put(k, ok ? '1' : '0', 3600);
  return ok;
}
/* --- Envío por Microsoft 365 (Graph), desde el buzón CORREO_REMITENTE ---
 * Propiedades del script: GRAPH_CLIENT_ID y GRAPH_SECRET (la app de Entra) y, opcional, GRAPH_TENANT.
 * La app de Entra NO lleva Mail.Send en "Permisos de API": el permiso se da en Exchange (RBAC para aplicaciones)
 * limitado al buzón del remitente, para que no pueda enviar como nadie más.
 */
const TENANT_AFC = '3df804dd-19d4-414d-aea4-d693b7b73b45';
function graphConfigurado_() { const p = props_(); return !!(p.getProperty('GRAPH_CLIENT_ID') && p.getProperty('GRAPH_SECRET')); }
const SCOPES_CORREO = 'offline_access https://graph.microsoft.com/User.Read https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/Mail.Send.Shared https://graph.microsoft.com/Mail.ReadWrite';
const SCOPES_CORREO_V1 = 'offline_access https://graph.microsoft.com/User.Read https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/Mail.Send.Shared';
// Permisos que se aceptaron al conectar (si se conectó antes de agregar Mail.ReadWrite, se siguen usando los de antes)
function scopesConectados_() { return props_().getProperty('GRAPH_SCOPES') || SCOPES_CORREO_V1; }
function puedeOrdenarCarpetas_() { return !!props_().getProperty('GRAPH_REFRESH') && /Mail\.ReadWrite/i.test(scopesConectados_()); }
// Propiedad interna que marca los correos de esta app en el buzón (para encontrarlos en Elementos enviados)
const PROP_APP_AFC = 'String {6a1f3c2e-8b4d-4e7a-9c1b-2d5e7f9a0b3c} Name AfcApp';
// URL /exec de esta implementación (debe estar registrada en Entra como URI de redirección "Web")
function urlRegresoMs_() {
  return props_().getProperty('GRAPH_REDIRECT') || 'https://script.google.com/macros/s/AKfycbyJUuwkbhTXz-vnFaIMnzZpiLM47KFOcBOEFqNC_wrTnT3hxKyRWtXDoLgX5344pItA/exec';
}
function pedirTokenMs_(datos) {
  const p = props_(), tenant = p.getProperty('GRAPH_TENANT') || TENANT_AFC;
  datos.client_id = p.getProperty('GRAPH_CLIENT_ID'); datos.client_secret = p.getProperty('GRAPH_SECRET');
  const res = UrlFetchApp.fetch('https://login.microsoftonline.com/' + tenant + '/oauth2/v2.0/token', { method: 'post', muteHttpExceptions: true, payload: datos });
  const j = JSON.parse(res.getContentText() || '{}');
  if (!j.access_token) throw new Error('Microsoft no dio el token (' + res.getResponseCode() + '): ' + (j.error_description || j.error || '').split('\n')[0]);
  return j;
}
function tokenGraph_() {
  const cc = cache_(), t = cc.get('GRAPH_TOKEN');
  if (t) return t;
  const p = props_(), refresh = p.getProperty('GRAPH_REFRESH');
  let j;
  if (refresh) {
    // Modo cuenta conectada: el permiso es solo de esa cuenta (no hace falta PowerShell de Exchange)
    j = pedirTokenMs_({ grant_type: 'refresh_token', refresh_token: refresh, scope: scopesConectados_() });
    if (j.refresh_token) p.setProperty('GRAPH_REFRESH', j.refresh_token);
  } else {
    j = pedirTokenMs_({ grant_type: 'client_credentials', scope: 'https://graph.microsoft.com/.default' });
  }
  cc.put('GRAPH_TOKEN', j.access_token, Math.max(60, Math.min(3000, (Number(j.expires_in) || 3600) - 300)));
  return j.access_token;
}

// PASO ÚNICO: ejecutar desde el editor y abrir el enlace del registro. Entrar con la cuenta dt@ (o con una que tenga
// permiso "Enviar como" sobre dt@). Al terminar, la página dice "Correo conectado".
function conectarCorreoMicrosoft() {
  const p = props_();
  if (!p.getProperty('GRAPH_CLIENT_ID') || !p.getProperty('GRAPH_SECRET')) throw new Error('Primero agrega GRAPH_CLIENT_ID y GRAPH_SECRET en las propiedades del script.');
  const estado = Utilities.getUuid();
  cache_().put('MS_ESTADO_' + estado, '1', 900);
  const url = 'https://login.microsoftonline.com/' + (p.getProperty('GRAPH_TENANT') || TENANT_AFC) + '/oauth2/v2.0/authorize' +
    '?client_id=' + encodeURIComponent(p.getProperty('GRAPH_CLIENT_ID')) + '&response_type=code&response_mode=query' +
    '&redirect_uri=' + encodeURIComponent(urlRegresoMs_()) + '&scope=' + encodeURIComponent(SCOPES_CORREO) +
    '&state=' + estado + '&prompt=select_account&login_hint=' + encodeURIComponent(remitente_());
  Logger.log('Abre este enlace (vale 15 minutos) y entra con ' + remitente_() + ':\n' + url);
  Logger.log('URI de redirección que debe estar en Entra (Autenticación > Web): ' + urlRegresoMs_());
  return url;
}
function regresoMicrosoftCorreo_(q) {
  const pag = (t, ok) => HtmlService.createHtmlOutput('<div style="font-family:Arial,sans-serif;max-width:480px;margin:40px auto;padding:24px;border-radius:12px;background:' +
    (ok ? '#E6F2EC' : '#FBEAEA') + '"><h2 style="color:#0A2240">' + (ok ? 'Correo conectado' : 'No se pudo conectar') + '</h2><p>' + t + '</p></div>').setTitle('Correo de la app');
  const x = s => String(s || '').replace(/[&<>"]/g, '');
  if (!cache_().get('MS_ESTADO_' + q.state)) return pag('El enlace venció o ya se usó. Vuelve a ejecutar conectarCorreoMicrosoft.', false);
  cache_().remove('MS_ESTADO_' + q.state);
  if (q.error) return pag(x(q.error_description || q.error), false);
  try {
    const j = pedirTokenMs_({ grant_type: 'authorization_code', code: q.code, redirect_uri: urlRegresoMs_(), scope: SCOPES_CORREO });
    if (!j.refresh_token) return pag('Microsoft no entregó el permiso permanente (offline_access).', false);
    const yo = JSON.parse(UrlFetchApp.fetch('https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName',
      { headers: { Authorization: 'Bearer ' + j.access_token }, muteHttpExceptions: true }).getContentText() || '{}');
    const p = props_();
    p.setProperty('GRAPH_REFRESH', j.refresh_token);
    p.setProperty('GRAPH_CUENTA', correo_(yo.mail || yo.userPrincipalName || ''));
    p.setProperty('GRAPH_SCOPES', /Mail\.ReadWrite/i.test(j.scope || '') ? SCOPES_CORREO : SCOPES_CORREO_V1);
    p.deleteProperty('OUTLOOK_CARPETA_ID');
    cache_().remove('GRAPH_TOKEN');
    return pag('La app enviará los correos desde ' + x(remitente_()) + ' usando la cuenta ' + x(yo.mail || yo.userPrincipalName) + '. Ya puedes cerrar esta página y ejecutar probarRemitente.', true);
  } catch (err) {
    return pag(x(err.message), false);
  }
}
function enviarGraph_(r, m) {
  const para = String(m.to).split(/[,;\s]+/).filter(Boolean).map(a => ({ emailAddress: { address: a } }));
  const p = props_(), delegado = !!p.getProperty('GRAPH_REFRESH'), cuenta = correo_(p.getProperty('GRAPH_CUENTA') || '');
  const msg = { subject: m.subject, body: { contentType: 'HTML', content: m.htmlBody }, toRecipients: para,
    internetMessageHeaders: [{ name: 'X-AFC-App', value: 'Marcaje' }],   // encabezado para reglas de correo
    singleValueExtendedProperties: [{ id: PROP_APP_AFC, value: 'Marcaje' }] };   // marca para mover la copia enviada
  if (delegado && cuenta && cuenta !== r) msg.from = { emailAddress: { address: r } };   // "Enviar como" dt@ desde otra cuenta
  const url = delegado ? 'https://graph.microsoft.com/v1.0/me/sendMail' : 'https://graph.microsoft.com/v1.0/users/' + encodeURIComponent(r) + '/sendMail';
  const enviar = () => UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + tokenGraph_() },
    payload: JSON.stringify({ message: msg, saveToSentItems: true })
  });
  let res = enviar();
  if (res.getResponseCode() === 400) {   // si Microsoft no acepta las marcas internas, se envía sin ellas
    delete msg.singleValueExtendedProperties; delete msg.internetMessageHeaders;
    res = enviar();
  }
  const code = res.getResponseCode();
  if (code === 401) cache_().remove('GRAPH_TOKEN');
  if (code !== 202) {
    let msg = ''; try { msg = (JSON.parse(res.getContentText()).error || {}).message || ''; } catch (e) {}
    throw new Error('Microsoft 365 no envió el correo (' + code + '): ' + msg);
  }
}
/* --- Ordenar en Outlook: mover las copias enviadas a la carpeta "Marcaje" del buzón (Bandeja de entrada > Marcaje) ---
 * Requiere el permiso delegado Mail.ReadWrite y haber vuelto a ejecutar conectarCorreoMicrosoft.
 * Corre solo cada 10 minutos (desde revisarRecordatorios). Nombre de la carpeta: Config CARPETA_OUTLOOK. */
function graphGet_(url) {
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + tokenGraph_() }, muteHttpExceptions: true });
  if (res.getResponseCode() >= 300) throw new Error('Graph ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  return JSON.parse(res.getContentText() || '{}');
}
function graphPost_(url, cuerpo) {
  const res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(cuerpo || {}),
    headers: { Authorization: 'Bearer ' + tokenGraph_() }, muteHttpExceptions: true });
  if (res.getResponseCode() >= 300) throw new Error('Graph ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  return JSON.parse(res.getContentText() || '{}');
}
function carpetaOutlook_() {
  const p = props_(), id = p.getProperty('OUTLOOK_CARPETA_ID');
  if (id) return id;
  const nombre = String(cfg_('CARPETA_OUTLOOK') || 'Marcaje').trim();
  const g = 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/childFolders';
  const hay = graphGet_(g + '?$top=100&$select=id,displayName').value || [];
  let f = hay.find(x => String(x.displayName).toLowerCase() === nombre.toLowerCase());
  if (!f) f = graphPost_(g, { displayName: nombre });
  p.setProperty('OUTLOOK_CARPETA_ID', f.id);
  return f.id;
}
function moverEnviadosOutlook_() {
  if (!graphConfigurado_() || !puedeOrdenarCarpetas_()) return 0;
  const destino = carpetaOutlook_();
  const filtro = encodeURIComponent("singleValueExtendedProperties/Any(ep: ep/id eq '" + PROP_APP_AFC + "' and ep/value eq 'Marcaje')");
  const lista = graphGet_('https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages?$top=50&$select=id&$filter=' + filtro).value || [];
  let n = 0;
  lista.forEach(m => { try { graphPost_('https://graph.microsoft.com/v1.0/me/messages/' + m.id + '/move', { destinationId: destino }); n++; } catch (e) { console.error(e.message); } });
  return n;
}
// Ejecutar desde el editor para probar: crea la carpeta si falta y mueve las copias enviadas que haya
function probarCarpetaOutlook() {
  if (!puedeOrdenarCarpetas_()) { Logger.log('FALTA: agrega el permiso delegado Mail.ReadWrite en Entra, concede el consentimiento y vuelve a ejecutar conectarCorreoMicrosoft.'); return; }
  try {
    props_().deleteProperty('OUTLOOK_CARPETA_ID');
    Logger.log('Carpeta lista: Bandeja de entrada > ' + (cfg_('CARPETA_OUTLOOK') || 'Marcaje'));
    Logger.log('OK: se movieron ' + moverEnviadosOutlook_() + ' correos enviados a esa carpeta. Los próximos se moverán solos cada 10 minutos.');
  } catch (e) { Logger.log('FALLA: ' + e.message); }
}

// Cupo de correos: por Microsoft 365 el límite es el de Exchange, no el de Google
function cupoCorreo_() { return graphConfigurado_() ? 10000 : MailApp.getRemainingDailyQuota(); }

function enviarCorreo_(m) {
  // Todos los asuntos empiezan con el prefijo de la app (Config: PREFIJO_CORREO), para ordenarlos con reglas de Outlook
  const pre = String(cfg_('PREFIJO_CORREO') || '').trim();
  if (pre && String(m.subject).indexOf(pre) !== 0) m = Object.assign({}, m, { subject: pre + ' ' + m.subject });
  const r = remitente_();
  if (r && graphConfigurado_()) {
    try { enviarGraph_(r, m); return; }
    catch (e) { console.error('Envío por Microsoft 365 falló, se usa Google: ' + e.message); }
  }
  let yo = '';
  try { yo = correo_(Session.getEffectiveUser().getEmail()); } catch (e) {}
  if (r && r === yo) { MailApp.sendEmail(m); return; }   // la cuenta dueña ya es el remitente
  if (r && aliasDisponible_(r)) {
    GmailApp.sendEmail(m.to, m.subject, 'Abre este correo en un programa que muestre HTML.', { htmlBody: m.htmlBody, name: m.name, from: r, replyTo: r });
  } else {
    if (r) console.warn('El correo salió desde la cuenta dueña: ' + r + ' no está configurado como "Enviar como" en Gmail.');
    MailApp.sendEmail(r ? Object.assign({ replyTo: r }, m) : m);
  }
}
// Ejecutar desde el editor para comprobar el remitente: muestra los alias y envía un correo de prueba a la cuenta dueña.
function probarRemitente() {
  setup_();
  const r = remitente_(), yo = Session.getEffectiveUser().getEmail();
  let alias = [];
  try { alias = GmailApp.getAliases(); } catch (e) {}
  cache_().remove('ALIAS_' + r);
  Logger.log('Remitente configurado: ' + (r || '(ninguno)'));
  if (graphConfigurado_()) {
    try { cache_().remove('GRAPH_TOKEN'); enviarGraph_(r, { to: yo, subject: 'Prueba de remitente (Microsoft 365)', htmlBody: '<p>Prueba enviada por Microsoft 365 desde ' + r + '.</p>' });
      Logger.log('OK: Microsoft 365 envió el correo de prueba desde ' + r + ' a ' + yo + '. Así saldrán todos los correos.'); return; }
    catch (e) { Logger.log('FALLA Microsoft 365: ' + e.message); }
  } else Logger.log('Microsoft 365 no configurado (faltan GRAPH_CLIENT_ID y GRAPH_SECRET en las propiedades del script).');
  Logger.log('Alias "Enviar como" de ' + yo + ': ' + (alias.length ? alias.join(', ') : '(ninguno)'));
  Logger.log(r === correo_(yo) || aliasDisponible_(r) ? 'OK: los correos saldrán desde ' + r : 'FALTA: agrega ' + r + ' como "Enviar como" en Gmail; mientras tanto saldrán desde ' + yo + ' con Responder a ' + r);
  enviarCorreo_({ to: yo, name: 'Control de asistencia', subject: 'Prueba de remitente', htmlBody: '<p>Prueba del remitente de la app de marcaje.</p>' });
  Logger.log('Correo de prueba enviado a ' + yo + '. Revisa el campo "De".');
}

function autorizar() {
  setup_();
  activarRespaldo_();
  activarRecordatorios_();
  Logger.log('Recordatorios activos: ' + recordatoriosActivos_() + ' | Firebase configurado: ' + !!props_().getProperty('FCM_CUENTA_SERVICIO'));
  Logger.log('Respaldo mensual activo: ' + respaldoActivo_());
  Logger.log('Hoja de datos: ' + ss_().getUrl());
  Logger.log('Correos restantes hoy: ' + MailApp.getRemainingDailyQuota());
}

/* ================= Recordatorios por notificación (Firebase Cloud Messaging) =================
 * Configuración (una sola vez):
 *  - Propiedad del script FCM_CUENTA_SERVICIO: el JSON completo de la cuenta de servicio de Firebase.
 *  - Hoja Config: DIAS_LABORALES (1 = lunes ... 7 = domingo), AVISOS_ENTRADA, AVISOS_SALIDA (horas HH:mm),
 *    FERIADOS (fechas yyyy-MM-dd separadas por coma).
 * El activador revisarRecordatorios corre cada 5 minutos y envía cada aviso una sola vez al día:
 *  - Avisos de entrada: solo a quien no ha marcado entrada ni tiene un permiso aprobado hoy.
 *  - Aviso de salida: solo a quien marcó entrada y todavía no marca salida.
 */
function registrarDispositivo(token, pushToken, plataforma) {
  const e = sesionEmp_(token);
  pushToken = String(pushToken || '').trim();
  if (pushToken.length < 20 || pushToken.length > 4096) throw new Error('Identificador de notificaciones no válido.');
  return lock_(() => {
    const sh = sh_(H.DIS);
    const v = sh.getDataRange().getDisplayValues();
    const fila = [[e.correo, pushToken, String(plataforma || '').slice(0, 40), ahora_()]];
    for (let i = 1; i < v.length; i++) if (v[i][1] === pushToken) { writeText_(sh, i + 1, fila); return 'Recordatorios activados.'; }
    writeText_(sh, sh.getLastRow() + 1, fila);
    return 'Recordatorios activados.';
  });
}

function quitarDispositivo(token, pushToken) {
  sesionEmp_(token);
  borrarDispositivos_([String(pushToken || '')]);
  return 'Recordatorios desactivados en este teléfono.';
}

function dispositivos_() {
  const mapa = {};
  rows_(H.DIS).forEach(r => { const c = correo_(r[0]); if (c && r[1]) (mapa[c] = mapa[c] || []).push(r[1]); });
  return mapa;
}

function borrarDispositivos_(tokens) {
  if (!tokens.length) return;
  lock_(() => {
    const sh = sh_(H.DIS), last = sh.getLastRow();
    if (last < 2) return;
    const v = sh.getRange(2, 1, last - 1, 4).getDisplayValues();
    const quedan = v.filter(r => tokens.indexOf(r[1]) < 0);
    if (quedan.length === v.length) return;
    sh.getRange(2, 1, last - 1, 4).clearContent();
    if (quedan.length) writeText_(sh, 2, quedan);
  });
}

// Token de acceso a Firebase firmado con la cuenta de servicio (se guarda 50 minutos)
function tokenFcm_() {
  const c = cache_(), guardado = c.get('FCM_ACCESO');
  if (guardado) return guardado;
  let sa;
  try { sa = JSON.parse(props_().getProperty('FCM_CUENTA_SERVICIO') || '{}'); } catch (e) { sa = {}; }
  if (!sa.private_key || !sa.client_email || !sa.project_id) throw new Error('Falta configurar FCM_CUENTA_SERVICIO en las propiedades del script.');
  const b64 = t => Utilities.base64EncodeWebSafe(t, Utilities.Charset.UTF_8).replace(/=+$/, '');
  const ahora = Math.floor(Date.now() / 1000);
  const cab = b64(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const datos = b64(JSON.stringify({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging',
    aud: 'https://oauth2.googleapis.com/token', iat: ahora, exp: ahora + 3600 }));
  const firma = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(cab + '.' + datos, sa.private_key)).replace(/=+$/, '');
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: cab + '.' + datos + '.' + firma } });
  const j = JSON.parse(r.getContentText() || '{}');
  if (!j.access_token) throw new Error('Firebase rechazó la cuenta de servicio: ' + (j.error_description || j.error || r.getResponseCode()));
  c.put('FCM_ACCESO', j.access_token, 3000);
  c.put('FCM_PROYECTO', sa.project_id, 3000);
  return j.access_token;
}

// Envía notificaciones: lista de { token, titulo, cuerpo, tipo }. Borra los teléfonos que ya no existen.
function enviarPush_(lista) {
  if (!lista.length) return { enviadas: 0, fallidas: 0 };
  const acceso = tokenFcm_(), proyecto = cache_().get('FCM_PROYECTO');
  let base = cfg_('URL_APP');
  if (base && base.slice(-1) !== '/') base += '/';
  const invalidos = []; let enviadas = 0, fallidas = 0;
  for (let i = 0; i < lista.length; i += 100) {
    const lote = lista.slice(i, i + 100);
    const pedidos = lote.map(m => {
      const webpush = { notification: { tag: 'marcaje-' + m.tipo, renotify: true } };
      if (base) { webpush.fcm_options = { link: base + (m.link || '') }; webpush.notification.icon = base + 'icons/icon-192.png'; }
      return {
        url: 'https://fcm.googleapis.com/v1/projects/' + proyecto + '/messages:send', method: 'post',
        contentType: 'application/json', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + acceso },
        payload: JSON.stringify({ message: { token: m.token, notification: { title: m.titulo, body: m.cuerpo }, webpush: webpush, data: { tipo: m.tipo } } })
      };
    });
    UrlFetchApp.fetchAll(pedidos).forEach((r, k) => {
      const code = r.getResponseCode();
      if (code === 200) { enviadas++; return; }
      fallidas++;
      const t = r.getContentText();
      if (code === 404 || /UNREGISTERED|registration-token-not-registered|INVALID_ARGUMENT/.test(t)) invalidos.push(lote[k].token);
    });
  }
  borrarDispositivos_(invalidos);
  return { enviadas: enviadas, fallidas: fallidas };
}

function minutos_(hhmm) { const p = String(hhmm).split(':').map(Number); return p[0] * 60 + (p[1] || 0); }
// Acepta 08:00, 8:00, 8:00:00, 8:00 a. m., 5:00 p. m. (Sheets a veces convierte lo que se escribe a mano)
function listaHoras_(t) {
  return String(t || '').split(/[,;]/).map(x => x.trim().toLowerCase()).map(x => {
    const m = x.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([ap])?/);
    if (!m) return '';
    let h = Number(m[1]);
    if (m[3] === 'p' && h < 12) h += 12;
    if (m[3] === 'a' && h === 12) h = 0;
    return (h < 10 ? '0' : '') + h + ':' + m[2];
  }).filter(Boolean).sort();
}
// Acepta 2026-12-25, 25/12/2026 o 25-12-2026
function listaFechas_(t) {
  return String(t || '').split(/[,;\s]+/).map(x => x.trim()).map(x => {
    let m = x.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
    m = x.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
    if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    return '';
  }).filter(Boolean);
}

// Lo ejecuta el activador cada 5 minutos
function revisarRecordatorios() {
  // Cada 10 minutos: ordenar en Outlook las copias de los correos enviados
  try { if (!cache_().get('ORDEN_OUTLOOK')) { cache_().put('ORDEN_OUTLOOK', '1', 600); moverEnviadosOutlook_(); } }
  catch (e) { console.error('No se pudieron ordenar los correos en Outlook: ' + e.message); }
  if (!props_().getProperty('FCM_CUENTA_SERVICIO')) return;
  const ahora = new Date(), hoy = hoy_();
  const dia = Number(Utilities.formatDate(ahora, tz_(), 'u'));               // 1 = lunes ... 7 = domingo
  const dias = (cfg_('DIAS_LABORALES') || '1,2,3,4,5').split(/[,;\s]+/).map(x => Number(x.trim()));
  // En días no laborales solo se avisa a quien tiene una reposición aprobada para hoy
  let solo = null;
  if (dias.indexOf(dia) < 0 || listaFechas_(cfg_('FERIADOS')).indexOf(hoy) >= 0) {
    solo = {};
    rows_(H.PER).forEach(r => { if (r[10] === 'Aprobado' && r[18] === hoy) solo[correo_(r[2])] = true; });
    if (!Object.keys(solo).length) return;
  }
  const hm = minutos_(Utilities.formatDate(ahora, tz_(), 'HH:mm'));
  const avisos = listaHoras_(cfg_('AVISOS_ENTRADA') || '08:00,08:15,08:30').map((t, i) => ({ t: t, tipo: 'entrada', n: i }))
    .concat(listaHoras_(cfg_('AVISOS_SALIDA') || '17:00').map((t, i) => ({ t: t, tipo: 'salida', n: i })));
  const p = props_();
  avisos.forEach(a => {
    const k = 'AVISO_' + hoy + '_' + a.tipo + '_' + a.t, dif = hm - minutos_(a.t);
    if (dif < 0 || dif > 25 || p.getProperty(k)) return;   // a su hora (hasta 25 min de margen) y una sola vez
    p.setProperty(k, ahora_());
    try { enviarAviso_(a, hoy, solo); } catch (e) { console.error('Recordatorio ' + k + ': ' + e); }
  });
  // Limpia las marcas de avisos de días anteriores
  const todas = p.getProperties();
  Object.keys(todas).forEach(k => { if (k.indexOf('AVISO_') === 0 && k.indexOf('AVISO_' + hoy) !== 0) p.deleteProperty(k); });
}

function enviarAviso_(a, hoy, solo) {
  const dev = dispositivos_();
  const marcas = {};
  marcasDeHoy_().forEach(r => { marcas[correo_(r[2])] = r; });
  const permiso = {};
  rows_(H.PER).forEach(r => { if (r[10] === 'Aprobado' && r[5] <= hoy && r[6] >= hoy) permiso[correo_(r[2])] = true; });
  const lista = [];
  empleados_().filter(e => e.activo === 'SI' && dev[e.correo] && (!solo || solo[e.correo]) && horarioDe_(e).tipo !== 'turno').forEach(e => {
    const m = marcas[e.correo], nombre = String(e.nombre || '').trim().split(' ')[0] || '';
    let titulo, cuerpo;
    if (a.tipo === 'entrada' && solo) {
      if (m || a.n > 0) return;
      titulo = 'Hoy repones horas'; cuerpo = 'Buenos días, ' + nombre + '. Hoy tienes una reposición aprobada: marca tu entrada al llegar.';
    } else if (a.tipo === 'entrada') {
      if (m || permiso[e.correo]) return;
      if (a.n === 0) { titulo = 'Recuerda marcar tu entrada'; cuerpo = 'Buenos días, ' + nombre + '. Marca tu entrada al llegar.'; }
      else if (a.n === 1) { titulo = 'Ya pasó la tolerancia de entrada'; cuerpo = nombre + ', todavía no has marcado tu entrada. Márcala ahora.'; }
      else { titulo = 'Todavía no has marcado tu entrada'; cuerpo = nombre + ', marca tu entrada apenas llegues. Si hoy no vienes, pide un permiso en la app.'; }
    } else {
      if (!m || !m[4] || m[5]) return;
      titulo = 'No olvides marcar tu salida'; cuerpo = 'Terminó la jornada, ' + nombre + '. Cuando salgas, marca tu salida.';
    }
    dev[e.correo].forEach(t => lista.push({ token: t, titulo: titulo, cuerpo: cuerpo, tipo: a.tipo }));
  });
  const r = enviarPush_(lista);
  console.log('Aviso ' + a.tipo + ' ' + a.t + ': ' + r.enviadas + ' enviadas, ' + r.fallidas + ' fallidas');
  return r;
}

function probarNotificacion(token) {
  const e = sesionEmp_(token);
  const t = dispositivos_()[e.correo] || [];
  if (!t.length) throw new Error('Este usuario no tiene recordatorios activados en ningún teléfono.');
  const r = enviarPush_(t.map(x => ({ token: x, titulo: 'Recordatorios activados', cuerpo: 'Así te llegará el aviso si se te olvida marcar.', tipo: 'prueba' })));
  if (!r.enviadas) throw new Error('No se pudo enviar la prueba. Vuelve a activar los recordatorios.');
  return 'Notificación de prueba enviada.';
}

function recordatoriosActivos_() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'revisarRecordatorios');
}
function activarRecordatorios_() {
  if (!recordatoriosActivos_()) ScriptApp.newTrigger('revisarRecordatorios').timeBased().everyMinutes(5).create();
}

function estadoRecordatorios(tok) {
  actor_(tok, ['Admin']);
  const dev = dispositivos_();
  return { firebase: !!props_().getProperty('FCM_CUENTA_SERVICIO'), activo: recordatoriosActivos_(),
    personas: Object.keys(dev).length, telefonos: Object.keys(dev).reduce((s, k) => s + dev[k].length, 0),
    dias: cfg_('DIAS_LABORALES') || '1,2,3,4,5', entrada: cfg_('AVISOS_ENTRADA') || '08:00,08:15,08:30', salida: cfg_('AVISOS_SALIDA') || '17:00' };
}

function activarRecordatorios(tok) {
  actor_(tok, ['Admin']);
  activarRecordatorios_();
  return 'Recordatorios automáticos activados (se revisan cada 5 minutos).';
}

/* ================= Datos para Power BI =================
 * Copia limpia de la base en otra hoja ("Marcaje - Datos para Power BI"), sin contraseñas, PIN ni coordenadas GPS.
 * Power BI se conecta a ESA hoja (conector Google Sheets), nunca a la base principal.
 * Primera vez: en el editor elige exportarPowerBI y toca Ejecutar. Crea la hoja, deja el activador
 * (cada hora, de 5 a. m. a 8 p. m.) y escribe en el registro el enlace para Power BI.
 */
function exportarPowerBI() {
  activarPowerBI_();
  const hora = Number(Utilities.formatDate(new Date(), tz_(), 'H'));
  const p = props_();
  if (p.getProperty('PBI_SS_ID') && (hora < 5 || hora > 20)) return;   // de noche no hace falta
  let ss = null;
  const id = p.getProperty('PBI_SS_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create('Marcaje - Datos para Power BI'); p.setProperty('PBI_SS_ID', ss.getId()); }
  const num = v => { const n = Number(String(v || '').replace(',', '.')); return isFinite(n) && String(v) !== '' ? n : ''; };
  const emps = empleados_();
  const nombre = {};
  emps.forEach(e => nombre[e.correo] = e.nombre);

  tablaPBI_(ss, 'Empleados', ['Correo', 'Nombre', 'Cargo', 'Lugar', 'Rol', 'Activo', 'LiderCorreo', 'LiderNombre', 'Horario', 'EntradaOficial'],
    emps.map(e => { const l = liderDe_(e), hor = horarioDe_(e); return [e.correo, e.nombre, e.cargo, e.lugar, e.rol, e.activo === 'SI' ? 'Sí' : 'No', l ? l.correo : '', l ? l.nombre : '', hor.tipo === 'turno' ? 'Guarda' : 'General', hor.inicio]; }));
  const horDe = {};
  emps.forEach(e => horDe[e.correo] = horarioDe_(e));

  const sh = sh_(H.MAR), last = sh.getLastRow();
  const mar = last < 2 ? [] : sh.getRange(2, 1, last - 1, 15).getDisplayValues();
  tablaPBI_(ss, 'Marcas', ['ID', 'Fecha', 'Correo', 'Nombre', 'Lugar', 'Entrada', 'Salida', 'Horas', 'MetrosEntrada', 'MetrosSalida', 'SinConexion', 'Completa', 'Observacion', 'EntradaOficial', 'MinutosTarde', 'LlegoTarde'],
    mar.filter(r => r[1] && r[2]).map(r => { const hor = horDe[correo_(r[2])], t = hor && r[4] ? minutosTarde_(hor, r[4]) : 0;
      return [r[0], r[1], correo_(r[2]), nombre[correo_(r[2])] || r[3], r[13], r[4], r[5], num(r[6]),
      num(r[9]), num(r[12]), r[14] ? 'Sí' : 'No', r[4] && r[5] ? 'Sí' : 'No', r[14], hor ? hor.inicio : '', t, t ? 'Sí' : 'No']; }));

  tablaPBI_(ss, 'Permisos', ['ID', 'Solicitado', 'Correo', 'Nombre', 'Tipo', 'Desde', 'Hasta', 'HoraDesde', 'HoraHasta', 'HorasPedidas', 'Motivo', 'Estado',
      'LiderCorreo', 'LiderRevisoPor', 'LiderReviso', 'NotaLider', 'ReponerFecha', 'ReponerHoras', 'Respuesta', 'RevisadoPor', 'Revisado'],
    rows_(H.PER).filter(r => r[0]).map(permisoObj_).map(x => [x.id, x.solicitado, correo_(x.correo), x.nombre, x.tipo, x.desde, x.hasta, x.horaDesde, x.horaHasta,
      duracionPermiso_(x), x.motivo, x.estado, x.lider, x.revisadoLiderPor, x.revisadoLider, x.respuestaLider, x.reponerFecha, num(x.reponerHoras),
      x.respuesta, x.revisadoPor, x.revisado]));

  tablaPBI_(ss, 'Lugares', ['Lugar', 'RadioMetros'], lugares_().map(l => [l.nombre, l.radio]));

  // Calendario de días laborables (para comparar horas trabajadas contra esperadas)
  const dias = diasLaborales_(), fer = listaFechas_(cfg_('FERIADOS')), hd = horasDia_();
  const primera = mar.reduce((m, r) => (r[1] && (!m || r[1] < m)) ? r[1] : m, '') || hoy_();
  const fin = hoy_().slice(0, 4) + '-12-31', cal = [];
  for (let f = primera.slice(0, 8) + '01', k = 0; f <= fin && k < 4000; f = sumarDias_(f, 1), k++) {
    const lab = esLaborable_(f, dias, fer);
    cal.push([f, Number(f.slice(0, 4)), Number(f.slice(5, 7)), diaSemana_(f), lab ? 'Sí' : 'No', fer.indexOf(f) >= 0 ? 'Sí' : 'No', lab ? hd : 0]);
  }
  tablaPBI_(ss, 'Calendario', ['Fecha', 'Anio', 'Mes', 'DiaSemana', 'Laborable', 'Feriado', 'HorasEsperadas'], cal);

  tablaPBI_(ss, 'Info', ['Actualizado', 'HorasDia', 'Empresa'], [[ahora_(), hd, cfg_('EMPRESA')]]);
  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && ss.getSheets().length > 1) ss.deleteSheet(hoja1);
  Logger.log('Enlace para Power BI (Obtener datos > Google Sheets): ' + ss.getUrl());
  return ss.getUrl();
}

function tablaPBI_(ss, nombre, enc, filas) {
  const sh = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  sh.clearContents();
  const datos = [enc].concat(filas);
  if (sh.getMaxRows() < datos.length) sh.insertRowsAfter(sh.getMaxRows(), datos.length - sh.getMaxRows());
  if (sh.getMaxColumns() < enc.length) sh.insertColumnsAfter(sh.getMaxColumns(), enc.length - sh.getMaxColumns());
  const rg = sh.getRange(1, 1, datos.length, enc.length);
  rg.setNumberFormat('@');
  // Las columnas numéricas quedan como número para Power BI
  enc.forEach((h, j) => { if (/^(Horas|Metros|ReponerHoras|HorasPedidas|HorasEsperadas|Anio|Mes|DiaSemana|RadioMetros|HorasDia|MinutosTarde)/.test(h) && datos.length > 1) sh.getRange(2, j + 1, datos.length - 1, 1).setNumberFormat('0.00'); });
  rg.setValues(datos.map(r => r.map(v => v === null || v === undefined ? '' : v)));
  sh.setFrozenRows(1);
}

function activarPowerBI_() {
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'exportarPowerBI'))
    ScriptApp.newTrigger('exportarPowerBI').timeBased().everyHours(1).create();
}
