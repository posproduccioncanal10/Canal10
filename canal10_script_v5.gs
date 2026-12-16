// ============================================================
//  CANAL 10 — Apps Script v5.0
//  Sistema completo: Pedidos + Editores + Superadmin + Drive
//
//  NOVEDADES v5 (seguridad + bugs):
//   • Login verificado con Google (ya no alcanza con tipear un email)
//   • El rol NUNCA lo elige el cliente: todo registro entra como "solicitante"
//   • El email sale del token de Google, no de lo que manda el navegador
//   • Locks: dos editores ya no pueden tomar el mismo pedido a la vez
//   • Caché de usuarios y de verificación de sesión (mucho más rápido)
//   • Prioridad automática según deadline (P1..P4) + flag "vencido"
//   • Adjuntos y archivos: requieren sesión y permiso sobre el ticket
//   • Protección contra fórmulas inyectadas en la planilla
//   • Hoja "Auditoría" con las acciones sensibles de admin
//   • Archivado real de pedidos viejos a la hoja "Archivo" (opcional)
//
//  CONFIGURACIÓN (primera vez):
//  1. Pegá este código en Extensiones > Apps Script del Sheets
//  2. Cambiá GOOGLE_CLIENT_ID (ver instrucciones del README / chat)
//  3. Cambiá DRIVE_FOLDER_ID y PRIMER_ADMIN_EMAIL
//  4. Implementar > Administrar implementaciones > editar (lápiz)
//       > Versión: "Nueva versión"  (así se mantiene la MISMA URL)
//       Ejecutar como: Yo   |   Acceso: Cualquier persona
//  5. Ejecutá UNA vez crearPrimerAdmin() y (opcional)
//     instalarArchivadoAutomatico()
// ============================================================

var GOOGLE_CLIENT_ID  = "PEGAR_ACA_TU_CLIENT_ID.apps.googleusercontent.com";
var DRIVE_FOLDER_ID   = "1JslwxmipJQ9t88PZeIkozaoXit6wVp3p";  // ← carpeta de adjuntos
var PRIMER_ADMIN_EMAIL = "posproduccion.canal10@gmail.com";    // ← cuenta Google con la que vas a entrar como admin

// Si querés limitar el acceso a ciertos dominios, listalos acá.
// Vacío = cualquier cuenta Google puede registrarse (igual entra como "solicitante").
var DOMINIOS_PERMITIDOS = [];   // ej: ["canal10.com.ar"]

// true  = los adjuntos quedan accesibles para "cualquiera con el link" (como en v4)
// false = no se toca el permiso; heredan los de la carpeta (más privado, requiere compartir la carpeta)
var ADJUNTOS_CON_LINK = true;

var MAX_ADJUNTO_BASE64 = 38000000;  // ~28 MB reales. Para video pesado usá un link de Drive.
var DIAS_ARCHIVO = 60;              // REALIZADOS más viejos que esto pasan a la hoja "Archivo"

var SHEET_PEDIDOS   = "Pedidos";
var SHEET_USUARIOS  = "Usuarios";
var SHEET_ARCHIVOS  = "Archivos";
var SHEET_PROYECTOS = "Proyectos";
var SHEET_ARCHIVO   = "Archivo";
var SHEET_AUDIT     = "Auditoría";

var ENCABEZADOS_PEDIDOS = [
  "N° Ticket","Fecha y hora","Área","Tipo de pieza","Prioridad",
  "Duración","Deadline","Material / Ubicación","Descripción",
  "Solicitante","Email","Estado","Editor asignado","Inicio edición",
  "Fin edición","Archivos adjuntos","Link material entregado","ID Proyecto"
];
var ENCABEZADOS_USUARIOS = ["Email","Nombre","Área","Rol","Fecha registro","Activo","Proyectos","Rol solicitado"];
var ENCABEZADOS_ARCHIVOS = ["Ticket","Nombre archivo","Tipo","URL Drive","Tamaño","Fecha subida"];
var ENCABEZADOS_PROYECTOS = ["ID Proyecto","Nombre","Descripción","Color","Activo","Fecha creación"];
var ENCABEZADOS_AUDIT = ["Fecha y hora","Usuario","Acción","Detalle"];

var AREAS_VALIDAS = ["Informativo","Redes","Administración","Ventas","Comercial",
  "Programación","Operaciones","Edición","Posproducción","Técnica"];

var COL = {
  TICKET:1,FECHA:2,AREA:3,TIPO:4,PRIO:5,DUR:6,DEADLINE:7,
  UBIC:8,DESC:9,NOMBRE:10,EMAIL:11,ESTADO:12,EDITOR:13,
  INICIO:14,FIN:15,ARCHIVOS:16,RESPUESTA:17,PROYECTO:18
};
var COL_USU = { EMAIL:1,NOMBRE:2,AREA:3,ROL:4,FECHA:5,ACTIVO:6,PROYECTOS:7,ROLSOL:8 };
var COL_PRJ = { ID:1,NOMBRE:2,DESC:3,COLOR:4,ACTIVO:5,FECHA:6 };

var ROLES = { SOLICITANTE:"solicitante", EDITOR:"editor", ADMIN:"admin" };
var PROYECTO_ALL = "ALL"; // valor especial: acceso a todos los proyectos (superadmin)
var ESTADOS_VALIDOS = ["PENDIENTE","EN CURSO","REALIZADO"];

// ─── Helpers generales ───────────────────────────────────
function ss()  { return SpreadsheetApp.getActiveSpreadsheet(); }
function jsonOut(obj) {
  var out = ContentService.createTextOutput(JSON.stringify(obj));
  out.setMimeType(ContentService.MimeType.JSON);
  return out;
}
function ahoraAR() {
  return Utilities.formatDate(new Date(),"America/Argentina/Buenos_Aires","dd/MM/yyyy HH:mm");
}
function emailNorm(e) { return (e||"").toString().toLowerCase().trim(); }

// Texto de usuario → seguro para escribir en la planilla.
// Recorta el largo y neutraliza fórmulas (=, +, -, @ al inicio) para que
// nadie pueda meter =IMPORTDATA(...) u otras fórmulas en una celda.
function limpiar(v, max) {
  var s = (v===null||v===undefined) ? "" : String(v).trim();
  if (s.length > max) s = s.substring(0, max);
  if (/^[=+\-@]/.test(s)) s = " " + s;
  return s;
}
// Para claves de búsqueda (ticket, ids): solo recorta, no altera.
function clave(v) { return (v===null||v===undefined) ? "" : String(v).trim(); }

// Celdas de fecha: Sheets a veces las convierte en Date. Siempre devolvemos texto dd/MM/yyyy HH:mm
function fmtCelda(v) {
  if (!v) return "";
  if (v instanceof Date) return Utilities.formatDate(v,"America/Argentina/Buenos_Aires","dd/MM/yyyy HH:mm");
  return v.toString();
}
// Interpreta Date o textos "dd/MM/yyyy HH:mm" / "dd/MM/yyyy, HH:mm". Argentina = UTC-3 fijo.
function parseFechaAR(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  var m = v.toString().match(/(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[,\s]+(\d{1,2}):(\d{2}))?/);
  if (!m) return null;
  return new Date(Date.UTC(+m[3], +m[2]-1, +m[1], (+m[4]||0)+3, (+m[5])||0));
}

// ─── Prioridad automática por deadline ───────────────────
function calcPrioridad(deadlineDate, prioGuardada) {
  if (!deadlineDate) return prioGuardada || "P4 · Normal";
  var h = (deadlineDate.getTime() - Date.now()) / 3600000;
  if (h <= 6)  return "P1 · Urgente";   // incluye los vencidos
  if (h <= 24) return "P2 · Alta";
  if (h <= 72) return "P3 · Media";
  return "P4 · Normal";
}
function prioNum(p) {
  var m = (p||"").toString().match(/P([1-4])/);
  return m ? parseInt(m[1],10) : 5;
}

// ─── Caché y límites ─────────────────────────────────────
function hashCorto(s) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s));
}
// true = permitido, false = se pasó del límite
function limitar(email, nombre, max, segundos) {
  var cache = CacheService.getScriptCache();
  var k = "rl_" + nombre + "_" + emailNorm(email);
  var n = parseInt(cache.get(k)||"0", 10);
  if (n >= max) return false;
  cache.put(k, String(n+1), segundos);
  return true;
}
function invalidarUsuario(email) {
  CacheService.getScriptCache().remove("usr_" + emailNorm(email));
}

// ════════════════════════════════════════════════════════
//  AUTENTICACIÓN — token de Google (ID token) verificado
// ════════════════════════════════════════════════════════
// El navegador manda el token que le da Google al iniciar sesión.
// Acá lo verificamos contra Google y de ahí sale el email real.
function autenticar(token) {
  if (!token) return {ok:false, error:"sesion_requerida"};
  token = String(token);

  var cache = CacheService.getScriptCache();
  var key = "tok_" + hashCorto(token);
  var hit = cache.get(key);
  if (hit) return {ok:true, email:hit};

  var resp;
  try {
    resp = UrlFetchApp.fetch(
      "https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(token),
      {muteHttpExceptions:true});
  } catch (err) {
    return {ok:false, error:"No se pudo verificar la sesión con Google. Reintentá."};
  }
  if (resp.getResponseCode() !== 200) return {ok:false, error:"sesion_expirada"};

  var info;
  try { info = JSON.parse(resp.getContentText()); } catch (e2) { return {ok:false, error:"sesion_invalida"}; }

  if (info.aud !== GOOGLE_CLIENT_ID) return {ok:false, error:"sesion_invalida"};
  if (info.iss !== "accounts.google.com" && info.iss !== "https://accounts.google.com")
    return {ok:false, error:"sesion_invalida"};
  if (String(info.email_verified) !== "true") return {ok:false, error:"Tu email de Google no está verificado"};

  var ttl = parseInt(info.exp,10) - Math.floor(Date.now()/1000);
  if (!(ttl > 0)) return {ok:false, error:"sesion_expirada"};

  var email = emailNorm(info.email);
  if (!email) return {ok:false, error:"sesion_invalida"};

  if (DOMINIOS_PERMITIDOS.length) {
    var dom = email.split("@")[1];
    if (DOMINIOS_PERMITIDOS.indexOf(dom) === -1)
      return {ok:false, error:"Tu cuenta no pertenece a un dominio autorizado"};
  }

  cache.put(key, email, Math.min(ttl, 21000));
  return {ok:true, email:email};
}

// ─── Numeración de tickets ───────────────────────────────
// IMPORTANTE: quien llame a siguienteTicket debe tener el lock tomado (lo hace doPost).
// Contador persistente por año que además se "autocura" si quedó atrasado
// respecto del ticket más alto que ya existe en Pedidos o Archivo.
function siguienteTicket(anio) {
  var props = PropertiesService.getScriptProperties();
  var key = "TICKET_COUNTER_" + anio;
  var guardado = parseInt(props.getProperty(key) || "0", 10);
  var maxExistente = maxTicketExistente(anio);
  var siguiente = Math.max(guardado, maxExistente) + 1;
  props.setProperty(key, siguiente.toString());
  return "C10-" + anio + "-" + String(siguiente).padStart(3,"0");
}

function maxTicketExistente(anio) {
  var max = 0;
  var re = new RegExp("C10-" + anio + "-(\\d+)");
  [SHEET_PEDIDOS, SHEET_ARCHIVO].forEach(function(nombreHoja){
    var sh = ss().getSheetByName(nombreHoja);
    if (!sh) return;
    var rows = sh.getDataRange().getValues();
    for (var i=1; i<rows.length; i++) {
      var t = (rows[i][0]||"").toString();
      var m = t.match(re);
      if (m) { var n = parseInt(m[1],10); if (n>max) max=n; }
    }
  });
  return max;
}

function getSheet(name) {
  var sh = ss().getSheetByName(name);
  if (!sh) {
    sh = ss().insertSheet(name);
    if (name===SHEET_PEDIDOS)   { sh.appendRow(ENCABEZADOS_PEDIDOS);   fmtH(sh,ENCABEZADOS_PEDIDOS.length);   setWidths(sh); }
    if (name===SHEET_ARCHIVO)   { sh.appendRow(ENCABEZADOS_PEDIDOS);   fmtH(sh,ENCABEZADOS_PEDIDOS.length);   setWidths(sh); }
    if (name===SHEET_USUARIOS)  { sh.appendRow(ENCABEZADOS_USUARIOS);  fmtH(sh,ENCABEZADOS_USUARIOS.length); }
    if (name===SHEET_ARCHIVOS)  { sh.appendRow(ENCABEZADOS_ARCHIVOS);  fmtH(sh,ENCABEZADOS_ARCHIVOS.length); }
    if (name===SHEET_PROYECTOS) { sh.appendRow(ENCABEZADOS_PROYECTOS); fmtH(sh,ENCABEZADOS_PROYECTOS.length); }
    if (name===SHEET_AUDIT)     { sh.appendRow(ENCABEZADOS_AUDIT);     fmtH(sh,ENCABEZADOS_AUDIT.length); }
  }
  return sh;
}

function fmtH(sh, len) {
  var r = sh.getRange(1,1,1,len);
  r.setBackground("#111827"); r.setFontColor("#FFF");
  r.setFontWeight("bold"); r.setFontSize(10);
  sh.setFrozenRows(1);
}

function setWidths(sh) {
  [120,140,110,140,140,100,140,180,320,140,200,120,160,140,140,220,220,120]
    .forEach(function(w,i){ sh.setColumnWidth(i+1,w); });
}

function colorEstado(sh, fila, estado) {
  var map = { PENDIENTE:["#FEF9C3","#854D0E"], "EN CURSO":["#DBEAFE","#1E3A8A"], REALIZADO:["#DCFCE7","#14532D"] };
  var c = map[estado] || map.PENDIENTE;
  var cel = sh.getRange(fila,COL.ESTADO);
  cel.setBackground(c[0]); cel.setFontColor(c[1]); cel.setFontWeight("bold");
}

// ─── Auditoría ───────────────────────────────────────────
function auditar(actor, accion, detalle) {
  try { getSheet(SHEET_AUDIT).appendRow([ahoraAR(), actor, accion, detalle||""]); } catch (e) {}
}

// ─── Usuarios ────────────────────────────────────────────
function validarUsuario(email) {
  if (!email) return {ok:false,error:"Email requerido"};
  var cache = CacheService.getScriptCache();
  var key = "usr_" + emailNorm(email);
  var hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }

  var res = validarUsuarioEnHoja(email);
  if (res.ok) cache.put(key, JSON.stringify(res), 300);
  return res;
}

function validarUsuarioEnHoja(email) {
  var sh = getSheet(SHEET_USUARIOS);
  var data = sh.getDataRange().getValues();
  var buscado = emailNorm(email);
  for (var i=1; i<data.length; i++) {
    if (emailNorm(data[i][0])===buscado) {
      if (data[i][5]===false||data[i][5]==="FALSE"||data[i][5]==="")
        return {ok:false,error:"Usuario desactivado"};
      return {
        ok:true, nombre:data[i][1], area:data[i][2], rol:(data[i][3]||"").toString().toLowerCase().trim(),
        proyectos: parseProyectosUsuario(data[i][COL_USU.PROYECTOS-1], (data[i][3]||"").toString().toLowerCase().trim())
      };
    }
  }
  return {ok:false,error:"not_registered"};
}

// ─── Proyectos: helpers ──────────────────────────────────
// Devuelve array de IDs de proyecto del usuario, o ["ALL"] si tiene acceso total
function parseProyectosUsuario(raw, rol) {
  var s = (raw||"").toString().trim();
  if (s.toUpperCase()===PROYECTO_ALL || rol===ROLES.ADMIN || rol===ROLES.EDITOR) return [PROYECTO_ALL];
  if (!s) return [];
  return s.split(",").map(function(x){ return x.trim(); }).filter(function(x){ return x; });
}

function tieneAccesoProyecto(proyectosUsuario, proyectoId) {
  // Usuario sin proyectos asignados (compatibilidad con datos previos a esta funcionalidad):
  // solo ve pedidos que tampoco tengan proyecto asignado.
  if (!proyectosUsuario || !proyectosUsuario.length) return !proyectoId;
  if (proyectosUsuario.indexOf(PROYECTO_ALL)!==-1) return true;
  return proyectosUsuario.indexOf(proyectoId)!==-1;
}

function getProyectosSheet() {
  var sh = getSheet(SHEET_PROYECTOS);
  var rows = sh.getDataRange().getValues();
  var out = [];
  for (var i=1; i<rows.length; i++) {
    if (!rows[i][COL_PRJ.ID-1]) continue;
    out.push({
      id: rows[i][COL_PRJ.ID-1],
      nombre: rows[i][COL_PRJ.NOMBRE-1]||"",
      desc: rows[i][COL_PRJ.DESC-1]||"",
      color: rows[i][COL_PRJ.COLOR-1]||"#C0392B",
      activo: rows[i][COL_PRJ.ACTIVO-1]!==false && rows[i][COL_PRJ.ACTIVO-1]!=="FALSE" && rows[i][COL_PRJ.ACTIVO-1]!==""
    });
  }
  return out;
}

function esAdmin(email) {
  var v = validarUsuario(email);
  return v.ok && v.rol===ROLES.ADMIN;
}

function esEditor(email) {
  var v = validarUsuario(email);
  return v.ok && (v.rol===ROLES.EDITOR || v.rol===ROLES.ADMIN);
}

// ¿Puede este usuario ver este pedido? (misma regla que el dashboard)
function puedeVerPedido(v, email, fila) {
  if (v.rol===ROLES.ADMIN || v.rol===ROLES.EDITOR) return true;
  if (emailNorm(fila[COL.EMAIL-1])===emailNorm(email)) return true;
  return tieneAccesoProyecto(v.proyectos, (fila[COL.PROYECTO-1]||"").toString());
}

// Busca un ticket en Pedidos (y en Archivo). Devuelve la fila (valores) o null.
function buscarFilaTicket(ticket) {
  var t = clave(ticket);
  if (!t) return null;
  var hojas = [SHEET_PEDIDOS, SHEET_ARCHIVO];
  for (var h=0; h<hojas.length; h++) {
    var sh = ss().getSheetByName(hojas[h]);
    if (!sh) continue;
    var rows = sh.getDataRange().getValues();
    for (var i=rows.length-1; i>=1; i--) {
      if (rows[i][COL.TICKET-1]===t) return rows[i];
    }
  }
  return null;
}

// ════════════════════════════════════════════════════════
//  doPost — router (todo requiere sesión de Google válida)
// ════════════════════════════════════════════════════════
// Acciones donde datos.email es el usuario AFECTADO (el actor sale del token)
var ACCIONES_CON_OBJETIVO = {
  activar_usuario:1, desactivar_usuario:1, cambiar_rol:1, asignar_proyecto:1
};

function doPost(e) {
  var lock = null;
  try {
    var datos = JSON.parse(e.postData.contents);
    var a = datos.accion || "";

    var auth = autenticar(datos.token);
    if (!auth.ok) return jsonOut({ok:false,error:auth.error});
    var actor = auth.email;
    delete datos.token;

    // El actor SIEMPRE sale del token. Lo que mande el navegador se ignora.
    datos.emailAdmin = actor;
    if (ACCIONES_CON_OBJETIVO[a]) {
      if (typeof datos.email !== "string" || !datos.email) return jsonOut({ok:false,error:"Falta el email del usuario"});
    } else {
      datos.email = actor;
    }

    // Lock global para todo lo que escribe (evita pisadas entre usuarios).
    // subir_archivo toma su propio lock corto solo para tocar las hojas.
    if (a !== "subir_archivo") {
      lock = LockService.getScriptLock();
      lock.waitLock(20000);
    }

    if (a==="registrar_usuario")  return registrarUsuario(datos);
    if (a==="nuevo_pedido")       return nuevoPedido(datos);
    if (a==="subir_archivo")      return subirArchivoDrive(datos);
    if (a==="asignar_editor")     return asignarEditor(datos);
    if (a==="cambiar_estado")     return cambiarEstado(datos);
    if (a==="marcar_inicio")      return marcarInicio(datos);
    if (a==="marcar_fin")         return marcarFin(datos);
    if (a==="listar_editores")    return listarEditores(datos);
    if (a==="activar_usuario")    return activarDesactivar(datos, true);
    if (a==="desactivar_usuario") return activarDesactivar(datos, false);
    if (a==="cambiar_rol")        return cambiarRol(datos);
    if (a==="responder_pedido")   return responderPedido(datos);
    if (a==="soltar_tarea")       return soltarTarea(datos);
    if (a==="eliminar_pedido")    return eliminarPedido(datos);
    if (a==="crear_proyecto")     return crearProyecto(datos);
    if (a==="editar_proyecto")    return editarProyecto(datos);
    if (a==="asignar_proyecto")   return asignarProyecto(datos);
    return jsonOut({ok:false,error:"Acción desconocida"});
  } catch(err) {
    Logger.log("doPost error: " + err);
    var msg = String(err);
    if (/lock/i.test(msg)) return jsonOut({ok:false,error:"El sistema está ocupado, reintentá en unos segundos."});
    return jsonOut({ok:false,error:"Error interno. Reintentá o avisale al admin."});
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e2) {} }
  }
}

// ════════════════════════════════════════════════════════
//  doGet — router (también requiere sesión)
// ════════════════════════════════════════════════════════
function doGet(e) {
  if (!e.parameter||!e.parameter.action)
    return ContentService.createTextOutput("Canal 10 API v5.0 ✓").setMimeType(ContentService.MimeType.TEXT);
  try {
    var auth = autenticar(e.parameter.token);
    if (!auth.ok) return jsonOut({ok:false,error:auth.error});
    var email = auth.email;
    var a = e.parameter.action;

    if (a==="check_user")       return checkUser(email);
    if (a==="dashboard")        return getDashboard(email, e.parameter.proyecto);
    if (a==="mis_tareas")       return getMisTareas(email, e.parameter.proyecto);
    if (a==="archivos")         return getArchivos(e.parameter.ticket, email);
    if (a==="admin_dashboard")  return getAdminDashboard(email, e.parameter.proyecto);
    if (a==="admin_usuarios")   return getAdminUsuarios(email);
    if (a==="proyectos")        return getProyectosUsuario(email);
    if (a==="proyectos_todos")  return jsonOut({ok:true, proyectos: getProyectosSheet().filter(function(p){return p.activo;}) });
    return jsonOut({ok:false,error:"Acción desconocida"});
  } catch (err) {
    Logger.log("doGet error: " + err);
    return jsonOut({ok:false,error:"Error interno. Reintentá o avisale al admin."});
  }
}

// ════════════════════════════════════════════════════════
//  AUTH / REGISTRO
// ════════════════════════════════════════════════════════
function checkUser(email) {
  var r = validarUsuario(email);
  r.email = email;       // email verificado por Google (el front lo usa para registrarse)
  return jsonOut(r);
}

function registrarUsuario(datos) {
  var email  = emailNorm(datos.email);   // ya viene del token
  var nombre = limpiar(datos.nombre, 80);
  var area   = AREAS_VALIDAS.indexOf(datos.area)!==-1 ? datos.area : "";
  var rolPedido = ((datos.rol||"")+"").trim().toLowerCase()===ROLES.EDITOR ? ROLES.EDITOR : ROLES.SOLICITANTE;

  if (!/^[^\s'"<>\\,;]+@[^\s'"<>\\,;]+\.[^\s'"<>\\,;]+$/.test(email)) return jsonOut({ok:false,error:"Email inválido"});

  var sh = getSheet(SHEET_USUARIOS);
  var rows = sh.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    if (emailNorm(rows[i][0])===email) {
      if (rows[i][5]===false||rows[i][5]==="FALSE"||rows[i][5]==="")
        return jsonOut({ok:false,error:"Usuario desactivado"});
      var rolExistente = (rows[i][3]||"").toString().toLowerCase().trim();
      return jsonOut({ok:true,accion:"login",nombre:rows[i][1],area:rows[i][2],rol:rolExistente,
        proyectos:parseProyectosUsuario(rows[i][COL_USU.PROYECTOS-1], rolExistente)});
    }
  }

  if (!nombre) return jsonOut({ok:false,error:"Ingresá tu nombre"});
  if (!area)   return jsonOut({ok:false,error:"Elegí tu área"});

  // Solo se aceptan IDs de proyectos que existan y estén activos.
  // Se descarta "ALL" y cualquier otro valor inventado.
  var idsValidos = getProyectosSheet().filter(function(p){return p.activo;}).map(function(p){return p.id;});
  var pedidos = Array.isArray(datos.proyectos) ? datos.proyectos
              : (datos.proyectos||"").toString().split(",");
  var proyectosVal = pedidos.map(function(x){return (x||"").toString().trim();})
    .filter(function(x){ return x && idsValidos.indexOf(x)!==-1; }).join(",");

  // El rol de un registro nuevo es SIEMPRE solicitante. Si pidió ser editor,
  // queda anotado en "Rol solicitado" y el admin lo aprueba desde su panel.
  sh.appendRow([email, nombre, area, ROLES.SOLICITANTE, ahoraAR(), true, proyectosVal, rolPedido]);
  if (!sh.getRange(1, COL_USU.ROLSOL).getValue()) sh.getRange(1, COL_USU.ROLSOL).setValue("Rol solicitado");
  invalidarUsuario(email);
  auditar(email, "registro", "rol solicitado: " + rolPedido);

  return jsonOut({ok:true,accion:"registro",nombre:nombre,area:area,rol:ROLES.SOLICITANTE,
    rolSolicitado:rolPedido,proyectos:parseProyectosUsuario(proyectosVal, ROLES.SOLICITANTE)});
}

// ════════════════════════════════════════════════════════
//  PEDIDOS
// ════════════════════════════════════════════════════════
function nuevoPedido(datos) {
  var v = validarUsuario(datos.email);
  if (!v.ok) return jsonOut({ok:false,error:v.error});
  if (!limitar(datos.email, "pedido", 30, 3600))
    return jsonOut({ok:false,error:"Hiciste muchos pedidos en poco tiempo. Probá de nuevo en un rato."});

  var proyecto = clave(datos.proyecto);
  if (proyecto) {
    var existe = getProyectosSheet().some(function(p){ return p.id===proyecto && p.activo; });
    if (!existe) return jsonOut({ok:false,error:"Ese proyecto no existe o está inactivo"});
    if (!tieneAccesoProyecto(v.proyectos, proyecto))
      return jsonOut({ok:false,error:"No tenés acceso a ese proyecto"});
  }

  var desc = limpiar(datos.desc, 4000);
  if (!desc) return jsonOut({ok:false,error:"Falta la descripción del pedido"});

  // Deadline: lo normalizamos a "dd/MM/yyyy HH:mm" y de ahí sale la prioridad.
  var dlDate = parseFechaAR(datos.deadline);
  var deadline = dlDate ? Utilities.formatDate(dlDate,"America/Argentina/Buenos_Aires","dd/MM/yyyy HH:mm")
                        : limpiar(datos.deadline, 60);
  var prio = calcPrioridad(dlDate, "P4 · Normal");

  var sh = getSheet(SHEET_PEDIDOS);
  var anio = new Date().getFullYear();
  var ticket = siguienteTicket(anio);

  // nombre y área salen del registro del usuario, no de lo que mande el navegador
  sh.appendRow([
    ticket, ahoraAR(),
    v.area||"", limpiar(datos.tipo,80), prio,
    limpiar(datos.dur,60), deadline, limpiar(datos.ubic,1500),
    desc, v.nombre||"", emailNorm(datos.email),
    "PENDIENTE","","","","","",proyecto
  ]);

  var nf = sh.getLastRow();
  var bgMap = {P1:"#FADBD8",P2:"#FDEBD0",P3:"#EAFAF1",P4:"#EBF5FB"};
  var bg = bgMap["P"+prioNum(prio)] || "#FFFFFF";
  sh.getRange(nf,1,1,ENCABEZADOS_PEDIDOS.length).setBackground(bg);
  colorEstado(sh,nf,"PENDIENTE");

  var regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(ESTADOS_VALIDOS,true)
    .setAllowInvalid(false).build();
  sh.getRange(nf,COL.ESTADO).setDataValidation(regla);
  crearTrigger();

  return jsonOut({ok:true,ticket:ticket});
}

// ════════════════════════════════════════════════════════
//  ARCHIVOS — subida REAL a Drive via base64
// ════════════════════════════════════════════════════════
function subirArchivoDrive(datos) {
  var v = validarUsuario(datos.email);
  if (!v.ok) return jsonOut({ok:false,error:v.error});
  if (!datos.ticket||!datos.nombre||!datos.base64||!datos.mimeType)
    return jsonOut({ok:false,error:"Faltan datos del archivo"});
  if (String(datos.base64).length > MAX_ADJUNTO_BASE64)
    return jsonOut({ok:false,error:"El archivo es muy pesado. Subilo a Drive y pegá el link en el pedido."});
  if (!limitar(datos.email, "subida", 60, 3600))
    return jsonOut({ok:false,error:"Demasiadas subidas en poco tiempo. Probá de nuevo en un rato."});

  var ticket = clave(datos.ticket);
  var fila = buscarFilaTicket(ticket);
  if (!fila) return jsonOut({ok:false,error:"Ticket no encontrado"});
  var esOwner = emailNorm(fila[COL.EMAIL-1])===emailNorm(datos.email);
  var esStaff = v.rol===ROLES.EDITOR || v.rol===ROLES.ADMIN;
  if (!esOwner && !esStaff) return jsonOut({ok:false,error:"No podés adjuntar archivos a ese pedido"});

  var nombreSeguro = String(datos.nombre).replace(/[\\\/:*?"<>|\r\n]/g,"_").substring(0,120);
  var mime = String(datos.mimeType).substring(0,100);

  try {
    var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);

    // Crear subcarpeta por ticket si no existe
    var subFolders = folder.getFoldersByName(ticket);
    var subFolder = subFolders.hasNext() ? subFolders.next() : folder.createFolder(ticket);

    // Decodificar base64 y crear archivo
    var decoded = Utilities.base64Decode(datos.base64);
    var blob = Utilities.newBlob(decoded, mime, nombreSeguro);
    var file = subFolder.createFile(blob);

    if (ADJUNTOS_CON_LINK) file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var url = file.getUrl();
    var fileId = file.getId();
    var dlUrl = "https://drive.google.com/uc?export=download&id="+fileId;
    var size = parseInt(datos.size,10) || decoded.length;

    // Tocar las hojas: lock corto
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      getSheet(SHEET_ARCHIVOS).appendRow([ticket, nombreSeguro, mime, url, size, ahoraAR()]);

      var shP = getSheet(SHEET_PEDIDOS);
      var rows = shP.getDataRange().getValues();
      for (var i=rows.length-1; i>=1; i--) {
        if (rows[i][COL.TICKET-1]===ticket) {
          var actual = rows[i][COL.ARCHIVOS-1]||"";
          var nuevoVal = actual ? actual+" | "+nombreSeguro+" ("+url+")" : nombreSeguro+" ("+url+")";
          shP.getRange(i+1,COL.ARCHIVOS).setValue(nuevoVal);
          break;
        }
      }
    } finally {
      lock.releaseLock();
    }

    return jsonOut({ok:true, url:url, dlUrl:dlUrl, fileId:fileId, nombre:nombreSeguro});

  } catch(err) {
    Logger.log("subirArchivoDrive error: " + err);
    return jsonOut({ok:false,error:"No se pudo subir el archivo a Drive."});
  }
}

function getArchivos(ticketId, email) {
  var v = validarUsuario(email);
  if (!v.ok) return jsonOut({ok:false,error:v.error});
  var fila = buscarFilaTicket(ticketId);
  if (!fila || !puedeVerPedido(v, email, fila)) return jsonOut({ok:false,error:"Sin permisos"});

  var t = clave(ticketId);
  var sh = getSheet(SHEET_ARCHIVOS);
  var rows = sh.getDataRange().getValues();
  var arch = [];
  for (var i=1; i<rows.length; i++) {
    if (rows[i][0]===t) {
      var fileId = "";
      var url = rows[i][3]||"";
      var m = url.match(/\/d\/([^\/]+)/);
      if (m) fileId = m[1];
      arch.push({
        nombre: rows[i][1]||"",
        tipo:   rows[i][2]||"",
        url:    url,
        dlUrl:  fileId?"https://drive.google.com/uc?export=download&id="+fileId:"",
        size:   rows[i][4]||0,
        fecha:  fmtCelda(rows[i][5])
      });
    }
  }
  return jsonOut({ok:true,archivos:arch});
}

// ════════════════════════════════════════════════════════
//  ADMIN — asignar editor
// ════════════════════════════════════════════════════════
function asignarEditor(datos) {
  if (!esAdmin(datos.emailAdmin))
    return jsonOut({ok:false,error:"Sin permisos"});
  var ticket = clave(datos.ticket);
  var editor = emailNorm(datos.editor);
  if (!ticket||!editor)
    return jsonOut({ok:false,error:"Faltan datos"});

  // El editor asignado tiene que existir, estar activo y ser editor/admin
  var ve = validarUsuario(editor);
  if (!ve.ok || (ve.rol!==ROLES.EDITOR && ve.rol!==ROLES.ADMIN))
    return jsonOut({ok:false,error:"Esa persona no es un editor activo"});

  var sh = getSheet(SHEET_PEDIDOS);
  var rows = sh.getDataRange().getValues();
  for (var i=rows.length-1; i>=1; i--) {
    if (rows[i][COL.TICKET-1]===ticket) {
      sh.getRange(i+1,COL.EDITOR).setValue(editor);
      // Si estaba PENDIENTE, pasa a EN CURSO automáticamente
      if ((rows[i][COL.ESTADO-1]||"PENDIENTE")==="PENDIENTE") {
        sh.getRange(i+1,COL.ESTADO).setValue("EN CURSO");
        sh.getRange(i+1,COL.INICIO).setValue(ahoraAR());
        colorEstado(sh,i+1,"EN CURSO");
      }
      auditar(datos.emailAdmin, "asignar_editor", ticket + " → " + editor);
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Ticket no encontrado"});
}

// ════════════════════════════════════════════════════════
//  ESTADOS
// ════════════════════════════════════════════════════════
function cambiarEstado(datos) {
  // Solo editores y admins mueven pedidos.
  // Admin puede cambiar cualquier estado; editor solo los suyos (o los que todavía no tienen editor asignado)
  var v = validarUsuario(datos.email);
  if (!v.ok) return jsonOut({ok:false,error:v.error});
  var rolActual = (v.rol||"").toString().trim().toLowerCase();
  if (rolActual!==ROLES.EDITOR && rolActual!==ROLES.ADMIN)
    return jsonOut({ok:false,error:"Sin permisos"});
  if (ESTADOS_VALIDOS.indexOf(datos.estado)===-1) return jsonOut({ok:false,error:"Estado inválido"});

  var ticket = clave(datos.ticket);
  var emailActor = emailNorm(datos.email);
  var sh = getSheet(SHEET_PEDIDOS);
  var rows = sh.getDataRange().getValues();
  for (var i=rows.length-1; i>=1; i--) {
    if (rows[i][COL.TICKET-1]===ticket) {
      var editorAsig = emailNorm(rows[i][COL.EDITOR-1]);
      // Editor solo puede cambiar si está asignado a él, o si el pedido todavía no tiene editor (lo puede tomar)
      if (rolActual===ROLES.EDITOR) {
        if (editorAsig && editorAsig!==emailActor)
          return jsonOut({ok:false,error:"Ese pedido ya lo tomó otro editor"});
        // Auto-asignación: el editor que mueve un pedido sin dueño pasa a ser su editor asignado
        if (!editorAsig) {
          sh.getRange(i+1,COL.EDITOR).setValue(emailActor);
        }
      }
      sh.getRange(i+1,COL.ESTADO).setValue(datos.estado);
      var ahora = ahoraAR();
      var inicioActual = rows[i][COL.INICIO-1];
      // El inicio se guarda UNA vez (ya no se pisa si el pedido ya estaba en curso)
      if (datos.estado==="EN CURSO")  { if(!inicioActual) sh.getRange(i+1,COL.INICIO).setValue(ahora); sh.getRange(i+1,COL.FIN).setValue(""); }
      if (datos.estado==="REALIZADO") { if(!inicioActual) sh.getRange(i+1,COL.INICIO).setValue(ahora); sh.getRange(i+1,COL.FIN).setValue(ahora); }
      if (datos.estado==="PENDIENTE") { sh.getRange(i+1,COL.INICIO).setValue(""); sh.getRange(i+1,COL.FIN).setValue(""); }
      colorEstado(sh,i+1,datos.estado);
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Ticket no encontrado"});
}

function marcarInicio(datos) {
  return cambiarEstado({email:datos.email,ticket:datos.ticket,estado:"EN CURSO"});
}
function marcarFin(datos) {
  return cambiarEstado({email:datos.email,ticket:datos.ticket,estado:"REALIZADO"});
}

// El editor deja una tarea que había tomado: vuelve al pool sin dueño, en PENDIENTE
function soltarTarea(datos) {
  var v = validarUsuario(datos.email);
  if (!v.ok) return jsonOut({ok:false,error:v.error});
  var rolActual = (v.rol||"").toString().trim().toLowerCase();
  if (rolActual!==ROLES.EDITOR && rolActual!==ROLES.ADMIN)
    return jsonOut({ok:false,error:"Sin permisos"});

  var ticket = clave(datos.ticket);
  var sh = getSheet(SHEET_PEDIDOS);
  var rows = sh.getDataRange().getValues();
  for (var i=rows.length-1; i>=1; i--) {
    if (rows[i][COL.TICKET-1]===ticket) {
      var editorAsig = emailNorm(rows[i][COL.EDITOR-1]);
      if (rolActual!==ROLES.ADMIN && editorAsig!==emailNorm(datos.email))
        return jsonOut({ok:false,error:"Esta tarea no te pertenece"});
      sh.getRange(i+1,COL.EDITOR).setValue("");
      sh.getRange(i+1,COL.ESTADO).setValue("PENDIENTE");
      sh.getRange(i+1,COL.INICIO).setValue("");
      sh.getRange(i+1,COL.FIN).setValue("");
      colorEstado(sh,i+1,"PENDIENTE");
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Ticket no encontrado"});
}

// El admin borra un pedido definitivamente (pensado para REALIZADOS que ya no hacen falta)
function eliminarPedido(datos) {
  if (!esAdmin(datos.emailAdmin)) return jsonOut({ok:false,error:"Sin permisos"});
  var ticket = clave(datos.ticket);
  var sh = getSheet(SHEET_PEDIDOS);
  var rows = sh.getDataRange().getValues();
  for (var i=rows.length-1; i>=1; i--) {
    if (rows[i][COL.TICKET-1]===ticket) {
      auditar(datos.emailAdmin, "eliminar_pedido",
        ticket + " | " + rows[i][COL.TIPO-1] + " | solicitante: " + rows[i][COL.EMAIL-1] + " | estado: " + rows[i][COL.ESTADO-1]);
      sh.deleteRow(i+1);
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Ticket no encontrado"});
}

// ════════════════════════════════════════════════════════
//  PROYECTOS
// ════════════════════════════════════════════════════════

// doGet: lista de proyectos visibles para el usuario (con flag de acceso)
function getProyectosUsuario(email) {
  var v = validarUsuario(email);
  if (!v.ok) return jsonOut({ok:false,error:v.error});
  var todos = getProyectosSheet();
  var esAll = v.proyectos.indexOf(PROYECTO_ALL)!==-1;
  var propios = todos.filter(function(p){
    return esAll || tieneAccesoProyecto(v.proyectos, p.id);
  });
  return jsonOut({ok:true, proyectos:propios, todos: esAll?todos:[], esAdmin:esAll});
}

function siguienteIdProyecto() {
  var sh = getSheet(SHEET_PROYECTOS);
  var rows = sh.getDataRange().getValues();
  var max = 0;
  for (var i=1; i<rows.length; i++) {
    var id = (rows[i][COL_PRJ.ID-1]||"").toString();
    var m = id.match(/PRJ-(\d+)/);
    if (m) max = Math.max(max, parseInt(m[1],10));
  }
  return "PRJ-" + String(max+1).padStart(3,"0");
}

function colorValido(c) { return /^#[0-9a-fA-F]{6}$/.test((c||"").toString()); }

function crearProyecto(datos) {
  if (!esAdmin(datos.emailAdmin)) return jsonOut({ok:false,error:"Sin permisos"});
  var nombre = limpiar(datos.nombre, 80);
  if (!nombre) return jsonOut({ok:false,error:"Falta el nombre del proyecto"});
  var sh = getSheet(SHEET_PROYECTOS);
  var id = siguienteIdProyecto();
  var color = colorValido(datos.color) ? datos.color : "#C0392B";
  sh.appendRow([id, nombre, limpiar(datos.desc,300), color, true, ahoraAR()]);
  auditar(datos.emailAdmin, "crear_proyecto", id + " " + nombre);
  return jsonOut({ok:true, id:id});
}

function editarProyecto(datos) {
  if (!esAdmin(datos.emailAdmin)) return jsonOut({ok:false,error:"Sin permisos"});
  var id = clave(datos.id);
  if (!id) return jsonOut({ok:false,error:"Falta el ID del proyecto"});
  var sh = getSheet(SHEET_PROYECTOS);
  var rows = sh.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    if (rows[i][COL_PRJ.ID-1]===id) {
      if (datos.nombre!==undefined) {
        var n = limpiar(datos.nombre,80);
        if (!n) return jsonOut({ok:false,error:"El nombre no puede quedar vacío"});
        sh.getRange(i+1,COL_PRJ.NOMBRE).setValue(n);
      }
      if (datos.desc!==undefined)   sh.getRange(i+1,COL_PRJ.DESC).setValue(limpiar(datos.desc,300));
      if (datos.color!==undefined && colorValido(datos.color)) sh.getRange(i+1,COL_PRJ.COLOR).setValue(datos.color);
      if (datos.activo!==undefined) sh.getRange(i+1,COL_PRJ.ACTIVO).setValue(datos.activo===true||datos.activo==="true");
      auditar(datos.emailAdmin, "editar_proyecto", id);
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Proyecto no encontrado"});
}

// Asigna la lista completa de proyectos de un usuario (reemplaza el valor de la columna 7)
function asignarProyecto(datos) {
  if (!esAdmin(datos.emailAdmin)) return jsonOut({ok:false,error:"Sin permisos"});
  var objetivo = emailNorm(datos.email);
  if (!objetivo) return jsonOut({ok:false,error:"Falta el email del usuario"});

  var lista = Array.isArray(datos.proyectos) ? datos.proyectos : (datos.proyectos||"").toString().split(",");
  lista = lista.map(function(x){return (x||"").toString().trim();}).filter(function(x){return x;});
  var idsExistentes = getProyectosSheet().map(function(p){return p.id;});
  for (var k=0; k<lista.length; k++) {
    if (lista[k].toUpperCase()===PROYECTO_ALL) { lista = [PROYECTO_ALL]; break; }
    if (idsExistentes.indexOf(lista[k])===-1)
      return jsonOut({ok:false,error:"El proyecto "+lista[k]+" no existe"});
  }
  var valor = lista.join(",");

  var sh = getSheet(SHEET_USUARIOS);
  var rows = sh.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    if (emailNorm(rows[i][0])===objetivo) {
      sh.getRange(i+1,COL_USU.PROYECTOS).setValue(valor);
      invalidarUsuario(objetivo);
      auditar(datos.emailAdmin, "asignar_proyecto", objetivo + " → " + (valor||"(ninguno)"));
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Usuario no encontrado"});
}

// ════════════════════════════════════════════════════════
//  QUERIES
// ════════════════════════════════════════════════════════

// Filtra una lista de pedidos según los proyectos a los que tiene acceso el usuario,
// y opcionalmente por un proyecto activo puntual (proyectoFiltro).
function filtrarPorProyecto(pedidosLista, proyectosUsuario, proyectoFiltro) {
  var esAll = proyectosUsuario.indexOf(PROYECTO_ALL)!==-1;
  return pedidosLista.filter(function(p){
    // "Ver todos" (admin sin filtro puntual) => no filtra
    if (esAll && (!proyectoFiltro || proyectoFiltro==="ALL")) return true;
    var proyectoPedido = p.proyecto || "";
    if (proyectoFiltro && proyectoFiltro!=="ALL") {
      // un usuario sin acceso a ese proyecto no ve nada, aunque lo pida por parámetro
      if (!esAll && proyectosUsuario.indexOf(proyectoFiltro)===-1) return false;
      return proyectoPedido===proyectoFiltro;
    }
    // Sin filtro puntual, no-admin: solo lo que tenga acceso
    return tieneAccesoProyecto(proyectosUsuario, proyectoPedido);
  });
}

function getDashboard(email, proyecto) {
  var v = validarUsuario(email);
  if (!v.ok) return jsonOut({ok:false,error:v.error});
  var pedidos = filtrarPorProyecto(todosLosPedidos(), v.proyectos, proyecto);
  return jsonOut({ok:true, pedidos:pedidos, usuario:v});
}

function getMisTareas(email, proyecto) {
  var v = validarUsuario(email);
  if (!v.ok || (v.rol!==ROLES.EDITOR && v.rol!==ROLES.ADMIN)) return jsonOut({ok:false,error:"Sin permisos"});
  var todos = filtrarPorProyecto(todosLosPedidos(), v.proyectos, proyecto);
  var emailLow = emailNorm(email);
  var mias = todos.filter(function(p){
    return emailNorm(p.editor)===emailLow;
  });
  return jsonOut({ok:true,pedidos:mias});
}

function getAdminDashboard(email, proyecto) {
  if (!esAdmin(email)) return jsonOut({ok:false,error:"Sin permisos admin"});
  var v = validarUsuario(email);
  var pedidos = filtrarPorProyecto(todosLosPedidos(), v.proyectos, proyecto);
  var editores = getEditoresList();
  return jsonOut({ok:true,pedidos:pedidos,editores:editores});
}

function getAdminUsuarios(email) {
  if (!esAdmin(email)) return jsonOut({ok:false,error:"Sin permisos admin"});
  var sh = getSheet(SHEET_USUARIOS);
  var rows = sh.getDataRange().getValues();
  var users = [];
  for (var i=1; i<rows.length; i++) {
    if (!rows[i][0]) continue;
    var rol = (rows[i][3]||"").toString().toLowerCase().trim();
    users.push({
      email:rows[i][0]||"", nombre:rows[i][1]||"", area:rows[i][2]||"",
      rol:rol, fecha:fmtCelda(rows[i][4]),
      activo:rows[i][5]!==false && rows[i][5]!=="FALSE" && rows[i][5]!=="",
      proyectos: parseProyectosUsuario(rows[i][COL_USU.PROYECTOS-1], rol),
      rolSolicitado: (rows[i][COL_USU.ROLSOL-1]||"").toString().toLowerCase().trim()
    });
  }
  return jsonOut({ok:true,usuarios:users});
}

function listarEditores(datos) {
  var v = validarUsuario(datos.email);
  if (!v.ok || (v.rol!==ROLES.ADMIN && v.rol!==ROLES.EDITOR))
    return jsonOut({ok:false,error:"Sin permisos"});
  return jsonOut({ok:true,editores:getEditoresList()});
}

function getEditoresList() {
  var sh = getSheet(SHEET_USUARIOS);
  var rows = sh.getDataRange().getValues();
  var eds = [];
  for (var i=1; i<rows.length; i++) {
    if (!rows[i][0]) continue;
    var rol = (rows[i][3]||"").toString().toLowerCase().trim();
    var activo = rows[i][5]!==false && rows[i][5]!=="FALSE" && rows[i][5]!=="";
    if ((rol===ROLES.EDITOR||rol===ROLES.ADMIN) && activo) {
      eds.push({email:rows[i][0],nombre:rows[i][1],area:rows[i][2],rol:rows[i][3]});
    }
  }
  return eds;
}

function todosLosPedidos() {
  var sh = getSheet(SHEET_PEDIDOS);
  var rows = sh.getDataRange().getValues();
  var ahora = Date.now();
  var pedidos = [];
  for (var i=1; i<rows.length; i++) {
    var r = rows[i];
    if (!r[COL.TICKET-1]) continue;
    var estado = r[COL.ESTADO-1]||"PENDIENTE";
    var dlDate = parseFechaAR(r[COL.DEADLINE-1]);
    // Prioridad en vivo: si hay deadline, se recalcula cada vez (un pedido "Normal" se vuelve "Urgente" solo)
    var prio = (estado==="REALIZADO")
      ? ((r[COL.PRIO-1]||"").toString() || "P4 · Normal")
      : calcPrioridad(dlDate, (r[COL.PRIO-1]||"").toString());
    pedidos.push({
      ticket:  r[COL.TICKET-1]||"",
      fecha:   fmtCelda(r[COL.FECHA-1]),
      area:    r[COL.AREA-1]||"",
      tipo:    r[COL.TIPO-1]||"",
      prio:    prio,
      dur:     r[COL.DUR-1]||"",
      deadline:fmtCelda(r[COL.DEADLINE-1]),
      vencido: !!(dlDate && estado!=="REALIZADO" && dlDate.getTime()<ahora),
      ubic:    r[COL.UBIC-1]||"",
      desc:    r[COL.DESC-1]||"",
      nombre:  r[COL.NOMBRE-1]||"",
      email:   r[COL.EMAIL-1]||"",
      estado:  estado,
      editor:  r[COL.EDITOR-1]||"",
      inicio:  fmtCelda(r[COL.INICIO-1]),
      fin:     fmtCelda(r[COL.FIN-1]),
      archivos:r[COL.ARCHIVOS-1]||"",
      respuesta:r[COL.RESPUESTA-1]||"",
      proyecto:r[COL.PROYECTO-1]||"",
      _dl:     dlDate ? dlDate.getTime() : null
    });
  }
  // Orden: prioridad (P1 primero) y, a igual prioridad, el deadline más cercano primero
  pedidos.sort(function(a,b){
    var d = prioNum(a.prio) - prioNum(b.prio);
    if (d!==0) return d;
    var da = a._dl===null ? Infinity : a._dl;
    var db = b._dl===null ? Infinity : b._dl;
    if (da===db) return 0;
    return da<db ? -1 : 1;
  });
  pedidos.forEach(function(p){ delete p._dl; });
  return pedidos;
}

// ════════════════════════════════════════════════════════
//  ADMIN — gestión de usuarios
// ════════════════════════════════════════════════════════
function activarDesactivar(datos, activar) {
  if (!esAdmin(datos.emailAdmin)) return jsonOut({ok:false,error:"Sin permisos"});
  var objetivo = emailNorm(datos.email);
  if (!activar && objetivo===emailNorm(datos.emailAdmin))
    return jsonOut({ok:false,error:"No podés desactivarte a vos mismo"});
  var sh = getSheet(SHEET_USUARIOS);
  var rows = sh.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    if (emailNorm(rows[i][0])===objetivo) {
      sh.getRange(i+1,6).setValue(activar);
      invalidarUsuario(objetivo);
      auditar(datos.emailAdmin, activar?"activar_usuario":"desactivar_usuario", objetivo);
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Usuario no encontrado"});
}

function cambiarRol(datos) {
  if (!esAdmin(datos.emailAdmin)) return jsonOut({ok:false,error:"Sin permisos"});
  var rolesValidos = [ROLES.SOLICITANTE,ROLES.EDITOR,ROLES.ADMIN];
  if (rolesValidos.indexOf(datos.rol)===-1) return jsonOut({ok:false,error:"Rol inválido"});
  var objetivo = emailNorm(datos.email);
  if (objetivo===emailNorm(datos.emailAdmin) && datos.rol!==ROLES.ADMIN)
    return jsonOut({ok:false,error:"No podés quitarte el rol de admin a vos mismo"});

  var sh = getSheet(SHEET_USUARIOS);
  var rows = sh.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    if (emailNorm(rows[i][0])===objetivo) {
      sh.getRange(i+1,4).setValue(datos.rol);
      invalidarUsuario(objetivo);
      auditar(datos.emailAdmin, "cambiar_rol", objetivo + " → " + datos.rol);
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Usuario no encontrado"});
}

// ─── Trigger onEdit (ediciones manuales en la planilla) ──
function onEditTrigger(e) {
  var sh = e.source.getActiveSheet();

  // Si editás a mano la hoja Usuarios, limpiamos la caché de ese usuario
  if (sh.getName()===SHEET_USUARIOS) {
    var f = e.range.getRow();
    if (f>=2) {
      var mail = sh.getRange(f,1).getValue();
      if (mail) invalidarUsuario(mail);
    }
    return;
  }

  if (sh.getName()!==SHEET_PEDIDOS) return;
  var col=e.range.getColumn(), fila=e.range.getRow();
  if (col!==COL.ESTADO||fila<2) return;
  var nuevo = sh.getRange(fila,COL.ESTADO).getValue().toString().trim().toUpperCase();
  if (ESTADOS_VALIDOS.indexOf(nuevo)===-1) return;
  var ahora = ahoraAR();
  var inicioActual = sh.getRange(fila,COL.INICIO).getValue();
  if (nuevo==="EN CURSO")  { if(!inicioActual) sh.getRange(fila,COL.INICIO).setValue(ahora); sh.getRange(fila,COL.FIN).setValue(""); }
  if (nuevo==="REALIZADO") { if(!inicioActual) sh.getRange(fila,COL.INICIO).setValue(ahora); sh.getRange(fila,COL.FIN).setValue(ahora); }
  if (nuevo==="PENDIENTE") { sh.getRange(fila,COL.INICIO).setValue(""); sh.getRange(fila,COL.FIN).setValue(""); }
  colorEstado(sh,fila,nuevo);
}

function crearTrigger() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty("TRIGGER_ONEDIT_OK")==="1") return;   // evita recorrer los triggers en cada pedido
  var ts = ScriptApp.getProjectTriggers();
  for (var t=0; t<ts.length; t++) {
    if (ts[t].getHandlerFunction()==="onEditTrigger") { props.setProperty("TRIGGER_ONEDIT_OK","1"); return; }
  }
  ScriptApp.newTrigger("onEditTrigger").forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
  props.setProperty("TRIGGER_ONEDIT_OK","1");
}

function instalarTrigger() {
  crearTrigger();
  try { SpreadsheetApp.getUi().alert("✅ Trigger instalado correctamente."); } catch (e) { Logger.log("Trigger instalado"); }
}

// ─── Responder pedido con link de material entregado ────
function responderPedido(datos) {
  if (!esAdmin(datos.email)) return jsonOut({ok:false,error:"Sin permisos"});
  var ticket = clave(datos.ticket);
  var link = clave(datos.linkRespuesta);
  if (!ticket) return jsonOut({ok:false,error:"Falta ticket"});
  if (!link)   return jsonOut({ok:false,error:"Falta el link de respuesta"});
  if (!/^https?:\/\/[^\s"'<>]+$/i.test(link) || link.length>1500)
    return jsonOut({ok:false,error:"El link debe empezar con http:// o https:// y no tener espacios"});

  var sh   = getSheet(SHEET_PEDIDOS);
  var rows = sh.getDataRange().getValues();
  for (var i=rows.length-1; i>=1; i--) {
    if (rows[i][COL.TICKET-1] === ticket) {
      sh.getRange(i+1, COL.RESPUESTA).setValue(link);
      // Asegurar col existe con encabezado
      if (!sh.getRange(1, COL.RESPUESTA).getValue()) {
        sh.getRange(1, COL.RESPUESTA).setValue("Link material entregado");
        sh.setColumnWidth(COL.RESPUESTA, 280);
      }
      auditar(datos.email, "responder_pedido", ticket);
      return jsonOut({ok:true});
    }
  }
  return jsonOut({ok:false,error:"Ticket no encontrado"});
}

// ════════════════════════════════════════════════════════
//  ARCHIVADO de pedidos viejos (Pedidos → Archivo)
// ════════════════════════════════════════════════════════
// Mueve los REALIZADOS cuyo "Fin edición" tiene más de DIAS_ARCHIVO días a la hoja "Archivo".
// Los números de ticket no se repiten (el contador mira también la hoja Archivo).
// Se puede correr a mano o instalar el disparador semanal con instalarArchivadoAutomatico().
function archivarViejos() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = getSheet(SHEET_PEDIDOS);
    var rows = sh.getDataRange().getValues();
    var limite = Date.now() - DIAS_ARCHIVO*86400000;
    var mover = [], filas = [];
    for (var i=1; i<rows.length; i++) {
      if ((rows[i][COL.ESTADO-1]||"")!=="REALIZADO") continue;
      var fin = parseFechaAR(rows[i][COL.FIN-1]);
      if (fin && fin.getTime()<limite) { mover.push(rows[i]); filas.push(i+1); }
    }
    if (!mover.length) { Logger.log("Nada para archivar"); return 0; }

    var ar = getSheet(SHEET_ARCHIVO);
    ar.getRange(ar.getLastRow()+1, 1, mover.length, mover[0].length).setValues(mover);
    for (var k=filas.length-1; k>=0; k--) sh.deleteRow(filas[k]);
    auditar("sistema", "archivar_viejos", mover.length + " pedidos movidos a Archivo");
    Logger.log("Archivados: " + mover.length);
    return mover.length;
  } finally {
    lock.releaseLock();
  }
}

function instalarArchivadoAutomatico() {
  var ts = ScriptApp.getProjectTriggers();
  for (var t=0; t<ts.length; t++) {
    if (ts[t].getHandlerFunction()==="archivarViejos") { Logger.log("Ya estaba instalado"); return; }
  }
  ScriptApp.newTrigger("archivarViejos").timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(3).create();
  Logger.log("✅ Archivado semanal instalado (lunes 3 AM)");
}

// ─── Función para crear el primer admin ─────────────────
// Corré esta función UNA VEZ manualmente desde Apps Script.
// PRIMER_ADMIN_EMAIL tiene que ser la cuenta de Google con la que vas a iniciar sesión.
function crearPrimerAdmin() {
  var email  = emailNorm(PRIMER_ADMIN_EMAIL);
  var nombre = "Superadmin Canal 10";
  var sh = getSheet(SHEET_USUARIOS);
  var rows = sh.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    if (emailNorm(rows[i][0])===email) {
      sh.getRange(i+1,4).setValue(ROLES.ADMIN);
      sh.getRange(i+1,6).setValue(true);
      invalidarUsuario(email);
      Logger.log("✅ " + email + " ahora es ADMIN.");
      return;
    }
  }
  sh.appendRow([email, nombre, "Posproducción", ROLES.ADMIN, ahoraAR(), true, "", ""]);
  invalidarUsuario(email);
  Logger.log("✅ Admin creado: " + email);
  try { SpreadsheetApp.getUi().alert("✅ Admin creado: "+email); } catch (e) {}
}
