// ============================================================
// Edge Function "produccion" (dashboard Catapu)
// ------------------------------------------------------------
// Reemplaza a los antiguos Apps Script produccion.gs y reparaciones.gs (borrados; siguen en el historial de git):
// lee y escribe PRODUCCION.xlsx en OneDrive con Microsoft Graph.
//
// Dos formas de conectarse (Supabase > Edge Functions > Secrets):
//   a) OneDrive PERSONAL (Outlook/Hotmail), entrando con tu propia cuenta:
//        MS_CLIENT_ID, MS_REFRESH_TOKEN   (el token se saca una vez con
//        herramientas/token-onedrive.mjs; si este lo indica, también
//        MS_AUTORIDAD). MS_CLIENT_SECRET no hace falta.
//   b) OneDrive de EMPRESA, como aplicación de Entra (sin usuario):
//        MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET, MS_USUARIO
//   Si existe MS_REFRESH_TOKEN se usa (a); si no, (b).
//   MS_ARCHIVO   (opcional, por defecto PRODUCCION.xlsx, ruta desde la raíz)
//
// En modo (a) Microsoft renueva el token en cada uso; el último se guarda
// en la tabla ms_token (ver supabase/ms_token.sql) para que nunca caduque
// mientras el dashboard se siga usando.
//
// Solo responde a usuarios logueados en el dashboard (JWT de Supabase).
//
// Rutas (GET salvo la última):
//   ?accion=diagnostico      -> prueba la conexión: lista las pestañas
//   (sin accion)             -> resumen de las pestañas "2025" y "2026" para el panel
//   ?imei=XXXX               -> filas completas (pestañas "2026" y "2025") cuyo IMEI / imei 2 contiene XXXX
//   ?entregas=1              -> pestaña "EQUI. POR TEC."
//   ?accion=reparaciones[&desde=AAAA-MM-DD][&hasta=AAAA-MM-DD] -> pestaña "REPARADOS"
//   POST {accion:"registrarEntregas", modo:"abrir"|"cerrar", imeis, tecnico?, categoria?}
//        -> "EQUI. POR TEC." (abrir/cerrar). Al cerrar, además: REPARADOS (si
//           hubo reparación), PIEZA / MUERTOS (según el destino) y "2026"
//           (chequeo/batería si es LOTE+ENCAJE; solo batería si es LOTE con
//           otro destino salvo MUERTOS; mensaje; mancha de cámara). MUERTOS
//           solo escribe su hoja. y REPARACION (destino Reparación). Con destino
//           ENCAJE o MUERTOS, el equipo se borra de PIEZA y REPARACION (retirarDeEspera)
//   POST {accion:"registrarPulidos", pulidor, imeis}  -> pestaña "2026": PULIDOR + FECHA DE PULIDO
//   ?accion=hojasEquipos[&hojas=2026,2025][&etag=X]   (sin &hojas: las 4 de abajo)
//        -> las tablas de DEVOLUCIONES, MUERTOS, PIEZA y REPARACION (texto tal
//           como se ve), leídas en paralelo. Si el archivo no cambió desde
//           `etag`, solo {sinCambios:true} (para el "en vivo").
//   POST {accion:"editarCelda", hoja, fila, columna, valor, imeiOriginal} / {accion:"agregarFila", hoja, valores}
//        / {accion:"borrarFila", hoja, fila, imeiOriginal} (la fila entera; las de abajo suben)
//        -> edición manual de emergencia en Equipos (permiso accion.editar)
//   POST {accion:"estadoCola" | "procesarCola" | "descartarConflictos"} -> copia al Excel
//        (solo la cuenta administradora)
//   POST {accion:"recargarDesdeExcel", hoja} -> el Excel vuelve a mandar en ESA hoja:
//        se copia entera a su tabla (para cuando alguien la editó a mano). Solo administrador.
//
// LA BASE DE DATOS MANDA (supabase/bd_primero.sql): todo se lee y se
// guarda en las tablas; cada cambio queda en cola_excel y se copia al
// Excel por detrás (procesarCola). Nadie debe editar el Excel a mano.
//   ?accion=version[&desde=VERSION] -> {version, hojas}: versión de los datos y
//        hojas que cambiaron desde `desde` (respaldo del "en vivo", ver avisarCambio)
//   POST {accion:"usuarios" | "guardarUsuario" | "crearUsuario"} -> vista
//        "Configuración": cuentas y permisos (solo administrador)
//   Cada ruta revisa los permisos de la cuenta (tabla usuarios).
//   ?accion=recorrido&imeis=IMEI[,IMEI2] -> movimientos de ese equipo en EQUI. POR TEC.,
//        REPARADOS, DEVOLUCIONES, MUERTOS, PIEZA y REPARACION (para la tarjeta del IMEI)
//   POST {accion:"registrarDevoluciones", items:[{imei, modelo, observacion}]}
//        -> pestaña "DEVOLUCIONES"
// ============================================================

// El Deno global (el que da Supabase), con otro nombre para que ni VS
// Code ni el editor de Supabase lo marquen en rojo.
// deno-lint-ignore no-explicit-any
const entorno = (globalThis as any).Deno;
// Marca este archivo como módulo, para que VS Code no lo mezcle con
// script.js (ambos tienen una función buscarPorImei).
export {};

const TENANT = entorno.env.get("MS_TENANT_ID") ?? "";
const CLIENT_ID = entorno.env.get("MS_CLIENT_ID") ?? "";
const CLIENT_SECRET = entorno.env.get("MS_CLIENT_SECRET") ?? "";
const REFRESH_TOKEN = entorno.env.get("MS_REFRESH_TOKEN") ?? "";
const MODO_PERSONAL = REFRESH_TOKEN !== "";
const USUARIO = MODO_PERSONAL ? "tu cuenta" : entorno.env.get("MS_USUARIO") ?? "serviciotecnico@catapu.com";
// Dónde se renueva el token personal (lo indica herramientas/token-onedrive.mjs).
const AUTORIDAD = entorno.env.get("MS_AUTORIDAD") || "consumers";
const SUPABASE_URL = entorno.env.get("SUPABASE_URL") ?? "";
const SUPABASE_SERVICE_KEY = entorno.env.get("SUPABASE_SERVICE_ROLE_KEY") ?? "";
const ARCHIVO = entorno.env.get("MS_ARCHIVO") ?? "PRODUCCION.xlsx";

const HOJA_TALLER = "2026";
const HOJA_ENTREGAS = "EQUI. POR TEC.";
const HOJA_REPARADOS = "REPARADOS";
const HOJA_PIEZA = "PIEZA";
const HOJA_MUERTOS = "MUERTOS";
const HOJA_REPARACION = "REPARACION"; // equipos que van a reparación (no confundir con REPARADOS)
const HOJA_DEVOLUCIONES = "DEVOLUCIONES";
// Pestañas que se pueden ver en la sección "Equipos" del dashboard.
const HOJAS_EQUIPOS = [HOJA_ENTREGAS, HOJA_DEVOLUCIONES, HOJA_MUERTOS, HOJA_PIEZA, HOJA_REPARACION];
// Las de los años también se ven ahí, pero son grandes (~11 mil filas):
// el dashboard las pide aparte (&hojas=2026), una por llamada.
const HOJAS_EQUIPOS_ANUALES = ["2026", "2025"];
const MAX_RESULTADOS_IMEI = 20;

// Perú no tiene horario de verano: siempre UTC-5.
const DESFASE_LIMA_MS = -5 * 3600 * 1000;

const COLUMNAS_PANEL = [
  "FECHA DE PULIDO", "PULIDO", "PULIDOR", "FECHA CAMBIO BATERIA", "BATERIA", "FECHA DE CHEQUEO",
  "CHEQUEO", "MODELO", "CAPACIDAD", "COLOR", "GRADO", "LOTE", "IMEI",
];
const COLUMNAS_PANEL_FECHA = ["FECHA DE PULIDO", "FECHA CAMBIO BATERIA", "FECHA DE CHEQUEO"];

const ENTREGAS_COLUMNAS = ["FECHA", "HORA", "IMEI", "TECNICO", "ESTADO", "FECHA C.", "HORA C."];
const ENTREGAS_FECHA = ["FECHA", "FECHA C."];
const ENTREGAS_HORA = ["HORA", "HORA C."];

const REPARADOS_COLUMNAS: [string, string][] = [
  ["FECHA DE REPARACION", "fecha"],
  ["TECNICO", "tecnico"],
  ["MODELO", "modelo"],
  ["FALLA", "falla"],
];

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
};

type Celda = string | number | boolean | null;

// ------------------------------------------------------------
// Entrada
// ------------------------------------------------------------
entorno.serve(async (req: Request) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: CORS });

  try {
    if (!esUsuarioLogueado(req)) return responder({ error: "No autorizado." }, 401);

    const url = new URL(req.url);
    const p = Object.fromEntries(url.searchParams);
    const cuerpo = req.method === "POST" ? await req.json().catch(() => ({})) : {};
    const accion = cuerpo.accion || p.accion || "";

    // Permisos de la cuenta (tabla "usuarios", ver supabase/usuarios.sql).
    const correo = correoDelToken(req);
    const yo = await permisosDe(correo);
    const sinPermiso = () => responder({ error: "Tu cuenta no tiene permiso para esto. Pídeselo al administrador." }, 403);
    const algunoDe = (prefijo: string) => yo.admin || [...yo.permisos].some((k) => k.startsWith(prefijo));
    const puede = (clave: string) => yo.admin || yo.permisos.has(clave);

    let resultado: unknown;
    if (accion === "diagnostico") {
      if (!yo.admin) return sinPermiso();
      resultado = await diagnostico();
    }
    else if (accion === "registrarEntregas") {
      if (!puede("accion.registrar_equipos")) return sinPermiso();
      resultado = await registrarEntregas(cuerpo);
    }
    else if (accion === "registrarPulidos") {
      if (!puede("produccion.pulidos")) return sinPermiso();
      resultado = await registrarPulidos(cuerpo);
    }
    else if (["estadoCola", "procesarCola", "descartarConflictos", "recargarDesdeExcel"].includes(accion)) {
      if (!yo.admin) return responder({ error: "Solo la cuenta administradora puede ver la copia al Excel." }, 403);
      resultado = accion === "estadoCola" ? await estadoCola()
        : accion === "procesarCola" ? await procesarColaAhora()
        : accion === "recargarDesdeExcel" ? await recargarDesdeExcel(String(cuerpo.hoja || ""))
        : await descartarConflictos();
    }
    else if (["usuarios", "guardarUsuario", "crearUsuario"].includes(accion)) {
      if (!yo.admin) return responder({ error: "Solo la cuenta administradora puede ver la configuración." }, 403);
      resultado = accion === "usuarios" ? await listarUsuarios()
        : accion === "guardarUsuario" ? await guardarUsuario(cuerpo)
        : await crearUsuario(cuerpo);
    }
    else if (accion === "editarCelda" || accion === "agregarFila" || accion === "borrarFila") {
      if (!puede("accion.editar") || !puede(`equipos.${String(cuerpo.hoja || "")}`)) {
        return responder({ error: "Tu cuenta no tiene permiso para editar." }, 403);
      }
      resultado = accion === "editarCelda" ? await editarCelda(cuerpo)
        : accion === "agregarFila" ? await agregarFila(cuerpo)
        : await borrarFila(cuerpo, correo);
    }
    else if (accion === "version") resultado = await versionBD(String(p.desde || ""));
    else if (accion === "hojasEquipos") {
      const pedidas = String(p.hojas || "");
      const nombres = (pedidas ? pedidas.split(",").map((h) => h.trim().toUpperCase()) : HOJAS_EQUIPOS)
        .filter((h) => puede(`equipos.${h}`));
      if (!nombres.length) {
        if (pedidas) return sinPermiso();
        resultado = { etag: "sin-permiso", hojas: {} };
      } else resultado = await hojasEquipos(String(p.etag || ""), nombres.join(","));
    }
    else if (accion === "recorrido") {
      if (!algunoDe("produccion.") && !algunoDe("equipos.")) return sinPermiso();
      resultado = await recorrido(String(p.imeis || ""));
    }
    else if (accion === "registrarDevoluciones") {
      if (!puede("accion.devoluciones")) return sinPermiso();
      resultado = await registrarDevoluciones(cuerpo);
    }
    else if (accion === "reparaciones") {
      if (!puede("reparacion")) return sinPermiso();
      resultado = await reparaciones(fechaValida(p.desde), fechaValida(p.hasta));
    }
    else if (p.imei) {
      if (!algunoDe("produccion.") && !algunoDe("equipos.") && !puede("tickets")) return sinPermiso();
      resultado = await buscarPorImei(p.imei);
    }
    else if (p.entregas) {
      if (!puede("produccion.equipos")) return sinPermiso();
      resultado = await entregas();
    }
    else {
      // El resumen también alimenta "Equipos por técnico" y "Pulidos" (modelo de cada IMEI).
      if (!algunoDe("produccion.")) return sinPermiso();
      resultado = await resumen();
    }

    return responder(resultado);
  } catch (err) {
    console.error(err);
    // El panel muestra este mensaje en pantalla en vez de quedarse cargando.
    return responder({ error: String((err as Error)?.message || err) });
  }
});

function responder(datos: unknown, estado = 200) {
  return new Response(JSON.stringify(datos), {
    status: estado,
    headers: { ...CORS, "Content-Type": "application/json; charset=utf-8" },
  });
}

// Supabase ya validó la firma del token antes de llegar aquí ("Verify
// JWT" activado). Solo falta confirmar que es un usuario logueado y no
// la clave pública del proyecto.
function esUsuarioLogueado(req: Request) {
  const token = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  const partes = token.split(".");
  if (partes.length !== 3) return false;
  try {
    const datos = JSON.parse(atob(partes[1].replace(/-/g, "+").replace(/_/g, "/")));
    return datos.role === "authenticated" && (!datos.exp || datos.exp * 1000 > Date.now());
  } catch {
    return false;
  }
}

// ------------------------------------------------------------
// Microsoft Graph
// ------------------------------------------------------------
let tokenCache: { valor: string; vence: number } | null = null;
let idArchivoCache = "";

async function tokenGraph() {
  if (tokenCache && tokenCache.vence > Date.now() + 60_000) return tokenCache.valor;
  if (MODO_PERSONAL) return tokenPersonal();
  if (!TENANT || !CLIENT_ID || !CLIENT_SECRET) {
    throw new Error("Faltan los secretos MS_TENANT_ID / MS_CLIENT_ID / MS_CLIENT_SECRET en Supabase.");
  }
  const resp = await fetch(`https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: CLIENT_ID,
      client_secret: CLIENT_SECRET,
      scope: "https://graph.microsoft.com/.default",
      grant_type: "client_credentials",
    }),
  });
  const datos = await resp.json();
  if (!resp.ok) {
    throw new Error("Microsoft rechazó las credenciales: " + (datos.error_description || datos.error || resp.status));
  }
  tokenCache = { valor: datos.access_token, vence: Date.now() + datos.expires_in * 1000 };
  return tokenCache.valor;
}

// ---- Modo OneDrive personal (token de usuario renovable) ----
// La tabla ms_token guarda el refresh token más reciente; el secreto
// MS_REFRESH_TOKEN es solo el punto de partida.
async function tablaToken(metodo: "GET" | "POST", valor?: string): Promise<string> {
  if (!SUPABASE_URL || !SUPABASE_SERVICE_KEY) return "";
  try {
    const resp = await fetch(`${SUPABASE_URL}/rest/v1/ms_token${metodo === "GET" ? "?id=eq.1&select=refresh_token" : ""}`, {
      method: metodo,
      headers: {
        apikey: SUPABASE_SERVICE_KEY,
        Authorization: "Bearer " + SUPABASE_SERVICE_KEY,
        "Content-Type": "application/json",
        Prefer: "resolution=merge-duplicates",
      },
      body: metodo === "POST" ? JSON.stringify({ id: 1, refresh_token: valor, actualizado: new Date().toISOString() }) : undefined,
    });
    if (!resp.ok) return "";
    return metodo === "GET" ? (await resp.json())[0]?.refresh_token || "" : "";
  } catch {
    return "";
  }
}

async function pedirTokenPersonal(refresh: string) {
  const cuerpo: Record<string, string> = {
    client_id: CLIENT_ID,
    grant_type: "refresh_token",
    refresh_token: refresh,
    scope: "Files.ReadWrite offline_access",
  };
  if (CLIENT_SECRET) cuerpo.client_secret = CLIENT_SECRET;
  const resp = await fetch(`https://login.microsoftonline.com/${AUTORIDAD}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams(cuerpo),
  });
  return { resp, datos: await resp.json() };
}

async function tokenPersonal() {
  if (!CLIENT_ID) throw new Error("Falta el secreto MS_CLIENT_ID en Supabase.");
  const guardado = await tablaToken("GET");
  let { resp, datos } = await pedirTokenPersonal(guardado || REFRESH_TOKEN);
  // Si el guardado ya no sirve (p. ej. se generó un MS_REFRESH_TOKEN nuevo), prueba con el secreto.
  if (!resp.ok && guardado && guardado !== REFRESH_TOKEN) ({ resp, datos } = await pedirTokenPersonal(REFRESH_TOKEN));
  if (!resp.ok) {
    throw new Error(
      "Microsoft rechazó el inicio de sesión (vuelve a generar MS_REFRESH_TOKEN con herramientas/token-onedrive.mjs): " +
        (datos.error_description || datos.error || resp.status)
    );
  }
  if (datos.refresh_token) await tablaToken("POST", datos.refresh_token);
  tokenCache = { valor: datos.access_token, vence: Date.now() + datos.expires_in * 1000 };
  return tokenCache.valor;
}

async function graph(ruta: string, opciones: { method?: string; body?: unknown } = {}): Promise<any> {
  // Ruta que trae una sesión de Excel (ver conSesion): "@sesion:ID@/users/...".
  const conMarca = ruta.match(/^@sesion:([^@]+)@/);
  const sesion = conMarca?.[1];
  if (conMarca) ruta = ruta.slice(conMarca[0].length);
  for (let intento = 0; ; intento++) {
    const resp = await fetch("https://graph.microsoft.com/v1.0" + ruta, {
      method: opciones.method || "GET",
      headers: {
        Authorization: "Bearer " + (await tokenGraph()),
        "Content-Type": "application/json",
        ...(sesion ? { "workbook-session-id": sesion } : {}),
      },
      body: opciones.body === undefined ? undefined : JSON.stringify(opciones.body),
    });
    // Excel en línea a veces responde 429/503/504 al "despertar" el archivo.
    if ([409, 429, 503, 504].includes(resp.status) && intento < 3) {
      const espera = Number(resp.headers.get("Retry-After")) || 2 ** intento;
      await new Promise((r) => setTimeout(r, espera * 1000));
      continue;
    }
    const texto = await resp.text();
    const datos = texto ? JSON.parse(texto) : {};
    if (!resp.ok) {
      const msg = datos?.error?.message || resp.statusText;
      if (resp.status === 403) {
        throw new Error(`Sin permiso (403) en ${ruta.split("?")[0].replace(/^\/users\/[^/]+/, "")}: ${msg}`);
      }
      const hoja = ruta.match(/\/worksheets\/([^/]+)/);
      if (resp.status === 404 && hoja) {
        throw new Error(`No existe la pestaña "${decodeURIComponent(hoja[1])}" en el Excel (404).`);
      }
      throw new Error(`Error de Microsoft (${resp.status}): ${msg}`);
    }
    return datos;
  }
}

// OneDrive personal: el del usuario que inició sesión (/me).
const DRIVE = MODO_PERSONAL ? "/me/drive" : `/users/${encodeURIComponent(USUARIO)}/drive`;

async function rutaLibro() {
  const drive = DRIVE;
  if (!idArchivoCache) idArchivoCache = (await ubicarArchivo(drive)).id;
  return `${drive}/items/${idArchivoCache}/workbook`;
}

// Abre una "sesión" de Excel y se la pasa a fn como "libro". Sin sesión,
// Excel en línea vuelve a abrir el archivo en CADA llamada (lento); con
// sesión lo mantiene abierto. La sesión viaja pegada al inicio de la
// ruta del libro y graph() la convierte en la cabecera que pide Microsoft.
// Si no se puede crear, sigue sin ella.
async function conSesion<T>(fn: (libro: string) => Promise<T>): Promise<T> {
  const libro = await rutaLibro();
  // Microsoft no ofrece sesiones de Excel en cuentas personales.
  if (MODO_PERSONAL) return fn(libro);
  let id = "";
  try {
    id = (await graph(`${libro}/createSession`, { method: "POST", body: { persistChanges: true } })).id || "";
  } catch (err) {
    console.warn("Sin sesión de Excel:", (err as Error).message);
  }
  if (!id) return fn(libro);
  const libroConSesion = `@sesion:${id}@${libro}`;
  try {
    return await fn(libroConSesion);
  } finally {
    // Se cierra "por detrás", sin hacer esperar la respuesta.
    const cerrar = graph(`${libroConSesion}/closeSession`, { method: "POST", body: {} }).catch(() => {});
    (globalThis as any).EdgeRuntime?.waitUntil?.(cerrar);
  }
}

// Primero prueba la ruta exacta (MS_ARCHIVO); si no está ahí, lo busca
// por nombre en todo el OneDrive (puede estar dentro de una carpeta).
async function ubicarArchivo(drive: string): Promise<{ id: string; ruta: string }> {
  const ruta = ARCHIVO.split("/").map(encodeURIComponent).join("/");
  try {
    const item = await graph(`${drive}/root:/${ruta}?$select=id,name,parentReference`);
    return { id: item.id, ruta: ARCHIVO };
  } catch (err) {
    if (!String((err as Error).message).includes("(404)")) {
      // Solo si falla se revisa el OneDrive en sí, para dar un error claro.
      try {
        await graph(`${drive}?$select=id`);
      } catch (e) {
        throw new Error(`No se encontró el OneDrive de "${USUARIO}". ${(e as Error).message}`);
      }
      throw err;
    }
  }

  // Se recorren las carpetas, nivel por nivel (el buscador de OneDrive no
  // funciona con el acceso de aplicación sin usuario).
  const nombre = ARCHIVO.split("/").pop()!.toLowerCase();
  let nivel: { id: string; ruta: string }[] = [{ id: "root", ruta: "" }];
  for (let profundidad = 0; profundidad < 4 && nivel.length; profundidad++) {
    const siguiente: { id: string; ruta: string }[] = [];
    for (const carpeta of nivel.slice(0, 40)) {
      const hijos = await graph(`${drive}/items/${carpeta.id}/children?$select=id,name,folder,file&$top=200`);
      for (const h of hijos.value || []) {
        const ruta = carpeta.ruta ? `${carpeta.ruta}/${h.name}` : h.name;
        if (h.file && String(h.name).toLowerCase() === nombre) return { id: h.id, ruta };
        if (h.folder) siguiente.push({ id: h.id, ruta });
      }
    }
    nivel = siguiente;
  }
  throw new Error(`No se encontró "${ARCHIVO}" en el OneDrive de ${USUARIO}.`);
}

function rutaHoja(libro: string, hoja: string) {
  return `${libro}/worksheets/${encodeURIComponent(hoja)}`;
}

function rangoUrl(libro: string, hoja: string, direccion: string) {
  return `${rutaHoja(libro, hoja)}/range(address='${encodeURIComponent(direccion)}')`;
}

// Último renglón/columna con datos (1-index). Una hoja vacía da 1x1.
async function tamanoUsado(libro: string, hoja: string) {
  const r = await graph(`${rutaHoja(libro, hoja)}/usedRange(valuesOnly=true)?$select=address,rowCount,columnCount`);
  const m = String(r.address).match(/!([A-Z]+)(\d+)/);
  const filaInicio = m ? Number(m[2]) : 1;
  const colInicio = m ? numeroColumna(m[1]) : 1;
  return {
    ultimaFila: filaInicio + r.rowCount - 1,
    ultimaColumna: colInicio + r.columnCount - 1,
  };
}

async function leerRango(libro: string, hoja: string, direccion: string): Promise<Celda[][]> {
  const r = await graph(`${rangoUrl(libro, hoja, direccion)}?$select=values`);
  return r.values || [];
}

// Formato y valores en UN solo PATCH (cada llamada a Excel tarda ~3 s
// en OneDrive personal, así que lo que cuenta es la cantidad de
// llamadas). Un null en values o numberFormat deja esa celda como está
// (probado: no pisa ni el valor ni el formato).
async function escribirRango(libro: string, hoja: string, direccion: string, values: Celda[][], numberFormat?: (string | null)[][]) {
  const conFormato = numberFormat?.some((f) => f.some((x) => x !== null));
  await graph(rangoUrl(libro, hoja, direccion), {
    method: "PATCH",
    body: conFormato ? { numberFormat, values } : { values },
  });
}

// Cabecera (fila 1, hasta AZ) y tamaño de una hoja, en paralelo.
async function tamanoYCabecera(libro: string, hoja: string) {
  const [tamano, filas] = await Promise.all([tamanoUsado(libro, hoja), leerRango(libro, hoja, "A1:AZ1")]);
  return { ...tamano, cabecera: (filas[0] || []).map((v) => normalizarCabecera(v).replace(/\s+/g, " ")) };
}

// Lee solo las columnas pedidas (una petición por columna, en paralelo):
// mucho más liviano que bajar toda la hoja.
async function leerColumnas(libro: string, hoja: string, indices: number[], filaDesde: number, filaHasta: number) {
  if (filaHasta < filaDesde) return indices.map(() => [] as Celda[]);
  return Promise.all(
    indices.map(async (i) => {
      const letra = letraColumna(i + 1);
      const valores = await leerRango(libro, hoja, `${letra}${filaDesde}:${letra}${filaHasta}`);
      return valores.map((f) => f[0]);
    }),
  );
}

// ------------------------------------------------------------
// Utilidades
// ------------------------------------------------------------
function letraColumna(n: number) {
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function numeroColumna(letras: string) {
  return letras.split("").reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
}

function normalizarCabecera(v: Celda) {
  return String(v ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toUpperCase();
}

function texto(v: Celda) {
  return v === null || v === undefined ? "" : String(v).trim();
}

function fechaValida(v?: string) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(v || "")) ? String(v) : "";
}

const EPOCA_EXCEL = Date.UTC(1899, 11, 30);

// Excel guarda fechas como número de días desde 30/12/1899.
function serialAFecha(v: Celda) {
  if (typeof v === "number" && v > 0) {
    const d = new Date(EPOCA_EXCEL + Math.round(v * 86400000));
    return d.toISOString().slice(0, 10);
  }
  // A veces la fecha está escrita como texto: "d/m/aaaa" (lo normal) o
  // "m/d/aaaa" (formato de EE.UU.; se reconoce cuando el 2.º número pasa de 12).
  const m = String(v ?? "").trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return "";
  let [dia, mes] = [Number(m[1]), Number(m[2])];
  if (mes > 12 && dia <= 12) [dia, mes] = [mes, dia];
  if (mes < 1 || mes > 12 || dia < 1 || dia > 31) return "";
  return `${m[3]}-${String(mes).padStart(2, "0")}-${String(dia).padStart(2, "0")}`;
}

function serialAHora(v: Celda) {
  if (typeof v !== "number") return texto(v);
  let minutos = Math.round((v - Math.floor(v)) * 1440);
  if (minutos >= 1440) minutos = 0;
  return `${String(Math.floor(minutos / 60)).padStart(2, "0")}:${String(minutos % 60).padStart(2, "0")}`;
}

// "Ahora" en Lima como número de serie de Excel (fecha + hora).
function ahoraSerial() {
  return (Date.now() + DESFASE_LIMA_MS - EPOCA_EXCEL) / 86400000;
}

function indiceObligatorio(cabecera: string[], nombre: string, hoja: string) {
  const i = cabecera.indexOf(nombre);
  if (i === -1) throw new Error(`Falta la columna "${nombre}" en la pestaña "${hoja}".`);
  return i;
}

// ------------------------------------------------------------
// Diagnóstico
// ------------------------------------------------------------
// Prueba cada paso por separado y no se detiene en el primer error, para
// ver exactamente dónde falla. No devuelve ningún secreto.
async function diagnostico() {
  tokenCache = null; // fuerza un token nuevo (con los permisos actuales)
  const pasos: Record<string, unknown> = {};
  const probar = async (nombre: string, fn: () => Promise<unknown>) => {
    try {
      pasos[nombre] = await fn();
      return true;
    } catch (err) {
      pasos[nombre] = "ERROR: " + (err as Error).message;
      return false;
    }
  };

  await probar("1_permisos_del_token", async () => {
    const t = await tokenGraph();
    if (MODO_PERSONAL) return "OK (cuenta personal)";
    const datos = JSON.parse(atob(t.split(".")[1].replace(/-/g, "+").replace(/_/g, "/")));
    return { roles: datos.roles || [], app: datos.app_displayname };
  });

  const usuario = DRIVE.replace(/\/drive$/, "");
  await probar("2_onedrive", async () => {
    const d = await graph(`${usuario}/drive?$select=id,driveType,webUrl`);
    return { tipo: d.driveType, url: d.webUrl };
  });

  await probar("3_archivos_en_raiz", async () => {
    const r = await graph(`${usuario}/drive/root/children?$select=name&$top=50`);
    return r.value.map((i: { name: string }) => i.name);
  });

  let id = "";
  await probar("4_archivo", async () => {
    const a = await ubicarArchivo(`${usuario}/drive`);
    id = a.id;
    return a.ruta;
  });

  if (id) {
    idArchivoCache = id;
    await probar("5_pestanas_excel", async () => {
      const hojas = await graph(`${usuario}/drive/items/${id}/workbook/worksheets?$select=name`);
      const pestanas = hojas.value.map((h: { name: string }) => h.name);
      const faltan = [HOJA_TALLER, HOJA_ENTREGAS, HOJA_REPARADOS].filter((n) => !pestanas.includes(n));
      return { pestanas, faltan };
    });
  }
  return { usuario: USUARIO, archivo: ARCHIVO, pasos };
}

// ------------------------------------------------------------
// Resumen (pestañas "2025" y "2026")
// ------------------------------------------------------------
// De la más antigua a la más nueva: si un IMEI se repite, la fila más
// reciente queda al final. Si falta alguna pestaña, se omite.
const HOJAS_RESUMEN = ["2025", "2026"];

async function resumen() {
  // Migrado a la base de datos: se lee de ahí (y se revisa el Excel por detrás).
  if (await migradas(...HOJAS_ANUALES_BD)) {
    revisarColaEnSegundoPlano();
    return resumenDesdeBD();
  }
  const inicio = Date.now();
  const libro = await rutaLibro();
  const porHoja = await Promise.all(
    HOJAS_RESUMEN.map((hoja) =>
      leerHojaProduccion(libro, hoja).catch((err) => {
        if (String((err as Error).message).includes("No existe la pestaña")) return { filas: [] as string[][], faltan: [] as string[] };
        throw err;
      })
    ),
  );
  const avisos = porHoja
    .map((h, i) => (h.faltan.length ? `${HOJAS_RESUMEN[i]}: faltan ${h.faltan.join(", ")}` : ""))
    .filter(Boolean);

  return {
    columnas: COLUMNAS_PANEL,
    filas: porHoja.flatMap((h) => h.filas),
    hojas: HOJAS_RESUMEN,
    avisos,
    generado: new Date().toISOString(),
    ms: { total: Date.now() - inicio },
  };
}

// Lee las columnas del panel de una pestaña. Si a una pestaña le falta
// alguna columna (ej. batería en 2025), esa queda vacía; solo es error si
// no tiene ninguna de las fechas.
async function leerHojaProduccion(libro: string, hoja: string) {
  const { ultimaFila, ultimaColumna } = await tamanoUsado(libro, hoja);
  const igualar = (v: Celda) => normalizarCabecera(v).replace(/\s+/g, " ");
  const cabecera = (await leerRango(libro, hoja, `A1:${letraColumna(ultimaColumna)}1`))[0].map(igualar);
  const indices = COLUMNAS_PANEL.map((n) => cabecera.indexOf(n));
  const faltan = COLUMNAS_PANEL.filter((_, j) => indices[j] === -1);
  if (COLUMNAS_PANEL_FECHA.every((n) => faltan.includes(n))) {
    throw new Error(`La pestaña "${hoja}" no tiene ninguna columna de fecha (${COLUMNAS_PANEL_FECHA.join(", ")}).`);
  }

  const presentes = indices.filter((i) => i !== -1);
  const leidas = await leerColumnas(libro, hoja, presentes, 2, ultimaFila);
  const columnas = indices.map((i) => (i === -1 ? [] : leidas[presentes.indexOf(i)]));

  const esFecha = COLUMNAS_PANEL.map((n) => COLUMNAS_PANEL_FECHA.includes(n));
  const filas: string[][] = [];
  const total = Math.max(0, ultimaFila - 1);
  for (let r = 0; r < total; r++) {
    const fila = columnas.map((col, j) => (esFecha[j] ? serialAFecha(col[r]) : texto(col[r])));
    if (fila.some((c) => c !== "")) filas.push(fila);
  }
  return { filas, faltan };
}

// ------------------------------------------------------------
// Búsqueda por IMEI (filas completas)
// ------------------------------------------------------------
// Busca en las pestañas de los años (la más reciente primero), sin
// importar fechas. Cada fila trae "HOJA" para saber de qué año salió.
const HOJAS_BUSQUEDA_IMEI = ["2026", "2025"];

async function buscarPorImei(textoBuscado: string) {
  const buscado = String(textoBuscado).replace(/\s+/g, "");
  if (buscado.length < 4) return { total: 0, filas: [] };
  if (await migradas(...HOJAS_ANUALES_BD)) {
    revisarColaEnSegundoPlano();
    return buscarPorImeiEnBD(buscado);
  }

  const libro = await rutaLibro();
  // Las dos pestañas se leen en paralelo; si alguna no existe, se omite.
  const resultados = await Promise.all(
    HOJAS_BUSQUEDA_IMEI.map((hoja) =>
      buscarImeiEnHoja(libro, hoja, buscado).catch((err) => {
        if (String((err as Error).message).includes("No existe la pestaña")) return { total: 0, filas: [] };
        throw err;
      })
    ),
  );
  return {
    total: resultados.reduce((n, r) => n + r.total, 0),
    filas: resultados.flatMap((r) => r.filas).slice(0, MAX_RESULTADOS_IMEI),
  };
}

async function buscarImeiEnHoja(libro: string, hoja: string, buscado: string) {
  const { ultimaFila, ultimaColumna } = await tamanoUsado(libro, hoja);
  if (ultimaFila < 2) return { total: 0, filas: [] as Record<string, Celda>[] };
  const letraFin = letraColumna(ultimaColumna);
  const cabecera = (await leerRango(libro, hoja, `A1:${letraFin}1`))[0].map((c) => texto(c));

  // "IMEI" / "imei 2" con cualquier combinación de mayúsculas.
  const indicesImei = cabecera
    .map((n, i) => (["IMEI", "IMEI 2"].includes(normalizarCabecera(n)) ? i : -1))
    .filter((i) => i !== -1);
  const columnas = await leerColumnas(libro, hoja, indicesImei, 2, ultimaFila);
  const coincidencias = new Set<number>();
  columnas.forEach((col) =>
    col.forEach((v, i) => {
      if (texto(v).includes(buscado)) coincidencias.add(i + 2);
    })
  );

  const numeros = [...coincidencias].sort((a, b) => a - b);
  const filas = await Promise.all(
    numeros.slice(0, MAX_RESULTADOS_IMEI).map(async (n) => {
      const valores = (await leerRango(libro, hoja, `A${n}:${letraFin}${n}`))[0] || [];
      const objeto: Record<string, Celda> = { HOJA: hoja };
      cabecera.forEach((nombre, i) => {
        if (!nombre) return;
        // Las columnas de fecha viajan como "AAAA-MM-DD" (el panel las muestra en es-PE).
        objeto[nombre] = normalizarCabecera(nombre).startsWith("FECHA") ? serialAFecha(valores[i]) : valores[i];
      });
      return objeto;
    }),
  );
  return { total: numeros.length, filas };
}

// ------------------------------------------------------------
// Equipos por técnico (pestaña "EQUI. POR TEC.")
// ------------------------------------------------------------
// La cabecera no está en la fila 1: se busca la fila con FECHA y TECNICO.
async function cabeceraEntregas(libro: string) {
  // En paralelo: tamaño de la hoja y las primeras filas (hasta la columna
  // AZ, de sobra) para encontrar los encabezados.
  const [{ ultimaFila, ultimaColumna }, primeras] = await Promise.all([
    tamanoUsado(libro, HOJA_ENTREGAS),
    leerRango(libro, HOJA_ENTREGAS, "A1:AZ5"),
  ]);
  for (let r = 0; r < primeras.length; r++) {
    const fila = primeras[r].map((c) => texto(c));
    if (fila.includes("FECHA") && fila.includes("TECNICO")) {
      return { filaCabecera: r + 1, cabecera: fila, ultimaFila, ultimaColumna };
    }
  }
  throw new Error(`No se encontró la fila de encabezados ("FECHA"/"TECNICO") en la pestaña "${HOJA_ENTREGAS}".`);
}

async function entregas() {
  if (await migradas(HOJA_ENTREGAS)) {
    revisarColaEnSegundoPlano();
    return entregasDesdeBD();
  }
  const inicio = Date.now();
  const libro = await rutaLibro();
  const { filaCabecera, cabecera, ultimaFila } = await cabeceraEntregas(libro);
  const indices = ENTREGAS_COLUMNAS.map((n) => indiceObligatorio(cabecera, n, HOJA_ENTREGAS));
  // DESTINO es opcional: sin esa columna, va vacío.
  const iDestino = cabecera.indexOf("DESTINO");
  const columnas = await leerColumnas(
    libro, HOJA_ENTREGAS, iDestino === -1 ? indices : [...indices, iDestino], filaCabecera + 1, ultimaFila,
  );
  if (iDestino === -1) columnas.push([]);
  const nombres = [...ENTREGAS_COLUMNAS, "DESTINO"];

  const filas: string[][] = [];
  const total = Math.max(0, ultimaFila - filaCabecera);
  for (let r = 0; r < total; r++) {
    const fila = columnas.map((col, j) => {
      const nombre = nombres[j];
      const v = col[r];
      // Hay fechas reales y otras escritas como texto ("20/11/2026"): ambas a "AAAA-MM-DD".
      if (ENTREGAS_FECHA.includes(nombre)) return serialAFecha(v) || texto(v);
      if (ENTREGAS_HORA.includes(nombre)) return serialAHora(v);
      return texto(v);
    });
    if (fila.some((c) => c !== "")) filas.push(fila);
  }

  return { columnas: nombres, filas, generado: new Date().toISOString(), ms: { total: Date.now() - inicio } };
}

// ------------------------------------------------------------
// Escaneo: abrir / cerrar equipos
// ------------------------------------------------------------
// Una reparación hecha al equipo (va a REPARADOS). Un equipo puede traer
// varias (y de técnicos distintos): una fila de REPARADOS por cada una.
type Reparacion = { reparacion: string; categoria: string; tecnico: string };
type ItemCierre = {
  imei: string; mensaje: string; destino: string; mancha: string; reparacion: string;
  categoria: string; tecnicoReparacion: string; modelo: string;
  reparaciones: Reparacion[];
  detalle: string; lote: string; // observación (Pieza) o motivo (Muertos); lote de 2026
  falla: string; // por qué va a reparación (destino Reparación -> hoja REPARACION)
};

async function registrarEntregas(c: any) {
  const lista = Array.isArray(c.imeis) ? c.imeis : [];
  const t = (v: unknown) => String(v ?? "").trim();

  if (c.modo === "abrir") {
    const imeis = lista.map(t).filter(Boolean);
    if (!imeis.length) throw new Error("No hay ningún IMEI para procesar.");
    return abrirEquipos(imeis, t(c.tecnico), t(c.categoria));
  }
  if (c.modo === "cerrar") {
    const items: ItemCierre[] = lista
      .map((o: any) => ({
        imei: t(o?.imei), mensaje: t(o?.mensaje), destino: t(o?.destino), mancha: t(o?.mancha).toUpperCase(),
        reparacion: t(o?.reparacion),
        categoria: t(o?.categoria), tecnicoReparacion: t(o?.tecnicoReparacion), modelo: t(o?.modelo),
        detalle: t(o?.detalle).toUpperCase(), lote: t(o?.lote), falla: t(o?.falla).toUpperCase(),
        // Lista de reparaciones; si no viene, la única de reparacion/categoria/tecnicoReparacion.
        reparaciones: (Array.isArray(o?.reparaciones) ? o.reparaciones : [{ reparacion: o?.reparacion, categoria: o?.categoria, tecnico: o?.tecnicoReparacion }])
          .map((r: any) => ({ reparacion: t(r?.reparacion), categoria: t(r?.categoria), tecnico: t(r?.tecnico) }))
          .filter((r: Reparacion) => r.reparacion),
      }))
      .filter((o: ItemCierre) => o.imei);
    if (!items.length) throw new Error("No hay ningún IMEI para procesar.");
    // Mensaje y mancha de cámara solo valen con destino ENCAJE (cualquier origen).
    // MUERTOS solo va a su hoja (y se cierra en EQUI. POR TEC.): nada de REPARADOS.
    for (const o of items) {
      if (sinTildes(o.destino) !== "ENCAJE") o.mensaje = o.mancha = "";
      if (sinTildes(o.destino) === "MUERTOS") o.reparaciones = [];
    }
    return cerrarEquipos(items);
  }
  throw new Error(`Modo desconocido: "${c.modo}".`);
}

// IMEI como número (la columna tiene formato "número sin decimales").
// Los IMEI tienen 15 dígitos: caben exactos en un número.
function imeiCelda(imei: string): Celda {
  return /^\d{1,15}$/.test(imei) ? Number(imei) : imei;
}

const FMT_FECHA = "dd/mm/yyyy";
const FMT_FECHA_TABLA = "d/m/yyyy"; // el de las tablas (DEVOLUCIONES, PIEZA, MUERTOS, REPARACION)
const FMT_HORA = "HH:mm";
const FMT_IMEI = "0";

async function abrirEquipos(imeis: string[], tecnico: string, categoria: string) {
  if (!tecnico) throw new Error("Falta elegir el técnico.");
  if (!categoria) throw new Error("Falta elegir el origen.");

  const cabecera = await cabeceraBD(HOJA_ENTREGAS);
  const col = columnaDe(cabecera, HOJA_ENTREGAS);
  const iFecha = col("FECHA"), iHora = col("HORA"), iImei = col("IMEI");
  const iTecnico = col("TECNICO"), iEstado = col("ESTADO");
  // El origen elegido en el escaneo (Lote/Reparación/Garantia) va en la
  // columna ORIGEN, si existe; si no, no se anota.
  const iOrigen = indiceEnCabecera(cabecera, "ORIGEN");

  const ahora = ahoraSerial();
  const hoy = Math.floor(ahora);
  await guardar(HOJA_ENTREGAS, {
    nuevas: imeis.map((imei) => {
      const valores: Valores = {
        [iFecha]: hoy, [iHora]: ahora - hoy, [iImei]: imeiCelda(imei),
        [iTecnico]: tecnico.toUpperCase(), [iEstado]: "ABIERTO",
      };
      if (iOrigen !== -1) valores[iOrigen] = categoria.toUpperCase();
      return { valores, formatos: { [iFecha]: FMT_FECHA, [iHora]: FMT_HORA, [iImei]: FMT_IMEI } };
    }),
  });
  return { ok: true, agregados: imeis.length };
}

async function cerrarEquipos(items: ItemCierre[]) {
  const cabecera = await cabeceraBD(HOJA_ENTREGAS);
  const col = columnaDe(cabecera, HOJA_ENTREGAS);
  const iEstado = col("ESTADO"), iFechaC = col("FECHA C."), iHoraC = col("HORA C.");
  col("IMEI");
  col("TECNICO");
  const iMensaje = indiceEnCabecera(cabecera, "MENSAJE"), iDestino = indiceEnCabecera(cabecera, "DESTINO");

  // Filas de estos IMEI en EQUI. POR TEC., la más reciente primero.
  const imeis = [...new Set(items.map((i) => i.imei))];
  const filasEqui: { fila: number; imei: string; estado: string; tecnico: string; origen: string }[] =
    (await bd(
      `entregas?hoja=eq.${enc(HOJA_ENTREGAS)}&imei=in.(${listaPostgrest(imeis)})` +
        `&select=fila,imei,estado,tecnico,origen&order=fila.desc`,
    )) || [];

  // Lo que además se anota en la pestaña "2026" (ver anotarEnTaller).
  const paraTaller: EquipoTaller[] = [];
  const ahora = ahoraSerial();
  const hoy = Math.floor(ahora);
  const cerrados: string[] = [];
  const noEncontrados: string[] = [];
  const reparaciones: { item: ItemCierre; tecnico: string }[] = [];
  const aPieza: { item: ItemCierre; tecnico: string }[] = [];
  const aMuertos: ItemCierre[] = [];
  const aReparacion: { item: ItemCierre; tecnico: string }[] = [];
  const yaCerradas = new Set<number>();
  const cierres: Cambio[] = [];

  for (const item of items) {
    // La fila ABIERTO más reciente con ese IMEI.
    const r = filasEqui.find(
      (f) => !yaCerradas.has(f.fila) && texto(f.imei) === item.imei && texto(f.estado).toUpperCase() === "ABIERTO",
    );
    if (!r) {
      noEncontrados.push(item.imei);
      continue;
    }
    yaCerradas.add(r.fila);
    const valores: Valores = { [iEstado]: "CERRADO", [iFechaC]: hoy, [iHoraC]: ahora - hoy };
    if (iMensaje !== -1 && item.mensaje) valores[iMensaje] = item.mensaje;
    if (iDestino !== -1 && item.destino) valores[iDestino] = item.destino.toUpperCase();
    cierres.push({ fila: r.fila, valores, formatos: { [iFechaC]: FMT_FECHA, [iHoraC]: FMT_HORA } });

    cerrados.push(item.imei);
    const tecnico = texto(r.tecnico);
    const esLote = sinTildes(texto(r.origen)) === "LOTE";
    const esLoteEncaje = esLote && sinTildes(item.destino) === "ENCAJE";
    // Batería en "2026" solo si el origen es LOTE, con cualquier destino
    // menos MUERTOS (con ENCAJE ya la anota el chequeo), con el técnico que
    // tenía el equipo.
    const esMuerto = sinTildes(item.destino) === "MUERTOS";
    const conBateria = esLote && !esLoteEncaje && !esMuerto;
    if (esLoteEncaje || conBateria || item.mensaje || item.mancha) {
      paraTaller.push({
        imei: item.imei,
        tecnicoChequeo: esLoteEncaje ? tecnico.toUpperCase() : "",
        mensaje: item.mensaje,
        mancha: item.mancha,
        tecnicoBateria: conBateria ? tecnico.toUpperCase() : "",
      });
    }
    // Una fila de REPARADOS por reparación. Si no se eligió quién reparó,
    // se asume el técnico que tenía el equipo.
    for (const r of item.reparaciones) {
      reparaciones.push({ item: { ...item, reparacion: r.reparacion, categoria: r.categoria }, tecnico: r.tecnico || tecnico });
    }
    const destino = sinTildes(item.destino);
    if (destino === "PIEZA") aPieza.push({ item, tecnico: tecnico.toUpperCase() });
    if (destino === "MUERTOS") aMuertos.push(item);
    if (destino === "REPARACION") aReparacion.push({ item, tecnico: tecnico.toUpperCase() });
  }

  if (cierres.length) await guardar(HOJA_ENTREGAS, { actualizar: cierres });
  if (reparaciones.length) await anotarReparaciones(reparaciones);

  // PIEZA, MUERTOS y REPARACION: el cierre ya quedó guardado; si fallan, solo se avisa.
  const intentar = async (fn: () => Promise<number>) => {
    try {
      return await fn();
    } catch (err) {
      return { error: (err as Error).message };
    }
  };
  const piezas = aPieza.length ? await intentar(() => anotarPiezas(aPieza)) : 0;
  const muertos = aMuertos.length ? await intentar(() => anotarMuertos(aMuertos)) : 0;
  const enReparacion = aReparacion.length ? await intentar(() => anotarEnReparacion(aReparacion)) : 0;
  // Los que salen a ENCAJE o a MUERTOS ya no están en PIEZA ni en REPARACION: se quitan de ahí.
  const salen = items.filter((i) => cerrados.includes(i.imei) && DESTINOS_QUE_RETIRAN.includes(sinTildes(i.destino)));
  const retirados = salen.length ? await intentar(() => retirarDeEspera(salen)) : 0;

  // Lo de "2026" va al final y aparte: si falla, el cierre ya quedó
  // guardado y solo se avisa.
  let taller: Awaited<ReturnType<typeof anotarEnTaller>> | { error: string } | null = null;
  if (paraTaller.length) {
    try {
      taller = await anotarEnTaller(paraTaller);
    } catch (err) {
      taller = { error: (err as Error).message };
    }
  }
  return { ok: true, cerrados, noEncontrados, reparados: reparaciones.length, piezas, muertos, enReparacion, retirados, taller };
}

function sinTildes(v: string) {
  return v.normalize("NFD").replace(/[̀-ͯ]/g, "").trim().toUpperCase();
}

// "% BATERIA" como número 0–100. Acepta 89, 0.89 (celda con formato %)
// y "89%". null si está vacía o no se entiende.
function porcentajeBateria(v: Celda): number | null {
  if (typeof v === "number") return v <= 1 ? v * 100 : v;
  const n = parseFloat(texto(v).replace("%", "").replace(",", "."));
  if (isNaN(n)) return null;
  return n <= 1 ? n * 100 : n;
}

// Al cerrar, en la fila del equipo en "2026":
// - Si es de LOTE y va a ENCAJE (tecnicoChequeo no vacío):
//   - FECHA DE CHEQUEO = hoy, CHEQUEO = técnico.
//   - Batería según "% BATERIA":
//       89% o menos -> FECHA CAMBIO BATERIA = hoy, BATERIA = técnico.
//       90% o más   -> BATERIA = "PASA" (sin fecha).
//       vacío       -> no se toca la batería (se avisa).
// - Si trae mensaje (solo con destino ENCAJE, cualquier origen): va en MENSAJE,
//   reemplazando lo que hubiera.
// - Si se marcó mancha de cámara (solo ENCAJE): "LEVE" en MANCHA DE CAMARA.
// - Si es de LOTE con otro destino (tecnicoBateria no vacío): la misma regla de batería de
//   arriba, con el técnico que tenía el equipo (no se anota chequeo).
type EquipoTaller = { imei: string; tecnicoChequeo: string; mensaje: string; mancha: string; tecnicoBateria: string };
const COLUMNAS_FECHA_TALLER = ["FECHA CAMBIO BATERIA", "FECHA DE CHEQUEO"];

async function anotarEnTaller(equipos: EquipoTaller[]) {
  const hoja = HOJA_TALLER;
  const hayChequeos = equipos.some((e) => e.tecnicoChequeo);
  const hayBaterias = equipos.some((e) => e.tecnicoBateria);
  const columnas = [
    ...(hayChequeos ? ["FECHA DE CHEQUEO", "CHEQUEO"] : []),
    ...(hayChequeos || hayBaterias ? ["FECHA CAMBIO BATERIA", "BATERIA"] : []),
    ...(equipos.some((e) => e.mensaje) ? ["MENSAJE"] : []),
    ...(equipos.some((e) => e.mancha) ? ["MANCHA DE CAMARA"] : []),
  ];
  const cabecera = await cabeceraBD(hoja);
  const col = columnaDe(cabecera, hoja);
  const indice: Record<string, number> = {};
  for (const n of columnas) indice[n] = col(n);
  const filaPorImei = await filasTallerPorImei(equipos.map((e) => e.imei));

  const hoy = Math.floor(ahoraSerial());
  const cambios = new Map<number, Valores>();
  const anotados: string[] = [];
  const mensajes: string[] = [];
  const manchas: string[] = [];
  const baterias: string[] = [];
  const noEstan: string[] = [];
  const sinPorcentaje: string[] = [];

  for (const { imei, tecnicoChequeo, mensaje, mancha, tecnicoBateria } of equipos) {
    const equipo = filaPorImei.get(imei);
    if (!equipo) {
      noEstan.push(imei);
      continue;
    }
    // Si el mismo IMEI vino dos veces, se sigue sobre lo ya preparado.
    const valores = cambios.get(equipo.fila) || {};
    const poner = (columna: string, valor: Celda) => (valores[indice[columna]] = valor);
    // Según "% BATERIA": 90% o más -> "PASA" (sin fecha); menos -> fecha de
    // hoy + técnico; vacío -> no se toca (se avisa). true si se anotó.
    const anotarBateria = (tecnico: string) => {
      const pct = porcentajeBateria(equipo.bateria_pct);
      if (pct === null) {
        sinPorcentaje.push(imei);
        return false;
      }
      if (pct >= 90) poner("BATERIA", "PASA");
      else {
        poner("FECHA CAMBIO BATERIA", hoy);
        poner("BATERIA", tecnico);
      }
      return true;
    };

    if (tecnicoChequeo) {
      poner("FECHA DE CHEQUEO", hoy);
      poner("CHEQUEO", tecnicoChequeo);
      anotarBateria(tecnicoChequeo);
      anotados.push(imei);
    }
    if (mensaje) {
      poner("MENSAJE", mensaje);
      mensajes.push(imei);
    }
    if (mancha) {
      poner("MANCHA DE CAMARA", mancha);
      manchas.push(imei);
    }
    if (tecnicoBateria && anotarBateria(tecnicoBateria)) baterias.push(imei);
    cambios.set(equipo.fila, valores);
  }

  if (cambios.size) {
    const actualizar: Cambio[] = [...cambios].map(([fila, valores]) => {
      const formatos: Formatos = {};
      for (const n of COLUMNAS_FECHA_TALLER) if (indice[n] !== undefined && valores[indice[n]] !== undefined) formatos[indice[n]] = FMT_FECHA;
      return { fila, valores, formatos };
    });
    await guardar(hoja, { actualizar });
  }
  return { anotados, mensajes, manchas, baterias, noEstan, sinPorcentaje };
}

// Pestaña "2026": IMEI -> su fila (la más de abajo, la más reciente;
// busca en "IMEI" e "IMEI 2"), con lo que hace falta de ella.
type FilaTaller = { fila: number; bateria_pct: number | null; pulidor: string | null; modelo: string | null };
async function filasTallerPorImei(imeis: string[]) {
  const mapa = new Map<string, FilaTaller>();
  const buscados = [...new Set(imeis.filter(Boolean))];
  if (!buscados.length) return mapa;
  const lista = listaPostgrest(buscados);
  const filas: (FilaTaller & { imei: string | null; imei2: string | null })[] =
    (await bd(
      `equipos?hoja=eq.${enc(HOJA_TALLER)}&or=(imei.in.(${lista}),imei2.in.(${lista}))` +
        `&select=fila,imei,imei2,bateria_pct,pulidor,modelo&order=fila.asc`,
    )) || [];
  for (const f of filas) {
    for (const i of [f.imei, f.imei2]) if (i && buscados.includes(i)) mapa.set(i, f); // la de más abajo gana
  }
  return mapa;
}

// ------------------------------------------------------------
// Pulidos (pestaña "2026": PULIDOR + FECHA DE PULIDO)
// ------------------------------------------------------------
async function registrarPulidos(c: any) {
  const pulidor = String(c.pulidor ?? "").trim().toUpperCase();
  if (!pulidor) throw new Error("Falta elegir quién pulió.");
  const imeis = [...new Set((Array.isArray(c.imeis) ? c.imeis : []).map((v: unknown) => String(v ?? "").trim()).filter(Boolean))] as string[];
  if (!imeis.length) throw new Error("No hay ningún IMEI para procesar.");
  return pulirEquipos(imeis, pulidor);
}

async function pulirEquipos(imeis: string[], pulidor: string) {
  const hoja = HOJA_TALLER;
  const cabecera = await cabeceraBD(hoja);
  const col = columnaDe(cabecera, hoja);
  const iPulidor = col("PULIDOR"), iFecha = col("FECHA DE PULIDO");
  const filaPorImei = await filasTallerPorImei(imeis);

  const hoy = Math.floor(ahoraSerial());
  const cambios = new Map<number, Cambio>();
  const pulidos: string[] = [];
  const noEncontrados: string[] = [];
  const yaPulidos: { imei: string; pulidor: string }[] = [];

  for (const imei of imeis) {
    const equipo = filaPorImei.get(imei);
    if (!equipo) {
      noEncontrados.push(imei);
      continue;
    }
    // Si ya tiene pulidor, no se pisa: se avisa.
    const anterior = texto(equipo.pulidor);
    if (anterior) {
      yaPulidos.push({ imei, pulidor: anterior });
      continue;
    }
    cambios.set(equipo.fila, { fila: equipo.fila, valores: { [iPulidor]: pulidor, [iFecha]: hoy }, formatos: { [iFecha]: FMT_FECHA } });
    pulidos.push(imei);
  }

  if (cambios.size) await guardar(hoja, { actualizar: [...cambios.values()] });
  return { ok: true, pulidos, noEncontrados, yaPulidos };
}

// ------------------------------------------------------------
// PIEZA, MUERTOS, REPARACION y DEVOLUCIONES (tablas de Excel)
// ------------------------------------------------------------
// Filas nuevas al final de la hoja. `armar` llena `valores` usando
// `col("NOMBRE")` para ubicar columnas. N° (si la hoja lo tiene) sigue
// al mayor que ya hay. `formatos`: {nombre de columna: formato}.
async function agregarFilas(
  hoja: string, cantidad: number,
  armar: (valores: Valores, col: (...nombres: string[]) => number, i: number) => void,
  formatos: Record<string, string>,
) {
  const cabecera = await cabeceraBD(hoja);
  const col = columnaDe(cabecera, hoja);
  const iNumero = indiceEnCabecera(cabecera, "N°", "Nº");
  let numero = iNumero === -1 ? 0 : await ultimoNumero(hoja);
  const fmt: Formatos = {};
  for (const [nombre, formato] of Object.entries(formatos)) fmt[col(nombre)] = formato;
  const nuevas: Cambio[] = [];
  for (let i = 0; i < cantidad; i++) {
    const valores: Valores = {};
    if (iNumero !== -1) valores[iNumero] = ++numero;
    armar(valores, col, i);
    nuevas.push({ valores, formatos: fmt });
  }
  await guardar(hoja, { nuevas });
  return cantidad;
}

// "DIAS EN PIEZAS": la misma fórmula que el resto de filas ({fila} se
// cambia por la fila del Excel al escribirla).
function formulaDiasEnPiezas(iFecha: number) {
  return `=DATEDIF(${letraColumna(iFecha + 1)}{fila},TODAY(),"D")`;
}

// PIEZA: N°, FECHA, IMEI, MODELO, OBSERVACION, LOTE, RESPONSABLE y DIAS EN PIEZAS.
async function anotarPiezas(equipos: { item: ItemCierre; tecnico: string }[]) {
  const hoy = Math.floor(ahoraSerial());
  return agregarFilas(HOJA_PIEZA, equipos.length, (v, col, i) => {
    const iFecha = col("FECHA");
    const { item, tecnico } = equipos[i];
    v[iFecha] = hoy;
    v[col("IMEI")] = imeiCelda(item.imei);
    v[col("MODELO")] = item.modelo.toUpperCase();
    v[col("OBSERVACION", "OBERVACION", "OBSERVACIONES")] = item.detalle;
    v[col("LOTE")] = item.lote.toUpperCase();
    v[col("RESPONSABLE")] = tecnico;
    v[col("DIAS EN PIEZAS")] = formulaDiasEnPiezas(iFecha);
  }, { FECHA: FMT_FECHA_TABLA, IMEI: FMT_IMEI });
}

// MUERTOS: FECHA, MODELO, IMEI, MOTIVO.
async function anotarMuertos(equipos: ItemCierre[]) {
  const hoy = Math.floor(ahoraSerial());
  return agregarFilas(HOJA_MUERTOS, equipos.length, (v, col, i) => {
    const item = equipos[i];
    v[col("FECHA")] = hoy;
    v[col("MODELO")] = item.modelo.toUpperCase();
    v[col("IMEI")] = imeiCelda(item.imei);
    v[col("MOTIVO")] = item.detalle;
  }, { FECHA: FMT_FECHA_TABLA, IMEI: FMT_IMEI });
}

// REPARACION (equipos enviados a reparación): N°, FECHA, MODELO, IMEI,
// FALLA (lo escrito al cerrar), RESPONSABLE (técnico que tenía el
// equipo). La columna DIAS no se toca.
async function anotarEnReparacion(equipos: { item: ItemCierre; tecnico: string }[]) {
  const hoy = Math.floor(ahoraSerial());
  return agregarFilas(HOJA_REPARACION, equipos.length, (v, col, i) => {
    const { item, tecnico } = equipos[i];
    v[col("FECHA")] = hoy;
    v[col("MODELO")] = item.modelo.toUpperCase();
    v[col("IMEI")] = imeiCelda(item.imei);
    v[col("FALLA")] = item.falla;
    v[col("RESPONSABLE")] = tecnico;
  }, { FECHA: FMT_FECHA_TABLA, IMEI: FMT_IMEI });
}

// Equipos que salen a ENCAJE o MUERTOS: se borran sus filas de PIEZA y REPARACION
// (rpc borrar_fila, supabase/borrar_filas.sql: las filas de abajo suben
// una, como en el Excel, y el borrado se copia al Excel por la cola). De
// abajo hacia arriba, para que las filas que faltan no se muevan.
const HOJAS_EN_ESPERA = [HOJA_PIEZA, HOJA_REPARACION];
const DESTINOS_QUE_RETIRAN = ["ENCAJE", "MUERTOS"];
async function retirarDeEspera(items: ItemCierre[]) {
  // IMEI -> destino (queda como motivo en filas_borradas).
  const destinoDe = new Map(items.map((i) => [i.imei, sinTildes(i.destino)]));
  const buscados = [...destinoDe.keys()];
  let total = 0;
  const cambiadas: string[] = [];
  for (const hoja of HOJAS_EN_ESPERA) {
    if (!(await migradas(hoja))) continue;
    const { tabla } = HOJAS_BD[hoja];
    const filas: { fila: number; imei: string }[] =
      (await bd(`${tabla}?hoja=eq.${enc(hoja)}&imei=in.(${listaPostgrest(buscados)})&select=fila,imei&order=fila.desc`)) || [];
    for (const f of filas) {
      const borrada = await bd("rpc/borrar_fila", {
        method: "POST", body: { p_tabla: tabla, p_hoja: hoja, p_fila: f.fila, p_imei: f.imei, p_motivo: destinoDe.get(f.imei) || "" },
      });
      if (borrada) {
        total++;
        if (!cambiadas.includes(hoja)) cambiadas.push(hoja);
      }
    }
  }
  for (const hoja of cambiadas) await renumerar(hoja);
  if (cambiadas.length) await hayCambios(cambiadas);
  return total;
}

// ------------------------------------------------------------
// REPARADOS
// ------------------------------------------------------------
async function cabeceraReparados(libro: string) {
  return tamanoYCabecera(libro, HOJA_REPARADOS);
}

async function anotarReparaciones(reparaciones: { item: ItemCierre; tecnico: string }[]) {
  const cabecera = await cabeceraBD(HOJA_REPARADOS);
  const col = columnaDe(cabecera, HOJA_REPARADOS);
  const iFecha = col("FECHA DE REPARACION"), iModelo = col("MODELO"), iImei = col("IMEI");
  const iFalla = col("FALLA"), iCategoria = col("CATEGORIA"), iTecnico = col("TECNICO");

  const hoy = Math.floor(ahoraSerial());
  await guardar(HOJA_REPARADOS, {
    nuevas: reparaciones.map(({ item, tecnico }) => ({
      valores: {
        [iFecha]: hoy, [iModelo]: item.modelo.toUpperCase(), [iImei]: imeiCelda(item.imei),
        [iFalla]: item.reparacion.toUpperCase(), [iCategoria]: item.categoria.toUpperCase(), [iTecnico]: tecnico.toUpperCase(),
      },
      formatos: { [iFecha]: FMT_FECHA, [iImei]: FMT_IMEI },
    })),
  });
}

async function reparaciones(desde: string, hasta: string) {
  if (await migradas(HOJA_REPARADOS)) {
    revisarColaEnSegundoPlano();
    return reparacionesDesdeBD(desde, hasta);
  }
  const inicio = Date.now();
  const libro = await rutaLibro();
  const { cabecera, ultimaFila } = await cabeceraReparados(libro);
  const faltantes = REPARADOS_COLUMNAS.filter(([n]) => !cabecera.includes(n)).map(([n]) => n);
  if (faltantes.length) throw new Error("Faltan columnas en la hoja REPARADOS: " + faltantes.join(", "));

  const indices = REPARADOS_COLUMNAS.map(([n]) => cabecera.indexOf(n));
  const columnas = await leerColumnas(libro, HOJA_REPARADOS, indices, 2, ultimaFila);
  const msLeer = Date.now() - inicio;

  const filas: string[][] = [];
  const total = Math.max(0, ultimaFila - 1);
  for (let r = 0; r < total; r++) {
    const fila = columnas.map((col, j) => (j === 0 ? serialAFecha(col[r]) : texto(col[r])));
    if (!fila.some((c) => c !== "")) continue;
    if (desde || hasta) {
      const fecha = fila[0];
      if (!fecha || (desde && fecha < desde) || (hasta && fecha > hasta)) continue;
    }
    filas.push(fila);
  }

  return {
    columnas: REPARADOS_COLUMNAS.map(([, alias]) => alias),
    filas,
    generado: new Date().toISOString(),
    ms: { leer: msLeer, total: Date.now() - inicio },
  };
}

// ------------------------------------------------------------
// Sección "Equipos": DEVOLUCIONES, MUERTOS, PIEZA y REPARACION
// ------------------------------------------------------------
// Primero se pregunta a OneDrive la versión (eTag) del archivo: es rápido
// (~1 s, no abre el Excel). Si es la misma que ya tiene el dashboard, no
// se lee nada más. Si cambió, se lee la tabla entera en UNA llamada, como
// texto ya formateado (fechas "1/12/2026", IMEI completo).
async function hojasEquipos(etagCliente: string, hojasPedidas: string) {
  // REPARADOS (~11 mil filas) se pide aparte, como los años (&hojas=REPARADOS).
  const permitidas = [...HOJAS_EQUIPOS, ...HOJAS_EQUIPOS_ANUALES, HOJA_REPARADOS];
  const nombres = hojasPedidas
    ? hojasPedidas.split(",").map((h) => h.trim().toUpperCase()).filter((h) => permitidas.includes(h))
    : HOJAS_EQUIPOS;
  if (!nombres.length) throw new Error(`Pestaña no permitida: "${hojasPedidas}".`);

  // Hojas ya migradas: de la base de datos. La "versión" es la de los
  // datos de la base (cambia cada vez que el dashboard guarda algo).
  const estado = await migradas(...nombres);
  if (estado) {
    revisarColaEnSegundoPlano();
    const etag = `bd-${estado.version}`;
    if (etag === etagCliente) return { sinCambios: true, etag };
    const hojas: Record<string, unknown> = {};
    await Promise.all(nombres.map(async (h) => (hojas[h] = await hojaComoTextoDesdeBD(h, estado))));
    return { etag, hojas, generado: new Date().toISOString(), origen: "bd" };
  }

  const libro = await rutaLibro();
  const item = await graph(`${libro.replace(/\/workbook$/, "")}?$select=eTag`);
  const etag = String(item.eTag || "");
  if (etag && etag === etagCliente) return { sinCambios: true, etag };

  // Las 4 a la vez; si una falla, las otras igual llegan (con su error aparte).
  const hojas: Record<string, { columnas: string[]; filas: string[][] } | { error: string }> = {};
  await Promise.all(nombres.map(async (nombre) => {
    try {
      hojas[nombre] = HOJAS_EQUIPOS_ANUALES.includes(nombre)
        ? await leerHojaAnual(libro, nombre)
        : await leerTablaComoTexto(libro, nombre);
    } catch (err) {
      hojas[nombre] = { error: String((err as Error)?.message || err) };
    }
  }));
  return { etag, hojas, generado: new Date().toISOString() };
}

// Hojas de los años: se leen los valores (no el texto) porque las
// fechas están escritas con formatos mezclados (d/m y m/d); así todas
// salen como dd/mm/aaaa. % BATERIA (0.93) sale como "93%".
async function leerHojaAnual(libro: string, nombre: string) {
  const r = await graph(`${rutaHoja(libro, nombre)}/usedRange(valuesOnly=true)?$select=values`);
  const [cabecera = [], ...resto] = (r.values || []) as Celda[][];
  const columnas = cabecera.map((c) => texto(c));
  const tipos = columnas.map((c) => {
    const n = normalizarCabecera(c);
    return n.startsWith("FECHA") ? "fecha" : n === "% BATERIA" ? "porcentaje" : "";
  });
  const filas = resto
    .map((f) => f.map((v, i) => {
      if (tipos[i] === "fecha") {
        const iso = serialAFecha(v);
        return iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : texto(v);
      }
      if (tipos[i] === "porcentaje" && typeof v === "number") return `${Math.round(v <= 1 ? v * 100 : v)}%`;
      return texto(v);
    }))
    .filter((f) => f.some((c) => c !== ""));
  return { columnas, filas };
}

async function leerTablaComoTexto(libro: string, nombre: string) {
  const r = await graph(`${rutaHoja(libro, nombre)}/tables/itemAt(index=0)/range?$select=text`);
  const [cabecera = [], ...resto] = (r.text || []) as string[][];
  const columnas = cabecera.map((c) => String(c ?? "").trim());
  const filas = resto
    .map((f) => f.map((c) => String(c ?? "").trim()))
    // Fuera las filas vacías (DEVOLUCIONES tiene cientos preparadas) y
    // las que repiten la cabecera.
    .filter((f) => f.some((c) => c !== "") && !f.every((c, i) => c === columnas[i]));
  return { columnas, filas };
}

// DEVOLUCIONES (tabla "DevolucionesTienda"): FECHA (hoy), MODELO, IMEI y
// OBSERVACION. La columna REPONSABLE no se toca. Usa las filas
// vacías preparadas al final de la tabla antes de agregar nuevas. Si un
// equipo llega sin modelo, se busca en la pestaña "2026".
async function registrarDevoluciones(c: any) {
  const t = (v: unknown) => String(v ?? "").trim();
  const items = (Array.isArray(c.items) ? c.items : [])
    .map((o: any) => ({ imei: t(o?.imei).replace(/\D/g, ""), modelo: t(o?.modelo).toUpperCase(), observacion: t(o?.observacion).toUpperCase() }))
    .filter((o: { imei: string }) => o.imei);
  if (!items.length) throw new Error("No hay ningún IMEI para registrar.");
  const sinObservacion = items.filter((o: { observacion: string }) => !o.observacion).map((o: { imei: string }) => o.imei);
  if (sinObservacion.length) throw new Error("Falta la observación de: " + sinObservacion.join(", ") + ".");

  // Modelo que falte: el de la pestaña 2026.
  const sinModelo = items.filter((o: { modelo: string }) => !o.modelo);
  if (sinModelo.length) {
    try {
      const filaPorImei = await filasTallerPorImei(sinModelo.map((o: { imei: string }) => o.imei));
      for (const o of sinModelo) o.modelo = texto(filaPorImei.get(o.imei)?.modelo ?? null).toUpperCase();
    } catch (err) {
      console.warn("No se pudo buscar el modelo en 2026:", (err as Error).message);
    }
  }

  const hoy = Math.floor(ahoraSerial());
  await agregarFilas(HOJA_DEVOLUCIONES, items.length, (v, col, i) => {
    const o = items[i];
    v[col("FECHA")] = hoy;
    v[col("MODELO")] = o.modelo;
    v[col("IMEI")] = imeiCelda(o.imei);
    v[col("OBSERVACION", "OBERVACION", "OBSERVACIONES")] = o.observacion;
  }, { FECHA: FMT_FECHA_TABLA, IMEI: FMT_IMEI });

  return {
    ok: true,
    registrados: items.map((o: { imei: string }) => o.imei),
    sinModelo: items.filter((o: { modelo: string }) => !o.modelo).map((o: { imei: string }) => o.imei),
  };
}

// ------------------------------------------------------------
// Recorrido de un equipo (tarjeta del buscador de IMEI)
// ------------------------------------------------------------
// Lee las 6 hojas a la vez (una llamada por hoja: el rango usado
// completo) y junta los movimientos de ese IMEI con su fecha.
type Movimiento = {
  fecha: string; hora: string; tipo: string; titulo: string; detalle: string; quien: string;
  origen?: string; destino?: string; // solo EQUI. POR TEC. (el dashboard ordena con esto)
};

async function leerHojaEntera(libro: string, hoja: string) {
  const r = await graph(`${rutaHoja(libro, hoja)}/usedRange(valuesOnly=true)?$select=values`);
  const valores = (r.values || []) as Celda[][];
  // La cabecera es la primera fila (de las 6 primeras) que tiene "IMEI".
  for (let i = 0; i < Math.min(6, valores.length); i++) {
    const cabecera = valores[i].map((v) => normalizarCabecera(v).replace(/\s+/g, " "));
    if (cabecera.includes("IMEI")) return { cabecera, filas: valores.slice(i + 1) };
  }
  throw new Error(`No se encontró la columna IMEI en "${hoja}".`);
}

async function recorrido(imeisTexto: string) {
  const imeis = [...new Set(imeisTexto.split(",").map((v) => v.replace(/\D/g, "")).filter((v) => v.length >= 6))];
  if (!imeis.length) throw new Error("Falta el IMEI.");

  // Cada hoja: cómo convertir una fila suya en movimiento(s).
  const fuentes: [string, (dato: (...n: string[]) => Celda, fecha: (...n: string[]) => string) => Movimiento[]][] = [
    [HOJA_ENTREGAS, (dato, fecha) => {
      const tecnico = texto(dato("TECNICO"));
      const origen = texto(dato("ORIGEN", "CATEGORIA"));
      const destino = texto(dato("DESTINO"));
      const lista: Movimiento[] = [{
        fecha: fecha("FECHA"), hora: serialAHora(dato("HORA")), tipo: "asignado",
        titulo: "Asignado a técnico", detalle: origen ? `Origen: ${origen}` : "", quien: tecnico, origen, destino,
      }];
      const cierre = fecha("FECHA C.");
      if (cierre) {
        lista.push({
          fecha: cierre, hora: serialAHora(dato("HORA C.")), tipo: "entregado",
          titulo: "Entregado por técnico", detalle: destino ? `Destino: ${destino}` : "", quien: tecnico, origen, destino,
        });
      }
      return lista;
    }],
    [HOJA_REPARADOS, (dato, fecha) => [{
      fecha: fecha("FECHA DE REPARACION", "FECHA"), hora: "", tipo: "reparado",
      titulo: "Reparado", detalle: texto(dato("FALLA")), quien: texto(dato("TECNICO")),
    }]],
    [HOJA_REPARACION, (dato, fecha) => [{
      fecha: fecha("FECHA"), hora: "", tipo: "reparacion",
      titulo: "Enviado a reparación", detalle: texto(dato("FALLA")), quien: texto(dato("RESPONSABLE")),
    }]],
    [HOJA_PIEZA, (dato, fecha) => [{
      fecha: fecha("FECHA"), hora: "", tipo: "pieza",
      titulo: "Pasó a piezas", detalle: texto(dato("OBSERVACION", "OBERVACION", "OBSERVACIONES")), quien: texto(dato("RESPONSABLE")),
    }]],
    [HOJA_MUERTOS, (dato, fecha) => [{
      fecha: fecha("FECHA"), hora: "", tipo: "muerto",
      titulo: "Muerto", detalle: texto(dato("MOTIVO")), quien: "",
    }]],
    [HOJA_DEVOLUCIONES, (dato, fecha) => [{
      fecha: fecha("FECHA"), hora: "", tipo: "devolucion",
      titulo: "Devolución", detalle: texto(dato("OBSERVACION", "OBERVACION", "OBSERVACIONES")), quien: texto(dato("RESPONSABLE", "REPONSABLE")),
    }]],
  ];

  const errores: string[] = [];
  const estado = await estadoBD();
  const enBD = hojasMigradas(estado);
  if (enBD.length) revisarColaEnSegundoPlano();
  const porHoja = await Promise.all(fuentes.map(async ([hoja, convertir]) => {
    try {
      // Hoja ya migrada: se pide a la base de datos solo lo de este IMEI.
      if (enBD.includes(hoja)) {
        const movimientos: Movimiento[] = [];
        for (const celdas of await filasPorImeiDesdeBD(hoja, imeis)) {
          const dato = lectorCeldas(celdas);
          movimientos.push(...convertir(dato, (...nombres) => serialAFecha(dato(...nombres)) || ""));
        }
        // PIEZA / REPARACION: las filas que se borraron al salir a ENCAJE (y cuándo salió).
        if (HOJAS_EN_ESPERA.includes(hoja)) {
          const borradas: { celdas: Record<string, Celda>; borrado: string; motivo: string | null }[] =
            (await bd(`filas_borradas?hoja=eq.${enc(hoja)}&imei=in.(${listaPostgrest(imeis)})&select=celdas,borrado,motivo&order=id`)
              .catch(() => [])) || [];
          // Las borradas a mano (eran un error) no se muestran.
          for (const b of borradas.filter((x) => !String(x.motivo || "").startsWith("MANUAL"))) {
            const dato = lectorCeldas(b.celdas);
            movimientos.push(...convertir(dato, (...nombres) => serialAFecha(dato(...nombres)) || ""));
            const lima = new Date(Date.parse(b.borrado) + DESFASE_LIMA_MS).toISOString();
            movimientos.push({
              fecha: lima.slice(0, 10), hora: "", tipo: "salida",
              titulo: hoja === HOJA_PIEZA ? "Salió de piezas" : "Salió de reparación",
              detalle: b.motivo ? `Destino: ${b.motivo}` : "", quien: "",
            });
          }
        }
        return movimientos;
      }
      const { cabecera, filas } = await leerHojaEntera(await rutaLibro(), hoja);
      const columnasImei = cabecera.map((n, i) => (n === "IMEI" || n === "IMEI 2" ? i : -1)).filter((i) => i !== -1);
      const movimientos: Movimiento[] = [];
      for (const fila of filas) {
        if (!columnasImei.some((i) => imeis.includes(texto(fila[i])))) continue;
        const dato = (...nombres: string[]) => {
          const i = cabecera.findIndex((n) => nombres.includes(n));
          return i === -1 ? null : fila[i];
        };
        const fecha = (...nombres: string[]) => {
          const v = dato(...nombres);
          return serialAFecha(v) || "";
        };
        movimientos.push(...convertir(dato, fecha));
      }
      return movimientos;
    } catch (err) {
      errores.push(`${hoja}: ${(err as Error).message}`);
      return [];
    }
  }));

  const movimientos = porHoja.flat().sort((a, b) => `${a.fecha} ${a.hora}`.localeCompare(`${b.fecha} ${b.hora}`));
  return { movimientos, errores };
}

// ------------------------------------------------------------
// Base de datos (migración de PRODUCCION.xlsx por partes)
// ------------------------------------------------------------
// Parte 1: "2025" y "2026" -> tabla equipos (supabase/equipos.sql).
// Parte 2: EQUI. POR TEC., REPARADOS, DEVOLUCIONES, MUERTOS, PIEZA y
// REPARACION -> una tabla cada una (supabase/hojas.sql).
// Parte 3: la base de datos manda (supabase/bd_primero.sql): el
// dashboard lee y guarda aquí, y el Excel se actualiza por detrás (ver
// "Escrituras" más abajo). Ya no se copia nada del Excel a la base.
// Cada fila de la tabla es una fila del Excel (hoja + número de fila);
// los encabezados de cada hoja están en sync_estado.columnas.
// La cuenta administradora: tiene todos los permisos y es la única que
// entra a "Configuración". El resto, según la tabla "usuarios".
const CORREO_ADMIN = "s.bazalarez@catapu.com";
const HOJAS_ANUALES_BD = ["2025", "2026"];

type TipoCampo = "texto" | "fecha" | "numero" | "hora";
type Campos = Record<string, [string, TipoCampo]>;

// Encabezado del Excel (normalizado) -> [columna de la tabla, tipo].
const CAMPOS_ANUALES: Campos = {
  "FECHA": ["fecha", "fecha"], "MODELO": ["modelo", "texto"], "CAPACIDAD": ["capacidad", "texto"],
  "IMEI": ["imei", "texto"], "IMEI 2": ["imei2", "texto"], "% BATERIA": ["bateria_pct", "numero"],
  "CICLOS": ["ciclos", "texto"], "GRADO": ["grado", "texto"], "COLOR": ["color", "texto"],
  "N° MODELO": ["n_modelo", "texto"], "PULIDOR": ["pulidor", "texto"], "FECHA DE PULIDO": ["fecha_pulido", "fecha"],
  "PULIDO": ["pulido", "texto"], "HABILITADOR": ["habilitador", "texto"],
  "FECHA CAMBIO BATERIA": ["fecha_cambio_bateria", "fecha"], "BATERIA": ["bateria", "texto"],
  "FECHA DE CHEQUEO": ["fecha_chequeo", "fecha"], "CHEQUEO": ["chequeo", "texto"],
  "MANCHA DE CAMARA": ["mancha_camara", "texto"], "FALLA": ["falla", "texto"], "MENSAJE": ["mensaje", "texto"],
  "OBSERVACIONES": ["observaciones", "texto"], "LOTE": ["lote", "texto"], "CATEGORIZO": ["categorizo", "texto"],
  "PIEZA CAMBIADA (ORIGINAL)": ["pieza_cambiada", "texto"], "GRADO ORIGEN": ["grado_origen", "texto"],
};

// Hoja del Excel -> tabla y columnas. `soloConDatos`: se saltan las filas
// sin FECHA ni IMEI (filas preparadas con N° o fórmulas, sin equipo).
const HOJAS_BD: Record<string, { tabla: string; campos: Campos; soloConDatos?: boolean }> = {
  "2025": { tabla: "equipos", campos: CAMPOS_ANUALES },
  "2026": { tabla: "equipos", campos: CAMPOS_ANUALES },
  [HOJA_ENTREGAS]: {
    tabla: "entregas", soloConDatos: true,
    campos: {
      "FECHA": ["fecha", "fecha"], "HORA": ["hora", "hora"], "ORIGEN": ["origen", "texto"], "IMEI": ["imei", "texto"],
      "MENSAJE": ["mensaje", "texto"], "TECNICO": ["tecnico", "texto"], "FECHA C.": ["fecha_cierre", "fecha"],
      "HORA C.": ["hora_cierre", "hora"], "DESTINO": ["destino", "texto"], "DIAS": ["dias", "texto"], "ESTADO": ["estado", "texto"],
    },
  },
  [HOJA_REPARADOS]: {
    tabla: "reparados", soloConDatos: true,
    campos: {
      "FECHA DE REPARACION": ["fecha_reparacion", "fecha"], "MODELO": ["modelo", "texto"], "IMEI": ["imei", "texto"],
      "FALLA": ["falla", "texto"], "CATEGORIA": ["categoria", "texto"], "TECNICO": ["tecnico", "texto"],
    },
  },
  [HOJA_DEVOLUCIONES]: {
    tabla: "devoluciones", soloConDatos: true,
    campos: {
      "FECHA": ["fecha", "fecha"], "MODELO": ["modelo", "texto"], "IMEI": ["imei", "texto"],
      "OBSERVACION": ["observacion", "texto"], "OBSERVACIONES": ["observacion", "texto"], "OBERVACION": ["observacion", "texto"],
      "RESPONSABLE": ["responsable", "texto"], "REPONSABLE": ["responsable", "texto"],
    },
  },
  [HOJA_MUERTOS]: {
    tabla: "muertos", soloConDatos: true,
    campos: {
      "FECHA": ["fecha", "fecha"], "MODELO": ["modelo", "texto"], "IMEI": ["imei", "texto"], "MOTIVO": ["motivo", "texto"],
    },
  },
  [HOJA_PIEZA]: {
    tabla: "piezas", soloConDatos: true,
    campos: {
      "N°": ["numero", "texto"], "Nº": ["numero", "texto"], "FECHA": ["fecha", "fecha"], "IMEI": ["imei", "texto"],
      "MODELO": ["modelo", "texto"], "OBSERVACION": ["observacion", "texto"], "OBERVACION": ["observacion", "texto"],
      "OBSERVACIONES": ["observacion", "texto"], "LOTE": ["lote", "texto"], "RESPONSABLE": ["responsable", "texto"],
      "DIAS EN PIEZAS": ["dias", "texto"],
    },
  },
  [HOJA_REPARACION]: {
    tabla: "reparacion", soloConDatos: true,
    campos: {
      "N°": ["numero", "texto"], "Nº": ["numero", "texto"], "FECHA": ["fecha", "fecha"], "MODELO": ["modelo", "texto"],
      "IMEI": ["imei", "texto"], "FALLA": ["falla", "texto"], "RESPONSABLE": ["responsable", "texto"], "DIAS": ["dias", "texto"],
    },
  },
};
const HOJAS_BD_ORDEN = Object.keys(HOJAS_BD);

// Supabase REST con la clave service_role. Con prefer "count=exact"
// devuelve {datos, total}.
async function bd(ruta: string, opciones: { method?: string; body?: unknown; prefer?: string } = {}): Promise<any> {
  if (!SUPABASE_URL || !SUPABASE_SERVICE_KEY) throw new Error("Faltan SUPABASE_URL / SUPABASE_SERVICE_ROLE_KEY.");
  const resp = await fetch(`${SUPABASE_URL}/rest/v1/${ruta}`, {
    method: opciones.method || "GET",
    headers: {
      apikey: SUPABASE_SERVICE_KEY,
      Authorization: "Bearer " + SUPABASE_SERVICE_KEY,
      "Content-Type": "application/json",
      ...(opciones.prefer ? { Prefer: opciones.prefer } : {}),
    },
    body: opciones.body === undefined ? undefined : JSON.stringify(opciones.body),
  });
  const cuerpo = await resp.text();
  if (!resp.ok) throw new Error(`Base de datos (${resp.status}): ${cuerpo.slice(0, 300)}`);
  const datos = cuerpo ? JSON.parse(cuerpo) : null;
  if (opciones.prefer?.includes("count=exact")) {
    const rango = resp.headers.get("Content-Range") || "";
    return { datos, total: Number(rango.split("/")[1]) || 0 };
  }
  return datos;
}

// Estado de la sincronización (fila "anuales" de sync_estado: guarda
// todas las hojas, no solo las de los años), o null si no hay nada
// migrado todavía. Se pide una vez por llamada a la función.
let estadoBDPromesa: Promise<any | null> | null = null;
function estadoBD(): Promise<any | null> {
  if (!SUPABASE_URL || !SUPABASE_SERVICE_KEY) return Promise.resolve(null);
  if (!estadoBDPromesa) {
    estadoBDPromesa = bd("sync_estado?clave=eq.anuales&select=*")
      .then((filas) => (filas?.[0]?.sincronizado ? filas[0] : null))
      .catch((err) => {
        console.warn("Sin base de datos:", (err as Error).message);
        return null;
      });
    // Se vuelve a pedir en la próxima llamada a la función.
    setTimeout(() => (estadoBDPromesa = null), 2000);
  }
  return estadoBDPromesa;
}

function hojasMigradas(estado: any): string[] {
  return HOJAS_BD_ORDEN.filter((h) => Array.isArray(estado?.columnas?.[h]));
}

// ¿Estas hojas ya se leen de la base de datos? Devuelve el estado o null.
async function migradas(...hojas: string[]) {
  const estado = await estadoBD();
  return estado && hojas.every((h) => hojasMigradas(estado).includes(h)) ? estado : null;
}

// Huella corta (FNV-1a) de una fila: si no cambió, no se vuelve a copiar.
function huella(texto: string) {
  let h = 0x811c9dc5;
  for (let i = 0; i < texto.length; i++) {
    h ^= texto.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(36) + texto.length.toString(36);
}

function numeroCelda(v: Celda): number | null {
  if (typeof v === "number") return v;
  const t = texto(v);
  if (!t) return null;
  const n = Number(t.replace("%", "").replace(",", "."));
  if (isNaN(n)) return null;
  return t.includes("%") ? n / 100 : n;
}

const normalizarEncabezado = (v: Celda) => normalizarCabecera(v).replace(/\s+/g, " ");

// Fila del Excel (valores desde la columna A) -> registro de la tabla, o
// null si es una fila sin equipo (ver soloConDatos).
function filaABD(hoja: string, fila: number, cabecera: string[], valores: Celda[]) {
  const config = HOJAS_BD[hoja];
  const registro: Record<string, unknown> = { hoja, fila };
  for (const [columna] of Object.values(config.campos)) registro[columna] = null;
  const celdas: Record<string, Celda> = {};
  cabecera.forEach((nombre, i) => {
    const v = valores[i] ?? null;
    if (!nombre || v === null || v === "") return;
    celdas[nombre] = v;
    const campo = config.campos[normalizarEncabezado(nombre)];
    if (!campo) return;
    const [columna, tipo] = campo;
    registro[columna] =
      tipo === "fecha" ? serialAFecha(v) || null
      : tipo === "numero" ? numeroCelda(v)
      : tipo === "hora" ? serialAHora(v) || null
      : texto(v) || null;
  });
  if (config.soloConDatos && !registro.imei && !Object.entries(config.campos).some(([, [c, t]]) => t === "fecha" && registro[c])) {
    return null;
  }
  registro.celdas = celdas;
  registro.hash = huella(JSON.stringify(valores));
  registro.actualizado = new Date().toISOString();
  return registro;
}

// ------------------------------------------------------------
// Escrituras: la base de datos manda, el Excel se actualiza por detrás
// ------------------------------------------------------------
// Todo lo que guarda el dashboard va primero a la tabla de esa hoja (la
// respuesta no espera al Excel) y queda anotado en cola_excel. Después,
// procesarCola lo copia al Excel en orden (ver supabase/bd_primero.sql).
// Las columnas se ubican por su posición en el Excel (A = 0), según los
// encabezados guardados en sync_estado.columnas.
type Valores = Record<number, Celda>; // columna (A = 0) -> valor ("=..." = fórmula, solo para el Excel)
type Formatos = Record<number, string>; // columna -> formato de número en el Excel
type Cambio = { fila?: number; valores: Valores; formatos?: Formatos };

const enc = encodeURIComponent;
const digitos = (v: Celda) => texto(v).replace(/\D/g, "");
const esFormula = (v: Celda) => typeof v === "string" && v.startsWith("=");

function listaPostgrest(valores: string[]) {
  return valores.map((v) => `"${String(v).replace(/["\\]/g, "")}"`).join(",");
}

async function cabeceraBD(hoja: string): Promise<string[]> {
  const estado = await migradas(hoja);
  if (!estado) throw new Error(`La hoja "${hoja}" no está en la base de datos.`);
  return estado.columnas[hoja];
}

function indiceEnCabecera(cabecera: string[], ...nombres: string[]) {
  return cabecera.findIndex((c) => c !== "" && nombres.includes(normalizarEncabezado(c)));
}

function columnaDe(cabecera: string[], hoja: string) {
  return (...nombres: string[]) => {
    const i = indiceEnCabecera(cabecera, ...nombres);
    if (i === -1) throw new Error(`Falta la columna "${nombres[0]}" en la pestaña "${hoja}".`);
    return i;
  };
}

// Hojas con N° correlativo (PIEZA, REPARACION): después de borrar una
// fila, el N° vuelve a ser 1, 2, 3… en el orden de las filas. Solo se
// tocan las filas cuyo N° cambia (en la tabla y, por la cola, en el Excel,
// después del borrado). Devuelve cuántas cambiaron.
async function renumerar(hoja: string) {
  const config = HOJAS_BD[hoja];
  if (!Object.values(config.campos).some(([c]) => c === "numero")) return 0;
  const iNumero = indiceEnCabecera(await cabeceraBD(hoja), "N°", "Nº");
  if (iNumero === -1) return 0;
  const filas: { fila: number; numero: string | null }[] =
    (await bd(`${config.tabla}?hoja=eq.${enc(hoja)}&select=fila,numero&order=fila`)) || [];
  const cambios: Cambio[] = [];
  filas.forEach((f, k) => {
    if (Number(f.numero) !== k + 1) cambios.push({ fila: f.fila, valores: { [iNumero]: k + 1 }, formatos: {} });
  });
  if (cambios.length) await guardar(hoja, { actualizar: cambios });
  return cambios.length;
}

// N° más alto que ya tiene la hoja (0 si no lleva N°).
async function ultimoNumero(hoja: string) {
  const config = HOJAS_BD[hoja];
  if (!Object.values(config.campos).some(([c]) => c === "numero")) return 0;
  const filas: { numero: string }[] =
    (await bd(`${config.tabla}?hoja=eq.${enc(hoja)}&numero=not.is.null&select=numero&order=fila.desc&limit=50`)) || [];
  return Math.max(0, ...filas.map((f) => Number(f.numero) || 0));
}

// Guarda en la tabla de `hoja`: `actualizar` cambia filas que ya existen
// (fila de Excel + columnas a cambiar), `nuevas` agrega filas al final.
// Devuelve las filas asignadas a las nuevas.
async function guardar(hoja: string, { actualizar = [], nuevas = [] }: { actualizar?: Cambio[]; nuevas?: Cambio[] }) {
  const config = HOJAS_BD[hoja];
  const cabecera = await cabeceraBD(hoja);
  const iImei = indiceEnCabecera(cabecera, "IMEI");
  const cola: Record<string, unknown>[] = [];
  const paraCola = (fila: number, nueva: boolean, imei: string, c: Cambio) =>
    cola.push({ hoja, fila, nueva, imei, valores: c.valores, formatos: c.formatos || {} });
  // En la tabla no van las fórmulas (solo existen en el Excel).
  const aplicar = (fila: Celda[], valores: Valores) => {
    for (const [j, v] of Object.entries(valores)) if (!esFormula(v)) fila[Number(j)] = v;
  };

  if (actualizar.length) {
    const filas = [...new Set(actualizar.map((c) => c.fila!))];
    const actuales: { fila: number; celdas: Record<string, Celda> }[] =
      (await bd(`${config.tabla}?hoja=eq.${enc(hoja)}&fila=in.(${filas.join(",")})&select=fila,celdas`)) || [];
    const porFila = new Map(actuales.map((a) => [a.fila, a.celdas]));
    const valoresPorFila = new Map<number, Celda[]>();
    for (const c of actualizar) {
      let valores = valoresPorFila.get(c.fila!);
      if (!valores) {
        const celdas = porFila.get(c.fila!);
        if (!celdas) throw new Error(`La fila ${c.fila} de "${hoja}" no existe. Presiona Actualizar y vuelve a intentar.`);
        valores = cabecera.map((n) => (n ? celdas[n] ?? null : null));
        valoresPorFila.set(c.fila!, valores);
      }
      // El IMEI que la fila tiene ANTES de este cambio: el Excel debe tener ese.
      paraCola(c.fila!, false, iImei === -1 ? "" : digitos(valores[iImei] ?? null), c);
      aplicar(valores, c.valores);
    }
    const registros = [];
    const sinDatos: number[] = [];
    for (const [fila, valores] of valoresPorFila) {
      const registro = filaABD(hoja, fila, cabecera, valores);
      if (registro) registros.push({ ...registro, hash: "" });
      else sinDatos.push(fila); // quedó sin FECHA ni IMEI: ya no es un equipo
    }
    if (registros.length) {
      await bd(`${config.tabla}?on_conflict=hoja,fila`, { method: "POST", body: registros, prefer: "resolution=merge-duplicates,return=minimal" });
    }
    if (sinDatos.length) await bd(`${config.tabla}?hoja=eq.${enc(hoja)}&fila=in.(${sinDatos.join(",")})`, { method: "DELETE" });
  }

  let filasNuevas: number[] = [];
  if (nuevas.length) {
    const registros = nuevas.map((c) => {
      const valores: Celda[] = cabecera.map(() => null);
      aplicar(valores, c.valores);
      const registro = filaABD(hoja, 0, cabecera, valores);
      if (!registro) throw new Error(`Una fila nueva de "${hoja}" necesita FECHA o IMEI.`);
      delete registro.hoja;
      delete registro.fila;
      return { ...registro, hash: "" };
    });
    filasNuevas = (await bd("rpc/insertar_filas", { method: "POST", body: { p_tabla: config.tabla, p_hoja: hoja, p_filas: registros } })) || [];
    if (filasNuevas.length !== nuevas.length) throw new Error(`No se pudieron agregar las filas nuevas en "${hoja}".`);
    nuevas.forEach((c, i) => paraCola(filasNuevas[i], true, "", c));
  }

  if (cola.length) {
    await bd("cola_excel", { method: "POST", body: cola, prefer: "return=minimal" });
    await hayCambios([hoja]);
  }
  return filasNuevas;
}

// Después de guardar: versión nueva (el "en vivo" ve que cambió algo),
// aviso a los dashboards y copia al Excel por detrás.
async function hayCambios(hojas: string[]) {
  const version = Date.now();
  await bd("sync_estado?clave=eq.anuales", { method: "PATCH", body: { version } });
  await avisarCambio(hojas, version);
  procesarColaEnSegundoPlano();
}

// ---- En vivo ----
// Avisa al instante a todos los dashboards abiertos qué hoja cambió
// (Supabase Realtime, canal "broadcast": no usa tablas). Si el aviso no
// llega, el dashboard igual lo nota con ?accion=version (cada 20 s).
const CANAL_EN_VIVO = "catapu-bd";
async function avisarCambio(hojas: string[], version: number) {
  try {
    const resp = await fetch(`${SUPABASE_URL}/realtime/v1/api/broadcast`, {
      method: "POST",
      headers: { apikey: SUPABASE_SERVICE_KEY, Authorization: "Bearer " + SUPABASE_SERVICE_KEY, "Content-Type": "application/json" },
      body: JSON.stringify({ messages: [{ topic: CANAL_EN_VIVO, event: "cambio", payload: { hojas, version } }] }),
    });
    if (!resp.ok) console.warn("Aviso en vivo:", resp.status, (await resp.text()).slice(0, 200));
  } catch (err) {
    console.warn("Aviso en vivo:", (err as Error).message);
  }
}

// Versión actual de los datos y, si se pasa `desde` (una versión
// anterior), las hojas que cambiaron después (según cola_excel).
async function versionBD(desde: string) {
  revisarColaEnSegundoPlano();
  const version = Number((await bd("sync_estado?clave=eq.anuales&select=version"))?.[0]?.version) || 0;
  let hojas: string[] = [];
  const anterior = Number(desde);
  if (anterior && version > anterior) {
    const filas: { hoja: string }[] =
      (await bd(`cola_excel?creado=gt.${enc(new Date(anterior - 5000).toISOString())}&select=hoja&limit=5000`)) || [];
    hojas = [...new Set(filas.map((f) => f.hoja))];
  }
  return { version, hojas };
}

// ---- Cola hacia el Excel ----
type OpCola = {
  id: number; hoja: string; fila: number; nueva: boolean; borrar?: boolean; imei: string;
  valores: Record<string, Celda>; formatos: Record<string, string>; intentos: number; procesado: string | null;
};
// Hojas con tabla de Excel: las filas nuevas después del final de la
// tabla se agregan con rows/add (así la tabla crece con su formato).
const HOJAS_CON_TABLA = [HOJA_DEVOLUCIONES, HOJA_MUERTOS, HOJA_PIEZA, HOJA_REPARACION];
const MAX_INTENTOS = 10;
const ESPERA_REINTENTO_MS = 2 * 60_000;
const esperar = (ms: number) => new Promise((r) => setTimeout(r, ms));

function enSegundoPlano(tarea: Promise<unknown>) {
  const conAviso = tarea.catch((err) => console.warn("Cola Excel:", (err as Error)?.message || err));
  (globalThis as any).EdgeRuntime?.waitUntil?.(conAviso);
}

// Después de guardar: copia la cola al Excel sin hacer esperar la
// respuesta. Si otra llamada ya la está copiando, se vuelve a probar un
// rato (puede estar terminando justo cuando llegó este cambio).
function procesarColaEnSegundoPlano() {
  if (!SUPABASE_URL || !SUPABASE_SERVICE_KEY) return;
  enSegundoPlano((async () => {
    for (let intento = 0; intento < 6; intento++) {
      if ((await procesarCola()).tomada) return;
      const quedan = await bd("cola_excel?estado=eq.pendiente&select=id&limit=1");
      if (!quedan?.length) return;
      await esperar(10_000);
    }
  })());
}

// Al leer: si quedó algo pendiente (por ejemplo, el Excel no respondía),
// se reintenta por detrás. Como mucho cada 30 s por instancia.
let ultimaRevisionCola = 0;
function revisarColaEnSegundoPlano() {
  if (!SUPABASE_URL || !SUPABASE_SERVICE_KEY || Date.now() - ultimaRevisionCola < 30_000) return;
  ultimaRevisionCola = Date.now();
  enSegundoPlano((async () => {
    const quedan = await bd("cola_excel?estado=eq.pendiente&select=id&limit=1");
    if (quedan?.length) await procesarCola();
  })());
}

// Copia al Excel lo pendiente, hoja por hoja y en orden. Una sola llamada
// a la vez (candado en sync_estado, clave "cola"). Si una hoja falla (el
// Excel no responde), esa hoja se reintenta después (ESPERA_REINTENTO_MS)
// y sus cambios siguientes esperan, para no escribir fuera de orden.
async function procesarCola(limiteMs = 100_000) {
  const inicio = Date.now();
  const resultado = { tomada: false, escritas: 0, conflictos: 0, fallidas: 0, errores: [] as string[] };
  const tomado = await bd(
    `sync_estado?clave=eq.cola&or=(bloqueado_hasta.is.null,bloqueado_hasta.lt.${enc(new Date().toISOString())})`,
    { method: "PATCH", prefer: "return=representation", body: { bloqueado_hasta: new Date(Date.now() + limiteMs + 60_000).toISOString() } },
  );
  if (!tomado?.length) return resultado;
  resultado.tomada = true;
  try {
    await conSesion(async (libro) => {
      const saltar = new Set<string>(); // hojas que fallaron en esta vuelta
      while (Date.now() - inicio < limiteMs) {
        const ops: OpCola[] = (await bd("cola_excel?estado=eq.pendiente&order=id&limit=500")) || [];
        const porHoja = new Map<string, OpCola[]>();
        for (const op of ops) {
          if (saltar.has(op.hoja)) continue;
          if (!porHoja.has(op.hoja)) {
            // Falló hace poco: se espera antes de reintentar (y sus cambios siguientes también).
            if (op.procesado && Date.now() - Date.parse(op.procesado) < ESPERA_REINTENTO_MS) {
              saltar.add(op.hoja);
              continue;
            }
            porHoja.set(op.hoja, []);
          }
          porHoja.get(op.hoja)!.push(op);
        }
        if (!porHoja.size) break;
        for (const [hoja, lista] of porHoja) {
          if (Date.now() - inicio >= limiteMs) break;
          try {
            const r = await escribirOpsEnExcel(libro, hoja, lista);
            resultado.escritas += r.escritas;
            resultado.conflictos += r.conflictos;
          } catch (err) {
            const mensaje = String((err as Error)?.message || err).slice(0, 500);
            saltar.add(hoja);
            resultado.fallidas += lista.length;
            resultado.errores.push(`${hoja}: ${mensaje}`);
            await marcarFallo(lista, mensaje);
          }
        }
      }
    });
    // Lo ya copiado hace más de 30 días se borra de la cola.
    const hace30Dias = new Date(Date.now() - 30 * 86400_000).toISOString();
    await bd(`cola_excel?estado=eq.hecho&procesado=lt.${enc(hace30Dias)}`, { method: "DELETE" }).catch(() => {});
  } finally {
    await bd("sync_estado?clave=eq.cola", { method: "PATCH", body: { bloqueado_hasta: null } }).catch(() => {});
  }
  return resultado;
}

async function marcarFallo(ops: OpCola[], mensaje: string) {
  const porIntentos = new Map<number, number[]>();
  for (const op of ops) porIntentos.set(op.intentos + 1, [...(porIntentos.get(op.intentos + 1) || []), op.id]);
  for (const [intentos, ids] of porIntentos) {
    // Solo lo que sigue pendiente (lo de antes del fallo ya quedó hecho).
    await bd(`cola_excel?id=in.(${ids.join(",")})&estado=eq.pendiente`, {
      method: "PATCH",
      body: { intentos, error: mensaje, procesado: new Date().toISOString(), estado: intentos >= MAX_INTENTOS ? "error" : "pendiente" },
    });
  }
}

// Escribe en el Excel los cambios de una hoja. Antes revisa (en una sola
// lectura) el IMEI de esas filas en el Excel: una fila que se cambia debe
// tener el IMEI que tenía en la base de datos, y una fila nueva debe
// estar vacía. Si no, ese cambio queda como "conflicto" y no se escribe.
async function escribirOpsEnExcel(libro: string, hoja: string, ops: OpCola[]) {
  // Un borrado mueve las filas de abajo: lo de antes se escribe primero,
  // luego el borrado, y después lo siguiente (que ya usa la fila nueva).
  const total = { escritas: 0, conflictos: 0 };
  let tanda: OpCola[] = [];
  const sumar = (r: { escritas: number; conflictos: number }) => {
    total.escritas += r.escritas;
    total.conflictos += r.conflictos;
  };
  for (const op of ops) {
    if (!op.borrar) {
      tanda.push(op);
      continue;
    }
    if (tanda.length) sumar(await escribirTandaEnExcel(libro, hoja, tanda));
    tanda = [];
    sumar(await borrarFilaEnExcel(libro, hoja, op));
  }
  if (tanda.length) sumar(await escribirTandaEnExcel(libro, hoja, tanda));
  return total;
}

// Borra la fila en el Excel (en hojas con tabla, solo sus columnas; las
// de abajo suben), si todavía tiene el IMEI esperado. Si no, queda en conflicto.
async function borrarFilaEnExcel(libro: string, hoja: string, op: OpCola) {
  const iImei = indiceEnCabecera(await cabeceraBD(hoja), "IMEI");
  const ahora = new Date().toISOString();
  if (iImei !== -1) {
    const letra = letraColumna(iImei + 1);
    const actual = digitos((await leerRango(libro, hoja, `${letra}${op.fila}:${letra}${op.fila}`))[0]?.[0] ?? null);
    if (actual !== op.imei) {
      await bd(`cola_excel?id=eq.${op.id}`, {
        method: "PATCH",
        body: {
          estado: "conflicto", procesado: ahora,
          error: `Para borrar: en el Excel la fila ${op.fila} tiene el IMEI "${actual || "vacío"}" y se esperaba "${op.imei || "vacío"}": no se borró.`,
        },
      });
      return { escritas: 0, conflictos: 1 };
    }
  }
  // Hoja con tabla: solo las columnas de la tabla. Sin tabla: la fila entera.
  let direccion = `${op.fila}:${op.fila}`;
  if (HOJAS_CON_TABLA.includes(hoja)) {
    const tabla = await infoTabla(libro, hoja);
    if (op.fila > tabla.filaFin) throw new Error(`La fila ${op.fila} está fuera de la tabla de "${hoja}" (termina en ${tabla.filaFin}).`);
    direccion = `${letraColumna(tabla.colInicio)}${op.fila}:${letraColumna(tabla.colInicio + tabla.ancho - 1)}${op.fila}`;
  }
  await graph(`${rangoUrl(libro, hoja, direccion)}/delete`, { method: "POST", body: { shift: "Up" } });
  await bd(`cola_excel?id=eq.${op.id}`, { method: "PATCH", body: { estado: "hecho", procesado: ahora, error: null } });
  return { escritas: 1, conflictos: 0 };
}

// Escribe en el Excel una tanda de cambios (sin borrados) de una hoja.
async function escribirTandaEnExcel(libro: string, hoja: string, ops: OpCola[]) {
  const cabecera = await cabeceraBD(hoja);
  const ancho = cabecera.length;
  const iImei = indiceEnCabecera(cabecera, "IMEI");
  const desde = Math.min(...ops.map((o) => o.fila)), hasta = Math.max(...ops.map((o) => o.fila));

  const imeiExcel = new Map<number, string>();
  if (iImei !== -1) {
    const letra = letraColumna(iImei + 1);
    (await leerRango(libro, hoja, `${letra}${desde}:${letra}${hasta}`)).forEach((f, k) => imeiExcel.set(desde + k, digitos(f?.[0] ?? null)));
  }

  const valores = new Map<number, Celda[]>();
  const formatos = new Map<number, (string | null)[]>();
  const hechas: number[] = [];
  const conflictos: { id: number; error: string }[] = [];
  for (const op of ops) {
    const actual = imeiExcel.get(op.fila) ?? "";
    const nuevoImei = iImei !== -1 && op.valores[iImei] !== undefined ? digitos(op.valores[iImei]) : null;
    // Una fila nueva ya escrita en un intento anterior trae su propio IMEI: vale.
    const coincide = iImei === -1 || (op.nueva ? actual === "" || actual === nuevoImei : actual === op.imei);
    if (!coincide) {
      conflictos.push({
        id: op.id,
        error: `En el Excel la fila ${op.fila} tiene el IMEI "${actual || "vacío"}" y se esperaba "${(op.nueva ? "" : op.imei) || "vacío"}": no se escribió.`,
      });
      continue;
    }
    const fila = valores.get(op.fila) || new Array(ancho).fill(null);
    const formato = formatos.get(op.fila) || new Array(ancho).fill(null);
    for (const [j, v] of Object.entries(op.valores)) fila[Number(j)] = typeof v === "string" ? v.replaceAll("{fila}", String(op.fila)) : v;
    for (const [j, f] of Object.entries(op.formatos || {})) formato[Number(j)] = f;
    valores.set(op.fila, fila);
    formatos.set(op.fila, formato);
    if (nuevoImei !== null) imeiExcel.set(op.fila, nuevoImei);
    hechas.push(op.id);
  }

  if (valores.size) {
    // Tablas: filas después del final de la tabla -> rows/add (deben seguir justo al final).
    if (HOJAS_CON_TABLA.includes(hoja) && ops.some((o) => o.nueva)) {
      const tabla = await infoTabla(libro, hoja);
      const despues = [...valores.keys()].filter((f) => f > tabla.filaFin).sort((a, b) => a - b);
      despues.forEach((f, k) => {
        if (f !== tabla.filaFin + 1 + k) throw new Error(`La fila ${f} no sigue al final de la tabla de "${hoja}" (termina en la fila ${tabla.filaFin}).`);
      });
      if (despues.length) {
        // rows/add no acepta null: ahí va "".
        const filas = despues.map((f) => Array.from({ length: tabla.ancho }, (_, k) => valores.get(f)![tabla.colInicio - 1 + k] ?? ""));
        await graph(`${tabla.base}/rows/add`, { method: "POST", body: { index: null, values: filas } });
      }
    }

    // Solo las columnas que se tocan; las filas cercanas van juntas en un
    // bloque (las del medio en null: Graph las deja como están).
    let cMin = ancho, cMax = -1;
    for (const [f, fila] of valores) {
      const formato = formatos.get(f)!;
      fila.forEach((v, j) => {
        if (v !== null || formato[j] !== null) {
          cMin = Math.min(cMin, j);
          cMax = Math.max(cMax, j);
        }
      });
    }
    if (cMax !== -1) {
      const filas = [...valores.keys()].sort((a, b) => a - b);
      const bloques: number[][] = [];
      for (const f of filas) {
        const actual = bloques[bloques.length - 1];
        if (actual && f - actual[0] < 500) actual.push(f);
        else bloques.push([f]);
      }
      for (const bloque of bloques) {
        const ini = bloque[0], fin = bloque[bloque.length - 1];
        const vals: Celda[][] = [], fmts: (string | null)[][] = [];
        for (let f = ini; f <= fin; f++) {
          vals.push((valores.get(f) || new Array(ancho).fill(null)).slice(cMin, cMax + 1));
          fmts.push((formatos.get(f) || new Array(ancho).fill(null)).slice(cMin, cMax + 1));
        }
        // Una escritura a la vez: Excel en línea rechaza escrituras simultáneas al mismo archivo.
        await escribirRango(libro, hoja, `${letraColumna(cMin + 1)}${ini}:${letraColumna(cMax + 1)}${fin}`, vals, fmts);
      }
    }
  }

  const ahora = new Date().toISOString();
  if (hechas.length) {
    await bd(`cola_excel?id=in.(${hechas.join(",")})`, { method: "PATCH", body: { estado: "hecho", procesado: ahora, error: null } });
  }
  for (const c of conflictos) {
    await bd(`cola_excel?id=eq.${c.id}`, { method: "PATCH", body: { estado: "conflicto", procesado: ahora, error: c.error } });
  }
  return { escritas: hechas.length, conflictos: conflictos.length };
}

// Primera tabla de la hoja: su ruta, columna de inicio, ancho y última fila.
async function infoTabla(libro: string, hoja: string) {
  const tablas = await graph(`${rutaHoja(libro, hoja)}/tables?$select=name`);
  const nombre = tablas.value?.[0]?.name;
  if (!nombre) throw new Error(`La pestaña "${hoja}" no tiene una tabla de Excel.`);
  const base = `${rutaHoja(libro, hoja)}/tables/${encodeURIComponent(nombre)}`;
  const rango = await graph(`${base}/range?$select=address`);
  const m = String(rango.address).match(/!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/);
  if (!m) throw new Error(`No se entiende el rango de la tabla de "${hoja}".`);
  const colInicio = numeroColumna(m[1]);
  return { base, colInicio, ancho: numeroColumna(m[3]) - colInicio + 1, filaFin: Number(m[4]) };
}

// Para el administrador: cómo va la copia al Excel.
async function estadoCola() {
  const contar = async (estado: string) =>
    (await bd(`cola_excel?estado=eq.${estado}&select=id&limit=1`, { prefer: "count=exact" }))?.total ?? 0;
  const [pendientes, errores, conflictos] = await Promise.all(["pendiente", "error", "conflicto"].map(contar));
  const problemas = (await bd("cola_excel?estado=in.(error,conflicto)&select=id,hoja,fila,estado,error,creado&order=id.desc&limit=20")) || [];
  const primeraPendiente = (await bd("cola_excel?estado=eq.pendiente&select=creado,error&order=id&limit=1"))?.[0] || null;
  return { pendientes, errores, conflictos, problemas, primeraPendiente };
}

// Botón del administrador: vuelve a intentar lo que falló y copia ya.
async function procesarColaAhora() {
  await bd("cola_excel?estado=eq.error", { method: "PATCH", body: { estado: "pendiente", intentos: 0, procesado: null } });
  await bd("cola_excel?estado=eq.pendiente&procesado=not.is.null", { method: "PATCH", body: { procesado: null } });
  const r = await procesarCola(80_000); // el dashboard espera hasta 120 s
  return { ...r, ...(await estadoCola()) };
}

// Conflictos revisados a mano: se descartan (no se escriben en el Excel).
async function descartarConflictos() {
  await bd("cola_excel?estado=eq.conflicto", { method: "PATCH", body: { estado: "descartado" } });
  return estadoCola();
}

// ---- Recargar una hoja desde el Excel (solo administrador) ----
// Para cuando alguien editó el Excel a mano: esa hoja del Excel pasa
// entera a su tabla (lo que el Excel no tiene se borra de la tabla) y sus
// conflictos se descartan (ganó el Excel). No se hace si esa hoja tiene
// cambios aún sin copiar al Excel: se perderían.
async function recargarDesdeExcel(hoja: string) {
  hoja = hoja.trim().toUpperCase();
  if (!HOJAS_BD[hoja]) throw new Error(`Hoja desconocida: "${hoja}".`);
  const inicio = Date.now();
  const pendientes = (await bd(`cola_excel?hoja=eq.${enc(hoja)}&estado=eq.pendiente&select=id`)) || [];
  if (pendientes.length) {
    throw new Error(`"${hoja}" tiene ${pendientes.length} cambio(s) del dashboard que aún no llegan al Excel. Presiona "Enviar pendientes al Excel" y vuelve a intentar.`);
  }
  // El mismo candado que la cola: nadie copia al Excel mientras tanto.
  const tomado = await bd(
    `sync_estado?clave=eq.cola&or=(bloqueado_hasta.is.null,bloqueado_hasta.lt.${enc(new Date().toISOString())})`,
    { method: "PATCH", prefer: "return=representation", body: { bloqueado_hasta: new Date(Date.now() + 3 * 60_000).toISOString() } },
  );
  if (!tomado?.length) throw new Error("Se está copiando la cola al Excel en este momento. Intenta en un minuto.");
  try {
    const { tabla } = HOJAS_BD[hoja];
    const { cabecera, registros } = await leerHojaParaBD(await rutaLibro(), hoja);
    const enBD: { fila: number }[] = [];
    for (let desde = 0; ; desde += 1000) {
      const tanda: { fila: number }[] = (await bd(`${tabla}?hoja=eq.${enc(hoja)}&select=fila&order=fila&offset=${desde}&limit=1000`)) || [];
      enBD.push(...tanda);
      if (tanda.length < 1000) break;
    }
    const presentes = new Set(registros.map((r) => Number(r.fila)));
    const sobran = enBD.map((f) => f.fila).filter((f) => !presentes.has(f));
    for (let i = 0; i < registros.length; i += 500) {
      await bd(`${tabla}?on_conflict=hoja,fila`, {
        method: "POST", body: registros.slice(i, i + 500), prefer: "resolution=merge-duplicates,return=minimal",
      });
    }
    for (let i = 0; i < sobran.length; i += 300) {
      await bd(`${tabla}?hoja=eq.${enc(hoja)}&fila=in.(${sobran.slice(i, i + 300).join(",")})`, { method: "DELETE" });
    }
    // Encabezados (por si cambiaron columnas), versión nueva y conflictos descartados.
    const estado = (await bd("sync_estado?clave=eq.anuales&select=columnas"))?.[0];
    const version = Date.now();
    await bd("sync_estado?clave=eq.anuales", {
      method: "PATCH", body: { columnas: { ...(estado?.columnas || {}), [hoja]: cabecera }, version },
    });
    // Lo que no se pudo copiar (conflictos y errores) queda descartado: ganó el Excel.
    await bd(`cola_excel?hoja=eq.${enc(hoja)}&estado=in.(conflicto,error)`, { method: "PATCH", body: { estado: "descartado" } });
    await avisarCambio([hoja], version);
    return { ok: true, hoja, filas: registros.length, borradas: sobran.length, ms: Date.now() - inicio, ...(await estadoCola()) };
  } finally {
    await bd("sync_estado?clave=eq.cola", { method: "PATCH", body: { bloqueado_hasta: null } }).catch(() => {});
  }
}

// Hoja completa del Excel -> encabezados (alineados desde la columna A) y
// registros. La fila de encabezados es la primera (de las 6 primeras)
// que tiene "IMEI".
async function leerHojaParaBD(libro: string, hoja: string) {
  const r = await graph(`${rutaHoja(libro, hoja)}/usedRange(valuesOnly=true)?$select=address,values`);
  const m = String(r.address).match(/!\$?([A-Z]+)\$?(\d+)/);
  const colInicio = m ? numeroColumna(m[1]) : 1, filaInicio = m ? Number(m[2]) : 1;
  const relleno: Celda[] = new Array(colInicio - 1).fill(null);
  const valores = (r.values || []) as Celda[][];
  const iCabecera = valores.slice(0, 6).findIndex((f) => f.some((c) => normalizarEncabezado(c) === "IMEI"));
  if (iCabecera === -1) throw new Error(`No se encontró la fila de encabezados (con IMEI) en "${hoja}".`);
  const cabecera = [...relleno.map(() => ""), ...valores[iCabecera].map((c) => texto(c))];
  const registros = [];
  for (let i = iCabecera + 1; i < valores.length; i++) {
    if (!valores[i].some((v) => texto(v) !== "")) continue;
    const registro = filaABD(hoja, filaInicio + i, cabecera, [...relleno, ...valores[i]]);
    if (registro) registros.push(registro);
  }
  return { cabecera, registros };
}

// Una hoja migrada, fila por fila (celdas = {encabezado: valor}).
async function celdasDeHoja(hoja: string): Promise<Record<string, Celda>[]> {
  return (await bd("rpc/celdas_hoja", { method: "POST", body: { p_tabla: HOJAS_BD[hoja].tabla, p_hoja: hoja } })) || [];
}

// celdas -> búsqueda por encabezado normalizado ("HORA " = "HORA").
function lectorCeldas(celdas: Record<string, Celda>) {
  const porNombre = new Map(Object.entries(celdas || {}).map(([k, v]) => [normalizarEncabezado(k), v]));
  return (...nombres: string[]) => {
    for (const n of nombres) if (porNombre.has(n)) return porNombre.get(n)!;
    return null;
  };
}

// ---- Lecturas desde la tabla (mismas respuestas que las del Excel) ----
async function resumenDesdeBD() {
  const inicio = Date.now();
  const filas = (await bd("rpc/equipos_panel", { method: "POST", body: {} })) as string[][];
  return {
    columnas: COLUMNAS_PANEL, filas, hojas: HOJAS_RESUMEN, avisos: [],
    generado: new Date().toISOString(), origen: "bd", ms: { total: Date.now() - inicio },
  };
}

function celdasAObjeto(hoja: string, celdas: Record<string, Celda>) {
  const objeto: Record<string, Celda> = { HOJA: hoja };
  for (const [nombre, v] of Object.entries(celdas || {})) {
    objeto[nombre] = normalizarCabecera(nombre).startsWith("FECHA") ? serialAFecha(v) : v;
  }
  return objeto;
}

async function buscarPorImeiEnBD(buscado: string) {
  const limpio = buscado.replace(/[^0-9A-Za-z]/g, "");
  if (limpio.length < 4) return { total: 0, filas: [] };
  const r = await bd(
    `equipos?select=hoja,fila,celdas&or=(imei.like.*${limpio}*,imei2.like.*${limpio}*)` +
      `&order=hoja.desc,fila.asc&limit=${MAX_RESULTADOS_IMEI}`,
    { prefer: "count=exact" },
  );
  const datos = (r?.datos ?? []) as { hoja: string; celdas: Record<string, Celda> }[];
  return { total: r?.total ?? datos.length, filas: datos.map((d) => celdasAObjeto(d.hoja, d.celdas)) };
}

// Equipos > cualquier hoja: encabezados y filas como texto (fechas
// dd/mm/aaaa, horas HH:MM, % BATERIA "93%").
async function hojaComoTextoDesdeBD(hoja: string, estado: any) {
  const cabecera: string[] = estado.columnas?.[hoja] || [];
  const desde = cabecera.findIndex((c) => c !== "");
  const columnas = desde === -1 ? [] : cabecera.slice(desde);
  const campos = HOJAS_BD[hoja].campos;
  const tipos = columnas.map((c) => {
    const n = normalizarEncabezado(c);
    if (n.startsWith("FECHA") || campos[n]?.[1] === "fecha") return "fecha";
    if (campos[n]?.[1] === "hora") return "hora";
    return n === "% BATERIA" ? "porcentaje" : "";
  });
  // DIAS / DIAS EN PIEZAS son fórmulas del Excel: aquí se calculan al
  // mostrar (desde FECHA hasta FECHA C., o hasta hoy si no hay cierre).
  const nombres = columnas.map((c) => normalizarEncabezado(c));
  const iDias = nombres.findIndex((n) => n === "DIAS" || n === "DIAS EN PIEZAS");
  const nombreFecha = columnas[nombres.indexOf("FECHA")];
  const nombreCierre = columnas[nombres.indexOf("FECHA C.")];
  const hoy = Math.floor(ahoraSerial());
  const diaSerial = (v: Celda) => {
    const iso = serialAFecha(v);
    return iso ? Math.round((Date.parse(iso + "T00:00:00Z") - EPOCA_EXCEL) / 86400000) : null;
  };

  const todas = await celdasDeHoja(hoja);
  // Fila del Excel de cada una (para la edición manual de emergencia).
  const filasExcel = todas.map((celdas) => Number(celdas.__fila) || 0);
  const filas = todas.map((celdas) =>
    columnas.map((c, i) => {
      const v = c ? celdas[c] ?? null : null;
      if (i === iDias && nombreFecha) {
        const inicio = diaSerial(celdas[nombreFecha] ?? null);
        const fin = (nombreCierre && diaSerial(celdas[nombreCierre] ?? null)) || hoy;
        return inicio === null ? texto(v) : String(Math.max(0, fin - inicio));
      }
      if (tipos[i] === "fecha") {
        const iso = serialAFecha(v);
        return iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : texto(v);
      }
      if (tipos[i] === "hora") return serialAHora(v);
      if (tipos[i] === "porcentaje" && typeof v === "number") return `${Math.round(v <= 1 ? v * 100 : v)}%`;
      return texto(v);
    })
  );
  return { columnas, filas, filasExcel, editable: true };
}

// "EQUI. POR TEC." desde la tabla (misma forma que entregas()).
async function entregasDesdeBD() {
  const inicio = Date.now();
  const nombres = [...ENTREGAS_COLUMNAS, "DESTINO"];
  const filas: string[][] = [];
  for (const celdas of await celdasDeHoja(HOJA_ENTREGAS)) {
    const dato = lectorCeldas(celdas);
    const fila = nombres.map((nombre) => {
      const v = dato(nombre);
      if (ENTREGAS_FECHA.includes(nombre)) return serialAFecha(v) || texto(v);
      if (ENTREGAS_HORA.includes(nombre)) return serialAHora(v);
      return texto(v);
    });
    if (fila.some((c) => c !== "")) filas.push(fila);
  }
  return { columnas: nombres, filas, generado: new Date().toISOString(), origen: "bd", ms: { total: Date.now() - inicio } };
}

// "REPARADOS" desde la tabla (misma forma que reparaciones()).
async function reparacionesDesdeBD(desde: string, hasta: string) {
  const inicio = Date.now();
  const filas: string[][] = [];
  for (const celdas of await celdasDeHoja(HOJA_REPARADOS)) {
    const dato = lectorCeldas(celdas);
    const fila = REPARADOS_COLUMNAS.map(([n], j) => (j === 0 ? serialAFecha(dato(n)) : texto(dato(n))));
    if (!fila.some((c) => c !== "")) continue;
    if (desde || hasta) {
      const fecha = fila[0];
      if (!fecha || (desde && fecha < desde) || (hasta && fecha > hasta)) continue;
    }
    filas.push(fila);
  }
  return {
    columnas: REPARADOS_COLUMNAS.map(([, alias]) => alias), filas,
    generado: new Date().toISOString(), origen: "bd", ms: { total: Date.now() - inicio },
  };
}

// Filas de una hoja migrada con alguno de estos IMEI (para el recorrido).
async function filasPorImeiDesdeBD(hoja: string, imeis: string[]) {
  const lista = imeis.map((i) => `"${i}"`).join(",");
  const filas: { celdas: Record<string, Celda> }[] =
    (await bd(`${HOJAS_BD[hoja].tabla}?hoja=eq.${encodeURIComponent(hoja)}&imei=in.(${lista})&select=celdas&order=fila`)) || [];
  return filas.map((f) => f.celdas);
}

// ---- Edición manual (emergencia, permiso accion.editar) ----
// Se guarda en la base de datos; el Excel se actualiza por detrás.
const COLUMNAS_NO_EDITABLES = ["DIAS", "DIAS EN PIEZAS"]; // fórmulas

// Texto escrito en el dashboard -> valor y formato de la celda, según la columna.
function convertirValor(hoja: string, columna: string, valorTexto: string): { valor: Celda; formato: string | null } {
  const nombre = normalizarEncabezado(columna);
  const tipo = HOJAS_BD[hoja].campos[nombre]?.[1];
  if (valorTexto === "") return { valor: "", formato: null };
  if (nombre.startsWith("FECHA") || tipo === "fecha") {
    const m = valorTexto.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m) throw new Error(`${columna}: la fecha debe ser dd/mm/aaaa.`);
    const ms = Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    const d = new Date(ms);
    if (d.getUTCDate() !== Number(m[1]) || d.getUTCMonth() !== Number(m[2]) - 1) throw new Error(`${columna}: esa fecha no existe.`);
    return { valor: Math.round((ms - EPOCA_EXCEL) / 86400000), formato: FMT_FECHA };
  }
  if (tipo === "hora") {
    const m = valorTexto.match(/^(\d{1,2}):(\d{2})$/);
    if (!m || Number(m[1]) > 23 || Number(m[2]) > 59) throw new Error(`${columna}: la hora debe ser HH:MM.`);
    return { valor: (Number(m[1]) * 60 + Number(m[2])) / 1440, formato: "hh:mm" };
  }
  if (nombre === "% BATERIA") {
    const n = Number(valorTexto.replace("%", "").replace(",", "."));
    if (isNaN(n)) throw new Error("% BATERIA debe ser un número (ej. 84 u 84%).");
    return { valor: n > 1 ? n / 100 : n, formato: "0%" };
  }
  if (nombre === "IMEI" || nombre === "IMEI 2") return { valor: imeiCelda(valorTexto.replace(/\s+/g, "")), formato: FMT_IMEI };
  if (/^\d{1,9}$/.test(valorTexto)) return { valor: Number(valorTexto), formato: null }; // ciclos, capacidad, N°…
  return { valor: valorTexto.toUpperCase(), formato: null };
}

async function editarCelda(c: any) {
  const hoja = String(c.hoja || "");
  const fila = Number(c.fila);
  const columna = String(c.columna || "");
  const valorTexto = String(c.valor ?? "").trim();
  const imeiOriginal = String(c.imeiOriginal ?? "").replace(/\D/g, "");
  if (!HOJAS_BD[hoja]) throw new Error(`Hoja desconocida: "${hoja}".`);
  if (!Number.isInteger(fila) || fila < 2) throw new Error("Fila inválida.");
  const cabecera = await cabeceraBD(hoja);
  const iCol = cabecera.findIndex((n) => n === columna);
  if (iCol === -1) throw new Error(`No existe la columna "${columna}" en "${hoja}".`);
  if (COLUMNAS_NO_EDITABLES.includes(normalizarEncabezado(columna))) throw new Error(`"${columna}" es una fórmula: no se edita a mano.`);
  const { valor, formato } = convertirValor(hoja, columna, valorTexto);

  // ¿Sigue siendo el mismo equipo? (por si cambió desde que se cargó la tabla)
  const iImei = indiceEnCabecera(cabecera, "IMEI");
  const actual = (await bd(`${HOJAS_BD[hoja].tabla}?hoja=eq.${enc(hoja)}&fila=eq.${fila}&select=celdas`))?.[0];
  if (!actual) throw new Error(`La fila ${fila} ya no existe. Presiona Actualizar y vuelve a intentar.`);
  if (iImei !== -1) {
    const imeiBD = digitos(actual.celdas?.[cabecera[iImei]] ?? null);
    if (imeiBD !== imeiOriginal) {
      throw new Error(`La fila ${fila} ya no es ese equipo (tiene IMEI "${imeiBD || "vacío"}"). Presiona Actualizar y vuelve a intentar.`);
    }
  }
  await guardar(hoja, { actualizar: [{ fila, valores: { [iCol]: valor }, formatos: formato ? { [iCol]: formato } : {} }] });
  return { ok: true, hoja, fila, columna };
}

// Fila nueva escrita a mano en Equipos ({columna: texto}). FECHA vacía =
// hoy; N° y DIAS EN PIEZAS se ponen solos.
async function agregarFila(c: any) {
  const hoja = String(c.hoja || "");
  if (!HOJAS_BD[hoja]) throw new Error(`Hoja desconocida: "${hoja}".`);
  const cabecera = await cabeceraBD(hoja);
  const entrada: Record<string, unknown> = c.valores && typeof c.valores === "object" ? c.valores : {};
  const valores: Valores = {};
  const formatos: Formatos = {};
  for (const [columna, bruto] of Object.entries(entrada)) {
    const t = String(bruto ?? "").trim();
    if (!t || COLUMNAS_NO_EDITABLES.includes(normalizarEncabezado(columna))) continue;
    const j = cabecera.findIndex((n) => n === columna);
    if (j === -1) throw new Error(`No existe la columna "${columna}" en "${hoja}".`);
    const { valor, formato } = convertirValor(hoja, columna, t);
    valores[j] = valor;
    if (formato) formatos[j] = formato;
  }
  const iImei = indiceEnCabecera(cabecera, "IMEI");
  if (iImei !== -1 && valores[iImei] === undefined) throw new Error("Falta el IMEI.");
  const iFecha = indiceEnCabecera(cabecera, "FECHA");
  if (iFecha !== -1 && valores[iFecha] === undefined) {
    valores[iFecha] = Math.floor(ahoraSerial());
    formatos[iFecha] = HOJAS_CON_TABLA.includes(hoja) ? FMT_FECHA_TABLA : FMT_FECHA;
  }
  const iNumero = indiceEnCabecera(cabecera, "N°", "Nº");
  if (iNumero !== -1 && valores[iNumero] === undefined) valores[iNumero] = (await ultimoNumero(hoja)) + 1;
  if (hoja === HOJA_PIEZA && iFecha !== -1) {
    const iDias = indiceEnCabecera(cabecera, "DIAS EN PIEZAS");
    if (iDias !== -1) valores[iDias] = formulaDiasEnPiezas(iFecha);
  }
  const [fila] = await guardar(hoja, { nuevas: [{ valores, formatos }] });
  return { ok: true, hoja, fila };
}

// Fila entera borrada a mano en Equipos. Se guarda en filas_borradas
// (motivo "MANUAL" + quién) y las filas de abajo suben una, en la base y
// en el Excel (rpc borrar_fila, supabase/borrar_filas.sql).
async function borrarFila(c: any, correo: string) {
  const hoja = String(c.hoja || "");
  const fila = Number(c.fila);
  const imeiOriginal = String(c.imeiOriginal ?? "").replace(/\D/g, "");
  if (!HOJAS_BD[hoja]) throw new Error(`Hoja desconocida: "${hoja}".`);
  if (!Number.isInteger(fila) || fila < 2) throw new Error("Fila inválida.");
  const { tabla } = HOJAS_BD[hoja];
  const actual = (await bd(`${tabla}?hoja=eq.${enc(hoja)}&fila=eq.${fila}&select=imei,celdas`))?.[0];
  if (!actual) throw new Error(`La fila ${fila} ya no existe. Presiona Actualizar y vuelve a intentar.`);
  // ¿Sigue siendo el mismo equipo? (por si cambió desde que se cargó la tabla)
  const iImei = indiceEnCabecera(await cabeceraBD(hoja), "IMEI");
  if (iImei !== -1) {
    const imeiBD = digitos(actual.celdas?.[(await cabeceraBD(hoja))[iImei]] ?? null);
    if (imeiBD !== imeiOriginal) {
      throw new Error(`La fila ${fila} ya no es ese equipo (tiene IMEI "${imeiBD || "vacío"}"). Presiona Actualizar y vuelve a intentar.`);
    }
  }
  const borrada = await bd("rpc/borrar_fila", {
    method: "POST",
    body: { p_tabla: tabla, p_hoja: hoja, p_fila: fila, p_imei: actual.imei ?? null, p_motivo: `MANUAL (${correo})` },
  });
  if (!borrada) throw new Error(`La fila ${fila} cambió mientras tanto. Presiona Actualizar y vuelve a intentar.`);
  await renumerar(hoja);
  await hayCambios([hoja]);
  return { ok: true, hoja, fila };
}

// Correo de la cuenta que llama (del token de Supabase).
function correoDelToken(req: Request) {
  const token = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  try {
    const datos = JSON.parse(atob(token.split(".")[1].replace(/-/g, "+").replace(/_/g, "/")));
    return String(datos.email || "").trim().toLowerCase();
  } catch {
    return "";
  }
}

// ------------------------------------------------------------
// Usuarios y permisos (supabase/usuarios.sql)
// ------------------------------------------------------------
// Claves que se pueden dar (igual que en configuracion.js).
const CLAVES_PERMISO = [
  "produccion.resumen", "produccion.equipos", "produccion.pulidos", "reparacion",
  "equipos.2025", "equipos.2026", "equipos.EQUI. POR TEC.", "equipos.DEVOLUCIONES",
  "equipos.MUERTOS", "equipos.PIEZA", "equipos.REPARACION", "equipos.REPARADOS",
  "garantias", "tickets", "accion.registrar_equipos", "accion.devoluciones", "accion.editar",
];

// Se guarda un momento para no consultar la tabla en cada llamada.
const permisosCache = new Map<string, { admin: boolean; permisos: Set<string>; vence: number }>();

async function permisosDe(correo: string) {
  if (correo === CORREO_ADMIN) return { admin: true, permisos: new Set(CLAVES_PERMISO) };
  const guardado = permisosCache.get(correo);
  if (guardado && guardado.vence > Date.now()) return guardado;
  let permisos = new Set<string>();
  if (correo) {
    const filas = (await bd(`usuarios?correo=eq.${enc(correo)}&select=permisos,activo`)) || [];
    if (filas[0]?.activo) permisos = new Set((filas[0].permisos || []) as string[]);
  }
  const resultado = { admin: false, permisos, vence: Date.now() + 30_000 };
  permisosCache.set(correo, resultado);
  return resultado;
}

// Auth de Supabase (API de administración, con la service role).
async function authAdmin(ruta: string, opciones: { method?: string; body?: unknown } = {}): Promise<any> {
  const resp = await fetch(`${SUPABASE_URL}/auth/v1/admin/${ruta}`, {
    method: opciones.method || "GET",
    headers: {
      apikey: SUPABASE_SERVICE_KEY,
      Authorization: "Bearer " + SUPABASE_SERVICE_KEY,
      "Content-Type": "application/json",
    },
    body: opciones.body === undefined ? undefined : JSON.stringify(opciones.body),
  });
  const texto = await resp.text();
  const datos = texto ? JSON.parse(texto) : {};
  if (!resp.ok) throw new Error(datos.msg || datos.message || datos.error_description || `Error de Auth (${resp.status})`);
  return datos;
}

// Todas las cuentas que pueden iniciar sesión + sus permisos.
async function listarUsuarios() {
  const [auth, filas] = await Promise.all([
    authAdmin("users?per_page=1000"),
    bd("usuarios?select=correo,nombre,rol,permisos,activo&order=correo"),
  ]);
  const porCorreo = new Map<string, any>((filas || []).map((f: any) => [f.correo, f]));
  const cuentas = new Map<string, any>();
  for (const u of auth.users || []) {
    const correo = String(u.email || "").toLowerCase();
    if (!correo) continue;
    const fila = porCorreo.get(correo);
    cuentas.set(correo, {
      correo,
      nombre: fila?.nombre || "",
      rol: fila?.rol || "Sin acceso",
      permisos: fila?.permisos || [],
      activo: fila ? fila.activo : false,
      admin: correo === CORREO_ADMIN,
      ultimoIngreso: u.last_sign_in_at || null,
      tieneCuenta: true,
    });
  }
  // Filas sin cuenta de inicio de sesión (p. ej. borrada en Supabase).
  for (const [correo, fila] of porCorreo) {
    if (!cuentas.has(correo)) cuentas.set(correo, { ...fila, admin: false, ultimoIngreso: null, tieneCuenta: false });
  }
  const usuarios = [...cuentas.values()].sort((a, b) =>
    Number(b.admin) - Number(a.admin) || (a.nombre || a.correo).localeCompare(b.nombre || b.correo, "es"));
  return { usuarios, claves: CLAVES_PERMISO };
}

function datosUsuario(c: Record<string, unknown>) {
  const correo = String(c.correo || "").trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(correo)) throw new Error("Correo inválido.");
  if (correo === CORREO_ADMIN) throw new Error("La cuenta administradora siempre tiene todos los permisos.");
  const permisos = Array.isArray(c.permisos)
    ? [...new Set((c.permisos as unknown[]).map(String))].filter((k) => CLAVES_PERMISO.includes(k))
    : [];
  return {
    correo,
    nombre: String(c.nombre || "").trim().slice(0, 80),
    rol: String(c.rol || "Personalizado").trim().slice(0, 40),
    permisos,
    activo: c.activo !== false,
    actualizado: new Date().toISOString(),
  };
}

async function guardarUsuario(c: Record<string, unknown>) {
  const fila = datosUsuario(c);
  await bd("usuarios?on_conflict=correo", { method: "POST", body: fila, prefer: "resolution=merge-duplicates" });
  permisosCache.delete(fila.correo);
  return { ok: true };
}

// Crea la cuenta de inicio de sesión (con una clave temporal) y sus permisos.
async function crearUsuario(c: Record<string, unknown>) {
  const fila = datosUsuario(c);
  const clave = String(c.clave || "");
  if (clave.length < 8) throw new Error("La clave temporal debe tener al menos 8 caracteres.");
  await authAdmin("users", { method: "POST", body: { email: fila.correo, password: clave, email_confirm: true } });
  await bd("usuarios?on_conflict=correo", { method: "POST", body: fila, prefer: "resolution=merge-duplicates" });
  permisosCache.delete(fila.correo);
  return { ok: true };
}
