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
//           solo escribe su hoja. y REPARACION (destino Reparación)
//   POST {accion:"registrarPulidos", pulidor, imeis}  -> pestaña "2026": PULIDOR + FECHA DE PULIDO
//   ?accion=hojasEquipos[&hojas=2026,2025][&etag=X]   (sin &hojas: las 4 de abajo)
//        -> las tablas de DEVOLUCIONES, MUERTOS, PIEZA y REPARACION (texto tal
//           como se ve), leídas en paralelo. Si el archivo no cambió desde
//           `etag`, solo {sinCambios:true} (para el "en vivo").
//   POST {accion:"sincronizarExcel", hoja?} -> copia esa hoja (o todas) del Excel a su tabla
//        (solo la cuenta administradora; ver supabase/equipos.sql y hojas.sql). Las hojas
//        ya migradas se sincronizan solas "por detrás" cuando el dashboard lee (máx. 1/min).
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

    let resultado: unknown;
    if (accion === "diagnostico") resultado = await diagnostico();
    else if (accion === "registrarEntregas") resultado = await registrarEntregas(cuerpo);
    else if (accion === "registrarPulidos") resultado = await registrarPulidos(cuerpo);
    else if (accion === "sincronizarExcel" || accion === "sincronizarAnuales") {
      if (correoDelToken(req) !== CORREO_ADMIN) return responder({ error: "Solo la cuenta administradora puede sincronizar." }, 403);
      const hoja = String(cuerpo.hoja || "");
      if (hoja && !HOJAS_BD[hoja]) throw new Error(`Hoja desconocida: "${hoja}".`);
      resultado = await sincronizarExcel(hoja ? [hoja] : HOJAS_BD_ORDEN, { forzar: true });
    }
    else if (accion === "editarCelda") {
      if (!CORREOS_EDICION.includes(correoDelToken(req))) return responder({ error: "Tu cuenta no tiene permiso para editar." }, 403);
      resultado = await editarCelda(cuerpo);
    }
    else if (accion === "hojasEquipos") resultado = await hojasEquipos(String(p.etag || ""), String(p.hojas || ""));
    else if (accion === "recorrido") resultado = await recorrido(String(p.imeis || ""));
    else if (accion === "registrarDevoluciones") resultado = await registrarDevoluciones(cuerpo);
    else if (accion === "reparaciones") resultado = await reparaciones(fechaValida(p.desde), fechaValida(p.hasta));
    else if (p.imei) resultado = await buscarPorImei(p.imei);
    else if (p.entregas) resultado = await entregas();
    else resultado = await resumen();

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

// Arranca una lectura ya, para usarla más tarde (await). Si falla antes
// de que alguien la espere, no se cae la función: el error sale recién
// en el await.
function adelantar<T>(fn: () => Promise<T>): Promise<T> {
  const p = fn();
  p.catch(() => {});
  return p;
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
    sincronizarEnSegundoPlano();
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
    sincronizarEnSegundoPlano();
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
    sincronizarEnSegundoPlano();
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
type ItemCierre = {
  imei: string; mensaje: string; destino: string; mancha: string; reparacion: string;
  categoria: string; tecnicoReparacion: string; modelo: string;
  detalle: string; lote: string; // observación (Pieza) o motivo (Muertos); lote de 2026
  falla: string; // por qué va a reparación (destino Reparación -> hoja REPARACION)
};

async function registrarEntregas(c: any) {
  const lista = Array.isArray(c.imeis) ? c.imeis : [];
  const t = (v: unknown) => String(v ?? "").trim();

  if (c.modo === "abrir") {
    const imeis = lista.map(t).filter(Boolean);
    if (!imeis.length) throw new Error("No hay ningún IMEI para procesar.");
    return conSesion((libro) => abrirEquipos(libro, imeis, t(c.tecnico), t(c.categoria)));
  }
  if (c.modo === "cerrar") {
    const items: ItemCierre[] = lista
      .map((o: any) => ({
        imei: t(o?.imei), mensaje: t(o?.mensaje), destino: t(o?.destino), mancha: t(o?.mancha).toUpperCase(),
        reparacion: t(o?.reparacion),
        categoria: t(o?.categoria), tecnicoReparacion: t(o?.tecnicoReparacion), modelo: t(o?.modelo),
        detalle: t(o?.detalle).toUpperCase(), lote: t(o?.lote), falla: t(o?.falla).toUpperCase(),
      }))
      .filter((o: ItemCierre) => o.imei);
    if (!items.length) throw new Error("No hay ningún IMEI para procesar.");
    // Mensaje y mancha de cámara solo valen con destino ENCAJE (cualquier origen).
    // MUERTOS solo va a su hoja (y se cierra en EQUI. POR TEC.): nada de REPARADOS.
    for (const o of items) {
      if (sinTildes(o.destino) !== "ENCAJE") o.mensaje = o.mancha = "";
      if (sinTildes(o.destino) === "MUERTOS") o.reparacion = "";
    }
    return conSesion((libro) => cerrarEquipos(libro, items));
  }
  throw new Error(`Modo desconocido: "${c.modo}".`);
}

// IMEI como número (la columna tiene formato "número sin decimales").
// Los IMEI tienen 15 dígitos: caben exactos en un número.
function imeiCelda(imei: string): Celda {
  return /^\d{1,15}$/.test(imei) ? Number(imei) : imei;
}

async function abrirEquipos(libro: string, imeis: string[], tecnico: string, categoria: string) {
  if (!tecnico) throw new Error("Falta elegir el técnico.");
  if (!categoria) throw new Error("Falta elegir el origen.");

  const { cabecera, ultimaFila, ultimaColumna } = await cabeceraEntregas(libro);
  const col = (n: string) => indiceObligatorio(cabecera, n, HOJA_ENTREGAS);
  const iFecha = col("FECHA"), iHora = col("HORA"), iImei = col("IMEI");
  const iTecnico = col("TECNICO"), iEstado = col("ESTADO");
  // El origen elegido en el escaneo (Lote/Reparación/Garantia) va en la
  // columna ORIGEN, si existe; si no, no se anota.
  const iOrigen = cabecera.indexOf("ORIGEN");

  const ahora = ahoraSerial();
  const valores: Celda[][] = [];
  const formatos: (string | null)[][] = [];
  imeis.forEach((imei) => {
    const fila: Celda[] = new Array(ultimaColumna).fill(null);
    const formato: (string | null)[] = new Array(ultimaColumna).fill(null);
    fila[iFecha] = Math.floor(ahora); formato[iFecha] = "dd/mm/yyyy";
    fila[iHora] = ahora - Math.floor(ahora); formato[iHora] = "HH:mm";
    fila[iImei] = imeiCelda(imei); formato[iImei] = "0";
    fila[iTecnico] = tecnico.toUpperCase();
    if (iOrigen !== -1) fila[iOrigen] = categoria.toUpperCase();
    fila[iEstado] = "ABIERTO";
    valores.push(fila);
    formatos.push(formato);
  });

  await escribirFilasNuevas(libro, HOJA_ENTREGAS, ultimaFila + 1, ultimaColumna, valores, formatos);
  return { ok: true, agregados: imeis.length };
}

// Un solo PATCH para todo el bloque. En Graph, una celda con null en
// "values"/"numberFormat" se deja tal cual: así no se pisan fórmulas ni
// otras columnas (como "#").
async function escribirFilasNuevas(
  libro: string, hoja: string, filaInicio: number, ancho: number,
  valores: Celda[][], formatos: (string | null)[][],
) {
  const filaFin = filaInicio + valores.length - 1;
  await escribirRango(libro, hoja, `A${filaInicio}:${letraColumna(ancho)}${filaFin}`, valores, formatos);
  // También en la base de datos (si esa hoja ya está migrada).
  await reflejarEnBD(hoja, new Map(valores.map((v, i) => [filaInicio + i, v])), 0).catch(avisarFalloReflejo);
}

async function cerrarEquipos(libro: string, items: ItemCierre[]) {
  // Cada llamada a Excel tarda ~3 s, así que todo lo que hay que LEER de
  // las otras hojas se pide ya, en paralelo con "EQUI. POR TEC.". Se
  // decide con lo que trae el escaneo (si un equipo resulta no ser de
  // LOTE, se leyó "% BATERIA" de más, no pasa nada). Las escrituras sí
  // van una por una (Excel rechaza escrituras simultáneas).
  const destinos = items.map((i) => sinTildes(i.destino));
  const colsTaller = columnasTaller(
    destinos.includes("ENCAJE"), items.some((i) => i.mensaje), items.some((i) => i.mancha),
    true, // la batería depende del ORIGEN (LOTE), que se sabe recién al leer EQUI: se lee siempre
  );
  const lecturaTaller = colsTaller.columnas.length
    ? adelantar(() => leerTallerPorImei(libro, colsTaller.columnas, colsTaller.leer))
    : undefined;
  const lecturaReparados = items.some((i) => i.reparacion) ? adelantar(() => cabeceraReparados(libro)) : undefined;
  const lecturaPieza = destinos.includes("PIEZA") ? adelantar(() => leerTabla(libro, HOJA_PIEZA)) : undefined;
  const lecturaMuertos = destinos.includes("MUERTOS") ? adelantar(() => leerTabla(libro, HOJA_MUERTOS)) : undefined;
  const lecturaReparacion = destinos.includes("REPARACION") ? adelantar(() => leerTabla(libro, HOJA_REPARACION)) : undefined;

  const { filaCabecera, cabecera, ultimaFila } = await cabeceraEntregas(libro);
  const col = (n: string) => indiceObligatorio(cabecera, n, HOJA_ENTREGAS);
  const iImei = col("IMEI"), iEstado = col("ESTADO"), iFechaC = col("FECHA C."), iHoraC = col("HORA C.");
  const iTecnico = col("TECNICO");
  const iMensaje = cabecera.indexOf("MENSAJE"), iDestino = cabecera.indexOf("DESTINO");

  const iOrigen = cabecera.indexOf("ORIGEN");
  const [colImei, colEstado, colTecnico, colOrigen = []] = await leerColumnas(
    libro, HOJA_ENTREGAS, [iImei, iEstado, iTecnico, ...(iOrigen === -1 ? [] : [iOrigen])], filaCabecera + 1, ultimaFila,
  );
  // Lo que además se anota en la pestaña "2026" (ver anotarEnTaller).
  const paraTaller: EquipoTaller[] = [];

  const ahora = ahoraSerial();
  const cerrados: string[] = [];
  const noEncontrados: string[] = [];
  const reparaciones: { item: ItemCierre; tecnico: string }[] = [];
  const aPieza: { item: ItemCierre; tecnico: string }[] = [];
  const aMuertos: ItemCierre[] = [];
  const aReparacion: { item: ItemCierre; tecnico: string }[] = [];
  const yaCerradas = new Set<number>();
  const usadas = [iEstado, iFechaC, iHoraC, iMensaje, iDestino].filter((i) => i !== -1);
  const colMin = Math.min(...usadas), colMax = Math.max(...usadas);
  const ancho = colMax - colMin + 1;
  const cambios = new Map<number, Celda[]>(); // fila de Excel -> valores (colMin..colMax)

  for (const item of items) {
    // De abajo hacia arriba: la fila ABIERTO más reciente con ese IMEI.
    let r = colImei.length - 1;
    for (; r >= 0; r--) {
      if (yaCerradas.has(r)) continue;
      if (texto(colImei[r]) === item.imei && texto(colEstado[r]).toUpperCase() === "ABIERTO") break;
    }
    if (r < 0) {
      noEncontrados.push(item.imei);
      continue;
    }
    yaCerradas.add(r);
    const valores: Celda[] = new Array(ancho).fill(null);
    const poner = (i: number, valor: Celda) => (valores[i - colMin] = valor);
    poner(iEstado, "CERRADO");
    poner(iFechaC, Math.floor(ahora));
    poner(iHoraC, ahora - Math.floor(ahora));
    if (iMensaje !== -1 && item.mensaje) poner(iMensaje, item.mensaje);
    if (iDestino !== -1 && item.destino) poner(iDestino, item.destino.toUpperCase());
    cambios.set(filaCabecera + 1 + r, valores);

    cerrados.push(item.imei);
    const esLote = sinTildes(texto(colOrigen[r])) === "LOTE";
    const esLoteEncaje = esLote && sinTildes(item.destino) === "ENCAJE";
    // Batería en "2026" solo si el origen es LOTE, con cualquier destino
    // menos MUERTOS (con ENCAJE ya la anota el chequeo), con el técnico que
    // tenía el equipo.
    const esMuerto = sinTildes(item.destino) === "MUERTOS";
    const conBateria = esLote && !esLoteEncaje && !esMuerto;
    if (esLoteEncaje || conBateria || item.mensaje || item.mancha) {
      paraTaller.push({
        imei: item.imei,
        tecnicoChequeo: esLoteEncaje ? texto(colTecnico[r]).toUpperCase() : "",
        mensaje: item.mensaje,
        mancha: item.mancha,
        tecnicoBateria: conBateria ? texto(colTecnico[r]).toUpperCase() : "",
      });
    }
    // Si no se eligió quién reparó, se asume el técnico que tenía el equipo.
    if (item.reparacion) reparaciones.push({ item, tecnico: item.tecnicoReparacion || texto(colTecnico[r]) });
    const destino = sinTildes(item.destino);
    if (destino === "PIEZA") aPieza.push({ item, tecnico: texto(colTecnico[r]).toUpperCase() });
    if (destino === "MUERTOS") aMuertos.push(item);
    if (destino === "REPARACION") aReparacion.push({ item, tecnico: texto(colTecnico[r]).toUpperCase() });
  }

  // FECHA C./HORA C. reciben su formato (es el de toda la columna).
  await escribirFilasSueltas(libro, HOJA_ENTREGAS, cambios, colMin, ancho, {
    [iFechaC - colMin]: "dd/mm/yyyy",
    [iHoraC - colMin]: "HH:mm",
  });

  if (reparaciones.length) await anotarReparaciones(libro, reparaciones, lecturaReparados);

  // PIEZA y MUERTOS: el cierre ya quedó guardado; si fallan, solo se avisa.
  const intentar = async (fn: () => Promise<number>) => {
    try {
      return await fn();
    } catch (err) {
      return { error: (err as Error).message };
    }
  };
  const piezas = aPieza.length ? await intentar(() => anotarPiezas(libro, aPieza, lecturaPieza)) : 0;
  const muertos = aMuertos.length ? await intentar(() => anotarMuertos(libro, aMuertos, lecturaMuertos)) : 0;
  const enReparacion = aReparacion.length
    ? await intentar(() => anotarEnReparacion(libro, aReparacion, lecturaReparacion))
    : 0;

  // Lo de "2026" va al final y aparte: si falla, el cierre ya quedó
  // guardado y solo se avisa.
  let taller: Awaited<ReturnType<typeof anotarEnTaller>> | { error: string } | null = null;
  if (paraTaller.length) {
    try {
      taller = await anotarEnTaller(libro, paraTaller, lecturaTaller);
    } catch (err) {
      taller = { error: (err as Error).message };
    }
  }
  return { ok: true, cerrados, noEncontrados, reparados: reparaciones.length, piezas, muertos, enReparacion, taller };
}

function sinTildes(v: string) {
  return v.normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toUpperCase();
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
const COLUMNAS_CHEQUEO_TALLER = ["% BATERIA", "FECHA CAMBIO BATERIA", "BATERIA", "FECHA DE CHEQUEO", "CHEQUEO"];

// Columnas de "2026" que hacen falta para estos equipos (y cuáles leer).
function columnasTaller(hayChequeos: boolean, hayMensajes: boolean, hayManchas: boolean, hayBaterias: boolean) {
  return {
    columnas: [
      ...(hayChequeos ? COLUMNAS_CHEQUEO_TALLER : []),
      ...(hayBaterias && !hayChequeos ? ["% BATERIA", "FECHA CAMBIO BATERIA", "BATERIA"] : []),
      ...(hayMensajes ? ["MENSAJE"] : []),
      ...(hayManchas ? ["MANCHA DE CAMARA"] : []),
    ],
    leer: hayChequeos || hayBaterias ? ["% BATERIA"] : [],
  };
}

// `lectura`: la lectura de "2026" ya empezada (cerrarEquipos la adelanta
// en paralelo con la de "EQUI. POR TEC."); debe incluir estas columnas.
async function anotarEnTaller(
  libro: string, equipos: EquipoTaller[],
  lectura?: ReturnType<typeof leerTallerPorImei>,
) {
  const hayChequeos = equipos.some((e) => e.tecnicoChequeo);
  const hayMensajes = equipos.some((e) => e.mensaje);
  const hayManchas = equipos.some((e) => e.mancha);
  const hayBaterias = equipos.some((e) => e.tecnicoBateria);
  const { columnas, leer } = columnasTaller(hayChequeos, hayMensajes, hayManchas, hayBaterias);
  const { indice, valores: leidos, filaPorImei } = await (lectura ?? leerTallerPorImei(libro, columnas, leer));

  const usadas = columnas.filter((n) => n !== "% BATERIA").map((n) => indice[n]);
  const colMin = Math.min(...usadas), ancho = Math.max(...usadas) - colMin + 1;
  const poner = (fila: Celda[], columna: string, valor: Celda) => (fila[indice[columna] - colMin] = valor);
  // Según "% BATERIA": 90% o más -> "PASA" (sin fecha); menos -> fecha de
  // hoy + técnico; vacío -> no se toca (se avisa). true si se anotó.
  const anotarBateria = (fila: Celda[], r: number, imei: string, tecnico: string) => {
    const pct = porcentajeBateria(leidos["% BATERIA"][r]);
    if (pct === null) {
      sinPorcentaje.push(imei);
      return false;
    }
    if (pct >= 90) poner(fila, "BATERIA", "PASA");
    else {
      poner(fila, "FECHA CAMBIO BATERIA", hoy);
      poner(fila, "BATERIA", tecnico);
    }
    return true;
  };

  const hoy = Math.floor(ahoraSerial());
  const cambios = new Map<number, Celda[]>();
  const anotados: string[] = [];
  const mensajes: string[] = [];
  const manchas: string[] = [];
  const baterias: string[] = [];
  const noEstan: string[] = [];
  const sinPorcentaje: string[] = [];

  for (const { imei, tecnicoChequeo, mensaje, mancha, tecnicoBateria } of equipos) {
    const r = filaPorImei.get(imei);
    if (r === undefined) {
      noEstan.push(imei);
      continue;
    }
    // Si el mismo IMEI vino dos veces, se sigue sobre lo ya preparado.
    const fila = cambios.get(r + 2) || new Array(ancho).fill(null);

    if (tecnicoChequeo) {
      poner(fila, "FECHA DE CHEQUEO", hoy);
      poner(fila, "CHEQUEO", tecnicoChequeo);
      anotarBateria(fila, r, imei, tecnicoChequeo);
      anotados.push(imei);
    }

    if (mensaje) {
      poner(fila, "MENSAJE", mensaje);
      mensajes.push(imei);
    }
    if (mancha) {
      poner(fila, "MANCHA DE CAMARA", mancha);
      manchas.push(imei);
    }
    if (tecnicoBateria && anotarBateria(fila, r, imei, tecnicoBateria)) baterias.push(imei);
    cambios.set(r + 2, fila);
  }

  if (cambios.size) {
    const formatos: Record<number, string> = {};
    if (hayChequeos || hayBaterias) formatos[indice["FECHA CAMBIO BATERIA"] - colMin] = "dd/mm/yyyy";
    if (hayChequeos) formatos[indice["FECHA DE CHEQUEO"] - colMin] = "dd/mm/yyyy";
    await escribirFilasSueltas(libro, HOJA_TALLER, cambios, colMin, ancho, formatos);
  }
  return { anotados, mensajes, manchas, baterias, noEstan, sinPorcentaje };
}

// Escribe filas que no están juntas (fila de Excel -> valores desde
// colMin, `ancho` columnas). En vez de una escritura por fila, agrupa
// las filas cercanas en bloques y cada bloque va en una sola escritura:
// las filas del medio que no se tocan van en null (Graph las deja como
// están). `formatos` ({posición en el bloque: formato}) se aplica a esas
// columnas en todo el bloque (es el formato de toda la columna).
async function escribirFilasSueltas(
  libro: string, hoja: string, cambios: Map<number, Celda[]>, colMin: number, ancho: number,
  formatos: Record<number, string>,
) {
  const filas = [...cambios.keys()].sort((a, b) => a - b);
  const bloques: number[][] = [];
  for (const f of filas) {
    const actual = bloques[bloques.length - 1];
    if (actual && f - actual[0] < 500) actual.push(f);
    else bloques.push([f]);
  }
  for (const bloque of bloques) {
    const desde = bloque[0], hasta = bloque[bloque.length - 1];
    const valores: Celda[][] = [];
    const formatosBloque: (string | null)[][] = [];
    for (let f = desde; f <= hasta; f++) {
      valores.push(cambios.get(f) || new Array(ancho).fill(null));
      const formato: (string | null)[] = new Array(ancho).fill(null);
      for (const [j, fmt] of Object.entries(formatos)) formato[Number(j)] = fmt;
      formatosBloque.push(formato);
    }
    // Una escritura a la vez: Excel en línea rechaza escrituras simultáneas al mismo archivo.
    await escribirRango(
      libro, hoja, `${letraColumna(colMin + 1)}${desde}:${letraColumna(colMin + ancho)}${hasta}`,
      valores, formatosBloque,
    );
  }
  // También en la base de datos (si esa hoja ya está migrada).
  await reflejarEnBD(hoja, cambios, colMin).catch(avisarFalloReflejo);
}

// ------------------------------------------------------------
// Pulidos (pestaña "2026": PULIDOR + FECHA DE PULIDO)
// ------------------------------------------------------------
async function registrarPulidos(c: any) {
  const pulidor = String(c.pulidor ?? "").trim().toUpperCase();
  if (!pulidor) throw new Error("Falta elegir quién pulió.");
  const imeis = [...new Set((Array.isArray(c.imeis) ? c.imeis : []).map((v: unknown) => String(v ?? "").trim()).filter(Boolean))] as string[];
  if (!imeis.length) throw new Error("No hay ningún IMEI para procesar.");
  return conSesion((libro) => pulirEquipos(libro, imeis, pulidor));
}

// Pestaña "2026": ubica las columnas pedidas (obligatorias), lee las de
// `leer` y arma IMEI -> fila (la más de abajo, la más reciente; busca en
// "IMEI" e "IMEI 2"). Las filas de `filaPorImei` y de `valores` empiezan
// en 0 = fila 2 del Excel.
async function leerTallerPorImei(libro: string, columnas: string[], leer: string[]) {
  const hoja = HOJA_TALLER;
  const { ultimaFila, cabecera } = await tamanoYCabecera(libro, hoja);
  const indice: Record<string, number> = {};
  for (const n of columnas) indice[n] = indiceObligatorio(cabecera, n, hoja);
  const indicesImei = cabecera.map((n, i) => (n === "IMEI" || n === "IMEI 2" ? i : -1)).filter((i) => i !== -1);
  if (!indicesImei.length) throw new Error(`Falta la columna "IMEI" en la pestaña "${hoja}".`);

  const leidas = await leerColumnas(libro, hoja, [...leer.map((n) => indice[n]), ...indicesImei], 2, ultimaFila);
  const valores: Record<string, Celda[]> = {};
  leer.forEach((n, j) => (valores[n] = leidas[j]));
  const filaPorImei = new Map<string, number>();
  leidas.slice(leer.length).forEach((col) =>
    col.forEach((v, r) => {
      const imei = texto(v);
      if (imei && (filaPorImei.get(imei) ?? -1) < r) filaPorImei.set(imei, r);
    })
  );
  return { indice, valores, filaPorImei };
}

async function pulirEquipos(libro: string, imeis: string[], pulidor: string) {
  const hoja = HOJA_TALLER;
  const { indice, valores: leidos, filaPorImei } = await leerTallerPorImei(libro, ["PULIDOR", "FECHA DE PULIDO"], ["PULIDOR"]);
  const iPulidor = indice["PULIDOR"], iFecha = indice["FECHA DE PULIDO"];
  const colPulidor = leidos["PULIDOR"];

  const hoy = Math.floor(ahoraSerial());
  const colMin = Math.min(iPulidor, iFecha), ancho = Math.abs(iPulidor - iFecha) + 1;
  const cambios = new Map<number, Celda[]>();
  const pulidos: string[] = [];
  const noEncontrados: string[] = [];
  const yaPulidos: { imei: string; pulidor: string }[] = [];

  for (const imei of imeis) {
    const r = filaPorImei.get(imei);
    if (r === undefined) {
      noEncontrados.push(imei);
      continue;
    }
    // Si ya tiene pulidor, no se pisa: se avisa.
    const anterior = texto(colPulidor[r]);
    if (anterior) {
      yaPulidos.push({ imei, pulidor: anterior });
      continue;
    }
    const valores: Celda[] = new Array(ancho).fill(null);
    valores[iPulidor - colMin] = pulidor;
    valores[iFecha - colMin] = hoy;
    cambios.set(r + 2, valores);
    pulidos.push(imei);
  }

  if (cambios.size) await escribirFilasSueltas(libro, hoja, cambios, colMin, ancho, { [iFecha - colMin]: "dd/mm/yyyy" });
  return { ok: true, pulidos, noEncontrados, yaPulidos };
}

// ------------------------------------------------------------
// PIEZA y MUERTOS (tablas de Excel)
// ------------------------------------------------------------
// Agrega filas al final de la (primera) tabla de la hoja, así la tabla
// crece sola y mantiene su formato. `armar` llena `fila` (vacía, del
// ancho de la tabla) usando `col("NOMBRE")` para ubicar columnas; recibe
// también la fila de Excel donde va a quedar y los valores actuales de
// la tabla. `formatos`: {nombre de columna: formato}.
// Primera tabla de la hoja: su ruta y su rango (cabecera + datos).
async function leerTabla(libro: string, hoja: string) {
  const tablas = await graph(`${rutaHoja(libro, hoja)}/tables?$select=name`);
  const tabla = tablas.value?.[0]?.name;
  if (!tabla) throw new Error(`La pestaña "${hoja}" no tiene una tabla de Excel.`);
  const base = `${rutaHoja(libro, hoja)}/tables/${encodeURIComponent(tabla)}`;
  const rango = await graph(`${base}/range?$select=address,values`);
  return { base, rango };
}

async function agregarATabla(
  libro: string, hoja: string, cantidad: number,
  armar: (fila: Celda[], col: (...nombres: string[]) => number, filaExcel: number, i: number) => void,
  formatos: Record<string, string>,
  lectura = leerTabla(libro, hoja),
) {
  const { base, rango } = await lectura;
  const m = String(rango.address).match(/!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/);
  if (!m) throw new Error(`No se entiende el rango de la tabla de "${hoja}".`);
  const colInicio = numeroColumna(m[1]), filaCabecera = Number(m[2]), filaFin = Number(m[4]);
  const [cabeceraCruda, ...datos] = rango.values as Celda[][];
  const cabecera = cabeceraCruda.map((v) => normalizarCabecera(v).replace(/\s+/g, " "));
  const buscar = (...nombres: string[]) => cabecera.findIndex((n) => nombres.includes(n));
  const col = (...nombres: string[]) => {
    const i = buscar(...nombres);
    if (i === -1) throw new Error(`Falta la columna "${nombres[0]}" en la pestaña "${hoja}".`);
    return i;
  };

  // Filas vacías al final de la tabla (algunas hojas, como REPARACION,
  // tienen filas preparadas con N° pero sin datos): se llenan esas antes
  // de agregar filas nuevas. "Vacía" = sin FECHA ni IMEI.
  const iFecha = col("FECHA"), iImei = col("IMEI");
  let ultimaConDatos = datos.length - 1;
  while (ultimaConDatos >= 0 && texto(datos[ultimaConDatos][iFecha]) === "" && texto(datos[ultimaConDatos][iImei]) === "") {
    ultimaConDatos--;
  }
  const libres = datos.length - 1 - ultimaConDatos;
  const enLibres = Math.min(libres, cantidad);
  const filaPrimeraLibre = filaCabecera + 1 + ultimaConDatos + 1; // fila de Excel

  // N° (si la tabla lo tiene): en filas preparadas se deja el que ya
  // tienen; en filas nuevas, el siguiente al mayor de la tabla.
  const iNumero = buscar("N°", "Nº", "NO", "N");
  let numero = iNumero === -1 ? 0 : Math.max(0, ...datos.map((d) => Number(d[iNumero]) || 0));

  const reusadas: Celda[][] = [];
  const nuevas: Celda[][] = [];
  for (let i = 0; i < cantidad; i++) {
    const enLibre = i < enLibres;
    const filaExcel = enLibre ? filaPrimeraLibre + i : filaFin + 1 + (i - enLibres);
    // En filas preparadas, null = no tocar (así no se borra lo que ya
    // tengan, como una fórmula); rows/add no acepta null, ahí va "".
    const fila: Celda[] = new Array(cabecera.length).fill(enLibre ? null : "");
    if (iNumero !== -1) {
      const actual = enLibre ? datos[ultimaConDatos + 1 + i][iNumero] : "";
      fila[iNumero] = texto(actual) !== "" ? null : ++numero;
    }
    armar(fila, col, filaExcel, i);
    (enLibre ? reusadas : nuevas).push(fila);
  }

  // Formato de fecha/IMEI (null = no tocar esa columna).
  const formatoFila: (string | null)[] = new Array(cabecera.length).fill(null);
  for (const [nombre, formato] of Object.entries(formatos)) formatoFila[col(nombre)] = formato;
  const desde = letraColumna(colInicio), hasta = letraColumna(colInicio + cabecera.length - 1);

  if (reusadas.length) {
    await graph(rangoUrl(libro, hoja, `${desde}${filaPrimeraLibre}:${hasta}${filaPrimeraLibre + reusadas.length - 1}`), {
      method: "PATCH",
      body: { numberFormat: reusadas.map(() => formatoFila), values: reusadas },
    });
  }
  if (nuevas.length) {
    // rows/add no acepta null: el N° que se deja tal cual no aplica aquí (son filas nuevas).
    await graph(`${base}/rows/add`, { method: "POST", body: { index: null, values: nuevas } });
    await graph(rangoUrl(libro, hoja, `${desde}${filaFin + 1}:${hasta}${filaFin + nuevas.length}`), {
      method: "PATCH",
      body: { numberFormat: nuevas.map(() => formatoFila) },
    });
  }
  // También en la base de datos (si esa hoja ya está migrada).
  const escritas = new Map<number, Celda[]>();
  reusadas.forEach((v, i) => escritas.set(filaPrimeraLibre + i, v));
  nuevas.forEach((v, i) => escritas.set(filaFin + 1 + i, v));
  await reflejarEnBD(hoja, escritas, colInicio - 1).catch(avisarFalloReflejo);
  return cantidad;
}

// PIEZA: N°, FECHA, IMEI, MODELO, OBSERVACION, LOTE, RESPONSABLE y
// "DIAS EN PIEZAS" (la misma fórmula que el resto de filas).
async function anotarPiezas(libro: string, equipos: { item: ItemCierre; tecnico: string }[], lectura?: ReturnType<typeof leerTabla>) {
  const hoy = Math.floor(ahoraSerial());
  return agregarATabla(libro, HOJA_PIEZA, equipos.length, (fila, col, filaExcel, i) => {
    const iFecha = col("FECHA");
    const { item, tecnico } = equipos[i];
    fila[iFecha] = hoy;
    fila[col("IMEI")] = imeiCelda(item.imei);
    fila[col("MODELO")] = item.modelo.toUpperCase();
    fila[col("OBSERVACION", "OBERVACION", "OBSERVACIONES")] = item.detalle;
    fila[col("LOTE")] = item.lote.toUpperCase();
    fila[col("RESPONSABLE")] = tecnico;
    fila[col("DIAS EN PIEZAS")] = `=DATEDIF(${letraColumna(iFecha + 1)}${filaExcel},TODAY(),"D")`;
  }, { FECHA: "d/m/yyyy", IMEI: "0" }, lectura);
}

// MUERTOS: FECHA, MODELO, IMEI, MOTIVO.
async function anotarMuertos(libro: string, equipos: ItemCierre[], lectura?: ReturnType<typeof leerTabla>) {
  const hoy = Math.floor(ahoraSerial());
  return agregarATabla(libro, HOJA_MUERTOS, equipos.length, (fila, col, _filaExcel, i) => {
    const item = equipos[i];
    fila[col("FECHA")] = hoy;
    fila[col("MODELO")] = item.modelo.toUpperCase();
    fila[col("IMEI")] = imeiCelda(item.imei);
    fila[col("MOTIVO")] = item.detalle;
  }, { FECHA: "d/m/yyyy", IMEI: "0" }, lectura);
}

// REPARACION (equipos enviados a reparación): N° (ya viene en las filas
// preparadas), FECHA, MODELO, IMEI, FALLA (lo escrito al cerrar),
// RESPONSABLE (técnico que tenía el equipo). La columna DIAS no se toca.
async function anotarEnReparacion(
  libro: string, equipos: { item: ItemCierre; tecnico: string }[], lectura?: ReturnType<typeof leerTabla>,
) {
  const hoy = Math.floor(ahoraSerial());
  return agregarATabla(libro, HOJA_REPARACION, equipos.length, (fila, col, _filaExcel, i) => {
    const iFecha = col("FECHA");
    const { item, tecnico } = equipos[i];
    fila[iFecha] = hoy;
    fila[col("MODELO")] = item.modelo.toUpperCase();
    fila[col("IMEI")] = imeiCelda(item.imei);
    fila[col("FALLA")] = item.falla;
    fila[col("RESPONSABLE")] = tecnico;
  }, { FECHA: "d/m/yyyy", IMEI: "0" }, lectura);
}

// ------------------------------------------------------------
// REPARADOS
// ------------------------------------------------------------
async function cabeceraReparados(libro: string) {
  return tamanoYCabecera(libro, HOJA_REPARADOS);
}

async function anotarReparaciones(
  libro: string, reparaciones: { item: ItemCierre; tecnico: string }[],
  lectura = cabeceraReparados(libro),
) {
  const { cabecera, ultimaFila, ultimaColumna } = await lectura;
  const col = (n: string) => indiceObligatorio(cabecera, n, HOJA_REPARADOS);
  const iFecha = col("FECHA DE REPARACION"), iModelo = col("MODELO"), iImei = col("IMEI");
  const iFalla = col("FALLA"), iCategoria = col("CATEGORIA"), iTecnico = col("TECNICO");

  const hoy = Math.floor(ahoraSerial());
  const valores: Celda[][] = [];
  const formatos: (string | null)[][] = [];
  reparaciones.forEach(({ item, tecnico }) => {
    const fila: Celda[] = new Array(ultimaColumna).fill(null);
    const formato: (string | null)[] = new Array(ultimaColumna).fill(null);
    fila[iFecha] = hoy; formato[iFecha] = "dd/mm/yyyy";
    fila[iModelo] = item.modelo.toUpperCase();
    fila[iImei] = imeiCelda(item.imei); formato[iImei] = "0";
    fila[iFalla] = item.reparacion.toUpperCase();
    fila[iCategoria] = item.categoria.toUpperCase();
    fila[iTecnico] = tecnico.toUpperCase();
    valores.push(fila);
    formatos.push(formato);
  });

  await escribirFilasNuevas(libro, HOJA_REPARADOS, ultimaFila + 1, ultimaColumna, valores, formatos);
}

async function reparaciones(desde: string, hasta: string) {
  if (await migradas(HOJA_REPARADOS)) {
    sincronizarEnSegundoPlano();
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
  const permitidas = [...HOJAS_EQUIPOS, ...HOJAS_EQUIPOS_ANUALES];
  const nombres = hojasPedidas
    ? hojasPedidas.split(",").map((h) => h.trim().toUpperCase()).filter((h) => permitidas.includes(h))
    : HOJAS_EQUIPOS;
  if (!nombres.length) throw new Error(`Pestaña no permitida: "${hojasPedidas}".`);

  // Hojas ya migradas: de la base de datos. La "versión" es la de los
  // datos de la base (cambia cuando la sincronización copia algo nuevo).
  const estado = await migradas(...nombres);
  if (estado) {
    sincronizarEnSegundoPlano();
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

  return conSesion(async (libro) => {
    // En paralelo: la tabla de DEVOLUCIONES y, si hace falta, los modelos de 2026.
    const lectura = adelantar(() => leerTabla(libro, HOJA_DEVOLUCIONES));
    const sinModelo = items.filter((o: { modelo: string }) => !o.modelo);
    if (sinModelo.length) {
      try {
        const { valores, filaPorImei } = await leerTallerPorImei(libro, ["MODELO"], ["MODELO"]);
        for (const o of sinModelo) {
          const r = filaPorImei.get(o.imei);
          if (r !== undefined) o.modelo = texto(valores["MODELO"][r]).toUpperCase();
        }
      } catch (err) {
        console.warn("No se pudo buscar el modelo en 2026:", (err as Error).message);
      }
    }

    const hoy = Math.floor(ahoraSerial());
    await agregarATabla(libro, HOJA_DEVOLUCIONES, items.length, (fila, col, _filaExcel, i) => {
      const o = items[i];
      fila[col("FECHA")] = hoy;
      fila[col("MODELO")] = o.modelo;
      fila[col("IMEI")] = imeiCelda(o.imei);
      fila[col("OBSERVACION", "OBERVACION", "OBSERVACIONES")] = o.observacion;
    }, { FECHA: "d/m/yyyy", IMEI: "0" }, lectura);

    return {
      ok: true,
      registrados: items.map((o: { imei: string }) => o.imei),
      sinModelo: items.filter((o: { modelo: string }) => !o.modelo).map((o: { imei: string }) => o.imei),
    };
  });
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
  if (enBD.length) sincronizarEnSegundoPlano();
  const porHoja = await Promise.all(fuentes.map(async ([hoja, convertir]) => {
    try {
      // Hoja ya migrada: se pide a la base de datos solo lo de este IMEI.
      if (enBD.includes(hoja)) {
        const movimientos: Movimiento[] = [];
        for (const celdas of await filasPorImeiDesdeBD(hoja, imeis)) {
          const dato = lectorCeldas(celdas);
          movimientos.push(...convertir(dato, (...nombres) => serialAFecha(dato(...nombres)) || ""));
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
// Cada fila de la tabla es una fila del Excel (hoja + número de fila).
// Mientras el Excel se siga llenando a mano, el Excel manda:
// sincronizarExcel copia aquí lo que cambió. El dashboard lee de aquí
// cada hoja ya migrada (las que tienen encabezados guardados en
// sync_estado.columnas); las que no, siguen leyéndose del Excel.
const CORREO_ADMIN = "s.bazalarez@catapu.com";
// Pueden usar la edición manual de emergencia en Equipos (editarCelda).
// Mantener igual que CORREOS_EDICION en auth.js.
const CORREOS_EDICION = [CORREO_ADMIN, "v.chappa@catapu.com", "f.loayza@catapu.com"];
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

// Hasta `limite` tareas a la vez.
async function enTandas<T>(tareas: (() => Promise<T>)[], limite = 4) {
  const resultados: T[] = [];
  let siguiente = 0;
  await Promise.all(new Array(Math.min(limite, tareas.length)).fill(0).map(async () => {
    while (siguiente < tareas.length) {
      const i = siguiente++;
      resultados[i] = await tareas[i]();
    }
  }));
  return resultados;
}

// Copia del Excel a la base de datos solo las filas que cambiaron y borra
// las que ya no están. `hojas`: cuáles (null = todas las ya migradas). La
// carga inicial va de a una hoja (para no pasarse del tiempo de CPU).
async function sincronizarExcel(hojas: string[] | null = null, { forzar = false } = {}) {
  const inicio = Date.now();
  const libro = await rutaLibro();
  const [item, filasEstado] = await Promise.all([
    graph(`${libro.replace(/\/workbook$/, "")}?$select=eTag`),
    bd("sync_estado?clave=eq.anuales&select=*"),
  ]);
  const anterior = filasEstado?.[0] || null;
  const yaMigradas = hojasMigradas(anterior);
  const objetivo = hojas ?? yaMigradas;
  const etag = String(item.eTag || "");
  // Solo se da por copiada esta versión del Excel si se revisaron todas las migradas.
  const completa = yaMigradas.every((h) => objetivo.includes(h));
  if (!forzar && completa && anterior?.etag && anterior.etag === etag) {
    return { ok: true, sinCambios: true, ms: Date.now() - inicio };
  }

  const columnas = { ...(anterior?.columnas || {}) };
  const resumen: Record<string, { filas: number; copiadas: number; borradas: number }> = {};
  const lecturas = await Promise.all(objetivo.map((h) => leerHojaParaBD(libro, h)));
  for (let k = 0; k < objetivo.length; k++) {
    const hoja = objetivo[k];
    const { tabla } = HOJAS_BD[hoja];
    const { cabecera, registros } = lecturas[k];
    columnas[hoja] = cabecera;
    const hashes: Record<string, string> =
      (await bd("rpc/hashes_hoja", { method: "POST", body: { p_tabla: tabla, p_hoja: hoja } })) || {};
    const cambiadas = registros.filter((r) => hashes[String(r.fila)] !== r.hash);
    const presentes = new Set(registros.map((r) => String(r.fila)));
    const sobran = Object.keys(hashes).filter((f) => !presentes.has(f));

    const tandas = [];
    for (let i = 0; i < cambiadas.length; i += 500) {
      const tanda = cambiadas.slice(i, i + 500);
      tandas.push(() => bd(`${tabla}?on_conflict=hoja,fila`, { method: "POST", body: tanda, prefer: "resolution=merge-duplicates,return=minimal" }));
    }
    for (let i = 0; i < sobran.length; i += 300) {
      const tanda = sobran.slice(i, i + 300);
      tandas.push(() => bd(`${tabla}?hoja=eq.${encodeURIComponent(hoja)}&fila=in.(${tanda.join(",")})`, { method: "DELETE" }));
    }
    await enTandas(tandas);
    resumen[hoja] = { filas: registros.length, copiadas: cambiadas.length, borradas: sobran.length };
  }

  const huboCambios = Object.values(resumen).some((r) => r.copiadas || r.borradas);
  await bd("sync_estado?on_conflict=clave", {
    method: "POST",
    prefer: "resolution=merge-duplicates,return=minimal",
    body: {
      clave: "anuales",
      etag: completa ? etag : null,
      columnas,
      version: huboCambios || !anterior ? Date.now() : anterior.version,
      revisado: new Date().toISOString(),
      sincronizado: new Date().toISOString(),
      bloqueado_hasta: null,
    },
  });
  return { ok: true, hojas: resumen, ms: Date.now() - inicio };
}

// Al leer del dashboard: si nadie revisó el Excel en el último minuto, se
// revisa "por detrás" (la respuesta no espera). Solo una a la vez, y no
// justo después de que el dashboard escribió (ver reflejarEnBD).
function sincronizarEnSegundoPlano() {
  if (!SUPABASE_URL || !SUPABASE_SERVICE_KEY) return;
  const tarea = (async () => {
    const ahora = new Date().toISOString();
    const haceUnMinuto = new Date(Date.now() - 60_000).toISOString();
    const tomado = await bd(
      `sync_estado?clave=eq.anuales&sincronizado=not.is.null&revisado=lt.${encodeURIComponent(haceUnMinuto)}` +
        `&or=(bloqueado_hasta.is.null,bloqueado_hasta.lt.${encodeURIComponent(ahora)})`,
      {
        method: "PATCH",
        prefer: "return=representation",
        body: { revisado: ahora, bloqueado_hasta: new Date(Date.now() + 180_000).toISOString() },
      },
    );
    if (!tomado?.length) return;
    try {
      await sincronizarExcel();
    } finally {
      await bd("sync_estado?clave=eq.anuales", { method: "PATCH", body: { bloqueado_hasta: null } }).catch(() => {});
    }
  })().catch((err) => console.warn("Sincronización Excel -> BD:", (err as Error).message));
  (globalThis as any).EdgeRuntime?.waitUntil?.(tarea);
}

// Lo que el dashboard escribe en el Excel se refleja en la tabla al toque
// (cambios: fila de Excel -> valores desde la columna colMin+1; null = no
// tocar; las fórmulas no se copian, llegan con la próxima sincronización).
// El hash queda vacío para que la próxima sincronización vuelva a copiar
// la fila tal cual quedó en el Excel. Esa sincronización se aguanta 45 s:
// justo después de escribir, Excel a veces devuelve todavía lo anterior.
async function reflejarEnBD(hoja: string, cambios: Map<number, Celda[]>, colMin: number) {
  const config = HOJAS_BD[hoja];
  if (!config || !cambios.size) return;
  const estado = await migradas(hoja);
  const cabecera: string[] | undefined = estado?.columnas?.[hoja];
  if (!cabecera) return;
  const filas = [...cambios.keys()];
  const actuales: { fila: number; celdas: Record<string, Celda> }[] =
    (await bd(`${config.tabla}?hoja=eq.${encodeURIComponent(hoja)}&fila=in.(${filas.join(",")})&select=fila,celdas`)) || [];
  const porFila = new Map(actuales.map((a) => [a.fila, a.celdas]));
  const registros = [];
  for (const fila of filas) {
    const celdas = porFila.get(fila) || {};
    const valores: Celda[] = cabecera.map((n) => (n ? celdas[n] ?? null : null));
    (cambios.get(fila) || []).forEach((v, j) => {
      if (v === null || (typeof v === "string" && v.startsWith("="))) return;
      valores[colMin + j] = v;
    });
    const registro = filaABD(hoja, fila, cabecera, valores);
    if (registro) registros.push({ ...registro, hash: "" });
  }
  if (registros.length) {
    await bd(`${config.tabla}?on_conflict=hoja,fila`, { method: "POST", body: registros, prefer: "resolution=merge-duplicates,return=minimal" });
  }
  await bd("sync_estado?clave=eq.anuales", {
    method: "PATCH",
    body: { version: Date.now(), etag: null, bloqueado_hasta: new Date(Date.now() + 45_000).toISOString() },
  });
}

function avisarFalloReflejo(err: unknown) {
  console.warn("No se reflejó en la base de datos:", (err as Error)?.message || err);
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
  const todas = await celdasDeHoja(hoja);
  // Fila del Excel de cada una (para la edición manual de emergencia).
  const filasExcel = todas.map((celdas) => Number(celdas.__fila) || 0);
  const filas = todas.map((celdas) =>
    columnas.map((c, i) => {
      const v = c ? celdas[c] ?? null : null;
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

// ---- Edición manual de una celda (emergencia, cuentas de CORREOS_EDICION) ----
// Escribe en el Excel (que sigue mandando) y en la base de datos. Antes
// confirma que esa fila del Excel siga siendo del mismo equipo (mismo
// IMEI): si alguien insertó o borró filas, la fila ya no es la misma.
const COLUMNAS_NO_EDITABLES = ["DIAS", "DIAS EN PIEZAS"]; // fórmulas

async function editarCelda(c: any) {
  const hoja = String(c.hoja || "");
  const fila = Number(c.fila);
  const columna = String(c.columna || "");
  const valorTexto = String(c.valor ?? "").trim();
  const imeiOriginal = String(c.imeiOriginal ?? "").replace(/\D/g, "");
  if (!HOJAS_BD[hoja]) throw new Error(`Hoja desconocida: "${hoja}".`);
  if (!Number.isInteger(fila) || fila < 2) throw new Error("Fila inválida.");
  const estado = await migradas(hoja);
  if (!estado) throw new Error(`La hoja "${hoja}" todavía no está en la base de datos.`);
  const cabecera: string[] = estado.columnas[hoja];
  const iCol = cabecera.findIndex((n) => n === columna);
  if (iCol === -1) throw new Error(`No existe la columna "${columna}" en "${hoja}".`);
  const nombre = normalizarEncabezado(columna);
  if (COLUMNAS_NO_EDITABLES.includes(nombre)) throw new Error(`"${columna}" es una fórmula: no se edita a mano.`);
  const iImei = cabecera.findIndex((n) => normalizarEncabezado(n) === "IMEI");

  // Valor y formato según la columna.
  let valor: Celda = valorTexto;
  let formato: string | null = null;
  const tipo = HOJAS_BD[hoja].campos[nombre]?.[1];
  if (valorTexto === "") valor = "";
  else if (nombre.startsWith("FECHA") || tipo === "fecha") {
    const m = valorTexto.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!m) throw new Error("La fecha debe ser dd/mm/aaaa.");
    const ms = Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    const d = new Date(ms);
    if (d.getUTCDate() !== Number(m[1]) || d.getUTCMonth() !== Number(m[2]) - 1) throw new Error("Esa fecha no existe.");
    valor = Math.round((ms - EPOCA_EXCEL) / 86400000);
    formato = "dd/mm/yyyy";
  } else if (tipo === "hora") {
    const m = valorTexto.match(/^(\d{1,2}):(\d{2})$/);
    if (!m || Number(m[1]) > 23 || Number(m[2]) > 59) throw new Error("La hora debe ser HH:MM.");
    valor = (Number(m[1]) * 60 + Number(m[2])) / 1440;
    formato = "hh:mm";
  } else if (nombre === "% BATERIA") {
    const n = Number(valorTexto.replace("%", "").replace(",", "."));
    if (isNaN(n)) throw new Error("% BATERIA debe ser un número (ej. 84 u 84%).");
    valor = n > 1 ? n / 100 : n;
    formato = "0%";
  } else if (nombre === "IMEI" || nombre === "IMEI 2") {
    valor = imeiCelda(valorTexto.replace(/\s+/g, ""));
    formato = "0";
  } else if (/^\d{1,9}$/.test(valorTexto)) {
    valor = Number(valorTexto); // ciclos, capacidad, N°…
  } else {
    valor = valorTexto.toUpperCase();
  }

  return conSesion(async (libro) => {
    // ¿Sigue siendo el mismo equipo?
    if (iImei !== -1) {
      const actual = await leerRango(libro, hoja, `${letraColumna(iImei + 1)}${fila}`);
      const imeiExcel = texto(actual?.[0]?.[0]).replace(/\D/g, "");
      if (imeiExcel !== imeiOriginal) {
        throw new Error(`La fila ${fila} del Excel ya no es ese equipo (tiene IMEI "${imeiExcel || "vacío"}"). Presiona Actualizar y vuelve a intentar.`);
      }
    }
    const direccion = `${letraColumna(iCol + 1)}${fila}`;
    await escribirRango(libro, hoja, direccion, [[valor]], [[formato]]);
    await reflejarEnBD(hoja, new Map([[fila, [valor]]]), iCol).catch(avisarFalloReflejo);
    return { ok: true, hoja, fila, columna };
  });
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
