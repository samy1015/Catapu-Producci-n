// ============================================================
// 1. CONFIGURACIÓN
// ============================================================
// Producción y Reparación leen PRODUCCION.xlsx (Microsoft 365) vía la
// Edge Function de Supabase: ver llamarExcel más abajo.


// Aquí guardamos en memoria todos los registros que trae la hoja,
// sin filtrar. Cada vez que el usuario cambia un filtro, partimos
// de este arreglo y lo volvemos a filtrar — nunca volvemos a pedirle
// los datos a menos que el usuario le dé "Actualizar".
let registrosOriginales = [];
let registrosEntregas = []; // pestaña "EQUI. POR TEC." (ver cargarEntregas)
let mapaImeiTaller = new Map(); // IMEI -> {modelo, capacidad, color, grado, lote} (de las pestañas "2025"/"2026"), para enriquecer "Equipos por técnico"
// "abierto" (por defecto, al entrar): solo ABIERTO, ignorando el rango
// de fechas. "mostrar": todo (abierto + cerrado), respetando el rango.
let modoEntregas = "abierto";
// Escaneo de IMEI ("Registrar equipos"): dos columnas independientes,
// Asignar ("abrir") y Cerrar ("cerrar"), cada una con su lista (ver
// `escaneos`, más abajo), que se confirma con su "Aceptar" (aceptarEscaneo).
// Cada ítem es { imei, mensaje, destino, reparacion, categoria, … }; todo
// menos "imei" solo se usa al cerrar, con valores propios por cada IMEI.
const MIN_DIGITOS_IMEI_ESCANEO = 6;
let cargando = false;
let esPrimeraCarga = true; // solo queremos fijar "último día" al abrir la página, no cada Actualizar

// ============================================================
// 2. REFERENCIAS A ELEMENTOS DEL DOM
// ============================================================
// Guardamos referencias una sola vez al cargar la página, en vez
// de buscar el elemento cada vez que lo necesitamos.
const el = {
  statusLine: document.getElementById("status-line"),
  avisoRango: document.getElementById("aviso-rango"),
  fechaDesde: document.getElementById("fecha-desde"),
  fechaHasta: document.getElementById("fecha-hasta"),
  filtroLote: document.getElementById("filtro-lote"),
  filtroLoteBoton: document.getElementById("filtro-lote-boton"),
  filtroLoteTexto: document.getElementById("filtro-lote-texto"),
  filtroLotePanel: document.getElementById("filtro-lote-panel"),
  filtroLoteBuscar: document.getElementById("filtro-lote-buscar"),
  filtroLoteTodos: document.getElementById("filtro-lote-todos"),
  filtroLoteLista: document.getElementById("filtro-lote-lista"),
  btnRefrescar: document.getElementById("btn-refrescar"),
  buscadorImei: document.getElementById("buscador-imei"),
  panelBusquedaImei: document.getElementById("panel-busqueda-imei"),
  resultadoImei: document.getElementById("resultado-imei"),

  statEncajados: document.getElementById("stat-encajados"),
  statBaterias: document.getElementById("stat-baterias"),
  statPulidos: document.getElementById("stat-pulidos"),
  rankingPulido: document.getElementById("ranking-pulido"),
  statChequeosRanking: document.getElementById("stat-chequeos-ranking"),
  barrasChequeo: document.getElementById("barras-chequeo"),
  resumenDetalleFiltros: document.getElementById("resumen-detalle-filtros"),
  modelosCantidad: document.getElementById("modelos-cantidad"),
  tituloModelos: document.getElementById("titulo-modelos"),
  resumenEncajados: document.getElementById("resumen-encajados"),
  modelosTotal: document.getElementById("modelos-total"),

  rankingBateria: document.getElementById("ranking-bateria"),
  rankingChequeo: document.getElementById("ranking-chequeo"),

  tablaModelos: document.querySelector("#tabla-modelos tbody"),
  tablaEntregas: document.querySelector("#tabla-entregas tbody"),
  entregasFechaDesde: document.getElementById("entregas-fecha-desde"),
  entregasFechaHasta: document.getElementById("entregas-fecha-hasta"),
  entregasBtnMostrar: document.getElementById("entregas-btn-mostrar"),
  entregasBtnAbierto: document.getElementById("entregas-btn-abierto"),
  entregasTotalAbiertos: document.getElementById("entregas-total-abiertos"),
  entregasTotalCerrados: document.getElementById("entregas-total-cerrados"),
  entregasTotalGeneral: document.getElementById("entregas-total-general"),
  filtroModelo: document.getElementById("filtro-modelo"),
  filtroModeloBoton: document.getElementById("filtro-modelo-boton"),
  filtroModeloTexto: document.getElementById("filtro-modelo-texto"),
  filtroModeloPanel: document.getElementById("filtro-modelo-panel"),
  filtroModeloBuscar: document.getElementById("filtro-modelo-buscar"),
  filtroModeloTodos: document.getElementById("filtro-modelo-todos"),
  filtroModeloLista: document.getElementById("filtro-modelo-lista"),

  escaneoTecnico: document.getElementById("escaneo-tecnico"),
  escaneoCategoria: document.getElementById("escaneo-categoria"),

  ultimaActualizacion: document.getElementById("ultima-actualizacion"),

  btnTema: document.getElementById("btn-tema"),
};

// Las dos columnas de "Registrar equipos": Asignar (abrir) y Cerrar.
// Cada una con su lista de IMEI escaneados y sus propios botones.
function columnaEscaneo(modo) {
  const id = (sufijo) => document.getElementById(`escaneo-${modo}-${sufijo}`);
  return { imeis: [], input: id("input"), lista: id("lista"), aceptar: id("aceptar"), limpiar: id("limpiar"), status: id("status") };
}
const escaneos = { abrir: columnaEscaneo("abrir"), cerrar: columnaEscaneo("cerrar") };

// ============================================================
// 2b. TEMA (claro / oscuro)
// ============================================================
// El <head> de index.html ya decidió el tema inicial (para que no
// parpadee al cargar). Esta parte solo se encarga de: alternar cuando
// el usuario hace clic, guardar su elección, y mantener el ícono del
// botón acorde al tema activo.
function aplicarTema(tema) {
  if (tema === "light") {
    document.documentElement.setAttribute("data-theme", "light");
  } else {
    document.documentElement.removeAttribute("data-theme");
  }
  try {
    localStorage.setItem("catapu-tema", tema);
  } catch (error) {
    // Sin localStorage, el tema simplemente no se recuerda entre visitas.
  }
  actualizarBotonTema(tema);
}

function actualizarBotonTema(tema) {
  if (!el.btnTema) return;
  const esClaro = tema === "light";
  el.btnTema.querySelector(".theme-toggle-icon").textContent = esClaro ? "☀" : "☾";
  el.btnTema.title = esClaro ? "Cambiar a modo oscuro" : "Cambiar a modo claro";
  el.btnTema.setAttribute("aria-label", el.btnTema.title);
}

function temaActual() {
  return document.documentElement.getAttribute("data-theme") === "light" ? "light" : "dark";
}

actualizarBotonTema(temaActual()); // sincroniza el ícono con lo que el <head> ya decidió

// ============================================================
// 3. CARGA DE DATOS
// ============================================================
// Los Apps Script que quedan (Garantías y Correos) no agregan el
// encabezado que los navegadores exigen para leer una respuesta con
// fetch() desde otro origen (CORS). Por eso se piden con JSONP: una
// etiqueta <script>, que no tiene esa restricción. El Apps Script
// envuelve el JSON en una llamada a la función que le indiquemos.
let contadorCallbacks = 0;
const TIMEOUT_CARGA_MS = 120000; // margen amplio: la primera carga del día puede tardar

function cargarViaJSONP(url) {
  return new Promise((resolve, reject) => {
    // Contador en vez de solo Date.now() para que dos cargas nunca
    // compartan el mismo nombre de función.
    const nombreCallback = `catapuCallback_${Date.now()}_${contadorCallbacks++}`;
    const etiquetaScript = document.createElement("script");

    // Quita el callback, el <script> y el temporizador, pase lo que pase.
    const limpiar = () => {
      clearTimeout(temporizador);
      delete window[nombreCallback];
      etiquetaScript.remove();
    };

    // Si Apps Script responde con una página de error (HTML) o algo
    // que no es JS válido, onerror no siempre se dispara; el timeout
    // evita que la carga quede colgada para siempre.
    const temporizador = setTimeout(() => {
      limpiar();
      reject(new Error("El Apps Script no respondió a tiempo o no devolvió datos. Revisa que la implementación tenga acceso para 'Cualquier usuario'."));
    }, TIMEOUT_CARGA_MS);

    // Esta función será invocada por el <script> que insertamos,
    // con los datos ya listos como un objeto JavaScript real.
    window[nombreCallback] = (datos) => {
      limpiar();
      resolve(datos);
    };

    // window.claveAppsScript la deja auth.js apenas hay sesión (viene de
    // Supabase, tabla "config_privada"): los Apps Script la exigen en
    // su doGet antes de responder nada, así que se agrega sola acá para
    // no tener que tocar cada llamada por separado.
    const separador = url.includes("?") ? "&" : "?";
    const clave = window.claveAppsScript ? `&clave=${encodeURIComponent(window.claveAppsScript)}` : "";
    etiquetaScript.src = `${url}${separador}callback=${nombreCallback}${clave}`;
    etiquetaScript.onerror = () => {
      limpiar();
      reject(new Error("No se pudo contactar al Apps Script (revisa la URL o que esté implementado como 'Cualquier usuario')."));
    };

    document.body.appendChild(etiquetaScript);
  });
}

// Producción y Reparación ya no van por Apps Script: leen y escriben
// PRODUCCION.xlsx (OneDrive de Microsoft 365) a través de la Edge
// Function "produccion" de Supabase (supabase/functions/produccion).
// Solo responde con la sesión del usuario logueado.
// `parametros`: objeto para la URL (GET); `cuerpo`: si viene, va por POST.
const URL_FUNCION_PRODUCCION = `${SUPABASE_URL}/functions/v1/produccion`;

async function llamarExcel(parametros = {}, cuerpo = null) {
  const { data } = await supabaseCliente.auth.getSession();
  const token = data.session && data.session.access_token;
  if (!token) throw new Error("La sesión expiró. Vuelve a iniciar sesión.");

  const consulta = new URLSearchParams(parametros).toString();
  const control = new AbortController();
  const temporizador = setTimeout(() => control.abort(), TIMEOUT_CARGA_MS);
  try {
    const respuesta = await fetch(consulta ? `${URL_FUNCION_PRODUCCION}?${consulta}` : URL_FUNCION_PRODUCCION, {
      method: cuerpo ? "POST" : "GET",
      headers: {
        Authorization: `Bearer ${token}`,
        apikey: SUPABASE_ANON_KEY,
        ...(cuerpo ? { "Content-Type": "application/json" } : {}),
      },
      body: cuerpo ? JSON.stringify(cuerpo) : undefined,
      signal: control.signal,
    });
    const datos = await respuesta.json().catch(() => null);
    if (!datos) throw new Error(`Respuesta inválida del servidor (${respuesta.status}).`);
    if (datos.error) throw new Error(datos.error);
    if (!respuesta.ok) throw new Error(datos.message || datos.msg || `Error ${respuesta.status}`);
    return datos;
  } catch (error) {
    if (error.name === "AbortError") throw new Error("El servidor no respondió a tiempo.");
    throw error;
  } finally {
    clearTimeout(temporizador);
  }
}

// Pestañas "2025" y "2026" de PRODUCCION.xlsx. Siempre trae lo último del Excel.
// silencioso (en vivo): si falla, se deja lo que había en pantalla.
let datosPendiente = false;
async function cargarDatos({ silencioso = false } = {}) {
  // Si ya hay una carga en curso, se hace otra al terminar (con lo último).
  if (cargando) {
    datosPendiente = true;
    return;
  }
  cargando = true;
  if (!silencioso) el.btnRefrescar.classList.add("is-loading");
  // La línea de estado solo aparece si hay un error (mientras carga,
  // el ícono del botón "Actualizar" ya gira).
  el.statusLine.hidden = true;

  try {
    const inicio = performance.now();
    const datos = await llamarExcel();
    if (!datos || !Array.isArray(datos.columnas) || !Array.isArray(datos.filas)) {
      throw new Error("Formato inesperado: despliega la última versión de supabase/functions/produccion.");
    }
    console.info(
      `Producción: ${datos.filas.length} filas en ${Math.round(performance.now() - inicio)} ms ` +
      `(la función tardó ${JSON.stringify(datos.ms)} ms)`
    );

    registrosOriginales = datos.filas.map((fila) => normalizarRegistro(filaAObjeto(datos.columnas, fila)));
    mapaImeiTaller = construirMapaImei(registrosOriginales);
    renderizarEntregasFiltradas(); // por si "Equipos por técnico" cargó antes

    poblarSelectorDeLotes(registrosOriginales);
    mostrarRangoDeFechasDisponible(registrosOriginales);

    const ahora = new Date();
    el.ultimaActualizacion.textContent =
      "Última actualización: " + ahora.toLocaleString("es-PE");

    aplicarFiltrosYRenderizar();
  } catch (error) {
    console.error(error);
    if (!silencioso || registrosOriginales.length === 0) {
      el.statusLine.textContent =
        "No se pudieron cargar los datos. (" +
        error.message + ")";
      el.statusLine.hidden = false;
    }
  } finally {
    cargando = false;
    el.btnRefrescar.classList.remove("is-loading");
    if (datosPendiente) {
      datosPendiente = false;
      cargarDatos({ silencioso: true });
    }
  }
}

// Pestaña APARTE ("EQUI. POR TEC."), independiente de "2025"/"2026": se
// carga y se avisa de errores por su cuenta, para que un problema acá
// no tumbe el resto del panel (mismo criterio que otras secciones
// secundarias del dashboard).
// silencioso: si falla (ej. un corte de internet durante el refresco
// automático), se deja la tabla como estaba en vez de mostrar el error.
let cargandoEntregas = false;
let entregasPendiente = false;

async function cargarEntregas({ silencioso = false } = {}) {
  // Sin permiso para "Equipos por técnico" no se pide (la función lo negaría).
  if (window.puede && !window.puede("produccion.equipos")) return;
  // Si ya hay una carga en curso, se hace otra al terminar (con lo último).
  if (cargandoEntregas) {
    entregasPendiente = true;
    return;
  }
  cargandoEntregas = true;
  try {
    const datos = await llamarExcel({ entregas: "1" });
    if (!datos || !Array.isArray(datos.columnas) || !Array.isArray(datos.filas)) {
      throw new Error("Formato inesperado: despliega la última versión de supabase/functions/produccion.");
    }
    registrosEntregas = datos.filas.map((fila) => normalizarEntrega(filaAObjeto(datos.columnas, fila)));
    mostrarUltimaFechaEntregas(registrosEntregas);
    renderizarEntregasFiltradas();
    // "Equipos encajados" también usa esta pestaña (ver encajadosEnRango).
    if (registrosOriginales.length) aplicarFiltrosYRenderizar();
  } catch (error) {
    console.error("No se pudieron cargar los equipos por técnico:", error);
    if (!silencioso || registrosEntregas.length === 0) {
      el.tablaEntregas.innerHTML =
        `<tr><td colspan="4" class="ranking-empty">No se pudo cargar (${escaparHtml(error.message)}).</td></tr>`;
    }
  } finally {
    cargandoEntregas = false;
    if (entregasPendiente) {
      entregasPendiente = false;
      cargarEntregas({ silencioso: true });
    }
  }
}

// ------------------------------------------------------------
// TODO EN VIVO (Producción, Reparación y Equipos)
// ------------------------------------------------------------
// 1) Al instante: cada vez que la función "produccion" guarda algo en
//    la base de datos, avisa por Supabase Realtime (canal "catapu-bd")
//    qué hoja cambió. Cada vista registra con alCambiarBD qué recargar.
// 2) Respaldo: cada SEGUNDOS_REVISION_EN_VIVO (con la pestaña del
//    navegador a la vista) se pregunta la versión de los datos; si
//    cambió y no llegó el aviso, se recarga igual.
// Con la pestaña del navegador oculta, los avisos se juntan y se
// aplican al volver.
// Además, quien abre/cierra equipos avisa a las demás pantallas con lo
// escaneado (canal "catapu-entregas") para pintarlo antes de releer.
const CANAL_EN_VIVO = "catapu-bd";
const SEGUNDOS_REVISION_EN_VIVO = 20;
const oyentesEnVivo = [];
let versionConocida = 0;
let hojasPorAvisar = new Set();
let todasPorAvisar = false;
let temporizadorEnVivo = null;
let canalEntregas = null;
let canalEnVivo = null;

// fn(hojas): hojas = Set con los nombres que cambiaron, o null (no se sabe: todas).
function alCambiarBD(fn) {
  oyentesEnVivo.push(fn);
}

// ¿Cambió alguna de estas hojas?
function cambioEn(hojas, ...nombres) {
  return !hojas || nombres.some((n) => hojas.has(n));
}

function anotarCambioBD(version, hojas) {
  version = Number(version) || 0;
  if (version && version <= versionConocida) return; // ya aplicado
  if (version) versionConocida = version;
  if (Array.isArray(hojas) && hojas.length) hojas.forEach((h) => hojasPorAvisar.add(h));
  else todasPorAvisar = true;
  // Un cierre guarda varias hojas seguidas: se espera un momento y se recarga una vez.
  clearTimeout(temporizadorEnVivo);
  temporizadorEnVivo = setTimeout(avisarOyentesEnVivo, 1200);
}

function avisarOyentesEnVivo() {
  if (document.hidden) return; // se aplica al volver a la pestaña
  if (!todasPorAvisar && hojasPorAvisar.size === 0) return;
  const hojas = todasPorAvisar ? null : new Set(hojasPorAvisar);
  hojasPorAvisar = new Set();
  todasPorAvisar = false;
  oyentesEnVivo.forEach((fn) => {
    try {
      fn(hojas);
    } catch (error) {
      console.warn("En vivo:", error);
    }
  });
}

let revisandoVersion = false;
async function revisarVersionBD() {
  if (revisandoVersion || document.hidden) return;
  revisandoVersion = true;
  try {
    const datos = await llamarExcel(versionConocida ? { accion: "version", desde: versionConocida } : { accion: "version" });
    const version = Number(datos.version) || 0;
    if (!versionConocida) versionConocida = version; // primera vez: solo se toma la referencia
    else if (version > versionConocida) anotarCambioBD(version, datos.hojas);
  } catch (error) {
    console.warn("No se pudo revisar si hubo cambios:", error.message);
  } finally {
    revisandoVersion = false;
  }
}

function iniciarEnVivo() {
  if (canalEnVivo) return;
  canalEnVivo = supabaseCliente
    .channel(CANAL_EN_VIVO)
    .on("broadcast", { event: "cambio" }, ({ payload }) => anotarCambioBD(payload?.version, payload?.hojas))
    .subscribe();

  canalEntregas = supabaseCliente
    .channel("catapu-entregas")
    .on("broadcast", { event: "cambio" }, ({ payload }) => {
      try {
        if (payload?.cuerpo && payload?.datos) aplicarEscaneoLocal(payload.cuerpo, payload.datos);
      } catch (error) {
        console.warn("Cambio en vivo no aplicado:", error);
      }
    })
    .subscribe();

  revisarVersionBD();
  setInterval(revisarVersionBD, SEGUNDOS_REVISION_EN_VIVO * 1000);
  document.addEventListener("visibilitychange", () => {
    if (document.hidden) return;
    avisarOyentesEnVivo(); // lo que llegó mientras estaba oculta
    revisarVersionBD();
  });
}

// Producción: el resumen (2025/2026) y "Equipos por técnico".
alCambiarBD((hojas) => {
  if (cambioEn(hojas, "2025", "2026")) cargarDatos({ silencioso: true });
  if (cambioEn(hojas, "EQUI. POR TEC.")) cargarEntregas({ silencioso: true });
});

function avisarCambioEntregas(cuerpo, datos) {
  if (!canalEntregas) return;
  canalEntregas
    .send({ type: "broadcast", event: "cambio", payload: { cuerpo, datos } })
    .catch((error) => console.warn("No se pudo avisar el cambio en vivo:", error));
}

function normalizarEntrega(fila) {
  return {
    fecha: fila["FECHA"] || "",
    hora: fila["HORA"] || "",
    imei: String(fila["IMEI"] || "").trim(),
    tecnico: normalizarNombre(fila["TECNICO"]),
    estado: String(fila["ESTADO"] || "").trim().toUpperCase(),
    // Cuándo el técnico entregó el equipo (columnas "FECHA C."/"HORA
    // C." bajo el grupo "CERRADO") — vacío mientras sigue ABIERTO.
    fechaEntrega: fila["FECHA C."] || "",
    horaEntrega: fila["HORA C."] || "",
    destino: normalizarDestino(fila["DESTINO"]),
  };
}

// "Encaje" / "ENCAJE" / "encaje " -> "ENCAJE" (sin tildes, para comparar).
function normalizarDestino(valor) {
  return String(valor || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toUpperCase();
}

// El script envía las filas como listas cortas (sin repetir el nombre
// de cada columna en cada fila) para que la respuesta pese poco.
function filaAObjeto(columnas, fila) {
  const objeto = {};
  columnas.forEach((nombre, i) => (objeto[nombre] = fila[i]));
  return objeto;
}

// Convierte cada fila en un objeto con nombres de campo consistentes.
// Hacemos esto UNA vez al cargar, para no repetir esta lógica cada vez
// que filtramos o dibujamos la tabla. Las fechas ya vienen del script
// como texto "AAAA-MM-DD" (o "" si la celda está vacía).
function normalizarRegistro(fila) {
  return {
    // Estas tres son las que de verdad importan para filtrar por rango:
    // cada actividad del taller quedó registrada en su propia columna.
    fechaPulido: fila["FECHA DE PULIDO"] || "",
    fechaBateria: fila["FECHA CAMBIO BATERIA"] || "",
    fechaChequeo: fila["FECHA DE CHEQUEO"] || "",
    modelo: fila["MODELO"] || "",
    capacidad: fila["CAPACIDAD"] || "",
    color: normalizarNombre(fila["COLOR"]) || "SIN COLOR",
    grado: (fila["GRADO"] || "").trim(),
    pulidor: normalizarNombre(fila["PULIDOR"]),
    tecnicoBateria: normalizarNombre(fila["BATERIA"]),
    tecnicoChequeo: normalizarNombre(fila["CHEQUEO"]),
    lote: (fila["LOTE"] || "Sin lote").trim() || "Sin lote",
    // Para cruzar con "Equipos por técnico" (misma hoja de donde ya
    // viene IMEI para Garantías, ver arriba).
    imei: String(fila["IMEI"] || "").trim(),
  };
}

// Unifica "Juan", "JUAN" y "juan  perez " para que un mismo técnico
// no aparezca repetido en el ranking.
function normalizarNombre(valor) {
  return String(valor || "").trim().replace(/\s+/g, " ").toUpperCase();
}

// IMEI -> {modelo, capacidad, color, grado, lote}, para que "Equipos por
// técnico" y "Equipos encajados" (pestaña EQUI. POR TEC., que solo trae
// IMEI/técnico/estado) puedan mostrar el modelo/color/etc. que sí vive
// en las pestañas "2025"/"2026".
function construirMapaImei(registros) {
  const mapa = new Map();
  registros.forEach((r) => {
    if (r.imei) mapa.set(r.imei, { modelo: r.modelo, capacidad: r.capacidad, color: r.color, grado: r.grado, lote: r.lote });
  });
  return mapa;
}

// Limita los selectores de fecha al rango que existe realmente en los
// datos cargados, para que no se elijan fechas sin ningún registro.
function mostrarRangoDeFechasDisponible(registros) {
  const fechasValidas = registros
    .flatMap((r) => [r.fechaPulido, r.fechaBateria, r.fechaChequeo])
    .filter(Boolean)
    .sort(); // "AAAA-MM-DD" ordena bien como texto

  if (fechasValidas.length === 0) return;

  const minClave = fechasValidas[0];
  const maxClave = fechasValidas[fechasValidas.length - 1];

  // Hasta hoy como mínimo: se puede elegir el día de hoy aunque todavía
  // no tenga datos (el panel simplemente sale en cero).
  const ahora = new Date();
  const claveDeHoy = [
    ahora.getFullYear(),
    String(ahora.getMonth() + 1).padStart(2, "0"),
    String(ahora.getDate()).padStart(2, "0"),
  ].join("-");
  const tope = maxClave > claveDeHoy ? maxClave : claveDeHoy;
  el.fechaDesde.min = minClave;
  el.fechaDesde.max = tope;
  el.fechaHasta.min = minClave;
  el.fechaHasta.max = tope;

  // Al abrir la página por primera vez, mostramos solo el último día
  // con actividad (no todo el historial). Si el usuario ya eligió
  // sus propias fechas y le da "Actualizar", no se las pisamos.
  // Ignoramos fechas futuras (típicamente errores de digitación en la
  // hoja) para no abrir el panel en un día vacío.
  if (esPrimeraCarga) {
    const hoy = new Date();
    const claveHoy = [
      hoy.getFullYear(),
      String(hoy.getMonth() + 1).padStart(2, "0"),
      String(hoy.getDate()).padStart(2, "0"),
    ].join("-");
    const clavesPasadas = fechasValidas.filter((c) => c <= claveHoy);
    const claveInicial = clavesPasadas.length ? clavesPasadas[clavesPasadas.length - 1] : maxClave;
    el.fechaDesde.value = claveInicial;
    el.fechaHasta.value = claveInicial;
    esPrimeraCarga = false;
  }
}

// "ABRIL 2026A" -> [4, 2026, "A"], para poder ordenar los lotes en
// orden calendario (no alfabético: "ABRIL" quedaría antes que "ENERO").
const ORDEN_MESES = {
  ENERO: 1, FEBRERO: 2, MARZO: 3, ABRIL: 4, MAYO: 5, JUNIO: 6,
  JULIO: 7, AGOSTO: 8, SETIEMBRE: 9, SEPTIEMBRE: 9, OCTUBRE: 10,
  NOVIEMBRE: 11, DICIEMBRE: 12,
};

function claveOrdenLote(lote) {
  const m = lote.match(/^([A-ZÁÉÍÓÚÑ]+)\s+(\d{4})([A-Z]*)$/i);
  if (!m) return [Infinity, Infinity, lote]; // "Sin lote" u otro formato: al final
  const [, mes, anio, sufijo] = m;
  const numeroMes = ORDEN_MESES[mes.toUpperCase()] || Infinity;
  return [Number(anio), numeroMes, sufijo];
}

function compararLotes(a, b) {
  const [anioA, mesA, sufijoA] = claveOrdenLote(a);
  const [anioB, mesB, sufijoB] = claveOrdenLote(b);
  if (anioA !== anioB) return anioA - anioB;
  if (mesA !== mesB) return mesA - mesB;
  return sufijoA < sufijoB ? -1 : sufijoA > sufijoB ? 1 : 0;
}

// Lotes marcados en el filtro (selección múltiple). Vacío = todos.
const lotesSeleccionados = new Set();

function poblarSelectorDeLotes(registros) {
  const lotes = [...new Set(registros.map((r) => r.lote))].sort(compararLotes);

  // Los lotes que estaban marcados y siguen existiendo se mantienen.
  [...lotesSeleccionados].forEach((lote) => {
    if (!lotes.includes(lote)) lotesSeleccionados.delete(lote);
  });

  el.filtroLoteLista.innerHTML = lotes
    .map(
      (lote) => `
      <label class="multiselect-opcion" data-lote="${escaparHtml(lote)}">
        <input type="checkbox" value="${escaparHtml(lote)}" ${lotesSeleccionados.has(lote) ? "checked" : ""} />
        <span>${escaparHtml(lote)}</span>
      </label>`
    )
    .join("");
  actualizarTextoLotes();
}

function actualizarTextoLotes() {
  const elegidos = [...lotesSeleccionados];
  el.filtroLoteTexto.textContent =
    elegidos.length === 0 ? "Todos" : elegidos.length === 1 ? elegidos[0] : `${elegidos.length} lotes`;
  el.filtroLoteBoton.title = elegidos.length > 1 ? elegidos.sort(compararLotes).join(", ") : "";
  el.filtroLoteTodos.disabled = elegidos.length === 0;
}

function abrirPanelLotes(abrir) {
  el.filtroLotePanel.hidden = !abrir;
  el.filtroLoteBoton.setAttribute("aria-expanded", String(abrir));
  if (abrir) {
    el.filtroLoteBuscar.value = "";
    filtrarListaLotes("");
    el.filtroLoteBuscar.focus();
  }
}

function filtrarListaLotes(texto) {
  const buscado = texto.trim().toUpperCase();
  el.filtroLoteLista.querySelectorAll(".multiselect-opcion").forEach((opcion) => {
    opcion.hidden = buscado !== "" && !opcion.dataset.lote.toUpperCase().includes(buscado);
  });
}

// ============================================================
// 4. FILTRADO
// ============================================================
// Filtro común para todas las secciones del panel (menos el buscador
// de IMEI, que ignora todo esto a propósito — ver sección 6).
function aplicarFiltrosComunes(registros) {
  if (lotesSeleccionados.size === 0) return registros;
  return registros.filter((r) => lotesSeleccionados.has(r.lote));
}

// true si `clave` ("AAAA-MM-DD") cae dentro de [desde, hasta]. Si
// desde/hasta están vacíos, no restringe por ese lado. Si `clave` está
// vacía (esa columna no tiene fecha en esa fila), el registro se
// excluye en cuanto se pide un rango — no tiene sentido "contarlo" en
// un rango si no sabemos cuándo pasó esa actividad.
function fechaDentroDeRango(clave, desde, hasta) {
  if (!desde && !hasta) return true;
  if (!clave) return false;
  if (desde && clave < desde) return false;
  if (hasta && clave > hasta) return false;
  return true;
}

function obtenerRangosSeleccionados() {
  return {
    desde: el.fechaDesde.value || null,
    hasta: el.fechaHasta.value || null,
  };
}

// ============================================================
// 5. AGREGACIONES (convertir filas en resúmenes)
// ============================================================
function contarPorCampo(registros, campo) {
  const conteo = new Map();
  registros.forEach((r) => {
    const valor = r[campo];
    if (!valor) return;
    conteo.set(valor, (conteo.get(valor) || 0) + 1);
  });
  return [...conteo.entries()].sort((a, b) => b[1] - a[1]);
}

// Agrupa por modelo + capacidad y, dentro de cada grupo, cuenta cuántos
// equipos hubo de cada color (para el detalle desplegable).
function contarModelos(registros) {
  const grupos = new Map();
  registros.forEach((r) => {
    const clave = `${r.modelo}||${r.capacidad}`;
    if (!grupos.has(clave)) {
      grupos.set(clave, { modelo: r.modelo, capacidad: r.capacidad, cantidad: 0, colores: new Map() });
    }
    const grupo = grupos.get(clave);
    grupo.cantidad++;
    grupo.colores.set(r.color, (grupo.colores.get(r.color) || 0) + 1);
  });
  return [...grupos.values()]
    .map((g) => ({ ...g, colores: [...g.colores.entries()].sort((a, b) => b[1] - a[1]) }))
    .sort((a, b) => b.cantidad - a.cantidad);
}

// Agrupa los equipos de la pestaña "EQUI. POR TEC." por técnico,
// contando cuántos están ABIERTO (todavía en su mesa) y cuántos
// CERRADO (ya no los tiene), y guardando la lista completa para el
// detalle desplegable.
function agruparEntregasPorTecnico(registros) {
  const grupos = new Map();
  registros.forEach((r) => {
    if (!r.tecnico) return;
    if (!grupos.has(r.tecnico)) {
      grupos.set(r.tecnico, { tecnico: r.tecnico, abiertos: 0, cerrados: 0, equipos: [] });
    }
    const grupo = grupos.get(r.tecnico);
    if (r.estado === "ABIERTO") grupo.abiertos++;
    else if (r.estado === "CERRADO") grupo.cerrados++;
    // Datos del equipo (modelo/capacidad/color/grado) no viven en esta
    // pestaña — se cruzan por IMEI con lo que ya trajo "2025"/"2026".
    const datosTaller = mapaImeiTaller.get(r.imei);
    grupo.equipos.push({ ...r, ...(datosTaller || {}) });
  });
  return [...grupos.values()].sort((a, b) => (b.abiertos + b.cerrados) - (a.abiertos + a.cerrados));
}

// ============================================================
// 6. RENDERIZADO
// ============================================================
function aplicarFiltrosYRenderizar() {
  const base = aplicarFiltrosComunes(registrosOriginales);
  const { desde, hasta } = obtenerRangosSeleccionados();
  el.resumenDetalleFiltros.textContent = describirFiltros(desde, hasta, [...lotesSeleccionados]);

  if (desde && hasta && desde > hasta) {
    el.avisoRango.hidden = false;
    renderizarResumen([], [], []);
    return;
  }
  el.avisoRango.hidden = true;

  // Cada actividad se mide con su propia columna de fecha.
  const registrosBateria = base.filter(
    (r) => r.tecnicoBateria && fechaDentroDeRango(r.fechaBateria, desde, hasta)
  );
  const registrosChequeo = base.filter(
    (r) => r.tecnicoChequeo && fechaDentroDeRango(r.fechaChequeo, desde, hasta)
  );
  const registrosPulido = base.filter(
    (r) => r.pulidor && fechaDentroDeRango(r.fechaPulido, desde, hasta)
  );
  renderizarResumen(registrosBateria, encajadosEnRango(registrosChequeo, desde, hasta), registrosPulido);
}

// "Equipos encajados" junta dos fuentes, cortadas en una fecha para no
// contar nada dos veces:
//   - hasta el 24/11/2026: equipos chequeados de las pestañas 2025/2026
//     (antes no existía "EQUI. POR TEC.");
//   - desde el 25/11/2026: equipos de "EQUI. POR TEC." CERRADOS con
//     destino "Encaje", por su fecha de cierre (FECHA C.). Modelo,
//     capacidad, color y lote se cruzan por IMEI con las pestañas de años.
// Cada equipo queda como { tecnico, modelo, capacidad, color }.
const INICIO_ENCAJES_EQUI = "2026-11-25";

function encajadosEnRango(registrosChequeo, desde, hasta) {
  const deHojas = registrosChequeo
    .filter((r) => r.fechaChequeo < INICIO_ENCAJES_EQUI)
    .map((r) => ({ tecnico: r.tecnicoChequeo, modelo: r.modelo, capacidad: r.capacidad, color: r.color }));

  const deEqui = registrosEntregas
    .filter(
      (r) =>
        r.destino === "ENCAJE" &&
        r.estado === "CERRADO" &&
        r.fechaEntrega >= INICIO_ENCAJES_EQUI &&
        fechaDentroDeRango(r.fechaEntrega, desde, hasta)
    )
    .map((r) => {
      const datos = mapaImeiTaller.get(r.imei) || {};
      return {
        tecnico: r.tecnico,
        modelo: datos.modelo || "SIN MODELO",
        capacidad: datos.capacidad || "",
        color: datos.color || "SIN COLOR",
        lote: datos.lote || "Sin lote",
      };
    })
    .filter((r) => lotesSeleccionados.size === 0 || lotesSeleccionados.has(r.lote));

  return deHojas.concat(deEqui);
}

// Todo el Resumen sale de los equipos encajados (ver encajadosEnRango),
// salvo el ranking de cambios de batería.
// Clic en un técnico de "Equipos chequeados" -> la tabla de modelos
// muestra solo sus equipos ("Encajados por JACK G."). Clic en "Equipos
// encajados" (arriba a la derecha) vuelve a la lista general.
let tecnicoChequeoSeleccionado = null;
let ultimosEncajados = [];

// "Equipos chequeados" sale de la misma lista que "Equipos encajados"
// (ver encajadosEnRango): hasta el 24/11/2026 de las pestañas de años,
// desde el 25/11/2026 de los cierres con destino ENCAJE de "EQUI. POR TEC.".
// "Equipos pulidos": pestañas de años, columnas PULIDOR + FECHA DE PULIDO.
function renderizarResumen(registrosBateria, encajados, registrosPulido) {
  const porTecnicoChequeo = contarPorCampo(encajados, "tecnico");
  ultimosEncajados = encajados;
  // Si al cambiar fechas/lote el técnico elegido ya no tiene equipos, se vuelve a la lista general.
  if (tecnicoChequeoSeleccionado && !porTecnicoChequeo.some(([n]) => n === tecnicoChequeoSeleccionado)) {
    tecnicoChequeoSeleccionado = null;
  }

  el.statEncajados.textContent = encajados.length;
  el.statChequeosRanking.textContent = encajados.length;
  el.statBaterias.textContent = registrosBateria.length;
  el.statPulidos.textContent = registrosPulido.length;

  renderizarBarrasVerticales(el.barrasChequeo, porTecnicoChequeo, encajados.length);
  ultimosBateria = registrosBateria;
  renderizarRankingBateria();
  renderizarRanking(el.rankingPulido, contarPorCampo(registrosPulido, "pulidor"));
  renderizarRanking(el.rankingChequeo, porTecnicoChequeo, { seleccionable: true, seleccionado: tecnicoChequeoSeleccionado });
  renderizarModelosEncajados();
}

// "Cambios de batería": clic en un técnico -> debajo se ve a dónde se
// fueron sus equipos (Encaje / Pieza / Reparación / Muertos). El destino
// sale de "Equipos por técnico": el primer cierre de ese IMEI desde el
// día del cambio de batería. Uno abierto a la vez.
let ultimosBateria = [];
let tecnicoBateriaSeleccionado = null;
const DESTINOS_BATERIA = [
  ["ENCAJE", "Encaje", "is-encaje"],
  ["PIEZA", "Pieza", "is-pieza"],
  ["REPARACION", "Reparación", "is-reparacion"],
  ["MUERTOS", "Muertos", "is-muertos"],
];

function destinoTrasBateria(registro) {
  const cierres = registrosEntregas
    .filter((r) => r.imei === registro.imei && r.estado === "CERRADO" && r.destino && r.fechaEntrega >= registro.fechaBateria)
    .sort((a, b) => (a.fechaEntrega + a.horaEntrega).localeCompare(b.fechaEntrega + b.horaEntrega));
  if (cierres.length) return cierres[0].destino;
  if (registrosEntregas.some((r) => r.imei === registro.imei && r.estado === "ABIERTO")) return "EN PROCESO";
  return "";
}

function renderizarRankingBateria() {
  const conteo = contarPorCampo(ultimosBateria, "tecnicoBateria");
  if (tecnicoBateriaSeleccionado && !conteo.some(([n]) => n === tecnicoBateriaSeleccionado)) {
    tecnicoBateriaSeleccionado = null;
  }
  renderizarRanking(el.rankingBateria, conteo, {
    seleccionable: true,
    seleccionado: tecnicoBateriaSeleccionado,
    titulo: (nombre) => `Ver a dónde se fueron los equipos de ${nombre}`,
  });
  if (!tecnicoBateriaSeleccionado) return;

  const cuenta = new Map();
  ultimosBateria
    .filter((r) => r.tecnicoBateria === tecnicoBateriaSeleccionado)
    .forEach((r) => {
      const destino = destinoTrasBateria(r);
      cuenta.set(destino, (cuenta.get(destino) || 0) + 1);
    });
  const chip = (texto, n, clase) =>
    `<span class="bateria-destino ${clase}"><span class="bateria-destino-n">${n}</span> ${texto}</span>`;
  // Solo los destinos que tienen equipos.
  const chips = DESTINOS_BATERIA.filter(([clave]) => cuenta.get(clave)).map(([clave, texto, clase]) => chip(texto, cuenta.get(clave), clase));
  const conocidos = new Set([...DESTINOS_BATERIA.map(([c]) => c), "EN PROCESO", ""]);
  const otros = [...cuenta].filter(([d]) => !conocidos.has(d)).reduce((t, [, n]) => t + n, 0);
  if (otros) chips.push(chip("Otro destino", otros, "is-otro"));
  if (cuenta.get("EN PROCESO")) chips.push(chip("Aún con el técnico", cuenta.get("EN PROCESO"), "is-otro"));
  if (cuenta.get("")) chips.push(chip("Sin registro de cierre", cuenta.get(""), "is-otro"));

  const detalle = document.createElement("div");
  detalle.className = "bateria-destinos";
  detalle.innerHTML = chips.join("");
  const fila = [...el.rankingBateria.querySelectorAll(".ranking-row")].find((f) => f.dataset.nombre === tecnicoBateriaSeleccionado);
  if (fila) fila.after(detalle);
}

function seleccionarTecnicoBateria(nombre) {
  tecnicoBateriaSeleccionado = nombre && nombre !== tecnicoBateriaSeleccionado ? nombre : null;
  renderizarRankingBateria();
  const fila = [...el.rankingBateria.querySelectorAll(".ranking-row")].find((f) => f.dataset.nombre === tecnicoBateriaSeleccionado);
  if (fila) fila.focus();
}

function renderizarModelosEncajados() {
  const tecnico = tecnicoChequeoSeleccionado;
  const registros = tecnico
    ? ultimosEncajados.filter((r) => r.tecnico === tecnico)
    : ultimosEncajados;
  const modelos = contarModelos(registros);

  el.tituloModelos.textContent = tecnico ? `Encajados por ${tecnico}` : "Encajados por modelo";
  el.resumenEncajados.classList.toggle("is-filtrando", Boolean(tecnico));
  // Solo es "botón" (y enfocable con el teclado) mientras hay un técnico elegido.
  if (tecnico) {
    el.resumenEncajados.setAttribute("role", "button");
    el.resumenEncajados.tabIndex = 0;
  } else {
    el.resumenEncajados.removeAttribute("role");
    el.resumenEncajados.removeAttribute("tabindex");
  }
  renderizarTablaModelos(modelos);
  el.modelosCantidad.textContent = modelos.length ? `${modelos.length} modelo${modelos.length === 1 ? "" : "s"}` : "";
  el.modelosTotal.textContent = modelos.length ? `Total ${registros.length}` : "";
}

function seleccionarTecnicoChequeo(nombre) {
  // Clic otra vez en el mismo técnico = volver a la lista general.
  tecnicoChequeoSeleccionado = nombre && nombre !== tecnicoChequeoSeleccionado ? nombre : null;
  el.rankingChequeo.querySelectorAll(".ranking-row").forEach((fila) => {
    const activa = fila.dataset.nombre === tecnicoChequeoSeleccionado;
    fila.classList.toggle("is-seleccionada", activa);
    fila.setAttribute("aria-pressed", String(activa));
  });
  renderizarModelosEncajados();
}

// "17 – 25 nov · todos los lotes" (debajo de "Equipos encajados").
const MESES_CORTOS = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];

function describirFiltros(desde, hasta, lotes) {
  const textoLote =
    lotes.length === 0 ? "todos los lotes" : lotes.length === 1 ? `lote ${lotes[0]}` : `${lotes.length} lotes`;
  if (!desde && !hasta) return `todas las fechas · ${textoLote}`;

  const anioActual = new Date().getFullYear();
  const partes = (clave) => {
    const [a, m, d] = clave.split("-").map(Number);
    return { a, m, d };
  };
  const fecha = ({ a, m, d }, conMes = true) =>
    `${d}${conMes ? " " + MESES_CORTOS[m - 1] : ""}${conMes && a !== anioActual ? " " + a : ""}`;

  let rango;
  if (desde && hasta) {
    const i = partes(desde), f = partes(hasta);
    if (desde === hasta) rango = fecha(i);
    else if (i.a === f.a && i.m === f.m) rango = `${i.d} – ${fecha(f)}`;
    else rango = `${fecha(i)} – ${fecha(f)}`;
  } else {
    rango = desde ? `desde ${fecha(partes(desde))}` : `hasta ${fecha(partes(hasta))}`;
  }
  return `${rango} · ${textoLote}`;
}

// "Equipos por técnico" es una pestaña aparte ("EQUI. POR TEC.",
// con otra columna de fecha) — tiene su PROPIO filtro de
// fechas (#entregas-fecha-desde/hasta), independiente del Desde/Hasta
// general de arriba, que es solo para el Resumen.
//
// Dos modos (botones "Mostrar"/"Abierto", ver sección 9):
//   "abierto" (por defecto, al entrar): solo los ABIERTO, SIN
//             importar el rango de fechas — para ver de un vistazo
//             quién tiene equipos pendientes ahora mismo.
//   "mostrar": todo (abiertos + cerrados) asignado en el rango Desde/Hasta
//             (columna FECHA). Se activa solo al cambiar una fecha.
function renderizarEntregasFiltradas() {
  const filtrados =
    modoEntregas === "abierto"
      ? registrosEntregas.filter((r) => r.estado === "ABIERTO")
      : registrosEntregas.filter((r) => {
          const desde = el.entregasFechaDesde.value || null;
          const hasta = el.entregasFechaHasta.value || null;
          return fechaDentroDeRango(r.fecha, desde, hasta);
        });
  poblarFiltroModelos(filtrados);
  const porModelo =
    modelosSeleccionados.size === 0
      ? filtrados
      : filtrados.filter((r) => modelosSeleccionados.has(modeloDeEntrega(r)));
  renderizarTablaEntregas(agruparEntregasPorTecnico(porModelo));
}

// ---- Filtro de modelos (selección múltiple) de "Equipos por técnico" ----
// El modelo no vive en "EQUI. POR TEC.": se cruza por IMEI con 2025/2026.
// Ninguno marcado = todos los modelos.
const SIN_MODELO = "(Sin modelo)";
const modelosSeleccionados = new Set();

function modeloDeEntrega(r) {
  return (mapaImeiTaller.get(r.imei) || {}).modelo || SIN_MODELO;
}

// Las opciones son los modelos que hay en la vista actual (Abierto o el
// rango de fechas). Los marcados se mantienen aunque no aparezcan ahora,
// para no perder la selección al cambiar de fecha.
function poblarFiltroModelos(registros) {
  const modelos = [...new Set([...registros.map(modeloDeEntrega), ...modelosSeleccionados])].sort((a, b) =>
    a === SIN_MODELO ? 1 : b === SIN_MODELO ? -1 : a.localeCompare(b, "es", { numeric: true })
  );
  const buscado = el.filtroModeloBuscar.value;
  el.filtroModeloLista.innerHTML = modelos
    .map(
      (modelo) => `
      <label class="multiselect-opcion" data-modelo="${escaparHtml(modelo)}">
        <input type="checkbox" value="${escaparHtml(modelo)}" ${modelosSeleccionados.has(modelo) ? "checked" : ""} />
        <span>${escaparHtml(modelo)}</span>
      </label>`
    )
    .join("");
  filtrarListaModelos(buscado);
  actualizarTextoModelos();
}

function actualizarTextoModelos() {
  const elegidos = [...modelosSeleccionados].sort();
  el.filtroModeloTexto.textContent =
    elegidos.length === 0 ? "Todos" : elegidos.length === 1 ? elegidos[0] : `${elegidos.length} modelos`;
  el.filtroModeloBoton.title = elegidos.length > 1 ? elegidos.join(", ") : "";
  el.filtroModeloTodos.disabled = elegidos.length === 0;
}

function abrirPanelModelos(abrir) {
  el.filtroModeloPanel.hidden = !abrir;
  el.filtroModeloBoton.setAttribute("aria-expanded", String(abrir));
  if (abrir) {
    el.filtroModeloBuscar.value = "";
    filtrarListaModelos("");
    el.filtroModeloBuscar.focus();
  }
}

function filtrarListaModelos(texto) {
  const buscado = texto.trim().toUpperCase();
  el.filtroModeloLista.querySelectorAll(".multiselect-opcion").forEach((opcion) => {
    opcion.hidden = buscado !== "" && !opcion.dataset.modelo.toUpperCase().includes(buscado);
  });
}

function actualizarBotonesModoEntregas() {
  el.entregasBtnMostrar.classList.toggle("is-active", modoEntregas === "mostrar");
  el.entregasBtnAbierto.classList.toggle("is-active", modoEntregas === "abierto");
}

// Al cargar por primera vez, deja seleccionado el día más reciente que
// SÍ tiene datos (si el usuario ya eligió algo, no se lo pisamos).
function mostrarUltimaFechaEntregas(registros) {
  if (el.entregasFechaDesde.value || el.entregasFechaHasta.value) return;
  const fechas = registros.map((r) => r.fecha).filter(Boolean).sort();
  if (fechas.length === 0) return;
  const ultima = fechas[fechas.length - 1];
  el.entregasFechaDesde.value = ultima;
  el.entregasFechaHasta.value = ultima;
}

// Barras verticales (una por técnico), con cantidad y % sobre cada una.
// Cada barra tiene su color; el nombre va debajo, así que el color nunca
// es lo único que la identifica.
// Los 7 primeros son los originales; los demás evitan que se repita un
// color cuando hay más técnicos. Si aun así no alcanzan, se genera uno.
const COLORES_BARRAS = [
  "#f58b47", "#4fce7f", "#f8c05a", "#5ec2f1", "#b18cf0", "#ef6491", "#8fa1a6",
  "#2fb8a6", "#6f8cf5", "#a3d65c", "#d97ad9", "#ff7a6b", "#c49a6c", "#7a6ff0",
  "#8ed1c6", "#e3d34a", "#f2a0c4", "#4a90a4", "#b5c94b", "#9c6b8f",
];

function colorBarra(i) {
  if (i < COLORES_BARRAS.length) return COLORES_BARRAS[i];
  return `hsl(${Math.round((i * 137.5) % 360)}, 60%, 60%)`;
}

function renderizarBarrasVerticales(contenedor, entradas, total) {
  if (entradas.length === 0) {
    contenedor.innerHTML = '<p class="ranking-empty">Sin datos en este rango.</p>';
    return;
  }
  const maximo = entradas[0][1];
  contenedor.innerHTML = entradas
    .map(([nombre, cantidad], i) => {
      const alto = Math.max(2, Math.round((cantidad / maximo) * 85)); // 85%: deja lugar para el dato de arriba
      const porcentaje = total ? ((cantidad / total) * 100).toFixed(1) : "0";
      const color = colorBarra(i);
      return `
        <div class="barra-vertical" role="listitem" title="${escaparHtml(nombre)}: ${cantidad} (${porcentaje}%)">
          <div class="barra-vertical-zona">
            <span class="barra-vertical-dato"><strong>${cantidad}</strong><span>${porcentaje}%</span></span>
            <span class="barra-vertical-fill" style="height:${alto}%;background:${color}"></span>
          </div>
          <span class="barra-vertical-nombre">${escaparHtml(nombre)}</span>
        </div>`;
    })
    .join("");
}

// `seleccionable`: cada fila es un botón (ver seleccionarTecnicoChequeo).
function renderizarRanking(contenedor, entradas, { seleccionable = false, seleccionado = null, titulo = null } = {}) {
  contenedor.innerHTML = "";

  if (entradas.length === 0) {
    contenedor.innerHTML = '<p class="ranking-empty">Sin datos en este rango.</p>';
    return;
  }

  const maximo = entradas[0][1];

  entradas.forEach(([nombre, cantidad]) => {
    const porcentaje = Math.round((cantidad / maximo) * 100);

    const fila = document.createElement("div");
    fila.className = "ranking-row";
    if (seleccionable) {
      fila.classList.add("ranking-row--seleccionable");
      fila.classList.toggle("is-seleccionada", nombre === seleccionado);
      fila.dataset.nombre = nombre;
      fila.tabIndex = 0;
      fila.setAttribute("role", "button");
      fila.setAttribute("aria-pressed", String(nombre === seleccionado));
      fila.title = titulo ? titulo(nombre) : `Ver los equipos de ${nombre}`;
    }
    fila.innerHTML = `
      <span class="ranking-name">${escaparHtml(nombre)}</span>
      <span class="ranking-track">
        <span class="ranking-fill" style="width:${porcentaje}%"></span>
      </span>
      <span class="ranking-value">${cantidad}</span>
    `;
    contenedor.appendChild(fila);
  });
}

// Cada modelo es una fila clicable; justo debajo va una fila oculta con
// los colores que salieron. Se abre/cierra con clic o con Enter/Espacio.
function renderizarTablaModelos(filas) {
  if (filas.length === 0) {
    el.tablaModelos.innerHTML =
      '<tr><td colspan="3" class="ranking-empty">Sin datos en este rango.</td></tr>';
    return;
  }

  el.tablaModelos.innerHTML = filas
    .map((f, i) => {
      const colores = f.colores
        .map(([color, n]) => `<li><span>${escaparHtml(color)}</span> <strong>${n}</strong></li>`)
        .join("");
      return `
      <tr class="fila-modelo" tabindex="0" role="button" aria-expanded="false" aria-controls="colores-${i}" title="Ver colores">
        <td><span class="chevron" aria-hidden="true">▸</span>${escaparHtml(f.modelo || "(Sin modelo)")}</td>
        <td>${escaparHtml(f.capacidad)}</td>
        <td class="num">${f.cantidad}</td>
      </tr>
      <tr class="fila-colores" id="colores-${i}" hidden>
        <td colspan="3"><ul class="lista-colores">${colores}</ul></td>
      </tr>`;
    })
    .join("");
}

// `soloUna`: al abrir una fila, cierra las otras que estén abiertas.
function alternarColores(filaModelo, soloUna = false) {
  const abierta = filaModelo.getAttribute("aria-expanded") === "true";
  if (!abierta && soloUna) {
    for (const otra of filaModelo.parentElement.querySelectorAll('.fila-modelo[aria-expanded="true"]')) {
      otra.setAttribute("aria-expanded", "false");
      otra.nextElementSibling.hidden = true;
    }
  }
  filaModelo.setAttribute("aria-expanded", String(!abierta));
  filaModelo.nextElementSibling.hidden = abierta;
}

// Mismo patrón "fila clicable + detalle desplegable" que Modelos
// (reutiliza las clases .fila-modelo/.fila-colores/.lista-colores y el
// propio alternarColores — es el mismo comportamiento, solo cambia el
// contenido). IDs con prefijo distinto ("equipos-entrega-N") para no
// chocar con los de #tabla-modelos.
function renderizarTablaEntregas(filas) {
  const totalAbiertos = filas.reduce((suma, f) => suma + f.abiertos, 0);
  const totalCerrados = filas.reduce((suma, f) => suma + f.cerrados, 0);
  el.entregasTotalAbiertos.textContent = `(${totalAbiertos})`;
  el.entregasTotalCerrados.textContent = `(${totalCerrados})`;
  el.entregasTotalGeneral.textContent = `(${totalAbiertos + totalCerrados})`;

  if (filas.length === 0) {
    el.tablaEntregas.innerHTML =
      '<tr><td colspan="4" class="ranking-empty">Sin datos en este rango.</td></tr>';
    return;
  }

  // Los técnicos que estaban desplegados siguen desplegados después de
  // redibujar (importante con el refresco automático).
  const desplegados = new Set(
    [...el.tablaEntregas.querySelectorAll('.fila-modelo[aria-expanded="true"]')].map((f) => f.dataset.tecnico)
  );

  el.tablaEntregas.innerHTML = filas
    .map((f, i) => {
      const abierto = desplegados.has(f.tecnico);
      const filasEquipo = f.equipos
        .map((e) => {
          const clase = e.estado === "ABIERTO" ? "badge-estado--warn" : "badge-estado--good";
          return `
            <tr>
              <td>${escaparHtml(formatearFechaClave(e.fecha))}</td>
              <td>${escaparHtml(e.hora || "—")}</td>
              <td>${escaparHtml(e.imei || "—")}</td>
              <td>${escaparHtml(e.modelo || "—")}</td>
              <td>${escaparHtml(e.capacidad || "—")}</td>
              <td>${escaparHtml(e.color || "—")}</td>
              <td>${escaparHtml(e.grado || "—")}</td>
              <td><span class="badge-estado ${clase}">${escaparHtml(e.estado)}</span></td>
              <td>${escaparHtml(formatearFechaClave(e.fechaEntrega))}</td>
              <td>${escaparHtml(e.horaEntrega || "—")}</td>
            </tr>`;
        })
        .join("");
      const equipos = `
        <table class="data-table">
          <thead>
            <tr>
              <th>Fecha</th><th>Hora</th><th>IMEI</th><th>Modelo</th><th>Capacidad</th>
              <th>Color</th><th>Grado</th><th>Estado</th>
              <th>Fecha entrega</th><th>Hora entrega</th>
            </tr>
          </thead>
          <tbody>${filasEquipo}</tbody>
        </table>`;
      return `
      <tr class="fila-modelo" tabindex="0" role="button" aria-expanded="${abierto}" aria-controls="equipos-entrega-${i}" data-tecnico="${escaparHtml(f.tecnico)}">
        <td><span class="chevron" aria-hidden="true">▸</span>${escaparHtml(f.tecnico)}</td>
        <td>${f.abiertos}</td>
        <td>${f.cerrados}</td>
        <td>${f.abiertos + f.cerrados}</td>
      </tr>
      <tr class="fila-colores" id="equipos-entrega-${i}"${abierto ? "" : " hidden"}>
        <td colspan="4">${equipos}</td>
      </tr>`;
    })
    .join("");
}

// ============================================================
// 6b. ESCANEO DE IMEI ("Registrar equipos") — abrir/cerrar equipos en
// "EQUI. POR TEC." directo desde el dashboard (al cerrar, la función
// también anota chequeo/batería/mensaje en "2026"). Reutiliza el
// mismo look de ".tk-fotos-seleccionadas" (lista con "✕" para quitar)
// que ya usa Tickets para fotos elegidas.
// ============================================================
const ESCANEO_DESTINOS = ["Encaje", "Reparación", "Pieza", "Muertos"];
const ESCANEO_CATEGORIAS_REPARACION = ["Lote", "Reparación"];
// Con destino Pieza o Muertos, el campo de texto ya no es "Reparación":
// es la observación (pieza que falta) o el motivo, y va a esas hojas.
const ESCANEO_DETALLE_POR_DESTINO = { Pieza: "Observación (pieza)", Muertos: "Motivo" };
// Todos los destinos permiten anotar reparaciones salvo Muertos
// (con Pieza se puede anotar una reparación hecha además de la observación).
const ESCANEO_SIN_REPARACION = ["Muertos"];
function escaneoConReparacion(destino) {
  return !ESCANEO_SIN_REPARACION.includes(destino);
}
// Mensaje y mancha leve solo se marcan (y se guardan) con destino Encaje.
const ESCANEO_CON_MENSAJE_Y_MANCHA = ["Encaje"];
// Con destino Reparación se pide además la FALLA (va a la hoja REPARACION).
const ESCANEO_DESTINO_REPARACION = "Reparación";

// Misma lista que el selector "Técnico" del modo Abrir (index.html).
function tecnicosEscaneo() {
  return Array.from(el.escaneoTecnico.options)
    .map((opcion) => opcion.value)
    .filter(Boolean);
}

function etiquetaMensaje(mensaje) {
  return mensaje.length ? mensaje.slice().sort((a, b) => a - b).join(" - ") : "Mensaje…";
}

function opcionesSelect(placeholder, valores, elegido) {
  return (
    `<option value="">${placeholder}</option>` +
    valores
      .map((v) => `<option value="${escaparHtml(v)}" ${v === elegido ? "selected" : ""}>${escaparHtml(v)}</option>`)
      .join("")
  );
}

function renderizarListaEscaneo(modo) {
  const e = escaneos[modo];
  e.lista.hidden = e.imeis.length === 0;
  e.lista.innerHTML = e.imeis
    .map(({ imei, mensaje, destino, mancha, reparacion, detalle, falla, categoria, tecnicoReparacion, extras }, indice) => {
      const conMensajeYMancha = ESCANEO_CON_MENSAJE_Y_MANCHA.includes(destino);
      const camposCierre =
        modo === "cerrar"
          ? `
        ${conMensajeYMancha ? `<div class="tk-mensaje-dropdown">
          <button type="button" class="tk-mensaje-dropdown-boton" data-indice="${indice}"
                  aria-haspopup="true" aria-expanded="false">${escaparHtml(etiquetaMensaje(mensaje))}</button>
          <div class="tk-mensaje-dropdown-panel" role="group" aria-label="Mensaje de ${escaparHtml(imei)}" hidden>
            ${[1, 2, 3, 4, 5]
              .map(
                (n) => `
              <label class="tk-mensaje-dropdown-opcion">
                <input type="checkbox" data-indice="${indice}" data-valor="${n}" ${mensaje.includes(n) ? "checked" : ""} />${n}
              </label>`
              )
              .join("")}
          </div>
        </div>` : ""}
        <select class="tk-escaneo-campo" data-indice="${indice}" data-campo="destino" aria-label="Destino de ${escaparHtml(imei)}">
          ${opcionesSelect("Destino…", ESCANEO_DESTINOS, destino)}
        </select>
        ${conMensajeYMancha ? `<label class="tk-escaneo-campo tk-escaneo-mancha" title="Mancha de cámara (hoja 2026)">
          <input type="checkbox" data-indice="${indice}" ${mancha ? "checked" : ""} /> Mancha leve
        </label>` : ""}
        ${destino === ESCANEO_DESTINO_REPARACION
          ? `<input type="text" class="tk-escaneo-campo tk-escaneo-reparacion" data-indice="${indice}" data-campo="falla"
               placeholder="Falla (por qué va a reparación)" value="${escaparHtml(falla)}"
               aria-label="Falla de ${escaparHtml(imei)}" />`
          : ""}
        ${
          ESCANEO_DETALLE_POR_DESTINO[destino]
            ? `<input type="text" class="tk-escaneo-campo tk-escaneo-reparacion" data-indice="${indice}" data-campo="detalle"
               placeholder="${ESCANEO_DETALLE_POR_DESTINO[destino]}" value="${escaparHtml(detalle)}"
               aria-label="${ESCANEO_DETALLE_POR_DESTINO[destino]} de ${escaparHtml(imei)}" />`
            : ""
        }
        ${
          !escaneoConReparacion(destino)
            ? ""
            : `<input type="text" class="tk-escaneo-campo tk-escaneo-reparacion" data-indice="${indice}" data-campo="reparacion"
               placeholder="Reparación" value="${escaparHtml(reparacion)}" aria-label="Reparación de ${escaparHtml(imei)}" />
        <select class="tk-escaneo-campo" data-indice="${indice}" data-campo="categoria" aria-label="Categoría de ${escaparHtml(imei)}">
          ${opcionesSelect("Categoría…", ESCANEO_CATEGORIAS_REPARACION, categoria)}
        </select>
        <select class="tk-escaneo-campo" data-indice="${indice}" data-campo="tecnicoReparacion" aria-label="Técnico que reparó ${escaparHtml(imei)}">
          ${opcionesSelect("Técnico…", tecnicosEscaneo(), tecnicoReparacion)}
        </select>
        <button type="button" class="tk-escaneo-campo tk-escaneo-mas-reparacion" data-indice="${indice}"
                title="Otra reparación del mismo equipo (puede ser de otro técnico)">+ Reparación</button>
        ${extras.map((extra, k) => `
        <div class="tk-escaneo-extra">
          <span class="tk-escaneo-extra-etiqueta">Reparación ${k + 2}</span>
          <input type="text" class="tk-escaneo-campo tk-escaneo-reparacion" data-indice="${indice}" data-extra="${k}" data-campo="reparacion"
                 placeholder="Reparación" value="${escaparHtml(extra.reparacion)}" aria-label="Reparación ${k + 2} de ${escaparHtml(imei)}" />
          <select class="tk-escaneo-campo" data-indice="${indice}" data-extra="${k}" data-campo="categoria" aria-label="Categoría de la reparación ${k + 2} de ${escaparHtml(imei)}">
            ${opcionesSelect("Categoría…", ESCANEO_CATEGORIAS_REPARACION, extra.categoria)}
          </select>
          <select class="tk-escaneo-campo" data-indice="${indice}" data-extra="${k}" data-campo="tecnico" aria-label="Técnico de la reparación ${k + 2} de ${escaparHtml(imei)}">
            ${opcionesSelect("Técnico…", tecnicosEscaneo(), extra.tecnico)}
          </select>
          <button type="button" class="tk-escaneo-quitar-extra" data-indice="${indice}" data-extra="${k}" aria-label="Quitar la reparación ${k + 2}">✕</button>
        </div>`).join("")}`
        }`
          : "";
      return `
      <div class="tk-foto-seleccionada">
        <span class="tk-foto-seleccionada-nombre">${escaparHtml(imei)}</span>
        ${camposCierre}
        <button type="button" class="tk-foto-quitar" data-indice="${indice}" aria-label="Quitar ${escaparHtml(imei)}">✕</button>
      </div>`;
    })
    .join("");
}

// Se cierra tocando el DOM (sin re-renderizar) para no quitarle el foco
// al campo "Reparación" si el clic que cierra el menú cae ahí.
function cerrarMenusMensaje(excepto) {
  escaneos.cerrar.lista.querySelectorAll(".tk-mensaje-dropdown").forEach((menu) => {
    if (menu === excepto) return;
    menu.querySelector(".tk-mensaje-dropdown-panel").hidden = true;
    menu.querySelector(".tk-mensaje-dropdown-boton").setAttribute("aria-expanded", "false");
  });
}

function agregarImeiEscaneo(modo, valorCrudo) {
  const e = escaneos[modo];
  const imei = String(valorCrudo || "").replace(/\D/g, "");
  if (imei.length < MIN_DIGITOS_IMEI_ESCANEO) {
    e.status.textContent = `Escribe/escanea un IMEI de al menos ${MIN_DIGITOS_IMEI_ESCANEO} dígitos.`;
    e.status.classList.add("is-error");
    return;
  }
  if (e.imeis.some((item) => item.imei === imei)) {
    e.status.textContent = `El IMEI ${imei} ya está en la lista.`;
    e.status.classList.add("is-error");
    return;
  }
  e.imeis.push(nuevoItemEscaneo(imei));
  e.status.textContent = "";
  e.status.classList.remove("is-error");
  renderizarListaEscaneo(modo);
}

function nuevoItemEscaneo(imei) {
  return {
    imei, mensaje: [], destino: "Encaje", mancha: false, reparacion: "", detalle: "", falla: "", categoria: "", tecnicoReparacion: "",
    extras: [], // reparaciones adicionales: {reparacion, categoria, tecnico}
  };
}

// Lista pegada (una por línea, o separada por espacios/comas/punto y coma).
function agregarListaImeiEscaneo(modo, texto) {
  const e = escaneos[modo];
  const candidatos = String(texto || "")
    .split(/[\s,;]+/)
    .map((s) => s.replace(/\D/g, ""))
    .filter(Boolean);

  let agregados = 0;
  const repetidos = [];
  const invalidos = [];
  candidatos.forEach((imei) => {
    if (imei.length < MIN_DIGITOS_IMEI_ESCANEO) {
      invalidos.push(imei);
    } else if (e.imeis.some((item) => item.imei === imei)) {
      repetidos.push(imei);
    } else {
      e.imeis.push(nuevoItemEscaneo(imei));
      agregados++;
    }
  });
  renderizarListaEscaneo(modo);

  const avisos = [];
  if (repetidos.length) avisos.push(`ya estaban en la lista: ${repetidos.join(", ")}`);
  if (invalidos.length) avisos.push(`muy cortos (ignorados): ${invalidos.join(", ")}`);
  e.status.textContent =
    `${agregados} IMEI agregado(s).` + (avisos.length ? ` Ojo, ${avisos.join("; ")}.` : "");
  e.status.classList.toggle("is-error", avisos.length > 0);
}

function quitarImeiEscaneo(modo, indice) {
  escaneos[modo].imeis.splice(indice, 1);
  renderizarListaEscaneo(modo);
}

// Refleja en registrosEntregas lo que el servidor acaba de escribir
// (mismas reglas: abrir agrega filas ABIERTO; cerrar marca la fila
// ABIERTO más reciente de cada IMEI), sin esperar a releer el Excel.
function aplicarEscaneoLocal(cuerpo, datos) {
  const ahora = new Date();
  const dos = (n) => String(n).padStart(2, "0");
  const fecha = `${ahora.getFullYear()}-${dos(ahora.getMonth() + 1)}-${dos(ahora.getDate())}`;
  const hora = `${dos(ahora.getHours())}:${dos(ahora.getMinutes())}`;

  if (cuerpo.modo === "abrir") {
    cuerpo.imeis.forEach((imei) => {
      registrosEntregas.push({
        fecha, hora, imei, tecnico: normalizarNombre(cuerpo.tecnico),
        estado: "ABIERTO",
        fechaEntrega: "", horaEntrega: "", destino: "",
      });
    });
  } else {
    (datos.cerrados || []).forEach((imei) => {
      for (let i = registrosEntregas.length - 1; i >= 0; i--) {
        const r = registrosEntregas[i];
        if (r.imei === imei && r.estado === "ABIERTO") {
          const item = (cuerpo.imeis || []).find((o) => o.imei === imei) || {};
          registrosEntregas[i] = {
            ...r, estado: "CERRADO", fechaEntrega: fecha, horaEntrega: hora,
            destino: item.destino ? normalizarDestino(item.destino) : r.destino,
          };
          break;
        }
      }
    });
  }
  renderizarEntregasFiltradas();
  if (registrosOriginales.length) aplicarFiltrosYRenderizar();
}

async function aceptarEscaneo(modo) {
  const e = escaneos[modo];
  if (e.imeis.length === 0) {
    e.status.textContent = "Escanea al menos un IMEI antes de aceptar.";
    e.status.classList.add("is-error");
    return;
  }

  const cuerpo = { accion: "registrarEntregas", modo: modo };

  if (modo === "abrir") {
    const tecnico = el.escaneoTecnico.value;
    const categoria = el.escaneoCategoria.value;
    if (!tecnico || !categoria) {
      e.status.textContent = "Elige técnico y origen antes de aceptar.";
      e.status.classList.add("is-error");
      return;
    }
    cuerpo.tecnico = tecnico.toUpperCase();
    cuerpo.categoria = categoria;
    cuerpo.imeis = e.imeis.map((item) => item.imei);
  } else {
    const conDetalle = (item) => Boolean(ESCANEO_DETALLE_POR_DESTINO[item.destino]);
    const sinDetalle = e.imeis.filter((item) => conDetalle(item) && !item.detalle.trim());
    if (sinDetalle.length) {
      e.status.textContent =
        "Falta la observación (Pieza) o el motivo (Muertos) de: " + sinDetalle.map((item) => item.imei).join(", ") + ".";
      e.status.classList.add("is-error");
      return;
    }
    const sinFalla = e.imeis.filter((item) => item.destino === ESCANEO_DESTINO_REPARACION && !item.falla.trim());
    if (sinFalla.length) {
      e.status.textContent = "Falta la falla (por qué va a reparación) de: " + sinFalla.map((item) => item.imei).join(", ") + ".";
      e.status.classList.add("is-error");
      return;
    }
    // Todas las reparaciones de cada equipo (la principal + las agregadas con "+ Reparación").
    const reparacionesDe = (item) =>
      !escaneoConReparacion(item.destino)
        ? []
        : [{ reparacion: item.reparacion, categoria: item.categoria, tecnico: item.tecnicoReparacion }, ...item.extras]
            .filter((r) => r.reparacion.trim());
    const sinCategoria = e.imeis.filter((item) => reparacionesDe(item).some((r) => !r.categoria));
    if (sinCategoria.length) {
      e.status.textContent = `Elige la categoría de la reparación de: ${sinCategoria.map((item) => item.imei).join(", ")}.`;
      e.status.classList.add("is-error");
      return;
    }
    // Si se marcó mensaje/mancha y después se cambió a otro destino, no se envían.
    const conMensajeYMancha = (item) => ESCANEO_CON_MENSAJE_Y_MANCHA.includes(item.destino);
    const items = e.imeis.map((item) => ({
      imei: item.imei,
      mensaje: conMensajeYMancha(item) ? item.mensaje.slice().sort((a, b) => a - b).join(" - ") : "",
      destino: item.destino,
      mancha: conMensajeYMancha(item) && item.mancha ? "LEVE" : "",
      // Muertos no registra reparación; Pieza sí puede (además de su observación).
      reparacion: escaneoConReparacion(item.destino) ? item.reparacion.trim() : "",
      detalle: conDetalle(item) ? item.detalle.trim().toUpperCase() : "",
      falla: item.destino === ESCANEO_DESTINO_REPARACION ? item.falla.trim().toUpperCase() : "",
      lote: (mapaImeiTaller.get(item.imei) || {}).lote || "",
      categoria: item.categoria,
      tecnicoReparacion: item.tecnicoReparacion.toUpperCase(),
      reparaciones: reparacionesDe(item).map((r) => ({
        reparacion: r.reparacion.trim(), categoria: r.categoria, tecnico: r.tecnico.toUpperCase(),
      })),
      modelo: (mapaImeiTaller.get(item.imei) || {}).modelo || "",
    }));
    cuerpo.imeis = items;
  }

  e.aceptar.disabled = true;
  e.status.classList.remove("is-error");
  e.status.textContent = "Guardando…";

  try {
    const datos = await llamarExcel({}, cuerpo);

    if (modo === "abrir") {
      e.status.textContent = `${datos.agregados} equipo(s) agregado(s).`;
    } else {
      const aviso = datos.noEncontrados.length
        ? ` No se encontró abierto: ${datos.noEncontrados.join(", ")}.`
        : "";
      const reparados = datos.reparados ? ` ${datos.reparados} reparación(es) anotada(s).` : "";
      // Lote + Encaje: chequeo/batería anotados en la hoja 2026; mensajes sumados ahí también.
      const t = datos.taller;
      let taller = "";
      let problemaTaller = false;
      if (t?.error) {
        taller = ` No se pudo anotar en la hoja 2026 (${t.error}).`;
        problemaTaller = true;
      } else if (t) {
        if (t.anotados.length) taller += ` ${t.anotados.length} chequeo(s) anotado(s) en 2026.`;
        if (t.mensajes?.length) taller += ` ${t.mensajes.length} mensaje(s) agregado(s) en 2026.`;
        if (t.manchas?.length) taller += ` ${t.manchas.length} mancha(s) de cámara anotada(s) en 2026.`;
        if (t.baterias?.length) taller += ` ${t.baterias.length} batería(s) de lote anotada(s) en 2026.`;
        if (t.noEstan.length) taller += ` No están en la hoja 2026: ${t.noEstan.join(", ")}.`;
        if (t.sinPorcentaje.length) taller += ` Sin "% BATERIA" (batería no anotada): ${t.sinPorcentaje.join(", ")}.`;
        problemaTaller = t.noEstan.length > 0 || t.sinPorcentaje.length > 0;
      }
      // Hojas PIEZA, MUERTOS y REPARACION: número de filas agregadas, o el error.
      let otras = "";
      let problemaOtras = false;
      for (const [clave, hoja] of [["piezas", "PIEZA"], ["muertos", "MUERTOS"], ["enReparacion", "REPARACION"]]) {
        const r = datos[clave];
        if (typeof r === "number" && r) otras += ` ${r} agregado(s) en ${hoja}.`;
        else if (r?.error) {
          otras += ` No se pudo anotar en ${hoja} (${r.error}).`;
          problemaOtras = true;
        }
      }
      // Los que salieron a ENCAJE desde PIEZA / REPARACION se quitan de esas hojas.
      if (typeof datos.retirados === "number" && datos.retirados) otras += ` ${datos.retirados} quitado(s) de PIEZA / REPARACION.`;
      else if (datos.retirados?.error) {
        otras += ` No se pudo quitar de PIEZA / REPARACION (${datos.retirados.error}).`;
        problemaOtras = true;
      }
      e.status.textContent = `${datos.cerrados.length} cerrado(s).${reparados}${otras}${taller}${aviso}`;
      if (datos.noEncontrados.length || problemaTaller || problemaOtras) e.status.classList.add("is-error");
    }

    // La tabla se actualiza al toque con lo que se acaba de guardar, y
    // después se recarga de verdad desde el Excel (por detrás).
    aplicarEscaneoLocal(cuerpo, datos);
    avisarCambioEntregas(cuerpo, datos);
    // Si se anotaron chequeos/baterías en 2026, el Resumen también cambia.
    if (datos.taller?.anotados?.length) cargarDatos();
    e.imeis = [];
    renderizarListaEscaneo(modo);
    cargarEntregas();
  } catch (error) {
    console.error(error);
    e.status.textContent = "No se pudo guardar. (" + error.message + ")";
    e.status.classList.add("is-error");
  } finally {
    e.aceptar.disabled = false;
  }
}

// ============================================================
// 7. BÚSQUEDA POR IMEI (independiente de fecha y lote)
// ============================================================
// Busca en TODA la información sin importar los filtros de fecha o
// lote. Como el panel ya no descarga las columnas de detalle, la
// búsqueda se le pide a la función (?imei=...), que busca en las
// pestañas "2026" y "2025" y devuelve solo las filas que coinciden,
// con todas sus columnas ("HOJA" dice de qué pestaña salió).
function formatearValorDetalle(valor, tipo) {
  if (valor === null || valor === undefined || valor === "") return "—";

  if (tipo === "fecha") {
    const fecha = new Date(valor);
    if (isNaN(fecha)) return "—";
    return fecha.toLocaleDateString("es-PE", { timeZone: "UTC" });
  }

  if (tipo === "porcentaje") {
    const numero = Number(valor);
    return isNaN(numero) ? "—" : Math.round(numero * 100) + "%";
  }

  return String(valor);
}

// Las pestañas de cada año pueden escribir el encabezado distinto
// ("imei 2" / "IMEI 2", "BATERÍA" / "BATERIA"): se compara sin
// mayúsculas ni tildes.
function claveDetalle(texto) {
  return String(texto).normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toUpperCase();
}

// ---------- Tarjeta del equipo (resultado de la búsqueda) ----------
// "IPHONE 15 PRO MAX" -> "iPhone 15 Pro Max"
function nombreModeloBonito(texto) {
  return String(texto || "")
    .trim()
    .split(/\s+/)
    .filter(Boolean)
    .map((p) => {
      const m = p.toUpperCase();
      if (m === "IPHONE") return "iPhone";
      if (m === "IPAD") return "iPad";
      if (m.length <= 2 && /^[A-Z]+$/.test(m)) return m; // SE, XR…
      return m.charAt(0) + m.slice(1).toLowerCase();
    })
    .join(" ");
}

// "TITANIO AZUL" -> "Titanio azul"
function comoFrase(texto) {
  const t = String(texto || "").trim().toLowerCase();
  return t.charAt(0).toUpperCase() + t.slice(1);
}

// "JUANPABLO A." -> "Juanpablo A."
function comoNombre(texto) {
  return String(texto || "").trim().toLowerCase().replace(/(^|\s)(\S)/g, (_, a, b) => a + b.toUpperCase());
}

// Color aproximado para el puntito del color del equipo.
const COLORES_EQUIPO = [
  ["MEDIANOCHE", "#232a36"], ["ESTELAR", "#ece6dc"], ["DESIERTO", "#c9a77c"], ["NATURAL", "#b9b2a6"],
  ["NEGRO", "#2b2b2b"], ["BLANCO", "#f2f2f2"], ["AZUL", "#4a74b8"], ["ROJO", "#d23b3b"],
  ["VERDE", "#4f8a5b"], ["MORADO", "#8f6bb5"], ["PURPURA", "#8f6bb5"], ["LILA", "#b39ddb"],
  ["ROSA", "#f2a7b8"], ["AMARILLO", "#f2d04b"], ["DORADO", "#d9b36c"], ["ORO", "#d9b36c"],
  ["PLATA", "#c8cbcf"], ["PLATEADO", "#c8cbcf"], ["GRAFITO", "#5b5e63"], ["GRIS", "#7b7f85"],
];

function colorDeEquipo(nombre) {
  const n = claveDetalle(nombre);
  const encontrado = COLORES_EQUIPO.find(([clave]) => n.includes(clave));
  return encontrado ? encontrado[1] : "var(--text-dim)";
}

function fechaCorta(valor) {
  const f = formatearValorDetalle(valor, "fecha");
  return f === "—" ? "" : f;
}

const ICONOS_RECORRIDO = {
  ingreso: '<path d="M12 6v12M6 12h12"/>',
  pulido: '<path d="M12 4l2 6 6 2-6 2-2 6-2-6-6-2 6-2z"/>',
  bateria: '<rect x="4" y="8" width="14" height="8" rx="2"/><path d="M20 11v2"/>',
  chequeo: '<path d="M5 12.5l4.5 4.5L19 7.5"/>',
};

// Movimientos de las otras hojas: ícono y color de cada tipo.
const TIPOS_MOVIMIENTO = {
  asignado: { icono: '<circle cx="12" cy="8" r="3.5"/><path d="M5 20c1-4 4-5.5 7-5.5s6 1.5 7 5.5"/>', clase: "" },
  entregado: { icono: '<path d="M5 12h12M13 7l5 5-5 5"/>', clase: "" },
  reparado: { icono: '<path d="M14.5 5.5a4 4 0 0 0-5 5L4 16v4h4l5.5-5.5a4 4 0 0 0 5-5l-2.5 2.5-2.5-.5-.5-2.5z"/>', clase: "" },
  reparacion: { icono: '<path d="M14.5 5.5a4 4 0 0 0-5 5L4 16v4h4l5.5-5.5a4 4 0 0 0 5-5l-2.5 2.5-2.5-.5-.5-2.5z"/>', clase: "is-aviso" },
  pieza: { icono: '<rect x="4" y="7" width="16" height="12" rx="2"/><path d="M9 7V5h6v2"/>', clase: "is-aviso" },
  muerto: { icono: '<path d="M7 7l10 10M17 7L7 17"/>', clase: "is-mal" },
  devolucion: { icono: '<path d="M9 7L4 12l5 5M4 12h11a5 5 0 0 1 0 10h-2"/>', clase: "is-aviso" },
  salida: { icono: '<path d="M10 5H5v14h5M14 8l4 4-4 4M18 12H9"/>', clase: "" },
};

let contadorRecorridos = 0;
const pasosPorTarjeta = new Map(); // id de tarjeta -> pasos de la hoja del año

function pasosHtml(pasos) {
  const h = escaparHtml;
  return pasos.map((p, i) => {
    const siguiente = pasos[i + 1];
    const icono = p.tipo ? TIPOS_MOVIMIENTO[p.tipo]?.icono || "" : ICONOS_RECORRIDO[p.icono];
    const clase = p.tipo ? TIPOS_MOVIMIENTO[p.tipo]?.clase || "" : "";
    const fechaTexto = fechaCorta(p.fecha) ? `${fechaCorta(p.fecha)}${p.hora ? " · " + p.hora : ""}` : "";
    return `
    <li class="eq-paso${p.hecho ? " is-hecho" : ""}${clase ? " " + clase : ""}${siguiente && siguiente.hecho && p.hecho ? " linea-hecha" : ""}">
      <span class="eq-paso-icono"><svg viewBox="0 0 24 24" aria-hidden="true">${icono}</svg></span>
      <span class="eq-paso-titulo">${h(p.titulo)}</span>
      <span class="eq-paso-fecha${p.nota ? " eq-paso-nota" : ""}">${h(fechaTexto || p.nota || (p.hecho ? "—" : "Pendiente"))}</span>
      ${p.detalle ? `<span class="eq-paso-detalle">${h(p.detalle)}</span>` : ""}
      ${p.quien ? `<span class="eq-paso-quien">${h(p.quien)}</span>` : ""}
    </li>`;
  }).join("");
}

// Junta los pasos del año con los movimientos y los ordena por fecha y
// hora. Solo EQUI. POR TEC. guarda la hora; lo demás se ubica respecto a
// la entrega del técnico de ese mismo día, porque se anota en ese momento:
//   - batería y chequeo (hoja del año): justo ANTES de la entrega
//     (batería en la entrega de origen LOTE, chequeo en la de destino ENCAJE)
//   - reparado, enviado a reparación, piezas, muerto: justo DESPUÉS de la
//     entrega con ese destino
// Sin entrega ese día: ingreso, devolución y pulido al inicio del día; el
// resto al final. Un paso sin fecha (pendiente / "NO") va justo después
// del paso anterior de la hoja del año.
function unirRecorrido(pasosBase, movimientos) {
  const sinTilde = (v) => claveDetalle(v || "");
  const extra = movimientos.map((m) => ({
    ...m,
    quien: comoNombre(m.quien),
    detalle: m.detalle ? comoFrase(m.detalle) : "",
    hecho: true,
  }));
  const entregas = extra.filter((m) => m.tipo === "entregado" && m.fecha);

  // Clave "AAAA-MM-DD HH:MM~n": ~5 = el movimiento con hora; ~2/~3 antes, ~7 después.
  const claveConHora = (m) => `${m.fecha} ${m.hora || "12:00"}~5`;
  function entregaDelDia(fecha, prueba) {
    const delDia = entregas.filter((e) => e.fecha === fecha);
    return delDia.find(prueba) || delDia[0] || null;
  }
  const destinoEs = (texto) => (e) => sinTilde(e.destino).includes(texto);

  function claveSinHora(tipo, fecha) {
    const reglas = {
      bateria: [(e) => sinTilde(e.origen) === "LOTE", "~2", "23:57"],
      chequeo: [destinoEs("ENCAJE"), "~3", "23:58"],
      reparado: [destinoEs("REPARAC"), "~7", "23:59"],
      reparacion: [destinoEs("REPARAC"), "~7", "23:59"],
      pieza: [destinoEs("PIEZA"), "~7", "23:59"],
      muerto: [destinoEs("MUERTO"), "~7", "23:59"],
      salida: [(e) => destinoEs("ENCAJE")(e) || destinoEs("MUERTO")(e), "~7", "23:59"], // salió de PIEZA / REPARACION
    };
    const inicio = { ingreso: "00:00~1", devolucion: "00:00~2", pulido: "00:00~3" };
    if (inicio[tipo]) return `${fecha} ${inicio[tipo]}`;
    const [prueba, posicion, sinEntrega] = reglas[tipo] || [null, "~7", "23:59"];
    const entrega = prueba ? entregaDelDia(fecha, prueba) : entregaDelDia(fecha, () => true);
    return entrega ? `${fecha} ${entrega.hora || "12:00"}${posicion}` : `${fecha} ${sinEntrega}~5`;
  }

  let claveAnterior = "";
  const base = pasosBase.map((p, i) => {
    // Sin fecha: "NO" (no se pule) queda en su lugar; lo pendiente, al final.
    const clave = p.fecha ? claveSinHora(p.icono, p.fecha) : p.nota ? `${claveAnterior}~${i}` : `9999~${i}`;
    if (p.fecha) claveAnterior = clave;
    return { ...p, clave };
  });
  extra.forEach((m) => {
    if (!m.fecha) m.clave = "9999";
    else if (m.hora) m.clave = claveConHora(m);
    else m.clave = claveSinHora(m.tipo, m.fecha);
  });
  return [...base, ...extra].sort((a, b) => (a.clave < b.clave ? -1 : a.clave > b.clave ? 1 : 0));
}

async function cargarRecorridoImei(lista) {
  const id = Number(lista.dataset.recorrido);
  const estado = document.querySelector(`[data-recorrido-estado="${id}"]`);
  if (!lista.dataset.imeis) return;
  if (estado) estado.textContent = "Buscando movimientos en las demás hojas…";
  try {
    const datos = await llamarExcel({ accion: "recorrido", imeis: lista.dataset.imeis });
    if (!lista.isConnected) return; // ya se hizo otra búsqueda
    lista.innerHTML = pasosHtml(unirRecorrido(pasosPorTarjeta.get(id) || [], datos.movimientos || []));
    if (estado) {
      estado.textContent = datos.errores?.length ? `No se pudieron leer: ${datos.errores.join("; ")}` : "";
      estado.classList.toggle("is-error", !!datos.errores?.length);
    }
  } catch (error) {
    console.error(error);
    if (estado && lista.isConnected) {
      estado.textContent = `No se pudieron cargar los movimientos. (${error.message})`;
      estado.classList.add("is-error");
    }
  }
}

function renderizarDetalleImei(registro) {
  const porClave = new Map(Object.entries(registro).map(([k, v]) => [claveDetalle(k), v]));
  const dato = (clave) => {
    const v = porClave.get(claveDetalle(clave));
    return v === null || v === undefined ? "" : String(v).trim();
  };
  const h = escaparHtml;

  const imei = dato("IMEI").replace(/\D/g, "");
  const imei2 = dato("IMEI 2").replace(/\D/g, "");
  const capacidad = dato("CAPACIDAD");
  const capacidadTexto = /^\d+$/.test(capacidad) ? `${capacidad} GB` : capacidad;
  const color = dato("COLOR");
  const lote = dato("LOTE");
  const grado = dato("GRADO").toUpperCase();

  const fIngreso = dato("FECHA"), fPulido = dato("FECHA DE PULIDO");
  const fBateria = dato("FECHA CAMBIO BATERIA"), fChequeo = dato("FECHA DE CHEQUEO");
  const tecBateria = dato("BATERIA"), tecChequeo = dato("CHEQUEO"), pulidor = dato("PULIDOR");
  const bateriaPasa = claveDetalle(tecBateria) === "PASA";

  // Estado general (el paso más avanzado que tenga)
  let estado = { texto: "Ingresado", clase: "neutro" };
  if (fPulido || pulidor) estado = { texto: "En taller · pulido", clase: "proceso" };
  if (fBateria || bateriaPasa) estado = { texto: "En taller · batería", clase: "proceso" };
  if (fChequeo) estado = { texto: "Listo · chequeado", clase: "listo" };

  // Batería (en el Excel viene como fracción: 0.84 = 84%)
  const bateriaCruda = dato("% BATERIA");
  const bateriaNum = Number(bateriaCruda);
  const pct = bateriaCruda !== "" && !isNaN(bateriaNum) ? Math.round(bateriaNum <= 1 ? bateriaNum * 100 : bateriaNum) : null;
  const claseBateria = pct === null ? "" : pct >= 80 ? "is-bien" : pct >= 70 ? "is-medio" : "is-mal";
  const RADIO = 34, CIRC = 2 * Math.PI * RADIO;
  const anillo = `
    <svg class="eq-anillo ${claseBateria}" viewBox="0 0 80 80" aria-hidden="true">
      <circle cx="40" cy="40" r="${RADIO}" class="eq-anillo-fondo"/>
      ${pct === null ? "" : `<circle cx="40" cy="40" r="${RADIO}" class="eq-anillo-valor"
        stroke-dasharray="${((CIRC * Math.min(pct, 100)) / 100).toFixed(1)} ${CIRC.toFixed(1)}" transform="rotate(-90 40 40)"/>`}
    </svg>`;

  // Identificación
  const filaId = (etiqueta, valor, copiable) => valor ? `
    <div class="eq-id-fila">
      <span class="eq-id-etiqueta">${h(etiqueta)}</span>
      <span class="eq-id-valor">${h(valor)}</span>
      ${copiable ? `<button type="button" class="eq-copiar" data-copiar="${h(valor)}" title="Copiar" aria-label="Copiar ${h(etiqueta)}">⧉</button>` : ""}
    </div>` : "";
  const extrasId = [
    ["Habilitador", dato("HABILITADOR")],
    ["Grado origen", dato("GRADO ORIGEN")],
  ].filter(([, v]) => v);

  // Incidencias
  const incidencias = [
    ["Falla", dato("FALLA")],
    ["Mensaje", dato("MENSAJE")],
    ["Observaciones", dato("OBSERVACIONES")],
    ["Pieza cambiada", dato("PIEZA CAMBIADA (ORIGINAL)")],
  ].filter(([, v]) => v);
  const mancha = dato("MANCHA DE CAMARA");

  // Recorrido en el taller
  // Recorrido en el taller: pasos de la hoja del año. Los movimientos de
  // las otras hojas (EQUI. POR TEC., REPARADOS, etc.) se agregan después,
  // al llegar (ver cargarRecorridoImei).
  const pasosBase = [
    // `orden`: para ordenar pasos del mismo día que no traen hora.
    { icono: "ingreso", titulo: "Ingreso", fecha: fIngreso, hora: "", orden: "00:00", quien: fIngreso ? "Recepción" : "" },
    // Columna PULIDO = "NO": no se pule; se muestra "NO" en vez de "Pendiente".
    { icono: "pulido", titulo: "Pulido", fecha: fPulido, hora: "", orden: "12:00", quien: comoNombre(pulidor), nota: !fPulido && claveDetalle(dato("PULIDO")) === "NO" ? "NO" : "" },
    {
      icono: "bateria", titulo: "Cambio de batería", fecha: fBateria, hora: "", orden: "23:57",
      quien: bateriaPasa ? "No requirió (pasa)" : comoNombre(tecBateria),
    },
    { icono: "chequeo", titulo: "Chequeo", fecha: fChequeo, hora: "", orden: "23:58", quien: comoNombre(tecChequeo) },
  ].map((p) => ({ ...p, hecho: !!(p.fecha || p.quien) }));
  const idRecorrido = ++contadorRecorridos;
  pasosPorTarjeta.set(idRecorrido, pasosBase);
  const imeisRecorrido = [imei, imei2].filter(Boolean).join(",");

  // "NOVIEMBRE 2026C" -> "Noviembre 2026C"
  const loteTexto = comoFrase(lote).replace(/(\d)([a-z]+)$/, (_, d, l) => d + l.toUpperCase());

  return `
    <article class="imei-result-block eq-tarjeta">
      <header class="eq-cabecera">
        <div class="eq-icono-equipo" aria-hidden="true">
          <svg viewBox="0 0 24 24"><rect x="7" y="3" width="10" height="18" rx="2.5"/><path d="M11 17.5h2"/></svg>
        </div>
        <div class="eq-titulos">
          <h3 class="eq-nombre">${h(nombreModeloBonito(dato("MODELO")) || "Equipo")}${capacidadTexto ? ` <span class="eq-capacidad">· ${h(capacidadTexto)}</span>` : ""}</h3>
          <div class="eq-chips">
            ${color ? `<span class="eq-chip"><span class="eq-punto" style="background:${colorDeEquipo(color)}"></span>${h(comoFrase(color))}</span>` : ""}
            ${lote ? `<span class="eq-chip">Lote <strong>${h(loteTexto)}</strong></span>` : ""}
            ${dato("HOJA") ? `<span class="eq-chip eq-chip--tenue">Hoja ${h(dato("HOJA"))}</span>` : ""}
          </div>
        </div>
        <div class="eq-cabecera-der">
          ${grado ? `
          <div class="eq-grado eq-grado--${h(grado.charAt(0))}">
            <span class="eq-grado-letra">${h(grado)}</span>
            <span class="eq-grado-etiqueta">Grado</span>
          </div>` : ""}
          <div class="eq-estado">
            <span class="eq-estado-pill eq-estado--${estado.clase}"><span class="eq-estado-punto"></span>${h(estado.texto)}</span>
          </div>
        </div>
      </header>

      <div class="eq-secciones">
        <section class="eq-seccion">
          <h4 class="eq-seccion-titulo">Identificación</h4>
          ${filaId("IMEI", imei, true)}
          ${filaId("IMEI 2", imei2, true)}
          ${filaId("N° modelo", dato("N° MODELO"), false)}
          ${extrasId.map(([e, v]) => filaId(e, v, false)).join("")}
        </section>

        <section class="eq-seccion">
          <h4 class="eq-seccion-titulo">Batería</h4>
          <div class="eq-bateria">
            <div class="eq-anillo-caja">
              ${anillo}
              <span class="eq-anillo-texto">${pct === null ? "—" : pct + "%"}</span>
            </div>
            <div class="eq-ciclos">
              <span class="eq-id-etiqueta">Ciclos</span>
              <strong>${h(dato("CICLOS") || "—")}</strong>
            </div>
          </div>
        </section>

        <section class="eq-seccion">
          <h4 class="eq-seccion-titulo">Estado</h4>
          <div class="eq-mancha">
            <span>Mancha de cámara</span>
            ${mancha ? `<span class="eq-etiqueta-aviso">${h(comoFrase(mancha))}</span>` : `<span class="eq-etiqueta-ok">No</span>`}
          </div>
          <h4 class="eq-seccion-titulo eq-seccion-titulo--sub">Incidencias</h4>
          ${incidencias.length
            ? `<ul class="eq-incidencias">${incidencias.map(([e, v]) => `<li><span class="eq-id-etiqueta">${h(e)}</span><span>${h(v)}</span></li>`).join("")}</ul>`
            : `<div class="eq-sin-incidencias"><span class="eq-check" aria-hidden="true">✓</span> Sin falla, mensaje, observaciones ni piezas cambiadas</div>`}
        </section>
      </div>

      <section class="eq-recorrido">
        <h4 class="eq-seccion-titulo">Recorrido en el taller</h4>
        <ol class="eq-pasos" data-recorrido="${idRecorrido}" data-imeis="${h(imeisRecorrido)}">${pasosHtml(pasosBase)}</ol>
        <p class="eq-recorrido-estado" data-recorrido-estado="${idRecorrido}"></p>
      </section>

    </article>`;
}

// ----------------------------------------------------------
// Historial de un IMEI (correos de JotForm: recepción + informe técnico)
// Lo usa Garantías (garantias.js); Producción ya no lo muestra.
// ----------------------------------------------------------
// `claseVacio` es la clase CSS de los mensajes informativos (no error):
// Producción usa "imei-not-found", pero Garantías (que reutiliza esta
// misma función) usa "ranking-empty" para que combine con el resto de
// su vista.
function renderizarHistorialImei(datos, claseVacio = "imei-not-found") {
  if (datos.eventos.length === 0) {
    return `<p class="${claseVacio}">No se encontraron correos de JotForm para este IMEI.</p>`;
  }

  const avisoClientes = datos.clientesDistintos > 1
    ? `<p class="aviso-clientes-imei">⚠ ${datos.clientesDistintos} clientes distintos han tenido este equipo: ${escaparHtml(datos.clientes.map((c) => c.nombre || c.correo).join(", "))}</p>`
    : `<p class="${claseVacio}">${datos.clientesDistintos} cliente registrado para este equipo.</p>`;

  const eventosHtml = datos.eventos.map((ev) => renderizarEventoHistorial(ev, datos.imei)).join("");

  return `<div class="historial-imei">${avisoClientes}${eventosHtml}</div>`;
}

// Un ticket trae dos correos separados (Recepción e Informe Técnico).
// Se muestran como una sola tarjeta con dos secciones (una por cada
// correo), separadas por una línea — cada una repite el ticket y su
// propia fecha, igual que en el papel que arma JotForm.
function renderizarEventoHistorial(ev, imei) {
  const seccionRecepcion = ev.fechaRecepcion || ev.falla
    ? `
      <div class="historial-seccion">
        <div class="historial-seccion-titulo">
          <span class="historial-seccion-nombre">Recepción</span>
          <span class="historial-seccion-meta"><strong>${escaparHtml(ev.ticket || "—")}</strong>${escaparHtml(formatearFechaClave(ev.fechaRecepcion))}</span>
        </div>
        <div class="historial-columnas">
          ${columnaHistorial([
            ["Razón", ev.razon],
            ["Sede", ev.sede],
            ["Comprobante", ev.comprobante],
            // fechaComprobante no se reformatea: a diferencia de
            // fechaRecepcion/fechaInforme (que arma este script con
            // Utilities.formatDate), este texto es tal cual lo escribió
            // JotForm en la tabla del correo (ya en formato DD-MM-AAAA).
            ["Fecha de comprobante", ev.fechaComprobante],
          ])}
          ${columnaHistorial([
            ["Nombre", ev.nombre],
            ["Correo", ev.correo],
            ["Teléfono", ev.telefono],
            ["Modelo", ev.modelo],
            ["IMEI", imei],
          ])}
        </div>
        ${cajaTextoHistorial("Problema reportado por el cliente", ev.falla)}
      </div>`
    : "";

  const seccionInforme = ev.fechaInforme || ev.diagnostico
    ? `
      <div class="historial-seccion">
        <div class="historial-seccion-titulo">
          <span class="historial-seccion-nombre">Informe</span>
          <span class="historial-seccion-meta"><strong>${escaparHtml(ev.ticket || "—")}</strong>${escaparHtml(formatearFechaClave(ev.fechaInforme))}</span>
        </div>
        <div class="historial-columnas">
          ${columnaHistorial([["Conclusión del caso/ticket", ev.conclusion]])}
          ${columnaHistorial([["Técnico", ev.tecnico]])}
        </div>
        ${cajaTextoHistorial("Diagnostico técnico y conclusión", ev.diagnostico)}
      </div>`
    : "";

  return `<div class="historial-evento">${seccionRecepcion}${seccionInforme}</div>`;
}

// Una columna de "etiqueta: valor" (el mismo look que ya usa el detalle
// de Producción). Los pares sin valor no ocupan espacio; si la columna
// entera queda vacía, no se dibuja.
function columnaHistorial(pares) {
  const campos = pares
    .filter(([, valor]) => valor)
    .map(
      ([etiqueta, valor]) => `
      <div class="imei-field">
        <span class="imei-field-label">${escaparHtml(etiqueta)}</span>
        <span class="imei-field-value">${escaparHtml(valor)}</span>
      </div>`
    )
    .join("");
  return campos ? `<div class="historial-columna">${campos}</div>` : "";
}

// Recuadro para el texto largo (falla / diagnóstico), con los saltos
// de línea que ya vienen del correo.
function cajaTextoHistorial(titulo, texto) {
  if (!texto) return "";
  return `
    <div class="historial-caja-texto">
      <span class="historial-caja-titulo">${escaparHtml(titulo)}</span>
      ${escaparHtml(texto).replace(/\n/g, "<br>")}
    </div>`;
}

function formatearFechaClave(clave) {
  if (!clave) return "—";
  const [anio, mes, dia] = clave.split("-");
  return `${dia}/${mes}/${anio}`;
}

const MIN_DIGITOS_IMEI = 4;

let temporizadorImei = null;
let idBusquedaImei = 0;

// Espera a que el usuario deje de escribir antes de consultar, para no
// mandar una petición por cada tecla.
function programarBusquedaImei() {
  clearTimeout(temporizadorImei);
  temporizadorImei = setTimeout(buscarPorImei, 400);
}

async function buscarPorImei() {
  const texto = el.buscadorImei.value.trim();
  const id = ++idBusquedaImei; // invalida cualquier búsqueda anterior aún en curso

  if (!texto) {
    el.panelBusquedaImei.hidden = true;
    el.resultadoImei.innerHTML = "";
    return;
  }

  const busquedaLimpia = texto.replace(/\s+/g, "");

  el.panelBusquedaImei.hidden = false;

  if (busquedaLimpia.length < MIN_DIGITOS_IMEI) {
    el.resultadoImei.innerHTML =
      `<p class="imei-not-found">Escribe al menos ${MIN_DIGITOS_IMEI} dígitos del IMEI.</p>`;
    return;
  }

  el.resultadoImei.innerHTML = '<p class="imei-not-found">Buscando…</p>';

  try {
    const respuesta = await llamarExcel({ imei: busquedaLimpia });
    if (id !== idBusquedaImei) return; // el usuario ya escribió otra cosa

    if (respuesta.filas.length === 0) {
      el.resultadoImei.innerHTML =
        '<p class="imei-not-found">No se encontró ningún equipo con ese IMEI.</p>';
      return;
    }

    pasosPorTarjeta.clear();
    let html = respuesta.filas.map(renderizarDetalleImei).join("");
    if (respuesta.total > respuesta.filas.length) {
      html += `<p class="imei-not-found">Mostrando ${respuesta.filas.length} de ${respuesta.total} coincidencias. Escribe más dígitos para acotar.</p>`;
    }
    el.resultadoImei.innerHTML = html;
    // Movimientos de las demás hojas: solo para las primeras tarjetas
    // (con muchas coincidencias sería pedir demasiado a la vez).
    el.resultadoImei.querySelectorAll(".eq-pasos[data-recorrido]").forEach((lista, i) => {
      if (i < 3) cargarRecorridoImei(lista);
      else {
        const estado = document.querySelector(`[data-recorrido-estado="${lista.dataset.recorrido}"]`);
        if (estado) estado.innerHTML = `<button type="button" class="btn-historial-imei eq-btn-movimientos" data-recorrido="${lista.dataset.recorrido}">Ver movimientos en las demás hojas</button>`;
      }
    });
  } catch (error) {
    if (id !== idBusquedaImei) return;
    console.error(error);
    el.resultadoImei.innerHTML =
      `<p class="imei-not-found">No se pudo buscar. (${escaparHtml(error.message)})</p>`;
  }
}

// ============================================================
// 8. UTILIDADES
// ============================================================
// Evita que texto proveniente de la hoja rompa el HTML o inyecte
// código si alguien escribe algo raro en una celda.
function escaparHtml(texto) {
  const div = document.createElement("div");
  div.textContent = String(texto);
  // textContent -> innerHTML escapa & < > pero NO las comillas (no hacen
  // falta dentro de un nodo de texto). Varias vistas también usan esta
  // función para armar atributos (ej. data-imei="${escaparHtml(...)}"),
  // donde una comilla sin escapar sí podría cortar el atributo — se
  // escapan aquí también, así el resultado es seguro en los dos casos.
  return div.innerHTML.replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

// ============================================================
// 9. EVENTOS
// ============================================================
el.btnRefrescar.addEventListener("click", () => {
  cargarDatos();
  cargarEntregas();
});

// Subpestañas de Producción: "Resumen" (métricas, rankings, modelos) y
// "Equipos por técnico" (escaneo + lista). Desde/Hasta/Lote solo
// filtran el Resumen, así que se ocultan en la otra. La última elegida
// se recuerda en este navegador.
const CLAVE_SUBPESTANA = "catapu-produccion-subpestana";

function mostrarSubpestanaProduccion(nombre) {
  document.querySelectorAll("#vista-produccion .subpestana").forEach((boton) => {
    const activa = boton.dataset.subpestana === nombre;
    boton.classList.toggle("is-activa", activa);
    boton.setAttribute("aria-selected", String(activa));
  });
  // Solo las que quedaron (auth.js quita las que la cuenta no puede ver).
  document.querySelectorAll("#vista-produccion .subpanel").forEach((panel) => {
    panel.hidden = panel.id !== `prod-sub-${nombre}`;
  });
  document.querySelectorAll("#vista-produccion .solo-resumen").forEach((control) => {
    control.hidden = nombre !== "resumen";
  });
  // El aviso "Desde es posterior a Hasta" es del Resumen; al volver, se revalida.
  if (nombre === "resumen") aplicarFiltrosYRenderizar();
  else el.avisoRango.hidden = true;
  try {
    localStorage.setItem(CLAVE_SUBPESTANA, nombre);
  } catch (error) {
    // sin almacenamiento (modo privado, etc.): simplemente no se recuerda
  }
}

document.querySelectorAll("#vista-produccion .subpestana").forEach((boton) => {
  boton.addEventListener("click", () => mostrarSubpestanaProduccion(boton.dataset.subpestana));
});

// Al arrancar (ya aplicados los permisos): la última elegida si la
// cuenta todavía la ve; si no, la primera que le quede.
function elegirSubpestanaInicial() {
  const disponibles = [...document.querySelectorAll("#vista-produccion .subpestana[data-subpestana]")]
    .map((boton) => boton.dataset.subpestana);
  if (!disponibles.length) return;
  let guardada = null;
  try {
    guardada = localStorage.getItem(CLAVE_SUBPESTANA);
  } catch (error) {
    // sin almacenamiento: la primera
  }
  mostrarSubpestanaProduccion(disponibles.includes(guardada) ? guardada : disponibles[0]);
}
el.fechaDesde.addEventListener("change", aplicarFiltrosYRenderizar);
el.fechaHasta.addEventListener("change", aplicarFiltrosYRenderizar);
// Al cambiar una fecha se pasa solo a "Mostrar" (abiertos y cerrados de ese rango).
el.entregasFechaDesde.addEventListener("change", mostrarEntregasPorFecha);
el.entregasFechaHasta.addEventListener("change", mostrarEntregasPorFecha);
function mostrarEntregasPorFecha() {
  modoEntregas = "mostrar";
  actualizarBotonesModoEntregas();
  renderizarEntregasFiltradas();
}
el.entregasBtnMostrar.addEventListener("click", mostrarEntregasPorFecha);
el.entregasBtnAbierto.addEventListener("click", () => {
  modoEntregas = "abierto";
  actualizarBotonesModoEntregas();
  renderizarEntregasFiltradas();
});
actualizarBotonesModoEntregas(); // estado visual inicial ("Abierto" activo)

// Asignar y Cerrar: cada columna escanea, pega, quita, limpia y acepta lo suyo.
for (const [modo, e] of Object.entries(escaneos)) {
  e.input.addEventListener("keydown", (evento) => {
    if (evento.key !== "Enter") return;
    evento.preventDefault();
    agregarImeiEscaneo(modo, e.input.value);
    e.input.value = "";
    e.input.focus(); // para seguir escaneando sin tocar el mouse
  });
  // Pegar varios IMEI de una vez: el input es de una sola línea y el
  // navegador juntaría los saltos de línea, así que se procesa el texto
  // pegado directamente.
  e.input.addEventListener("paste", (evento) => {
    const texto = (evento.clipboardData || window.clipboardData).getData("text");
    if (!/[\s,;]/.test(texto.trim())) return; // un solo IMEI: pegado normal, luego Enter
    evento.preventDefault();
    agregarListaImeiEscaneo(modo, texto);
    e.input.value = "";
  });
  e.lista.addEventListener("click", (evento) => {
    const quitar = evento.target.closest(".tk-foto-quitar");
    if (quitar) quitarImeiEscaneo(modo, Number(quitar.dataset.indice));
  });
  e.limpiar.addEventListener("click", () => {
    e.imeis = [];
    e.status.textContent = "";
    e.status.classList.remove("is-error");
    renderizarListaEscaneo(modo);
  });
  e.aceptar.addEventListener("click", () => aceptarEscaneo(modo));
}
// Campos de cierre por IMEI (solo en la columna Cerrar).
const escaneoCerrar = escaneos.cerrar;
escaneoCerrar.lista.addEventListener("click", (evento) => {
  const mas = evento.target.closest(".tk-escaneo-mas-reparacion");
  if (mas) {
    const item = escaneoCerrar.imeis[Number(mas.dataset.indice)];
    if (!item) return;
    item.extras.push({ reparacion: "", categoria: "", tecnico: "" });
    renderizarListaEscaneo("cerrar");
    const campos = escaneoCerrar.lista.querySelectorAll(`input[data-indice="${mas.dataset.indice}"][data-extra]`);
    if (campos.length) campos[campos.length - 1].focus();
    return;
  }
  const quitarExtra = evento.target.closest(".tk-escaneo-quitar-extra");
  if (quitarExtra) {
    const item = escaneoCerrar.imeis[Number(quitarExtra.dataset.indice)];
    if (item) item.extras.splice(Number(quitarExtra.dataset.extra), 1);
    renderizarListaEscaneo("cerrar");
    return;
  }
  const boton = evento.target.closest(".tk-mensaje-dropdown-boton");
  if (boton) {
    const menu = boton.closest(".tk-mensaje-dropdown");
    const panel = menu.querySelector(".tk-mensaje-dropdown-panel");
    cerrarMenusMensaje(menu);
    panel.hidden = !panel.hidden;
    boton.setAttribute("aria-expanded", String(!panel.hidden));
  }
});
escaneoCerrar.lista.addEventListener("change", (evento) => {
  const casilla = evento.target.closest(".tk-mensaje-dropdown-panel input[type=checkbox]");
  if (casilla) {
    const item = escaneoCerrar.imeis[Number(casilla.dataset.indice)];
    if (!item) return;
    const valor = Number(casilla.dataset.valor);
    if (casilla.checked) {
      if (!item.mensaje.includes(valor)) item.mensaje.push(valor);
    } else {
      item.mensaje = item.mensaje.filter((n) => n !== valor);
    }
    casilla.closest(".tk-mensaje-dropdown").querySelector(".tk-mensaje-dropdown-boton").textContent =
      etiquetaMensaje(item.mensaje);
    return;
  }
  const mancha = evento.target.closest(".tk-escaneo-mancha input");
  if (mancha) {
    const item = escaneoCerrar.imeis[Number(mancha.dataset.indice)];
    if (item) item.mancha = mancha.checked;
    return;
  }
  const campo = evento.target.closest("select.tk-escaneo-campo");
  if (campo) {
    const item = escaneoCerrar.imeis[Number(campo.dataset.indice)];
    if (item) destinoDelCampo(item, campo)[campo.dataset.campo] = campo.value;
    // El destino cambia qué campos se muestran (Reparación / Observación / Motivo).
    if (campo.dataset.campo === "destino") renderizarListaEscaneo("cerrar");
  }
});
escaneoCerrar.lista.addEventListener("input", (evento) => {
  const campo = evento.target.closest("input.tk-escaneo-campo");
  if (!campo) return;
  const item = escaneoCerrar.imeis[Number(campo.dataset.indice)];
  if (item) destinoDelCampo(item, campo)[campo.dataset.campo] = campo.value;
});
// Un campo de una reparación agregada (data-extra) escribe en esa reparación.
function destinoDelCampo(item, campo) {
  return campo.dataset.extra !== undefined ? item.extras[Number(campo.dataset.extra)] || {} : item;
}
// Cierra el desplegable de "Mensaje" al hacer clic fuera de él.
document.addEventListener("click", (evento) => {
  if (evento.target.closest(".tk-mensaje-dropdown")) return;
  cerrarMenusMensaje(null);
});
// Filtro de lotes (selección múltiple).
el.filtroLoteBoton.addEventListener("click", () => abrirPanelLotes(el.filtroLotePanel.hidden));
el.filtroLoteBuscar.addEventListener("input", () => filtrarListaLotes(el.filtroLoteBuscar.value));
el.filtroLoteLista.addEventListener("change", (evento) => {
  const casilla = evento.target;
  if (casilla.checked) lotesSeleccionados.add(casilla.value);
  else lotesSeleccionados.delete(casilla.value);
  actualizarTextoLotes();
  aplicarFiltrosYRenderizar();
});
el.filtroLoteTodos.addEventListener("click", () => {
  lotesSeleccionados.clear();
  el.filtroLoteLista.querySelectorAll("input").forEach((casilla) => (casilla.checked = false));
  actualizarTextoLotes();
  aplicarFiltrosYRenderizar();
});
// Filtro de modelos de "Equipos por técnico" (selección múltiple).
el.filtroModeloBoton.addEventListener("click", () => abrirPanelModelos(el.filtroModeloPanel.hidden));
el.filtroModeloBuscar.addEventListener("input", () => filtrarListaModelos(el.filtroModeloBuscar.value));
el.filtroModeloLista.addEventListener("change", (evento) => {
  const casilla = evento.target;
  if (casilla.checked) modelosSeleccionados.add(casilla.value);
  else modelosSeleccionados.delete(casilla.value);
  renderizarEntregasFiltradas();
});
el.filtroModeloTodos.addEventListener("click", () => {
  modelosSeleccionados.clear();
  renderizarEntregasFiltradas();
});
el.filtroModelo.addEventListener("keydown", (evento) => {
  if (evento.key === "Escape" && !el.filtroModeloPanel.hidden) {
    abrirPanelModelos(false);
    el.filtroModeloBoton.focus();
  }
});
// Los paneles se cierran al hacer clic fuera o con Escape.
document.addEventListener("click", (evento) => {
  if (!el.filtroLotePanel.hidden && !el.filtroLote.contains(evento.target)) abrirPanelLotes(false);
  // composedPath: la lista se redibuja al marcar, y el elemento clicado
  // puede quedar fuera del DOM.
  if (!el.filtroModeloPanel.hidden && !evento.composedPath().includes(el.filtroModelo)) abrirPanelModelos(false);
});
el.filtroLote.addEventListener("keydown", (evento) => {
  if (evento.key === "Escape" && !el.filtroLotePanel.hidden) {
    abrirPanelLotes(false);
    el.filtroLoteBoton.focus();
  }
});

// Filtro por técnico en "Encajados por modelo" (ver seleccionarTecnicoChequeo).
el.rankingChequeo.addEventListener("click", (evento) => {
  const fila = evento.target.closest(".ranking-row--seleccionable");
  if (fila) seleccionarTecnicoChequeo(fila.dataset.nombre);
});
el.rankingChequeo.addEventListener("keydown", (evento) => {
  const fila = evento.target.closest(".ranking-row--seleccionable");
  if (fila && (evento.key === "Enter" || evento.key === " ")) {
    evento.preventDefault();
    seleccionarTecnicoChequeo(fila.dataset.nombre);
  }
});
el.rankingBateria.addEventListener("click", (evento) => {
  const fila = evento.target.closest(".ranking-row--seleccionable");
  if (fila) seleccionarTecnicoBateria(fila.dataset.nombre);
});
el.rankingBateria.addEventListener("keydown", (evento) => {
  const fila = evento.target.closest(".ranking-row--seleccionable");
  if (fila && (evento.key === "Enter" || evento.key === " ")) {
    evento.preventDefault();
    seleccionarTecnicoBateria(fila.dataset.nombre);
  }
});
el.resumenEncajados.addEventListener("click", () => {
  if (tecnicoChequeoSeleccionado) seleccionarTecnicoChequeo(null);
});
el.resumenEncajados.addEventListener("keydown", (evento) => {
  if (tecnicoChequeoSeleccionado && (evento.key === "Enter" || evento.key === " ")) {
    evento.preventDefault();
    seleccionarTecnicoChequeo(null);
  }
});
el.buscadorImei.addEventListener("input", programarBusquedaImei);
if (el.btnTema) {
  el.btnTema.addEventListener("click", () => aplicarTema(temaActual() === "light" ? "dark" : "light"));
}
el.tablaModelos.addEventListener("click", (evento) => {
  const fila = evento.target.closest(".fila-modelo");
  if (fila) alternarColores(fila);
});
el.resultadoImei.addEventListener("click", (evento) => {
  const verMovimientos = evento.target.closest(".eq-btn-movimientos");
  if (verMovimientos) {
    const lista = el.resultadoImei.querySelector(`.eq-pasos[data-recorrido="${verMovimientos.dataset.recorrido}"]`);
    if (lista) cargarRecorridoImei(lista);
  }
  const copiar = evento.target.closest(".eq-copiar");
  if (copiar && navigator.clipboard) {
    navigator.clipboard.writeText(copiar.dataset.copiar).then(() => {
      copiar.textContent = "✓";
      setTimeout(() => (copiar.textContent = "⧉"), 1200);
    }).catch(() => {});
  }
});
el.tablaModelos.addEventListener("keydown", (evento) => {
  const fila = evento.target.closest(".fila-modelo");
  if (fila && (evento.key === "Enter" || evento.key === " ")) {
    evento.preventDefault();
    alternarColores(fila);
  }
});
el.tablaEntregas.addEventListener("click", (evento) => {
  const fila = evento.target.closest(".fila-modelo");
  if (fila) alternarColores(fila, true);
});
el.tablaEntregas.addEventListener("keydown", (evento) => {
  const fila = evento.target.closest(".fila-modelo");
  if (fila && (evento.key === "Enter" || evento.key === " ")) {
    evento.preventDefault();
    alternarColores(fila, true);
  }
});

// ============================================================
// 10. NAVEGACIÓN ENTRE VISTAS
// ============================================================
// Cada vista registra su cargador en `cargadoresDeVista`. Al abrir la
// página se lanzan TODOS a la vez, así los datos de cada pestaña ya
// están listos (o casi) cuando el usuario cambia de una a otra.
const cargadoresDeVista = {
  produccion: () => {
    cargarDatos();
    cargarEntregas();
    iniciarEnVivo();
  },
};

function mostrarVista(nombre) {
  // Vista que no existe (o que la cuenta no puede ver): la primera del menú.
  if (!document.getElementById(`vista-${nombre}`)) {
    nombre = document.querySelector(".nav-link[data-vista]")?.dataset.vista || "";
  }

  document.querySelectorAll(".vista").forEach((vista) => {
    vista.hidden = vista.id !== `vista-${nombre}`;
  });
  document.querySelectorAll(".nav-link[data-vista]").forEach((enlace) => {
    enlace.classList.toggle("nav-link--active", enlace.dataset.vista === nombre);
  });
}

const vistaDesdeHash = () => location.hash.replace("#", "") || "produccion";

window.addEventListener("hashchange", () => mostrarVista(vistaDesdeHash()));

// ============================================================
// 11. ARRANQUE
// ============================================================
// No se auto-ejecuta: la dispara auth.js una sola vez que confirma que
// hay sesión iniciada (ver mostrarApp() ahí). Para ese entonces
// reparacion.js/garantias.js/tickets.js ya registraron su cargador en
// cargadoresDeVista (auth.js espera a DOMContentLoaded antes de llamarla).
window.iniciarApp = function () {
  elegirSubpestanaInicial();
  mostrarVista(vistaDesdeHash());
  Object.values(cargadoresDeVista).forEach((cargar) => cargar());
};

// ============================================================
// 11. PULIDOS (subpestaña de Producción)
// ============================================================
// Se escanean varios IMEI, se elige quién los pulió y al "Aceptar" la
// función anota en la pestaña "2026" PULIDOR (nombre) y FECHA DE PULIDO
// (hoy) en la fila de cada IMEI. Si un IMEI ya tenía pulidor, no se pisa.
const pulido = {
  pulidor: document.getElementById("pulido-pulidor"),
  input: document.getElementById("pulido-imei-input"),
  lista: document.getElementById("pulido-lista"),
  aceptar: document.getElementById("pulido-btn-aceptar"),
  limpiar: document.getElementById("pulido-btn-limpiar"),
  status: document.getElementById("pulido-status"),
};
let pulidoImeis = [];

function avisoPulido(texto, esError = false) {
  pulido.status.textContent = texto;
  pulido.status.classList.toggle("is-error", esError);
}

function renderizarListaPulido() {
  document.getElementById("pulido-escaneados").hidden = pulidoImeis.length === 0;
  document.getElementById("pulido-contador").textContent = `Escaneados (${pulidoImeis.length})`;
  pulido.lista.innerHTML = pulidoImeis
    .map((imei, indice) => {
      // Modelo al lado del IMEI si ya está en lo cargado (ayuda a detectar un error de escaneo).
      const datos = mapaImeiTaller.get(imei);
      const detalle = datos
        ? `${datos.modelo} ${datos.capacidad}`.trim()
        : mapaImeiTaller.size ? "no está en 2025/2026" : "";
      const texto = detalle ? `${imei} · ${detalle}` : imei;
      return `
      <div class="tk-foto-seleccionada">
        <span class="tk-foto-seleccionada-nombre">${escaparHtml(texto)}</span>
        <button type="button" class="tk-foto-quitar" data-indice="${indice}" aria-label="Quitar ${escaparHtml(imei)}">✕</button>
      </div>`;
    })
    .join("");
}

// Acepta un IMEI o una lista pegada (separada por saltos de línea, espacios, comas…).
function agregarImeisPulido(texto) {
  const candidatos = String(texto || "").split(/[\s,;]+/).map((v) => v.replace(/\D/g, "")).filter(Boolean);
  const cortos = candidatos.filter((v) => v.length < MIN_DIGITOS_IMEI_ESCANEO);
  const repetidos = [];
  candidatos
    .filter((v) => v.length >= MIN_DIGITOS_IMEI_ESCANEO)
    .forEach((imei) => {
      if (pulidoImeis.includes(imei)) repetidos.push(imei);
      else pulidoImeis.push(imei);
    });
  renderizarListaPulido();

  const avisos = [];
  if (repetidos.length) avisos.push(`Ya estaba en la lista: ${repetidos.join(", ")}.`);
  if (cortos.length) avisos.push(`IMEI muy corto (mín. ${MIN_DIGITOS_IMEI_ESCANEO} dígitos): ${cortos.join(", ")}.`);
  avisoPulido(avisos.join(" "), avisos.length > 0);
}

async function aceptarPulidos() {
  if (pulidoImeis.length === 0) return avisoPulido("Escanea al menos un IMEI antes de aceptar.", true);
  if (!pulido.pulidor.value) return avisoPulido("Elige quién pulió antes de aceptar.", true);

  pulido.aceptar.disabled = true;
  avisoPulido("Guardando…");
  try {
    const datos = await llamarExcel({}, { accion: "registrarPulidos", pulidor: pulido.pulidor.value, imeis: pulidoImeis });
    const partes = [`${datos.pulidos.length} pulido(s) anotado(s).`];
    if (datos.yaPulidos.length) {
      partes.push(`Ya tenían pulidor (no se cambiaron): ${datos.yaPulidos.map((p) => `${p.imei} (${p.pulidor})`).join(", ")}.`);
    }
    if (datos.noEncontrados.length) partes.push(`No están en la hoja 2026: ${datos.noEncontrados.join(", ")}.`);
    avisoPulido(partes.join(" "), datos.yaPulidos.length > 0 || datos.noEncontrados.length > 0);
    // Se quitan de la lista solo los que se anotaron; los otros quedan para revisarlos.
    pulidoImeis = pulidoImeis.filter((imei) => !datos.pulidos.includes(imei));
    renderizarListaPulido();
  } catch (error) {
    console.error(error);
    avisoPulido("No se pudo guardar. (" + error.message + ")", true);
  } finally {
    pulido.aceptar.disabled = false;
    pulido.input.focus();
  }
}

pulido.input.addEventListener("keydown", (evento) => {
  if (evento.key !== "Enter") return;
  evento.preventDefault();
  agregarImeisPulido(pulido.input.value);
  pulido.input.value = "";
  pulido.input.focus(); // para seguir escaneando sin tocar el mouse
});
pulido.input.addEventListener("paste", (evento) => {
  const texto = (evento.clipboardData || window.clipboardData).getData("text");
  if (!/[\s,;]/.test(texto.trim())) return; // un solo IMEI: pegado normal, luego Enter
  evento.preventDefault();
  agregarImeisPulido(texto);
  pulido.input.value = "";
});
pulido.lista.addEventListener("click", (evento) => {
  const quitar = evento.target.closest(".tk-foto-quitar");
  if (!quitar) return;
  pulidoImeis.splice(Number(quitar.dataset.indice), 1);
  renderizarListaPulido();
});
pulido.aceptar.addEventListener("click", aceptarPulidos);
pulido.limpiar.addEventListener("click", () => {
  pulidoImeis = [];
  renderizarListaPulido();
  avisoPulido("");
  pulido.input.focus();
});
