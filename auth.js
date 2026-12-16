// ============================================================
// AUTENTICACIÓN (Supabase Auth) y permisos por cuenta
// ------------------------------------------------------------
// Se carga ANTES que script.js/reparacion.js/garantias.js/tickets.js
// (necesita registrar `supabaseCliente` como global antes de que
// tickets.js lo use, y `iniciarApp` de script.js debe existir antes de
// que este archivo intente llamarlo). No está en un IIFE a propósito:
// `supabaseCliente` es global porque tickets.js lo reutiliza en vez de
// crear su propio cliente.
//
// Qué hace: mientras no haya sesión, muestra #pantalla-login y mantiene
// #app-shell oculto. Al loguearse (o si ya había sesión guardada),
// pide la clave compartida de los Apps Script (ver supabase/tickets.sql,
// tabla "config_privada") y recién ahí muestra el dashboard y arranca
// la carga de datos.
// ============================================================
const SUPABASE_URL = "https://rblulsylqgkhiszkhozu.supabase.co";
const SUPABASE_ANON_KEY = "sb_publishable_2jjeR-dl13PNvF37-5LHCA_5oNvmAcj";

const supabaseCliente = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

const elLogin = {
  pantalla: document.getElementById("pantalla-login"),
  appShell: document.getElementById("app-shell"),
  form: document.getElementById("login-form"),
  correo: document.getElementById("login-correo"),
  clave: document.getElementById("login-clave"),
  boton: document.getElementById("login-boton"),
  error: document.getElementById("login-error"),
  btnSalir: document.getElementById("btn-cerrar-sesion"),
};

let appIniciada = false;

// La clave para los Apps Script que quedan (Garantías, Correos y Orden
// de ingreso / Informe técnico, que no usan Supabase) vive en la tabla "config_privada", legible
// solo por cuentas logueadas — cargarViaJSONP (script.js) la agrega
// sola a cada pedido una vez que queda en window.claveAppsScript.
async function cargarClaveAppsScript() {
  try {
    const { data, error } = await supabaseCliente
      .from("config_privada")
      .select("valor")
      .eq("clave", "apps_script_secreto")
      .single();
    if (!error && data) window.claveAppsScript = data.valor;
  } catch (error) {
    console.error("No se pudo obtener la clave de Apps Script:", error);
  }
}

// Permisos de la cuenta (tabla "usuarios", ver supabase/usuarios.sql;
// se administran en la vista "Configuración"). Lo que no tiene permiso
// se quita de la página (enlace, vista, subpestaña, panel) antes de que
// arranque la app, así ni se piden esos datos. La protección real está
// en Supabase: la función "produccion" y las reglas de las tablas
// revisan los mismos permisos.
const CORREO_ADMIN = "s.bazalarez@catapu.com";
window.esAdmin = false;
window.permisosUsuario = new Set();
// ¿La cuenta tiene este permiso? (clave exacta, p. ej. "equipos.2026")
window.puede = (clave) => window.esAdmin || window.permisosUsuario.has(clave);
// ¿Tiene alguno que empiece así? (p. ej. "equipos." = alguna hoja)
window.puedeAlguno = (prefijo) => window.esAdmin || [...window.permisosUsuario].some((k) => k.startsWith(prefijo));

const quitar = (elemento) => elemento?.remove();

async function aplicarPermisos() {
  const { data } = await supabaseCliente.auth.getUser();
  const correo = String(data.user?.email || "").trim().toLowerCase();
  window.esAdmin = correo === CORREO_ADMIN;
  if (!window.esAdmin) {
    const { data: fila } = await supabaseCliente
      .from("usuarios")
      .select("permisos, activo")
      .eq("correo", correo)
      .maybeSingle();
    window.permisosUsuario = new Set(fila?.activo ? fila.permisos || [] : []);
  }
  const puede = window.puede;

  if (!window.esAdmin) {
    document.querySelectorAll(".solo-admin").forEach(quitar);
    quitar(document.querySelector('.nav-link[data-vista="configuracion"]'));
    quitar(document.getElementById("vista-configuracion"));
    delete cargadoresDeVista.configuracion;
  }
  if (!puede("accion.editar")) document.querySelectorAll(".solo-edicion").forEach(quitar);

  // Subpestañas de Producción y paneles de registro.
  document.querySelectorAll("#vista-produccion .subpestana[data-subpestana]").forEach((boton) => {
    const sub = boton.dataset.subpestana;
    if (!puede(`produccion.${sub}`)) {
      quitar(boton);
      quitar(document.getElementById(`prod-sub-${sub}`));
    }
  });
  if (!puede("accion.registrar_equipos")) quitar(document.getElementById("panel-escaneo"));

  // Hojas de Equipos.
  document.querySelectorAll(".eq-subpestana[data-hoja]").forEach((boton) => {
    if (!puede(`equipos.${boton.dataset.hoja}`)) quitar(boton);
  });
  if (!puede("accion.devoluciones")) quitar(document.getElementById("eq-panel-devolucion"));

  // Vistas completas: se quedan si tienen al menos un permiso.
  const vistaPermitida = {
    produccion: window.puedeAlguno("produccion."),
    reparacion: puede("reparacion"),
    equipos: window.puedeAlguno("equipos."),
    garantias: puede("garantias"),
    tickets: puede("tickets"),
  };
  Object.entries(vistaPermitida).forEach(([vista, permitida]) => {
    if (permitida) return;
    quitar(document.querySelector(`.nav-link[data-vista="${vista}"]`));
    quitar(document.getElementById(`vista-${vista}`));
    delete cargadoresDeVista[vista];
  });

  // Sin ninguna vista: aviso en lugar del dashboard.
  const sinAcceso = !document.querySelector(".nav-link[data-vista]");
  document.getElementById("sin-acceso").hidden = !sinAcceso;
}

async function mostrarApp() {
  await Promise.all([cargarClaveAppsScript(), aplicarPermisos()]);
  elLogin.pantalla.hidden = true;
  elLogin.appShell.hidden = false;
  if (!appIniciada) {
    appIniciada = true;
    window.iniciarApp();
  }
}

function mostrarLogin() {
  elLogin.pantalla.hidden = false;
  elLogin.appShell.hidden = true;
}

elLogin.form.addEventListener("submit", async (evento) => {
  evento.preventDefault();
  elLogin.error.hidden = true;
  elLogin.boton.disabled = true;
  elLogin.boton.textContent = "Ingresando…";

  const { error } = await supabaseCliente.auth.signInWithPassword({
    email: elLogin.correo.value.trim(),
    password: elLogin.clave.value,
  });

  elLogin.boton.disabled = false;
  elLogin.boton.textContent = "Ingresar";

  if (error) {
    elLogin.error.textContent = error.message;
    elLogin.error.hidden = false;
    return;
  }

  await mostrarApp();
});

if (elLogin.btnSalir) {
  elLogin.btnSalir.addEventListener("click", async () => {
    await supabaseCliente.auth.signOut();
    location.reload();
  });
}

document.addEventListener("DOMContentLoaded", async () => {
  // Se espera a DOMContentLoaded para que reparacion.js/garantias.js/
  // tickets.js ya hayan registrado sus cargadores en cargadoresDeVista
  // antes de que iniciarApp() los dispare.
  const { data } = await supabaseCliente.auth.getSession();
  if (data.session) await mostrarApp();
  else mostrarLogin();
});
