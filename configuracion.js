// ============================================================
// VISTA CONFIGURACIÓN — usuarios y permisos (solo administrador)
// ------------------------------------------------------------
// Se carga después de script.js y reutiliza sus globales: llamarExcel,
// escaparHtml y cargadoresDeVista. auth.js quita esta vista (y su
// cargador) a cualquier cuenta que no sea la administradora.
//
// Los permisos se guardan en la tabla "usuarios" (supabase/usuarios.sql)
// a través de la función "produccion", que es la que los hace cumplir.
// ============================================================
(function () {
  const ui = {
    lista: document.getElementById("cfg-lista"),
    editor: document.getElementById("cfg-editor"),
    status: document.getElementById("cfg-status"),
    nuevo: document.getElementById("cfg-btn-nuevo"),
    refrescar: document.getElementById("cfg-btn-refrescar"),
  };
  if (!ui.lista) return;

  // Mismas claves que en la función "produccion" y supabase/usuarios.sql.
  const GRUPOS = [
    {
      titulo: "Producción",
      items: [
        ["produccion.resumen", "Resumen"],
        ["produccion.equipos", "Equipos por técnico"],
        ["produccion.pulidos", "Pulidos (registrar)"],
      ],
    },
    { titulo: "Reparación", items: [["reparacion", "Reparación"]] },
    {
      titulo: "Equipos",
      items: [
        ["equipos.2025", "2025"],
        ["equipos.2026", "2026"],
        ["equipos.EQUI. POR TEC.", "Equi. por técnico"],
        ["equipos.DEVOLUCIONES", "Devoluciones"],
        ["equipos.MUERTOS", "Muertos"],
        ["equipos.PIEZA", "Pieza"],
        ["equipos.REPARACION", "Reparación"],
        ["equipos.REPARADOS", "Reparados"],
      ],
    },
    { titulo: "Garantías y Tickets", items: [["garantias", "Garantías"], ["tickets", "Tickets"]] },
    {
      titulo: "Acciones",
      items: [
        ["accion.registrar_equipos", "Registrar equipos (asignar / cerrar)"],
        ["accion.devoluciones", "Registrar devoluciones"],
        ["accion.editar", "Editar celdas y borrar filas (emergencia)"],
      ],
    },
  ];
  const TODAS = GRUPOS.flatMap((g) => g.items.map(([clave]) => clave));
  const HOJAS_EQUIPOS = TODAS.filter((k) => k.startsWith("equipos."));

  // Roles: atajos que marcan un conjunto de casillas. Si después se
  // cambia alguna casilla suelta, el rol pasa a "Personalizado".
  const ROLES = {
    Supervisor: TODAS,
    "Producción": [
      "produccion.resumen", "produccion.equipos", "produccion.pulidos", "reparacion",
      ...HOJAS_EQUIPOS, "accion.registrar_equipos", "accion.devoluciones",
    ],
    "Técnico": ["produccion.resumen", "produccion.equipos", "reparacion"],
    Pulidor: ["produccion.pulidos"],
    "Solo lectura": ["produccion.resumen", "produccion.equipos", "reparacion", ...HOJAS_EQUIPOS],
  };
  const PERSONALIZADO = "Personalizado";

  let usuarios = [];
  let seleccionado = null; // correo, o "" para uno nuevo

  function aviso(texto, esError = false) {
    ui.status.textContent = texto;
    ui.status.hidden = !texto;
    ui.status.classList.toggle("is-error", esError);
  }

  function rolSegunPermisos(permisos) {
    const marcados = new Set(permisos);
    const igual = Object.entries(ROLES).find(
      ([, claves]) => claves.length === marcados.size && claves.every((k) => marcados.has(k))
    );
    return igual ? igual[0] : PERSONALIZADO;
  }

  // ----------------------------------------------------------
  // Lista de usuarios
  // ----------------------------------------------------------
  function etiquetaEstado(u) {
    if (u.admin) return '<span class="badge-estado cfg-badge--admin">Administrador</span>';
    if (!u.activo && u.rol === "Sin acceso") return '<span class="badge-estado badge-estado--warn">Sin acceso</span>';
    if (!u.activo) return '<span class="badge-estado badge-estado--bad">Desactivado</span>';
    return `<span class="badge-estado cfg-badge">${escaparHtml(u.rol || PERSONALIZADO)}</span>`;
  }

  function renderizarLista() {
    if (!usuarios.length) {
      ui.lista.innerHTML = '<p class="ranking-empty">No hay usuarios.</p>';
      return;
    }
    ui.lista.innerHTML = usuarios
      .map((u) => {
        const activo = u.correo === seleccionado ? " is-seleccionado" : "";
        const nombre = u.nombre || u.correo;
        return `
        <button type="button" class="cfg-usuario${activo}" role="listitem" data-correo="${escaparHtml(u.correo)}">
          <span class="cfg-usuario-texto">
            <span class="cfg-usuario-nombre">${escaparHtml(nombre)}</span>
            ${u.nombre ? `<span class="cfg-usuario-correo">${escaparHtml(u.correo)}</span>` : ""}
          </span>
          ${etiquetaEstado(u)}
        </button>`;
      })
      .join("");
  }

  // ----------------------------------------------------------
  // Editor de un usuario
  // ----------------------------------------------------------
  function renderizarEditor() {
    if (seleccionado === null) {
      ui.editor.hidden = true;
      return;
    }
    const nuevo = seleccionado === "";
    const u = nuevo
      ? { correo: "", nombre: "", rol: "Técnico", permisos: ROLES["Técnico"], activo: true }
      : usuarios.find((x) => x.correo === seleccionado);
    if (!u) {
      seleccionado = null;
      ui.editor.hidden = true;
      return;
    }
    ui.editor.hidden = false;

    if (u.admin) {
      ui.editor.innerHTML = `
        <h3 class="escaneo-subtitulo">${escaparHtml(u.correo)}</h3>
        <p class="cfg-nota">La cuenta administradora siempre ve todo y es la única que entra a Configuración.</p>`;
      return;
    }

    const marcados = new Set(u.permisos || []);
    const rol = nuevo ? u.rol : rolSegunPermisos(u.permisos || []);
    const opcionesRol = [...Object.keys(ROLES), PERSONALIZADO]
      .map((r) => `<option value="${escaparHtml(r)}"${r === rol ? " selected" : ""}>${escaparHtml(r)}</option>`)
      .join("");
    const grupos = GRUPOS.map(
      (g) => `
      <fieldset class="cfg-grupo">
        <legend>${escaparHtml(g.titulo)}</legend>
        ${g.items
          .map(
            ([clave, texto]) => `
          <label class="tk-check">
            <input type="checkbox" name="permiso" value="${escaparHtml(clave)}"${marcados.has(clave) ? " checked" : ""} />
            ${escaparHtml(texto)}
          </label>`
          )
          .join("")}
      </fieldset>`
    ).join("");

    ui.editor.innerHTML = `
      <h3 class="escaneo-subtitulo">${nuevo ? "Nuevo usuario" : escaparHtml(u.nombre || u.correo)}</h3>
      ${!nuevo && !u.tieneCuenta ? '<p class="cfg-nota">Esta cuenta ya no existe en el inicio de sesión de Supabase.</p>' : ""}
      <div class="cfg-campos">
        <label class="control">
          <span class="control-label">Correo</span>
          <input type="email" class="search-box" name="correo" value="${escaparHtml(u.correo)}" ${nuevo ? "required" : "readonly"} autocomplete="off" />
        </label>
        <label class="control">
          <span class="control-label">Nombre</span>
          <input type="text" class="search-box" name="nombre" value="${escaparHtml(u.nombre || "")}" autocomplete="off" placeholder="Ej. Diego F." />
        </label>
        ${nuevo ? `
        <label class="control">
          <span class="control-label">Clave temporal</span>
          <input type="text" class="search-box" name="clave" minlength="8" required autocomplete="new-password" placeholder="Mínimo 8 caracteres" />
        </label>` : ""}
        <label class="control">
          <span class="control-label">Rol</span>
          <select name="rol">${opcionesRol}</select>
        </label>
      </div>
      <label class="tk-check cfg-activo">
        <input type="checkbox" name="activo"${u.activo !== false || u.rol === "Sin acceso" ? " checked" : ""} />
        Cuenta activa (si la desactivas, ya no ve nada aunque inicie sesión)
      </label>
      <div class="cfg-grupos">${grupos}</div>
      <div class="controls">
        <button type="submit" class="btn-refresh" id="cfg-guardar">${nuevo ? "Crear usuario" : "Guardar"}</button>
        <button type="button" class="btn-refresh" id="cfg-cancelar">Cancelar</button>
      </div>`;
  }

  function permisosMarcados() {
    return [...ui.editor.querySelectorAll('input[name="permiso"]:checked')].map((c) => c.value);
  }

  // Rol elegido -> marca sus casillas.
  ui.editor.addEventListener("change", (evento) => {
    const campo = evento.target;
    if (campo.name === "rol" && ROLES[campo.value]) {
      const claves = new Set(ROLES[campo.value]);
      ui.editor.querySelectorAll('input[name="permiso"]').forEach((c) => (c.checked = claves.has(c.value)));
    } else if (campo.name === "permiso") {
      ui.editor.querySelector('select[name="rol"]').value = rolSegunPermisos(permisosMarcados());
    }
  });

  ui.editor.addEventListener("click", (evento) => {
    if (evento.target.id === "cfg-cancelar") {
      seleccionado = null;
      renderizarLista();
      renderizarEditor();
    }
  });

  ui.editor.addEventListener("submit", async (evento) => {
    evento.preventDefault();
    const nuevo = seleccionado === "";
    const formulario = new FormData(ui.editor);
    const cuerpo = {
      accion: nuevo ? "crearUsuario" : "guardarUsuario",
      correo: String(formulario.get("correo") || "").trim().toLowerCase(),
      nombre: String(formulario.get("nombre") || "").trim(),
      rol: String(formulario.get("rol") || PERSONALIZADO),
      permisos: permisosMarcados(),
      activo: formulario.get("activo") === "on",
    };
    if (nuevo) cuerpo.clave = String(formulario.get("clave") || "");
    const boton = document.getElementById("cfg-guardar");
    boton.disabled = true;
    boton.textContent = "Guardando…";
    try {
      await llamarExcel({}, cuerpo);
      seleccionado = cuerpo.correo;
      await cargarUsuarios();
      aviso(nuevo
        ? `Usuario creado. Pásale su correo y la clave temporal; los permisos valen desde su próximo ingreso.`
        : "");
    } catch (error) {
      console.error(error);
      aviso(`No se pudo guardar. (${error.message})`, true);
      boton.disabled = false;
      boton.textContent = nuevo ? "Crear usuario" : "Guardar";
    }
  });

  ui.lista.addEventListener("click", (evento) => {
    const fila = evento.target.closest(".cfg-usuario");
    if (!fila) return;
    seleccionado = fila.dataset.correo;
    aviso("");
    renderizarLista();
    renderizarEditor();
  });

  ui.nuevo.addEventListener("click", () => {
    seleccionado = "";
    aviso("");
    renderizarLista();
    renderizarEditor();
    ui.editor.querySelector('input[name="correo"]')?.focus();
  });

  // ----------------------------------------------------------
  // Carga
  // ----------------------------------------------------------
  async function cargarUsuarios() {
    ui.refrescar.classList.add("is-loading");
    try {
      const datos = await llamarExcel({}, { accion: "usuarios" });
      usuarios = datos.usuarios || [];
      if (seleccionado && !usuarios.some((u) => u.correo === seleccionado)) seleccionado = null;
      aviso("");
      renderizarLista();
      renderizarEditor();
    } catch (error) {
      console.error(error);
      aviso(`No se pudieron cargar los usuarios. (${error.message})`, true);
    } finally {
      ui.refrescar.classList.remove("is-loading");
    }
  }

  ui.refrescar.addEventListener("click", cargarUsuarios);
  cargadoresDeVista.configuracion = cargarUsuarios;
})();
