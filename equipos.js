// ============================================================
// VISTA EQUIPOS — pestañas DEVOLUCIONES, MUERTOS, PIEZA, REPARACION, 2026 y 2025
// ------------------------------------------------------------
// Se carga después de script.js y reutiliza sus globales: llamarExcel,
// escaparHtml, mapaImeiTaller, MIN_DIGITOS_IMEI_ESCANEO y
// cargadoresDeVista.
//
// "En vivo": cuando la base de datos avisa que cambió una hoja (ver
// alCambiarBD en script.js) y esta vista está abierta, se vuelve a pedir
// ese grupo de hojas y se redibuja la tabla, sin recargar la página. Al
// abrir la vista se revisa con el eTag (si nada cambió, no se baja nada).
// ============================================================
(function () {
  const MAX_FILAS = 300; // más que esto, se pide usar el buscador
  const CLAVE_HOJA = "catapu-equipos-hoja";
  const HOJA_DEVOLUCIONES = "DEVOLUCIONES";
  const TITULOS = {
    DEVOLUCIONES: "Devoluciones", MUERTOS: "Muertos", PIEZA: "Pieza", REPARACION: "Reparación",
    2026: "2026", 2025: "2025", "EQUI. POR TEC.": "Equi. por técnico", REPARADOS: "Reparados",
  };
  // Grupos de carga: las 4 hojas chicas van juntas en una llamada; las
  // de los años (~11 mil filas cada una) van aparte, cada una con su
  // eTag, y en vivo solo se revisa la que se está mirando.
  // REPARADOS también es grande (~11 mil filas): va aparte como los años.
  const ANUALES = ["2026", "2025", "REPARADOS"];
  const grupoDe = (hoja) => (ANUALES.includes(hoja) ? hoja : "chicas");
  const grupos = {}; // grupo -> {etag, recibido, enCurso, forzarAlTerminar}
  ["chicas", ...ANUALES].forEach((g) => (grupos[g] = { etag: "", recibido: null, enCurso: false, forzarAlTerminar: false }));

  const ui = {
    vista: document.getElementById("vista-equipos"),
    pestanas: document.querySelectorAll(".eq-subpestana"),
    buscar: document.getElementById("eq-buscar"),
    refrescar: document.getElementById("eq-btn-refrescar"),
    status: document.getElementById("eq-status"),
    titulo: document.getElementById("eq-titulo"),
    enVivo: document.getElementById("eq-en-vivo"),
    thead: document.querySelector("#eq-tabla thead"),
    tbody: document.querySelector("#eq-tabla tbody"),
    mas: document.getElementById("eq-mas"),
    panelDevolucion: document.getElementById("eq-panel-devolucion"),
  };

  let hojaActiva = HOJA_DEVOLUCIONES;
  const hojas = {}; // nombre -> {columnas, filas} | {error}

  const vistaVisible = () => ui.vista && !ui.vista.hidden && !document.hidden;

  function mostrarError(texto) {
    ui.status.textContent = texto;
    ui.status.hidden = !texto;
  }

  function horaCorta(fecha) {
    return fecha.toLocaleTimeString("es-PE", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
  }

  // ----------------------------------------------------------
  // Carga (con eTag: si el Excel no cambió, no se baja nada)
  // ----------------------------------------------------------
  async function cargarGrupo(grupo, { forzar = false } = {}) {
    const estado = grupos[grupo];
    if (estado.enCurso) {
      if (forzar) estado.forzarAlTerminar = true;
      return;
    }
    estado.enCurso = true;
    const esActivo = () => grupoDe(hojaActiva) === grupo;
    if (esActivo()) ui.refrescar.classList.add("is-loading");
    try {
      const parametros = { accion: "hojasEquipos", etag: forzar ? "" : estado.etag };
      if (grupo !== "chicas") parametros.hojas = grupo;
      const datos = await llamarExcel(parametros);
      if (!datos.sinCambios) {
        estado.etag = datos.etag;
        Object.assign(hojas, datos.hojas || {});
        if (esActivo()) renderizarTabla();
      }
      estado.recibido = new Date();
      if (esActivo()) actualizarEstado();
    } catch (error) {
      console.error(error);
      if (esActivo()) {
        mostrarError(`No se pudo cargar ${TITULOS[hojaActiva]}. (${error.message})`);
        ui.enVivo.textContent = "Sin conexión con el servidor";
      }
    } finally {
      estado.enCurso = false;
      if (esActivo()) ui.refrescar.classList.remove("is-loading");
      if (estado.forzarAlTerminar) {
        estado.forzarAlTerminar = false;
        cargarGrupo(grupo, { forzar: true });
      }
    }
  }

  // En vivo: las 4 chicas siempre; una hoja de año solo si se está viendo.
  function cargarHojas() {
    cargarGrupo("chicas");
    if (grupoDe(hojaActiva) !== "chicas") cargarGrupo(grupoDe(hojaActiva));
  }

  // Error de la hoja activa (si solo esa falló) + etiqueta "En vivo".
  function actualizarEstado() {
    const hoja = hojas[hojaActiva];
    mostrarError(hoja && hoja.error ? `No se pudo cargar ${TITULOS[hojaActiva]}. (${hoja.error})` : "");
    actualizarEtiquetaEnVivo();
  }

  function actualizarEtiquetaEnVivo() {
    const recibido = grupos[grupoDe(hojaActiva)].recibido;
    ui.enVivo.textContent = recibido && hojas[hojaActiva] ? `● En vivo · revisado ${horaCorta(recibido)}` : "Cargando…";
  }

  // ----------------------------------------------------------
  // Tabla
  // ----------------------------------------------------------
  const HOJAS_BATERIA = ["2025", "2026"];

  // "92%", "92" o 0.92 -> true si está entre 90 y 100.
  function bateriaAlta(valor) {
    const texto = String(valor ?? "").trim();
    let n = parseFloat(texto.replace(",", "."));
    if (!Number.isFinite(n)) return false;
    if (!texto.includes("%") && n > 0 && n <= 1) n *= 100;
    return n >= 90 && n <= 100;
  }

  function renderizarTabla() {
    // Con una celda abierta para editar no se redibuja (se perdería lo escrito).
    if (edicion.abierta) {
      edicion.redibujarAlCerrar = true;
      return;
    }
    ui.titulo.textContent = TITULOS[hojaActiva];
    const datos = hojas[hojaActiva];
    if (!datos || datos.error) {
      ui.thead.innerHTML = "";
      ui.tbody.innerHTML = "";
      ui.mas.hidden = true;
      return;
    }

    // Buscar + filtros de columna, y el orden elegido (o lo más reciente arriba).
    const filas = ordenarFilas(datos, filasFiltradas(datos));
    const editable = edicion.activa && datos.editable && Array.isArray(datos.filasExcel);
    const puedeEditar = datos.columnas.map((c) => editable && !noEditable(hojaActiva, c));
    const filtrosHoja = filtrosDe(hojaActiva);
    const ordenHoja = orden[hojaActiva];
    const hayFiltros = Object.keys(filtrosHoja).length > 0;

    const total = hayFiltros ? ` <span class="eq-de-total">de ${datos.filas.length}</span>` : "";
    ui.titulo.innerHTML = `${escaparHtml(TITULOS[hojaActiva])} <span class="panel-title-count">${filas.length}</span>${total}`;
    // Modo edición: última columna con el botón para eliminar la fila.
    const columnaBorrar = editable ? '<th class="eq-th-borrar" aria-label="Eliminar fila"></th>' : "";
    ui.thead.innerHTML = `<tr>${datos.columnas
      .map((c, j) => {
        const filtrada = Boolean(filtrosHoja[c]);
        const flecha = ordenHoja && ordenHoja.columna === c ? (ordenHoja.dir === "asc" ? " ↑" : " ↓") : "";
        return `<th><span class="eq-th"><span>${escaparHtml(c)}${flecha}</span><button type="button" class="eq-filtro-btn${filtrada ? " is-activo" : ""}" data-c="${j}" aria-haspopup="dialog" aria-label="Filtrar y ordenar ${escaparHtml(c)}" title="${filtrada ? "Filtro activo" : "Filtrar / ordenar"}">${filtrada ? ICONO_EMBUDO : "▾"}</button></span></th>`;
      })
      .join("")}${columnaBorrar}</tr>`;
    ui.quitarFiltros.hidden = !hayFiltros && !ordenHoja;
    const busqueda = ui.buscar.value.trim();
    // En 2025 y 2026, "% BATERIA" de 90 a 100 se resalta en verde.
    const iBateria = HOJAS_BATERIA.includes(String(hojaActiva))
      ? datos.columnas.findIndex((c) => c.trim().toUpperCase() === "% BATERIA")
      : -1;
    ui.tbody.innerHTML = filas.length
      ? filas
          .slice(0, MAX_FILAS)
          .map(({ fila, i }) => `<tr data-i="${i}">${datos.columnas
            .map((_, j) => {
              const clases = [puedeEditar[j] && "eq-editable", j === iBateria && bateriaAlta(fila[j]) && "eq-bateria-alta"].filter(Boolean);
              return `<td data-c="${j}"${clases.length ? ` class="${clases.join(" ")}"` : ""}>${escaparHtml(fila[j] ?? "")}</td>`;
            })
            .join("")}${editable ? `<td class="eq-td-borrar"><button type="button" class="eq-borrar-fila" data-i="${i}" title="Eliminar esta fila" aria-label="Eliminar esta fila">${ICONO_PAPELERA}</button></td>` : ""}</tr>`)
          .join("")
      : `<tr><td colspan="${datos.columnas.length + (editable ? 1 : 0) || 1}" class="ranking-empty">${busqueda || hayFiltros ? "Nada coincide con la búsqueda o los filtros." : "La hoja está vacía."}</td></tr>`;
    // Varios IMEI pegados: avisa cuáles no aparecen en esta hoja.
    const lista = imeisBuscados();
    const avisos = [];
    if (lista) {
      const vistos = new Set(filas.flatMap(({ fila }) => fila.map(digitos)));
      const faltan = [...lista].filter((imei) => !vistos.has(imei));
      avisos.push(`${lista.size - faltan.length} de ${lista.size} IMEI encontrados.` + (faltan.length ? ` No están en esta hoja: ${faltan.join(", ")}.` : ""));
    }
    if (filas.length > MAX_FILAS) avisos.push(`Se muestran las primeras ${MAX_FILAS} de ${filas.length}. Usa "Buscar" o los filtros de columna para encontrar las demás.`);
    ui.mas.hidden = avisos.length === 0;
    ui.mas.textContent = avisos.join(" ");
  }

  // ----------------------------------------------------------
  // Filtros de columna (como en Excel)
  // ----------------------------------------------------------
  // Cada encabezado tiene un botón ▾: ordenar y elegir con casillas qué
  // valores se muestran. Los filtros de varias columnas se suman (y).
  // Se guardan por hoja y por nombre de columna, solo mientras la página
  // esté abierta.
  const filtros = {}; // hoja -> {columna: Set de valores permitidos}
  const orden = {}; // hoja -> {columna, dir: "asc" | "desc"}
  const filtrosDe = (hoja) => (filtros[hoja] ||= {});
  const VACIAS = "(Vacías)";
  const MAX_VALORES_LISTA = 1000;
  const ICONO_PAPELERA =
    '<svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" d="M2.5 4h11M6 4V2.5h4V4M4 4l.7 9.5h6.6L12 4M6.8 6.5v4.5M9.2 6.5v4.5"/></svg>';
  const ICONO_EMBUDO =
    '<svg viewBox="0 0 16 16" width="11" height="11" aria-hidden="true"><path fill="currentColor" d="M1.5 2h13l-5 6v5l-3 1.5V8z"/></svg>';
  ui.quitarFiltros = document.getElementById("eq-quitar-filtros");

  const valorCelda = (v) => String(v ?? "").trim();

  // Filas visibles: "Buscar" + filtros de columna, menos la columna `excepto`
  // (para listar sus valores como hace Excel). Lo más reciente primero.
  // Varios IMEI pegados en "Buscar" (separados por espacios, comas o
  // saltos de línea): Set con sus dígitos; si no, null (búsqueda normal).
  function imeisBuscados() {
    const partes = ui.buscar.value.trim().split(/[\s,;]+/).filter(Boolean);
    return partes.length >= 2 && partes.every((p) => /^\d{6,}$/.test(p)) ? new Set(partes) : null;
  }
  const digitos = (v) => String(v ?? "").replace(/\D/g, "");

  function filasFiltradas(datos, excepto = -1) {
    const busqueda = ui.buscar.value.trim().toLowerCase();
    const lista = imeisBuscados();
    const activos = Object.entries(filtrosDe(hojaActiva))
      .map(([columna, permitidos]) => [datos.columnas.indexOf(columna), permitidos])
      .filter(([j]) => j !== -1 && j !== excepto);
    const filas = [];
    for (let i = datos.filas.length - 1; i >= 0; i--) {
      const fila = datos.filas[i];
      if (lista) {
        if (!fila.some((c) => lista.has(digitos(c)))) continue;
      } else if (busqueda && !fila.some((c) => String(c ?? "").toLowerCase().includes(busqueda))) continue;
      if (!activos.every(([j, permitidos]) => permitidos.has(valorCelda(fila[j])))) continue;
      filas.push({ fila, i });
    }
    return filas;
  }

  // Clave para ordenar: fechas dd/mm/aaaa y números (también "84%") como
  // número; lo demás como texto. Vacías siempre al final.
  function claveOrden(valor) {
    const t = valorCelda(valor);
    if (!t) return null;
    const fecha = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (fecha) return { tipo: "fecha", v: Number(fecha[3]) * 10000 + Number(fecha[2]) * 100 + Number(fecha[1]) };
    if (/^-?\d+(?:[.,]\d+)?%?$/.test(t)) return { tipo: "numero", v: Number(t.replace("%", "").replace(",", ".")) };
    return { tipo: "texto", v: t.toLowerCase() };
  }

  function comparar(a, b) {
    if (a === null || b === null) return a === b ? 0 : a === null ? 1 : -1;
    const textoA = a.tipo === "texto", textoB = b.tipo === "texto";
    if (textoA !== textoB) return textoA ? 1 : -1; // números/fechas antes que texto
    if (textoA) return a.v.localeCompare(b.v, "es", { numeric: true });
    return a.v - b.v;
  }

  function ordenarFilas(datos, filas) {
    const o = orden[hojaActiva];
    const j = o ? datos.columnas.indexOf(o.columna) : -1;
    if (j === -1) return filas;
    const signo = o.dir === "asc" ? 1 : -1;
    const claves = new Map(filas.map((f) => [f, claveOrden(f.fila[j])]));
    return filas.slice().sort((x, y) => {
      const a = claves.get(x), b = claves.get(y);
      if (a === null || b === null) return comparar(a, b); // vacías al final en los dos sentidos
      return signo * comparar(a, b);
    });
  }

  // Tipo de la columna (para los textos de ordenar).
  function tipoColumna(valores) {
    const tipos = { fecha: 0, numero: 0, texto: 0 };
    valores.slice(0, 200).forEach((v) => {
      const c = claveOrden(v);
      if (c) tipos[c.tipo]++;
    });
    return Object.entries(tipos).sort((a, b) => b[1] - a[1])[0][0];
  }

  const menu = { el: null, boton: null };

  function cerrarMenuFiltro() {
    if (!menu.el) return;
    menu.el.remove();
    menu.el = null;
    if (menu.boton && document.contains(menu.boton)) menu.boton.setAttribute("aria-expanded", "false");
    menu.boton = null;
  }

  function abrirMenuFiltro(j, boton) {
    cerrarMenuFiltro();
    const hoja = hojaActiva;
    const datos = hojas[hoja];
    if (!datos || datos.error) return;
    const columna = datos.columnas[j];
    const filtrosHoja = filtrosDe(hoja);

    // Valores de la columna entre las filas que dejan pasar los demás filtros.
    const conteo = new Map();
    filasFiltradas(datos, j).forEach(({ fila }) => {
      const v = valorCelda(fila[j]);
      conteo.set(v, (conteo.get(v) || 0) + 1);
    });
    const valores = [...conteo.keys()].sort((a, b) => comparar(claveOrden(a), claveOrden(b)));
    const actual = filtrosHoja[columna];
    const seleccion = new Set(actual ? valores.filter((v) => actual.has(v)) : valores);
    const tipo = tipoColumna(valores);
    const textosOrden =
      tipo === "fecha" ? ["Más antiguo primero", "Más reciente primero"]
      : tipo === "numero" ? ["De menor a mayor", "De mayor a menor"]
      : ["Ordenar de A a Z", "Ordenar de Z a A"];
    const o = orden[hoja];
    const ordenadaPorEsta = o && o.columna === columna;

    const el = document.createElement("div");
    el.className = "eq-filtro-menu";
    el.setAttribute("role", "dialog");
    el.setAttribute("aria-label", `Filtro de ${columna}`);
    el.innerHTML = `
      <button type="button" class="eq-filtro-opcion${ordenadaPorEsta && o.dir === "asc" ? " is-activa" : ""}" data-orden="asc">↑ ${textosOrden[0]}</button>
      <button type="button" class="eq-filtro-opcion${ordenadaPorEsta && o.dir === "desc" ? " is-activa" : ""}" data-orden="desc">↓ ${textosOrden[1]}</button>
      ${ordenadaPorEsta ? '<button type="button" class="eq-filtro-opcion" data-orden="">Quitar orden</button>' : ""}
      <button type="button" class="eq-filtro-opcion" data-quitar ${actual ? "" : "disabled"}>Borrar filtro de "${escaparHtml(columna)}"</button>
      <hr class="eq-filtro-sep" />
      <input type="search" class="search-box eq-filtro-buscar" placeholder="Buscar" autocomplete="off" aria-label="Buscar valores" />
      <div class="eq-filtro-lista"></div>
      <div class="eq-filtro-acciones">
        <button type="button" class="btn-refresh eq-filtro-aceptar">Aceptar</button>
        <button type="button" class="btn-refresh" data-cancelar>Cancelar</button>
      </div>`;
    document.body.appendChild(el);
    menu.el = el;
    menu.boton = boton;
    boton.setAttribute("aria-expanded", "true");

    const buscar = el.querySelector(".eq-filtro-buscar");
    const lista = el.querySelector(".eq-filtro-lista");
    const aceptar = el.querySelector(".eq-filtro-aceptar");
    const visibles = () => {
      const q = buscar.value.trim().toLowerCase();
      return q ? valores.filter((v) => (v || VACIAS).toLowerCase().includes(q)) : valores;
    };

    function dibujarLista() {
      const vis = visibles();
      const marcados = vis.filter((v) => seleccion.has(v)).length;
      const todo = vis.length > 0 && marcados === vis.length;
      const algunos = marcados > 0 && !todo;
      lista.innerHTML =
        (vis.length
          ? `<label class="eq-filtro-item eq-filtro-todo"><input type="checkbox" data-todo ${todo ? "checked" : ""} /> <span>(Seleccionar todo)</span></label>` +
            vis
              .slice(0, MAX_VALORES_LISTA)
              .map((v) => `<label class="eq-filtro-item"><input type="checkbox" data-v="${valores.indexOf(v)}" ${seleccion.has(v) ? "checked" : ""} /> <span>${escaparHtml(v || VACIAS)}</span><span class="eq-filtro-n">${conteo.get(v)}</span></label>`)
              .join("")
          : '<p class="eq-filtro-nota">Ningún valor coincide.</p>') +
        (vis.length > MAX_VALORES_LISTA ? `<p class="eq-filtro-nota">Se muestran ${MAX_VALORES_LISTA} de ${vis.length} valores. Escribe para buscar.</p>` : "");
      const casillaTodo = lista.querySelector("[data-todo]");
      if (casillaTodo) casillaTodo.indeterminate = algunos;
      // Como en Excel: con búsqueda se queda solo lo que coincide y está marcado.
      aceptar.disabled = marcados === 0;
    }

    lista.addEventListener("change", (evento) => {
      const casilla = evento.target;
      if (casilla.hasAttribute("data-todo")) {
        visibles().forEach((v) => (casilla.checked ? seleccion.add(v) : seleccion.delete(v)));
      } else if (casilla.dataset.v !== undefined) {
        const v = valores[Number(casilla.dataset.v)];
        casilla.checked ? seleccion.add(v) : seleccion.delete(v);
      }
      dibujarLista();
    });
    buscar.addEventListener("input", dibujarLista);
    buscar.addEventListener("keydown", (evento) => {
      if (evento.key === "Enter" && !aceptar.disabled) {
        evento.preventDefault();
        aplicar();
      }
    });

    function aplicar() {
      const elegidos = buscar.value.trim() ? visibles().filter((v) => seleccion.has(v)) : valores.filter((v) => seleccion.has(v));
      if (elegidos.length === valores.length) delete filtrosHoja[columna];
      else filtrosHoja[columna] = new Set(elegidos);
      cerrarMenuFiltro();
      renderizarTabla();
    }

    aceptar.addEventListener("click", aplicar);
    el.querySelector("[data-cancelar]").addEventListener("click", cerrarMenuFiltro);
    el.querySelector("[data-quitar]").addEventListener("click", () => {
      delete filtrosHoja[columna];
      cerrarMenuFiltro();
      renderizarTabla();
    });
    el.querySelectorAll("[data-orden]").forEach((b) =>
      b.addEventListener("click", () => {
        if (b.dataset.orden) orden[hoja] = { columna, dir: b.dataset.orden };
        else delete orden[hoja];
        cerrarMenuFiltro();
        renderizarTabla();
      })
    );

    dibujarLista();

    // Debajo del botón, sin salirse de la pantalla.
    const r = boton.getBoundingClientRect();
    const ancho = el.offsetWidth;
    el.style.left = `${Math.max(8, Math.min(r.left, window.innerWidth - ancho - 8))}px`;
    const abajo = window.innerHeight - r.bottom - 12;
    if (abajo >= 280 || abajo >= r.top) {
      el.style.top = `${r.bottom + 4}px`;
      el.style.maxHeight = `${Math.max(200, abajo)}px`;
    } else {
      el.style.bottom = `${window.innerHeight - r.top + 4}px`;
      el.style.maxHeight = `${r.top - 12}px`;
    }
    buscar.focus();
  }

  ui.thead.addEventListener("click", (evento) => {
    const boton = evento.target.closest(".eq-filtro-btn");
    if (!boton) return;
    evento.stopPropagation();
    if (menu.el && menu.boton === boton) return cerrarMenuFiltro();
    abrirMenuFiltro(Number(boton.dataset.c), boton);
  });
  document.addEventListener("mousedown", (evento) => {
    if (menu.el && !menu.el.contains(evento.target) && !evento.target.closest(".eq-filtro-btn")) cerrarMenuFiltro();
  });
  document.addEventListener("keydown", (evento) => {
    if (evento.key === "Escape" && menu.el) {
      const boton = menu.boton;
      cerrarMenuFiltro();
      if (boton && document.contains(boton)) boton.focus();
    }
  });
  // El menú está fijo en pantalla: si la tabla se mueve, se cierra.
  window.addEventListener("resize", cerrarMenuFiltro);
  document.addEventListener(
    "scroll",
    (evento) => {
      if (menu.el && !menu.el.contains(evento.target)) cerrarMenuFiltro();
    },
    true
  );

  ui.quitarFiltros.addEventListener("click", () => {
    filtros[hojaActiva] = {};
    delete orden[hojaActiva];
    cerrarMenuFiltro();
    renderizarTabla();
  });

  // ----------------------------------------------------------
  // Edición manual (emergencia, cuentas de CORREOS_EDICION en auth.js)
  // ----------------------------------------------------------
  // Clic en una celda -> se vuelve un campo; Enter guarda en la base de
  // datos (el Excel se actualiza solo, por detrás), Esc cancela. La
  // función confirma antes que esa fila siga siendo el mismo equipo
  // (mismo IMEI).
  const NO_EDITABLES = ["DIAS", "DIAS EN PIEZAS"]; // fórmulas
  // N° de PIEZA/REPARACION: el dashboard lo ignora (ni lo lee ni lo escribe).
  const HOJAS_SIN_NUMERO = ["PIEZA", "REPARACION"];
  const noEditable = (hoja, columna) => {
    const n = columna.trim().toUpperCase();
    return NO_EDITABLES.includes(n) || (HOJAS_SIN_NUMERO.includes(hoja) && (n === "N°" || n === "Nº"));
  };
  const edicion = { activa: false, abierta: false, redibujarAlCerrar: false };
  const switchEdicion = document.getElementById("eq-modo-edicion");
  const avisoEdicion = document.getElementById("eq-aviso-edicion");

  if (switchEdicion) {
    switchEdicion.addEventListener("change", () => {
      edicion.activa = switchEdicion.checked;
      if (avisoEdicion) avisoEdicion.hidden = !edicion.activa;
      ui.vista.classList.toggle("eq-en-edicion", edicion.activa);
      if (!edicion.activa) cerrarNuevaFila();
      renderizarTabla();
    });
  }

  ui.tbody.addEventListener("click", (evento) => {
    const borrar = evento.target.closest(".eq-borrar-fila");
    if (borrar) {
      if (edicion.activa && !edicion.abierta) borrarFila(Number(borrar.dataset.i), borrar);
      return;
    }
    const celda = evento.target.closest("td.eq-editable");
    if (!celda || !edicion.activa || edicion.abierta) return;
    abrirCelda(celda);
  });

  // ---- Eliminar fila (modo edición) ----
  // La fila entera, en la base y en el Excel (las de abajo suben una).
  // Se pide confirmar mostrando qué equipo es.
  async function borrarFila(i, boton) {
    const hoja = hojaActiva;
    const datos = hojas[hoja];
    if (!datos || !Array.isArray(datos.filasExcel)) return;
    const fila = datos.filas[i];
    const columnas = datos.columnas.map((c) => c.trim().toUpperCase());
    const valor = (nombre) => {
      const j = columnas.indexOf(nombre);
      return j === -1 ? "" : String(fila[j] ?? "").trim();
    };
    const resumen = ["FECHA", "MODELO", "IMEI", "TECNICO", "FALLA", "OBSERVACION", "RESPONSABLE"]
      .map((n) => (valor(n) ? `${n}: ${valor(n)}` : ""))
      .filter(Boolean)
      .join("\n");
    if (!confirm(`¿Eliminar esta fila de ${TITULOS[hoja]}?\n\n${resumen || "(fila sin datos principales)"}\n\nSe borra también del Excel y no se puede deshacer desde aquí.`)) return;

    const tr = boton.closest("tr");
    boton.disabled = true;
    tr?.classList.add("is-borrando");
    try {
      await llamarExcel({}, { accion: "borrarFila", hoja, fila: datos.filasExcel[i], imeiOriginal: valor("IMEI") });
      // Se quita ya de la pantalla; la versión de la base llega con la recarga.
      datos.filas.splice(i, 1);
      datos.filasExcel.splice(i, 1);
      mostrarError("");
      renderizarTabla();
      cargarGrupo(grupoDe(hoja), { forzar: true });
    } catch (error) {
      console.error(error);
      tr?.classList.remove("is-borrando");
      boton.disabled = false;
      mostrarError(`No se eliminó la fila. (${error.message})`);
    }
  }

  // ---- Agregar fila (modo edición) ----
  // Un campo por columna de la hoja activa. FECHA vacía = hoy; DIAS se
  // pone solo (N° de PIEZA/REPARACION se ignora). Se guarda al final de la hoja.
  const nueva = {
    form: document.getElementById("eq-nueva-fila"),
    titulo: document.getElementById("eq-nueva-fila-titulo"),
    campos: document.getElementById("eq-nueva-fila-campos"),
    cancelar: document.getElementById("eq-nueva-fila-cancelar"),
    status: document.getElementById("eq-nueva-fila-status"),
    boton: document.getElementById("eq-btn-agregar-fila"),
    hoja: null,
  };
  const normalizar = (c) => c.trim().toUpperCase().replace(/\s+/g, " ");

  function ayudaColumna(columna) {
    const n = normalizar(columna);
    if (n === "FECHA") return "dd/mm/aaaa (vacío = hoy)";
    if (n.startsWith("FECHA")) return "dd/mm/aaaa";
    if (n.startsWith("HORA")) return "HH:MM";
    if (n === "% BATERIA") return "ej. 84";
    if (n === "N°" || n === "Nº") return "automático";
    if (n === "IMEI") return "obligatorio";
    return "";
  }

  function cerrarNuevaFila() {
    if (!nueva.form) return;
    nueva.form.hidden = true;
    nueva.campos.innerHTML = "";
    nueva.status.textContent = "";
    nueva.hoja = null;
  }

  function abrirNuevaFila() {
    const datos = hojas[hojaActiva];
    if (!datos || datos.error || !datos.editable) return;
    nueva.hoja = hojaActiva;
    nueva.titulo.textContent = `Fila nueva en ${TITULOS[hojaActiva]}`;
    nueva.campos.innerHTML = datos.columnas
      .filter((c) => c.trim() && !noEditable(hojaActiva, c))
      .map((c, k) => {
        const ayuda = ayudaColumna(c);
        return `<label class="control"><span class="control-label">${escaparHtml(c)}</span><input type="text" class="search-box" data-columna="${escaparHtml(c)}" id="eq-nf-${k}" autocomplete="off" placeholder="${escaparHtml(ayuda)}" /></label>`;
      })
      .join("");
    nueva.status.textContent = "";
    nueva.status.classList.remove("is-error");
    nueva.form.hidden = false;
    const primero = nueva.campos.querySelector("input");
    if (primero) primero.focus();
  }

  if (nueva.form && nueva.boton) {
    nueva.boton.addEventListener("click", () => (nueva.form.hidden ? abrirNuevaFila() : cerrarNuevaFila()));
    nueva.cancelar.addEventListener("click", cerrarNuevaFila);
    nueva.form.addEventListener("submit", async (evento) => {
      evento.preventDefault();
      const hoja = nueva.hoja;
      const valores = {};
      nueva.campos.querySelectorAll("input[data-columna]").forEach((campo) => {
        if (campo.value.trim()) valores[campo.dataset.columna] = campo.value.trim();
      });
      const guardarBtn = nueva.form.querySelector('button[type="submit"]');
      guardarBtn.disabled = true;
      nueva.status.classList.remove("is-error");
      nueva.status.textContent = "Guardando…";
      try {
        const datos = await llamarExcel({}, { accion: "agregarFila", hoja, valores });
        cerrarNuevaFila();
        mostrarError("");
        cargarGrupo(grupoDe(hoja), { forzar: true });
        ui.enVivo.textContent = `Fila ${datos.fila} agregada.`;
      } catch (error) {
        console.error(error);
        nueva.status.textContent = `No se guardó. (${error.message})`;
        nueva.status.classList.add("is-error");
      } finally {
        guardarBtn.disabled = false;
      }
    });
  }

  function abrirCelda(celda) {
    const hoja = hojaActiva;
    const datos = hojas[hoja];
    const i = Number(celda.parentElement.dataset.i);
    const j = Number(celda.dataset.c);
    const original = datos.filas[i][j] ?? "";
    edicion.abierta = true;

    const campo = document.createElement("input");
    campo.type = "text";
    campo.className = "eq-celda-input";
    campo.value = original;
    celda.textContent = "";
    celda.appendChild(campo);
    campo.focus();
    campo.select();

    let terminado = false;
    const cerrar = (texto) => {
      terminado = true;
      edicion.abierta = false;
      celda.textContent = texto;
      if (edicion.redibujarAlCerrar) {
        edicion.redibujarAlCerrar = false;
        renderizarTabla();
      }
    };

    const guardar = async () => {
      if (terminado) return;
      const nuevo = campo.value.trim();
      if (nuevo === String(original).trim()) return cerrar(original);
      terminado = true;
      campo.disabled = true;
      celda.classList.add("is-guardando");
      const iImei = datos.columnas.findIndex((c) => c.trim().toUpperCase() === "IMEI");
      try {
        await llamarExcel({}, {
          accion: "editarCelda",
          hoja,
          fila: datos.filasExcel[i],
          columna: datos.columnas[j],
          valor: nuevo,
          imeiOriginal: iImei === -1 ? "" : datos.filas[i][iImei],
        });
        // Se muestra ya; la versión de la base de datos llega con la próxima carga.
        const columna = datos.columnas[j].trim().toUpperCase();
        const mostrado = columna === "% BATERIA" && nuevo && !nuevo.includes("%") ? `${nuevo}%` : nuevo.toUpperCase();
        datos.filas[i][j] = mostrado;
        mostrarError("");
        celda.classList.remove("is-guardando");
        celda.classList.add("is-guardado");
        setTimeout(() => celda.classList.remove("is-guardado"), 1500);
        edicion.abierta = false;
        celda.textContent = mostrado;
        if (edicion.redibujarAlCerrar) {
          edicion.redibujarAlCerrar = false;
          renderizarTabla();
        }
        setTimeout(() => cargarGrupo(grupoDe(hoja), { forzar: true }), 1500);
      } catch (error) {
        console.error(error);
        celda.classList.remove("is-guardando");
        mostrarError(`No se guardó el cambio. (${error.message})`);
        cerrar(original);
      }
    };

    campo.addEventListener("keydown", (evento) => {
      if (evento.key === "Enter") {
        evento.preventDefault();
        guardar();
      } else if (evento.key === "Escape") {
        evento.preventDefault();
        cerrar(original);
      }
    });
    campo.addEventListener("blur", () => {
      // Al salir del campo sin Enter: se cancela (evita guardar por accidente).
      if (!terminado) cerrar(original);
    });
  }

  // Hojas que la cuenta puede ver (auth.js quita las demás pestañas).
  const hojasVisibles = () => [...document.querySelectorAll(".eq-subpestana[data-hoja]")].map((b) => b.dataset.hoja);

  function elegirHoja(hoja) {
    const visibles = hojasVisibles();
    if (!visibles.includes(hoja)) hoja = visibles.includes(HOJA_DEVOLUCIONES) ? HOJA_DEVOLUCIONES : visibles[0];
    if (!hoja) return;
    cerrarMenuFiltro();
    if (hoja !== hojaActiva) cerrarNuevaFila();
    hojaActiva = hoja;
    ui.pestanas.forEach((boton) => {
      const activa = boton.dataset.hoja === hoja;
      boton.classList.toggle("is-activa", activa);
      boton.setAttribute("aria-selected", String(activa));
    });
    ui.panelDevolucion.hidden = hoja !== HOJA_DEVOLUCIONES;
    ui.refrescar.classList.toggle("is-loading", grupos[grupoDe(hoja)].enCurso);
    renderizarTabla();
    actualizarEstado();
    try {
      localStorage.setItem(CLAVE_HOJA, hoja);
    } catch (error) {
      // sin almacenamiento: no se recuerda
    }
    // Una hoja de año pudo cambiar mientras se miraba otra: se revisa al entrar.
    if (vistaVisible() && grupoDe(hoja) !== "chicas") cargarGrupo(grupoDe(hoja));
  }

  ui.pestanas.forEach((boton) => boton.addEventListener("click", () => elegirHoja(boton.dataset.hoja)));
  // Con 11 mil filas, se espera a que se deje de escribir un momento.
  let temporizadorBusqueda = null;
  ui.buscar.addEventListener("input", () => {
    clearTimeout(temporizadorBusqueda);
    temporizadorBusqueda = setTimeout(renderizarTabla, 150);
  });
  // Pegar una lista de IMEI (una por línea, de Excel o WhatsApp): el campo
  // es de una sola línea y el navegador pegaría todo junto, así que los
  // saltos de línea se cambian por espacios.
  ui.buscar.addEventListener("paste", (evento) => {
    const texto = (evento.clipboardData || window.clipboardData).getData("text");
    if (!/[\r\n\t]/.test(texto.trim())) return;
    evento.preventDefault();
    ui.buscar.setRangeText(texto.trim().split(/\s+/).join(" "), ui.buscar.selectionStart, ui.buscar.selectionEnd, "end");
    ui.buscar.dispatchEvent(new Event("input"));
  });
  ui.refrescar.addEventListener("click", () => cargarGrupo(grupoDe(hojaActiva), { forzar: true }));

  // En vivo (ver alCambiarBD en script.js): se recarga el grupo de la hoja
  // que cambió. Con la vista cerrada no se baja nada: al abrirla (o al
  // entrar a una hoja de año) se revisa con el eTag.
  alCambiarBD((hojas) => {
    if (!vistaVisible()) return;
    const cambiados = hojas ? new Set([...hojas].map(grupoDe)) : new Set(["chicas", grupoDe(hojaActiva)]);
    if (cambiados.has("chicas")) cargarGrupo("chicas");
    if (grupoDe(hojaActiva) !== "chicas" && cambiados.has(grupoDe(hojaActiva))) cargarGrupo(grupoDe(hojaActiva));
  });
  document.addEventListener("visibilitychange", () => {
    if (vistaVisible()) cargarHojas();
  });
  window.addEventListener("hashchange", () => {
    // mostrarVista (script.js) ya cambió el "hidden" de las vistas.
    setTimeout(() => {
      if (vistaVisible()) cargarHojas();
    }, 0);
  });

  try {
    const guardada = localStorage.getItem(CLAVE_HOJA);
    if (guardada) elegirHoja(guardada);
  } catch (error) {
    // se queda en Devoluciones
  }

  // ----------------------------------------------------------
  // Registrar devoluciones (escanear IMEI + observación)
  // ----------------------------------------------------------
  const dev = {
    imei: document.getElementById("dev-imei"),
    observacion: document.getElementById("dev-observacion"),
    agregar: document.getElementById("dev-btn-agregar"),
    lista: document.getElementById("dev-lista"),
    registrar: document.getElementById("dev-btn-registrar"),
    limpiar: document.getElementById("dev-btn-limpiar"),
    status: document.getElementById("dev-status"),
  };
  let devItems = []; // {imei, modelo, observacion}

  function avisoDev(texto, esError = false) {
    dev.status.textContent = texto;
    dev.status.classList.toggle("is-error", esError);
  }

  const limpiarImei = (v) => String(v || "").replace(/\D/g, "");

  function renderizarListaDev() {
    dev.lista.hidden = devItems.length === 0;
    dev.lista.innerHTML = devItems
      .map((item, indice) => {
        const modelo = item.modelo || "modelo: se busca en 2026";
        return `
        <div class="tk-foto-seleccionada dev-item">
          <span class="dev-item-imei">${escaparHtml(item.imei)} · ${escaparHtml(modelo)}</span>
          <input type="text" class="tk-escaneo-campo dev-item-observacion" data-indice="${indice}"
                 value="${escaparHtml(item.observacion)}" aria-label="Observación de ${escaparHtml(item.imei)}" />
          <button type="button" class="tk-foto-quitar" data-indice="${indice}" aria-label="Quitar ${escaparHtml(item.imei)}">✕</button>
        </div>`;
      })
      .join("");
  }

  function agregarDevolucion() {
    const imei = limpiarImei(dev.imei.value);
    const observacion = dev.observacion.value.trim();
    if (imei.length < MIN_DIGITOS_IMEI_ESCANEO) {
      avisoDev(`Escanea un IMEI válido (mín. ${MIN_DIGITOS_IMEI_ESCANEO} dígitos).`, true);
      dev.imei.focus();
      return;
    }
    if (!observacion) {
      avisoDev("Escribe la observación.", true);
      dev.observacion.focus();
      return;
    }
    if (devItems.some((item) => item.imei === imei)) {
      avisoDev(`${imei} ya está en la lista.`, true);
      dev.imei.value = "";
      dev.imei.focus();
      return;
    }
    const modelo = (mapaImeiTaller.get(imei) || {}).modelo || "";
    devItems.push({ imei, modelo, observacion: observacion.toUpperCase() });
    renderizarListaDev();
    avisoDev("");
    dev.imei.value = "";
    dev.observacion.value = "";
    dev.imei.focus(); // listo para el siguiente
  }

  async function registrarDevoluciones() {
    // Si quedó algo escrito sin "Agregar", se agrega antes de registrar.
    if (dev.imei.value.trim() || dev.observacion.value.trim()) {
      agregarDevolucion();
      if (dev.imei.value.trim() || dev.observacion.value.trim()) return;
    }
    if (devItems.length === 0) return avisoDev("Agrega al menos un equipo.", true);
    const sinObservacion = devItems.filter((item) => !item.observacion.trim());
    if (sinObservacion.length) return avisoDev(`Falta la observación de: ${sinObservacion.map((i) => i.imei).join(", ")}.`, true);

    dev.registrar.disabled = true;
    avisoDev("Guardando…");
    try {
      const datos = await llamarExcel({}, {
        accion: "registrarDevoluciones",
        items: devItems,
      });
      const partes = [`${datos.registrados.length} devolución(es) registrada(s).`];
      if (datos.sinModelo.length) partes.push(`Sin modelo (no están en 2026): ${datos.sinModelo.join(", ")}.`);
      avisoDev(partes.join(" "), datos.sinModelo.length > 0);
      devItems = [];
      renderizarListaDev();
      // Se relee ya, y otra vez en un rato: justo después de escribir,
      // Excel a veces devuelve todavía la versión anterior.
      cargarGrupo("chicas", { forzar: true });
      setTimeout(() => cargarGrupo("chicas", { forzar: true }), 20000);
    } catch (error) {
      console.error(error);
      avisoDev("No se pudo guardar. (" + error.message + ")", true);
    } finally {
      dev.registrar.disabled = false;
      dev.imei.focus();
    }
  }

  // El lector de códigos escribe el IMEI y manda Enter: se pasa a la observación.
  dev.imei.addEventListener("keydown", (evento) => {
    if (evento.key !== "Enter") return;
    evento.preventDefault();
    if (limpiarImei(dev.imei.value).length < MIN_DIGITOS_IMEI_ESCANEO) {
      avisoDev(`Escanea un IMEI válido (mín. ${MIN_DIGITOS_IMEI_ESCANEO} dígitos).`, true);
      return;
    }
    const modelo = (mapaImeiTaller.get(limpiarImei(dev.imei.value)) || {}).modelo;
    avisoDev(modelo ? `Modelo: ${modelo}` : "");
    dev.observacion.focus();
  });
  dev.observacion.addEventListener("keydown", (evento) => {
    if (evento.key !== "Enter") return;
    evento.preventDefault();
    agregarDevolucion();
  });
  dev.agregar.addEventListener("click", agregarDevolucion);
  dev.lista.addEventListener("input", (evento) => {
    const campo = evento.target.closest(".dev-item-observacion");
    if (campo) devItems[Number(campo.dataset.indice)].observacion = campo.value.toUpperCase();
  });
  dev.lista.addEventListener("click", (evento) => {
    const quitar = evento.target.closest(".tk-foto-quitar");
    if (!quitar) return;
    devItems.splice(Number(quitar.dataset.indice), 1);
    renderizarListaDev();
  });
  dev.registrar.addEventListener("click", registrarDevoluciones);
  dev.limpiar.addEventListener("click", () => {
    devItems = [];
    renderizarListaDev();
    avisoDev("");
    dev.imei.value = "";
    dev.observacion.value = "";
    dev.imei.focus();
  });

  // ----------------------------------------------------------
  // Copia al Excel (solo administrador)
  // ----------------------------------------------------------
  // La base de datos manda: cada cambio queda en una cola y la función lo
  // copia al Excel por detrás. Aquí se ve cómo va (pendientes, errores y
  // conflictos: filas que en el Excel ya no tienen el IMEI esperado,
  // porque alguien lo editó a mano) y se puede forzar el envío.
  const cola = {
    boton: document.getElementById("eq-btn-cola"),
    panel: document.getElementById("eq-cola"),
    texto: document.getElementById("eq-cola-texto"),
    problemas: document.getElementById("eq-cola-problemas"),
    enviar: document.getElementById("eq-cola-enviar"),
    descartar: document.getElementById("eq-cola-descartar"),
    recargar: document.getElementById("eq-cola-recargar"),
  };

  function mostrarCola(datos, extra = "") {
    const { pendientes = 0, errores = 0, conflictos = 0, problemas = [] } = datos;
    const alDia = !pendientes && !errores && !conflictos;
    cola.boton.textContent = alDia ? "Excel: al día ✓" : `Excel: ${pendientes + errores} pendiente(s)${conflictos ? ` · ${conflictos} conflicto(s)` : ""}`;
    cola.boton.classList.toggle("is-alerta", errores + conflictos > 0);
    const partes = [];
    if (alDia) partes.push("Todos los cambios ya están en el Excel.");
    if (pendientes) partes.push(`${pendientes} cambio(s) esperando para copiarse al Excel.`);
    if (errores) partes.push(`${errores} no se pudieron copiar tras varios intentos.`);
    if (conflictos) partes.push(`${conflictos} conflicto(s): esas filas del Excel tienen otro IMEI (¿alguien lo editó a mano?). No se escribieron; corrígelas en el Excel y descártalas.`);
    if (datos.primeraPendiente?.error) partes.push(`Último error: ${datos.primeraPendiente.error}`);
    cola.texto.textContent = [extra, ...partes].filter(Boolean).join(" ");
    cola.problemas.innerHTML = problemas
      .map((p) => `<li><strong>${escaparHtml(p.hoja)}</strong> fila ${p.fila} · ${p.estado === "conflicto" ? "conflicto" : "error"}: ${escaparHtml(p.error || "")}</li>`)
      .join("");
    cola.descartar.hidden = !conflictos;
  }

  async function revisarCola() {
    try {
      mostrarCola(await llamarExcel({}, { accion: "estadoCola" }));
    } catch (error) {
      console.error(error);
      cola.boton.textContent = "Excel: ?";
      cola.texto.textContent = `No se pudo revisar la copia al Excel. (${error.message})`;
    }
  }

  if (cola.boton && cola.panel) {
    cola.boton.addEventListener("click", () => {
      cola.panel.hidden = !cola.panel.hidden;
      if (!cola.panel.hidden) revisarCola();
    });
    cola.enviar.addEventListener("click", async () => {
      cola.enviar.disabled = true;
      cola.texto.textContent = "Copiando al Excel… (puede tardar hasta un par de minutos)";
      try {
        const r = await llamarExcel({}, { accion: "procesarCola" });
        const hecho = r.tomada
          ? `Copiados ${r.escritas}.${r.errores?.length ? " Falló: " + r.errores.join(" · ") : ""}`
          : "Ya se estaba copiando por detrás.";
        mostrarCola(r, hecho);
      } catch (error) {
        console.error(error);
        cola.texto.textContent = `No se pudo copiar. (${error.message})`;
      } finally {
        cola.enviar.disabled = false;
      }
    });
    cola.descartar.addEventListener("click", async () => {
      if (!confirm("¿Ya corregiste esas filas a mano en el Excel? Se dejarán de mostrar y no se escribirán.")) return;
      try {
        mostrarCola(await llamarExcel({}, { accion: "descartarConflictos" }));
      } catch (error) {
        cola.texto.textContent = `No se pudo descartar. (${error.message})`;
      }
    });
    // Alguien editó el Excel a mano: la hoja abierta se copia entera del
    // Excel a la base de datos (lo de la base que el Excel no tenga se pierde).
    cola.recargar?.addEventListener("click", async () => {
      const hoja = hojaActiva;
      const aviso =
        `¿Recargar "${TITULOS[hoja]}" desde el Excel?\n\n` +
        `Lo que hoy tiene el Excel en esa hoja reemplaza a lo de la base de datos, y sus conflictos y errores se descartan. ` +
        `Pide que nadie escanee ni edite esa hoja mientras tanto (puede tardar hasta un minuto).`;
      if (!confirm(aviso)) return;
      cola.recargar.disabled = true;
      cola.texto.textContent = `Recargando "${TITULOS[hoja]}" desde el Excel…`;
      try {
        const r = await llamarExcel({}, { accion: "recargarDesdeExcel", hoja });
        mostrarCola(r, `"${TITULOS[hoja]}" recargada desde el Excel: ${r.filas} filas${r.borradas ? `, ${r.borradas} quitadas de la base` : ""}.`);
        cargarGrupo(grupoDe(hoja), { forzar: true });
      } catch (error) {
        console.error(error);
        cola.texto.textContent = `No se pudo recargar. (${error.message})`;
      } finally {
        cola.recargar.disabled = false;
      }
    });
    // Cada minuto con la vista abierta.
    setInterval(() => {
      if (vistaVisible() && document.contains(cola.boton)) revisarCola();
    }, 60_000);
  }

  // Al abrir la página se cargan todas las hojas (así ya están listas al entrar).
  cargadoresDeVista.equipos = () => {
    if (cola.boton && document.contains(cola.boton)) revisarCola();
    // Ya con los permisos aplicados: si la hoja guardada ya no se ve, otra.
    elegirHoja(hojaActiva);
    const visibles = hojasVisibles();
    if (visibles.some((h) => grupoDe(h) === "chicas")) cargarGrupo("chicas");
    ANUALES.filter((hoja) => visibles.includes(hoja)).forEach((hoja) => cargarGrupo(hoja));
  };
})();
