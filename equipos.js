// ============================================================
// VISTA EQUIPOS — pestañas DEVOLUCIONES, MUERTOS, PIEZA, REPARACION, 2026 y 2025
// ------------------------------------------------------------
// Se carga después de script.js y reutiliza sus globales: llamarExcel,
// escaparHtml, mapaImeiTaller, MIN_DIGITOS_IMEI_ESCANEO y
// cargadoresDeVista.
//
// "En vivo": mientras esta vista está abierta (y la pestaña del
// navegador visible), cada SEGUNDOS_EN_VIVO se pregunta a la función si
// el Excel cambió (manda el eTag que ya tiene). Si no cambió, la
// respuesta es corta y rápida; si cambió, llega la hoja nueva y se
// vuelve a dibujar la tabla, sin recargar la página.
// ============================================================
(function () {
  const SEGUNDOS_EN_VIVO = 15;
  const MAX_FILAS = 300; // más que esto, se pide usar el buscador
  const CLAVE_HOJA = "catapu-equipos-hoja";
  const HOJA_DEVOLUCIONES = "DEVOLUCIONES";
  const TITULOS = {
    DEVOLUCIONES: "Devoluciones", MUERTOS: "Muertos", PIEZA: "Pieza", REPARACION: "Reparación",
    2026: "2026", 2025: "2025",
  };
  // Grupos de carga: las 4 hojas chicas van juntas en una llamada; las
  // de los años (~11 mil filas cada una) van aparte, cada una con su
  // eTag, y en vivo solo se revisa la que se está mirando.
  const ANUALES = ["2026", "2025"];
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
        ui.enVivo.textContent = "Sin conexión con el Excel";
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

    const busqueda = ui.buscar.value.trim().toLowerCase();
    // Lo más reciente arriba: las filas nuevas se agregan al final de la hoja.
    // Se guarda la posición original (i) para la edición.
    const filas = datos.filas
      .map((fila, i) => ({ fila, i }))
      .reverse()
      .filter(({ fila }) => !busqueda || fila.some((c) => c.toLowerCase().includes(busqueda)));
    const editable = edicion.activa && datos.editable && Array.isArray(datos.filasExcel);
    const puedeEditar = datos.columnas.map((c) => editable && !NO_EDITABLES.includes(c.trim().toUpperCase()));

    ui.titulo.innerHTML = `${escaparHtml(TITULOS[hojaActiva])} <span class="panel-title-count">${filas.length}</span>`;
    ui.thead.innerHTML = `<tr>${datos.columnas.map((c) => `<th>${escaparHtml(c)}</th>`).join("")}</tr>`;
    ui.tbody.innerHTML = filas.length
      ? filas
          .slice(0, MAX_FILAS)
          .map(({ fila, i }) => `<tr data-i="${i}">${datos.columnas
            .map((_, j) => `<td data-c="${j}"${puedeEditar[j] ? ' class="eq-editable"' : ""}>${escaparHtml(fila[j] ?? "")}</td>`)
            .join("")}</tr>`)
          .join("")
      : `<tr><td colspan="${datos.columnas.length || 1}" class="ranking-empty">${busqueda ? "Nada coincide con la búsqueda." : "La hoja está vacía."}</td></tr>`;
    ui.mas.hidden = filas.length <= MAX_FILAS;
    ui.mas.textContent = `Se muestran las ${MAX_FILAS} más recientes de ${filas.length}. Usa "Buscar" para encontrar las demás.`;
  }

  // ----------------------------------------------------------
  // Edición manual (emergencia, solo administrador)
  // ----------------------------------------------------------
  // Clic en una celda -> se vuelve un campo; Enter guarda (Excel + base de
  // datos), Esc cancela. La función confirma antes que esa fila del Excel
  // siga siendo el mismo equipo (mismo IMEI).
  const NO_EDITABLES = ["DIAS", "DIAS EN PIEZAS"]; // fórmulas
  const edicion = { activa: false, abierta: false, redibujarAlCerrar: false };
  const switchEdicion = document.getElementById("eq-modo-edicion");
  const avisoEdicion = document.getElementById("eq-aviso-edicion");

  if (switchEdicion) {
    switchEdicion.addEventListener("change", () => {
      edicion.activa = switchEdicion.checked;
      if (avisoEdicion) avisoEdicion.hidden = !edicion.activa;
      ui.vista.classList.toggle("eq-en-edicion", edicion.activa);
      renderizarTabla();
    });
  }

  ui.tbody.addEventListener("click", (evento) => {
    const celda = evento.target.closest("td.eq-editable");
    if (!celda || !edicion.activa || edicion.abierta) return;
    abrirCelda(celda);
  });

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

  function elegirHoja(hoja) {
    if (!TITULOS[hoja]) hoja = HOJA_DEVOLUCIONES;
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
  ui.refrescar.addEventListener("click", () => cargarGrupo(grupoDe(hojaActiva), { forzar: true }));

  // En vivo: solo con la vista abierta (al abrir la página se cargan igual, ver abajo).
  setInterval(() => {
    if (vistaVisible()) cargarHojas();
  }, SEGUNDOS_EN_VIVO * 1000);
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
  // Sincronizar Excel -> base de datos (solo administrador)
  // ----------------------------------------------------------
  // De a una hoja por llamada (2025, 2026 y REPARADOS tienen ~11 mil
  // filas cada una). Se puede repetir: solo copia lo que cambió.
  const HOJAS_A_SINCRONIZAR = ["2025", "2026", "EQUI. POR TEC.", "REPARADOS", "DEVOLUCIONES", "MUERTOS", "PIEZA", "REPARACION"];
  const btnSincronizar = document.getElementById("eq-btn-sincronizar");
  const syncStatus = document.getElementById("eq-sync-status");
  if (btnSincronizar && syncStatus) {
    btnSincronizar.addEventListener("click", async () => {
      btnSincronizar.disabled = true;
      syncStatus.hidden = false;
      syncStatus.classList.remove("is-error");
      const partes = [];
      try {
        for (const hoja of HOJAS_A_SINCRONIZAR) {
          syncStatus.textContent = `Copiando ${hoja} a la base de datos… ${partes.length ? "(" + partes.join(" · ") + ")" : ""}`;
          const datos = await llamarExcel({}, { accion: "sincronizarExcel", hoja });
          const r = datos.hojas?.[hoja];
          if (r) partes.push(`${hoja}: ${r.filas} filas (${r.copiadas} copiadas${r.borradas ? `, ${r.borradas} borradas` : ""})`);
        }
        syncStatus.textContent = `Listo. ${partes.join(" · ")}.`;
        // La vista ya puede leer todo de la base de datos.
        cargarGrupo("chicas", { forzar: true });
        ANUALES.forEach((hoja) => cargarGrupo(hoja, { forzar: true }));
      } catch (error) {
        console.error(error);
        syncStatus.textContent = `No se pudo sincronizar. (${error.message})${partes.length ? " Hecho: " + partes.join(" · ") : ""}`;
        syncStatus.classList.add("is-error");
      } finally {
        btnSincronizar.disabled = false;
      }
    });
  }

  // Al abrir la página se cargan todas las hojas (así ya están listas al entrar).
  cargadoresDeVista.equipos = () => {
    cargarGrupo("chicas");
    ANUALES.forEach((hoja) => cargarGrupo(hoja));
  };
})();
