// ============================================================
// VISTA EQUIPOS — pestañas DEVOLUCIONES, MUERTOS, PIEZA y REPARACION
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
  const TITULOS = { DEVOLUCIONES: "Devoluciones", MUERTOS: "Muertos", PIEZA: "Pieza", REPARACION: "Reparación" };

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
  // Las 4 hojas llegan juntas en cada carga: cambiar de pestaña es instantáneo.
  const cache = { etag: "", hojas: {}, recibido: null }; // hojas: nombre -> {columnas, filas} | {error}
  let enCurso = false;
  let forzarAlTerminar = false; // un "forzar" pedido mientras había otra carga

  const vistaVisible = () => ui.vista && !ui.vista.hidden && !document.hidden;

  function mostrarError(texto) {
    ui.status.textContent = texto;
    ui.status.hidden = !texto;
  }

  function horaCorta(fecha) {
    return fecha.toLocaleTimeString("es-PE", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
  }

  // ----------------------------------------------------------
  // Carga de las 4 hojas (con eTag: si el Excel no cambió, no se baja nada)
  // ----------------------------------------------------------
  async function cargarHojas({ forzar = false } = {}) {
    if (enCurso) {
      if (forzar) forzarAlTerminar = true;
      return;
    }
    enCurso = true;
    ui.refrescar.classList.add("is-loading");
    try {
      const datos = await llamarExcel({ accion: "hojasEquipos", etag: forzar ? "" : cache.etag });
      if (!datos.sinCambios) {
        cache.etag = datos.etag;
        cache.hojas = datos.hojas || {};
        renderizarTabla();
      }
      cache.recibido = new Date();
      actualizarEstado();
    } catch (error) {
      console.error(error);
      mostrarError(`No se pudieron cargar las hojas. (${error.message})`);
      ui.enVivo.textContent = "Sin conexión con el Excel";
    } finally {
      enCurso = false;
      ui.refrescar.classList.remove("is-loading");
      if (forzarAlTerminar) {
        forzarAlTerminar = false;
        cargarHojas({ forzar: true });
      }
    }
  }

  // Error de la hoja activa (si solo esa falló) + etiqueta "En vivo".
  function actualizarEstado() {
    const hoja = cache.hojas[hojaActiva];
    mostrarError(hoja && hoja.error ? `No se pudo cargar ${TITULOS[hojaActiva]}. (${hoja.error})` : "");
    actualizarEtiquetaEnVivo();
  }

  function actualizarEtiquetaEnVivo() {
    ui.enVivo.textContent = cache.recibido ? `● En vivo · revisado ${horaCorta(cache.recibido)}` : "Cargando…";
  }

  // ----------------------------------------------------------
  // Tabla
  // ----------------------------------------------------------
  function renderizarTabla() {
    ui.titulo.textContent = TITULOS[hojaActiva];
    const datos = cache.hojas[hojaActiva];
    if (!datos || datos.error) {
      ui.thead.innerHTML = "";
      ui.tbody.innerHTML = "";
      ui.mas.hidden = true;
      return;
    }

    const busqueda = ui.buscar.value.trim().toLowerCase();
    // Lo más reciente arriba: las filas nuevas se agregan al final de la hoja.
    const filas = datos.filas
      .slice()
      .reverse()
      .filter((fila) => !busqueda || fila.some((c) => c.toLowerCase().includes(busqueda)));

    ui.titulo.innerHTML = `${escaparHtml(TITULOS[hojaActiva])} <span class="panel-title-count">${filas.length}</span>`;
    ui.thead.innerHTML = `<tr>${datos.columnas.map((c) => `<th>${escaparHtml(c)}</th>`).join("")}</tr>`;
    ui.tbody.innerHTML = filas.length
      ? filas
          .slice(0, MAX_FILAS)
          .map((fila) => `<tr>${datos.columnas.map((_, i) => `<td>${escaparHtml(fila[i] ?? "")}</td>`).join("")}</tr>`)
          .join("")
      : `<tr><td colspan="${datos.columnas.length || 1}" class="ranking-empty">${busqueda ? "Nada coincide con la búsqueda." : "La hoja está vacía."}</td></tr>`;
    ui.mas.hidden = filas.length <= MAX_FILAS;
    ui.mas.textContent = `Se muestran las ${MAX_FILAS} más recientes de ${filas.length}. Usa "Buscar" para encontrar las demás.`;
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
    renderizarTabla();
    actualizarEstado();
    try {
      localStorage.setItem(CLAVE_HOJA, hoja);
    } catch (error) {
      // sin almacenamiento: no se recuerda
    }
  }

  ui.pestanas.forEach((boton) => boton.addEventListener("click", () => elegirHoja(boton.dataset.hoja)));
  ui.buscar.addEventListener("input", renderizarTabla);
  ui.refrescar.addEventListener("click", () => cargarHojas({ forzar: true }));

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
      cargarHojas({ forzar: true });
      setTimeout(() => cargarHojas({ forzar: true }), 20000);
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

  // Al abrir la página se cargan las 4 hojas (así ya están listas al entrar).
  cargadoresDeVista.equipos = () => cargarHojas();
})();
