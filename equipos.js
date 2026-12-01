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
  const CLAVE_RESPONSABLE = "catapu-devoluciones-responsable";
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
  const cache = {}; // hoja -> {etag, columnas, filas, recibido}
  const enCurso = new Set(); // hojas que se están pidiendo ahora mismo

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
  async function cargarHoja(hoja = hojaActiva, { forzar = false } = {}) {
    if (enCurso.has(hoja)) return;
    enCurso.add(hoja);
    if (hoja === hojaActiva) ui.refrescar.classList.add("is-loading");
    if (hoja === hojaActiva && !cache[hoja]) ui.enVivo.textContent = "Cargando…";
    try {
      const etag = forzar ? "" : cache[hoja]?.etag || "";
      const datos = await llamarExcel({ accion: "hojaEquipos", hoja, etag });
      if (datos.sinCambios && cache[hoja]) {
        cache[hoja].recibido = new Date();
      } else {
        cache[hoja] = { etag: datos.etag, columnas: datos.columnas || [], filas: datos.filas || [], recibido: new Date() };
        if (hoja === hojaActiva) renderizarTabla();
      }
      if (hoja === hojaActiva) {
        mostrarError("");
        actualizarEtiquetaEnVivo();
      }
    } catch (error) {
      console.error(error);
      if (hoja === hojaActiva) {
        mostrarError(`No se pudo cargar ${TITULOS[hoja]}. (${error.message})`);
        ui.enVivo.textContent = "Sin conexión con el Excel";
      }
    } finally {
      enCurso.delete(hoja);
      if (hoja === hojaActiva) ui.refrescar.classList.remove("is-loading");
    }
  }

  function actualizarEtiquetaEnVivo() {
    const datos = cache[hojaActiva];
    ui.enVivo.textContent = datos ? `● En vivo · revisado ${horaCorta(datos.recibido)}` : "Cargando…";
  }

  // ----------------------------------------------------------
  // Tabla
  // ----------------------------------------------------------
  function renderizarTabla() {
    ui.titulo.textContent = TITULOS[hojaActiva];
    const datos = cache[hojaActiva];
    if (!datos) {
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
    mostrarError("");
    renderizarTabla();
    actualizarEtiquetaEnVivo();
    try {
      localStorage.setItem(CLAVE_HOJA, hoja);
    } catch (error) {
      // sin almacenamiento: no se recuerda
    }
    if (vistaVisible()) cargarHoja(hoja);
  }

  ui.pestanas.forEach((boton) => boton.addEventListener("click", () => elegirHoja(boton.dataset.hoja)));
  ui.buscar.addEventListener("input", renderizarTabla);
  ui.refrescar.addEventListener("click", () => cargarHoja(hojaActiva, { forzar: true }));

  // En vivo: solo la hoja que se está viendo, y solo con la vista abierta.
  setInterval(() => {
    if (vistaVisible()) cargarHoja(hojaActiva);
  }, SEGUNDOS_EN_VIVO * 1000);
  document.addEventListener("visibilitychange", () => {
    if (vistaVisible()) cargarHoja(hojaActiva);
  });
  window.addEventListener("hashchange", () => {
    // mostrarVista (script.js) ya cambió el "hidden" de las vistas.
    setTimeout(() => {
      if (vistaVisible()) cargarHoja(hojaActiva);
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
    responsable: document.getElementById("dev-responsable"),
    imei: document.getElementById("dev-imei"),
    observacion: document.getElementById("dev-observacion"),
    agregar: document.getElementById("dev-btn-agregar"),
    lista: document.getElementById("dev-lista"),
    registrar: document.getElementById("dev-btn-registrar"),
    limpiar: document.getElementById("dev-btn-limpiar"),
    status: document.getElementById("dev-status"),
  };
  let devItems = []; // {imei, modelo, observacion}

  // Mismos nombres que el selector de técnico del escaneo de Producción.
  document.querySelectorAll("#escaneo-tecnico option").forEach((opcion) => {
    if (opcion.value) dev.responsable.add(new Option(opcion.textContent, opcion.value));
  });
  try {
    const guardado = localStorage.getItem(CLAVE_RESPONSABLE);
    if (guardado) dev.responsable.value = guardado;
  } catch (error) {
    // sin almacenamiento
  }
  dev.responsable.addEventListener("change", () => {
    try {
      localStorage.setItem(CLAVE_RESPONSABLE, dev.responsable.value);
    } catch (error) {
      // sin almacenamiento
    }
  });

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
    if (!dev.responsable.value) return avisoDev("Elige el responsable.", true);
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
        responsable: dev.responsable.value,
        items: devItems,
      });
      const partes = [`${datos.registrados.length} devolución(es) registrada(s).`];
      if (datos.sinModelo.length) partes.push(`Sin modelo (no están en 2026): ${datos.sinModelo.join(", ")}.`);
      avisoDev(partes.join(" "), datos.sinModelo.length > 0);
      devItems = [];
      renderizarListaDev();
      // Se relee ya, y otra vez en un rato: justo después de escribir,
      // Excel a veces devuelve todavía la versión anterior.
      cargarHoja(HOJA_DEVOLUCIONES, { forzar: true });
      setTimeout(() => cargarHoja(HOJA_DEVOLUCIONES, { forzar: true }), 20000);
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

  // Al abrir la página se carga la hoja elegida (así ya está lista al entrar).
  cargadoresDeVista.equipos = () => cargarHoja(hojaActiva);
})();
