/* Asistente Enel para Word - versión 0.16.
   Los valores del caso se procesan en el complemento y se insertan en el documento.
   Las definiciones de campos personalizados se guardan localmente; los valores no se persisten. */

(function () {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const officeNotice = $("officeNotice");
  const checkButton = $("checkButton");
  const applyButton = $("applyButton");
  const applyFormatButton = $("applyFormatButton");
  const toggleItalicButton = $("toggleItalicButton");
  const justifyButton = $("justifyButton");
  const lineSpacingButton = $("lineSpacingButton");
  const applyHighlightButton = $("applyHighlightButton");
  const removeHighlightButton = $("removeHighlightButton");
  const downloadButton = $("downloadButton");
  const caseNumberInput = $("caseNumber");
  const fontFamilyInput = $("fontFamily");
  const fontSizeInput = $("fontSize");
  const resetButton = $("resetButton");
  const toggleAutoScrollButton = $("toggleAutoScrollButton");
  const clearFormButton = $("clearFormButton");
  const addFieldButton = $("addFieldButton");
  const blockedSection = $("blockedSection");
  const blockedTokensList = $("blockedTokensList");
  const resultsText = $("resultsText");
  const resultsList = $("resultsList");
  const customFieldsContainer = $("customFields");
  const customValueFieldsContainer = $("customValueFields");
  const customEmpty = $("customEmpty");
  const STORAGE_KEY = "asistenteEnel.customFields.v2";
  const BLOCKED_STORAGE_KEY = "asistenteEnel.blockedTokens.v1";

  const builtInFields = [
    { token: "{{NOMBRE_CLIENTE}}", input: "clientName", label: "Nombre del cliente" },
    { token: "{{NUMERO_CASO}}", input: "caseNumber", label: "Número de caso" },
    { token: "{{SUMINISTRO}}", input: "supplyNumber", label: "Número de suministro" }
  ];

  const suggestedLabels = {
    NOMBRE_CAMPO: "Nombre del campo",
    FECHA_CASO: "Fecha del caso",
    PETICION_CLIENTE: "Petición del cliente",
    PERIODO_FACTURADO: "Periodo facturado",
    META_CONSUMO: "Meta de consumo",
    CONSUMO_REGISTRADO: "Consumo registrado",
    ANALISIS_CASO: "Análisis del caso",
    OBSERVACIONES_INTERNAS: "Observaciones internas",
    REMISION_RESPUESTA: "Remisión de respuesta"
  };

  let officeReady = false;
  let wordAvailable = false;
  let lastDetectedCounts = {};
  let blockedTokens = loadBlockedTokens();
  let draggedFieldId = null;
  let selectionHandlerBusy = false;
  let selectionHandlerRegistered = false;
  let selectionDetectionTimer = null;
  let autoScrollEnabled = true;
  // Copia temporal del cuerpo del documento antes de la primera aplicación.
  // Se mantiene solo en memoria para no guardar contenido del cliente en el almacenamiento local.
  let documentBackupOoxml = null;
  let nextId = 1;
  let customFields = loadCustomFields();

  function makeId() {
    const id = "campo_" + Date.now().toString(36) + "_" + nextId;
    nextId += 1;
    return id;
  }

  function loadCustomFields() {
    try {
      const saved = window.localStorage.getItem(STORAGE_KEY);
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      if (!Array.isArray(parsed)) return [];
      return parsed
        .filter((item) => item && typeof item.token === "string" && typeof item.label === "string")
        .filter((item) => {
          const token = item.token.trim().toUpperCase();
          const label = item.label.trim().normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
          return token !== "{{RESPUESTA_FONDO}}" && token !== "{{RESPUESTA_DE_FONDO}}" && label !== "respuesta de fondo";
        })
        .map((item) => ({ id: String(item.id || makeId()), token: item.token, label: item.label, value: "" }));
    } catch (_) {
      return [];
    }
  }

  function saveCustomFields() {
    try {
      const definitions = customFields.map(({ id, token, label }) => ({ id, token, label }));
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(definitions));
    } catch (_) {
      setNotice("No se pudo guardar la configuración local de los campos. Puedes seguir usando el formulario mientras permanezca abierto.", "warning");
    }
  }

  function loadBlockedTokens() {
    try {
      const saved = window.localStorage.getItem(BLOCKED_STORAGE_KEY);
      const parsed = saved ? JSON.parse(saved) : [];
      return new Set(Array.isArray(parsed) ? parsed.filter((token) => typeof token === "string") : []);
    } catch (_) {
      return new Set();
    }
  }

  function saveBlockedTokens() {
    try {
      window.localStorage.setItem(BLOCKED_STORAGE_KEY, JSON.stringify(Array.from(blockedTokens)));
    } catch (_) {
      setNotice("No se pudo guardar la lista de etiquetas bloqueadas en este navegador.", "warning");
    }
  }

  function setNotice(message, type) {
    officeNotice.textContent = message || "";
    officeNotice.className = "notice" + (type ? " " + type : "");
    officeNotice.hidden = !message;
  }

  function updateAutoScrollButton() {
    if (!toggleAutoScrollButton) return;
    toggleAutoScrollButton.textContent = autoScrollEnabled
      ? "Pausar desplazamiento automático"
      : "Reanudar desplazamiento automático";
    toggleAutoScrollButton.setAttribute("aria-pressed", String(!autoScrollEnabled));
    toggleAutoScrollButton.classList.toggle("is-paused", !autoScrollEnabled);
    toggleAutoScrollButton.title = autoScrollEnabled
      ? "Pausar el movimiento automático del panel al seleccionar etiquetas en Word"
      : "Reanudar el movimiento automático del panel al seleccionar etiquetas en Word";
  }

  function toggleAutoScroll(source) {
    autoScrollEnabled = !autoScrollEnabled;
    updateAutoScrollButton();
    const method = source === "shortcut" ? " mediante el atajo de teclado" : "";
    setNotice(
      autoScrollEnabled
        ? "Desplazamiento automático reanudado" + method + ". Al seleccionar una etiqueta, el panel irá a su campo."
        : "Desplazamiento automático pausado" + method + ". Las etiquetas seguirán detectándose, pero el panel no se moverá.",
      autoScrollEnabled ? "success" : "warning"
    );
  }

  toggleAutoScrollButton.addEventListener("click", () => toggleAutoScroll("button"));

  // Atajo disponible cuando el foco está dentro del panel del complemento.
  // Ctrl + Alt + Shift + P permite pausar/reanudar sin pulsar el botón.
  window.addEventListener("keydown", (event) => {
    if (event.repeat || event.code !== "KeyP" || !event.ctrlKey || !event.altKey || !event.shiftKey) return;
    event.preventDefault();
    event.stopPropagation();
    toggleAutoScroll("shortcut");
  }, true);

  function createCustomField(label, token) {
    return { id: makeId(), label: label || "", token: token || "", value: "" };
  }

  function updateCustomField(id, key, value) {
    const field = customFields.find((item) => item.id === id);
    if (!field) return;
    field[key] = value;
    saveCustomFields();
  }

  function getCustomValueCaption(field, index) {
    // Se identifica cada entrada con el marcador exacto; no se repite el subtítulo "Contenido para insertar".
    return (field.token || "").trim() || (field.label || "").trim() || ("Campo personalizado " + (index + 1));
  }

  function renderCustomValueFields() {
    customValueFieldsContainer.replaceChildren();
    if (customFields.length === 0) return;

    customFields.forEach((field, index) => {
      const fieldId = "customValue_" + field.id;
      const caption = document.createElement("label");
      caption.className = "custom-value-caption";
      caption.id = "customValueLabel_" + field.id;
      caption.htmlFor = fieldId;
      caption.textContent = getCustomValueCaption(field, index);

      const valueInput = document.createElement("input");
      valueInput.type = "text";
      valueInput.id = fieldId;
      valueInput.autocomplete = "off";
      valueInput.className = "custom-value";
      valueInput.dataset.fieldId = field.id;
      valueInput.placeholder = "Escribe o pega aquí el contenido…";
      valueInput.value = field.value || "";
      valueInput.addEventListener("input", () => { field.value = valueInput.value; });

      customValueFieldsContainer.append(caption, valueInput);
    });
  }

  function reorderCustomField(sourceId, targetId) {
    draggedFieldId = null;
    const sourceIndex = customFields.findIndex((field) => field.id === sourceId);
    const targetIndex = customFields.findIndex((field) => field.id === targetId);
    if (sourceIndex < 0 || targetIndex < 0 || sourceIndex === targetIndex) return;

    const [moved] = customFields.splice(sourceIndex, 1);
    customFields.splice(targetIndex, 0, moved);
    saveCustomFields();
    renderCustomFields();
  }

  function moveCustomField(fieldId, direction) {
    const index = customFields.findIndex((field) => field.id === fieldId);
    const targetIndex = index + direction;
    if (index < 0 || targetIndex < 0 || targetIndex >= customFields.length) return;
    const [moved] = customFields.splice(index, 1);
    customFields.splice(targetIndex, 0, moved);
    saveCustomFields();
    renderCustomFields();
  }

  function renderCustomFields(focusId) {
    customFieldsContainer.replaceChildren();
    customEmpty.hidden = customFields.length > 0;

    customFields.forEach((field, index) => {
      const card = document.createElement("article");
      card.className = "custom-field-card";
      card.dataset.fieldId = field.id;

      const heading = document.createElement("div");
      heading.className = "custom-field-heading";

      const title = document.createElement("strong");
      title.textContent = "Campo personalizado " + (index + 1);

      const tools = document.createElement("div");
      tools.className = "custom-field-tools";

      const dragHandle = document.createElement("button");
      dragHandle.className = "drag-handle";
      dragHandle.type = "button";
      dragHandle.draggable = true;
      dragHandle.textContent = "⠿";
      dragHandle.title = "Arrastra para cambiar el orden";
      dragHandle.setAttribute("aria-label", "Arrastrar para reorganizar " + (field.label || field.token || "campo personalizado"));
      dragHandle.addEventListener("dragstart", (event) => {
        draggedFieldId = field.id;
        card.classList.add("dragging");
        if (event.dataTransfer) {
          event.dataTransfer.effectAllowed = "move";
          event.dataTransfer.setData("text/plain", field.id);
        }
      });
      dragHandle.addEventListener("dragend", () => {
        draggedFieldId = null;
        customFieldsContainer.querySelectorAll(".custom-field-card").forEach((item) => {
          item.classList.remove("dragging", "drag-over");
        });
      });
      dragHandle.addEventListener("keydown", (event) => {
        if (event.key === "ArrowUp" || event.key === "ArrowDown") {
          event.preventDefault();
          moveCustomField(field.id, event.key === "ArrowUp" ? -1 : 1);
        }
      });

      const moveUpButton = document.createElement("button");
      moveUpButton.className = "order-button";
      moveUpButton.type = "button";
      moveUpButton.textContent = "↑";
      moveUpButton.title = "Mover hacia arriba";
      moveUpButton.setAttribute("aria-label", "Mover " + (field.label || field.token || "campo") + " hacia arriba");
      moveUpButton.disabled = index === 0;
      moveUpButton.addEventListener("click", () => moveCustomField(field.id, -1));

      const moveDownButton = document.createElement("button");
      moveDownButton.className = "order-button";
      moveDownButton.type = "button";
      moveDownButton.textContent = "↓";
      moveDownButton.title = "Mover hacia abajo";
      moveDownButton.setAttribute("aria-label", "Mover " + (field.label || field.token || "campo") + " hacia abajo");
      moveDownButton.disabled = index === customFields.length - 1;
      moveDownButton.addEventListener("click", () => moveCustomField(field.id, 1));

      const removeButton = document.createElement("button");
      removeButton.className = "remove-field-button";
      removeButton.type = "button";
      removeButton.textContent = "Eliminar";
      removeButton.setAttribute("aria-label", "Eliminar " + (field.label || field.token || "campo personalizado"));
      removeButton.addEventListener("click", () => {
        customFields = customFields.filter((item) => item.id !== field.id);
        saveCustomFields();
        renderCustomFields();
      });

      tools.append(dragHandle, moveUpButton, moveDownButton, removeButton);
      heading.append(title, tools);

      const labelCaption = document.createElement("label");
      labelCaption.textContent = "Nombre del campo";
      const labelInput = document.createElement("input");
      labelInput.type = "text";
      labelInput.autocomplete = "off";
      labelInput.placeholder = "Ej. Periodo facturado";
      labelInput.value = field.label;
      labelInput.addEventListener("input", () => {
        updateCustomField(field.id, "label", labelInput.value);
        const valueCaption = $("customValueLabel_" + field.id);
        if (valueCaption && !field.token.trim()) valueCaption.textContent = getCustomValueCaption(field, index);
      });

      const tokenCaption = document.createElement("label");
      tokenCaption.textContent = "Etiqueta que escribiste en Word";
      const tokenInput = document.createElement("input");
      tokenInput.type = "text";
      tokenInput.autocomplete = "off";
      tokenInput.spellcheck = false;
      tokenInput.placeholder = "Ej. {{PERIODO_FACTURADO}}";
      tokenInput.value = field.token;
      tokenInput.addEventListener("input", () => {
        updateCustomField(field.id, "token", tokenInput.value);
        const valueCaption = $("customValueLabel_" + field.id);
        if (valueCaption) valueCaption.textContent = getCustomValueCaption(field, index);
      });

      const hint = document.createElement("p");
      hint.className = "field-hint";
      hint.textContent = "El valor se diligencia arriba, junto a los datos del caso. La etiqueta debe coincidir exactamente con el marcador del documento.";

      card.addEventListener("dragover", (event) => {
        if (!draggedFieldId || draggedFieldId === field.id) return;
        event.preventDefault();
        card.classList.add("drag-over");
        if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
      });
      card.addEventListener("dragleave", () => card.classList.remove("drag-over"));
      card.addEventListener("drop", (event) => {
        event.preventDefault();
        card.classList.remove("drag-over");
        const sourceId = (event.dataTransfer && event.dataTransfer.getData("text/plain")) || draggedFieldId;
        if (sourceId) reorderCustomField(sourceId, field.id);
      });

      card.append(heading, labelCaption, labelInput, tokenCaption, tokenInput, hint);
      customFieldsContainer.appendChild(card);

      if (focusId === field.id) labelInput.focus();
    });

    renderCustomValueFields();
  }

  function getConfiguredFields() {
    const configured = builtInFields.map((field) => ({
      token: field.token,
      label: field.label,
      getValue: () => $(field.input).value
    }));

    const usedTokens = new Set(builtInFields.map((field) => field.token));
    for (const field of customFields) {
      const token = field.token.trim();
      const label = field.label.trim();
      const value = field.value || "";

      // Las tarjetas totalmente vacías se ignoran hasta que el usuario las configure.
      if (!token && !label && !value.trim()) continue;
      if (!label) throw new Error("Escribe el nombre de cada campo personalizado.");
      if (!/^\{\{[A-Z0-9_]+\}\}$/.test(token)) {
        throw new Error("La etiqueta de “" + label + "” debe tener el formato {{NOMBRE_CAMPO}}, usando mayúsculas, números y guion bajo.");
      }
      if (usedTokens.has(token)) throw new Error("La etiqueta " + token + " está repetida. Cada campo debe tener una etiqueta distinta.");
      usedTokens.add(token);
      configured.push({ token, label, getValue: () => field.value || "" });
    }
    return configured;
  }

  function isTokenConfigured(token) {
    return builtInFields.some((field) => field.token === token) ||
      customFields.some((field) => field.token.trim() === token);
  }

  function createFieldFromToken(token) {
    if (isTokenConfigured(token)) return false;
    const key = token.slice(2, -2);
    const label = suggestedLabels[key] || key.toLowerCase().replace(/_/g, " ").replace(/(^|\s)\S/g, (letter) => letter.toUpperCase());
    customFields.push(createCustomField(label, token));
    saveCustomFields();
    renderCustomFields();
    return true;
  }

  // Relaciona el marcador seleccionado en Word con su entrada del formulario.
  function getFormTokens() {
    const tokens = builtInFields.map((field) => field.token);
    for (const field of customFields) {
      const token = (field.token || "").trim();
      if (/^\{\{[A-Z0-9_]+\}\}$/.test(token) && !tokens.includes(token)) tokens.push(token);
    }
    // Incluye también etiquetas detectadas que aún no tengan input: al hacer clic,
    // el panel puede llevar al botón Agregar de esa etiqueta.
    for (const token of Object.keys(lastDetectedCounts)) {
      if (!tokens.includes(token)) tokens.push(token);
    }
    return tokens;
  }

  function focusFormInputForToken(token) {
    const builtIn = builtInFields.find((field) => field.token === token);
    let input = builtIn ? $(builtIn.input) : null;

    if (!input) {
      const custom = customFields.find((field) => field.token.trim() === token);
      if (custom) input = $("customValue_" + custom.id);
    }

    document.querySelectorAll(".linked-input-highlight").forEach((element) => {
      element.classList.remove("linked-input-highlight");
    });

    if (input) {
      if (autoScrollEnabled) {
        input.scrollIntoView({ behavior: "smooth", block: "center" });
        try { input.focus({ preventScroll: true }); } catch (_) { input.focus(); }
      }
      input.classList.add("linked-input-highlight");
      window.setTimeout(() => input.classList.remove("linked-input-highlight"), 1500);
      if (autoScrollEnabled) {
        setNotice("Seleccionaste " + token + ". El campo correspondiente está listo para diligenciar.", "success");
      } else {
        setNotice("Se detectó " + token + ". El desplazamiento automático está pausado.", "warning");
      }
      return true;
    }

    // Si la etiqueta fue detectada pero aún no se agregó al formulario,
    // lleva al botón Agregar para crear su entrada primero.
    const addButton = Array.from(resultsList.querySelectorAll("button[data-add-token]"))
      .find((button) => button.dataset.addToken === token);
    if (addButton) {
      if (autoScrollEnabled) {
        addButton.scrollIntoView({ behavior: "smooth", block: "center" });
        try { addButton.focus({ preventScroll: true }); } catch (_) { addButton.focus(); }
      }
      setNotice(
        autoScrollEnabled
          ? "La etiqueta " + token + " aún no tiene un campo. Pulsa Agregar para incorporarla al formulario."
          : "La etiqueta " + token + " está detectada, pero el desplazamiento automático está pausado.",
        "warning"
      );
      return true;
    }
    return false;
  }

  function readCurrentSelectedText() {
    return new Promise((resolve) => {
      try {
        Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (result) => {
          if (result && result.status === Office.AsyncResultStatus.Succeeded) resolve(String(result.value || ""));
          else resolve("");
        });
      } catch (_) {
        resolve("");
      }
    });
  }

  function matchTokenInSelectedText(selectedText, tokens) {
    if (!selectedText) return null;
    const direct = tokens.filter((token) => selectedText.includes(token));
    if (direct.length === 1) return direct[0];
    if (direct.length > 1) return null;

    const selected = selectedText.trim();
    if (selected.length >= 3) {
      const partial = tokens.filter((token) => token.includes(selected));
      if (partial.length === 1) return partial[0];
    }
    return null;
  }

  async function findTokenAtCurrentSelection(tokens) {
    if (!tokens || tokens.length === 0) return null;

    return Word.run(async (context) => {
      const selection = context.document.getSelection();
      const body = context.document.body;
      const searches = tokens.map((token) => {
        const matches = body.search(token, { matchCase: true, matchWildcards: false });
        matches.load("items");
        return { token, matches };
      });

      await context.sync();

      // Compara la posición actual del cursor/selección con el rango real de cada
      // etiqueta. Así se distingue cuál marcador se pulsó incluso si el párrafo
      // contiene varias etiquetas, sin depender del nombre HTML del input.
      const comparisons = [];
      searches.forEach(({ token, matches }) => {
        matches.items.forEach((matchRange) => {
          comparisons.push({
            token,
            relation: selection.compareLocationWith(matchRange)
          });
        });
      });

      if (comparisons.length === 0) return null;
      await context.sync();

      const insideRelations = new Set(["Inside", "InsideStart", "InsideEnd", "Equal"]);
      const hits = comparisons.filter((item) => insideRelations.has(item.relation.value));
      return hits.length === 1 ? hits[0].token : null;
    });
  }

  async function findTokenInCurrentParagraph(tokens) {
    return Word.run(async (context) => {
      const selection = context.document.getSelection();
      const paragraphs = selection.paragraphs;
      paragraphs.load("$none");
      await context.sync();
      if (!paragraphs.items.length) return null;

      paragraphs.items.forEach((paragraph) => paragraph.load("text"));
      await context.sync();

      const paragraphText = paragraphs.items.map((paragraph) => paragraph.text || "").join("\n");
      const matches = tokens.filter((token) => paragraphText.includes(token));
      // Respaldo para párrafos que contienen una sola etiqueta. Si hay varias,
      // findTokenAtCurrentSelection intenta identificar la seleccionada por posición.
      return matches.length === 1 ? matches[0] : null;
    });
  }

  async function handleDocumentSelectionChanged() {
    if (!wordAvailable || selectionHandlerBusy) return;
    selectionHandlerBusy = true;
    try {
      const tokens = getFormTokens();
      if (!tokens.length) return;

      const selectedText = await readCurrentSelectedText();
      let token = matchTokenInSelectedText(selectedText, tokens);
      if (!token) {
        try {
          token = await findTokenAtCurrentSelection(tokens);
        } catch (_) {
          // Algunas versiones de Word no exponen todas las comparaciones de rango.
          // En ese caso se mantiene el método de respaldo por párrafo.
        }
      }
      if (!token) token = await findTokenInCurrentParagraph(tokens);
      if (token) focusFormInputForToken(token);
    } catch (_) {
      // Un clic fuera de una etiqueta no debe interrumpir el trabajo en Word.
    } finally {
      selectionHandlerBusy = false;
    }
  }

  function onDocumentSelectionChanged() {
    if (selectionDetectionTimer) window.clearTimeout(selectionDetectionTimer);
    selectionDetectionTimer = window.setTimeout(() => {
      handleDocumentSelectionChanged();
    }, 140);
  }

  function registerDocumentSelectionHandler() {
    if (selectionHandlerRegistered || !Office.context || !Office.context.document) return;
    try {
      const eventType = Office.EventType && Office.EventType.DocumentSelectionChanged
        ? Office.EventType.DocumentSelectionChanged
        : "documentSelectionChanged";
      Office.context.document.addHandlerAsync(eventType, onDocumentSelectionChanged, (result) => {
        if (result && result.status === Office.AsyncResultStatus.Succeeded) {
          selectionHandlerRegistered = true;
        }
      });
    } catch (_) {
      // La navegación manual desde la lista de etiquetas sigue disponible
      // si el host no admite el evento de selección común.
    }
  }

  function renderBlockedTokens() {
    blockedTokensList.replaceChildren();
    const tokens = Array.from(blockedTokens).sort((a, b) => a.localeCompare(b));
    blockedSection.hidden = tokens.length === 0;

    for (const token of tokens) {
      const item = document.createElement("li");
      const name = document.createElement("span");
      name.className = "result-token";
      name.textContent = token;

      const unlockButton = document.createElement("button");
      unlockButton.type = "button";
      unlockButton.className = "result-action-button result-unblock-button";
      unlockButton.textContent = "Desbloquear";
      unlockButton.addEventListener("click", async () => {
        unlockButton.disabled = true;
        blockedTokens.delete(token);
        saveBlockedTokens();
        try {
          lastDetectedCounts = await inspectDocument();
          showCounts(lastDetectedCounts);
          setNotice("La etiqueta " + token + " volvió a incluirse en las revisiones.", "success");
        } catch (error) {
          showCounts(lastDetectedCounts);
          setNotice(error.message || "No fue posible actualizar las etiquetas.", "error");
        }
      });

      item.append(name, unlockButton);
      blockedTokensList.appendChild(item);
    }
  }

  function showCounts(counts) {
    lastDetectedCounts = { ...counts };
    resultsList.replaceChildren();
    const entries = Object.entries(lastDetectedCounts).sort((a, b) => {
      return b[1] - a[1] || a[0].localeCompare(b[0]);
    });

    if (entries.length === 0) {
      resultsText.textContent = blockedTokens.size
        ? "No hay etiquetas activas para mostrar. Las etiquetas bloqueadas se omiten de las próximas revisiones."
        : "No se encontraron marcadores con el formato {{NOMBRE_CAMPO}} en el texto principal del documento.";
      renderBlockedTokens();
      return;
    }

    resultsText.textContent = "Etiquetas ordenadas de mayor a menor cantidad de coincidencias. Puedes agregarlas al formulario, bloquearlas o recorrer sus apariciones en Word.";

    for (const [token, count] of entries) {
      const li = document.createElement("li");
      li.dataset.token = token;
      const topLine = document.createElement("div");
      topLine.className = "result-topline";
      const tokenSpan = document.createElement("span");
      const countSpan = document.createElement("span");
      tokenSpan.className = "result-token";
      tokenSpan.textContent = token;
      countSpan.className = "result-count";
      countSpan.textContent = count + (count === 1 ? " coincidencia" : " coincidencias");
      topLine.append(tokenSpan, countSpan);

      const controls = document.createElement("div");
      controls.className = "result-actions";

      const addButton = document.createElement("button");
      addButton.type = "button";
      addButton.className = "result-action-button result-add-button";
      addButton.dataset.addToken = token;
      const configured = isTokenConfigured(token);
      addButton.textContent = configured ? "Agregada" : "Agregar";
      addButton.disabled = configured;
      addButton.title = configured ? "Esta etiqueta ya tiene un campo en el formulario" : "Crear un campo del formulario para esta etiqueta";
      addButton.addEventListener("click", () => {
        if (createFieldFromToken(token)) {
          showCounts(lastDetectedCounts);
          setNotice("Se agregó " + token + " al formulario. Su contenido se diligencia en la parte superior.", "success");
        }
      });

      const blockButton = document.createElement("button");
      blockButton.type = "button";
      blockButton.className = "result-action-button result-block-button";
      blockButton.textContent = "Bloquear";
      blockButton.title = "Excluir esta etiqueta de las próximas revisiones";
      blockButton.addEventListener("click", () => {
        blockedTokens.add(token);
        saveBlockedTokens();
        delete lastDetectedCounts[token];
        showCounts(lastDetectedCounts);
        setNotice("La etiqueta " + token + " quedó bloqueada y no aparecerá en futuras revisiones hasta que la desbloquees.", "success");
      });

      const navigateButton = document.createElement("button");
      navigateButton.type = "button";
      navigateButton.className = "result-navigate-button";
      let nextOccurrence = 0;
      navigateButton.textContent = "Ir a coincidencia 1 de " + count;
      navigateButton.addEventListener("click", async () => {
        navigateButton.disabled = true;
        try {
          const result = await navigateToOccurrence(token, nextOccurrence);
          if (result.total > 0) {
            nextOccurrence = (result.index + 1) % result.total;
            navigateButton.textContent = "Ir a coincidencia " + (nextOccurrence + 1) + " de " + result.total;
            setNotice("Etiqueta " + token + ": coincidencia " + (result.index + 1) + " de " + result.total + ". Word se desplazó hasta esa aparición.", "success");
          }
        } catch (error) {
          setNotice(error.message || "No fue posible desplazarse hasta esa etiqueta.", "error");
        } finally {
          navigateButton.disabled = false;
        }
      });

      controls.append(addButton, blockButton);
      li.append(topLine, controls, navigateButton);
      resultsList.appendChild(li);
    }

    renderBlockedTokens();
  }

  async function navigateToOccurrence(token, occurrenceIndex) {
    if (!wordAvailable) throw new Error("Abre este complemento desde un documento de Word para navegar por sus etiquetas.");
    return Word.run(async (context) => {
      const matches = context.document.body.search(token, { matchCase: true, matchWildcards: false });
      matches.load("items");
      await context.sync();
      const total = matches.items.length;
      if (total === 0) throw new Error("La etiqueta " + token + " ya no aparece en el documento. Pulsa “Revisar etiquetas” para actualizar los resultados.");
      const index = Math.max(0, Math.min(occurrenceIndex, total - 1));
      matches.items[index].select();
      await context.sync();
      return { total, index };
    });
  }

  async function inspectDocument() {
    if (!wordAvailable) throw new Error("Abre este complemento desde un documento de Word para utilizar esta función.");
    return Word.run(async (context) => {
      const body = context.document.body;
      body.load("text");
      await context.sync();
      const text = body.text || "";
      const matches = text.match(/\{\{[A-Z0-9_]+\}\}/g) || [];
      const counts = {};
      for (const token of matches) {
        if (blockedTokens.has(token)) continue;
        counts[token] = (counts[token] || 0) + 1;
      }
      return counts;
    });
  }

  async function captureDocumentSnapshot() {
    return Word.run(async (context) => {
      const snapshot = context.document.body.getOoxml();
      await context.sync();
      return snapshot.value;
    });
  }

  async function restoreDocumentSnapshot(ooxml) {
    return Word.run(async (context) => {
      context.document.body.insertOoxml(ooxml, Word.InsertLocation.replace);
      await context.sync();
    });
  }

  async function replaceToken(token, value) {
    return Word.run(async (context) => {
      const matches = context.document.body.search(token, { matchCase: true, matchWildcards: false });
      matches.load("items");
      await context.sync();
      const count = matches.items.length;
      for (const range of matches.items) range.insertText(value, Word.InsertLocation.replace);
      if (count > 0) await context.sync();
      return count;
    });
  }

  checkButton.addEventListener("click", async () => {
    checkButton.disabled = true;
    resultsText.textContent = "Revisando el documento…";
    resultsList.replaceChildren();
    try {
      const counts = await inspectDocument();
      showCounts(counts);
      setNotice("Revisión completada.", "success");
      applyButton.disabled = !wordAvailable;
    } catch (error) {
      setNotice(error.message || "No fue posible revisar el documento.", "error");
      resultsText.textContent = "No se pudo completar la revisión.";
    } finally {
      checkButton.disabled = !wordAvailable;
    }
  });

  addFieldButton.addEventListener("click", () => {
    const field = createCustomField("", "");
    customFields.push(field);
    saveCustomFields();
    renderCustomFields(field.id);
    setNotice("Nuevo campo agregado. Define su nombre y su etiqueta tal como aparece en Word.", "success");
  });

  applyButton.addEventListener("click", async () => {
    let configuredFields;
    try {
      configuredFields = getConfiguredFields();
    } catch (error) {
      setNotice(error.message || "Revisa la configuración de tus campos personalizados.", "error");
      return;
    }

    const filledFields = configuredFields.filter((field) => field.getValue().trim());
    if (filledFields.length === 0) {
      setNotice("Diligencia al menos un campo antes de aplicar los cambios.", "warning");
      return;
    }

    applyButton.disabled = true;
    checkButton.disabled = true;
    let total = 0;
    let capturedSnapshotThisRun = false;

    try {
      // La primera aplicación conserva una copia exacta del cuerpo antes de reemplazar etiquetas.
      if (!documentBackupOoxml) {
        documentBackupOoxml = await captureDocumentSnapshot();
        capturedSnapshotThisRun = true;
      }

      for (const field of filledFields) {
        const count = await replaceToken(field.token, field.getValue());
        total += count;
      }

      if (total === 0 && capturedSnapshotThisRun) {
        documentBackupOoxml = null;
        setNotice("No se encontró ninguna etiqueta configurada para reemplazar. Revisa los marcadores del documento y los valores del formulario.", "warning");
      } else {
        // No mostrar el aviso verde con el recuento de etiquetas reemplazadas.
        setNotice("", "");
      }
      const counts = await inspectDocument();
      showCounts(counts);
    } catch (error) {
      if (total === 0 && capturedSnapshotThisRun) documentBackupOoxml = null;
      setNotice(error.message || "Ocurrió un error al reemplazar los marcadores.", "error");
    } finally {
      applyButton.disabled = !wordAvailable;
      checkButton.disabled = !wordAvailable;
    }
  });


  // Aplica fuente y tamaño al texto que el usuario haya seleccionado directamente en Word.
  applyFormatButton.addEventListener("click", async () => {
    if (!wordAvailable) {
      setNotice("Abre este complemento desde Word para aplicar el formato.", "warning");
      return;
    }

    const fontName = (fontFamilyInput.value || "").trim();
    const fontSize = Number(fontSizeInput.value);
    if (!fontName) {
      setNotice("Selecciona un tipo de fuente.", "warning");
      fontFamilyInput.focus();
      return;
    }
    if (!Number.isFinite(fontSize) || fontSize < 6 || fontSize > 72) {
      setNotice("El tamaño de fuente debe estar entre 6 y 72 puntos.", "warning");
      fontSizeInput.focus();
      return;
    }

    applyFormatButton.disabled = true;
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        await context.sync();

        if (!selection.text || !selection.text.trim()) {
          throw new Error("Primero selecciona en Word el texto que deseas modificar. Puedes seleccionar toda la carta y luego pulsar este botón.");
        }

        selection.font.name = fontName;
        selection.font.size = fontSize;
        await context.sync();
      });
      setNotice("Formato aplicado al texto seleccionado: " + fontName + " de " + fontSize + " pt.", "success");
    } catch (error) {
      setNotice(error.message || "No fue posible aplicar el formato al texto seleccionado.", "error");
    } finally {
      applyFormatButton.disabled = !wordAvailable;
      toggleItalicButton.disabled = !wordAvailable;
    }
  });

  // Alterna la cursiva de la selección actual en Word.
  // Si toda la selección ya está en cursiva, la quita; de lo contrario, la aplica a toda la selección.
  toggleItalicButton.addEventListener("click", async () => {
    if (!wordAvailable) {
      setNotice("Abre este complemento desde Word para modificar la cursiva.", "warning");
      return;
    }

    toggleItalicButton.disabled = true;
    let italicEnabled = false;
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        selection.font.load("italic");
        await context.sync();

        if (!selection.text || !selection.text.trim()) {
          throw new Error("Primero selecciona en Word el texto al que deseas aplicar o quitar la cursiva.");
        }

        // Para una selección mixta (parte normal y parte cursiva), aplica cursiva a toda la selección.
        italicEnabled = selection.font.italic !== true;
        selection.font.italic = italicEnabled;
        await context.sync();
      });

      setNotice(
        italicEnabled ? "Cursiva aplicada al texto seleccionado." : "Cursiva quitada del texto seleccionado.",
        "success"
      );
    } catch (error) {
      setNotice(error.message || "No fue posible modificar la cursiva del texto seleccionado.", "error");
    } finally {
      toggleItalicButton.disabled = !wordAvailable;
    }
  });

  // Justifica los párrafos que contienen la selección actual en Word.
  justifyButton.addEventListener("click", async () => {
    if (!wordAvailable) {
      setNotice("Abre este complemento desde Word para justificar el texto.", "warning");
      return;
    }

    justifyButton.disabled = true;
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        const paragraphs = selection.paragraphs;
        paragraphs.load("$none");
        await context.sync();

        if (!selection.text || !selection.text.trim()) {
          throw new Error("Primero selecciona el texto o coloca el cursor en el párrafo que deseas justificar.");
        }
        if (!paragraphs.items || paragraphs.items.length === 0) {
          throw new Error("No se encontraron párrafos dentro de la selección.");
        }

        paragraphs.items.forEach((paragraph) => {
          paragraph.alignment = Word.Alignment.justified;
        });
        await context.sync();
      });
      setNotice("Se justificaron los párrafos de la selección.", "success");
    } catch (error) {
      setNotice(error.message || "No fue posible justificar los párrafos seleccionados.", "error");
    } finally {
      justifyButton.disabled = !wordAvailable;
    }
  });

  // Aplica interlineado sencillo (1,0) a los párrafos que contienen la selección.
  // En Word.Paragraph, lineSpacing se expresa en puntos y el valor de la interfaz
  // se obtiene dividiendo entre 12; por eso 12 puntos representa 1,0.
  lineSpacingButton.addEventListener("click", async () => {
    if (!wordAvailable) {
      setNotice("Abre este complemento desde Word para modificar el interlineado.", "warning");
      return;
    }

    lineSpacingButton.disabled = true;
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        const paragraphs = selection.paragraphs;
        paragraphs.load("$none");
        await context.sync();

        if (!selection.text || !selection.text.trim()) {
          throw new Error("Primero selecciona el texto cuyos párrafos deseas dejar con interlineado 1,0.");
        }
        if (!paragraphs.items || paragraphs.items.length === 0) {
          throw new Error("No se encontraron párrafos dentro de la selección.");
        }

        paragraphs.items.forEach((paragraph) => {
          paragraph.lineSpacing = 12;
        });
        await context.sync();
      });
      setNotice("Interlineado sencillo (1,0) aplicado a los párrafos seleccionados.", "success");
    } catch (error) {
      setNotice(error.message || "No fue posible aplicar el interlineado 1,0.", "error");
    } finally {
      lineSpacingButton.disabled = !wordAvailable;
    }
  });

  // Acciones independientes de resaltado. La segunda siempre quita el color,
  // incluso si la selección contiene una mezcla de texto resaltado y sin resaltar.
  async function setSelectionHighlight(color, successMessage, errorMessage, button) {
    if (!wordAvailable) {
      setNotice("Abre este complemento desde Word para modificar el resaltado.", "warning");
      return;
    }

    button.disabled = true;
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        await context.sync();

        if (!selection.text || !selection.text.trim()) {
          throw new Error("Primero selecciona el texto al que deseas aplicar esta acción de resaltado.");
        }

        // Word.Font.highlightColor acepta '#RRGGBB' para aplicar un color y null para quitarlo.
        selection.font.highlightColor = color;
        await context.sync();
      });
      setNotice(successMessage, "success");
    } catch (error) {
      setNotice(error.message || errorMessage, "error");
    } finally {
      button.disabled = !wordAvailable;
    }
  }

  applyHighlightButton.addEventListener("click", () => {
    setSelectionHighlight(
      "#FFFF00",
      "Resaltado amarillo aplicado al texto seleccionado.",
      "No fue posible aplicar el resaltado amarillo.",
      applyHighlightButton
    );
  });

  removeHighlightButton.addEventListener("click", () => {
    setSelectionHighlight(
      null,
      "Se quitó el resaltado del texto seleccionado.",
      "No fue posible quitar el resaltado del texto seleccionado.",
      removeHighlightButton
    );
  });

  // Descarga una copia DOCX del documento abierto mediante Office.Document.getFileAsync.
  function officeAsyncResultToPromise(invoke, description) {
    return new Promise((resolve, reject) => {
      try {
        invoke((result) => {
          if (result && result.status === Office.AsyncResultStatus.Succeeded) {
            resolve(result.value);
          } else {
            const message = result && result.error && result.error.message
              ? result.error.message
              : "No fue posible " + description + ".";
            reject(new Error(message));
          }
        });
      } catch (error) {
        reject(error);
      }
    });
  }

  function toOfficeByteArray(data) {
    if (data instanceof Uint8Array) return new Uint8Array(data);
    if (data instanceof ArrayBuffer) return new Uint8Array(data.slice(0));
    if (ArrayBuffer.isView(data)) {
      return new Uint8Array(data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength));
    }
    if (Array.isArray(data)) return new Uint8Array(data);
    throw new Error("Word devolvió un segmento de archivo en un formato no reconocido.");
  }

  async function getCurrentDocumentBlob(fileType, mimeType) {
    const file = await officeAsyncResultToPromise(
      (callback) => Office.context.document.getFileAsync(fileType, { sliceSize: 65536 }, callback),
      "preparar el documento para descargar"
    );

    const parts = [];
    try {
      for (let index = 0; index < file.sliceCount; index += 1) {
        const slice = await officeAsyncResultToPromise(
          (callback) => file.getSliceAsync(index, callback),
          "leer una parte del documento"
        );
        parts.push(toOfficeByteArray(slice.data));
      }
      if (parts.length === 0) throw new Error("El documento no contiene datos para descargar.");
      return new Blob(parts, { type: mimeType });
    } finally {
      try {
        await officeAsyncResultToPromise((callback) => file.closeAsync(callback), "cerrar el archivo temporal");
      } catch (_) {
        // La descarga ya puede completarse aunque Office no confirme el cierre del archivo temporal.
      }
    }
  }

  function getSafeDownloadBaseName() {
    const caseNumber = (caseNumberInput && caseNumberInput.value ? caseNumberInput.value : "").trim();
    const entered = "Propuesta de respuesta" + (caseNumber ? " " + caseNumber : "");
    const safe = entered
      .replace(/\.docx$/i, "")
      .replace(/[\\/:*?"<>|\u0000-\u001f]/g, "-")
      .replace(/\s+/g, " ")
      .replace(/[. ]+$/g, "")
      .slice(0, 120);
    return safe || "Propuesta de respuesta";
  }

  function triggerBlobDownload(blob, fileName) {
    const objectUrl = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = objectUrl;
    link.download = fileName;
    link.style.display = "none";
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.setTimeout(() => URL.revokeObjectURL(objectUrl), 1500);
  }

  downloadButton.addEventListener("click", async () => {
    if (!wordAvailable || !Office.context || !Office.context.document) {
      setNotice("Abre este complemento desde un documento de Word para descargarlo.", "warning");
      return;
    }

    downloadButton.disabled = true;
    const originalText = downloadButton.textContent;
    downloadButton.textContent = "Preparando descarga…";
    try {
      const mimeType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
      const blob = await getCurrentDocumentBlob(Office.FileType.Compressed, mimeType);
      const fileName = getSafeDownloadBaseName() + ".docx";
      triggerBlobDownload(blob, fileName);
      setNotice("Descarga iniciada: " + fileName, "success");
    } catch (error) {
      const message = error && error.message ? error.message : "No fue posible descargar el documento.";
      setNotice(message, "error");
    } finally {
      downloadButton.disabled = !wordAvailable;
      downloadButton.textContent = originalText;
    }
  });

  // Al presionar Enter desde un campo de datos (preestablecido o personalizado),
  // ejecuta la misma acción del botón Aplicar al documento. Los campos de definición
  // de etiquetas (nombre y marcador) están fuera de esta sección y no disparan la acción.
  const dataFormSection = document.querySelector(".form-section");
  dataFormSection.addEventListener("keydown", (event) => {
    if (event.key !== "Enter" || event.isComposing) return;

    const target = event.target;
    if (!target || !target.matches("#clientName, #caseNumber, #supplyNumber, .custom-value")) return;

    // Evita el comportamiento predeterminado de Enter y aplica solo los campos diligenciados.
    event.preventDefault();
    if (!applyButton.disabled) applyButton.click();
  });

  function clearFormValues() {
    for (const field of builtInFields) {
      const input = $(field.input);
      if (input) input.value = "";
    }
    customFields.forEach((field) => { field.value = ""; });
    customValueFieldsContainer.querySelectorAll(".custom-value").forEach((input) => { input.value = ""; });
  }

  clearFormButton.addEventListener("click", () => {
    clearFormValues();
    setNotice("Se borraron los valores del formulario. El documento y las etiquetas configuradas no se modificaron.", "success");
  });

  resetButton.addEventListener("click", async () => {
    if (resetButton.disabled) return;

    resetButton.disabled = true;
    applyButton.disabled = true;
    checkButton.disabled = true;

    try {
      if (documentBackupOoxml) {
        await restoreDocumentSnapshot(documentBackupOoxml);
        documentBackupOoxml = null;
        clearFormValues();
        const counts = await inspectDocument();
        showCounts(counts);
        setNotice("Documento restablecido y valores del formulario borrados.", "success");
      } else {
        clearFormValues();
        setNotice("Se borraron los valores del formulario. No había una copia pendiente para restaurar el documento.", "success");
      }
    } catch (error) {
      setNotice(error.message || "No fue posible restablecer el documento. Los valores del formulario se conservaron para que puedas intentarlo nuevamente.", "error");
    } finally {
      resetButton.disabled = !wordAvailable;
      applyButton.disabled = !wordAvailable;
      checkButton.disabled = !wordAvailable;
    }
  });

  function initialize() {
    saveCustomFields();
    renderCustomFields();
    renderBlockedTokens();
    if (typeof Office === "undefined" || !Office.onReady) {
      setNotice("La biblioteca de Office no se ha cargado. Abre este panel desde Word y verifica la conexión.", "warning");
      return;
    }

    Office.onReady((info) => {
      officeReady = true;
      wordAvailable = !!(info && info.host === Office.HostType.Word && typeof Word !== "undefined");
      if (wordAvailable) {
        setNotice("Conectado a Word. Haz clic en una etiqueta para ir a su campo del formulario.", "success");
        checkButton.disabled = false;
        applyButton.disabled = false;
        applyFormatButton.disabled = false;
        justifyButton.disabled = false;
        lineSpacingButton.disabled = false;
        toggleItalicButton.disabled = false;
        applyHighlightButton.disabled = false;
        removeHighlightButton.disabled = false;
        downloadButton.disabled = false;
        resetButton.disabled = false;
        toggleAutoScrollButton.disabled = false;
        updateAutoScrollButton();
        registerDocumentSelectionHandler();
      } else {
        setNotice("El panel cargó, pero no detecta un documento de Word. Ábrelo desde Word para probar los reemplazos.", "warning");
      }
    });
  }

  checkButton.disabled = true;
  applyButton.disabled = true;
  applyFormatButton.disabled = true;
  justifyButton.disabled = true;
  lineSpacingButton.disabled = true;
  toggleItalicButton.disabled = true;
  applyHighlightButton.disabled = true;
  removeHighlightButton.disabled = true;
  downloadButton.disabled = true;
  toggleAutoScrollButton.disabled = true;
  updateAutoScrollButton();
  initialize();
})();
