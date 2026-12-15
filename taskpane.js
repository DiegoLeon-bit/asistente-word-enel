/* Asistente Enel para Word - versión 0.6.
   Los valores del caso se procesan en el complemento y se insertan en el documento.
   Las definiciones de campos personalizados se guardan localmente; los valores no se persisten. */

(function () {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const officeNotice = $("officeNotice");
  const checkButton = $("checkButton");
  const applyButton = $("applyButton");
  const resetButton = $("resetButton");
  const clearFormButton = $("clearFormButton");
  const addFieldButton = $("addFieldButton");
  const addDetectedButton = $("addDetectedButton");
  const resultsText = $("resultsText");
  const resultsList = $("resultsList");
  const customFieldsContainer = $("customFields");
  const customValueFieldsContainer = $("customValueFields");
  const customEmpty = $("customEmpty");
  const STORAGE_KEY = "asistenteEnel.customFields.v2";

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
  let detectedTokens = [];
  let draggedFieldId = null;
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

  function setNotice(message, type) {
    officeNotice.textContent = message;
    officeNotice.className = "notice" + (type ? " " + type : "");
  }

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

  function showCounts(counts) {
    resultsList.replaceChildren();
    const entries = Object.entries(counts).sort((a, b) => {
      return b[1] - a[1] || a[0].localeCompare(b[0]);
    });
    if (entries.length === 0) {
      resultsText.textContent = "No se encontraron marcadores con el formato {{NOMBRE_CAMPO}} en el texto principal del documento.";
      addDetectedButton.hidden = true;
      detectedTokens = [];
      return;
    }

    resultsText.textContent = "Marcadores ordenados de mayor a menor cantidad de coincidencias. Usa el botón de cada etiqueta para desplazarte por sus apariciones en Word.";
    detectedTokens = entries.map(([token]) => token);

    for (const [token, count] of entries) {
      const li = document.createElement("li");
      const topLine = document.createElement("div");
      topLine.className = "result-topline";
      const tokenSpan = document.createElement("span");
      const countSpan = document.createElement("span");
      tokenSpan.className = "result-token";
      tokenSpan.textContent = token;
      countSpan.className = "result-count";
      countSpan.textContent = count + (count === 1 ? " coincidencia" : " coincidencias");
      topLine.append(tokenSpan, countSpan);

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

      li.append(topLine, navigateButton);
      resultsList.appendChild(li);
    }

    const configuredTokens = new Set(builtInFields.map((field) => field.token));
    customFields.forEach((field) => {
      if (field.token.trim()) configuredTokens.add(field.token.trim());
    });
    const unconfigured = detectedTokens.filter((token) => !configuredTokens.has(token));
    addDetectedButton.hidden = unconfigured.length === 0;
    addDetectedButton.textContent = unconfigured.length === 1
      ? "Crear campo para la etiqueta nueva"
      : "Crear campos para " + unconfigured.length + " etiquetas nuevas";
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
      for (const token of matches) counts[token] = (counts[token] || 0) + 1;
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
    addDetectedButton.hidden = true;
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

  addDetectedButton.addEventListener("click", () => {
    const configuredTokens = new Set(builtInFields.map((field) => field.token));
    customFields.forEach((field) => {
      if (field.token.trim()) configuredTokens.add(field.token.trim());
    });

    const newTokens = detectedTokens.filter((token) => !configuredTokens.has(token));
    if (newTokens.length === 0) {
      addDetectedButton.hidden = true;
      setNotice("No hay etiquetas nuevas para agregar.", "warning");
      return;
    }

    newTokens.forEach((token) => {
      const key = token.slice(2, -2);
      const label = suggestedLabels[key] || key.toLowerCase().replace(/_/g, " ").replace(/(^|\s)\S/g, (letter) => letter.toUpperCase());
      customFields.push(createCustomField(label, token));
    });

    saveCustomFields();
    renderCustomFields();
    addDetectedButton.hidden = true;
    setNotice(newTokens.length + (newTokens.length === 1 ? " campo creado" : " campos creados") + ". Diligencia el contenido en la parte superior y pulsa “Aplicar al documento”.", "success");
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
    const emptyFields = configuredFields.filter((field) => !field.getValue().trim());
    if (filledFields.length === 0) {
      setNotice("Diligencia al menos un campo antes de aplicar los cambios.", "warning");
      return;
    }

    applyButton.disabled = true;
    checkButton.disabled = true;
    let total = 0;
    let capturedSnapshotThisRun = false;
    const applied = [];
    const missing = [];

    try {
      // La primera aplicación conserva una copia exacta del cuerpo antes de reemplazar etiquetas.
      if (!documentBackupOoxml) {
        documentBackupOoxml = await captureDocumentSnapshot();
        capturedSnapshotThisRun = true;
      }

      for (const field of filledFields) {
        const count = await replaceToken(field.token, field.getValue());
        total += count;
        if (count > 0) applied.push(field.token + " (" + count + ")");
        else missing.push(field.token);
      }

      const skipped = emptyFields.map((field) => field.token);
      let message = total + (total === 1 ? " marcador reemplazado." : " marcadores reemplazados.");
      if (applied.length) message += " Aplicados: " + applied.join(", ") + ".";
      if (missing.length) message += " No encontrados: " + missing.join(", ") + ".";
      if (skipped.length) message += " Campos vacíos omitidos: " + skipped.join(", ") + ".";

      if (total > 0) {
        message += " Puedes recuperar el documento anterior con “Reiniciar documento” mientras mantengas abierto este panel.";
      } else if (capturedSnapshotThisRun) {
        documentBackupOoxml = null;
      }
      setNotice(message, total > 0 ? "success" : "warning");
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
    if (typeof Office === "undefined" || !Office.onReady) {
      setNotice("La biblioteca de Office no se ha cargado. Abre este panel desde Word y verifica la conexión.", "warning");
      return;
    }

    Office.onReady((info) => {
      officeReady = true;
      wordAvailable = !!(info && info.host === Office.HostType.Word && typeof Word !== "undefined");
      if (wordAvailable) {
        setNotice("Conectado a Word. Puedes ordenar las etiquetas arrastrando el control ⠿ o usando las flechas.", "success");
        checkButton.disabled = false;
        applyButton.disabled = false;
        resetButton.disabled = false;
      } else {
        setNotice("El panel cargó, pero no detecta un documento de Word. Ábrelo desde Word para probar los reemplazos.", "warning");
      }
    });
  }

  checkButton.disabled = true;
  applyButton.disabled = true;
  initialize();
})();
