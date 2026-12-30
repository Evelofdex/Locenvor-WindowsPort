(() => {
  const rawData = document.getElementById("formats-data").textContent || "{}";
  const FORMATS = JSON.parse(rawData);
  const SOURCE_GROUPS = FORMATS.source_groups || [];
  const TARGET_FORMATS = FORMATS.target_formats || [];

  const state = {
    theme: document.documentElement.dataset.theme === "dark" ? "dark" : "light",
    manualMode: false,
    sourceGroup: null,
    file: null,
    targetExt: null,
    pdfMode: "classic",
    imageDocxMode: "ocr",
    converting: false,
  };

  const sourceGrid = document.getElementById("source-grid");
  const targetGrid = document.getElementById("target-grid");
  const fileInput = document.getElementById("file-input");
  const dropzone = document.getElementById("dropzone");
  const dropTitle = document.getElementById("drop-title");
  const dropSub = document.getElementById("drop-sub");
  const selectFileBtn = document.getElementById("select-file-btn");
  const manualToggleBtn = document.getElementById("manual-toggle-btn");
  const manualTypePanel = document.getElementById("manual-type-panel");
  const fileCard = document.getElementById("file-card");
  const fileExtBadge = document.getElementById("file-ext-badge");
  const fileNameEl = document.getElementById("file-name");
  const fileSizeEl = document.getElementById("file-size");
  const fileDetectedPill = document.getElementById("file-detected-pill");
  const removeFileBtn = document.getElementById("remove-file-btn");
  const inputError = document.getElementById("input-error");
  const pdfEngineBox = document.getElementById("pdf-engine-box");
  const imageEngineBox = document.getElementById("image-engine-box");
  const convertBtn = document.getElementById("convert-btn");
  const outputBox = document.getElementById("output-box");
  const themeToggleBtn = document.getElementById("theme-toggle-btn");
  const themeToggleIcon = document.getElementById("theme-toggle-icon");
  const themeToggleLabel = document.getElementById("theme-toggle-label");
  const closeSiteBtn = document.getElementById("close-site-btn");

  function renderThemeIcon(theme) {
    const svgNS = "http://www.w3.org/2000/svg";
    const svg = document.createElementNS(svgNS, "svg");
    svg.setAttribute("viewBox", "0 0 24 24");
    svg.setAttribute("width", "16");
    svg.setAttribute("height", "16");
    svg.setAttribute("fill", "none");
    svg.setAttribute("stroke", "currentColor");
    svg.setAttribute("stroke-width", "2");
    svg.setAttribute("stroke-linecap", "round");
    svg.setAttribute("stroke-linejoin", "round");

    if (theme === "dark") {
      const circle = document.createElementNS(svgNS, "circle");
      circle.setAttribute("cx", "12");
      circle.setAttribute("cy", "12");
      circle.setAttribute("r", "4");
      svg.appendChild(circle);
      const rays = [
        ["12", "2", "12", "4"],
        ["12", "20", "12", "22"],
        ["4.93", "4.93", "6.34", "6.34"],
        ["17.66", "17.66", "19.07", "19.07"],
        ["2", "12", "4", "12"],
        ["20", "12", "22", "12"],
        ["6.34", "17.66", "4.93", "19.07"],
        ["19.07", "4.93", "17.66", "6.34"],
      ];
      for (const [x1, y1, x2, y2] of rays) {
        const line = document.createElementNS(svgNS, "line");
        line.setAttribute("x1", x1);
        line.setAttribute("y1", y1);
        line.setAttribute("x2", x2);
        line.setAttribute("y2", y2);
        svg.appendChild(line);
      }
    } else {
      const path = document.createElementNS(svgNS, "path");
      path.setAttribute("d", "M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z");
      svg.appendChild(path);
    }

    themeToggleIcon.replaceChildren(svg);
  }

  function applyTheme(theme) {
    const valid = theme === "dark" ? "dark" : "light";
    state.theme = valid;
    document.documentElement.dataset.theme = valid;
    themeToggleBtn.setAttribute("aria-pressed", valid === "dark" ? "true" : "false");
    themeToggleLabel.textContent = valid === "dark" ? "Light mode" : "Dark mode";
    renderThemeIcon(valid);
  }

  function toggleTheme() {
    const nextTheme = state.theme === "dark" ? "light" : "dark";
    applyTheme(nextTheme);
    fetch("/api/settings", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ theme: nextTheme }),
    }).catch(() => {});
  }

  function allSupportedExtensions() {
    const seen = new Set();
    for (const grp of SOURCE_GROUPS) {
      for (const ext of grp.extensions || []) {
        seen.add(ext.toLowerCase());
      }
    }
    return Array.from(seen);
  }

  function detectSourceGroup(ext) {
    const lower = (ext || "").toLowerCase();
    if (!lower) return null;
    return SOURCE_GROUPS.find((grp) => (grp.extensions || []).includes(lower)) || null;
  }

  function getExt(name) {
    const idx = name.lastIndexOf(".");
    return idx >= 0 ? name.slice(idx).toLowerCase() : "";
  }

  function normalizeExt(ext) {
    const lower = (ext || "").toLowerCase();
    if (lower === ".jpeg") return ".jpg";
    if (lower === ".tif") return ".tiff";
    return lower;
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function shortGroupTitle(label) {
    const idx = label.indexOf(" (");
    return idx > 0 ? label.slice(0, idx) : label;
  }

  function showInputError(msg) {
    if (!msg) {
      inputError.textContent = "";
      inputError.classList.add("hidden");
      return;
    }
    inputError.textContent = msg;
    inputError.classList.remove("hidden");
  }

  function setOutputIdle() {
    outputBox.className = "output-box";
    outputBox.replaceChildren();
    const p = document.createElement("p");
    p.className = "output-placeholder";
    p.textContent = "Your converted file will appear here ready to download.";
    outputBox.appendChild(p);
  }

  function setOutputError(msg) {
    outputBox.className = "output-box error";
    outputBox.replaceChildren();
    const box = document.createElement("div");
    box.className = "alert-error";
    box.textContent = msg || "Conversion failed.";
    outputBox.appendChild(box);
  }

  function setOutputSuccess(data) {
    outputBox.className = "output-box success";
    outputBox.replaceChildren();

    const header = document.createElement("div");
    const title = document.createElement("p");
    title.className = "output-summary";
    title.textContent = data.is_multi
      ? `Ready: ${data.files.length} files generated`
      : "Ready to download";
    const sub = document.createElement("p");
    sub.className = "output-sub";
    const totalBytes = data.files.reduce((acc, f) => acc + (f.size || 0), 0);
    sub.textContent = `${data.target_ext.toUpperCase().replace(".", "")} · ${formatBytes(totalBytes)} · ${data.elapsed_sec}s`;
    header.appendChild(title);
    header.appendChild(sub);
    outputBox.appendChild(header);

    if (data.is_multi && data.zip_url) {
      const zipLink = document.createElement("a");
      zipLink.className = "btn-download";
      zipLink.href = data.zip_url;
      zipLink.setAttribute("download", data.zip_name || "converted_files.zip");
      zipLink.textContent = `Download All (${data.zip_name || "archive.zip"})`;
      outputBox.appendChild(zipLink);

      const list = document.createElement("ul");
      list.className = "file-list";
      for (const f of data.files) {
        const li = document.createElement("li");
        li.className = "file-list-item";
        const nameSpan = document.createElement("span");
        nameSpan.className = "file-list-name";
        nameSpan.textContent = `${f.name} (${formatBytes(f.size || 0)})`;
        const dl = document.createElement("a");
        dl.className = "file-list-link";
        dl.href = f.download_url;
        dl.setAttribute("download", f.name);
        dl.textContent = "Download";
        li.appendChild(nameSpan);
        li.appendChild(dl);
        list.appendChild(li);
      }
      outputBox.appendChild(list);
    } else if (data.files && data.files.length === 1) {
      const f = data.files[0];
      const dl = document.createElement("a");
      dl.className = "btn-download";
      dl.href = f.download_url;
      dl.setAttribute("download", f.name);
      dl.textContent = `Download ${f.name}`;
      outputBox.appendChild(dl);
    }

    const resetBtn = document.createElement("button");
    resetBtn.type = "button";
    resetBtn.className = "btn-secondary";
    resetBtn.textContent = "Convert Another";
    resetBtn.addEventListener("click", () => {
      clearSelectedFile();
      setOutputIdle();
    });
    outputBox.appendChild(resetBtn);
  }

  function renderSourceButtons() {
    sourceGrid.replaceChildren();
    for (const grp of SOURCE_GROUPS) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "choice-btn";
      btn.dataset.groupKey = grp.key;
      if (state.sourceGroup && state.sourceGroup.key === grp.key) {
        btn.classList.add("active");
      }
      btn.disabled = state.converting;

      const title = document.createElement("span");
      title.className = "choice-title";
      title.textContent = shortGroupTitle(grp.label);

      const sub = document.createElement("span");
      sub.className = "choice-sub";
      sub.textContent = grp.extensions.join(", ");

      btn.appendChild(title);
      btn.appendChild(sub);
      btn.addEventListener("click", () => selectSourceGroup(grp));
      sourceGrid.appendChild(btn);
    }
  }

  function renderTargetButtons() {
    targetGrid.replaceChildren();
    const srcNorm = state.file ? normalizeExt(getExt(state.file.name)) : "";
    const singleGroupExt =
      state.sourceGroup && state.sourceGroup.extensions.length === 1
        ? normalizeExt(state.sourceGroup.extensions[0])
        : "";

    for (const fmt of TARGET_FORMATS) {
      const sameAsSource =
        (srcNorm && fmt.ext === srcNorm) ||
        (!srcNorm && singleGroupExt && fmt.ext === singleGroupExt);

      if (sameAsSource && state.targetExt === fmt.ext) {
        state.targetExt = null;
      }

      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "choice-btn target-btn";
      btn.disabled = state.converting || sameAsSource;
      if (state.targetExt === fmt.ext) {
        btn.classList.add("active");
      }

      const title = document.createElement("span");
      title.className = "choice-title";
      title.textContent = fmt.ext.slice(1).toUpperCase();

      const sub = document.createElement("span");
      sub.className = "choice-sub";
      sub.textContent = fmt.ext;

      btn.appendChild(title);
      btn.appendChild(sub);
      btn.addEventListener("click", () => {
        state.targetExt = fmt.ext;
        updateUI();
      });
      targetGrid.appendChild(btn);
    }
  }

  function selectSourceGroup(grp) {
    if (state.converting) return;
    state.sourceGroup = grp;
    showInputError("");

    if (state.file) {
      const ext = getExt(state.file.name);
      if (!grp.extensions.includes(ext)) {
        state.file = null;
        fileInput.value = "";
      }
    }
    setOutputIdle();
    updateUI();
  }

  function toggleManualMode() {
    if (state.converting) return;
    state.manualMode = !state.manualMode;
    showInputError("");

    if (!state.manualMode) {
      state.sourceGroup = state.file ? detectSourceGroup(getExt(state.file.name)) : null;
    }
    updateUI();
  }

  function clearSelectedFile() {
    state.file = null;
    fileInput.value = "";
    if (!state.manualMode) {
      state.sourceGroup = null;
    }
    showInputError("");
    updateUI();
  }

  function handleFileSelection(file) {
    if (!file) return;
    const ext = getExt(file.name);

    if (state.manualMode && state.sourceGroup) {
      if (!state.sourceGroup.extensions.includes(ext)) {
        showInputError(
          `'${file.name}' (${ext || "no extension"}) does not match ${state.sourceGroup.label}. Expected: ${state.sourceGroup.extensions.join(", ")}`
        );
        fileInput.value = "";
        return;
      }
      state.file = file;
    } else {
      const detected = detectSourceGroup(ext);
      if (!detected) {
        showInputError(
          `Unsupported file '${file.name}' (${ext || "no extension"}). Supported types: ${allSupportedExtensions().join(", ")}`
        );
        fileInput.value = "";
        return;
      }
      state.sourceGroup = detected;
      state.file = file;
    }

    showInputError("");
    setOutputIdle();
    updateUI();
  }

  function updateManualPanel() {
    manualToggleBtn.classList.toggle("active", state.manualMode);
    manualToggleBtn.setAttribute("aria-expanded", state.manualMode ? "true" : "false");
    manualToggleBtn.textContent = state.manualMode
      ? "Back to auto-detect"
      : "Select file type manually";
    manualToggleBtn.disabled = state.converting;
    manualTypePanel.classList.toggle("hidden", !state.manualMode);
  }

  function updateEngineBoxes() {
    const isPdfSource =
      state.sourceGroup && state.sourceGroup.extensions.includes(".pdf");
    const isImageSource =
      state.sourceGroup && state.sourceGroup.extensions.includes(".png");
    const isDocxTarget = state.targetExt === ".docx";

    pdfEngineBox.classList.toggle("hidden", !(isPdfSource && isDocxTarget));
    imageEngineBox.classList.toggle("hidden", !(isImageSource && isDocxTarget));

    pdfEngineBox.querySelectorAll("[data-pdf-mode]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.pdfMode === state.pdfMode);
      btn.disabled = state.converting;
    });
    imageEngineBox.querySelectorAll("[data-image-mode]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.imageMode === state.imageDocxMode);
      btn.disabled = state.converting;
    });
  }

  function updateConvertButton() {
    const ready = Boolean(state.sourceGroup && state.file && state.targetExt);
    convertBtn.disabled = !ready || state.converting;
    convertBtn.replaceChildren();
    if (state.converting) {
      const spinner = document.createElement("span");
      spinner.className = "spinner";
      const label = document.createElement("span");
      label.textContent = "Converting locally...";
      convertBtn.appendChild(spinner);
      convertBtn.appendChild(label);
    } else {
      const label = document.createElement("span");
      label.textContent = state.targetExt
        ? `Convert to ${state.targetExt.slice(1).toUpperCase()}`
        : "Convert File";
      convertBtn.appendChild(label);
    }
  }

  function updateDropzone() {
    const hasFile = Boolean(state.file);

    dropzone.classList.toggle("hidden", hasFile);
    fileCard.classList.toggle("hidden", !hasFile);

    dropzone.classList.remove("locked");
    dropzone.classList.add("ready");
    dropzone.setAttribute("aria-disabled", state.converting ? "true" : "false");
    selectFileBtn.disabled = state.converting;
    fileInput.disabled = state.converting;

    if (state.manualMode && state.sourceGroup) {
      fileInput.accept = state.sourceGroup.extensions.join(",");
      dropTitle.textContent = `Drop your ${shortGroupTitle(state.sourceGroup.label)} file here`;
      dropSub.textContent = `Accepted: ${state.sourceGroup.extensions.join(", ")}`;
    } else {
      fileInput.accept = allSupportedExtensions().join(",");
      dropTitle.textContent = "Drop a file here";
      dropSub.textContent = "Auto-detects Word, Excel, PowerPoint, PDF, or Image";
    }

    if (hasFile) {
      const ext = getExt(state.file.name).replace(".", "").toUpperCase() || "FILE";
      fileExtBadge.textContent = ext;
      fileNameEl.textContent = state.file.name;
      fileNameEl.title = state.file.name;
      fileSizeEl.textContent = formatBytes(state.file.size);
      if (state.sourceGroup) {
        const prefix = state.manualMode ? "Selected" : "Auto-detected";
        fileDetectedPill.textContent = `${prefix}: ${shortGroupTitle(state.sourceGroup.label)}`;
        fileDetectedPill.classList.remove("hidden");
      } else {
        fileDetectedPill.classList.add("hidden");
      }
      removeFileBtn.disabled = state.converting;
    }
  }

  function updateUI() {
    renderSourceButtons();
    renderTargetButtons();
    updateManualPanel();
    updateDropzone();
    updateEngineBoxes();
    updateConvertButton();
  }

  async function runConversion() {
    if (!state.sourceGroup || !state.file || !state.targetExt || state.converting) {
      return;
    }
    state.converting = true;
    showInputError("");
    setOutputIdle();
    updateUI();

    const formData = new FormData();
    formData.append("file", state.file);
    formData.append("source_group", state.sourceGroup.key);
    formData.append("target_ext", state.targetExt);
    formData.append("pdf_mode", state.pdfMode);
    formData.append("image_docx_mode", state.imageDocxMode);

    try {
      const response = await fetch("/api/convert", {
        method: "POST",
        body: formData,
      });
      const payload = await response.json().catch(() => ({
        ok: false,
        error: `Unexpected server response (HTTP ${response.status}).`,
      }));
      if (!response.ok || !payload.ok) {
        setOutputError(payload.error || "Conversion failed.");
      } else {
        setOutputSuccess(payload);
      }
    } catch (err) {
      setOutputError(`Could not reach local server: ${err.message || err}`);
    } finally {
      state.converting = false;
      updateUI();
    }
  }

  selectFileBtn.addEventListener("click", (evt) => {
    evt.stopPropagation();
    if (!state.converting) {
      fileInput.click();
    }
  });

  dropzone.addEventListener("click", () => {
    if (!state.converting) {
      fileInput.click();
    }
  });

  dropzone.addEventListener("keydown", (evt) => {
    if ((evt.key === "Enter" || evt.key === " ") && !state.converting) {
      evt.preventDefault();
      fileInput.click();
    }
  });

  ["dragenter", "dragover"].forEach((evtName) => {
    dropzone.addEventListener(evtName, (evt) => {
      evt.preventDefault();
      if (!state.converting) {
        dropzone.classList.add("dragover");
      }
    });
  });

  ["dragleave", "drop"].forEach((evtName) => {
    dropzone.addEventListener(evtName, (evt) => {
      evt.preventDefault();
      dropzone.classList.remove("dragover");
    });
  });

  dropzone.addEventListener("drop", (evt) => {
    if (state.converting) return;
    const files = evt.dataTransfer && evt.dataTransfer.files;
    if (files && files.length > 0) {
      handleFileSelection(files[0]);
    }
  });

  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files.length > 0) {
      handleFileSelection(fileInput.files[0]);
    }
  });

  manualToggleBtn.addEventListener("click", toggleManualMode);

  removeFileBtn.addEventListener("click", () => {
    if (!state.converting) {
      clearSelectedFile();
    }
  });

  pdfEngineBox.querySelectorAll("[data-pdf-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.pdfMode = btn.dataset.pdfMode;
      updateEngineBoxes();
    });
  });

  imageEngineBox.querySelectorAll("[data-image-mode]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.imageDocxMode = btn.dataset.imageMode;
      updateEngineBoxes();
    });
  });

  convertBtn.addEventListener("click", runConversion);

  const tabId =
    window.crypto && typeof window.crypto.randomUUID === "function"
      ? window.crypto.randomUUID()
      : `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
  let isShuttingDown = false;
  let leaveSent = false;
  let heartbeatTimer = null;

  function sendPing() {
    if (isShuttingDown) return;
    fetch("/api/client/ping", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ tab_id: tabId }),
      keepalive: true,
    }).catch(() => {});
  }

  function startHeartbeat() {
    if (heartbeatTimer !== null) {
      window.clearInterval(heartbeatTimer);
    }
    sendPing();
    heartbeatTimer = window.setInterval(sendPing, 2000);
  }

  function sendLeave() {
    if (isShuttingDown || leaveSent) return;
    leaveSent = true;
    if (heartbeatTimer !== null) {
      window.clearInterval(heartbeatTimer);
      heartbeatTimer = null;
    }

    const payload = JSON.stringify({ tab_id: tabId, theme: state.theme });
    const sent =
      navigator.sendBeacon &&
      navigator.sendBeacon(
        "/api/client/leave",
        new Blob([payload], { type: "application/json" })
      );

    if (!sent) {
      fetch("/api/client/leave", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: payload,
        keepalive: true,
      }).catch(() => {});
    }
  }

  window.addEventListener("pagehide", sendLeave);
  window.addEventListener("beforeunload", sendLeave);
  window.addEventListener("pageshow", (evt) => {
    if (evt.persisted && !isShuttingDown) {
      leaveSent = false;
      startHeartbeat();
    }
  });
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible" && !isShuttingDown) {
      sendPing();
    }
  });

  async function closeSite() {
    isShuttingDown = true;
    if (heartbeatTimer !== null) {
      window.clearInterval(heartbeatTimer);
      heartbeatTimer = null;
    }
    closeSiteBtn.disabled = true;
    closeSiteBtn.textContent = "Closing...";
    try {
      await fetch("/api/shutdown", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ theme: state.theme }),
      });
    } catch (_err) {
      // Connection may close as the local server exits cleanly.
    }

    const main = document.querySelector("main.container");
    if (main) {
      main.replaceChildren();
      const card = document.createElement("div");
      card.className = "shutdown-screen";
      const heading = document.createElement("h2");
      heading.textContent = "Server stopped";
      const desc = document.createElement("p");
      desc.textContent = "The local converter has shut down cleanly. You can close this tab now.";
      card.appendChild(heading);
      card.appendChild(desc);
      main.appendChild(card);
    }
    closeSiteBtn.textContent = "Closed";

    try {
      window.close();
    } catch (_err) {
      // Browsers may block closing tabs not opened by script.
    }
  }

  themeToggleBtn.addEventListener("click", toggleTheme);
  closeSiteBtn.addEventListener("click", closeSite);

  applyTheme(state.theme);
  updateUI();
  startHeartbeat();
})();
