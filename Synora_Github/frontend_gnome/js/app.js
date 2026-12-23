(() => {
  const $ = (id) => document.getElementById(id);
  const value = (id, fallback) => {
    const element = $(id);
    return element ? element.value : fallback;
  };
  const listen = (id, event, handler) => {
    const element = $(id);
    if (element) element.addEventListener(event, handler);
  };
  let bridge = null;
  let imported = null;
  let startedAt = 0;
  let timer = null;
  let saveNotificationTimer = null;
  // Single run state: idle, processing, finished, stopped, or error.
  let runStatus = "idle";
  let isRunFinished = false;
  let previewAvailable = false;

  const show = (id, visible) => {
    const element = $(id);
    if (element) element.classList.toggle("hidden", !visible);
  };
  const formatTime = (seconds) => {
    const s = Math.max(0, Math.round(seconds));
    return `${String(Math.floor(s / 60)).padStart(2, "0")}:${String(s % 60).padStart(2, "0")}`;
  };

  function setStatus(text, active = false) {
    $("status-chip").textContent = text;
    $("status-chip").classList.toggle("active", active);
  }

  function setView(view) {
    const appView = $("app-view");
    const guideView = $("guide-view");
    const previewView = $("preview-view");
    const appNav = $("nav-app");
    const guideNav = $("nav-guide");
    const previewNav = $("nav-preview");
    const main = $("main-content");
    const showGuide = view === "guide";
    const showPreview = view === "preview";
    if (appView) appView.classList.toggle("hidden", showGuide || showPreview);
    if (guideView) guideView.classList.toggle("hidden", !showGuide);
    if (previewView) previewView.classList.toggle("hidden", !showPreview);
    if (main) main.classList.toggle("preview-main", showPreview);
    if (appNav) {
      appNav.setAttribute(
        "aria-current",
        !showGuide && !showPreview ? "page" : "false"
      );
      appNav.classList.toggle("active", !showGuide && !showPreview);
    }
    if (previewNav) {
      previewNav.setAttribute(
        "aria-current",
        showPreview ? "page" : "false"
      );
      previewNav.classList.toggle("active", showPreview);
    }
    if (guideNav) {
      guideNav.setAttribute("aria-current", showGuide ? "page" : "false");
      guideNav.classList.toggle("active", showGuide);
    }
    if (showGuide) {
      $("guide-title").focus({ preventScroll: true });
    }
  }

  function setRunStatus(status) {
    runStatus = status;
    isRunFinished = status === "finished";
    const download = $("save-output");
    if (download) {
      download.disabled = !isRunFinished;
      download.setAttribute("aria-disabled", String(!isRunFinished));
      download.title = isRunFinished
        ? "Choose a name and location"
        : "Locked";
      download.setAttribute(
        "aria-label",
        isRunFinished
          ? "Download the enriched Excel file"
          : "Download locked"
      );
      const label = download.querySelector("span");
      if (label) {
        label.textContent = isRunFinished
          ? "⬇ Download"
          : "🔒 Download";
      }
      const note = $("download-note");
      if (note) {
        note.textContent = isRunFinished
          ? "Choose a name and location"
          : "Available after processing";
      }
    }
  }

  function updateTimer() {
    if (!startedAt) return;
    const elapsed = (Date.now() - startedAt) / 1000;
    $("elapsed").textContent = formatTime(elapsed);
  }

  function updateImport(data) {
    imported = data;
    show("dropzone", false);
    show("file-info", true);
    $("file-name").textContent = data.name;
    $("file-meta").textContent = `${data.row_count} row(s) detected`;
    $("recognized").innerHTML = "";
    Object.entries(data.recognized || {}).forEach(([role, header]) => {
      const chip = document.createElement("span");
      chip.textContent = `${role} · ${header}`;
      $("recognized").appendChild(chip);
    });
    const sheet = $("sheet");
    if (sheet) {
      sheet.innerHTML = "";
      (data.sheets || []).forEach((item) => {
        const option = document.createElement("option");
        option.value = item.name;
        option.textContent = item.name;
        sheet.appendChild(option);
      });
      sheet.value = data.sheet;
    }
    $("run").disabled = !data.valid;
    $("run-note").textContent = data.valid
      ? "File ready. Click RUN."
      : data.message;
    setStatus(data.valid ? "File ready" : "Invalid file", data.valid);
  }

  function resetImport() {
    imported = null;
    show("dropzone", true);
    show("file-info", false);
    $("run").disabled = true;
    $("run-note").textContent = "Import a valid file to continue.";
    setStatus("Ready");
    setRunStatus("idle");
    if (bridge) bridge.reset();
  }

  function resetSession() {
    resetImport();
    previewAvailable = false;
    $("nav-preview").disabled = true;
    setView("app");
  }

  function startRun() {
    if (!imported || !bridge) return;
    const options = {
      sheet: value("sheet", imported.sheet),
      characteristics: true,
      images: true,
      download_images: false,
      download_all_images: false,
      threads: 7,
      cache: true,
      force: false
    };
    setRunStatus("processing");
    startedAt = Date.now();
    timer = setInterval(updateTimer, 1000);
    show("progress-card", true);
    show("summary-card", false);
    $("run").disabled = true;
    $("progress-bar").style.width = "0%";
    $("progress-count").textContent = "0 / 0";
    $("current-product").textContent = "Initializing…";
    $("success-count").textContent = "0";
    $("error-count").textContent = "0";
    $("ignored-count").textContent = "0";
    $("remaining").textContent = "Estimating…";
    setStatus("Processing", true);
    bridge.run(options);
  }

  function onProgress(payload) {
    const total = Number(payload.total || 0);
    const done = Number(payload.processed || 0);
    const percent = total ? Math.min(100, done * 100 / total) : 0;
    $("progress-bar").style.width = `${percent}%`;
    $("progress-count").textContent = `${done} / ${total}`;
    $("current-product").textContent = payload.current || "—";
    $("success-count").textContent = String(payload.ok || 0);
    $("error-count").textContent = String(payload.ko || 0);
    $("ignored-count").textContent = String(payload.ignored || 0);
    if (done > 0 && startedAt) {
      const elapsed = (Date.now() - startedAt) / 1000;
      const remaining = Math.max(0, (elapsed / done) * (total - done));
      $("remaining").textContent = `Remaining ~${formatTime(remaining)}`;
    }
  }

  function onCompleted(payload) {
    clearInterval(timer);
    timer = null;
    show("progress-card", false);
    show("summary-card", true);
    const summary = payload.summary || {};
    const stopped = Boolean(summary.stopped);
    $("summary-title").textContent = stopped ? "Processing stopped gracefully" : "Result available";
    $("summary-text").textContent =
      `${summary.lignes || 0} product(s) processed · ${summary.ok || 0} successful · ${summary.ko || 0} error(s).`;
    $("run").disabled = false;
    setRunStatus(stopped ? "stopped" : "finished");
    setStatus(stopped ? "Stopped" : "Complete", false);
    previewAvailable = false;
    $("nav-preview").disabled = true;
    setStatus("Preparing preview", true);
    if (bridge) bridge.loadPreview();
  }

  function formatDuration(seconds) {
    if (seconds === null || seconds === undefined) return "—";
    const value = Number(seconds);
    if (!Number.isFinite(value) || value < 0) return "—";
    if (value < 60) return `${Math.round(value)} s`;
    return `${Math.floor(value / 60)} m ${Math.round(value % 60)} s`;
  }

  function onPreviewReady(payload) {
    previewAvailable = true;
    $("nav-preview").disabled = false;
    const overview = payload.overview || {};
    $("preview-original-name").textContent =
      overview.original_filename || "—";
    $("preview-result-name").textContent =
      overview.result_filename || "—";
    $("preview-processed").textContent = String(overview.processed || 0);
    $("preview-successful").textContent =
      String(overview.successful || 0);
    $("preview-unsuccessful").textContent =
      String(overview.unsuccessful || 0);
    $("preview-duration").textContent =
      formatDuration(overview.duration_seconds);
    setView("preview");
    setStatus("Preview ready");
  }

  function onError(message) {
    clearInterval(timer);
    timer = null;
    show("progress-card", false);
    setStatus("Error", false);
    $("run-note").textContent = message;
    $("run").disabled = false;
    setRunStatus("error");
  }

  function onSaved(path) {
    setStatus("File saved", false);
    const fileName = String(path).split(/[\\/]/).pop() || String(path);
    $("save-notification-name").textContent = fileName;
    show("save-notification", true);
    clearTimeout(saveNotificationTimer);
    saveNotificationTimer = setTimeout(
      () => show("save-notification", false),
      5000
    );
  }

  function connectBridge(channel) {
    bridge = channel.objects.bridge;
    window.synoraBridge = bridge;
    bridge.imported.connect(updateImport);
    bridge.progress.connect(onProgress);
    bridge.completed.connect(onCompleted);
    bridge.error.connect(onError);
    bridge.saved.connect(onSaved);
    bridge.previewReady.connect(onPreviewReady);
    bridge.stopping.connect(() => {
      $("progress-title").textContent = "Stop requested…";
      setStatus("Stop requested", true);
    });
    bridge.ready.connect(() => setStatus("Ready"));
    window.synoraReady = true;
  }

  listen("choose-file", "click", () => bridge && bridge.chooseFile());
  listen("app-icon-button", "click", resetSession);
  listen("developer-linkedin", "click", (event) => {
    event.preventDefault();
    if (bridge) bridge.openExternalUrl(event.currentTarget.href);
  });
  listen("remove-file", "click", resetImport);
  listen("run", "click", startRun);
  listen("stop", "click", () => bridge && bridge.stop());
  listen("save-output", "click", () => {
    if (isRunFinished && bridge) bridge.saveOutput();
  });
  listen("nav-app", "click", () => setView("app"));
  listen("nav-preview", "click", () => {
    if (previewAvailable) setView("preview");
  });
  listen("nav-guide", "click", () => setView("guide"));
  listen("restart", "click", resetImport);
  listen("preview-back", "click", () => setView("app"));
  listen("preview-back-bottom", "click", () => setView("app"));
  listen("preview-export", "click", () => bridge && bridge.saveOutput());
  listen("preview-open-folder", "click", () => bridge && bridge.openExports());

  const drop = $("dropzone");
  ["dragenter", "dragover"].forEach((name) => drop.addEventListener(name, (e) => {
    e.preventDefault();
    drop.classList.add("drag");
  }));
  ["dragleave", "drop"].forEach((name) => drop.addEventListener(name, (e) => {
    e.preventDefault();
    drop.classList.remove("drag");
  }));

  setRunStatus("idle");
  setView("app");
  new QWebChannel(qt.webChannelTransport, connectBridge);
})();
