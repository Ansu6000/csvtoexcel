(() => {
  "use strict";

  const state = {
    mode: "worker", // "worker" (Vercel / browser) | "server" (local path via app.py)
    jobId: null,
    filename: "",
    profile: null,
    worker: null,
    downloadUrl: null,
    eventSource: null,
    animTarget: { rows: 0, speed: 0, pct: 0, elapsed: 0 },
    animCurrent: { rows: 0, speed: 0, pct: 0 },
    rafId: null,
  };

  // Elements
  const stageUpload = document.getElementById("stageUpload");
  const stageConfigure = document.getElementById("stageConfigure");
  const stageConverting = document.getElementById("stageConverting");
  const stageComplete = document.getElementById("stageComplete");

  const dropzone = document.getElementById("dropzone");
  const fileInput = document.getElementById("fileInput");
  const browseBtn = document.getElementById("browseBtn");
  const uploadProgressWrap = document.getElementById("uploadProgressWrap");
  const uploadProgressBar = document.getElementById("uploadProgressBar");
  const uploadStatusText = document.getElementById("uploadStatusText");
  const uploadPercentText = document.getElementById("uploadPercentText");

  const localPathCard = document.getElementById("localPathCard");
  const toggleLocalPathBtn = document.getElementById("toggleLocalPathBtn");
  const localPathFormWrap = document.getElementById("localPathFormWrap");
  const localPathInput = document.getElementById("localPathInput");
  const openLocalBtn = document.getElementById("openLocalBtn");

  const fileNameLabel = document.getElementById("fileNameLabel");
  const fileMetaLabel = document.getElementById("fileMetaLabel");
  const preRows = document.getElementById("preRows");
  const preCols = document.getElementById("preCols");
  const preSize = document.getElementById("preSize");
  const preFormat = document.getElementById("preFormat");
  const autoRepairNote = document.getElementById("autoRepairNote");
  const changeFileBtn = document.getElementById("changeFileBtn");
  const startConvertBtn = document.getElementById("startConvertBtn");

  const previewThead = document.getElementById("previewThead");
  const previewTbody = document.getElementById("previewTbody");

  const streamPulseBar = document.getElementById("streamPulseBar");
  const convertingFileLabel = document.getElementById("convertingFileLabel");
  const centerPercent = document.getElementById("centerPercent");
  const convertProgressBar = document.getElementById("convertProgressBar");
  const liveRows = document.getElementById("liveRows");
  const liveSpeed = document.getElementById("liveSpeed");
  const liveElapsed = document.getElementById("liveElapsed");

  const precisionCheckSvg = document.getElementById("precisionCheckSvg");
  const completeSummaryLine = document.getElementById("completeSummaryLine");
  const finalRows = document.getElementById("finalRows");
  const finalCols = document.getElementById("finalCols");
  const finalCells = document.getElementById("finalCells");
  const finalSize = document.getElementById("finalSize");
  const finalTime = document.getElementById("finalTime");
  const finalSheets = document.getElementById("finalSheets");
  const verifyThead = document.getElementById("verifyThead");
  const verifyTbody = document.getElementById("verifyTbody");
  const downloadBtn = document.getElementById("downloadBtn");
  const convertAnotherBtn = document.getElementById("convertAnotherBtn");

  const toastEl = document.getElementById("toast");

  // Reveal local-path mode only when served by the local Python server (never on static Vercel)
  if (document.querySelector('meta[name="puresheet-local"]') && localPathCard) {
    localPathCard.classList.remove("hidden");
  }

  function ensureWorker() {
    if (state.worker) return state.worker;
    const worker = new Worker("worker.js");
    worker.onmessage = (evt) => {
      const msg = evt.data;
      if (msg.type === "inspected") {
        uploadProgressWrap.classList.add("hidden");
        hydratePreviewStage(msg);
      } else if (msg.type === "progress") {
        const s = msg.stats || {};
        state.animTarget.rows = s.total_rows || 0;
        state.animTarget.speed = s.rows_per_second || 0;
        state.animTarget.pct = msg.progress || 0;
        state.animTarget.elapsed = s.elapsed_seconds || 0;
      } else if (msg.type === "complete") {
        const s = msg.stats || {};
        state.animTarget.rows = s.total_rows || 0;
        state.animTarget.pct = 1.0;
        state.animTarget.elapsed = s.elapsed_seconds || 0;
        if (state.downloadUrl) URL.revokeObjectURL(state.downloadUrl);
        state.downloadUrl = URL.createObjectURL(msg.blob);
        setTimeout(() => {
          stopTelemetryLoop();
          showCompletionStage(s, state.downloadUrl, msg.previewRows);
        }, 260);
      } else if (msg.type === "error") {
        uploadProgressWrap.classList.add("hidden");
        stopTelemetryLoop();
        showToast(msg.error || "Conversion failed.", true);
        if (stageConverting && !stageConverting.classList.contains("hidden")) {
          switchStage(stageConfigure);
        }
      }
    };
    worker.onerror = (err) => {
      uploadProgressWrap.classList.add("hidden");
      stopTelemetryLoop();
      showToast(err.message || "Worker error.", true);
    };
    state.worker = worker;
    return worker;
  }

  // ---------------- Utilities ----------------

  function showToast(msg, isError = false) {
    toastEl.textContent = msg;
    toastEl.classList.toggle("error", isError);
    toastEl.classList.remove("hidden");
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => toastEl.classList.add("hidden"), 4000);
  }

  function formatBytes(bytes) {
    if (!bytes || bytes < 1024) return `${bytes || 0} B`;
    const units = ["KB", "MB", "GB"];
    let val = bytes / 1024;
    let u = 0;
    while (val >= 1024 && u < units.length - 1) {
      val /= 1024;
      u += 1;
    }
    return `${val.toFixed(val >= 100 ? 0 : 1)} ${units[u]}`;
  }

  function formatNum(n) {
    return Math.round(n || 0).toLocaleString("en-US");
  }

  function outputFilename(csvName) {
    const stem = (csvName || "export").replace(/\.[^.]+$/, "") || "export";
    return `${stem}_lossless.xlsx`;
  }

  function switchStage(targetStage) {
    [stageUpload, stageConfigure, stageConverting, stageComplete].forEach((panel) => {
      if (panel === targetStage) {
        panel.classList.remove("hidden");
        panel.style.animation = "none";
        void panel.offsetWidth;
        panel.style.animation = "";
      } else {
        panel.classList.add("hidden");
      }
    });
  }

  // ---------------- File Intake ----------------

  function inspectSelectedFile(file) {
    if (!file) return;
    state.mode = "worker";
    state.jobId = null;
    uploadProgressWrap.classList.remove("hidden");
    uploadProgressBar.style.width = "100%";
    uploadPercentText.textContent = "";
    uploadStatusText.textContent = `Inspecting ${file.name} (${formatBytes(file.size)})…`;

    const worker = ensureWorker();
    worker.postMessage({ type: "inspect", file });
  }

  async function openLocalPath() {
    const p = localPathInput.value.trim();
    if (!p) {
      showToast("Enter a file path first.", true);
      return;
    }
    openLocalBtn.disabled = true;
    openLocalBtn.textContent = "Opening…";
    try {
      const res = await fetch("/api/open-local", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ path: p }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Unable to open file.");
      state.mode = "server";
      hydratePreviewStage(data);
    } catch (err) {
      showToast(err.message, true);
    } finally {
      openLocalBtn.disabled = false;
      openLocalBtn.textContent = "Open";
    }
  }

  // ---------------- Preview Stage ----------------

  function hydratePreviewStage(data) {
    state.jobId = data.job_id || null;
    state.filename = data.filename;
    state.profile = data.profile;

    const p = data.profile;
    const totalDataRows = p.data_rows ?? Math.max(0, (p.estimated_rows || 0) - 1);
    const dialect = p.mysql_escapes ? "MySQL escapes" : p.delimiter_label;

    fileNameLabel.textContent = data.filename;
    fileMetaLabel.textContent = `Pre-conversion file analysis complete · ${p.encoding_label}`;
    preRows.textContent = formatNum(totalDataRows);
    preCols.textContent = formatNum(p.sample_columns || 0);
    preSize.textContent = formatBytes(p.file_size_bytes);
    preFormat.textContent = `${p.encoding_label} · ${dialect}`;
    autoRepairNote.classList.toggle("hidden", !p.mojibake_detected);

    renderPreviewTable(data.preview);
    switchStage(stageConfigure);
  }

  function renderRowsIntoTable(rows, theadEl, tbodyEl) {
    theadEl.innerHTML = "";
    tbodyEl.innerHTML = "";

    if (!rows || !rows.length) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.textContent = "No rows found in file.";
      tr.appendChild(td);
      tbodyEl.appendChild(tr);
      return;
    }

    const colCount = Math.max(...rows.map((r) => r.length));

    const headTr = document.createElement("tr");
    const numTh = document.createElement("th");
    numTh.textContent = "#";
    headTr.appendChild(numTh);

    const headerCells = rows[0];
    for (let c = 0; c < colCount; c++) {
      const th = document.createElement("th");
      th.textContent = headerCells[c] || `Column ${c + 1}`;
      headTr.appendChild(th);
    }
    theadEl.appendChild(headTr);

    for (let r = 1; r < rows.length; r++) {
      const tr = document.createElement("tr");
      const rowNumTd = document.createElement("td");
      rowNumTd.textContent = String(r);
      rowNumTd.style.color = "#94a3b8";
      tr.appendChild(rowNumTd);

      const row = rows[r];
      for (let c = 0; c < colCount; c++) {
        const td = document.createElement("td");
        const val = row[c] ?? "";
        if (val === "") {
          const emptySpan = document.createElement("span");
          emptySpan.className = "cell-empty";
          emptySpan.textContent = "—";
          td.appendChild(emptySpan);
        } else {
          td.textContent = val;
        }
        tr.appendChild(td);
      }
      tbodyEl.appendChild(tr);
    }
  }

  function renderPreviewTable(preview) {
    renderRowsIntoTable(preview.rows || [], previewThead, previewTbody);
  }

  // ---------------- Conversion & Animations ----------------

  function resetConvertingVisuals() {
    state.animTarget = { rows: 0, speed: 0, pct: 0, elapsed: 0 };
    state.animCurrent = { rows: 0, speed: 0, pct: 0 };
    streamPulseBar.style.width = "0%";
    convertProgressBar.style.width = "0%";
    centerPercent.textContent = "0%";
    liveRows.textContent = "0";
    liveSpeed.textContent = "0 /s";
    liveElapsed.textContent = "0.0s";
    convertingFileLabel.textContent = `${state.filename} — preserving every character verbatim`;
  }

  function startTelemetryLoop() {
    if (state.rafId) cancelAnimationFrame(state.rafId);

    const tick = () => {
      const lerp = 0.24;
      state.animCurrent.rows += (state.animTarget.rows - state.animCurrent.rows) * lerp;
      state.animCurrent.speed += (state.animTarget.speed - state.animCurrent.speed) * lerp;
      state.animCurrent.pct += (state.animTarget.pct - state.animCurrent.pct) * lerp;

      const pctClamped = Math.min(100, Math.max(0, state.animCurrent.pct * 100));
      streamPulseBar.style.width = `${pctClamped.toFixed(1)}%`;
      convertProgressBar.style.width = `${pctClamped.toFixed(1)}%`;
      centerPercent.textContent = `${Math.round(pctClamped)}%`;

      liveRows.textContent = formatNum(state.animCurrent.rows);
      liveSpeed.textContent = `${formatNum(state.animCurrent.speed)} /s`;
      liveElapsed.textContent = `${(state.animTarget.elapsed || 0).toFixed(1)}s`;

      state.rafId = requestAnimationFrame(tick);
    };

    state.rafId = requestAnimationFrame(tick);
  }

  function stopTelemetryLoop() {
    if (state.rafId) {
      cancelAnimationFrame(state.rafId);
      state.rafId = null;
    }
  }

  async function startConversion() {
    switchStage(stageConverting);
    resetConvertingVisuals();
    startTelemetryLoop();

    if (state.mode === "worker") {
      ensureWorker().postMessage({ type: "convert" });
      return;
    }

    // Server mode (when opened via local file path on localhost)
    if (!state.jobId) return;
    if (state.eventSource) {
      state.eventSource.close();
      state.eventSource = null;
    }

    try {
      const res = await fetch("/api/convert", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          job_id: state.jobId,
          options: {
            value_mode: "verbatim",
            has_header: true,
            freeze_header: true,
            auto_filter: true,
            null_as_empty: true,
          },
        }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Conversion failed to start.");

      const es = new EventSource(`/api/progress?job_id=${encodeURIComponent(state.jobId)}`);
      state.eventSource = es;

      es.addEventListener("progress", (evt) => {
        const snap = JSON.parse(evt.data);
        const s = snap.stats || {};
        state.animTarget.rows = s.total_rows || 0;
        state.animTarget.speed = s.rows_per_second || 0;
        state.animTarget.pct = snap.progress || 0;
        state.animTarget.elapsed = s.elapsed_seconds || 0;
      });

      es.addEventListener("complete", (evt) => {
        es.close();
        state.eventSource = null;
        const snap = JSON.parse(evt.data);
        const s = snap.stats || {};
        state.animTarget.rows = s.total_rows || 0;
        state.animTarget.pct = 1.0;
        state.animTarget.elapsed = s.elapsed_seconds || 0;

        setTimeout(() => {
          stopTelemetryLoop();
          showCompletionStage(s, `/api/download?job_id=${encodeURIComponent(state.jobId)}`, s.preview_rows);
        }, 260);
      });

      es.addEventListener("error", (evt) => {
        es.close();
        state.eventSource = null;
        stopTelemetryLoop();
        let msg = "Conversion encountered an error.";
        try {
          if (evt.data) msg = JSON.parse(evt.data).error || msg;
        } catch (_) {}
        showToast(msg, true);
        switchStage(stageConfigure);
      });
    } catch (err) {
      stopTelemetryLoop();
      showToast(err.message, true);
      switchStage(stageConfigure);
    }
  }

  function showCompletionStage(stats, href, outputPreviewRows) {
    switchStage(stageComplete);

    precisionCheckSvg.classList.remove("animate");
    void precisionCheckSvg.offsetWidth;
    precisionCheckSvg.classList.add("animate");

    const splitNote =
      stats.sheets_created > 1
        ? ` Split cleanly across ${stats.sheets_created} worksheets.`
        : "";
    completeSummaryLine.textContent = `${state.filename} converted verbatim at ${formatNum(stats.rows_per_second)} rows/s.${splitNote}`;

    finalRows.textContent = formatNum(stats.data_rows);
    finalCols.textContent = formatNum(stats.columns || state.profile?.sample_columns || 0);
    finalCells.textContent = formatNum(stats.cells_written || 0);
    finalSize.textContent = formatBytes(stats.output_size_bytes);
    finalTime.textContent = `${stats.elapsed_seconds}s`;
    finalSheets.textContent = String(stats.sheets_created || 1);

    renderRowsIntoTable(outputPreviewRows || [], verifyThead, verifyTbody);

    downloadBtn.href = href;
    downloadBtn.download = outputFilename(state.filename);
  }

  // ---------------- Event Wiring ----------------

  browseBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    fileInput.click();
  });

  dropzone.addEventListener("click", () => fileInput.click());
  dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });

  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files[0]) {
      inspectSelectedFile(fileInput.files[0]);
      fileInput.value = "";
    }
  });

  ["dragenter", "dragover"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.add("dragover");
    });
  });

  ["dragleave", "drop"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.remove("dragover");
    });
  });

  dropzone.addEventListener("drop", (e) => {
    const files = e.dataTransfer?.files;
    if (files && files[0]) {
      inspectSelectedFile(files[0]);
    }
  });

  toggleLocalPathBtn.addEventListener("click", () => {
    toggleLocalPathBtn.classList.toggle("open");
    localPathFormWrap.classList.toggle("hidden");
  });

  openLocalBtn.addEventListener("click", openLocalPath);
  localPathInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") openLocalPath();
  });

  function clearSession() {
    if (state.downloadUrl) {
      URL.revokeObjectURL(state.downloadUrl);
      state.downloadUrl = null;
    }
    if (state.mode === "server" && state.jobId) {
      fetch("/api/clear", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ job_id: state.jobId }),
      }).catch(() => {});
    }
    state.jobId = null;
    switchStage(stageUpload);
  }

  changeFileBtn.addEventListener("click", clearSession);
  convertAnotherBtn.addEventListener("click", clearSession);

  startConvertBtn.addEventListener("click", startConversion);
})();
