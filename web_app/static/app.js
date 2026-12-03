(() => {
  const MODE_HINTS = {
    kontracts:
      'Загрузите <strong>1 общий ZIP-архив</strong> (Публикация + контракты/протоколы/ФАС) либо отдельно <strong>.xlsx + .zip / .docx</strong>. Контракты без протокола тоже обработаются с пометкой WARN.',
    zakupki:
      'Загрузите <strong>1 ZIP-архив со всеми закупками</strong> или выберите Word-файлы (.docx) напрямую. Данные из ЕИС загрузятся автоматически.',
    weekly_report:
      'Загрузите <strong>1 актуальный файл «Публикации» (.xlsx)</strong> (или ZIP с ним), сохранённый в Excel для пересчёта формул.',
  };

  let selectedMode = "kontracts";
  let selectedFiles = [];
  let activeJobId = null;
  let pollTimer = null;

  const modeCards = document.querySelectorAll(".mode-card");
  const modeHint = document.getElementById("mode-hint");
  const dropzone = document.getElementById("dropzone");
  const fileInput = document.getElementById("file-input");
  const fileListWrap = document.getElementById("file-list-wrap");
  const fileSummary = document.getElementById("file-summary");
  const fileChips = document.getElementById("file-chips");
  const clearFilesBtn = document.getElementById("clear-files-btn");
  const uploadError = document.getElementById("upload-error");
  const runBtn = document.getElementById("run-btn");

  const resultSection = document.getElementById("result-section");
  const resultStepBadge = document.getElementById("result-step-badge");
  const resultTitle = document.getElementById("result-title");
  const progressText = document.getElementById("progress-text");
  const progressMeta = document.getElementById("progress-meta");
  const cancelBtn = document.getElementById("cancel-btn");
  const progressBar = document.getElementById("progress-bar");
  const resultBanner = document.getElementById("result-banner");
  const resultBannerTitle = document.getElementById("result-banner-title");
  const resultBannerSub = document.getElementById("result-banner-sub");
  const downloadExcelBtn = document.getElementById("download-excel-btn");
  const downloadReportBtn = document.getElementById("download-report-btn");
  const statsRow = document.getElementById("stats-row");
  const statFiles = document.getElementById("stat-files");
  const statWarnings = document.getElementById("stat-warnings");
  const statErrors = document.getElementById("stat-errors");
  const warningsBox = document.getElementById("warnings-box");
  const warningsList = document.getElementById("warnings-list");
  const logDetails = document.getElementById("log-details");
  const logCount = document.getElementById("log-count");
  const logConsole = document.getElementById("log-console");

  const serverStatus = document.getElementById("server-status");
  const historyToggleBtn = document.getElementById("history-toggle-btn");
  const historyCount = document.getElementById("history-count");
  const historyDrawer = document.getElementById("history-drawer");
  const drawerBackdrop = document.getElementById("drawer-backdrop");
  const drawerCloseBtn = document.getElementById("drawer-close-btn");
  const historyList = document.getElementById("history-list");

  function formatSize(bytes) {
    if (bytes < 1024) return `${bytes} Б`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} КБ`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} МБ`;
  }

  function getExt(filename) {
    const idx = filename.lastIndexOf(".");
    return idx >= 0 ? filename.slice(idx + 1).toLowerCase() : "";
  }

  function showUploadError(message) {
    if (!message) {
      uploadError.classList.add("hidden");
      uploadError.textContent = "";
      return;
    }
    uploadError.textContent = message;
    uploadError.classList.remove("hidden");
  }

  function renderFiles() {
    if (!selectedFiles.length) {
      fileListWrap.classList.add("hidden");
      runBtn.disabled = true;
      return;
    }

    fileListWrap.classList.remove("hidden");
    const totalSize = selectedFiles.reduce((acc, file) => acc + file.size, 0);
    fileSummary.textContent = `Выбрано файлов: ${selectedFiles.length} (${formatSize(totalSize)})`;

    fileChips.innerHTML = "";
    selectedFiles.forEach((file, idx) => {
      const ext = getExt(file.name);
      const extClass = ["docx", "xlsx", "xls", "zip"].includes(ext) ? `ext-${ext}` : "ext-other";
      const chip = document.createElement("div");
      chip.className = "file-chip";

      const badge = document.createElement("span");
      badge.className = `ext-badge ${extClass}`;
      badge.textContent = ext || "file";

      const nameSpan = document.createElement("span");
      nameSpan.className = "file-chip-name";
      nameSpan.textContent = file.name;
      nameSpan.title = file.name;

      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "chip-remove";
      removeBtn.title = "Убрать файл";
      removeBtn.textContent = "×";
      removeBtn.addEventListener("click", () => {
        selectedFiles.splice(idx, 1);
        renderFiles();
      });

      chip.append(badge, nameSpan, removeBtn);
      fileChips.appendChild(chip);
    });

    runBtn.disabled = false;
  }

  function addFiles(fileList) {
    showUploadError("");
    const existingKeys = new Set(selectedFiles.map((f) => `${f.name}:${f.size}`));
    for (const file of fileList) {
      if (file.name.startsWith("~$") || file.name.startsWith("._")) continue;
      const key = `${file.name}:${file.size}`;
      if (!existingKeys.has(key)) {
        selectedFiles.push(file);
        existingKeys.add(key);
      }
    }
    renderFiles();
  }

  // Mode cards
  modeCards.forEach((card) => {
    card.addEventListener("click", () => {
      selectedMode = card.dataset.mode;
      modeCards.forEach((c) => c.classList.toggle("active", c === card));
      modeHint.innerHTML = MODE_HINTS[selectedMode] || "";
      showUploadError("");
    });
  });

  // Dropzone events
  dropzone.addEventListener("click", () => fileInput.click());
  dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });
  fileInput.addEventListener("change", () => {
    if (fileInput.files.length) {
      addFiles(fileInput.files);
      fileInput.value = "";
    }
  });

  ["dragenter", "dragover"].forEach((evtName) => {
    dropzone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.add("dragover");
    });
  });
  ["dragleave", "drop"].forEach((evtName) => {
    dropzone.addEventListener(evtName, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.classList.remove("dragover");
    });
  });
  dropzone.addEventListener("drop", (e) => {
    if (e.dataTransfer && e.dataTransfer.files.length) {
      addFiles(e.dataTransfer.files);
    }
  });

  clearFilesBtn.addEventListener("click", () => {
    selectedFiles = [];
    showUploadError("");
    renderFiles();
  });

  function renderLogs(lines) {
    logCount.textContent = `${lines.length} строк`;
    logConsole.innerHTML = "";
    for (const line of lines) {
      const div = document.createElement("div");
      const trimmed = line.trim();
      if (trimmed.startsWith("OK") || trimmed.startsWith("Готовый")) {
        div.className = "log-line-ok";
      } else if (trimmed.startsWith("WARN") || trimmed.startsWith("- WARN:")) {
        div.className = "log-line-warn";
      } else if (trimmed.startsWith("ERR") || trimmed.startsWith("- ERR:")) {
        div.className = "log-line-err";
      } else if (trimmed.startsWith("INFO")) {
        div.className = "log-line-info";
      }
      div.textContent = line;
      logConsole.appendChild(div);
    }
    logConsole.scrollTop = logConsole.scrollHeight;
  }

  function renderJob(job) {
    resultSection.classList.remove("hidden");
    const logs = job.logs || [];
    renderLogs(logs);

    if (job.status === "queued" || job.status === "running" || job.status === "cancelling") {
      resultStepBadge.className = "step-badge";
      resultStepBadge.textContent = "3";
      resultTitle.textContent = `Обработка: ${job.mode_label}`;
      progressBar.className = "progress-bar indeterminate";
      if (job.status === "cancelling") {
        progressText.textContent = "Отмена задачи и откат временных файлов…";
      } else if (job.status === "queued") {
        progressText.textContent =
          job.queue_position > 0
            ? `В очереди (перед вами задач: ${job.queue_position})…`
            : "Задача в очереди…";
      } else {
        progressText.textContent = "Идёт обработка документов и загрузка данных…";
      }
      progressMeta.textContent = logs.length ? `Строк в журнале: ${logs.length}` : "";
      cancelBtn.classList.remove("hidden");
      cancelBtn.disabled = job.status === "cancelling";
      cancelBtn.textContent = job.status === "cancelling" ? "Отменяем…" : "✕ Отменить";
      resultBanner.classList.add("hidden");
      statsRow.classList.add("hidden");
      warningsBox.classList.add("hidden");
      logDetails.open = true;
      return;
    }

    // Finished: done, error, or cancelled
    cancelBtn.classList.add("hidden");
    const isCancelled = job.status === "cancelled";
    const isError = job.status === "error";

    resultStepBadge.className = `step-badge ${isCancelled ? "cancelled" : isError ? "error" : "done"}`;
    const errorsCount = job.errors_count ?? 0;
    const warningsCount = job.warnings_count ?? 0;
    const hasPartialErrors = !isCancelled && !isError && job.has_excel && errorsCount > 0;

    resultStepBadge.textContent = isCancelled ? "✕" : (isError || hasPartialErrors) ? "!" : "✓";
    resultTitle.textContent = isCancelled
      ? `Отменено (${job.mode_label})`
      : isError
      ? `Ошибка при обработке (${job.mode_label})`
      : hasPartialErrors
      ? `Готово с ошибками (${job.mode_label})`
      : `Готово (${job.mode_label})`;

    progressBar.className = `progress-bar ${isCancelled ? "cancelled" : isError ? "error" : "done"}`;
    progressText.textContent = isCancelled
      ? "Задача отменена — выполнен откат"
      : isError
      ? "Обработка завершилась с ошибкой"
      : hasPartialErrors
      ? "Обработка завершена частично — по части документов возникли ошибки"
      : "Обработка успешно завершена";
    progressMeta.textContent = job.finished_at ? `Завершено: ${job.finished_at}` : "";

    resultBanner.classList.remove("hidden");
    resultBanner.classList.toggle("error", isError);
    resultBanner.classList.toggle("warning", hasPartialErrors);
    resultBanner.classList.toggle("cancelled", isCancelled);
    if (isCancelled) {
      resultBannerTitle.textContent = "Обработка отменена";
      resultBannerSub.textContent =
        "Все промежуточные файлы удалены (откат выполнен), исходные данные не затронуты";
    } else if (isError) {
      resultBannerTitle.textContent = "Не удалось сформировать итоговый файл";
      resultBannerSub.textContent = job.error_message || "Проверьте подробный журнал ниже";
    } else if (job.has_excel) {
      if (errorsCount > 0) {
        resultBannerTitle.textContent = `Файл сформирован частично: ${job.excel_name}`;
        resultBannerSub.textContent =
          warningsCount > 0
            ? `Есть ошибки (${errorsCount}) и предупреждения (${warningsCount}) — проверьте список ниже`
            : `Есть ошибки (${errorsCount}) по части документов — проверьте список ниже`;
      } else if (warningsCount > 0) {
        resultBannerTitle.textContent = `Файл готов: ${job.excel_name}`;
        resultBannerSub.textContent = `Есть предупреждения (${warningsCount}) — проверьте список ниже`;
      } else {
        resultBannerTitle.textContent = `Файл готов: ${job.excel_name}`;
        resultBannerSub.textContent = "Ошибок и предупреждений нет";
      }
    } else {
      resultBannerTitle.textContent = "Обработка завершена, но Excel не создан";
      resultBannerSub.textContent =
        errorsCount > 0
          ? `Возникли ошибки (${errorsCount}) — откройте отчёт (.txt) или журнал`
          : "Откройте отчёт (.txt) или журнал, чтобы увидеть причину";
    }

    if (!isCancelled && job.has_excel) {
      downloadExcelBtn.href = `/api/jobs/${job.id}/download/excel`;
      downloadExcelBtn.classList.remove("hidden");
    } else {
      downloadExcelBtn.classList.add("hidden");
    }

    if (!isCancelled && job.has_report) {
      downloadReportBtn.href = `/api/jobs/${job.id}/download/report`;
      downloadReportBtn.classList.remove("hidden");
    } else {
      downloadReportBtn.classList.add("hidden");
    }

    if (isCancelled) {
      statsRow.classList.add("hidden");
      warningsBox.classList.add("hidden");
      logDetails.open = false;
      return;
    }

    statFiles.textContent = job.files_count ?? 0;
    statWarnings.textContent = job.warnings_count ?? 0;
    statErrors.textContent = job.errors_count ?? 0;
    statsRow.classList.remove("hidden");

    const noticeItems = [...(job.errors || []), ...(job.warnings || [])];
    if (noticeItems.length) {
      warningsList.innerHTML = "";
      noticeItems.forEach((item) => {
        const li = document.createElement("li");
        li.textContent = item;
        warningsList.appendChild(li);
      });
      warningsBox.classList.remove("hidden");
    } else {
      warningsBox.classList.add("hidden");
    }

    logDetails.open = isError;
  }

  async function pollJob(jobId) {
    if (pollTimer) {
      clearTimeout(pollTimer);
      pollTimer = null;
    }
    try {
      const resp = await fetch(`/api/jobs/${jobId}`, { cache: "no-store" });
      if (jobId !== activeJobId) return;
      if (resp.status === 404) {
        cancelBtn.classList.add("hidden");
        progressBar.className = "progress-bar error";
        progressText.textContent = "Задача не найдена на сервере";
        resultBanner.classList.remove("hidden");
        resultBanner.classList.add("error");
        resultBanner.classList.remove("warning", "cancelled");
        resultBannerTitle.textContent = "Задача недоступна";
        resultBannerSub.textContent =
          "Сервер был перезапущен или задача удалена из истории. Запустите обработку повторно.";
        downloadExcelBtn.classList.add("hidden");
        downloadReportBtn.classList.add("hidden");
        runBtn.disabled = !selectedFiles.length;
        refreshHistory();
        return;
      }
      if (!resp.ok) {
        progressMeta.textContent = `Временная ошибка сервера (HTTP ${resp.status}) — повторяем запрос…`;
        pollTimer = setTimeout(() => pollJob(jobId), 2000);
        return;
      }
      const job = await resp.json();
      if (job.id !== activeJobId) return;
      renderJob(job);
      if (job.status === "queued" || job.status === "running" || job.status === "cancelling") {
        pollTimer = setTimeout(() => pollJob(jobId), 800);
      } else {
        runBtn.disabled = !selectedFiles.length;
        refreshHistory();
      }
    } catch {
      if (jobId !== activeJobId) return;
      pollTimer = setTimeout(() => pollJob(jobId), 2000);
    }
  }

  cancelBtn.addEventListener("click", async () => {
    if (!activeJobId) return;
    cancelBtn.disabled = true;
    cancelBtn.textContent = "Отменяем…";
    try {
      const resp = await fetch(`/api/jobs/${activeJobId}/cancel`, { method: "POST" });
      if (resp.ok) {
        const job = await resp.json();
        renderJob(job);
        if (job.status === "cancelling") {
          pollJob(activeJobId);
        } else {
          runBtn.disabled = !selectedFiles.length;
          refreshHistory();
        }
      }
    } catch {
      cancelBtn.disabled = false;
      cancelBtn.textContent = "✕ Отменить";
    }
  });

  runBtn.addEventListener("click", async () => {
    if (!selectedFiles.length) return;
    showUploadError("");
    runBtn.disabled = true;

    const formData = new FormData();
    formData.append("mode", selectedMode);
    for (const file of selectedFiles) {
      formData.append("files", file, file.name);
    }

    try {
      const resp = await fetch("/api/jobs", {
        method: "POST",
        body: formData,
      });
      const payload = await resp.json();
      if (!resp.ok) {
        showUploadError(payload.error || "Ошибка при загрузке файлов");
        runBtn.disabled = false;
        return;
      }

      activeJobId = payload.id;
      renderJob(payload);
      resultSection.scrollIntoView({ behavior: "smooth", block: "start" });
      refreshHistory();
      pollJob(payload.id);
    } catch (err) {
      showUploadError("Не удалось связаться с локальным сервером");
      runBtn.disabled = false;
    }
  });

  // History drawer
  function openDrawer() {
    historyDrawer.classList.remove("hidden");
    drawerBackdrop.classList.remove("hidden");
    refreshHistory();
  }
  function closeDrawer() {
    historyDrawer.classList.add("hidden");
    drawerBackdrop.classList.add("hidden");
  }
  historyToggleBtn.addEventListener("click", openDrawer);
  drawerCloseBtn.addEventListener("click", closeDrawer);
  drawerBackdrop.addEventListener("click", closeDrawer);

  function statusLabel(status) {
    if (status === "done") return "Готово";
    if (status === "running") return "В работе";
    if (status === "queued") return "В очереди";
    if (status === "cancelling") return "Отменяется";
    if (status === "cancelled") return "Отменено";
    return "Ошибка";
  }

  async function refreshHistory() {
    try {
      const resp = await fetch("/api/jobs", { cache: "no-store" });
      if (!resp.ok) return;
      const data = await resp.json();
      const jobs = data.jobs || [];
      historyCount.textContent = String(jobs.length);

      if (!jobs.length) {
        historyList.innerHTML = '<div class="empty-history">Запусков пока нет</div>';
        return;
      }

      historyList.innerHTML = "";
      jobs.forEach((job) => {
        const card = document.createElement("div");
        card.className = "history-card";
        card.addEventListener("click", (e) => {
          if (e.target.tagName === "A") return;
          activeJobId = job.id;
          closeDrawer();
          pollJob(job.id);
        });

        const top = document.createElement("div");
        top.className = "history-card-top";
        top.innerHTML = `<span class="history-mode">${job.mode_label}</span>
          <span class="history-status hs-${job.status}">${statusLabel(job.status)}</span>`;

        const meta = document.createElement("div");
        meta.className = "history-meta";
        meta.textContent = `${job.created_at} • файлов: ${job.files_count}`;

        card.append(top, meta);

        if (job.has_excel || job.has_report) {
          const links = document.createElement("div");
          links.className = "history-links";
          if (job.has_excel) {
            const a = document.createElement("a");
            a.href = `/api/jobs/${job.id}/download/excel`;
            a.textContent = "⬇ Excel";
            links.appendChild(a);
          }
          if (job.has_report) {
            const a = document.createElement("a");
            a.href = `/api/jobs/${job.id}/download/report`;
            a.textContent = "⬇ Отчёт .txt";
            links.appendChild(a);
          }
          card.appendChild(links);
        }

        historyList.appendChild(card);
      });
    } catch {
      // ignore transient errors
    }
  }

  async function checkHealth() {
    try {
      const resp = await fetch("/api/health", { cache: "no-store" });
      serverStatus.classList.toggle("offline", !resp.ok);
      serverStatus.querySelector("span:last-child").textContent = resp.ok
        ? "Сервер активен"
        : "Нет связи";
    } catch {
      serverStatus.classList.add("offline");
      serverStatus.querySelector("span:last-child").textContent = "Нет связи";
    }
  }

  checkHealth();
  refreshHistory();
  setInterval(checkHealth, 15000);
})();
