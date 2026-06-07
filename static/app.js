const startButton = document.querySelector("#startButton");
const configButton = document.querySelector("#configButton");
const logButton = document.querySelector("#logButton");
const clearLogButton = document.querySelector("#clearLogButton");
const databaseForm = document.querySelector("#databaseForm");
const saveDatabaseButton = document.querySelector("#saveDatabaseButton");
const databaseFormStatus = document.querySelector("#databaseFormStatus");
const statusPill = document.querySelector("#statusPill");
const progressBar = document.querySelector("#progressBar");
const progressRing = document.querySelector("#progressRing");
const progressPercent = document.querySelector("#progressPercent");
const currentMessage = document.querySelector("#currentMessage");
const resultList = document.querySelector("#resultList");
const configList = document.querySelector("#configList");
const logView = document.querySelector("#logView");
const runTime = document.querySelector("#runTime");

const processedStudents = document.querySelector("#processedStudents");
const exportedStudents = document.querySelector("#exportedStudents");
const gradeRows = document.querySelector("#gradeRows");
const errorsCount = document.querySelector("#errorsCount");

const tabButtons = document.querySelectorAll("[data-tab]");
const tabPanels = document.querySelectorAll("[data-panel]");

let statusTimer = null;
const ringLength = 2 * Math.PI * 52;

progressRing.style.strokeDasharray = `${ringLength}`;
progressRing.style.strokeDashoffset = `${ringLength}`;

function setActiveTab(tabName) {
  tabButtons.forEach((button) => {
    button.classList.toggle("active", button.dataset.tab === tabName);
  });
  tabPanels.forEach((panel) => {
    panel.classList.toggle("active", panel.dataset.panel === tabName);
  });
}

function setStatus(status) {
  statusPill.className = `status-pill ${status === "idle" ? "" : status}`;
  const labels = {
    idle: "Готово",
    running: "Выполняется",
    success: "Завершено",
    error: "Ошибка",
  };
  statusPill.textContent = labels[status] || "Состояние";
  progressBar.className = `progress-bar ${status === "idle" ? "" : status}`;
  progressRing.className.baseVal = `ring-value ${status === "idle" ? "" : status}`;
}

function setProgress(percent) {
  const safePercent = Math.max(0, Math.min(100, Number(percent) || 0));
  progressPercent.textContent = `${safePercent}%`;
  progressBar.style.width = `${safePercent}%`;
  progressRing.style.strokeDashoffset = `${ringLength * (1 - safePercent / 100)}`;
}

function renderSummary(summary) {
  processedStudents.textContent = summary?.processed_students ?? 0;
  exportedStudents.textContent = summary?.exported_students ?? 0;
  gradeRows.textContent = summary?.grade_rows ?? 0;
  errorsCount.textContent = summary?.errors ?? 0;

  if (!summary) {
    resultList.innerHTML = '<div class="empty-state">После успешной выгрузки здесь появятся ссылки на файлы.</div>';
    return;
  }

  const links = [
    ["Выгрузка базы данных", summary.database_dump_path],
    ["Студенческие билеты", summary.student_cards_path],
    ["Зачётные книжки", summary.grade_books_path],
    ["Лог ошибок", summary.errors_log],
  ].filter(([, path]) => path);

  resultList.innerHTML = links
    .map(([label, path]) => {
      const url = `/download?path=${encodeURIComponent(path)}`;
      return `<a class="result-link" href="${url}"><span>${escapeHtml(label)}</span><strong>${escapeHtml(path)}</strong></a>`;
    })
    .join("");
}

function renderConfig(data) {
  if (!data.ok) {
    configList.innerHTML = `<div><dt>Ошибка</dt><dd>${escapeHtml(data.error)}</dd></div>`;
    return;
  }

  const config = data.config;
  const dbCheck = data.db_check;
  fillDatabaseForm(config.database_settings || config);
  const rows = [
    ["Проверка подключения", dbCheck?.message || "не выполнялась"],
    ["Файл настроек", config.config_path],
    ["SQL Server", config.server],
    ["База данных", config.database],
    ["ODBC-драйвер", config.driver],
    ["Windows-авторизация", config.trusted_connection ? "да" : "нет"],
    ["Режим выгрузки", config.export_mode],
    ["Шаблон студенческого билета", config.student_card_template || "не задан"],
    ["Шаблон зачётной книжки", config.grade_book_template || "не задан"],
    ["Папка выгрузки", config.output_dir],
    ["Лог ошибок", config.errors_log],
    ["Оценки", config.use_stored_procedure ? "хранимая процедура" : "прямой запрос Academia"],
    ["Excel-шаблоны", config.use_templates ? "используются" : "создаются автоматически"],
    ["Обязательные даты", config.required_date_fields.join(", ") || "не заданы"],
  ];

  const candidateRows = (dbCheck?.candidates || [])
    .slice(0, 12)
    .map((candidate) => {
      const columns = (candidate.columns || []).slice(0, 16).join(", ");
      return `<div><dt>${escapeHtml(candidate.full_name)}</dt><dd>${escapeHtml(columns)}</dd></div>`;
    })
    .join("");

  const gradeCandidateRows = (dbCheck?.grade_candidates || [])
    .slice(0, 8)
    .map((candidate) => {
      const columns = (candidate.columns || []).slice(0, 16).join(", ");
      return `<div><dt>${escapeHtml(candidate.full_name)} (${escapeHtml(candidate.score)})</dt><dd>${escapeHtml(columns)}</dd></div>`;
    })
    .join("");

  configList.innerHTML = rows
    .map(([label, value]) => `<div><dt>${escapeHtml(label)}</dt><dd>${escapeHtml(String(value || "не задано"))}</dd></div>`)
    .join("")
    + (candidateRows ? `<div class="config-group"><dt>Похожие таблицы</dt><dd>Кандидаты для диагностики структуры Academia</dd></div>${candidateRows}` : "")
    + (gradeCandidateRows ? `<div class="config-group"><dt>Таблицы оценок</dt><dd>Источники, найденные автоматически</dd></div>${gradeCandidateRows}` : "");
}

function fillDatabaseForm(settings) {
  if (!settings || !databaseForm) {
    return;
  }

  document.querySelector("#dbDriver").value = settings.driver || "";
  document.querySelector("#dbServer").value = settings.server || "";
  document.querySelector("#dbName").value = settings.database || "Academia";
  document.querySelector("#dbTimeout").value = settings.timeout || 30;
  document.querySelector("#dbTrusted").checked = Boolean(settings.trusted_connection);
  document.querySelector("#dbUsername").value = settings.username || "";
  document.querySelector("#dbPassword").value = "";
  document.querySelector("#dbEncrypt").value = settings.encrypt || "no";
  document.querySelector("#dbTrustCert").value = settings.trust_server_certificate || "yes";
  document.querySelector("#dbConnectionString").value = "";
}

function collectDatabaseForm() {
  return {
    driver: document.querySelector("#dbDriver").value.trim(),
    server: document.querySelector("#dbServer").value.trim(),
    database: document.querySelector("#dbName").value.trim() || "Academia",
    timeout: Number(document.querySelector("#dbTimeout").value || 30),
    trusted_connection: document.querySelector("#dbTrusted").checked,
    username: document.querySelector("#dbUsername").value.trim(),
    password: document.querySelector("#dbPassword").value,
    keep_password: !document.querySelector("#dbPassword").value,
    encrypt: document.querySelector("#dbEncrypt").value.trim() || "no",
    trust_server_certificate: document.querySelector("#dbTrustCert").value.trim() || "yes",
    connection_string: document.querySelector("#dbConnectionString").value.trim(),
  };
}

async function saveDatabaseSettings(event) {
  event.preventDefault();
  saveDatabaseButton.disabled = true;
  databaseFormStatus.textContent = "Сохраняем и проверяем подключение...";

  try {
    const response = await fetch("/api/database-settings", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(collectDatabaseForm()),
    });
    const data = await response.json();

    if (!data.ok) {
      databaseFormStatus.textContent = data.error || "Не удалось сохранить настройки.";
      return;
    }

    databaseFormStatus.textContent = data.db_check?.message || data.message || "Настройки сохранены.";
    renderConfig(data);
  } catch (error) {
    databaseFormStatus.textContent = `Не удалось сохранить настройки: ${error}`;
  } finally {
    saveDatabaseButton.disabled = false;
  }
}

function renderLog(data) {
  if (!data.exists || !data.lines.length) {
    logView.textContent = "Файл errors.log пока пуст или еще не создан.";
    return;
  }
  logView.textContent = data.lines.join("\n");
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

async function refreshStatus() {
  const response = await fetch("/api/status");
  const data = await response.json();

  setStatus(data.status);
  setProgress(data.progress_percent ?? 0);
  currentMessage.textContent = data.message;
  runTime.textContent = data.running
    ? `Старт: ${data.started_at || "-"}`
    : data.finished_at
      ? `Финиш: ${data.finished_at}`
      : "Ожидание запуска";

  startButton.disabled = data.running;
  renderSummary(data.summary);

  if (!data.running && statusTimer) {
    clearInterval(statusTimer);
    statusTimer = null;
    refreshLog();
  }
}

async function refreshConfig() {
  configButton.disabled = true;
  configList.innerHTML = "<div><dt>Проверка</dt><dd>Проверяем config.ini и подключение к базе...</dd></div>";

  try {
    const response = await fetch("/api/config");
    const data = await response.json();
    renderConfig(data);
  } catch (error) {
    renderConfig({ ok: false, error: `Не удалось проверить конфиг: ${error}` });
  } finally {
    configButton.disabled = false;
  }
}

async function refreshLog() {
  try {
    const response = await fetch("/api/log");
    const data = await response.json();
    renderLog(data);
  } catch (error) {
    logView.textContent = `Не удалось загрузить лог: ${error}`;
  }
}

async function clearLog() {
  clearLogButton.disabled = true;

  try {
    const response = await fetch("/api/log/clear", { method: "POST" });
    const data = await response.json();

    if (!data.ok) {
      logView.textContent = data.error || "Не удалось очистить лог.";
      return;
    }

    logView.textContent = "Лог очищен.";
    await refreshStatus();
  } catch (error) {
    logView.textContent = `Не удалось очистить лог: ${error}`;
  } finally {
    clearLogButton.disabled = false;
  }
}

startButton.addEventListener("click", async () => {
  const response = await fetch("/api/start", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({}),
  });
  const data = await response.json();

  if (!data.ok) {
    currentMessage.textContent = data.error;
    return;
  }

  setActiveTab("dashboard");
  await refreshStatus();
  statusTimer = setInterval(refreshStatus, 900);
});

tabButtons.forEach((button) => {
  button.addEventListener("click", () => {
    const tabName = button.dataset.tab;
    setActiveTab(tabName);

    if (tabName === "config") {
      refreshConfig();
    }
    if (tabName === "log") {
      refreshLog();
    }
  });
});

configButton.addEventListener("click", refreshConfig);
logButton.addEventListener("click", refreshLog);
clearLogButton.addEventListener("click", clearLog);
databaseForm.addEventListener("submit", saveDatabaseSettings);

refreshStatus();
