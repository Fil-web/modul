const startButton = document.querySelector("#startButton");
const configButton = document.querySelector("#configButton");
const logButton = document.querySelector("#logButton");
const statusPill = document.querySelector("#statusPill");
const progressBar = document.querySelector("#progressBar");
const currentMessage = document.querySelector("#currentMessage");
const eventList = document.querySelector("#eventList");
const resultList = document.querySelector("#resultList");
const configList = document.querySelector("#configList");
const logView = document.querySelector("#logView");
const runTime = document.querySelector("#runTime");

const processedStudents = document.querySelector("#processedStudents");
const exportedStudents = document.querySelector("#exportedStudents");
const gradeRows = document.querySelector("#gradeRows");
const errorsCount = document.querySelector("#errorsCount");

let statusTimer = null;

function setStatus(status, message) {
  statusPill.className = `status-pill ${status === "idle" ? "" : status}`;
  const labels = {
    idle: "Готово",
    running: "Выполняется",
    success: "Завершено",
    error: "Ошибка",
  };
  statusPill.textContent = labels[status] || message || "Состояние";
  progressBar.className = `progress-bar ${status === "idle" ? "" : status}`;
}

function renderEvents(events) {
  if (!events.length) {
    eventList.innerHTML = '<div class="empty-state">Событий пока нет.</div>';
    return;
  }

  eventList.innerHTML = events
    .slice()
    .reverse()
    .map((event) => `<div class="event-item">${escapeHtml(event)}</div>`)
    .join("");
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
    ["Студенческие билеты", summary.student_cards_path],
    ["Зачётные книжки", summary.grade_books_path],
    ["Лог ошибок", summary.errors_log],
  ].filter(([, path]) => path);

  resultList.innerHTML = links
    .map(([label, path]) => {
      const url = `/download?path=${encodeURIComponent(path)}`;
      return `<a class="result-link" href="${url}">${escapeHtml(label)}<br><strong>${escapeHtml(path)}</strong></a>`;
    })
    .join("");
}

function renderConfig(data) {
  if (!data.ok) {
    configList.innerHTML = `<div><dt>Ошибка</dt><dd>${escapeHtml(data.error)}</dd></div>`;
    return;
  }

  const config = data.config;
  const rows = [
    ["Файл настроек", config.config_path],
    ["SQL Server", config.server],
    ["База данных", config.database],
    ["ODBC-драйвер", config.driver],
    ["Windows-авторизация", config.trusted_connection ? "да" : "нет"],
    ["Папка выгрузки", config.output_dir],
    ["Лог ошибок", config.errors_log],
    ["Оценки", config.use_stored_procedure ? "sp_GetStudentGrades" : "SELECT GradeRecords"],
    ["Excel-шаблоны", config.use_templates ? "используются" : "создаются автоматически"],
    ["Обязательные даты", config.required_date_fields.join(", ") || "не заданы"],
  ];

  configList.innerHTML = rows
    .map(([label, value]) => `<div><dt>${escapeHtml(label)}</dt><dd>${escapeHtml(String(value || "не задано"))}</dd></div>`)
    .join("");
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

  setStatus(data.status, data.message);
  currentMessage.textContent = data.message;
  runTime.textContent = data.running
    ? `Старт: ${data.started_at || "-"}`
    : data.finished_at
      ? `Финиш: ${data.finished_at}`
      : "Ожидание запуска";

  startButton.disabled = data.running;
  renderEvents(data.events || []);
  renderSummary(data.summary);

  if (!data.running && statusTimer) {
    clearInterval(statusTimer);
    statusTimer = null;
    refreshLog();
  }
}

async function refreshConfig() {
  const response = await fetch("/api/config");
  const data = await response.json();
  renderConfig(data);
}

async function refreshLog() {
  const response = await fetch("/api/log");
  const data = await response.json();
  renderLog(data);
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

  await refreshStatus();
  statusTimer = setInterval(refreshStatus, 900);
});

configButton.addEventListener("click", refreshConfig);
logButton.addEventListener("click", refreshLog);

refreshStatus();
refreshConfig();
refreshLog();
