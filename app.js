"use strict";

const CONFIG = {
  spreadsheetPath: "./alunos.xlsx",
  sheetMonkeyUrl: "https://api.sheetmonkey.io/form/uejPxJii5pXSzjWSvW7UkH",
  loginUser: "cab",
  loginPassword: "cab",
  authStorageKey: "school-late-authenticated",
  maxResults: 8,
  debounceMs: 45,
  locale: "pt-BR",
  timezone: "America/Sao_Paulo"
};

const FRIENDLY_CLASS_NAMES = {
  EFUND06MA: "Ensino Fundamental · 6º ano · Manhã · Turma A",
  EFUND06MB: "Ensino Fundamental · 6º ano · Manhã · Turma B",
  EFUND06MC: "Ensino Fundamental · 6º ano · Manhã · Turma C",
  EFUND06MD: "Ensino Fundamental · 6º ano · Manhã · Turma D",
  EFUND06TA: "Ensino Fundamental · 6º ano · Tarde · Turma A",
  EFUND06TB: "Ensino Fundamental · 6º ano · Tarde · Turma B",
  EFUND06TC: "Ensino Fundamental · 6º ano · Tarde · Turma C",
  EFUND06TD: "Ensino Fundamental · 6º ano · Tarde · Turma D",
  EFUND07MA: "Ensino Fundamental · 7º ano · Manhã · Turma A",
  EFUND07MB: "Ensino Fundamental · 7º ano · Manhã · Turma B",
  EFUND07MC: "Ensino Fundamental · 7º ano · Manhã · Turma C",
  EFUND07TA: "Ensino Fundamental · 7º ano · Tarde · Turma A",
  EFUND07TB: "Ensino Fundamental · 7º ano · Tarde · Turma B",
  EFUND07TC: "Ensino Fundamental · 7º ano · Tarde · Turma C",
  EFUND08MA: "Ensino Fundamental · 8º ano · Manhã · Turma A",
  EFUND08MB: "Ensino Fundamental · 8º ano · Manhã · Turma B",
  EFUND08MC: "Ensino Fundamental · 8º ano · Manhã · Turma C",
  EFUND08MD: "Ensino Fundamental · 8º ano · Manhã · Turma D",
  EFUND08TA: "Ensino Fundamental · 8º ano · Tarde · Turma A",
  EFUND08TB: "Ensino Fundamental · 8º ano · Tarde · Turma B",
  EFUND09MA: "Ensino Fundamental · 9º ano · Manhã · Turma A",
  EFUND09MB: "Ensino Fundamental · 9º ano · Manhã · Turma B",
  EFUND09MC: "Ensino Fundamental · 9º ano · Manhã · Turma C",
  EFUND09TA: "Ensino Fundamental · 9º ano · Tarde · Turma A",
  EFUND09TB: "Ensino Fundamental · 9º ano · Tarde · Turma B",
  EMERE01MA: "Ensino Médio · 1ª série · Manhã · Turma A",
  EMERE01MB: "Ensino Médio · 1ª série · Manhã · Turma B",
  EMERE01TA: "Ensino Médio · 1ª série · Tarde · Turma A",
  EMERE02MA: "Ensino Médio · 2ª série · Manhã · Turma A",
  EMERE02MB: "Ensino Médio · 2ª série · Manhã · Turma B",
  EMERE03MA: "Ensino Médio · 3ª série · Manhã · Turma A",
  EMERE03MB: "Ensino Médio · 3ª série · Manhã · Turma B"
};

const state = {
  students: [],
  lateStudents: loadTodayLateStudents(),
  searchTimer: null,
  activeResultIndex: 0,
  lastResults: []
};

const elements = {
  loginScreen: document.querySelector("#login-screen"),
  loginForm: document.querySelector("#login-form"),
  loginUser: document.querySelector("#login-user"),
  loginPassword: document.querySelector("#login-password"),
  loginError: document.querySelector("#login-error"),
  appShell: document.querySelector("#app-shell"),
  logoutButton: document.querySelector("#logout-button"),
  loadingScreen: document.querySelector("#loading-screen"),
  searchInput: document.querySelector("#student-search"),
  clearSearch: document.querySelector("#clear-search"),
  focusSearch: document.querySelector("#focus-search"),
  results: document.querySelector("#results"),
  emptySearch: document.querySelector("#empty-search"),
  lateList: document.querySelector("#late-list"),
  emptyLateList: document.querySelector("#empty-late-list"),
  lateCounter: document.querySelector("#late-counter"),
  studentTotal: document.querySelector("#student-total"),
  searchStatus: document.querySelector("#search-status"),
  currentDate: document.querySelector("#current-date"),
  currentTime: document.querySelector("#current-time"),
  onlineStatus: document.querySelector("#online-status"),
  toastRoot: document.querySelector("#toast-root")
};

document.addEventListener("DOMContentLoaded", init);

async function init() {
  bindAuthEvents();

  if (!isAuthenticated()) {
    elements.loginScreen.classList.remove("hidden");
    window.requestAnimationFrame(() => elements.loginUser.focus());
    return;
  }

  await startApplication();
}

async function startApplication() {
  elements.loginScreen.classList.add("hidden");
  elements.appShell.classList.remove("hidden");
  elements.appShell.classList.add("flex");
  elements.loadingScreen.classList.remove("hidden");
  elements.loadingScreen.classList.add("grid");

  bindEvents();
  startClock();
  updateOnlineStatus();
  renderLateList();

  try {
    await loadStudentsFromXlsx();
    showToast("Sistema pronto para registros", "success");
  } catch (error) {
    console.error(error);
    showToast("Não foi possível carregar alunos.xlsx", "error");
    elements.searchStatus.textContent = "Falha ao carregar planilha";
  } finally {
    hideLoading();
    focusSearchInput();
  }
}

function bindAuthEvents() {
  elements.loginForm.addEventListener("submit", handleLogin);
  elements.logoutButton.addEventListener("click", handleLogout);
}

function bindEvents() {
  elements.searchInput.addEventListener("input", handleSearchInput);
  elements.searchInput.addEventListener("keydown", handleSearchKeys);
  elements.clearSearch.addEventListener("click", clearSearch);
  elements.focusSearch.addEventListener("click", focusSearchInput);
  window.addEventListener("online", updateOnlineStatus);
  window.addEventListener("offline", updateOnlineStatus);
}

function handleLogin(event) {
  event.preventDefault();

  const user = elements.loginUser.value.trim();
  const password = elements.loginPassword.value;

  if (user === CONFIG.loginUser && password === CONFIG.loginPassword) {
    sessionStorage.setItem(CONFIG.authStorageKey, "true");
    elements.loginError.classList.add("hidden");
    elements.loginPassword.value = "";
    startApplication();
    return;
  }

  elements.loginError.classList.remove("hidden");
  elements.loginPassword.value = "";
  elements.loginPassword.focus();
}

function handleLogout() {
  sessionStorage.removeItem(CONFIG.authStorageKey);
  window.location.reload();
}

function isAuthenticated() {
  return sessionStorage.getItem(CONFIG.authStorageKey) === "true";
}

async function loadStudentsFromXlsx() {
  if (!window.XLSX) {
    throw new Error("XLSX.js não foi carregado.");
  }

  const response = await fetch(`${CONFIG.spreadsheetPath}?v=${Date.now()}`, { cache: "no-store" });

  if (!response.ok) {
    throw new Error(`Falha ao carregar planilha: ${response.status}`);
  }

  const buffer = await response.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });
  const firstSheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  state.students = rows
    .map(normalizeStudentRow)
    .filter((student) => student.nome && student.identificador)
    .sort((a, b) => a.nome.localeCompare(b.nome, CONFIG.locale));

  elements.studentTotal.textContent = `${state.students.length.toLocaleString(CONFIG.locale)} alunos carregados`;
  elements.searchStatus.textContent = "Pronto para pesquisar";
}

function normalizeStudentRow(row) {
  const curso = String(row["Nome do Curso"] ?? "").trim();
  const turma = String(row["Código da turma"] ?? "").trim();
  const identificador = String(row["Identificador Estudante"] ?? "").trim();
  const nome = String(row["Nome Completo"] ?? "").trim();
  const turmaAmigavel = formatFriendlyClassName(turma, curso);

  return {
    curso,
    turma,
    turmaAmigavel,
    identificador,
    nome,
    searchIndex: normalizeText(`${nome} ${turma} ${turmaAmigavel} ${curso} ${identificador}`)
  };
}

function formatFriendlyClassName(code, course) {
  const rawCode = String(code || "").trim();
  const cleanCode = normalizeText(rawCode).replace(/\s+/g, "").toUpperCase();

  if (FRIENDLY_CLASS_NAMES[cleanCode]) {
    return FRIENDLY_CLASS_NAMES[cleanCode];
  }

  const normalizedCourse = normalizeText(`${course} ${rawCode}`);

  const periodMatch = cleanCode.match(/([MTN])([A-Z])$/);
  const gradeMatch = cleanCode.match(/(\d{1,2})(?=[MTN][A-Z]$)/) || cleanCode.match(/(\d{1,2})/);

  const gradeNumber = gradeMatch ? Number.parseInt(gradeMatch[1], 10) : null;
  const periodCode = periodMatch?.[1] || "";
  const classLetter = periodMatch?.[2] || "";

  const segment = getEducationSegment(normalizedCourse, cleanCode);
  const gradeLabel = getGradeLabel(gradeNumber, segment);
  const periodLabel = getPeriodLabel(periodCode);
  const classLabel = classLetter ? `Turma ${classLetter}` : "";

  const parts = [gradeLabel, periodLabel, classLabel].filter(Boolean);

  if (parts.length) {
    return parts.join(" · ");
  }

  return rawCode || "Turma não informada";
}

function getEducationSegment(normalizedText, cleanCode) {
  if (normalizedText.includes("medio") || cleanCode.startsWith("EM") || cleanCode.startsWith("EMED")) {
    return "medio";
  }

  if (normalizedText.includes("fundamental") || cleanCode.startsWith("EF") || cleanCode.startsWith("EFUND")) {
    return "fundamental";
  }

  return "generico";
}

function getGradeLabel(gradeNumber, segment) {
  if (!gradeNumber) return "";

  if (segment === "medio") {
    return `${gradeNumber}ª série`;
  }

  if (segment === "fundamental") {
    return `${gradeNumber}º ano`;
  }

  return `${gradeNumber}º período`;
}

function getPeriodLabel(periodCode) {
  const periods = {
    M: "Manhã",
    T: "Tarde",
    N: "Noite"
  };

  return periods[periodCode] || "";
}

function handleSearchInput() {
  elements.clearSearch.classList.toggle("hidden", elements.searchInput.value.length === 0);
  elements.clearSearch.classList.toggle("grid", elements.searchInput.value.length > 0);

  window.clearTimeout(state.searchTimer);
  state.searchTimer = window.setTimeout(runSearch, CONFIG.debounceMs);
}

function runSearch() {
  const query = normalizeText(elements.searchInput.value);
  state.activeResultIndex = 0;

  if (!query) {
    state.lastResults = [];
    elements.results.innerHTML = "";
    elements.emptySearch.classList.remove("hidden");
    elements.searchStatus.textContent = "Pronto para pesquisar";
    return;
  }

  const terms = query.split(" ").filter(Boolean);
  const results = [];

  for (const student of state.students) {
    if (terms.every((term) => student.searchIndex.includes(term))) {
      results.push(student);
      if (results.length >= CONFIG.maxResults) break;
    }
  }

  state.lastResults = results;
  renderResults(results);
}

function renderResults(results) {
  elements.emptySearch.classList.toggle("hidden", results.length > 0);
  elements.searchStatus.textContent = results.length
    ? `${results.length} resultado${results.length > 1 ? "s" : ""}`
    : "Nenhum aluno encontrado";

  elements.results.innerHTML = results
    .map((student, index) => {
      const activeClass = index === state.activeResultIndex ? " is-active" : "";
      return `
        <button type="button" class="result-card${activeClass} block w-full text-left" data-index="${index}">
          <div class="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
            <div class="min-w-0">
              <p class="truncate text-lg font-bold text-slate-950">${escapeHtml(student.nome)}</p>
              <p class="mt-1 text-sm text-slate-500">${escapeHtml(student.curso)}</p>
            </div>
            <div class="flex flex-wrap items-center gap-2">
              <span class="rounded-full bg-slate-100 px-3 py-1 text-sm font-semibold text-slate-700" title="${escapeHtml(student.turma)}">${escapeHtml(student.turmaAmigavel)}</span>
              <span class="rounded-full bg-primary-100 px-3 py-1 text-sm font-semibold text-primary-700">${escapeHtml(student.identificador)}</span>
            </div>
          </div>
        </button>
      `;
    })
    .join("");

  elements.results.querySelectorAll("[data-index]").forEach((button) => {
    button.addEventListener("click", () => {
      const index = Number(button.dataset.index);
      registerLateStudent(state.lastResults[index]);
    });
  });
}

function handleSearchKeys(event) {
  if (event.key === "Enter") {
    event.preventDefault();
    const student = state.lastResults[state.activeResultIndex] || state.lastResults[0];
    if (student) registerLateStudent(student);
    return;
  }

  if (event.key === "Escape") {
    event.preventDefault();
    clearSearch();
    return;
  }

  if (event.key === "ArrowDown" || event.key === "ArrowUp") {
    event.preventDefault();
    moveActiveResult(event.key === "ArrowDown" ? 1 : -1);
  }
}

function moveActiveResult(direction) {
  if (!state.lastResults.length) return;
  state.activeResultIndex =
    (state.activeResultIndex + direction + state.lastResults.length) % state.lastResults.length;
  renderResults(state.lastResults);
}

async function registerLateStudent(student) {
  if (!student) return;

  if (isAlreadyRegistered(student.identificador)) {
    showToast("Aluno já registrado hoje", "warning");
    clearSearch();
    return;
  }

  const now = new Date();
  const payload = {
    nome: student.nome,
    turma: student.turma,
    curso: student.curso,
    identificador: student.identificador,
    horario: formatTime(now),
    data: formatIsoDate(now)
  };
  const localRecord = {
    ...payload,
    turmaAmigavel: student.turmaAmigavel
  };

  addLocalLateStudent(localRecord);
  clearSearch();
  showToast(`${student.nome} registrado às ${payload.horario}`, "success");

  try {
    await sendToSheetMonkey(payload);
  } catch (error) {
    console.error(error);
    showToast("Registro local salvo, mas falhou no SheetMonkey", "error");
  } finally {
    focusSearchInput();
  }
}

async function sendToSheetMonkey(payload) {
  if (CONFIG.sheetMonkeyUrl.includes("SUA_URL")) {
    showToast("Configure a URL do SheetMonkey em app.js", "info");
    return;
  }

  const response = await fetch(CONFIG.sheetMonkeyUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/json"
    },
    body: JSON.stringify(payload)
  });

  if (!response.ok) {
    throw new Error(`SheetMonkey respondeu com ${response.status}`);
  }
}

function addLocalLateStudent(payload) {
  state.lateStudents.unshift(payload);
  saveTodayLateStudents();
  renderLateList();
}

function removeLocalLateStudent(identificador) {
  state.lateStudents = state.lateStudents.filter((student) => student.identificador !== identificador);
  saveTodayLateStudents();
  renderLateList();
  showToast("Registro removido da lista local", "info");
  focusSearchInput();
}

function renderLateList() {
  elements.lateCounter.textContent = String(state.lateStudents.length);
  elements.emptyLateList.classList.toggle("hidden", state.lateStudents.length > 0);

  elements.lateList.innerHTML = state.lateStudents
    .map(
      (student) => `
        <article class="late-card flex items-center justify-between gap-3">
          <div class="min-w-0">
            <p class="truncate font-bold text-slate-950">${escapeHtml(student.nome)}</p>
            <div class="mt-1 flex flex-wrap items-center gap-2 text-sm text-slate-500">
              <span class="font-semibold text-slate-700" title="${escapeHtml(student.turma)}">${escapeHtml(student.turmaAmigavel || formatFriendlyClassName(student.turma, student.curso))}</span>
              <span>${escapeHtml(student.horario)}</span>
            </div>
          </div>
          <button type="button" class="remove-button shrink-0" data-remove="${escapeHtml(student.identificador)}" title="Remover da lista local" aria-label="Remover da lista local">
            ×
          </button>
        </article>
      `
    )
    .join("");

  elements.lateList.querySelectorAll("[data-remove]").forEach((button) => {
    button.addEventListener("click", () => removeLocalLateStudent(button.dataset.remove));
  });
}

function isAlreadyRegistered(identificador) {
  return state.lateStudents.some((student) => student.identificador === identificador);
}

function loadTodayLateStudents() {
  const today = formatIsoDate(new Date());
  const storageKey = getStorageKey(today);
  const raw = localStorage.getItem(storageKey);

  if (!raw) return [];

  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function saveTodayLateStudents() {
  const today = formatIsoDate(new Date());
  localStorage.setItem(getStorageKey(today), JSON.stringify(state.lateStudents));
}

function getStorageKey(date) {
  return `school-late-students:${date}`;
}

function clearSearch() {
  elements.searchInput.value = "";
  elements.clearSearch.classList.add("hidden");
  elements.clearSearch.classList.remove("grid");
  runSearch();
  focusSearchInput();
}

function focusSearchInput() {
  window.requestAnimationFrame(() => elements.searchInput.focus());
}

function hideLoading() {
  elements.loadingScreen.classList.add("fade-out");
  window.setTimeout(() => {
    elements.loadingScreen.classList.add("hidden");
  }, 160);
}

function startClock() {
  const update = () => {
    const now = new Date();
    elements.currentDate.textContent = new Intl.DateTimeFormat(CONFIG.locale, {
      weekday: "short",
      day: "2-digit",
      month: "2-digit",
      year: "numeric",
      timeZone: CONFIG.timezone
    }).format(now);
    elements.currentTime.textContent = formatTime(now);
  };

  update();
  window.setInterval(update, 1000);
}

function updateOnlineStatus() {
  const online = navigator.onLine;
  elements.onlineStatus.className = online
    ? "col-span-2 flex items-center justify-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2 text-sm font-semibold text-emerald-700 sm:col-span-1"
    : "col-span-2 flex items-center justify-center gap-2 rounded-xl border border-rose-200 bg-rose-50 px-4 py-2 text-sm font-semibold text-rose-700 sm:col-span-1";
  elements.onlineStatus.innerHTML = `
    <span class="h-2.5 w-2.5 rounded-full ${online ? "bg-emerald-500" : "bg-rose-500"}"></span>
    ${online ? "Online" : "Offline"}
  `;
}

function showToast(message, type = "info") {
  const toast = document.createElement("div");
  toast.className = `toast ${type}`;
  toast.innerHTML = `
    <p class="text-sm font-semibold text-slate-950">${escapeHtml(message)}</p>
  `;

  elements.toastRoot.appendChild(toast);

  window.setTimeout(() => {
    toast.classList.add("fade-out");
    window.setTimeout(() => toast.remove(), 180);
  }, 3200);
}

function normalizeText(value) {
  return String(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}\s]/gu, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function formatTime(date) {
  return new Intl.DateTimeFormat(CONFIG.locale, {
    hour: "2-digit",
    minute: "2-digit",
    hour12: false,
    timeZone: CONFIG.timezone
  }).format(date);
}

function formatIsoDate(date) {
  const parts = new Intl.DateTimeFormat("en-CA", {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    timeZone: CONFIG.timezone
  }).formatToParts(date);
  const year = parts.find((part) => part.type === "year").value;
  const month = parts.find((part) => part.type === "month").value;
  const day = parts.find((part) => part.type === "day").value;
  return `${year}-${month}-${day}`;
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
