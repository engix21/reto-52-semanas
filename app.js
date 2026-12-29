// Persistencia local + datos iniciales basados en plantilla-Reto-de-las-52-semanas.xlsx
const TOTAL_WEEKS = 52;
const STORAGE_KEY = "reto-52-semanas:v1";
const DEFAULT_START_DATE = "2027-01-01";
const DEFAULT_WEEKLY_STEP = 100;

// Semanas 1 a 13 precargadas con su ahorro real registrado
const INITIAL_ACTUALS = {
  1: 100,
  2: 200,
  3: 300,
  4: 400,
  5: 500,
  6: 600,
  7: 700,
  8: 800,
  9: 900,
  10: 1000,
  11: 1100,
  12: 1200,
  13: 1300,
};

function createDefaultActuals() {
  return Array.from({ length: TOTAL_WEEKS }, (_, index) => {
    const number = index + 1;
    return Object.prototype.hasOwnProperty.call(INITIAL_ACTUALS, number)
      ? INITIAL_ACTUALS[number]
      : null;
  });
}

function loadSavedState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (
      !parsed ||
      typeof parsed.startDate !== "string" ||
      !/^\d{4}-\d{2}-\d{2}$/.test(parsed.startDate) ||
      typeof parsed.weeklyStep !== "number" ||
      parsed.weeklyStep <= 0 ||
      !Array.isArray(parsed.actuals) ||
      parsed.actuals.length !== TOTAL_WEEKS
    ) {
      return null;
    }

    const actuals = parsed.actuals.map((val) => {
      if (val === null || val === undefined || val === "") return null;
      const num = Number(val);
      return Number.isFinite(num) && num >= 0 ? Math.round(num * 100) / 100 : null;
    });

    return {
      startDate: parsed.startDate,
      weeklyStep: Math.round(parsed.weeklyStep * 100) / 100,
      actuals,
      updatedAt: typeof parsed.updatedAt === "string" ? parsed.updatedAt : null,
    };
  } catch {
    return null;
  }
}

const saved = loadSavedState();

const state = {
  startDate: saved ? saved.startDate : DEFAULT_START_DATE, // YYYY-MM-DD (Fecha inicial)
  weeklyStep: saved ? saved.weeklyStep : DEFAULT_WEEKLY_STEP, // Ahorro semanal base (RD$)
  filter: "all", // 'all' | 'pending' | 'done'
  editingWeek: null,
  activeSheet: null, // 'week' | 'step' | null
  datePickerOpen: false,
  dpYear: 2027,
  dpMonth: 0, // 0-indexed (enero)
  actuals: saved ? saved.actuals : createDefaultActuals(),
  updatedAt: saved ? saved.updatedAt : null,
};

function persistState(options = {}) {
  const { skipCloud = false } = options;
  const now = options.updatedAt || new Date().toISOString();
  state.updatedAt = now;
  const payload = {
    startDate: state.startDate,
    weeklyStep: state.weeklyStep,
    actuals: state.actuals,
    updatedAt: now,
  };
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
  } catch {
    // Si el navegador bloquea localStorage (p. ej. modo privado estricto)
  }
  updateStorageStatus();
  if (!skipCloud && window.cloudSync && typeof window.cloudSync.save === "function") {
    window.cloudSync.save(payload);
  }
}

window.getCurrentAppPayload = function getCurrentAppPayload() {
  return {
    startDate: state.startDate,
    weeklyStep: state.weeklyStep,
    actuals: [...state.actuals],
    updatedAt: state.updatedAt || new Date().toISOString(),
  };
};

window.setCloudSyncStatus = function setCloudSyncStatus(mode, text) {
  if (!el.storageStatus) return;
  const dotClass =
    mode === "syncing"
      ? "storage-dot storage-dot--syncing"
      : mode === "offline"
      ? "storage-dot storage-dot--offline"
      : "storage-dot";
  el.storageStatus.innerHTML = `<span class="${dotClass}" aria-hidden="true"></span>${text}`;
};

window.applyRemoteState = function applyRemoteState(remote) {
  if (
    !remote ||
    typeof remote.startDate !== "string" ||
    !/^\d{4}-\d{2}-\d{2}$/.test(remote.startDate) ||
    typeof remote.weeklyStep !== "number" ||
    remote.weeklyStep <= 0 ||
    !Array.isArray(remote.actuals) ||
    remote.actuals.length !== TOTAL_WEEKS
  ) {
    return;
  }

  state.startDate = remote.startDate;
  state.weeklyStep = Math.round(remote.weeklyStep * 100) / 100;
  state.actuals = remote.actuals.map((val) => {
    if (val === null || val === undefined || val === "") return null;
    const num = Number(val);
    return Number.isFinite(num) && num >= 0 ? Math.round(num * 100) / 100 : null;
  });

  persistState({ skipCloud: true, updatedAt: remote.updatedAt || new Date().toISOString() });
  render();
};

const currencyFormatter = new Intl.NumberFormat("es-DO", {
  minimumFractionDigits: 2,
  maximumFractionDigits: 2,
});

const compactCurrencyFormatter = new Intl.NumberFormat("es-DO", {
  maximumFractionDigits: 0,
});

const shortDateFormatter = new Intl.DateTimeFormat("es-DO", {
  day: "numeric",
  month: "short",
});

function formatRD(amount) {
  return `RD$${currencyFormatter.format(amount)}`;
}

function formatRDShort(amount) {
  if (amount >= 1000) {
    return `RD$${compactCurrencyFormatter.format(amount)}`;
  }
  return `RD$${amount}`;
}

function parseISODate(iso) {
  const [y, m, d] = iso.split("-").map(Number);
  return new Date(y, m - 1, d);
}

function addDays(date, days) {
  const result = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  result.setDate(result.getDate() + days);
  return result;
}

function formatMDYYYY(date) {
  return `${date.getMonth() + 1}/${date.getDate()}/${date.getFullYear()}`;
}

function toISODate(date) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

const monthYearFormatter = new Intl.DateTimeFormat("es-DO", {
  month: "long",
  year: "numeric",
});

function getEndDate(startISO) {
  // 52 semanas exactas = 364 días (=C5+364 en Excel)
  return addDays(parseISODate(startISO), 364);
}

function getCurrentWeekNumber(startISO) {
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const start = parseISODate(startISO);
  if (today < start) return 0;
  const diffDays = Math.floor((today - start) / (1000 * 60 * 60 * 24));
  return Math.min(TOTAL_WEEKS, Math.floor(diffDays / 7) + 1);
}

function getWeekDateRangeLabel(startISO, weekNumber) {
  const start = addDays(parseISODate(startISO), (weekNumber - 1) * 7);
  const end = addDays(start, 6);
  return `${shortDateFormatter.format(start)} – ${shortDateFormatter.format(end)} ${end.getFullYear()}`;
}

function getAnnualTarget(step) {
  return (TOTAL_WEEKS * (TOTAL_WEEKS + 1) * step) / 2;
}

// Referencias DOM
const el = {
  completedPill: document.getElementById("completedPill"),
  menuBtn: document.getElementById("menuBtn"),
  headerMenu: document.getElementById("headerMenu"),
  storageStatus: document.getElementById("storageStatus"),
  exportExcelBtn: document.getElementById("exportExcelBtn"),
  importExcelBtn: document.getElementById("importExcelBtn"),
  importFileInput: document.getElementById("importFileInput"),
  resetBtn: document.getElementById("resetBtn"),
  startDateBtn: document.getElementById("startDateBtn"),
  startDateValue: document.getElementById("startDateValue"),
  datePopover: document.getElementById("datePopover"),
  dpMonthLabel: document.getElementById("dpMonthLabel"),
  dpPrevBtn: document.getElementById("dpPrevBtn"),
  dpNextBtn: document.getElementById("dpNextBtn"),
  dpGrid: document.getElementById("dpGrid"),
  dpResetBtn: document.getElementById("dpResetBtn"),
  dpTodayBtn: document.getElementById("dpTodayBtn"),
  endDateValue: document.getElementById("endDateValue"),
  currentWeekValue: document.getElementById("currentWeekValue"),
  weeklyStepBtn: document.getElementById("weeklyStepBtn"),
  weeklyStepValue: document.getElementById("weeklyStepValue"),
  annualTarget: document.getElementById("annualTarget"),
  actualTotal: document.getElementById("actualTotal"),
  remainingTotal: document.getElementById("remainingTotal"),
  progressPercent: document.getElementById("progressPercent"),
  progressSummary: document.getElementById("progressSummary"),
  progressTrack: document.getElementById("progressTrack"),
  progressFill: document.getElementById("progressFill"),
  chartContainer: document.getElementById("chartContainer"),
  countAll: document.getElementById("countAll"),
  countPending: document.getElementById("countPending"),
  countDone: document.getElementById("countDone"),
  weeksList: document.getElementById("weeksList"),
  emptyState: document.getElementById("emptyState"),
  nextWeekBtn: document.getElementById("nextWeekBtn"),
  filterButtons: Array.from(document.querySelectorAll(".chip")),
  // Shared backdrop
  sheetBackdrop: document.getElementById("sheetBackdrop"),
  // Week sheet
  editSheet: document.getElementById("editSheet"),
  sheetTitle: document.getElementById("sheetTitle"),
  sheetSubtitle: document.getElementById("sheetSubtitle"),
  closeSheetBtn: document.getElementById("closeSheetBtn"),
  editForm: document.getElementById("editForm"),
  actualInput: document.getElementById("actualInput"),
  usePlannedBtn: document.getElementById("usePlannedBtn"),
  clearAmountBtn: document.getElementById("clearAmountBtn"),
  addButtons: Array.from(document.querySelectorAll("[data-add]")),
  sheetPreview: document.getElementById("sheetPreview"),
  // Weekly step sheet
  stepSheet: document.getElementById("stepSheet"),
  closeStepSheetBtn: document.getElementById("closeStepSheetBtn"),
  stepForm: document.getElementById("stepForm"),
  stepInput: document.getElementById("stepInput"),
  stepPresetButtons: Array.from(document.querySelectorAll("[data-step]")),
  stepPreview: document.getElementById("stepPreview"),
  // Reset confirmation sheet
  resetSheet: document.getElementById("resetSheet"),
  closeResetSheetBtn: document.getElementById("closeResetSheetBtn"),
  cancelResetBtn: document.getElementById("cancelResetBtn"),
  confirmResetZeroBtn: document.getElementById("confirmResetZeroBtn"),
  toast: document.getElementById("toast"),
};

let toastTimer = null;

function showToast(message) {
  el.toast.textContent = message;
  el.toast.classList.remove("hidden");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    el.toast.classList.add("hidden");
  }, 2400);
}

function computeModel() {
  let runningActual = 0;
  let completedCount = 0;
  const annualTarget = getAnnualTarget(state.weeklyStep);
  const currentWeek = getCurrentWeekNumber(state.startDate);

  const enrichedWeeks = state.actuals.map((actual, index) => {
    const number = index + 1;
    const planned = number * state.weeklyStep;
    const plannedCumulative = (number * (number + 1) * state.weeklyStep) / 2;
    const hasEntry = actual !== null;

    if (hasEntry) {
      runningActual += actual;
      completedCount += 1;
    }

    return {
      number,
      planned,
      plannedCumulative,
      actual,
      hasEntry,
      actualCumulative: hasEntry ? runningActual : null,
      isCurrent: number === currentWeek,
    };
  });

  const remaining = Math.max(0, annualTarget - runningActual);
  const progress = annualTarget > 0 ? Math.min(100, (runningActual / annualTarget) * 100) : 0;
  const nextPending = enrichedWeeks.find((w) => !w.hasEntry) || null;

  return {
    annualTarget,
    currentWeek,
    enrichedWeeks,
    actualTotal: runningActual,
    remaining,
    progress,
    completedCount,
    pendingCount: TOTAL_WEEKS - completedCount,
    nextPending,
  };
}

function renderChart(enrichedWeeks, annualTarget) {
  const width = 760;
  const height = 300;
  const pad = { top: 18, right: 16, bottom: 52, left: 74 };
  const plotW = width - pad.left - pad.right;
  const plotH = height - pad.top - pad.bottom;

  const maxActual = enrichedWeeks.reduce(
    (max, w) => (w.actualCumulative !== null && w.actualCumulative > max ? w.actualCumulative : max),
    0
  );
  const rawMax = Math.max(annualTarget, maxActual, 1000);
  const niceStep = rawMax <= 50000 ? 10000 : rawMax <= 200000 ? 20000 : 50000;
  const yMax = Math.ceil(rawMax / niceStep) * niceStep;

  const xPos = (weekNum) => pad.left + ((weekNum - 1) / (TOTAL_WEEKS - 1)) * plotW;
  const yPos = (value) => pad.top + plotH - (value / yMax) * plotH;

  const ySteps = Math.min(8, Math.max(4, Math.round(yMax / niceStep)));
  const gridLines = [];
  for (let i = 0; i <= ySteps; i += 1) {
    const val = (yMax / ySteps) * i;
    const y = yPos(val).toFixed(1);
    gridLines.push(`
      <line x1="${pad.left}" y1="${y}" x2="${width - pad.right}" y2="${y}" stroke="#d9efe7" stroke-width="1" />
      <text x="${pad.left - 8}" y="${Number(y) + 3.5}" text-anchor="end" font-size="10.5" fill="#4b6b63">${formatRDShort(val)}</text>
    `);
  }

  // Todas las semanas (1 a 52) en vertical con buen espaciado estilo Mint
  const axisY = pad.top + plotH;
  const xLabels = enrichedWeeks
    .map((w) => {
      const x = xPos(w.number).toFixed(1);
      const labelY = axisY + 10;
      return `
        <line x1="${x}" y1="${axisY}" x2="${x}" y2="${axisY + 6}" stroke="#8fbdb0" stroke-width="1" />
        <text x="${x}" y="${labelY}" text-anchor="end" dominant-baseline="central" font-size="9" font-weight="600" fill="#4b6b63" transform="rotate(-90 ${x} ${labelY})">${w.number}</text>
      `;
    })
    .join("");

  const plannedPoints = enrichedWeeks
    .map((w) => `${xPos(w.number).toFixed(1)},${yPos(w.plannedCumulative).toFixed(1)}`)
    .join(" ");

  const actualWeeks = enrichedWeeks.filter((w) => w.actualCumulative !== null);
  const actualPoints = actualWeeks
    .map((w) => `${xPos(w.number).toFixed(1)},${yPos(w.actualCumulative).toFixed(1)}`)
    .join(" ");

  const actualDots = actualWeeks
    .map(
      (w) =>
        `<circle cx="${xPos(w.number).toFixed(1)}" cy="${yPos(w.actualCumulative).toFixed(1)}" r="2.8" fill="#00C896" stroke="#ffffff" stroke-width="0.9" />`
    )
    .join("");

  el.chartContainer.innerHTML = `
    <svg viewBox="0 0 ${width} ${height}" role="img" aria-label="Línea de previsto acumulado vs real acumulado">
      ${gridLines.join("")}
      <line x1="${pad.left}" y1="${pad.top + plotH}" x2="${width - pad.right}" y2="${pad.top + plotH}" stroke="#b6dcd0" stroke-width="1" />
      <polyline points="${plannedPoints}" fill="none" stroke="#0D7C6B" stroke-width="2.4" stroke-linejoin="round" stroke-linecap="round" />
      ${
        actualPoints
          ? `<polyline points="${actualPoints}" fill="none" stroke="#00C896" stroke-width="2.4" stroke-linejoin="round" stroke-linecap="round" />${actualDots}`
          : ""
      }
      <line id="chartHoverLine" x1="0" y1="${pad.top}" x2="0" y2="${pad.top + plotH}" stroke="#0D7C6B" stroke-width="1" stroke-dasharray="3 3" opacity="0" />
      <circle id="chartHoverPlanned" cx="0" cy="0" r="4.5" fill="#0D7C6B" stroke="#ffffff" stroke-width="1.5" opacity="0" />
      <circle id="chartHoverActual" cx="0" cy="0" r="4.5" fill="#00C896" stroke="#ffffff" stroke-width="1.5" opacity="0" />
      <rect id="chartHitArea" x="${pad.left}" y="${pad.top}" width="${plotW}" height="${plotH}" fill="transparent" style="cursor: crosshair;" />
      ${xLabels}
      <text x="${pad.left + plotW / 2}" y="${height - 4}" text-anchor="middle" font-size="10" font-weight="700" fill="#133831">Semana</text>
    </svg>
    <div class="chart-tooltip hidden" id="chartTooltip" role="status" aria-live="polite"></div>
  `;

  const svg = el.chartContainer.querySelector("svg");
  const hitArea = el.chartContainer.querySelector("#chartHitArea");
  const hoverLine = el.chartContainer.querySelector("#chartHoverLine");
  const hoverPlanned = el.chartContainer.querySelector("#chartHoverPlanned");
  const hoverActual = el.chartContainer.querySelector("#chartHoverActual");
  const tooltip = el.chartContainer.querySelector("#chartTooltip");

  function hideHover() {
    hoverLine.setAttribute("opacity", "0");
    hoverPlanned.setAttribute("opacity", "0");
    hoverActual.setAttribute("opacity", "0");
    tooltip.classList.add("hidden");
  }

  function showHover(event) {
    const rect = svg.getBoundingClientRect();
    const scaleX = width / rect.width;
    const svgX = (event.clientX - rect.left) * scaleX;
    const ratio = Math.min(1, Math.max(0, (svgX - pad.left) / plotW));
    const weekIndex = Math.round(ratio * (TOTAL_WEEKS - 1));
    const week = enrichedWeeks[weekIndex];
    if (!week) return;

    const cx = xPos(week.number);
    const cyPlanned = yPos(week.plannedCumulative);

    hoverLine.setAttribute("x1", cx.toFixed(1));
    hoverLine.setAttribute("x2", cx.toFixed(1));
    hoverLine.setAttribute("opacity", "0.75");

    hoverPlanned.setAttribute("cx", cx.toFixed(1));
    hoverPlanned.setAttribute("cy", cyPlanned.toFixed(1));
    hoverPlanned.setAttribute("opacity", "1");

    if (week.actualCumulative !== null) {
      hoverActual.setAttribute("cx", cx.toFixed(1));
      hoverActual.setAttribute("cy", yPos(week.actualCumulative).toFixed(1));
      hoverActual.setAttribute("opacity", "1");
    } else {
      hoverActual.setAttribute("opacity", "0");
    }

    tooltip.innerHTML = `
      <div class="chart-tooltip-title">Semana ${week.number}</div>
      <div class="chart-tooltip-date">${getWeekDateRangeLabel(state.startDate, week.number)}</div>
      <div class="chart-tooltip-row">
        <span class="chart-tooltip-label">
          <span class="chart-tooltip-dot chart-tooltip-dot--planned"></span>
          Previsto
        </span>
        <span class="chart-tooltip-val">${formatRD(week.plannedCumulative)}</span>
      </div>
      <div class="chart-tooltip-row">
        <span class="chart-tooltip-label">
          <span class="chart-tooltip-dot chart-tooltip-dot--actual"></span>
          Real
        </span>
        <span class="chart-tooltip-val${week.actualCumulative === null ? " chart-tooltip-val--muted" : ""}">
          ${week.actualCumulative !== null ? formatRD(week.actualCumulative) : "Sin registro"}
        </span>
      </div>
    `;
    tooltip.classList.remove("hidden");

    const containerRect = el.chartContainer.getBoundingClientRect();
    const pointerPxX = (cx / width) * containerRect.width;
    const tipWidth = tooltip.offsetWidth || 176;
    const placeLeft = pointerPxX > containerRect.width - tipWidth - 18;
    const leftPx = placeLeft
      ? Math.max(4, pointerPxX - tipWidth - 12)
      : Math.min(containerRect.width - tipWidth - 4, pointerPxX + 12);
    tooltip.style.left = `${leftPx}px`;
  }

  hitArea.addEventListener("pointermove", showHover);
  hitArea.addEventListener("pointerdown", showHover);
  hitArea.addEventListener("pointerleave", hideHover);
}

function render() {
  const model = computeModel();
  const startDateObj = parseISODate(state.startDate);
  const endDateObj = getEndDate(state.startDate);

  // Parámetros editables y calculados
  el.startDateValue.textContent = `${formatMDYYYY(startDateObj)} ✎`;
  el.endDateValue.textContent = formatMDYYYY(endDateObj);
  el.currentWeekValue.textContent =
    model.currentWeek === 0 ? "0" : `Sem. ${model.currentWeek}`;
  el.weeklyStepValue.textContent = `${formatRD(state.weeklyStep)} ✎`;

  // Resumen superior
  el.annualTarget.textContent = formatRD(model.annualTarget);
  el.actualTotal.textContent = formatRD(model.actualTotal);
  el.remainingTotal.textContent = formatRD(model.remaining);
  el.progressPercent.textContent = `${model.progress.toFixed(2)}%`;
  el.completedPill.textContent = `${model.completedCount} / ${TOTAL_WEEKS} semanas`;
  el.progressSummary.textContent = `${model.completedCount} de ${TOTAL_WEEKS} semanas completadas`;
  el.progressFill.style.width = `${model.progress}%`;
  el.progressTrack.setAttribute("aria-valuenow", model.progress.toFixed(1));

  // Gráfico en vivo
  renderChart(model.enrichedWeeks, model.annualTarget);

  // Contadores de filtros
  el.countAll.textContent = TOTAL_WEEKS;
  el.countPending.textContent = model.pendingCount;
  el.countDone.textContent = model.completedCount;

  // Botón flotante inferior
  if (model.nextPending) {
    el.nextWeekBtn.textContent = `Registrar semana ${model.nextPending.number} • ${formatRD(model.nextPending.planned)}`;
    el.nextWeekBtn.classList.remove("fab-btn--done");
    el.nextWeekBtn.dataset.week = String(model.nextPending.number);
  } else {
    el.nextWeekBtn.textContent = "¡Reto de 52 semanas completado!";
    el.nextWeekBtn.classList.add("fab-btn--done");
    delete el.nextWeekBtn.dataset.week;
  }

  // Filtrado
  const visibleWeeks = model.enrichedWeeks.filter((week) => {
    if (state.filter === "pending") return !week.hasEntry;
    if (state.filter === "done") return week.hasEntry;
    return true;
  });

  el.weeksList.innerHTML = "";
  if (visibleWeeks.length === 0) {
    el.emptyState.classList.remove("hidden");
    return;
  }
  el.emptyState.classList.add("hidden");

  const fragment = document.createDocumentFragment();

  for (const week of visibleWeeks) {
    const li = document.createElement("li");
    const classes = ["matrix-cell"];
    if (week.hasEntry) classes.push("matrix-cell--done");
    if (week.isCurrent) classes.push("matrix-cell--current");
    li.className = classes.join(" ");
    li.dataset.week = String(week.number);
    li.setAttribute("role", "button");
    li.setAttribute("tabindex", "0");
    li.setAttribute(
      "aria-label",
      week.hasEntry
        ? `Semana ${week.number}, ahorrado ${formatRD(week.actual)}, acumulado ${formatRD(week.actualCumulative)}`
        : `Semana ${week.number}, previsto ${formatRD(week.planned)}, pendiente`
    );
    li.title = `${getWeekDateRangeLabel(state.startDate, week.number)} • ${
      week.hasEntry
        ? `Real: ${formatRD(week.actual)} | Acum.: ${formatRD(week.actualCumulative)}`
        : `Previsto acum.: ${formatRD(week.plannedCumulative)}`
    }`;

    const top = document.createElement("div");
    top.className = "matrix-top";

    const weekLabel = document.createElement("span");
    weekLabel.className = "matrix-week";
    weekLabel.textContent = week.isCurrent ? `▸S${week.number}` : `S${week.number}`;
    top.appendChild(weekLabel);

    if (week.hasEntry) {
      const badge = document.createElement("span");
      badge.className = "matrix-status matrix-status--done";
      badge.textContent = "✓";
      badge.setAttribute("aria-hidden", "true");
      top.appendChild(badge);
    } else {
      const quickBtn = document.createElement("button");
      quickBtn.type = "button";
      quickBtn.className = "matrix-status matrix-status--pending";
      quickBtn.textContent = "✓";
      quickBtn.title = `Marcar con ${formatRD(week.planned)}`;
      quickBtn.setAttribute(
        "aria-label",
        `Marcar semana ${week.number} con ${formatRD(week.planned)}`
      );
      quickBtn.addEventListener("click", (event) => {
        event.stopPropagation();
        saveWeekAmount(
          week.number,
          week.planned,
          `Semana ${week.number} registrada • ${formatRD(week.planned)}`
        );
      });
      top.appendChild(quickBtn);
    }

    const plannedEl = document.createElement("div");
    plannedEl.className = "matrix-planned";
    plannedEl.textContent = week.hasEntry
      ? formatRDShort(week.actual)
      : formatRDShort(week.planned);

    const subEl = document.createElement("div");
    subEl.className = "matrix-sub";
    subEl.textContent = week.hasEntry
      ? `Ac. ${compactCurrencyFormatter.format(week.actualCumulative)}`
      : `Pr. ${compactCurrencyFormatter.format(week.plannedCumulative)}`;

    li.append(top, plannedEl, subEl);

    li.addEventListener("click", () => openWeekSheet(week.number));
    li.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        openWeekSheet(week.number);
      }
    });

    fragment.appendChild(li);
  }

  el.weeksList.appendChild(fragment);
}

// ---------- Sheets helpers ----------
function closeAllSheets() {
  state.editingWeek = null;
  state.activeSheet = null;
  el.sheetBackdrop.classList.add("hidden");
  el.editSheet.classList.add("hidden");
  el.stepSheet.classList.add("hidden");
  el.resetSheet.classList.add("hidden");
  el.sheetBackdrop.setAttribute("aria-hidden", "true");
}

function updateWeekSheetPreview() {
  if (state.editingWeek === null) return;
  const raw = el.actualInput.value.trim();
  const parsed = raw === "" ? null : Math.max(0, Number(raw));

  const otherTotal = state.actuals.reduce((sum, val, idx) => {
    if (idx + 1 === state.editingWeek) return sum;
    return sum + (val !== null ? val : 0);
  }, 0);

  const projected = otherTotal + (parsed !== null && !Number.isNaN(parsed) ? parsed : 0);
  el.sheetPreview.innerHTML = `Total acumulado proyectado: <strong>${formatRD(projected)}</strong>`;
}

function openWeekSheet(weekNumber) {
  const planned = weekNumber * state.weeklyStep;
  const currentActual = state.actuals[weekNumber - 1];
  const dateLabel = getWeekDateRangeLabel(state.startDate, weekNumber);

  closeAllSheets();
  state.editingWeek = weekNumber;
  state.activeSheet = "week";

  el.sheetTitle.textContent = `Semana ${weekNumber}`;
  el.sheetSubtitle.textContent = `${dateLabel} • Previsto: ${formatRD(planned)}`;
  el.actualInput.value = currentActual !== null ? String(currentActual) : String(planned);
  el.usePlannedBtn.textContent = `Previsto (${formatRD(planned)})`;

  updateWeekSheetPreview();
  el.sheetBackdrop.classList.remove("hidden");
  el.editSheet.classList.remove("hidden");
  el.sheetBackdrop.setAttribute("aria-hidden", "false");

  requestAnimationFrame(() => {
    el.actualInput.focus();
    el.actualInput.select();
  });
}

function updateStepSheetPreview() {
  const val = Number(el.stepInput.value);
  const valid = !Number.isNaN(val) && val > 0 ? val : 0;
  const total = getAnnualTarget(valid);
  el.stepPreview.innerHTML = `Meta anual prevista: <strong>${formatRD(total)}</strong>`;
}

function openStepSheet() {
  closeAllSheets();
  state.activeSheet = "step";
  el.stepInput.value = String(state.weeklyStep);
  updateStepSheetPreview();

  el.sheetBackdrop.classList.remove("hidden");
  el.stepSheet.classList.remove("hidden");
  el.sheetBackdrop.setAttribute("aria-hidden", "false");

  requestAnimationFrame(() => {
    el.stepInput.focus();
    el.stepInput.select();
  });
}

function updateStorageStatus() {
  if (!el.storageStatus) return;
  if (!state.updatedAt) {
    el.storageStatus.innerHTML =
      '<span class="storage-dot" aria-hidden="true"></span>Guardado automáticamente en este dispositivo';
    return;
  }
  const time = new Intl.DateTimeFormat("es-DO", {
    hour: "2-digit",
    minute: "2-digit",
  }).format(new Date(state.updatedAt));
  el.storageStatus.innerHTML = `<span class="storage-dot" aria-hidden="true"></span>Guardado en el dispositivo (${time})`;
}

function saveWeekAmount(weekNumber, amount, customMessage) {
  state.actuals[weekNumber - 1] = amount;
  persistState();
  render();

  if (customMessage) {
    showToast(customMessage);
  } else if (amount === null) {
    showToast(`Semana ${weekNumber} marcada como pendiente`);
  } else {
    showToast(`Semana ${weekNumber} guardada • ${formatRD(amount)}`);
  }
}

// ---------- Date Picker Mint ----------
function renderDatePicker() {
  const viewDate = new Date(state.dpYear, state.dpMonth, 1);
  el.dpMonthLabel.textContent = monthYearFormatter.format(viewDate);

  const now = new Date();
  const todayISO = toISODate(now);

  // Semana comienza el lunes (0 = lunes ... 6 = domingo)
  const firstDayOffset = (viewDate.getDay() + 6) % 7;
  const gridStart = new Date(state.dpYear, state.dpMonth, 1 - firstDayOffset);

  el.dpGrid.innerHTML = "";
  const fragment = document.createDocumentFragment();

  for (let i = 0; i < 42; i += 1) {
    const cellDate = new Date(
      gridStart.getFullYear(),
      gridStart.getMonth(),
      gridStart.getDate() + i
    );
    const iso = toISODate(cellDate);
    const isOtherMonth = cellDate.getMonth() !== state.dpMonth;
    const isSelected = iso === state.startDate;
    const isToday = iso === todayISO;

    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "dp-day";
    if (isOtherMonth) btn.classList.add("dp-day--muted");
    if (isToday && !isSelected) btn.classList.add("dp-day--today");
    if (isSelected) btn.classList.add("dp-day--selected");
    btn.textContent = String(cellDate.getDate());
    btn.setAttribute("aria-label", formatMDYYYY(cellDate));
    btn.addEventListener("click", () => selectStartDate(iso));
    fragment.appendChild(btn);
  }

  el.dpGrid.appendChild(fragment);
}

function openDatePicker() {
  const current = parseISODate(state.startDate);
  state.dpYear = current.getFullYear();
  state.dpMonth = current.getMonth();
  state.datePickerOpen = true;
  renderDatePicker();
  el.datePopover.classList.remove("hidden");
  el.startDateBtn.setAttribute("aria-expanded", "true");
}

function closeDatePicker() {
  state.datePickerOpen = false;
  el.datePopover.classList.add("hidden");
  el.startDateBtn.setAttribute("aria-expanded", "false");
}

function selectStartDate(iso) {
  state.startDate = iso;
  persistState();
  closeDatePicker();
  render();
  const weekNow = getCurrentWeekNumber(state.startDate);
  showToast(
    weekNow === 0
      ? "Fecha actualizada • El reto aún no inicia"
      : `Fecha actualizada • Semana actual: ${weekNow}`
  );
}

// ---------- Event listeners ----------
el.startDateBtn.addEventListener("click", (event) => {
  event.stopPropagation();
  if (state.datePickerOpen) {
    closeDatePicker();
  } else {
    openDatePicker();
  }
});

el.datePopover.addEventListener("click", (event) => {
  event.stopPropagation();
});

el.dpPrevBtn.addEventListener("click", () => {
  state.dpMonth -= 1;
  if (state.dpMonth < 0) {
    state.dpMonth = 11;
    state.dpYear -= 1;
  }
  renderDatePicker();
});

el.dpNextBtn.addEventListener("click", () => {
  state.dpMonth += 1;
  if (state.dpMonth > 11) {
    state.dpMonth = 0;
    state.dpYear += 1;
  }
  renderDatePicker();
});

el.dpResetBtn.addEventListener("click", () => {
  selectStartDate("2027-01-01");
});

el.dpTodayBtn.addEventListener("click", () => {
  selectStartDate(toISODate(new Date()));
});

document.addEventListener("click", (event) => {
  if (
    state.datePickerOpen &&
    !el.datePopover.contains(event.target) &&
    !el.startDateBtn.contains(event.target)
  ) {
    closeDatePicker();
  }
});

el.weeklyStepBtn.addEventListener("click", openStepSheet);
el.closeStepSheetBtn.addEventListener("click", closeAllSheets);
el.stepInput.addEventListener("input", updateStepSheetPreview);

el.stepPresetButtons.forEach((btn) => {
  btn.addEventListener("click", () => {
    el.stepInput.value = btn.dataset.step;
    updateStepSheetPreview();
  });
});

el.stepForm.addEventListener("submit", (event) => {
  event.preventDefault();
  const value = Number(el.stepInput.value);
  if (Number.isNaN(value) || value <= 0) {
    el.stepInput.focus();
    return;
  }
  state.weeklyStep = Math.round(value * 100) / 100;
  persistState();
  closeAllSheets();
  render();
  showToast(`Ahorro semanal: ${formatRD(state.weeklyStep)}`);
});

el.filterButtons.forEach((btn) => {
  btn.addEventListener("click", () => {
    state.filter = btn.dataset.filter;
    el.filterButtons.forEach((b) => {
      const isActive = b === btn;
      b.classList.toggle("chip--active", isActive);
      b.setAttribute("aria-selected", String(isActive));
    });
    render();
  });
});

el.nextWeekBtn.addEventListener("click", () => {
  const targetWeek = Number(el.nextWeekBtn.dataset.week);
  if (!targetWeek) return;
  openWeekSheet(targetWeek);
});

el.closeSheetBtn.addEventListener("click", closeAllSheets);
el.sheetBackdrop.addEventListener("click", closeAllSheets);

document.addEventListener("keydown", (event) => {
  if (event.key === "Escape") {
    closeHeaderMenu();
    if (state.datePickerOpen) closeDatePicker();
    if (state.activeSheet !== null) closeAllSheets();
  }
});

el.actualInput.addEventListener("input", updateWeekSheetPreview);

el.usePlannedBtn.addEventListener("click", () => {
  if (state.editingWeek === null) return;
  el.actualInput.value = String(state.editingWeek * state.weeklyStep);
  updateWeekSheetPreview();
});

el.addButtons.forEach((btn) => {
  btn.addEventListener("click", () => {
    const delta = Number(btn.dataset.add);
    const current = Number(el.actualInput.value) || 0;
    el.actualInput.value = String(Math.round((current + delta) * 100) / 100);
    updateWeekSheetPreview();
  });
});

el.clearAmountBtn.addEventListener("click", () => {
  if (state.editingWeek === null) return;
  const weekNumber = state.editingWeek;
  closeAllSheets();
  saveWeekAmount(weekNumber, null);
});

el.editForm.addEventListener("submit", (event) => {
  event.preventDefault();
  if (state.editingWeek === null) return;

  const weekNumber = state.editingWeek;
  const raw = el.actualInput.value.trim();

  if (raw === "") {
    closeAllSheets();
    saveWeekAmount(weekNumber, null);
    return;
  }

  const value = Number(raw);
  if (Number.isNaN(value) || value < 0) {
    el.actualInput.focus();
    return;
  }

  closeAllSheets();
  saveWeekAmount(weekNumber, Math.round(value * 100) / 100);
});

// ---------- Exportar Excel (.xlsx real con estilo Mint, sin dependencias) ----------
function dateToExcelSerial(date) {
  const utc = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate());
  return Math.round(utc / 86400000) + 25569;
}

function xmlEscape(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i += 1) {
    c ^= bytes[i];
    for (let j = 0; j < 8; j += 1) {
      c = (c >>> 1) ^ (c & 1 ? 0xedb88320 : 0);
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function buildZip(files) {
  const encoder = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const file of files) {
    const nameBytes = encoder.encode(file.name);
    const dataBytes = encoder.encode(file.content);
    const crc = crc32(dataBytes);

    // Local file header (30 bytes + name)
    const lh = new Uint8Array(30 + nameBytes.length);
    const lhv = new DataView(lh.buffer);
    lhv.setUint32(0, 0x04034b50, true);
    lhv.setUint16(4, 20, true); // version needed
    lhv.setUint16(6, 0, true); // flags
    lhv.setUint16(8, 0, true); // compression: STORE (0)
    lhv.setUint16(10, 0, true); // mod time
    lhv.setUint16(12, 0x5421, true); // mod date
    lhv.setUint32(14, crc, true);
    lhv.setUint32(18, dataBytes.length, true);
    lhv.setUint32(22, dataBytes.length, true);
    lhv.setUint16(26, nameBytes.length, true);
    lhv.setUint16(28, 0, true);
    lh.set(nameBytes, 30);

    localParts.push(lh, dataBytes);

    // Central directory header (46 bytes + name)
    const cd = new Uint8Array(46 + nameBytes.length);
    const cdv = new DataView(cd.buffer);
    cdv.setUint32(0, 0x02014b50, true);
    cdv.setUint16(4, 20, true);
    cdv.setUint16(6, 20, true);
    cdv.setUint16(8, 0, true);
    cdv.setUint16(10, 0, true);
    cdv.setUint16(12, 0, true);
    cdv.setUint16(14, 0x5421, true);
    cdv.setUint32(16, crc, true);
    cdv.setUint32(20, dataBytes.length, true);
    cdv.setUint32(24, dataBytes.length, true);
    cdv.setUint16(28, nameBytes.length, true);
    cdv.setUint16(30, 0, true);
    cdv.setUint16(32, 0, true);
    cdv.setUint16(34, 0, true);
    cdv.setUint16(36, 0, true);
    cdv.setUint32(38, 0, true);
    cdv.setUint32(42, offset, true);
    cd.set(nameBytes, 46);

    centralParts.push(cd);
    offset += lh.length + dataBytes.length;
  }

  const centralSize = centralParts.reduce((sum, p) => sum + p.length, 0);
  const eocd = new Uint8Array(22);
  const eocdv = new DataView(eocd.buffer);
  eocdv.setUint32(0, 0x06054b50, true);
  eocdv.setUint16(4, 0, true);
  eocdv.setUint16(6, 0, true);
  eocdv.setUint16(8, files.length, true);
  eocdv.setUint16(10, files.length, true);
  eocdv.setUint32(12, centralSize, true);
  eocdv.setUint32(16, offset, true);
  eocdv.setUint16(20, 0, true);

  return new Blob([...localParts, ...centralParts, eocd], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}

function inlineStrCell(ref, styleIdx, text) {
  return `<c r="${ref}" s="${styleIdx}" t="inlineStr"><is><t>${xmlEscape(text)}</t></is></c>`;
}

function exportToXlsx() {
  const model = computeModel();
  const startDateObj = parseISODate(state.startDate);
  const endDateObj = getEndDate(state.startDate);
  const startSerial = dateToExcelSerial(startDateObj);
  const endSerial = dateToExcelSerial(endDateObj);

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`;

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="RETO 52 SEMANAS" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`;

  const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  // Estilos con paleta Mint (#0D7C6B, #E5FBF3, #C5E5D9, #102A25)
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="[$RD$]#,##0.00"/>
  </numFmts>
  <fonts count="5">
    <font><sz val="11"/><color rgb="FF102A25"/><name val="Calibri"/></font>
    <font><b/><sz val="18"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF102A25"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF09594C"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0D7C6B"/><bgColor rgb="FF0D7C6B"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE5FBF3"/><bgColor rgb="FFE5FBF3"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFC5E5D9"/></left>
      <right style="thin"><color rgb="FFC5E5D9"/></right>
      <top style="thin"><color rgb="FFC5E5D9"/></top>
      <bottom style="thin"><color rgb="FFC5E5D9"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="12">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="14" fontId="3" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="3" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="4" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="10" fontId="3" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;

  const rowsXml = [];
  rowsXml.push(`<row r="2" ht="22" customHeight="1">${inlineStrCell("B2", 1, "RETO AHORRO 52 SEMANAS")}<c r="C2" s="1"/><c r="D2" s="1"/><c r="E2" s="1"/><c r="F2" s="1"/></row>`);
  rowsXml.push(`<row r="3" ht="20" customHeight="1"><c r="B3" s="1"/><c r="C3" s="1"/><c r="D3" s="1"/><c r="E3" s="1"/><c r="F3" s="1"/></row>`);

  // Parámetros y resumen KPI
  rowsXml.push(
    `<row r="5" ht="20" customHeight="1">${inlineStrCell("B5", 2, "Fecha inicial")}<c r="C5" s="4"><v>${startSerial}</v></c>${inlineStrCell("E5", 2, "Previsto anual")}<c r="F5" s="6"><f>D62</f><v>${model.annualTarget}</v></c></row>`
  );
  rowsXml.push(
    `<row r="6" ht="20" customHeight="1">${inlineStrCell("B6", 2, "Fecha final")}<c r="C6" s="4"><f>C5+364</f><v>${endSerial}</v></c>${inlineStrCell("E6", 2, "Real acumulado")}<c r="F6" s="7"><f>SUM(E11:E62)</f><v>${model.actualTotal}</v></c></row>`
  );
  rowsXml.push(
    `<row r="7" ht="20" customHeight="1">${inlineStrCell("B7", 2, "Semana actual")}<c r="C7" s="5"><f>IF(TODAY()&lt;C5,0,MIN(52,INT((TODAY()-C5)/7)+1))</f><v>${model.currentWeek}</v></c>${inlineStrCell("E7", 2, "% de avance")}<c r="F7" s="8"><f>IFERROR(F6/F5,0)</f><v>${model.annualTarget > 0 ? model.actualTotal / model.annualTarget : 0}</v></c></row>`
  );
  rowsXml.push(
    `<row r="8" ht="20" customHeight="1">${inlineStrCell("B8", 2, "Ahorro semanal")}<c r="C8" s="6"><v>${state.weeklyStep}</v></c>${inlineStrCell("E8", 2, "Faltante")}<c r="F8" s="6"><f>F5-F6</f><v>${model.remaining}</v></c></row>`
  );

  // Encabezado de tabla
  rowsXml.push(
    `<row r="10" ht="22" customHeight="1">${inlineStrCell("B10", 3, "Semana")}${inlineStrCell("C10", 3, "Ahorro previsto")}${inlineStrCell("D10", 3, "Previsto acumulado")}${inlineStrCell("E10", 3, "Real ahorrado")}${inlineStrCell("F10", 3, "Real acumulado")}</row>`
  );

  // Filas 11 a 62 (52 semanas con fórmulas reales y franjas #E5FBF3 / #FFFFFF)
  for (const w of model.enrichedWeeks) {
    const r = 10 + w.number;
    const isAlt = w.number % 2 === 1;
    const wkStyle = isAlt ? 9 : 5;
    const moneyStyle = isAlt ? 10 : 11;

    const colB = `<c r="B${r}" s="${wkStyle}"><v>${w.number}</v></c>`;
    const colC =
      w.number === 1
        ? `<c r="C${r}" s="${moneyStyle}"><f>C8</f><v>${w.planned}</v></c>`
        : `<c r="C${r}" s="${moneyStyle}"><f>$C$8+C${r - 1}</f><v>${w.planned}</v></c>`;
    const colD =
      w.number === 1
        ? `<c r="D${r}" s="${moneyStyle}"><f>C${r}</f><v>${w.plannedCumulative}</v></c>`
        : `<c r="D${r}" s="${moneyStyle}"><f>C${r}+D${r - 1}</f><v>${w.plannedCumulative}</v></c>`;
    const colE =
      w.actual !== null
        ? `<c r="E${r}" s="${moneyStyle}"><v>${w.actual}</v></c>`
        : `<c r="E${r}" s="${moneyStyle}"/>`;
    const colF =
      w.actual !== null
        ? `<c r="F${r}" s="${moneyStyle}"><f>IF(E${r}="","",SUM($E$11:E${r}))</f><v>${w.actualCumulative}</v></c>`
        : `<c r="F${r}" s="${moneyStyle}"><f>IF(E${r}="","",SUM($E$11:E${r}))</f></c>`;

    rowsXml.push(`<row r="${r}" ht="18" customHeight="1">${colB}${colC}${colD}${colE}${colF}</row>`);
  }

  const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews>
    <sheetView showGridLines="0" workbookViewId="0"/>
  </sheetViews>
  <cols>
    <col min="1" max="1" width="3" customWidth="1"/>
    <col min="2" max="2" width="16" customWidth="1"/>
    <col min="3" max="3" width="18" customWidth="1"/>
    <col min="4" max="4" width="21" customWidth="1"/>
    <col min="5" max="5" width="18" customWidth="1"/>
    <col min="6" max="6" width="20" customWidth="1"/>
  </cols>
  <sheetData>
    ${rowsXml.join("")}
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="B2:F3"/>
  </mergeCells>
</worksheet>`;

  const blob = buildZip([
    { name: "[Content_Types].xml", content: contentTypesXml },
    { name: "_rels/.rels", content: relsXml },
    { name: "xl/workbook.xml", content: workbookXml },
    { name: "xl/_rels/workbook.xml.rels", content: workbookRelsXml },
    { name: "xl/styles.xml", content: stylesXml },
    { name: "xl/worksheets/sheet1.xml", content: sheetXml },
  ]);

  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "reto-ahorro-52-semanas.xlsx";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
  showToast("Excel (.xlsx) exportado correctamente");
}

function openResetSheet() {
  closeAllSheets();
  state.activeSheet = "reset";
  el.sheetBackdrop.classList.remove("hidden");
  el.resetSheet.classList.remove("hidden");
  el.sheetBackdrop.setAttribute("aria-hidden", "false");
}

function resetToZero() {
  state.startDate = DEFAULT_START_DATE;
  state.weeklyStep = DEFAULT_WEEKLY_STEP;
  state.actuals = Array(TOTAL_WEEKS).fill(null);
  state.filter = "all";
  syncFilterChips();
  persistState();
  closeAllSheets();
  render();
  showToast("Todos los registros borrados (RD$0.00)");
}

function syncFilterChips() {
  el.filterButtons.forEach((b) => {
    const isActive = b.dataset.filter === state.filter;
    b.classList.toggle("chip--active", isActive);
    b.setAttribute("aria-selected", String(isActive));
  });
}

el.closeResetSheetBtn.addEventListener("click", closeAllSheets);
el.cancelResetBtn.addEventListener("click", closeAllSheets);
el.confirmResetZeroBtn.addEventListener("click", resetToZero);

// ---------- Menú superior + Importar / Exportar Excel (.xlsx) ----------
function closeHeaderMenu() {
  el.headerMenu.classList.add("hidden");
  el.menuBtn.setAttribute("aria-expanded", "false");
}

function toggleHeaderMenu() {
  const isOpen = !el.headerMenu.classList.contains("hidden");
  if (isOpen) {
    closeHeaderMenu();
  } else {
    closeDatePicker();
    el.headerMenu.classList.remove("hidden");
    el.menuBtn.setAttribute("aria-expanded", "true");
  }
}

el.menuBtn.addEventListener("click", (event) => {
  event.stopPropagation();
  toggleHeaderMenu();
});

el.headerMenu.addEventListener("click", (event) => {
  event.stopPropagation();
});

document.addEventListener("click", (event) => {
  if (
    !el.headerMenu.classList.contains("hidden") &&
    !el.headerMenu.contains(event.target) &&
    !el.menuBtn.contains(event.target)
  ) {
    closeHeaderMenu();
  }
});

function excelSerialToISO(serial) {
  const num = Number(serial);
  if (!Number.isFinite(num) || num <= 0) return null;
  const date = new Date(Math.round((num - 25569) * 86400000));
  const y = date.getUTCFullYear();
  const m = String(date.getUTCMonth() + 1).padStart(2, "0");
  const d = String(date.getUTCDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

async function inflateRaw(compressedBytes) {
  if (typeof DecompressionStream === "undefined") {
    throw new Error("Tu navegador no soporta archivos Excel comprimidos.");
  }
  const ds = new DecompressionStream("deflate-raw");
  const writer = ds.writable.getWriter();
  writer.write(compressedBytes);
  writer.close();
  const response = new Response(ds.readable);
  const buffer = await response.arrayBuffer();
  return new Uint8Array(buffer);
}

async function readZipEntries(arrayBuffer) {
  const bytes = new Uint8Array(arrayBuffer);
  const view = new DataView(arrayBuffer);
  const decoder = new TextDecoder();

  // Buscar End of Central Directory (0x06054b50) desde el final
  let eocdOffset = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65558); i -= 1) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) {
    throw new Error("El archivo no es un Excel (.xlsx) válido.");
  }

  const totalEntries = view.getUint16(eocdOffset + 10, true);
  let cdOffset = view.getUint32(eocdOffset + 16, true);
  const entries = new Map();

  for (let i = 0; i < totalEntries; i += 1) {
    if (view.getUint32(cdOffset, true) !== 0x02014b50) break;
    const method = view.getUint16(cdOffset + 10, true);
    const compSize = view.getUint32(cdOffset + 20, true);
    const nameLen = view.getUint16(cdOffset + 28, true);
    const extraLen = view.getUint16(cdOffset + 30, true);
    const commentLen = view.getUint16(cdOffset + 32, true);
    const localHeaderOffset = view.getUint32(cdOffset + 42, true);

    const name = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
    cdOffset += 46 + nameLen + extraLen + commentLen;

    if (name !== "xl/worksheets/sheet1.xml" && name !== "xl/sharedStrings.xml") {
      continue;
    }

    const lhNameLen = view.getUint16(localHeaderOffset + 26, true);
    const lhExtraLen = view.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
    const compSlice = bytes.subarray(dataStart, dataStart + compSize);

    let outBytes;
    if (method === 0) {
      outBytes = compSlice;
    } else if (method === 8) {
      outBytes = await inflateRaw(compSlice);
    } else {
      throw new Error("Método de compresión no soportado en el archivo.");
    }

    entries.set(name, decoder.decode(outBytes));
  }

  return entries;
}

async function importFromXlsxFile(file) {
  try {
    const buffer = await file.arrayBuffer();
    const entries = await readZipEntries(buffer);
    const sheetXml = entries.get("xl/worksheets/sheet1.xml");
    if (!sheetXml) {
      throw new Error("No se encontró la hoja principal del reto.");
    }

    const parser = new DOMParser();
    const sheetDoc = parser.parseFromString(sheetXml, "application/xml");
    const cells = sheetDoc.getElementsByTagName("c");
    const cellValues = new Map();

    for (let i = 0; i < cells.length; i += 1) {
      const cell = cells[i];
      const ref = cell.getAttribute("r");
      if (!ref) continue;
      const vNode = cell.getElementsByTagName("v")[0];
      if (!vNode || vNode.textContent.trim() === "") continue;
      cellValues.set(ref, vNode.textContent.trim());
    }

    // Leer Fecha inicial (C5) si existe y es serial válido
    const c5 = cellValues.get("C5");
    if (c5 !== undefined) {
      const parsedISO = excelSerialToISO(c5);
      if (parsedISO && /^\d{4}-\d{2}-\d{2}$/.test(parsedISO)) {
        state.startDate = parsedISO;
      }
    }

    // Leer Ahorro semanal base (C8) si existe y es válido
    const c8 = cellValues.get("C8");
    if (c8 !== undefined) {
      const parsedStep = Number(c8);
      if (Number.isFinite(parsedStep) && parsedStep > 0) {
        state.weeklyStep = Math.round(parsedStep * 100) / 100;
      }
    }

    // Leer Real ahorrado de las 52 semanas (E11:E62)
    const nextActuals = Array(TOTAL_WEEKS).fill(null);
    let loadedCount = 0;
    for (let w = 1; w <= TOTAL_WEEKS; w += 1) {
      const ref = `E${10 + w}`;
      const raw = cellValues.get(ref);
      if (raw !== undefined) {
        const num = Number(raw);
        if (Number.isFinite(num) && num >= 0) {
          nextActuals[w - 1] = Math.round(num * 100) / 100;
          loadedCount += 1;
        }
      }
    }

    state.actuals = nextActuals;
    persistState();
    render();
    showToast(`Excel importado • ${loadedCount} semanas con registro`);
  } catch (error) {
    showToast(error.message || "No se pudo leer el archivo Excel");
  }
}

el.exportExcelBtn.addEventListener("click", () => {
  closeHeaderMenu();
  exportToXlsx();
});

el.importExcelBtn.addEventListener("click", () => {
  closeHeaderMenu();
  el.importFileInput.value = "";
  el.importFileInput.click();
});

el.importFileInput.addEventListener("change", () => {
  const file = el.importFileInput.files && el.importFileInput.files[0];
  if (!file) return;
  importFromXlsxFile(file);
});

el.resetBtn.addEventListener("click", () => {
  closeHeaderMenu();
  openResetSheet();
});

// ---------- PWA: Service Worker ----------
if ("serviceWorker" in navigator && window.location.protocol !== "file:") {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("./sw.js").catch(() => {
      // Silenciar si el entorno no permite Service Worker
    });
  });
}

// Inicializar interfaz
updateStorageStatus();
render();
