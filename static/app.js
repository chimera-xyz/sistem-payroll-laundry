const state = {
  report: null,
  absentDates: [],
  outputFormat: "docx",
  generating: false,
};

const $ = (id) => document.getElementById(id);

const fields = {
  employee: $("employee"),
  role: $("role"),
  kgRate: $("kgRate"),
  pcsRate: $("pcsRate"),
  mealRate: $("mealRate"),
  weeklyOff: $("weeklyOff"),
  absentDate: $("absentDate"),
};

function rupiah(value) {
  const number = Number.isFinite(value) ? value : 0;
  return `Rp ${Math.round(number).toLocaleString("id-ID")}`;
}

function parseISO(value) {
  const [year, month, day] = value.split("-").map(Number);
  return new Date(year, month - 1, day);
}

function isoDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function displayDate(value) {
  const date = typeof value === "string" ? parseISO(value) : value;
  return date.toLocaleDateString("id-ID", {
    day: "numeric",
    month: "long",
    year: "numeric",
  });
}

function periodDays(startISO, endISO) {
  const start = parseISO(startISO);
  const end = parseISO(endISO);
  return Math.round((end - start) / 86400000) + 1;
}

function sundayDates(startISO, endISO) {
  if (!startISO || !endISO) return [];
  const result = [];
  const cursor = parseISO(startISO);
  const end = parseISO(endISO);
  while (cursor <= end) {
    if (cursor.getDay() === 0) result.push(isoDate(cursor));
    cursor.setDate(cursor.getDate() + 1);
  }
  return result;
}

function numeric(id) {
  return Number($(id).value || 0);
}

function payroll() {
  const report = state.report;
  if (!report) {
    return {
      ready: false,
      kg: 0,
      pcs: 0,
      totalOrders: 0,
      periodDisplay: "-",
      periodDays: 0,
      weeklyOffDates: [],
      mealDays: 0,
      kgPay: 0,
      pcsPay: 0,
      mealPay: 0,
      total: 0,
    };
  }

  const weeklyOffDates = fields.weeklyOff.checked
    ? sundayDates(report.startDate, report.endDate)
    : [];
  const unpaid = new Set(weeklyOffDates);
  state.absentDates.forEach((date) => unpaid.add(date));

  const days = periodDays(report.startDate, report.endDate);
  const mealDays = Math.max(0, days - unpaid.size);
  const kg = Number(report.totalKg || 0);
  const pcs = Number(report.totalPcs || 0);
  const kgRate = numeric("kgRate");
  const pcsRate = numeric("pcsRate");
  const mealRate = numeric("mealRate");
  const kgPay = kg * kgRate;
  const pcsPay = pcs * pcsRate;
  const mealPay = mealDays * mealRate;

  return {
    ready: true,
    kg,
    pcs,
    kgRate,
    pcsRate,
    mealRate,
    totalOrders: report.totalOrders,
    periodDisplay: report.periodDisplay,
    periodDays: days,
    weeklyOffDates,
    mealDays,
    kgPay,
    pcsPay,
    mealPay,
    total: kgPay + pcsPay + mealPay,
  };
}

function setStatus(text, ready = false) {
  $("appStatus").lastChild.textContent = ` ${text}`;
  $("appStatus").classList.toggle("ready", ready);
}

function renderStats() {
  const stats = $("reportStats").querySelectorAll("strong");
  if (!state.report) {
    stats[0].textContent = "-";
    stats[1].textContent = "-";
    stats[2].textContent = "-";
    stats[3].textContent = "-";
    return;
  }
  stats[0].textContent = state.report.periodDisplay;
  stats[1].textContent = `${state.report.totalKg} KG`;
  stats[2].textContent = `${state.report.totalPcs} PCS`;
  stats[3].textContent = state.report.totalOrders;
}

function renderAbsences() {
  const wrap = $("absentChips");
  wrap.innerHTML = "";
  if (!state.absentDates.length) {
    const empty = document.createElement("span");
    empty.className = "weekly-list";
    empty.textContent = "Belum ada absen";
    wrap.appendChild(empty);
    return;
  }
  state.absentDates.forEach((date) => {
    const chip = document.createElement("span");
    chip.className = "chip";
    chip.innerHTML = `${displayDate(date)} <button type="button" aria-label="Hapus ${displayDate(date)}">x</button>`;
    chip.querySelector("button").addEventListener("click", () => {
      state.absentDates = state.absentDates.filter((item) => item !== date);
      update();
    });
    wrap.appendChild(chip);
  });
}

function renderWeeklyList(calc) {
  if (!state.report) {
    $("weeklyList").textContent = "-";
    return;
  }
  if (!fields.weeklyOff.checked) {
    $("weeklyList").textContent = "Tidak ada libur mingguan";
    return;
  }
  $("weeklyList").textContent = calc.weeklyOffDates.map(displayDate).join(", ") || "-";
}

function renderCalculation(calc) {
  $("kgFormula").textContent = calc.ready ? `${calc.kg} KG x ${rupiah(calc.kgRate)}` : "-";
  $("pcsFormula").textContent = calc.ready ? `${calc.pcs} PCS x ${rupiah(calc.pcsRate)}` : "-";
  $("mealFormula").textContent = calc.ready ? `${calc.mealDays} hari x ${rupiah(calc.mealRate)}` : "-";
  $("kgPay").textContent = calc.ready ? rupiah(calc.kgPay) : "-";
  $("pcsPay").textContent = calc.ready ? rupiah(calc.pcsPay) : "-";
  $("mealPay").textContent = calc.ready ? rupiah(calc.mealPay) : "-";
  $("totalPay").textContent = calc.ready ? rupiah(calc.total) : "-";

  if (!calc.ready) {
    $("daySummary").textContent = "-";
  } else {
    const off = calc.weeklyOffDates.length;
    const absent = state.absentDates.length;
    $("daySummary").textContent = `${calc.periodDays} hari - ${off} Minggu - ${absent} absen`;
  }
}

function renderPreview(calc) {
  $("paperEmployee").textContent = fields.employee.value || "Woko";
  $("paperRole").textContent = fields.role.value || "Karyawan Laundry";
  $("paperPeriod").textContent = calc.ready ? `Periode: ${calc.periodDisplay}` : "Periode: -";
  $("paperKg").textContent = calc.ready ? rupiah(calc.kgPay) : "-";
  $("paperPcs").textContent = calc.ready ? rupiah(calc.pcsPay) : "-";
  $("paperMeal").textContent = calc.ready ? rupiah(calc.mealPay) : "-";
  $("paperTotal").textContent = calc.ready ? rupiah(calc.total) : "-";

  if (!calc.ready) {
    $("paperNote").textContent = "Upload PDF untuk mulai menghitung.";
    $("previewStatus").textContent = "Siap setelah PDF kebaca";
    return;
  }

  const weeklyText = calc.weeklyOffDates.length
    ? `${calc.weeklyOffDates.length} hari Minggu`
    : "tanpa libur Minggu";
  const absentText = state.absentDates.length
    ? `absen ${state.absentDates.map(displayDate).join(", ")}`
    : "tanpa absen tambahan";
  $("paperNote").textContent = `Total ${calc.kg} KG, ${calc.pcs} PCS, ${calc.totalOrders} order. Uang makan ${calc.mealDays} hari dari ${calc.periodDays} hari, dikurangi ${weeklyText} dan ${absentText}.`;
  $("previewStatus").textContent = "Siap generate";
}

function renderGenerateState(calc) {
  $("generateBtn").disabled = !calc.ready || state.generating;
  $("readyBadge").textContent = calc.ready ? "Siap generate" : "Menunggu PDF";
  $("readyBadge").classList.toggle("good", calc.ready);
}

function update() {
  const calc = payroll();
  renderStats();
  renderWeeklyList(calc);
  renderAbsences();
  renderCalculation(calc);
  renderPreview(calc);
  renderGenerateState(calc);
  if (calc.ready) setStatus("Siap generate", true);
}

async function parseReport(file) {
  const formData = new FormData();
  formData.append("report", file);
  setStatus("Membaca PDF", false);
  $("reportBadge").textContent = "Memproses";
  $("dropTitle").textContent = file.name;
  $("dropMeta").textContent = "Mendeteksi total KG, PCS, order, dan periode";

  const response = await fetch("/api/parse-report", {
    method: "POST",
    body: formData,
  });
  const data = await response.json();
  if (!data.ok) throw new Error(data.error || "PDF gagal dibaca.");

  state.report = data;
  state.absentDates = [];
  fields.absentDate.min = data.startDate;
  fields.absentDate.max = data.endDate;
  fields.absentDate.value = "";
  $("reportBadge").textContent = "PDF kebaca";
  $("reportBadge").classList.add("good");
  $("dropMeta").textContent = `${data.totalOrders} order | ${data.totalKg} KG | ${data.totalPcs} PCS`;
  $("downloadLink").classList.add("hidden");
  $("resultBox").classList.add("hidden");
  update();
}

function addAbsentDate() {
  const value = fields.absentDate.value;
  if (!value || !state.report) return;
  const start = state.report.startDate;
  const end = state.report.endDate;
  if (value < start || value > end) return;
  if (!state.absentDates.includes(value)) {
    state.absentDates.push(value);
    state.absentDates.sort();
  }
  fields.absentDate.value = "";
  update();
}

function payloadForGenerate() {
  const calc = payroll();
  return {
    company: "SULTAN LAUNDRY",
    employee: fields.employee.value || "Woko",
    role: fields.role.value || "Karyawan Laundry",
    source: state.report.source,
    startDate: state.report.startDate,
    endDate: state.report.endDate,
    totalOrders: state.report.totalOrders,
    totalKg: state.report.totalKg,
    totalPcs: state.report.totalPcs,
    kgRate: calc.kgRate,
    pcsRate: calc.pcsRate,
    mealRate: calc.mealRate,
    weeklyOffEnabled: fields.weeklyOff.checked,
    absentDates: state.absentDates,
    outputFormat: state.outputFormat,
  };
}

async function generateSlip() {
  if (!state.report || state.generating) return;
  state.generating = true;
  $("generateBtn").innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v3"/><path d="M12 18v3"/><path d="M3 12h3"/><path d="M18 12h3"/></svg> Membuat slip';
  $("downloadLink").classList.add("hidden");
  $("resultBox").classList.add("hidden");
  setStatus("Generate slip", false);
  update();

  try {
    const response = await fetch("/api/generate-slip", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payloadForGenerate()),
    });
    const data = await response.json();
    if (!data.ok) throw new Error(data.error || "Slip gagal dibuat.");

    $("downloadLink").href = data.downloadUrl;
    $("downloadLink").setAttribute("download", data.fileName);
    $("downloadLink").classList.remove("hidden");
    $("resultTitle").textContent = `${data.format.toUpperCase()} siap`;
    $("resultMeta").textContent = data.fileName;
    $("resultBox").classList.remove("hidden");
    setStatus("Slip selesai", true);
  } catch (error) {
    $("resultTitle").textContent = "Generate gagal";
    $("resultMeta").textContent = error.message;
    $("resultBox").classList.remove("hidden");
    setStatus("Perlu dicek", false);
  } finally {
    state.generating = false;
    $("generateBtn").innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v12"/><path d="m7 10 5 5 5-5"/><path d="M5 21h14"/></svg> Generate Slip';
    update();
  }
}

function wireEvents() {
  const dropzone = $("dropzone");
  const fileInput = $("reportFile");

  fileInput.addEventListener("change", () => {
    const file = fileInput.files?.[0];
    if (file) parseReport(file).catch((error) => {
      $("reportBadge").textContent = "Gagal baca";
      $("dropMeta").textContent = error.message;
      setStatus("PDF gagal", false);
    });
  });

  ["dragenter", "dragover"].forEach((eventName) => {
    dropzone.addEventListener(eventName, (event) => {
      event.preventDefault();
      dropzone.classList.add("dragover");
    });
  });

  ["dragleave", "drop"].forEach((eventName) => {
    dropzone.addEventListener(eventName, (event) => {
      event.preventDefault();
      dropzone.classList.remove("dragover");
    });
  });

  dropzone.addEventListener("drop", (event) => {
    const file = event.dataTransfer.files?.[0];
    if (file) parseReport(file).catch((error) => {
      $("reportBadge").textContent = "Gagal baca";
      $("dropMeta").textContent = error.message;
      setStatus("PDF gagal", false);
    });
  });

  Object.values(fields).forEach((input) => {
    input.addEventListener("input", update);
    input.addEventListener("change", update);
  });

  $("addAbsent").addEventListener("click", addAbsentDate);
  fields.absentDate.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      addAbsentDate();
    }
  });

  document.querySelectorAll(".format-toggle button").forEach((button) => {
    button.addEventListener("click", () => {
      state.outputFormat = button.dataset.format;
      document.querySelectorAll(".format-toggle button").forEach((item) => {
        item.classList.toggle("active", item === button);
      });
      $("downloadLink").classList.add("hidden");
      $("resultBox").classList.add("hidden");
    });
  });

  $("generateBtn").addEventListener("click", generateSlip);
}

wireEvents();
update();
