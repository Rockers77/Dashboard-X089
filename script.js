/* =========================================================
   StorePulse Dashboard Report - Script
   Siap untuk GitHub Pages (Relative Paths & Client-Side)
   ========================================================= */

const DEFAULT_SHEET_ID = "1tKXrP6IFMA7Xt5odAh1GQrdH3eScPz4nGydkC4cbVuQ";

const DEFAULT_STAFF = [
  {
    id: "staff-1",
    name: "Elisa",
    role: "Apple Specialist (ERO)",
    targetShare: 22,
    photo: "https://images.unsplash.com/photo-1573496359142-b8d87734a5a2?auto=format&fit=crop&w=300&q=80"
  },
  {
    id: "staff-2",
    name: "Deny Awan Samudra",
    role: "Apple Specialist (ERO)",
    targetShare: 22,
    photo: "https://images.unsplash.com/photo-1560250097-0b93528c311a?auto=format&fit=crop&w=300&q=80"
  },
  {
    id: "staff-3",
    name: "Muhammad Ari Sandy",
    role: "Apple Specialist (ERO)",
    targetShare: 20,
    photo: "https://images.unsplash.com/photo-1519085360753-af0119f7cbe7?auto=format&fit=crop&w=300&q=80"
  },
  {
    id: "staff-4",
    name: "Kartika Sari",
    role: "Apple Specialist (ERO)",
    targetShare: 18,
    photo: "https://images.unsplash.com/photo-1580489944761-15a19d654956?auto=format&fit=crop&w=300&q=80"
  },
  {
    id: "staff-5",
    name: "Ayu Andira",
    role: "Apple Specialist (ERO)",
    targetShare: 18,
    photo: "https://images.unsplash.com/photo-1544005313-94ddf0286df2?auto=format&fit=crop&w=300&q=80"
  }
];

// Demo data fallback agar tampilan langsung hidup sebelum Excel/GSheets dimuat
const DEMO_SALES = [
  { date: "2026-10-05", ero: "Elisa", category: "Device", article: "IPHONE 15 128GB", qty: 4, srp: 50000000 },
  { date: "2026-10-12", ero: "Deny Awan Samudra", category: "Device", article: "IPHONE 16 PLUS", qty: 5, srp: 82495000 },
  { date: "2026-10-18", ero: "Muhammad Ari Sandy", category: "Accessories", article: "APP 20W USB-C", qty: 12, srp: 5988000 },
  { date: "2026-11-04", ero: "Elisa", category: "Device", article: "IPHONE AIR 256GB", qty: 6, srp: 98994000 },
  { date: "2026-11-11", ero: "Kartika Sari", category: "Device", article: "IPHONE 15 256GB", qty: 5, srp: 73745000 },
  { date: "2026-11-20", ero: "Ayu Andira", category: "Boltech", article: "TECPROTEC 1YR", qty: 10, srp: 15990000 },
  { date: "2026-12-01", ero: "Elisa", category: "Device", article: "IPHONE AIR 256GB SPACE BLACK", qty: 3, srp: 49497000 },
  { date: "2026-12-02", ero: "Deny Awan Samudra", category: "Device", article: "IPHONE 16 PLUS 128GB", qty: 4, srp: 65996000 },
  { date: "2026-12-03", ero: "Muhammad Ari Sandy", category: "Accessories", article: "APP EARPODS USB-C", qty: 14, srp: 4606000 },
  { date: "2026-12-04", ero: "Kartika Sari", category: "Device", article: "IPHONE 15 128GB BLUE", qty: 4, srp: 49996000 },
  { date: "2026-12-05", ero: "Ayu Andira", category: "Boltech", article: "ACS-TECPROTEC-1YR-1899K", qty: 7, srp: 13293000 },
  { date: "2026-12-07", ero: "Elisa", category: "Device", article: "IPHONE 15 256GB PINK", qty: 3, srp: 44247000 },
  { date: "2026-12-09", ero: "Deny Awan Samudra", category: "Accessories", article: "LYC IP15 MAGSAFE", qty: 15, srp: 5235000 },
  { date: "2026-12-11", ero: "Muhammad Ari Sandy", category: "Device", article: "IPHONE 16 PRO 256GB", qty: 3, srp: 62997000 },
  { date: "2026-12-13", ero: "Kartika Sari", category: "Operator", article: "ESIM HALO OPTIMA", qty: 18, srp: 10989000 },
  { date: "2026-12-15", ero: "Ayu Andira", category: "Device", article: "IPHONE 15 128GB", qty: 4, srp: 49996000 },
  { date: "2026-12-18", ero: "Elisa", category: "Device", article: "MACBOOK AIR M3", qty: 2, srp: 35998000 },
  { date: "2026-12-20", ero: "Deny Awan Samudra", category: "Device", article: "IPHONE 16 PLUS 128GB", qty: 3, srp: 49497000 }
];

const DEMO_PAYMENTS = [
  { date: "2026-12-01", issuer: "BCA - QRIS", amount: 48500000 },
  { date: "2026-12-03", issuer: "X089 - BCA - 0% 12 BLN", amount: 112000000 },
  { date: "2026-12-05", issuer: "X089 - BRI - DEBIT BRI / BRI GPN", amount: 64200000 },
  { date: "2026-12-08", issuer: "X089 - CASH", amount: 31800000 },
  { date: "2026-12-12", issuer: "BNI - WAIVE 0% 18 BLN", amount: 88900000 },
  { date: "2026-12-15", issuer: "FIN - SHOPEE PAY", amount: 24500000 },
  { date: "2026-12-18", issuer: "TRADE IN - ENB", amount: 42000000 },
  { date: "2026-12-20", issuer: "VOUCHER MYERASPACE", amount: 15000000 }
];

let appState = {
  monthlyTarget: 650000000,
  daysInMonth: 31,
  sheetId: DEFAULT_SHEET_ID,
  staff: JSON.parse(JSON.stringify(DEFAULT_STAFF)),
  salesData: [...DEMO_SALES],
  paymentData: [...DEMO_PAYMENTS],
  stockData: [],
  selectedMonth: "2026-12",
  sourceLabel: "Demo Data Aktif",
  charts: {}
};

/* ---------------- UTILITIES ---------------- */
const formatRp = (val) => {
  const num = Number(val) || 0;
  const sign = num < 0 ? "-" : "";
  return sign + "Rp " + Math.abs(Math.round(num)).toLocaleString("id-ID");
};

const formatCompactRp = (val) => {
  const num = Number(val) || 0;
  if (Math.abs(num) >= 1e9) return "Rp " + (num / 1e9).toFixed(2) + "M";
  if (Math.abs(num) >= 1e6) return "Rp " + (num / 1e6).toFixed(1) + "Jt";
  return formatRp(num);
};

const parseCleanNumber = (raw) => {
  if (typeof raw === "number") return raw;
  if (!raw) return 0;
  let str = String(raw).trim();
  if (/^\d{1,3}(\.\d{3})+$/.test(str)) {
    str = str.replace(/\./g, "");
  } else {
    str = str.replace(/[^0-9.-]/g, "");
  }
  return parseFloat(str) || 0;
};

const parseDateToISO = (raw) => {
  if (!raw) return null;
  if (raw instanceof Date && !isNaN(raw)) {
    return raw.toISOString().slice(0, 10);
  }
  const str = String(raw).trim();
  const m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (m) {
    const dd = m[1].padStart(2, "0");
    const mm = m[2].padStart(2, "0");
    const yyyy = m[3].length === 2 ? "20" + m[3] : m[3];
    return `${yyyy}-${mm}-${dd}`;
  }
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) return str.slice(0, 10);
  const parsed = new Date(str);
  return isNaN(parsed) ? null : parsed.toISOString().slice(0, 10);
};

const cleanEroName = (raw) => {
  if (!raw) return "Unknown";
  return String(raw).replace(/^\d+\s*-\s*/, "").trim();
};

const evaluateInsight = (pct) => {
  if (pct >= 105) {
    return {
      label: "Exceeding Target",
      badgeClass: "badge-emerald",
      note: "Performa sangat kuat. Pertahankan upselling Accessories & Boltech."
    };
  }
  if (pct >= 95) {
    return {
      label: "On Track",
      badgeClass: "badge-cyan",
      note: "Sesuai jalur target. Jaga konsistensi run-rate harian."
    };
  }
  if (pct >= 80) {
    return {
      label: "Need Push",
      badgeClass: "badge-amber",
      note: "Sedikit tertinggal. Optimalkan bundling & konversi walk-in."
    };
  }
  return {
    label: "Behind Target",
    badgeClass: "badge-rose",
    note: "Perlu akselerasi segera melalui promo trade-in & cicilan 0%."
  };
};

function showToast(msg) {
  const container = document.getElementById("toastContainer");
  const el = document.createElement("div");
  el.className = "toast";
  el.textContent = msg;
  container.appendChild(el);
  setTimeout(() => {
    el.style.opacity = "0";
    setTimeout(() => el.remove(), 300);
  }, 3500);
}

/* ---------------- LOCAL STORAGE ---------------- */
function loadSavedSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem("storepulse_settings_v1"));
    if (saved) {
      if (saved.monthlyTarget) appState.monthlyTarget = Number(saved.monthlyTarget);
      if (saved.daysInMonth) appState.daysInMonth = Number(saved.daysInMonth);
      if (saved.sheetId) appState.sheetId = saved.sheetId;
      if (Array.isArray(saved.staff) && saved.staff.length === 5) {
        appState.staff = saved.staff;
      }
    }
  } catch (e) {
    console.warn("Gagal membaca localStorage:", e);
  }
}

function persistSettings() {
  try {
    localStorage.setItem(
      "storepulse_settings_v1",
      JSON.stringify({
        monthlyTarget: appState.monthlyTarget,
        daysInMonth: appState.daysInMonth,
        sheetId: appState.sheetId,
        staff: appState.staff
      })
    );
  } catch (e) {
    showToast("Penyimpanan browser penuh (foto terlalu besar).");
  }
}

/* ---------------- DATA PROCESSING ---------------- */
function getAvailableMonths() {
  const set = new Set(appState.salesData.map((r) => r.date?.slice(0, 7)).filter(Boolean));
  return Array.from(set).sort();
}

function populateMonthDropdown() {
  const select = document.getElementById("monthFilter");
  const months = getAvailableMonths();
  select.innerHTML = "";
  months.forEach((m) => {
    const opt = document.createElement("option");
    opt.value = m;
    const [y, mo] = m.split("-");
    const dateObj = new Date(Number(y), Number(mo) - 1, 1);
    opt.textContent = dateObj.toLocaleDateString("id-ID", { month: "long", year: "numeric" });
    select.appendChild(opt);
  });
  if (months.length && !months.includes(appState.selectedMonth)) {
    appState.selectedMonth = months[months.length - 1];
  }
  select.value = appState.selectedMonth;
}

function renderAll() {
  populateMonthDropdown();

  const monthSales = appState.salesData.filter((r) => r.date && r.date.startsWith(appState.selectedMonth));
  const monthPayments = appState.paymentData.filter((r) => r.date && r.date.startsWith(appState.selectedMonth));

  const mtd = monthSales.reduce((acc, r) => acc + r.srp, 0);
  const totalQty = monthSales.reduce((acc, r) => acc + r.qty, 0);
  const txCount = monthSales.length;

  const uniqueDays = new Set(monthSales.map((r) => r.date));
  const maxDayNum = monthSales.reduce((max, r) => {
    const d = parseInt(r.date.slice(8, 10), 10) || 1;
    return Math.max(max, d);
  }, 1);
  const elapsedDays = Math.max(uniqueDays.size > 0 ? maxDayNum : 1, 1);

  const target = appState.monthlyTarget;
  const daysInMonth = appState.daysInMonth || 30;
  const targetDaily = target / daysInMonth;
  const estimasi = (mtd / elapsedDays) * daysInMonth;
  const pctEstimasi = target > 0 ? (estimasi / target) * 100 : 0;
  const gap = mtd - target;
  const remainingDays = Math.max(daysInMonth - elapsedDays, 1);
  const requiredDaily = Math.max((target - mtd) / remainingDays, 0);

  document.getElementById("kpiMtd").textContent = formatRp(mtd);
  document.getElementById("kpiQtyTx").textContent = `${totalQty} Unit • ${txCount} Baris Transaksi`;
  document.getElementById("kpiEstimasi").textContent = formatRp(estimasi);
  document.getElementById("kpiPctEstimasi").textContent = `${pctEstimasi.toFixed(1)}%`;
  document.getElementById("kpiProgressFill").style.width = `${Math.min(pctEstimasi, 100)}%`;
  document.getElementById("kpiTargetLabel").textContent = `Target: ${formatCompactRp(target)}`;

  const gapEl = document.getElementById("kpiGap");
  gapEl.textContent = formatRp(gap);
  gapEl.className = `kpi-value mono ${gap >= 0 ? "text-emerald" : "text-rose"}`;
  document.getElementById("kpiTargetDaily").textContent =
    `Baseline: ${formatCompactRp(targetDaily)}/hr • Need: ${formatCompactRp(requiredDaily)}/hr`;

  const overallInsight = evaluateInsight(pctEstimasi);
  document.getElementById("overallInsightText").textContent =
    `${overallInsight.label} (${pctEstimasi.toFixed(1)}%) — ${overallInsight.note}`;

  renderMoMChart();
  renderDoDChart(monthSales, targetDaily, daysInMonth);
  renderPerformanceSection(monthSales, target, elapsedDays, daysInMonth);
  renderStaffSection(monthSales, target, elapsedDays, daysInMonth);
  renderPaymentSection(monthPayments);
  renderStockSection(monthSales);

  lucide.createIcons();
}

/* ---------------- CHARTS (Chart.js) ---------------- */
function destroyChart(key) {
  if (appState.charts[key]) {
    appState.charts[key].destroy();
  }
}

const commonChartOptions = {
  responsive: true,
  maintainAspectRatio: false,
  plugins: {
    legend: { labels: { color: "#94a3b8", font: { family: "Plus Jakarta Sans", size: 11 } } },
    tooltip: {
      backgroundColor: "#171c28",
      borderColor: "rgba(255,255,255,0.12)",
      borderWidth: 1,
      titleColor: "#f1f5f9",
      bodyColor: "#cbd5e1",
      callbacks: {
        label: (ctx) => `${ctx.dataset.label}: ${formatRp(ctx.parsed.y ?? ctx.parsed)}`
      }
    }
  },
  scales: {
    x: { grid: { color: "rgba(255,255,255,0.04)" }, ticks: { color: "#64748b", font: { size: 11 } } },
    y: {
      grid: { color: "rgba(255,255,255,0.05)" },
      ticks: { color: "#64748b", font: { size: 11 }, callback: (v) => formatCompactRp(v) }
    }
  }
};

function renderMoMChart() {
  destroyChart("mom");
  const monthlyMap = {};
  appState.salesData.forEach((r) => {
    if (!r.date) return;
    const ym = r.date.slice(0, 7);
    monthlyMap[ym] = (monthlyMap[ym] || 0) + r.srp;
  });

  const labels = Object.keys(monthlyMap).sort();
  const values = labels.map((k) => monthlyMap[k]);
  const targets = labels.map(() => appState.monthlyTarget);

  if (values.length >= 2) {
    const prev = values[values.length - 2] || 1;
    const curr = values[values.length - 1];
    const momPct = ((curr - prev) / prev) * 100;
    const badge = document.getElementById("momGrowthBadge");
    badge.textContent = `MoM: ${momPct >= 0 ? "+" : ""}${momPct.toFixed(1)}%`;
    badge.className = `badge ${momPct >= 0 ? "badge-emerald" : "badge-rose"}`;
  }

  const ctx = document.getElementById("momChart").getContext("2d");
  appState.charts.mom = new Chart(ctx, {
    type: "line",
    data: {
      labels,
      datasets: [
        {
          label: "Omzet Bulanan",
          data: values,
          borderColor: "#06b6d4",
          backgroundColor: "rgba(6, 182, 212, 0.14)",
          fill: true,
          tension: 0.35,
          pointRadius: 5,
          pointBackgroundColor: "#06b6d4"
        },
        {
          label: "Target Bulanan",
          data: targets,
          borderColor: "#64748b",
          borderDash: [6, 6],
          pointRadius: 0,
          tension: 0
        }
      ]
    },
    options: commonChartOptions
  });
}

function renderDoDChart(monthSales, targetDaily) {
  destroyChart("dod");
  const dailyMap = {};
  monthSales.forEach((r) => {
    const day = r.date.slice(8, 10);
    dailyMap[day] = (dailyMap[day] || 0) + r.srp;
  });

  const days = Object.keys(dailyMap).sort();
  const values = days.map((d) => dailyMap[d]);
  const avg = values.length ? values.reduce((a, b) => a + b, 0) / values.length : 0;
  document.getElementById("dodAvgBadge").textContent = `Avg/Hari: ${formatCompactRp(avg)}`;

  const ctx = document.getElementById("dodChart").getContext("2d");
  appState.charts.dod = new Chart(ctx, {
    type: "line",
    data: {
      labels: days.map((d) => `Tgl ${d}`),
      datasets: [
        {
          label: "Sales Harian (DoD)",
          data: values,
          borderColor: "#10b981",
          backgroundColor: "rgba(16, 185, 129, 0.14)",
          fill: true,
          tension: 0.35,
          pointRadius: 4
        },
        {
          label: "Target Daily",
          data: days.map(() => targetDaily),
          borderColor: "#f59e0b",
          borderDash: [5, 5],
          pointRadius: 0
        }
      ]
    },
    options: commonChartOptions
  });
}

function renderPerformanceSection(monthSales, totalTarget, elapsedDays, daysInMonth) {
  const catMap = {};
  monthSales.forEach((r) => {
    const cat = r.category || "Lainnya";
    catMap[cat] = (catMap[cat] || 0) + r.srp;
  });

  const categories = Object.keys(catMap).sort((a, b) => catMap[b] - catMap[a]);
  const tbody = document.getElementById("performanceTableBody");
  tbody.innerHTML = "";

  const catWeights = { Device: 0.72, Accessories: 0.14, Boltech: 0.08, Operator: 0.04 };

  categories.forEach((cat) => {
    const mtd = catMap[cat];
    const weight = catWeights[cat] || 1 / Math.max(categories.length, 1);
    const catTarget = totalTarget * weight;
    const catDaily = catTarget / daysInMonth;
    const catEst = (mtd / elapsedDays) * daysInMonth;
    const pct = catTarget > 0 ? (catEst / catTarget) * 100 : 0;
    const gap = mtd - catTarget;
    const insight = evaluateInsight(pct);

    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><strong>${cat}</strong></td>
      <td class="num">${formatRp(mtd)}</td>
      <td class="num">${formatRp(catDaily)}</td>
      <td class="num">${formatRp(catEst)}</td>
      <td class="num">${pct.toFixed(1)}%</td>
      <td class="num ${gap >= 0 ? "text-emerald" : "text-rose"}">${formatRp(gap)}</td>
      <td class="insight-cell">
        <span class="badge ${insight.badgeClass}">${insight.label}</span>
        <span class="insight-note">${insight.note}</span>
      </td>
    `;
    tbody.appendChild(tr);
  });

  destroyChart("category");
  const ctx = document.getElementById("categoryChart").getContext("2d");
  appState.charts.category = new Chart(ctx, {
    type: "doughnut",
    data: {
      labels: categories,
      datasets: [
        {
          data: categories.map((c) => catMap[c]),
          backgroundColor: ["#06b6d4", "#10b981", "#3b82f6", "#f59e0b", "#64748b"],
          borderWidth: 0
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: "68%",
      plugins: {
        legend: { position: "bottom", labels: { color: "#94a3b8", padding: 14 } },
        tooltip: commonChartOptions.plugins.tooltip
      }
    }
  });
}

function renderStaffSection(monthSales, totalTarget, elapsedDays, daysInMonth) {
  const grid = document.getElementById("staffCardsGrid");
  grid.innerHTML = "";

  const staffSalesMap = {};
  monthSales.forEach((r) => {
    const name = cleanEroName(r.ero).toLowerCase();
    staffSalesMap[name] = (staffSalesMap[name] || 0) + r.srp;
  });

  const labels = [];
  const actuals = [];
  const targets = [];

  appState.staff.forEach((st, idx) => {
    const mtd = staffSalesMap[st.name.toLowerCase()] || 0;
    const stTarget = totalTarget * ((Number(st.targetShare) || 20) / 100);
    const est = (mtd / elapsedDays) * daysInMonth;
    const pct = stTarget > 0 ? (est / stTarget) * 100 : 0;
    const gap = mtd - stTarget;
    const insight = evaluateInsight(pct);

    labels.push(st.name.split(" ")[0]);
    actuals.push(mtd);
    targets.push(stTarget);

    const card = document.createElement("article");
    card.className = "staff-card motion-card";
    card.innerHTML = `
      <div class="staff-avatar-wrap">
        <img src="${st.photo}" alt="Foto ${st.name}" class="staff-avatar" />
        <label class="avatar-upload-btn" title="Upload Foto ${st.name}">
          <i data-lucide="camera"></i>
          <input type="file" accept="image/*" class="hidden staff-photo-input" data-idx="${idx}" />
        </label>
      </div>
      <h3 class="staff-name">${st.name}</h3>
      <span class="staff-role">${st.role}</span>
      <span class="badge ${insight.badgeClass}" style="margin-bottom: 10px;">${insight.label} (${pct.toFixed(0)}%)</span>
      <div class="staff-stats">
        <div class="staff-stat-row">
          <span class="text-muted">MTD</span>
          <span class="mono">${formatCompactRp(mtd)}</span>
        </div>
        <div class="staff-stat-row">
          <span class="text-muted">Target (${st.targetShare}%)</span>
          <span class="mono">${formatCompactRp(stTarget)}</span>
        </div>
        <div class="staff-stat-row">
          <span class="text-muted">GAP</span>
          <span class="mono ${gap >= 0 ? "text-emerald" : "text-rose"}">${formatCompactRp(gap)}</span>
        </div>
      </div>
    `;
    grid.appendChild(card);
  });

  document.querySelectorAll(".staff-photo-input").forEach((input) => {
    input.addEventListener("change", (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const idx = Number(e.target.dataset.idx);
      const reader = new FileReader();
      reader.onload = (ev) => {
        appState.staff[idx].photo = ev.target.result;
        persistSettings();
        renderAll();
        showToast(`Foto ${appState.staff[idx].name} berhasil diperbarui!`);
      };
      reader.readAsDataURL(file);
    });
  });

  destroyChart("staff");
  const ctx = document.getElementById("staffChart").getContext("2d");
  appState.charts.staff = new Chart(ctx, {
    type: "bar",
    data: {
      labels,
      datasets: [
        { label: "MTD Realita", data: actuals, backgroundColor: "#06b6d4", borderRadius: 6 },
        { label: "Target Staff", data: targets, backgroundColor: "rgba(148,163,184,0.22)", borderRadius: 6 }
      ]
    },
    options: commonChartOptions
  });
}

function renderPaymentSection(monthPayments) {
  const issuerMap = {};
  const countMap = {};
  let totalPay = 0;

  monthPayments.forEach((p) => {
    const key = p.issuer || "Lainnya";
    issuerMap[key] = (issuerMap[key] || 0) + p.amount;
    countMap[key] = (countMap[key] || 0) + 1;
    totalPay += p.amount;
  });

  const sorted = Object.keys(issuerMap).sort((a, b) => issuerMap[b] - issuerMap[a]);
  const tbody = document.getElementById("paymentTableBody");
  tbody.innerHTML = "";

  const classifyPayment = (name) => {
    const u = name.toUpperCase();
    if (u.includes("QRIS")) return "QRIS";
    if (u.includes("CASH")) return "Cash";
    if (u.includes("DEBIT")) return "Debit";
    if (u.includes("0%") || u.includes("WAIVE")) return "Cicilan 0%";
    if (u.includes("SHOPEE") || u.includes("FIN")) return "PayLater / E-Wallet";
    if (u.includes("VOUCHER") || u.includes("TRADE")) return "Voucher / Trade-In";
    return "Kartu / Lainnya";
  };

  sorted.slice(0, 10).forEach((issuer) => {
    const val = issuerMap[issuer];
    const share = totalPay > 0 ? (val / totalPay) * 100 : 0;
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><strong>${issuer}</strong></td>
      <td><span class="badge badge-cyan">${classifyPayment(issuer)}</span></td>
      <td class="num">${countMap[issuer]}</td>
      <td class="num">${formatRp(val)}</td>
      <td class="num">${share.toFixed(1)}%</td>
    `;
    tbody.appendChild(tr);
  });

  destroyChart("payment");
  const topLabels = sorted.slice(0, 6);
  const ctx = document.getElementById("paymentChart").getContext("2d");
  appState.charts.payment = new Chart(ctx, {
    type: "doughnut",
    data: {
      labels: topLabels,
      datasets: [
        {
          data: topLabels.map((l) => issuerMap[l]),
          backgroundColor: ["#06b6d4", "#10b981", "#3b82f6", "#f59e0b", "#f43f5e", "#64748b"],
          borderWidth: 0
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: "65%",
      plugins: {
        legend: { position: "bottom", labels: { color: "#94a3b8", font: { size: 11 } } },
        tooltip: commonChartOptions.plugins.tooltip
      }
    }
  });
}

function renderStockSection(monthSales) {
  const skuMap = {};
  monthSales.forEach((r) => {
    const key = r.article || "SKU-UNKNOWN";
    if (!skuMap[key]) {
      skuMap[key] = { sku: r.material || "-", article: key, category: r.category || "Device", sold: 0 };
    }
    skuMap[key].sold += r.qty;
  });

  const items = Object.values(skuMap).sort((a, b) => b.sold - a.sold);
  const tbody = document.getElementById("stockTableBody");
  tbody.innerHTML = "";

  let totalSold = 0;
  let lowCount = 0;

  items.slice(0, 15).forEach((item, idx) => {
    totalSold += item.sold;
    const stockMatch = appState.stockData.find((s) => s.article === item.article);
    const initialStock = stockMatch ? stockMatch.stock : Math.max(item.sold + (idx % 5) * 3 + 2, 10);
    const remaining = Math.max(initialStock - item.sold, 0);

    let statusHtml = `<span class="badge badge-emerald">Aman</span>`;
    if (remaining <= 2) {
      statusHtml = `<span class="badge badge-rose">Kritis (Restock)</span>`;
      lowCount++;
    } else if (remaining <= 5) {
      statusHtml = `<span class="badge badge-amber">Menipis</span>`;
      lowCount++;
    }

    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td class="mono">${item.sku}</td>
      <td><strong>${item.article}</strong></td>
      <td>${item.category}</td>
      <td class="num">${initialStock}</td>
      <td class="num">${item.sold}</td>
      <td class="num">${remaining}</td>
      <td>${statusHtml}</td>
    `;
    tbody.appendChild(tr);
  });

  document.getElementById("stockTotalSku").textContent = items.length;
  document.getElementById("stockTotalSold").textContent = totalSold;
  document.getElementById("stockLowCount").textContent = lowCount;
}

/* ---------------- EXCEL & GOOGLE SHEETS SYNC ---------------- */
function mapSalesRows(rows) {
  return rows
    .map((r) => {
      const date = parseDateToISO(r["Order Date"] || r["Date"] || r["Tanggal"]);
      const srp = parseCleanNumber(r["SRP"] || r["Gross"] || r["Price"] || r["Total"]);
      const qty = parseCleanNumber(r["Quantity"] || r["Qty"] || 1);
      if (!date || srp <= 0) return null;
      return {
        date,
        ero: cleanEroName(r["ERO"] || r["Staff"] || "Unknown"),
        category: r["Item Group"] || r["Item Group 2"] || r["Category"] || "Device",
        article: r["Article Desc"] || r["Type 2"] || r["Product"] || "Item",
        material: r["Material"] || "-",
        qty,
        srp
      };
    })
    .filter(Boolean);
}

function mapPaymentRows(rows) {
  return rows
    .map((r) => {
      const date = parseDateToISO(r["Transaction Date"] || r["Order Date"] || r["Date"]);
      const amount = parseCleanNumber(r["Amount main Issuer"] || r["Amount"] || r["Nominal"]);
      if (!date || amount <= 0) return null;
      return {
        date,
        issuer: r["Main Issuer Desc."] || r["Bank Name"] || r["Method"] || "Cash",
        amount
      };
    })
    .filter(Boolean);
}

function handleExcelUpload(file) {
  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array", cellDates: true });
      let updated = false;

      wb.SheetNames.forEach((name) => {
        const json = XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: "" });
        if (!json.length) return;
        const lower = name.toLowerCase();
        const cols = Object.keys(json[0]).join(" ").toLowerCase();

        if (lower.includes("payment") || cols.includes("main issuer")) {
          const parsedPay = mapPaymentRows(json);
          if (parsedPay.length) {
            appState.paymentData = parsedPay;
            updated = true;
          }
        } else if (lower.includes("stock") || cols.includes("sisa stok")) {
          appState.stockData = json.map((r) => ({
            article: r["Article Desc"] || r["Nama Artikel"] || "",
            stock: parseCleanNumber(r["Stock"] || r["Stok Awal"] || 0)
          }));
          updated = true;
        } else {
          const parsedSales = mapSalesRows(json);
          if (parsedSales.length) {
            appState.salesData = parsedSales;
            updated = true;
          }
        }
      });

      if (updated) {
        updateSyncStatus(`Excel: ${file.name}`, true);
        renderAll();
        showToast(`Berhasil memuat data dari ${file.name}!`);
      } else {
        showToast("Format kolom Excel tidak dikenali. Pastikan ada kolom Order Date & SRP.");
      }
    } catch (err) {
      console.error(err);
      showToast("Gagal membaca file Excel.");
    }
  };
  reader.readAsArrayBuffer(file);
}

async function syncFromGoogleSheets() {
  const btn = document.getElementById("refreshSyncBtn");
  const icon = document.getElementById("refreshIcon");
  icon.classList.add("spin");
  btn.disabled = true;

  const sheetId = appState.sheetId.trim();
  const salesUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent("Data Mentahan Sales")}`;
  const payUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent("Data Payment")}`;

  try {
    const [salesRes, payRes] = await Promise.all([fetch(salesUrl), fetch(payUrl)]);
    if (!salesRes.ok) throw new Error("Akses Google Sheet ditolak / belum publik.");

    const salesCsv = await salesRes.text();
    const payCsv = payRes.ok ? await payRes.text() : "";

    const salesWb = XLSX.read(salesCsv, { type: "string" });
    const salesJson = XLSX.utils.sheet_to_json(salesWb.Sheets[salesWb.SheetNames[0]], { defval: "" });
    const parsedSales = mapSalesRows(salesJson);

    if (parsedSales.length) appState.salesData = parsedSales;

    if (payCsv) {
      const payWb = XLSX.read(payCsv, { type: "string" });
      const payJson = XLSX.utils.sheet_to_json(payWb.Sheets[payWb.SheetNames[0]], { defval: "" });
      const parsedPay = mapPaymentRows(payJson);
      if (parsedPay.length) appState.paymentData = parsedPay;
    }

    updateSyncStatus("Google Sheets Live", true);
    renderAll();
    showToast("Data berhasil disinkronkan dari Google Sheets!");
  } catch (err) {
    console.warn("Google Sheets Sync Info:", err);
    showToast("Gagal tarik langsung dari GSheets (pastikan akses 'Anyone with the link can view'). Gunakan Upload Excel jika sheet bersifat privat.");
  } finally {
    icon.classList.remove("spin");
    btn.disabled = false;
  }
}

function updateSyncStatus(label, isLive) {
  document.getElementById("dataSourceLabel").textContent = label;
  const dot = document.getElementById("dataSourceDot");
  dot.classList.toggle("live", isLive);
  document.getElementById("lastSyncTime").textContent =
    "Terakhir update: " + new Date().toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" });
}

/* ---------------- GLOBAL SEARCH ---------------- */
function setupGlobalSearch() {
  const input = document.getElementById("globalSearchInput");
  const dropdown = document.getElementById("searchResultsDropdown");
  const clearBtn = document.getElementById("clearSearchBtn");
  const countBadge = document.getElementById("searchCountBadge");

  input.addEventListener("input", () => {
    const query = input.value.trim().toLowerCase();
    clearBtn.classList.toggle("hidden", !query);
    countBadge.classList.toggle("hidden", !query);

    if (!query) {
      dropdown.classList.add("hidden");
      dropdown.innerHTML = "";
      return;
    }

    const matches = [];
    document.querySelectorAll(".searchable-section").forEach((sec) => {
      const secTitle = sec.querySelector(".section-title")?.textContent || "Bagian";
      const candidates = sec.querySelectorAll("tr, .kpi-card, .staff-card, .panel-title");
      candidates.forEach((el) => {
        const text = el.textContent.replace(/\s+/g, " ").trim();
        if (text.toLowerCase().includes(query) && matches.length < 12) {
          matches.push({ secId: sec.id, secTitle, text: text.slice(0, 110), el });
        }
      });
    });

    countBadge.textContent = `${matches.length} hasil`;
    dropdown.innerHTML = matches.length
      ? matches
          .map(
            (m, i) => `
          <div class="search-result-item" data-idx="${i}">
            <div class="search-result-tag">${m.secTitle}</div>
            <div class="search-result-text">${m.text}</div>
          </div>`
          )
          .join("")
      : `<div class="search-result-item"><div class="search-result-text">Tidak ditemukan hasil untuk "${query}"</div></div>`;

    dropdown.classList.remove("hidden");
    dropdown.querySelectorAll(".search-result-item[data-idx]").forEach((item) => {
      item.addEventListener("click", () => {
        const match = matches[Number(item.dataset.idx)];
        match.el.scrollIntoView({ behavior: "smooth", block: "center" });
        dropdown.classList.add("hidden");
      });
    });
  });

  clearBtn.addEventListener("click", () => {
    input.value = "";
    input.dispatchEvent(new Event("input"));
  });

  document.addEventListener("click", (e) => {
    if (!e.target.closest(".search-wrapper")) {
      dropdown.classList.add("hidden");
    }
  });
}

/* ---------------- SETTINGS SIDEBAR ---------------- */
function openSettings() {
  document.getElementById("inputMonthlyTarget").value = appState.monthlyTarget;
  document.getElementById("inputDaysInMonth").value = appState.daysInMonth;
  document.getElementById("inputSheetId").value = appState.sheetId;

  const list = document.getElementById("settingsStaffList");
  list.innerHTML = "";
  appState.staff.forEach((st, idx) => {
    const row = document.createElement("div");
    row.className = "settings-staff-item";
    row.innerHTML = `
      <input type="text" class="input-dark set-staff-name" data-idx="${idx}" value="${st.name}" placeholder="Nama Staff" />
      <input type="number" class="input-dark mono set-staff-share" data-idx="${idx}" value="${st.targetShare}" min="0" max="100" title="Porsi Target (%)" />
    `;
    list.appendChild(row);
  });

  document.getElementById("settingsSidebar").classList.add("open");
  document.getElementById("settingsBackdrop").classList.add("active");
}

function closeSettings() {
  document.getElementById("settingsSidebar").classList.remove("open");
  document.getElementById("settingsBackdrop").classList.remove("active");
}

/* ---------------- ANIMATIONS (LENIS + GSAP) ---------------- */
function initSmoothAndAnimations() {
  if (typeof Lenis !== "undefined") {
    const lenis = new Lenis({ duration: 1.15, smoothWheel: true });
    function raf(time) {
      lenis.raf(time);
      requestAnimationFrame(raf);
    }
    requestAnimationFrame(raf);
  }

  if (typeof gsap !== "undefined") {
    gsap.registerPlugin(ScrollTrigger);
    gsap.from(".kpi-card", {
      y: 22,
      opacity: 0,
      duration: 0.65,
      stagger: 0.08,
      ease: "power3.out"
    });

    gsap.utils.toArray(".report-section").forEach((sec) => {
      gsap.from(sec.querySelectorAll(".panel, .staff-card"), {
        scrollTrigger: { trigger: sec, start: "top 85%" },
        y: 24,
        opacity: 0,
        duration: 0.6,
        stagger: 0.06,
        ease: "power2.out"
      });
    });
  }
}

/* ---------------- BOOTSTRAP ---------------- */
document.addEventListener("DOMContentLoaded", () => {
  loadSavedSettings();
  renderAll();
  setupGlobalSearch();
  initSmoothAndAnimations();

  const sidebar = document.getElementById("sidebar");
  const sidebarBackdrop = document.getElementById("sidebarBackdrop");
  const toggleMobileMenu = (open) => {
    sidebar.classList.toggle("open", open);
    sidebarBackdrop.classList.toggle("active", open);
  };

  document.getElementById("mobileMenuBtn").addEventListener("click", () => toggleMobileMenu(true));
  document.getElementById("closeSidebarBtn").addEventListener("click", () => toggleMobileMenu(false));
  sidebarBackdrop.addEventListener("click", () => toggleMobileMenu(false));

  document.querySelectorAll(".nav-item").forEach((link) => {
    link.addEventListener("click", () => {
      document.querySelectorAll(".nav-item").forEach((n) => n.classList.remove("active"));
      link.classList.add("active");
      document.getElementById("activeSectionTitle").textContent = link.querySelector("span").textContent;
      toggleMobileMenu(false);
    });
  });

  document.getElementById("monthFilter").addEventListener("change", (e) => {
    appState.selectedMonth = e.target.value;
    renderAll();
  });

  const fileInput = document.getElementById("excelFileInput");
  document.getElementById("uploadExcelBtn").addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", (e) => {
    if (e.target.files?.[0]) handleExcelUpload(e.target.files[0]);
  });

  document.getElementById("refreshSyncBtn").addEventListener("click", syncFromGoogleSheets);

  document.getElementById("openSettingsBtn").addEventListener("click", openSettings);
  document.getElementById("manageStaffQuickBtn").addEventListener("click", openSettings);
  document.getElementById("closeSettingsBtn").addEventListener("click", closeSettings);
  document.getElementById("settingsBackdrop").addEventListener("click", closeSettings);

  document.getElementById("resetStaffBtn").addEventListener("click", () => {
    appState.staff = JSON.parse(JSON.stringify(DEFAULT_STAFF));
    openSettings();
    showToast("Daftar staff dikembalikan ke default.");
  });

  document.getElementById("saveSettingsBtn").addEventListener("click", () => {
    appState.monthlyTarget = Number(document.getElementById("inputMonthlyTarget").value) || 650000000;
    appState.daysInMonth = Number(document.getElementById("inputDaysInMonth").value) || 30;
    appState.sheetId = document.getElementById("inputSheetId").value.trim() || DEFAULT_SHEET_ID;

    document.querySelectorAll(".set-staff-name").forEach((el) => {
      const idx = Number(el.dataset.idx);
      appState.staff[idx].name = el.value.trim() || DEFAULT_STAFF[idx].name;
    });
    document.querySelectorAll(".set-staff-share").forEach((el) => {
      const idx = Number(el.dataset.idx);
      appState.staff[idx].targetShare = Number(el.value) || 20;
    });

    persistSettings();
    closeSettings();
    renderAll();
    showToast("Pengaturan target & staff berhasil disimpan!");
  });
});
