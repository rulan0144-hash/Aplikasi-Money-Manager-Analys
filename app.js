/* Dompet Insight v1
   Analyzer untuk export Realbyte Money Manager.
   Semua proses berjalan di browser user. */

const DEFAULT_RULES = {
  investmentKeywords: [
    "saham", "stock", "stockbit", "rdn", "sekuritas", "ajaib", "bibit", "btc", "bitcoin", "crypto", "kripto", "tokocrypto", "pintu", "ipo", "warrant", "waran", "dividen", "capital gain", "trading", "investasi"
  ],
  ipoRefundKeywords: [
    "refund", "pengembalian", "penjatahan", "ipo refund", "dana kembali", "oversubscribe", "jatah"
  ],
  paylaterKeywords: [
    "paylater", "pay later", "spaylater", "shopee paylater", "shopeepaylater", "tagihan", "cicilan", "pelunasan paylater", "shopee"
  ],
  cashChangeKeywords: [
    "uang kertas", "uang receh", "kembalian", "receh", "pecahan"
  ]
};

const state = {
  rawRows: [],
  normalizedRows: [],
  monthlyRows: [],
  charts: {},
  rules: structuredClone(DEFAULT_RULES)
};

const rupiahFormatter = new Intl.NumberFormat("id-ID", {
  style: "currency",
  currency: "IDR",
  maximumFractionDigits: 0
});

const numberFormatter = new Intl.NumberFormat("id-ID", { maximumFractionDigits: 0 });

const el = (id) => document.getElementById(id);

function init() {
  bindRuleInputs();
  el("fileInput").addEventListener("change", handleFileUpload);
  el("resetRulesBtn").addEventListener("click", () => {
    state.rules = structuredClone(DEFAULT_RULES);
    bindRuleInputs();
    if (state.rawRows.length) processRows();
  });
  el("downloadNormalizedBtn").addEventListener("click", () => downloadCsv("dompet_insight_normalized.csv", state.normalizedRows));
  el("downloadMonthlyBtn").addEventListener("click", () => downloadCsv("dompet_insight_monthly.csv", state.monthlyRows));
  el("searchInput").addEventListener("input", renderNormalizedTable);
  el("classificationFilter").addEventListener("change", renderNormalizedTable);
}

document.addEventListener("DOMContentLoaded", init);

function bindRuleInputs() {
  const map = {
    investmentKeywords: "investmentKeywords",
    ipoRefundKeywords: "ipoRefundKeywords",
    paylaterKeywords: "paylaterKeywords",
    cashChangeKeywords: "cashChangeKeywords"
  };
  for (const [id, key] of Object.entries(map)) {
    const input = el(id);
    input.value = state.rules[key].join(", ");
    input.oninput = () => {
      state.rules[key] = splitKeywords(input.value);
      if (state.rawRows.length) processRows();
    };
  }
}

function splitKeywords(value) {
  return value
    .split(",")
    .map((v) => v.trim().toLowerCase())
    .filter(Boolean);
}

async function handleFileUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  el("fileName").textContent = file.name;
  const ext = file.name.split(".").pop().toLowerCase();
  const data = await file.arrayBuffer();

  let rows;
  if (ext === "csv") {
    const text = new TextDecoder("utf-8").decode(data);
    rows = parseCsvText(text);
  } else {
    rows = parseWorkbook(data);
  }

  state.rawRows = rows;
  processRows();
}

function parseWorkbook(arrayBuffer) {
  if (typeof XLSX === "undefined") {
    alert("Library XLSX belum berhasil dimuat. Pastikan internet aktif saat membuka aplikasi ini.");
    return [];
  }
  const workbook = XLSX.read(arrayBuffer, { type: "array", cellDates: false, raw: true });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const jsonRows = XLSX.utils.sheet_to_json(sheet, { defval: "", raw: true });
  return jsonRows.map(normalizeHeaderObject);
}

function parseCsvText(text) {
  const rows = text.split(/\r?\n/).filter((line) => line.trim().length > 0);
  if (!rows.length) return [];
  const headers = splitCsvLine(rows[0]).map(cleanHeader);
  return rows.slice(1).map((line) => {
    const values = splitCsvLine(line);
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = values[idx] ?? ""; });
    return normalizeHeaderObject(obj);
  });
}

function splitCsvLine(line) {
  const result = [];
  let current = "";
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    const next = line[i + 1];
    if (char === '"' && inQuotes && next === '"') {
      current += '"';
      i += 1;
    } else if (char === '"') {
      inQuotes = !inQuotes;
    } else if (char === "," && !inQuotes) {
      result.push(current);
      current = "";
    } else {
      current += char;
    }
  }
  result.push(current);
  return result;
}

function cleanHeader(header) {
  return String(header || "").trim();
}

function normalizeHeaderObject(row) {
  const out = {};
  for (const [key, value] of Object.entries(row)) {
    out[cleanHeader(key)] = value;
  }
  return out;
}

function processRows() {
  if (!state.rawRows.length) return;
  state.normalizedRows = state.rawRows
    .map((row, index) => normalizeTransaction(row, index + 2))
    .filter((row) => row.amount > 0 && row.dateText !== "");

  state.monthlyRows = buildMonthlyRows(state.normalizedRows);
  el("dashboard").classList.remove("hidden");
  renderAll();
}

function normalizeTransaction(row, sourceRow) {
  const dateRaw = getField(row, ["Tanggal", "Date", "date"]);
  const sourceAccount = text(getField(row, ["Aset", "Asset", "Account"]));
  const category = text(getField(row, ["Kategori", "Category"]));
  const subcategory = text(getField(row, ["Sub kategori", "Sub Category", "Subcategory"]));
  const note = text(getField(row, ["Catatan", "Note", "Memo"]));
  const amount = toNumber(getField(row, ["IDR", "Amount", "Jumlah", "Total"]));
  const rawType = text(getField(row, ["Pendapatan/Pengeluaran", "Type", "Jenis"]));
  const description = text(getField(row, ["Deskripsi", "Description"]));

  const dateObj = parseExcelDate(dateRaw);
  const dateText = dateObj ? toDateText(dateObj) : text(dateRaw);
  const month = dateObj ? `${dateObj.getFullYear()}-${String(dateObj.getMonth() + 1).padStart(2, "0")}` : "Tanpa tanggal";

  const haystack = [sourceAccount, category, subcategory, note, rawType, description]
    .join(" ")
    .toLowerCase();

  const isTransfer = /transfer/i.test(rawType);
  const isIncome = /pendapatan|income/i.test(rawType);
  const isExpense = /pengeluaran|expense/i.test(rawType);
  const isCashChange = hasAny(haystack, state.rules.cashChangeKeywords) &&
    containsPair(haystack, ["uang kertas", "uang receh"]);
  const isPaylater = hasAny(haystack, state.rules.paylaterKeywords);
  const isInvestment = hasAny(haystack, state.rules.investmentKeywords);
  const isIpoRefund = isInvestment && hasAny(haystack, state.rules.ipoRefundKeywords);
  const isDividendOrBonus = /(dividen|dividend|warrant|waran|bonus)/i.test(haystack) && isIncome;
  const isInterestIncome = /(bunga|interest)/i.test(haystack) && isIncome;

  let classification = "Needs Review";
  let module = "General";
  let cashflowEffect = 0;
  let incomeEffect = 0;
  let expenseEffect = 0;
  let liabilityEffect = 0;
  let investmentEffect = 0;
  let notes = "";

  if (isCashChange && isTransfer) {
    classification = "Cash Denomination Transfer";
    module = "Cash";
    notes = "Kembalian uang kertas ke receh; tidak masuk income/expense.";
  } else if (isIpoRefund) {
    classification = "IPO Refund";
    module = "Investment";
    investmentEffect = -amount;
    notes = "Pengembalian dana IPO/penjatahan; bukan pendapatan.";
  } else if (isInvestment && isTransfer) {
    classification = "Investment Movement";
    module = "Investment";
    investmentEffect = amount;
    notes = "Perpindahan aset investasi; tidak masuk pengeluaran konsumsi.";
  } else if (isInvestment && isIncome) {
    classification = isDividendOrBonus ? "Investment Income" : "Investment Realized Gain";
    module = "Investment";
    incomeEffect = amount;
    cashflowEffect = amount;
    investmentEffect = amount;
  } else if (isInvestment && isExpense) {
    classification = "Investment Loss/Expense";
    module = "Investment";
    expenseEffect = amount;
    cashflowEffect = -amount;
    investmentEffect = -amount;
  } else if (isPaylater && isTransfer) {
    classification = "PayLater Settlement";
    module = "PayLater";
    liabilityEffect = -amount;
    notes = "Pelunasan PayLater; tidak dihitung pengeluaran lagi jika sudah dicatat akrual.";
  } else if (isPaylater && isExpense) {
    classification = "PayLater Accrued Expense";
    module = "PayLater";
    expenseEffect = amount;
    liabilityEffect = amount;
    notes = "Belanja PayLater basis akrual: expense + utang.";
  } else if (isTransfer) {
    classification = "Internal Transfer";
    module = "Transfer";
    notes = "Transfer umum; dikecualikan dari income/expense.";
  } else if (isIncome) {
    classification = isInterestIncome ? "Interest Income" : "Real Income";
    module = isInterestIncome ? "Bank" : "General";
    incomeEffect = amount;
    cashflowEffect = amount;
  } else if (isExpense) {
    classification = "Real Expense";
    module = "General";
    expenseEffect = amount;
    cashflowEffect = -amount;
  }

  return {
    sourceRow,
    dateText,
    month,
    sourceAccount,
    category,
    subcategory,
    note,
    rawType,
    amount,
    classification,
    module,
    cashflowEffect,
    incomeEffect,
    expenseEffect,
    liabilityEffect,
    investmentEffect,
    normalizerNote: notes
  };
}

function getField(row, candidates) {
  for (const name of candidates) {
    if (Object.prototype.hasOwnProperty.call(row, name)) return row[name];
  }
  const normalizedKeys = Object.keys(row).reduce((acc, key) => {
    acc[key.toLowerCase().replace(/\s+/g, "")] = key;
    return acc;
  }, {});
  for (const name of candidates) {
    const key = normalizedKeys[name.toLowerCase().replace(/\s+/g, "")];
    if (key) return row[key];
  }
  return "";
}

function text(value) {
  return String(value ?? "").trim();
}

function toNumber(value) {
  if (typeof value === "number") return Math.abs(value);
  const cleaned = String(value ?? "")
    .replace(/Rp/gi, "")
    .replace(/\s/g, "")
    .replace(/\./g, "")
    .replace(/,/g, ".")
    .replace(/[^0-9.-]/g, "");
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? Math.abs(parsed) : 0;
}

function parseExcelDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  const n = Number(value);
  if (Number.isFinite(n) && n > 25000) {
    // Excel serial date: days since 1899-12-30. Fraction = time.
    const utcDays = Math.floor(n - 25569);
    const utcValue = utcDays * 86400;
    const dateInfo = new Date(utcValue * 1000);
    const fractionalDay = n - Math.floor(n);
    const totalSeconds = Math.round(86400 * fractionalDay);
    dateInfo.setSeconds(dateInfo.getSeconds() + totalSeconds);
    return dateInfo;
  }
  const parsed = new Date(value);
  if (!Number.isNaN(parsed.getTime())) return parsed;
  return null;
}

function toDateText(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

function hasAny(textValue, keywords) {
  return keywords.some((keyword) => keyword && textValue.includes(keyword.toLowerCase()));
}

function containsPair(textValue, pair) {
  return pair.every((keyword) => textValue.includes(keyword));
}

function buildMonthlyRows(rows) {
  const grouped = new Map();
  rows.forEach((row) => {
    const key = row.month;
    if (!grouped.has(key)) {
      grouped.set(key, {
        month: key,
        income: 0,
        expense: 0,
        net: 0,
        transferExcluded: 0,
        paylaterExpense: 0,
        paylaterSettlement: 0,
        investmentIncome: 0,
        investmentMovement: 0,
        transactionCount: 0
      });
    }
    const g = grouped.get(key);
    g.income += row.incomeEffect;
    g.expense += row.expenseEffect;
    g.net = g.income - g.expense;
    if (["Internal Transfer", "Cash Denomination Transfer", "Investment Movement", "IPO Refund", "PayLater Settlement"].includes(row.classification)) {
      g.transferExcluded += row.amount;
    }
    if (row.classification === "PayLater Accrued Expense") g.paylaterExpense += row.amount;
    if (row.classification === "PayLater Settlement") g.paylaterSettlement += row.amount;
    if (["Investment Income", "Investment Realized Gain"].includes(row.classification)) g.investmentIncome += row.amount;
    if (["Investment Movement", "IPO Refund"].includes(row.classification)) g.investmentMovement += row.amount;
    g.transactionCount += 1;
  });
  return Array.from(grouped.values()).sort((a, b) => a.month.localeCompare(b.month));
}

function renderAll() {
  const rows = state.normalizedRows;
  renderKpis(rows);
  renderPeriod(rows);
  renderCharts(rows);
  renderClassificationTable(rows);
  renderTopExpenseTable(rows);
  renderPaylaterTable(rows);
  renderInvestmentTable(rows);
  populateClassificationFilter(rows);
  renderNormalizedTable();
}

function renderPeriod(rows) {
  const dates = rows.map((row) => row.dateText).filter(Boolean).sort();
  const period = dates.length ? `${dates[0]} s.d. ${dates[dates.length - 1]}` : "Periode tidak terbaca";
  el("periodText").textContent = `Periode: ${period} • ${numberFormatter.format(rows.length)} transaksi terbaca.`;
}

function sum(rows, field) {
  return rows.reduce((total, row) => total + (Number(row[field]) || 0), 0);
}

function renderKpis(rows) {
  const income = sum(rows, "incomeEffect");
  const expense = sum(rows, "expenseEffect");
  const net = income - expense;
  const transferExcluded = rows
    .filter((row) => ["Internal Transfer", "Cash Denomination Transfer", "Investment Movement", "IPO Refund", "PayLater Settlement"].includes(row.classification))
    .reduce((total, row) => total + row.amount, 0);
  const paylaterTotal = rows
    .filter((row) => row.module === "PayLater")
    .reduce((total, row) => total + row.amount, 0);
  const investmentTotal = rows
    .filter((row) => row.module === "Investment")
    .reduce((total, row) => total + row.amount, 0);
  const savingRate = income ? net / income : 0;
  const score = financialScore(savingRate, expense, income, rows);

  el("kpiIncome").textContent = formatRp(income);
  el("kpiExpense").textContent = formatRp(expense);
  el("kpiNet").textContent = formatRp(net);
  el("kpiSavingRate").textContent = `${Math.round(savingRate * 100)}%`;
  el("kpiTransfer").textContent = formatRp(transferExcluded);
  el("kpiPaylater").textContent = formatRp(paylaterTotal);
  el("kpiInvestment").textContent = formatRp(investmentTotal);
  el("kpiScore").textContent = `${score}/100`;
}

function financialScore(savingRate, expense, income, rows) {
  let score = 50;
  if (savingRate >= 0.3) score += 25;
  else if (savingRate >= 0.15) score += 15;
  else if (savingRate >= 0) score += 5;
  else score -= 20;

  const paylaterExpense = rows
    .filter((row) => row.classification === "PayLater Accrued Expense")
    .reduce((total, row) => total + row.amount, 0);
  const paylaterRatio = expense ? paylaterExpense / expense : 0;
  if (paylaterRatio > 0.25) score -= 15;
  else if (paylaterRatio > 0.1) score -= 8;

  const transferReviewCount = rows.filter((row) => row.classification === "Needs Review").length;
  if (transferReviewCount > rows.length * 0.05) score -= 10;

  if (income > 0 && expense / income < 0.7) score += 10;
  return Math.max(0, Math.min(100, Math.round(score)));
}

function renderCharts(rows) {
  const monthly = state.monthlyRows;
  drawChart("monthlyChart", "line", {
    labels: monthly.map((r) => r.month),
    datasets: [
      { label: "Pendapatan", data: monthly.map((r) => r.income), tension: 0.25 },
      { label: "Pengeluaran", data: monthly.map((r) => r.expense), tension: 0.25 },
      { label: "Surplus/Defisit", data: monthly.map((r) => r.net), tension: 0.25 }
    ]
  });

  const topExpense = groupBy(rows.filter((row) => row.expenseEffect > 0 && row.classification !== "PayLater Settlement"), "category")
    .map(([key, items]) => ({ category: key || "Tanpa kategori", amount: sum(items, "expenseEffect") }))
    .sort((a, b) => b.amount - a.amount)
    .slice(0, 8);

  drawChart("expenseChart", "bar", {
    labels: topExpense.map((r) => r.category),
    datasets: [{ label: "Pengeluaran", data: topExpense.map((r) => r.amount) }]
  });
}

function drawChart(canvasId, type, data) {
  if (typeof Chart === "undefined") return;
  const ctx = el(canvasId);
  if (state.charts[canvasId]) state.charts[canvasId].destroy();
  state.charts[canvasId] = new Chart(ctx, {
    type,
    data,
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: "bottom" },
        tooltip: {
          callbacks: {
            label: (context) => `${context.dataset.label}: ${formatRp(context.parsed.y ?? context.parsed)}`
          }
        }
      },
      scales: {
        y: {
          ticks: { callback: (value) => shortRp(value) }
        }
      }
    }
  });
}

function renderClassificationTable(rows) {
  const data = groupBy(rows, "classification")
    .map(([classification, items]) => ({
      classification,
      count: items.length,
      amount: items.reduce((total, item) => total + item.amount, 0)
    }))
    .sort((a, b) => b.amount - a.amount);

  renderTable("classificationTable", data, [
    ["classification", "Klasifikasi"],
    ["count", "Jumlah", "number"],
    ["amount", "Nominal", "currency"]
  ]);
}

function renderTopExpenseTable(rows) {
  const data = groupBy(rows.filter((row) => row.expenseEffect > 0), "category")
    .map(([category, items]) => ({
      category: category || "Tanpa kategori",
      count: items.length,
      amount: sum(items, "expenseEffect")
    }))
    .sort((a, b) => b.amount - a.amount)
    .slice(0, 12);

  renderTable("topExpenseTable", data, [
    ["category", "Kategori"],
    ["count", "Transaksi", "number"],
    ["amount", "Nominal", "currency"]
  ]);
}

function renderPaylaterTable(rows) {
  const data = rows
    .filter((row) => row.module === "PayLater")
    .slice()
    .sort((a, b) => b.dateText.localeCompare(a.dateText))
    .slice(0, 80);

  renderTable("paylaterTable", data, [
    ["dateText", "Tanggal"],
    ["classification", "Jenis", "badge"],
    ["category", "Kategori"],
    ["note", "Catatan"],
    ["amount", "Nominal", "currency"]
  ]);
}

function renderInvestmentTable(rows) {
  const data = rows
    .filter((row) => row.module === "Investment")
    .slice()
    .sort((a, b) => b.dateText.localeCompare(a.dateText))
    .slice(0, 80);

  renderTable("investmentTable", data, [
    ["dateText", "Tanggal"],
    ["classification", "Jenis", "badge"],
    ["category", "Kategori"],
    ["subcategory", "Sub"],
    ["note", "Catatan"],
    ["amount", "Nominal", "currency"]
  ]);
}

function populateClassificationFilter(rows) {
  const select = el("classificationFilter");
  const selected = select.value;
  const classes = Array.from(new Set(rows.map((row) => row.classification))).sort();
  select.innerHTML = `<option value="">Semua klasifikasi</option>` + classes.map((name) => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`).join("");
  select.value = selected;
}

function renderNormalizedTable() {
  const search = el("searchInput").value.trim().toLowerCase();
  const classFilter = el("classificationFilter").value;
  const data = state.normalizedRows
    .filter((row) => !classFilter || row.classification === classFilter)
    .filter((row) => {
      if (!search) return true;
      return [row.dateText, row.sourceAccount, row.category, row.subcategory, row.note, row.rawType, row.classification, row.module]
        .join(" ")
        .toLowerCase()
        .includes(search);
    })
    .slice(0, 500);

  renderTable("normalizedTable", data, [
    ["dateText", "Tanggal"],
    ["sourceAccount", "Akun"],
    ["category", "Kategori"],
    ["subcategory", "Sub"],
    ["note", "Catatan"],
    ["rawType", "Tipe asli"],
    ["classification", "Klasifikasi", "badge"],
    ["amount", "Nominal", "currency"],
    ["normalizerNote", "Catatan normalisasi"]
  ]);
}

function groupBy(rows, field) {
  const map = new Map();
  rows.forEach((row) => {
    const key = row[field] || "";
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(row);
  });
  return Array.from(map.entries());
}

function renderTable(tableId, rows, columns) {
  const table = el(tableId);
  const thead = `<thead><tr>${columns.map(([, label]) => `<th>${escapeHtml(label)}</th>`).join("")}</tr></thead>`;
  const tbody = rows.length
    ? `<tbody>${rows.map((row) => `<tr>${columns.map(([field, , type]) => renderCell(row[field], type)).join("")}</tr>`).join("")}</tbody>`
    : `<tbody><tr><td colspan="${columns.length}">Belum ada data.</td></tr></tbody>`;
  table.innerHTML = thead + tbody;
}

function renderCell(value, type) {
  if (type === "currency") return `<td class="amount">${formatRp(value)}</td>`;
  if (type === "number") return `<td class="amount">${numberFormatter.format(Number(value || 0))}</td>`;
  if (type === "badge") return `<td>${badge(value)}</td>`;
  return `<td>${escapeHtml(value ?? "")}</td>`;
}

function badge(value) {
  const label = text(value);
  let cls = "badge";
  if (/income|pendapatan|gain|bunga/i.test(label)) cls += " income";
  else if (/expense|loss|pengeluaran/i.test(label)) cls += " expense";
  else if (/investment|ipo/i.test(label)) cls += " investment";
  else if (/paylater/i.test(label)) cls += " paylater";
  else if (/transfer|cash denomination/i.test(label)) cls += " transfer";
  else if (/review/i.test(label)) cls += " review";
  return `<span class="${cls}">${escapeHtml(label)}</span>`;
}

function formatRp(value) {
  return rupiahFormatter.format(Number(value || 0));
}

function shortRp(value) {
  const n = Number(value || 0);
  const abs = Math.abs(n);
  if (abs >= 1_000_000_000) return `${Math.round(n / 1_000_000_000)}M`; // miliar
  if (abs >= 1_000_000) return `${Math.round(n / 1_000_000)}jt`;
  if (abs >= 1_000) return `${Math.round(n / 1_000)}rb`;
  return String(n);
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function downloadCsv(filename, rows) {
  if (!rows.length) {
    alert("Belum ada data untuk diexport.");
    return;
  }
  const headers = Object.keys(rows[0]);
  const csv = [
    headers.join(","),
    ...rows.map((row) => headers.map((h) => csvEscape(row[h])).join(","))
  ].join("\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function csvEscape(value) {
  const str = String(value ?? "");
  if (/[",\n]/.test(str)) return `"${str.replace(/"/g, '""')}"`;
  return str;
}
