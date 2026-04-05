// ════════════════════════════════════════════════════════
//  CALL QA DASHBOARD — Main Script
//  Connects directly to Google Sheets API using
//  service account credentials (JWT / OAuth2).
// ════════════════════════════════════════════════════════

// ────────────────────────────────────────────────
// GOOGLE SHEETS CONFIG
// ────────────────────────────────────────────────
const SHEET_ID = "1U4YsT28mP7HcRJPbd5DHzsQrus6p8mUEvXT70O9pU_w";
const SHEET_RANGE = "Sheet1!A:P"; // Columns A through P

const SERVICE_ACCOUNT = {
  client_email: "sheet-bot@my-n8n-project-491008.iam.gserviceaccount.com",
  private_key: "-----BEGIN PRIVATE KEY-----\nMIIEvQIBADANBgkqhkiG9w0BAQEFAASCBKcwggSjAgEAAoIBAQDB3K6o0KFA4U2k\nPETBm+p2/VzuiD6+GkYPUE9W+uaf1aeuFy7sSF6DseT5ggZPimx3Qv2Aey1JEuLz\ncEArMhOgk02jKvci5NNStPP4IEN6e9d4CLI2zmNCF0UPKQHWs11EQER/ynevrpRL\nLi3aoc0vYqBe6X2HQCOh7hGRmCfCJsCroeR/pFa6kwZyWVlk6sIpfm3XxrRZLPNK\ndbmW/uZsjw9nn+ZaQXUV5qSPpp+fDsfntMTT9T66wuPbo9tB/SSkJjit1GYm18h2\ncbMkuiviV7Ziyvnzffs9In7tEBiTQgZRuTRemMb7FY86mjVQoRUnZXoMAdGs5nZQ\n6TOi5fyxAgMBAAECggEAAwztLahcxTfWYC13moFQ0u8BMZqwvA6PSCnoGbMIgn7a\n7N0eBqdL33Ai7X8riMBhnQ3PjeBCUepLam+7fsKCtw3iVJ02NtUZcy14QlEFps2A\nkjm2zjB4tN9HXan0RrPbVZnaShV+RSQu3rD7FTvjDeoUInIzoLd0aBWmLp+RjpdE\n+SgIAQmNNzPLQ7H2ufepyoe2jifqjDyWPmwaY6TQNQnBYkaZbGIp7Cr36/JonH1o\nMlWuUdA0BTMVM6qnfIZX0tLtSmcGYpnWuIyK8qBC+cZSL8dkPWgWpapNt6Fg8ydR\nti8EaLeP1mgMWHY6HvtNnH/Q7c2ko47Lcxe/rkD9AQKBgQD1Y235VHFToXPoUltm\ntB8GA7u/gAas3lkLh6MVCwPKrve4qHi28kqLIYTf+v9wmbnAUr9UFA+tZfhL8I/V\ntiJo/TYN7mJRuH8WBNsL0dYd+7Y+hpVB5QkG3Frp1pNi9jH8O6JQScueT7AbnzNM\n0HW68cmE3IMtvjR98FoTFP7TwQKBgQDKPtSdo1W0CC02tCLU20XOWGafup6m8Abc\npmAAZbOHBKjr3t7F6EjCB4YNFqZsrBWek89b5g7w/aH33TZdgPld1kpQBsyOCeB3\nwyH7AGwgwiCj1hvF4k/0ATfw9DSy/7v7ESE7Z4kQmQ4B+LkeMX7NAi3RaLJZ6AJW\nPaG9UZmk8QKBgGfOZBtxiW9jgXDqRhgwYl9c/POJ6Uj/1pN2EZs5SaVYVxsaydY6\nsSYiS9+kgqLTpSyi1KVwxyEHXf5iCbbSkcPwOgmyqoz/i2N5MmDRp86PSQ0ySbnS\ndfsdBKifSUI3+/VEFOn6DdUuyMUml8EK/oLS/fjif+u95t7P6orf+t0BAoGBAKCZ\nqCjN7V6bJ5xLC2XQAezL0iKBBT83V5ucGpv2JsvO7XzwbCLoQ+6gHtkB5YJiXICi\ni4VEeRTxs86qQWOa6WqUokpOO92HBlLUB4XUXgjdXyH7Ae7vueHfndafdcG2xkWm\n4qbTnsopYDA8nHPXhgOx+URTSV2PmVt2cZtu0v1hAoGAJjb6GNzJ/Qo8VNVpciiD\nQnFEr4Pzdt0kwmZ9RqC5CkTBDWMPQFncFU2h7k1bT4PDrhRtNhgqOjuCBmz4ogRK\nCLIXCPDSFR5PFdflxnMV0TSsLujZrIV0lgVxuY/Vf3kiIMKNS0E7/vLxbF/UykTV\nrTJB5imd2PExpVorZdTuabI=\n-----END PRIVATE KEY-----\n",
  token_uri: "https://oauth2.googleapis.com/token",
};

// Expected column headers in the Google Sheet
const COLUMN_MAP = {
  date: 0,             // A: Date
  time: 1,             // B: Time
  contractor: 2,       // C: Contractor
  department: 3,       // D: Department
  inbound: 4,          // E: Inbound
  outbound: 5,         // F: Outbound
  lengthEst: 6,        // G: Length (est)
  callerNumber: 7,     // H: Caller Number
  score: 8,            // I: Score
  reason: 9,           // J: Reason
  summary: 10,         // K: Summary
  alert: 11,           // L: Alert
  audioQuality: 12,    // M: Audio Quality
  audioLink: 13,       // N: Audio Link
  perDayEmailStatus: 14,  // O: Per Day Email Status
  perWeekEmailStatus: 15, // P: Per Week Email Status
};

// Chart colors
const COLORS = {
  blue: "#0079F2",
  purple: "#795EFF",
  green: "#009118",
  red: "#A60808",
  pink: "#ec4899",
  orange: "#f97316",
  teal: "#0891b2",
};

// ────────────────────────────────────────────────
// STATE
// ────────────────────────────────────────────────
let statsData = null;
let rawLogs = [];
let charts = {};
let autoRefreshInterval = null;
let isLoading = false;
let isDark = false;
let autoMs = 0;
let cachedAccessToken = null;
let tokenExpiry = 0;

// ────────────────────────────────────────────────
// JWT / AUTH HELPERS (using jsrsasign)
// ────────────────────────────────────────────────

/**
 * Creates a signed JWT and exchanges it for a Google access token.
 */
async function getAccessToken() {
  const now = Math.floor(Date.now() / 1000);

  // Return cached token if still valid
  if (cachedAccessToken && now < tokenExpiry - 60) {
    return cachedAccessToken;
  }

  const header = { alg: "RS256", typ: "JWT" };
  const claimSet = {
    iss: SERVICE_ACCOUNT.client_email,
    scope: "https://www.googleapis.com/auth/spreadsheets.readonly",
    aud: SERVICE_ACCOUNT.token_uri,
    exp: now + 3600,
    iat: now,
  };

  // Create the JWT using jsrsasign
  const sHeader = JSON.stringify(header);
  const sPayload = JSON.stringify(claimSet);
  const sJWT = KJUR.jws.JWS.sign("RS256", sHeader, sPayload, SERVICE_ACCOUNT.private_key);

  // Exchange JWT for an access token
  const response = await fetch(SERVICE_ACCOUNT.token_uri, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
      assertion: sJWT,
    }),
  });

  if (!response.ok) {
    const errBody = await response.text();
    throw new Error(`Token exchange failed (${response.status}): ${errBody}`);
  }

  const tokenData = await response.json();
  cachedAccessToken = tokenData.access_token;
  tokenExpiry = now + (tokenData.expires_in || 3600);

  return cachedAccessToken;
}

/**
 * Fetches data from the Google Sheet.
 */
async function fetchSheetData() {
  const token = await getAccessToken();
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${SHEET_ID}/values/${encodeURIComponent(SHEET_RANGE)}`;

  const response = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });

  if (!response.ok) {
    const errBody = await response.text();
    throw new Error(`Sheets API error (${response.status}): ${errBody}`);
  }

  const data = await response.json();
  return data.values || [];
}

// ────────────────────────────────────────────────
// DATA PARSING & STATS
// ────────────────────────────────────────────────

function normalizeBoolean(val) {
  if (!val) return false;
  const v = String(val).trim().toUpperCase();
  return v === "TRUE" || v === "YES" || v === "1";
}

function parseLength(str) {
  if (!str) return 0;
  const match = str.match(/[\d.]+/);
  return match ? parseFloat(match[0]) : 0;
}

function parseScore(str) {
  if (!str) return 0;
  const val = parseFloat(str);
  return isNaN(val) ? 0 : val;
}

function parseSheetRows(rows) {
  if (!rows || rows.length < 2) return [];

  // First row is headers — skip
  const dataRows = rows.slice(1);

  return dataRows.map((row) => {
    const get = (key) => (row[COLUMN_MAP[key]] || "").trim();
    return {
      date: get("date"),
      time: get("time"),
      contractor: get("contractor"),
      department: get("department"),
      inbound: get("inbound"),
      outbound: get("outbound"),
      lengthEst: get("lengthEst"),
      callerNumber: get("callerNumber"),
      score: get("score"),
      reason: get("reason"),
      summary: get("summary"),
      alert: get("alert"),
      audioQuality: get("audioQuality"),
      audioLink: get("audioLink"),
      perDayEmailStatus: get("perDayEmailStatus"),
      perWeekEmailStatus: get("perWeekEmailStatus"),
    };
  }).filter((r) => r.date); // skip empty rows
}

function computeStats(logs) {
  const totalCalls = logs.length;

  let totalInbound = 0;
  let totalOutbound = 0;
  let totalAlertsTrue = 0;
  let totalAlertsFalse = 0;

  let perDayEmailSent = 0;
  let perDayEmailNotSent = 0;
  let perWeekEmailSent = 0;
  let perWeekEmailNotSent = 0;

  let totalScore = 0;
  let scoredCallsCount = 0;
  let inboundLenTotal = 0;
  let inboundLenCount = 0;
  let outboundLenTotal = 0;
  let outboundLenCount = 0;

  const monthMap = {};
  const deptMap = {};
  const contractorMap = {};

  logs.forEach((log) => {
    const inbound = normalizeBoolean(log.inbound);
    const outbound = normalizeBoolean(log.outbound);
    const alert = normalizeBoolean(log.alert);
    const score = parseScore(log.score);
    const hasScore = !isNaN(parseFloat(log.score)) && String(log.score).trim() !== "";
    const len = parseLength(log.lengthEst);

    if (inbound) totalInbound++;
    if (outbound) totalOutbound++;

    if (alert) totalAlertsTrue++;
    else totalAlertsFalse++;

    if (normalizeBoolean(log.perDayEmailStatus)) perDayEmailSent++;
    else perDayEmailNotSent++;

    if (normalizeBoolean(log.perWeekEmailStatus)) perWeekEmailSent++;
    else perWeekEmailNotSent++;

    if (hasScore) {
      totalScore += score;
      scoredCallsCount++;
    }

    if (inbound && len > 0) {
      inboundLenTotal += len;
      inboundLenCount++;
    }
    if (outbound && len > 0) {
      outboundLenTotal += len;
      outboundLenCount++;
    }

    const dept = log.department || "Unknown";
    if (!deptMap[dept]) deptMap[dept] = { total: 0, alerts: 0 };
    deptMap[dept].total++;

    const contract = log.contractor || "Unknown";
    if (!contractorMap[contract]) contractorMap[contract] = { total: 0, alerts: 0, scoresSum: 0, scoredCount: 0 };
    contractorMap[contract].total++;

    if (alert) {
      deptMap[dept].alerts++;
      contractorMap[contract].alerts++;
    }

    if (hasScore) {
      contractorMap[contract].scoresSum += score;
      contractorMap[contract].scoredCount++;
    }

    if (log.date) {
      const parsed = parseDate(log.date);
      if (parsed) {
        const key = `${parsed.getFullYear()}-${String(parsed.getMonth() + 1).padStart(2, "0")}`;
        if (!monthMap[key]) monthMap[key] = { count: 0, scoreSum: 0, scoredCount: 0 };
        monthMap[key].count++;
        if (hasScore) {
          monthMap[key].scoreSum += score;
          monthMap[key].scoredCount++;
        }
      }
    }
  });

  const avgScoreOverall = scoredCallsCount > 0 ? (totalScore / scoredCallsCount) : 0;
  const avgLenInbound = inboundLenCount > 0 ? (inboundLenTotal / inboundLenCount) : 0;
  const avgLenOutbound = outboundLenCount > 0 ? (outboundLenTotal / outboundLenCount) : 0;

  const sortedMonths = Object.keys(monthMap).sort();
  const monthlyCounts = sortedMonths.map((key) => {
    const [y, m] = key.split("-");
    const monthNames = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const md = monthMap[key];
    return {
      month: `${monthNames[parseInt(m) - 1]} ${y}`,
      count: md.count,
      avgScore: md.scoredCount > 0 ? (md.scoreSum / md.scoredCount) : 0
    };
  });

  const depts = Object.keys(deptMap).map(k => ({
    name: k,
    total: deptMap[k].total,
    alerts: deptMap[k].alerts,
    alertDensity: deptMap[k].total > 0 ? (deptMap[k].alerts / deptMap[k].total) * 100 : 0
  })).sort((a,b) => b.total - a.total);

  const contractors = Object.keys(contractorMap).map(k => {
    const d = contractorMap[k];
    return {
      name: k,
      total: d.total,
      alerts: d.alerts,
      alertRate: d.total > 0 ? (d.alerts / d.total) * 100 : 0,
      avgScore: d.scoredCount > 0 ? (d.scoresSum / d.scoredCount) : 0
    };
  }).sort((a,b) => b.total - a.total);

  return {
    totalCalls,
    totalInbound,
    totalOutbound,
    totalAlertsTrue,
    totalAlertsFalse,
    totalAlerts: totalAlertsTrue + totalAlertsFalse,
    perDayEmailSent,
    perDayEmailNotSent,
    perWeekEmailSent,
    perWeekEmailNotSent,
    monthlyCounts,
    avgScoreOverall,
    avgLenInbound,
    avgLenOutbound,
    depts,
    contractors,
  };
}

/**
 * Parse a date string flexibly (handles many common formats)
 */
function parseDate(dateStr) {
  if (!dateStr) return null;

  // Trim whitespace
  dateStr = dateStr.trim();

  // Try ISO format: YYYY-MM-DD
  let match = dateStr.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) {
    return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3]));
  }

  // Try MM/DD/YYYY or M/D/YYYY (US format)
  match = dateStr.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (match) {
    return new Date(parseInt(match[3]), parseInt(match[1]) - 1, parseInt(match[2]));
  }

  // Try DD-MM-YYYY or D-M-YYYY
  match = dateStr.match(/^(\d{1,2})-(\d{1,2})-(\d{4})/);
  if (match) {
    return new Date(parseInt(match[3]), parseInt(match[2]) - 1, parseInt(match[1]));
  }

  // Try DD.MM.YYYY
  match = dateStr.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (match) {
    return new Date(parseInt(match[3]), parseInt(match[2]) - 1, parseInt(match[1]));
  }

  // Try Month DD, YYYY (e.g. "March 22, 2026")
  match = dateStr.match(/^([A-Za-z]+)\s+(\d{1,2}),?\s*(\d{4})/);
  if (match) {
    const d = new Date(dateStr);
    return isNaN(d.getTime()) ? null : d;
  }

  // Try ordinal date: "8th December 2025", "1st March 2026", "22nd January 2025"
  // Strip ordinal suffixes (st, nd, rd, th) and parse
  const cleaned = dateStr.replace(/(\d+)(st|nd|rd|th)/gi, "$1");
  if (cleaned !== dateStr) {
    // Try "DD Month YYYY" after stripping ordinals
    match = cleaned.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/);
    if (match) {
      const monthNames = {
        january: 0, february: 1, march: 2, april: 3, may: 4, june: 5,
        july: 6, august: 7, september: 8, october: 9, november: 10, december: 11
      };
      const monthNum = monthNames[match[2].toLowerCase()];
      if (monthNum !== undefined) {
        return new Date(parseInt(match[3]), monthNum, parseInt(match[1]));
      }
    }
    // Try native constructor with cleaned string
    const d = new Date(cleaned);
    if (!isNaN(d.getTime())) return d;
  }

  // Fallback: try native Date constructor
  const d = new Date(dateStr);
  return isNaN(d.getTime()) ? null : d;
}

// ────────────────────────────────────────────────
// DARK MODE
// ────────────────────────────────────────────────
const darkToggle = document.getElementById("darkToggle");

function applyDark(dark) {
  isDark = dark;
  document.body.classList.toggle("dark", dark);
  darkToggle.classList.toggle("on", dark);
  localStorage.setItem("cqa-dark", dark ? "1" : "0");
  if (statsData) renderCharts(statsData);
}

darkToggle.addEventListener("click", () => applyDark(!isDark));

(function initDark() {
  const saved = localStorage.getItem("cqa-dark");
  if (saved === "1") {
    applyDark(true);
  }
})();

// ────────────────────────────────────────────────
// CHART HELPERS
// ────────────────────────────────────────────────
function chartTextColor() { return isDark ? "#8ba3be" : "#64748b"; }
function chartGridColor() { return isDark ? "#1e2d42" : "#e2e8f0"; }
function chartBgColor() { return isDark ? "#151f32" : "#ffffff"; }

Chart.defaults.font.family = "'IBM Plex Sans', sans-serif";

function makePie(canvasId, labels, values, colors, legendPosition = "bottom") {
  const ctx = document.getElementById(canvasId).getContext("2d");
  if (charts[canvasId]) { charts[canvasId].destroy(); }
  charts[canvasId] = new Chart(ctx, {
    type: "doughnut",
    data: {
      labels,
      datasets: [{
        data: values,
        backgroundColor: colors,
        borderColor: chartBgColor(),
        borderWidth: 3,
        hoverOffset: 8,
      }]
    },
    options: {
      responsive: true,
      cutout: "62%",
      animation: {
        animateScale: true,
        animateRotate: true,
        duration: 800,
        easing: "easeOutQuart",
      },
      plugins: {
        legend: {
          position: legendPosition,
          labels: {
            color: chartTextColor(),
            padding: 14,
            boxWidth: 12,
            boxHeight: 12,
            borderRadius: 3,
            font: { size: 12, weight: "500" },
          }
        },
        tooltip: {
          backgroundColor: isDark ? "#1e2d42" : "#1e293b",
          titleColor: "#fff",
          bodyColor: "#e2eaf4",
          borderColor: isDark ? "#2d4058" : "#334155",
          borderWidth: 1,
          cornerRadius: 8,
          padding: 10,
          callbacks: {
            label(ctx) {
              const total = ctx.dataset.data.reduce((a, b) => a + b, 0);
              const pct = total ? ((ctx.parsed / total) * 100).toFixed(1) : 0;
              return ` ${ctx.label}: ${ctx.parsed.toLocaleString()} (${pct}%)`;
            }
          }
        }
      }
    }
  });
}

function makeBar(canvasId, labels, values, color) {
  const ctx = document.getElementById(canvasId).getContext("2d");
  if (charts[canvasId]) { charts[canvasId].destroy(); }

  const grad = ctx.createLinearGradient(0, 0, 0, 280);
  grad.addColorStop(0, color + "cc");
  grad.addColorStop(1, color + "22");

  charts[canvasId] = new Chart(ctx, {
    type: "bar",
    data: {
      labels,
      datasets: [{
        label: "Calls",
        data: values,
        backgroundColor: grad,
        borderColor: color,
        borderWidth: 1.5,
        borderRadius: 6,
        borderSkipped: false,
      }]
    },
    options: {
      responsive: true,
      animation: {
        duration: 800,
        easing: "easeOutQuart",
      },
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: isDark ? "#1e2d42" : "#1e293b",
          titleColor: "#fff",
          bodyColor: "#e2eaf4",
          borderColor: isDark ? "#2d4058" : "#334155",
          borderWidth: 1,
          cornerRadius: 8,
          padding: 10,
          callbacks: {
            label(ctx) { return ` ${ctx.parsed.y.toLocaleString()} calls`; }
          }
        }
      },
      scales: {
        x: {
          ticks: { color: chartTextColor(), font: { size: 11 } },
          grid: { color: chartGridColor(), drawBorder: false },
        },
        y: {
          beginAtZero: true,
          ticks: {
            color: chartTextColor(),
            font: { size: 11 },
            stepSize: 1,
            callback(v) { return Number.isInteger(v) ? v : ""; }
          },
          grid: { color: chartGridColor(), drawBorder: false },
        }
      }
    }
  });
}

function makeLine(canvasId, labels, values, color) {
  const ctx = document.getElementById(canvasId).getContext("2d");
  if (charts[canvasId]) { charts[canvasId].destroy(); }

  const grad = ctx.createLinearGradient(0, 0, 0, 280);
  grad.addColorStop(0, color + "44");
  grad.addColorStop(1, color + "00");

  charts[canvasId] = new Chart(ctx, {
    type: "line",
    data: {
      labels,
      datasets: [{
        label: "Avg Score",
        data: values,
        backgroundColor: grad,
        borderColor: color,
        borderWidth: 2,
        fill: true,
        tension: 0.3,
        pointBackgroundColor: color,
        pointBorderColor: chartBgColor(),
        pointBorderWidth: 2,
        pointRadius: 4,
        pointHoverRadius: 6,
      }]
    },
    options: {
      responsive: true,
      animation: { duration: 800, easing: "easeOutQuart" },
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: isDark ? "#1e2d42" : "#1e293b",
          titleColor: "#fff", bodyColor: "#e2eaf4",
          borderColor: isDark ? "#2d4058" : "#334155", borderWidth: 1, cornerRadius: 8, padding: 10,
          callbacks: {
            label(ctx) { return ` Avg Score: ${ctx.parsed.y.toFixed(1)}`; }
          }
        }
      },
      scales: {
        x: {
          ticks: { color: chartTextColor(), font: { size: 11 } },
          grid: { color: chartGridColor(), drawBorder: false },
        },
        y: {
          beginAtZero: true,
          ticks: { color: chartTextColor(), font: { size: 11 } },
          grid: { color: chartGridColor(), drawBorder: false },
        }
      }
    }
  });
}

// ────────────────────────────────────────────────
// SHOW / HIDE STATES
// ────────────────────────────────────────────────
function showChart(id) {
  const skel = document.getElementById(id + "Skeleton");
  const chart = document.getElementById(id + "Chart");
  const err = document.getElementById(id + "Error");
  if (skel) skel.style.display = "none";
  if (chart) chart.style.display = "block";
  if (err) err.style.display = "none";
}

function showSkeleton(id) {
  const skel = document.getElementById(id + "Skeleton");
  const chart = document.getElementById(id + "Chart");
  const err = document.getElementById(id + "Error");
  if (skel) skel.style.display = "block";
  if (chart) chart.style.display = "none";
  if (err) err.style.display = "none";
}

function showError(id) {
  const skel = document.getElementById(id + "Skeleton");
  const chart = document.getElementById(id + "Chart");
  const err = document.getElementById(id + "Error");
  if (skel) skel.style.display = "none";
  if (chart) chart.style.display = "none";
  if (err) err.style.display = "flex";
}

// ────────────────────────────────────────────────
// KPI RENDERING
// ────────────────────────────────────────────────
function pct(part, total) {
  if (!total) return "0%";
  return ((part / total) * 100).toFixed(1) + "%";
}

function animateValue(el, target, isFloat = false) {
  const duration = 600;
  const startTime = performance.now();
  const startText = (el.textContent || "0").replace(/[^\d.]/g, '') || "0";
  const startVal = parseFloat(startText) || 0;

  function step(now) {
    const progress = Math.min((now - startTime) / duration, 1);
    const eased = 1 - Math.pow(1 - progress, 3); // ease-out cubic
    const current = startVal + (target - startVal) * eased;
    el.textContent = isFloat ? current.toFixed(1) : Math.round(current).toLocaleString();
    if (progress < 1) requestAnimationFrame(step);
  }

  requestAnimationFrame(step);
}

function renderKPIs(s) {
  const kpiTotal = document.getElementById("kpiTotal");
  const kpiInbound = document.getElementById("kpiInbound");
  const kpiOutbound = document.getElementById("kpiOutbound");
  const kpiAlerts = document.getElementById("kpiAlerts");
  const kpiAvgScore = document.getElementById("kpiAvgScore");

  animateValue(kpiTotal, s.totalCalls);
  document.getElementById("kpiTotalSub").textContent = "All recorded call logs";

  animateValue(kpiInbound, s.totalInbound);
  document.getElementById("kpiInboundSub").textContent = pct(s.totalInbound, s.totalCalls) + " of total";

  animateValue(kpiOutbound, s.totalOutbound);
  document.getElementById("kpiOutboundSub").textContent = pct(s.totalOutbound, s.totalCalls) + " of total";

  animateValue(kpiAlerts, s.totalAlertsTrue);
  document.getElementById("kpiAlertsSub").textContent = pct(s.totalAlertsTrue, s.totalAlerts) + " alert rate";

  if (kpiAvgScore) {
    animateValue(kpiAvgScore, s.avgScoreOverall, true);
    document.getElementById("kpiAvgScoreSub").textContent = "Overall avg rating";
  }
}

// ────────────────────────────────────────────────
// CHART RENDERING
// ────────────────────────────────────────────────
function renderCharts(s) {
  // Monthly Call Volume and Avg Score
  if (s.monthlyCounts && s.monthlyCounts.length > 0) {
    showChart("month");
    makeBar("monthChart",
      s.monthlyCounts.map(m => m.month),
      s.monthlyCounts.map(m => m.count),
      COLORS.blue
    );

    showChart("monthScore");
    makeLine("monthScoreChart",
      s.monthlyCounts.map(m => m.month),
      s.monthlyCounts.map(m => m.avgScore),
      COLORS.purple
    );
  } else {
    showError("month");
    showError("monthScore");
  }

  // Length by direction
  if (s.avgLenInbound > 0 || s.avgLenOutbound > 0) {
    showChart("length");
    makeBar("lengthChart",
      ["Inbound", "Outbound"],
      [s.avgLenInbound, s.avgLenOutbound],
      COLORS.teal
    );
  } else {
    showError("length");
  }

  // Dept Breakdown
  if (s.depts && s.depts.length > 0) {
    showChart("dept");
    makePie("deptChart",
      s.depts.map(d => d.name),
      s.depts.map(d => d.total),
      [COLORS.blue, COLORS.purple, COLORS.green, COLORS.orange, COLORS.pink, COLORS.teal, COLORS.red]
    );
  } else {
    showError("dept");
  }

  // Alert Density
  if (s.depts && s.depts.length > 0) {
    showChart("alertDensity");
    makeBar("alertDensityChart",
      s.depts.map(d => d.name),
      s.depts.map(d => d.alertDensity),
      COLORS.red
    );
  } else {
    showError("alertDensity");
  }

  // Leaderboard
  const ls = document.getElementById("leaderboardSkeleton");
  const lt = document.getElementById("contractorTable");
  const ltb = document.getElementById("contractorTbody");
  if (s.contractors && s.contractors.length > 0 && ls && lt && ltb) {
    ls.style.display = "none";
    lt.style.display = "table";
    ltb.innerHTML = "";
    s.contractors.forEach(c => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${c.name}</td>
        <td style="text-align:right">${c.total.toLocaleString()}</td>
        <td style="text-align:right">${c.alerts.toLocaleString()}</td>
        <td style="text-align:right">${c.alertRate.toFixed(1)}%</td>
        <td style="text-align:right">${c.avgScore.toFixed(1)}</td>
      `;
      ltb.appendChild(tr);
    });
  } else if (ls && lt) {
    ls.innerHTML = '<div class="error-state"><span>No data available</span></div>';
    ls.style.display = "block";
    lt.style.display = "none";
  }

  // Inbound vs Outbound pie chart
  if (s.totalInbound + s.totalOutbound > 0) {
    makePie("iobChart",
      ["Inbound", "Outbound"],
      [s.totalInbound, s.totalOutbound],
      [COLORS.green, COLORS.orange]
    );
    showChart("iob");
  } else {
    showError("iob");
  }

  // Alert status pie chart
  if (s.totalAlerts > 0) {
    makePie("alertChart",
      ["Alert: Yes", "Alert: No"],
      [s.totalAlertsTrue, s.totalAlertsFalse],
      [COLORS.red, COLORS.blue]
    );
    showChart("alert");
  } else {
    showError("alert");
  }

  // Per Day Email status
  if (s.perDayEmailSent + s.perDayEmailNotSent > 0) {
    makePie("dayEmailChart",
      ["Sent ✓", "Not Sent ✗"],
      [s.perDayEmailSent, s.perDayEmailNotSent],
      [COLORS.green, COLORS.purple]
    );
    showChart("dayEmail");
  } else {
    showError("dayEmail");
  }

  // Per Week Email status
  if (s.perWeekEmailSent + s.perWeekEmailNotSent > 0) {
    makePie("weekEmailChart",
      ["Sent ✓", "Not Sent ✗"],
      [s.perWeekEmailSent, s.perWeekEmailNotSent],
      [COLORS.teal, COLORS.pink]
    );
    showChart("weekEmail");
  } else {
    showError("weekEmail");
  }
}

// ────────────────────────────────────────────────
// DATA FETCHING (from Google Sheets)
// ────────────────────────────────────────────────
function setStatus(state, text) {
  const dot = document.getElementById("statusDot");
  const span = document.getElementById("statusText");
  dot.className = "status-dot" + (state === "error" ? " error" : state === "loading" ? " loading" : "");
  span.textContent = text;
}

async function fetchData() {
  if (isLoading) return;
  isLoading = true;

  const icon = document.getElementById("refreshIcon");
  icon.classList.add("refresh-spinning");
  setStatus("loading", "Fetching data from Google Sheets…");

  try {
    const rows = await fetchSheetData();

    if (!rows || rows.length < 2) {
      throw new Error("Sheet is empty or has no data rows.");
    }

    rawLogs = parseSheetRows(rows);
    statsData = computeStats(rawLogs);

    // Debug logging
    console.log("Raw logs sample (first 3):", rawLogs.slice(0, 3));
    console.log("Stats computed:", statsData);
    console.log("Monthly counts:", statsData.monthlyCounts);

    renderKPIs(statsData);
    renderCharts(statsData);

    const now = new Date().toLocaleTimeString();
    setStatus("ok", `Last updated at ${now} · ${rawLogs.length} call records`);
  } catch (err) {
    console.error("Fetch error:", err);
    setStatus("error", `Failed to load: ${err.message}`);
    ["month", "monthScore", "iob", "alert", "dayEmail", "weekEmail", "length", "dept", "alertDensity"].forEach(showError);
  } finally {
    isLoading = false;
    icon.classList.remove("refresh-spinning");
  }
}

// ────────────────────────────────────────────────
// AUTO-REFRESH
// ────────────────────────────────────────────────
function setAutoRefresh(ms) {
  autoMs = ms;
  clearInterval(autoRefreshInterval);
  if (ms > 0) autoRefreshInterval = setInterval(fetchData, ms);

  // Update checkmarks
  const checks = { 0: "check-manual", 30000: "check-30s", 60000: "check-1m", 300000: "check-5m" };
  Object.entries(checks).forEach(([k, id]) => {
    const el = document.getElementById(id);
    if (el) el.style.display = (+k === ms) ? "inline" : "none";
  });
}

// ────────────────────────────────────────────────
// UI CONTROLS
// ────────────────────────────────────────────────
document.getElementById("refreshBtn").addEventListener("click", fetchData);
document.getElementById("printBtn").addEventListener("click", () => window.print());

// Refresh dropdown
const refreshArrow = document.getElementById("refreshArrow");
const refreshMenu = document.getElementById("refreshMenu");

refreshArrow.addEventListener("click", (e) => {
  e.stopPropagation();
  refreshMenu.classList.toggle("open");
});

document.addEventListener("click", () => refreshMenu.classList.remove("open"));
refreshMenu.addEventListener("click", e => e.stopPropagation());

document.querySelectorAll("#refreshMenu button[data-ms]").forEach(btn => {
  btn.addEventListener("click", () => {
    setAutoRefresh(parseInt(btn.dataset.ms));
    refreshMenu.classList.remove("open");
  });
});

// CSV export
document.getElementById("csvBtn").addEventListener("click", () => {
  if (!rawLogs.length) { alert("No data to export yet. Refresh first."); return; }
  const headers = ["Date", "Time", "Contractor", "Department", "Inbound", "Outbound", "Length", "Caller Number", "Score", "Reason", "Summary", "Alert", "Audio Quality", "Audio Link", "Per Day Email", "Per Week Email"];
  const rows = rawLogs.map(r => [
    r.date, r.time, r.contractor, r.department,
    r.inbound, r.outbound, r.lengthEst, r.callerNumber,
    r.score, r.reason, r.summary, r.alert,
    r.audioQuality, r.audioLink, r.perDayEmailStatus, r.perWeekEmailStatus
  ].map(v => JSON.stringify(v ?? "")).join(","));

  const csv = [headers.join(","), ...rows].join("\n");
  const blob = new Blob([csv], { type: "text/csv" });
  const url = URL.createObjectURL(blob);
  const a = Object.assign(document.createElement("a"), {
    href: url,
    download: "call-qa-logs-" + new Date().toISOString().slice(0, 10) + ".csv"
  });
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
});

// ────────────────────────────────────────────────
// INIT
// ────────────────────────────────────────────────
["month", "monthScore", "iob", "alert", "dayEmail", "weekEmail", "length", "dept", "alertDensity"].forEach(showSkeleton);
fetchData();
