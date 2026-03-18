/**
 * Open Points Proxy Server
 * ─────────────────────────
 * Fetches your SharePoint / OneDrive Excel file server-side
 * (bypassing browser CORS restrictions), parses it with xlsx,
 * and exposes it as a clean JSON API for the dashboard.
 *
 * Endpoints:
 *   GET /api/data        → all rows as JSON
 *   GET /api/data?refresh=1  → force cache refresh
 *   GET /health          → server status
 */

require("dotenv").config();
const express = require("express");
const cors    = require("cors");
const axios   = require("axios");
const XLSX    = require("xlsx");

const app  = express();
const PORT = process.env.PORT || 3000;
const ALLOWED_ORIGIN  = process.env.ALLOWED_ORIGIN  || "*";
const CACHE_SECONDS   = parseInt(process.env.CACHE_SECONDS || "300");
const EXCEL_URL_ENV   = process.env.EXCEL_URL || "";

// ── CORS ──────────────────────────────────────────────────────────
app.use(cors({
  origin: ALLOWED_ORIGIN,
  methods: ["GET"],
}));
app.use(express.json());

// ── Serve the dashboard HTML from /public ─────────────────────────
app.use(express.static(__dirname + "/../public"));

// ── In-memory cache ───────────────────────────────────────────────
let cache = {
  data:      null,
  fetchedAt: null,
  url:       null,
};

function isCacheValid(url) {
  if (!cache.data || cache.url !== url) return false;
  const age = (Date.now() - cache.fetchedAt) / 1000;
  return age < CACHE_SECONDS;
}

// ── Build a direct-download URL from a SharePoint/OneDrive share link ─
function resolveDownloadUrl(rawUrl) {
  const u = rawUrl.trim();

  // Already a direct xlsx/csv url
  if (/\.(xlsx|xls|csv)(\?|$)/i.test(u)) return u;

  // SharePoint / OneDrive for Business
  if (u.includes("sharepoint.com") || u.includes("my.sharepoint.com")) {
    const sep = u.includes("?") ? "&" : "?";
    return u + sep + "download=1";
  }

  // OneDrive personal (1drv.ms short link) — resolve via API
  if (u.includes("1drv.ms") || u.includes("onedrive.live.com")) {
    try {
      const b64 = Buffer.from(u).toString("base64")
        .replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
      return `https://api.onedrive.com/v1.0/shares/u!${b64}/root/content`;
    } catch (e) {}
  }

  // Google Sheets published link
  if (u.includes("docs.google.com/spreadsheets")) {
    const m = u.match(/\/d\/([^/]+)/);
    if (m) return `https://docs.google.com/spreadsheets/d/${m[1]}/export?format=xlsx`;
  }

  return u; // fallback — try as-is
}

// ── Column name normalizer ─────────────────────────────────────────
function norm(k) {
  return (k || "").toString().toLowerCase().trim()
    .replace(/\s+/g, " ")
    .replace(/[^a-z0-9 /]/g, "");
}

const COL_MAP = {
  "sr no":               "sr",
  "sr. no":              "sr",
  "sr":                  "sr",
  "project name":        "module",
  "stakeholder hod":     "stakeholder",
  "stakeholder":         "stakeholder",
  "discussion points":   "discussion",
  "discussion point":    "discussion",
  "points":              "discussion",
  "responsibility":      "responsibility",
  "approval":            "approval",
  "qa":                  "qa",
  "gap / action point":  "gap",
  "gap/action point":    "gap",
  "gap  action point":   "gap",
  "gap action point":    "gap",
  "gap":                 "gap",
  "target date":         "target",
  "target":              "target",
  "status":              "status",
  "review":              "review",
  "remarks":             "remarks",
  "priority":            "priority",
};

function mapRow(rawObj) {
  const out = {};
  for (const [rawKey, val] of Object.entries(rawObj)) {
    const mapped = COL_MAP[norm(rawKey)];
    if (mapped) out[mapped] = (val === null || val === undefined) ? "" : String(val).trim();
  }
  // Skip completely empty rows
  if (!out.discussion && !out.module) return null;
  // Defaults
  out.sr         = out.sr         || "";
  out.module     = out.module     || "Other";
  out.stakeholder= out.stakeholder|| "";
  out.discussion = out.discussion || "";
  out.responsibility = out.responsibility || "";
  out.approval   = out.approval   || "";
  out.qa         = out.qa         || "";
  out.gap        = out.gap        || "—";
  out.target     = out.target     || "—";
  out.status     = out.status     || "";
  out.review     = out.review     || "—";
  out.remarks    = out.remarks    || "—";
  out.priority   = out.priority   || "Medium";
  return out;
}

// ── Fetch + parse Excel ────────────────────────────────────────────
async function fetchAndParse(excelUrl) {
  const downloadUrl = resolveDownloadUrl(excelUrl);
  console.log(`[proxy] Fetching: ${downloadUrl}`);

  const response = await axios.get(downloadUrl, {
    responseType: "arraybuffer",
    timeout: 15000,
    maxRedirects: 5,
    headers: {
      "User-Agent": "Mozilla/5.0 (compatible; OpenPointsProxy/1.0)",
      "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, */*",
    },
  });

  const contentType = response.headers["content-type"] || "";

  // If server returned HTML (login page / error), reject early
  if (contentType.includes("text/html")) {
    throw new Error(
      "Server returned an HTML page instead of the Excel file. " +
      "Make sure the share link is set to 'Anyone with link can view'."
    );
  }

  const workbook = XLSX.read(response.data, { type: "buffer", cellDates: true });

  const allRows = [];
  workbook.SheetNames.forEach((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    const json  = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    json.forEach((raw) => {
      const mapped = mapRow(raw);
      if (mapped) allRows.push(mapped);
    });
  });

  if (allRows.length === 0) {
    throw new Error(
      "Excel parsed but no data rows found. " +
      "Check that row 1 has column headers: Sr. No, Project Name, Discussion Points, Status, Priority…"
    );
  }

  return allRows;
}

// ── API: GET /api/data ─────────────────────────────────────────────
app.get("/api/data", async (req, res) => {
  // Accept URL from query param OR env variable
  const excelUrl = (req.query.url || EXCEL_URL_ENV || "").trim();

  if (!excelUrl) {
    return res.status(400).json({
      error: "No Excel URL configured. Pass ?url=YOUR_SHARE_LINK or set EXCEL_URL in .env",
    });
  }

  const forceRefresh = req.query.refresh === "1";

  // Serve from cache if fresh
  if (!forceRefresh && isCacheValid(excelUrl)) {
    console.log(`[proxy] Cache hit (${Math.round((Date.now() - cache.fetchedAt) / 1000)}s old)`);
    return res.json({
      source: "cache",
      fetchedAt: cache.fetchedAt,
      count: cache.data.length,
      data: cache.data,
    });
  }

  try {
    const data = await fetchAndParse(excelUrl);
    cache = { data, fetchedAt: Date.now(), url: excelUrl };
    console.log(`[proxy] Fetched ${data.length} rows from Excel`);
    return res.json({
      source: "live",
      fetchedAt: cache.fetchedAt,
      count: data.length,
      data,
    });
  } catch (err) {
    console.error(`[proxy] Error: ${err.message}`);
    // Return cached data if available, even if stale
    if (cache.data && cache.url === excelUrl) {
      console.log("[proxy] Returning stale cache after fetch error");
      return res.json({
        source: "stale-cache",
        fetchedAt: cache.fetchedAt,
        error: err.message,
        count: cache.data.length,
        data: cache.data,
      });
    }
    return res.status(502).json({ error: err.message });
  }
});

// ── API: GET /health ───────────────────────────────────────────────
app.get("/health", (req, res) => {
  res.json({
    status: "ok",
    uptime: Math.round(process.uptime()),
    cacheAge: cache.fetchedAt ? Math.round((Date.now() - cache.fetchedAt) / 1000) : null,
    cachedRows: cache.data ? cache.data.length : 0,
    excelUrlConfigured: !!EXCEL_URL_ENV,
  });
});

// ── Start ──────────────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log(`
╔══════════════════════════════════════════════╗
║   Open Points Proxy Server                   ║
║   Running on  http://localhost:${PORT}          ║
║                                              ║
║   Dashboard : http://localhost:${PORT}          ║
║   API       : http://localhost:${PORT}/api/data ║
║   Health    : http://localhost:${PORT}/health   ║
╚══════════════════════════════════════════════╝
  `);
  if (!EXCEL_URL_ENV) {
    console.warn("⚠  EXCEL_URL not set in .env — pass ?url= in each API request, or add it to .env");
  }
});
