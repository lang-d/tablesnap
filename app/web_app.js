import { fileToSheets } from "./data_importers.js";
import { buildXlsxBytes } from "./xlsx_builder.js";
import { buildCsvString, buildTsvString, buildJsonExport, buildMarkdownTable } from "./exporters.js";
import {
  STORE_CONFIG,
  FREE_DAILY_XLSX_LIMIT,
  FREE_ROW_LIMIT,
  canExportXlsx,
  recordXlsxUsage,
  activateLicenseKey,
} from "./license.js";

const STORAGE_KEY = "tablesnap_web_state_v1";

const SAMPLES = {
  csv: `SKU,Product Name,Tracking Number,Unit Price,Margin,ZIP Code
004819,"Titanium Pot, 750ml",123456789012345678,$49.90,34.5%,02138
009122,"Carbon Trek Poles (Pair)",987654321098765432,$89.00,41.2%,00501
003044,"Alpine Storm Tent 2P",445566778899001122,$289.00,38.0%,07030
007715,"Merino Base Crew",778899001122334455,$78.00,45.6%,01801
001208,"Hydro Vacuum Bottle 1L",112233445566778899,$34.50,52.1%,02806`,
  jsonl: `{"orderId":"123456789012345678","zip":"02138","total":"$138.90","items":[{"sku":"004819","qty":1,"price":"$49.90"},{"sku":"009122","qty":1,"price":"$89.00"}]}
{"orderId":"987654321098765432","zip":"00501","total":"$289.00","items":[{"sku":"003044","qty":1,"price":"$289.00"}]}`,
  md: `| SKU | Item | Tracking ID | Price | Margin |
| --- | --- | --- | --- | --- |
| 004819 | Titanium Pot | 123456789012345678 | $49.90 | 34.5% |
| 009122 | Carbon Poles | 987654321098765432 | $89.00 | 41.2% |
| 003044 | Alpine Tent | 445566778899001122 | $289.00 | 38.0% |`,
};

let state = loadState();
let currentMode = "csv";
let sheets = [];
let activeSheetIdx = 0;

const $ = (id) => document.getElementById(id);

function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? { isPro: false, lastXlsxDate: "", xlsxUsedToday: 0, licenseKey: "", ...JSON.parse(raw) } : { isPro: false, lastXlsxDate: "", xlsxUsedToday: 0, licenseKey: "" };
  } catch {
    return { isPro: false, lastXlsxDate: "", xlsxUsedToday: 0, licenseKey: "" };
  }
}

function saveState(next) {
  state = next;
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch {
    // ignore storage errors
  }
  renderQuota();
}

function toast(msg, isErr = false) {
  const el = $("appToast");
  if (!el) return;
  el.textContent = msg;
  el.className = `toast${isErr ? " err" : ""}`;
  el.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { el.hidden = true; }, 4500);
}

function renderQuota() {
  const q = canExportXlsx(state);
  const badge = $("quotaBadge");
  if (q.isPro) {
    badge.textContent = "PRO ACTIVE · Unlimited .xlsx & Unlimited Rows";
    badge.className = "quota-pill pro";
  } else {
    badge.textContent = `Free today: ${q.remaining}/${FREE_DAILY_XLSX_LIMIT} .xlsx exports (max ${FREE_ROW_LIMIT} rows/sheet)`;
    badge.className = "quota-pill";
  }
  const st = $("licenseStatus");
  if (st && state.isPro && state.licenseKey) st.textContent = `Pro License Active: ${state.licenseKey.slice(0, 8)}…`;
}

function isProtectedValue(val) {
  const s = String(val ?? "").trim();
  return /^0\d+$/.test(s) || /^\d{12,}$/.test(s);
}

function parseCurrentInput() {
  const raw = ($("dataInput").value || "").trim();
  if (!raw) { sheets = []; renderPreview(); return; }
  const fakeName = currentMode === "jsonl" ? "data.jsonl" : currentMode === "md" ? "table.md" : "data.csv";
  try {
    sheets = fileToSheets(raw, fakeName);
  } catch (err) {
    sheets = [];
    $("previewMeta").textContent = `Parse error: ${err.message}`;
    $("previewTableWrap").replaceChildren();
    return;
  }
  if (activeSheetIdx >= sheets.length) activeSheetIdx = 0;
  renderPreview();
}

function renderPreview() {
  const tabs = $("sheetTabs");
  const wrap = $("previewTableWrap");
  const meta = $("previewMeta");
  tabs.replaceChildren();
  wrap.replaceChildren();
  if (!sheets.length) {
    meta.textContent = "No rows detected.";
    return;
  }
  sheets.forEach((sh, idx) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `tab-btn${idx === activeSheetIdx ? " active" : ""}`;
    b.textContent = `${sh.name} (${Math.max(0, sh.rows.length - 1)})`;
    b.addEventListener("click", () => { activeSheetIdx = idx; renderPreview(); });
    tabs.appendChild(b);
  });

  const sh = sheets[activeSheetIdx];
  const rows = sh.rows || [];
  meta.textContent = `${sheets.length} sheet${sheets.length === 1 ? "" : "s"} · ${Math.max(0, rows.length - 1)} data rows · Yellow cells = protected as exact text`;
  const table = document.createElement("table");
  table.className = "preview-tbl";
  const maxShow = Math.min(rows.length, 15);
  for (let r = 0; r < maxShow; r++) {
    const tr = document.createElement("tr");
    (rows[r] || []).forEach((cell) => {
      const el = document.createElement(r === 0 ? "th" : "td");
      const str = String(cell ?? "");
      el.textContent = str;
      if (r > 0 && $("optLeadingZero").checked && isProtectedValue(str)) {
        el.className = "cell-safe";
        el.title = "Protected as exact text string in Excel (no stripped zero / scientific notation)";
      }
      tr.appendChild(el);
    });
    table.appendChild(tr);
  }
  wrap.appendChild(table);
}

function downloadBlob(data, filename, mime) {
  const blob = data instanceof Uint8Array ? new Blob([data], { type: mime }) : new Blob([data], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function init() {
  const input = $("dataInput");
  if (!input) return;
  input.value = SAMPLES.csv;
  renderQuota();
  parseCurrentInput();

  document.querySelectorAll("[data-sample]").forEach((btn) => {
    btn.addEventListener("click", () => {
      currentMode = btn.dataset.sample;
      document.querySelectorAll("[data-sample]").forEach((b) => b.classList.toggle("active", b === btn));
      input.value = SAMPLES[currentMode];
      activeSheetIdx = 0;
      parseCurrentInput();
    });
  });

  $("uploadDataInput").addEventListener("change", async (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    const ext = (f.name.split(".").pop() || "").toLowerCase();
    currentMode = (ext === "json" || ext === "jsonl" || ext === "ndjson") ? "jsonl" : (ext === "md" ? "md" : "csv");
    input.value = await f.text();
    activeSheetIdx = 0;
    parseCurrentInput();
    toast(`Loaded ${f.name} (${sheets.length} sheet(s)).`);
  });

  let timer;
  input.addEventListener("input", () => {
    clearTimeout(timer);
    timer = setTimeout(parseCurrentInput, 180);
  });
  $("optLeadingZero").addEventListener("change", renderPreview);

  $("downloadXlsxBtn").addEventListener("click", () => {
    const q = canExportXlsx(state);
    if (!q.allowed) {
      $("unlockDetails").open = true;
      toast(`Daily free limit (${FREE_DAILY_XLSX_LIMIT} .xlsx exports) reached. Unlock Pro ($6.90, $5.52 w/ NEWYEAR27) for unlimited exports!`, true);
      return;
    }
    if (!sheets.length) { toast("Paste or upload valid table data first.", true); return; }
    let outSheets = sheets;
    let truncated = false;
    if (!state.isPro) {
      outSheets = sheets.map((sh) => {
        if (sh.rows.length > FREE_ROW_LIMIT + 1) {
          truncated = true;
          return { ...sh, rows: sh.rows.slice(0, FREE_ROW_LIMIT + 1) };
        }
        return sh;
      });
    }
    const bytes = buildXlsxBytes(outSheets, {
      preserveLeadingZeros: $("optLeadingZero").checked,
      parseNumbers: $("optNumbers").checked,
      freezeHeader: $("optFreeze").checked,
      imageFormulas: false,
    });
    downloadBlob(bytes, "tablesnap_safe_export.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    if (!state.isPro) saveState(recordXlsxUsage(state));
    toast(truncated ? `Exported ${outSheets.length} sheet(s) (Free cap: ${FREE_ROW_LIMIT} rows/sheet).` : `Downloaded safe ${outSheets.length}-sheet Excel (.xlsx)!`);
  });

  $("downloadCsvBtn").addEventListener("click", () => {
    const sh = sheets[activeSheetIdx];
    if (!sh) return;
    downloadBlob(buildCsvString(sh.rows), `${sh.name || "tablesnap"}.csv`, "text/csv;charset=utf-8");
    toast("Downloaded UTF-8 BOM CSV.");
  });

  $("copyTsvBtn").addEventListener("click", async () => {
    const sh = sheets[activeSheetIdx];
    if (!sh) return;
    try {
      await navigator.clipboard.writeText(buildTsvString(sh.rows));
      toast("Copied clean TSV — paste directly into Excel or Google Sheets!");
    } catch {
      toast("Clipboard permission denied; download CSV instead.", true);
    }
  });

  $("downloadJsonBtn").addEventListener("click", () => {
    const sh = sheets[activeSheetIdx];
    if (!sh) return;
    downloadBlob(buildJsonExport(sh.rows), `${sh.name || "tablesnap"}.json`, "application/json;charset=utf-8");
    toast("Downloaded JSON.");
  });

  $("downloadMdBtn").addEventListener("click", () => {
    const sh = sheets[activeSheetIdx];
    if (!sh) return;
    downloadBlob(buildMarkdownTable(sh.rows), `${sh.name || "tablesnap"}.md`, "text/markdown;charset=utf-8");
    toast("Downloaded Markdown table.");
  });

  $("activateBtn").addEventListener("click", async () => {
    const key = $("licenseInput").value.trim();
    const st = $("licenseStatus");
    st.textContent = "Verifying with Creem…";
    const res = await activateLicenseKey(key, fetch, "TableSnap Web");
    if (res.ok) {
      saveState({ ...state, isPro: true, licenseKey: res.licenseKey, instanceId: res.instanceId });
      st.textContent = "Pro activated! Unlimited rows & multi-sheet .xlsx unlocked.";
      toast("TableSnap Pro unlocked!");
    } else {
      st.textContent = res.error;
      toast(res.error, true);
    }
  });

  ["ctaBuy", "buyBtnPlayground", "buyBtnPricing"].forEach((id) => {
    const el = $(id);
    if (el) el.href = STORE_CONFIG.checkoutUrl;
  });
}

init();

if (document.documentElement.lang === "zh-CN") {
  const m = {
    downloadXlsxBtn: "下载防丢前导零 .xlsx",
    downloadCsvBtn: "导出 CSV",
    copyTsvBtn: "复制粘贴到飞书/表格",
    downloadJsonBtn: "JSON",
    downloadMdBtn: "Markdown",
    buyBtnPlayground: "解锁 Pro ($6.90)",
    buyBtnPricing: "购买 TableSnap Pro — $6.90",
    buyBundleBtn: "六合一套装 — $14.90",
    activateBtn: "激活密钥",
  };
  for (const [id, txt] of Object.entries(m)) { const el = document.getElementById(id); if (el) el.textContent = txt; }
  const li = document.getElementById("licenseInput"); if (li) li.placeholder = "粘贴 Creem.io 永久激活码…";
  const sm = document.querySelector("#unlockDetails summary"); if (sm) sm.textContent = "已有 Pro 激活码？点击此处直接激活（网页版 / VS Code / 浏览器扩展通用）";
  const qb = document.getElementById("quotaBadge"); if (qb && !qb.classList.contains("pro")) qb.textContent = qb.textContent.replace("Free today:", "今日免费额度:").replace(".xlsx exports (max", "次 Excel 导出（每表≤").replace("rows/sheet)", "行）");
}
