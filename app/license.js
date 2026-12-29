/**
 * TableSnap — Zero-Server Freemium Quota & Creem.io Keyless License Manager
 * - Free forever: Unlimited CSV (UTF-8 BOM), TSV/Sheets Copy, Markdown & JSON + 3 Excel (.xlsx) exports/day (up to 100 rows)
 * - Pro Lifetime ($12.90 via Creem.io — direct Alipay payout, $0 upfront):
 *   Unlimited rows, unlimited .xlsx, multi-sheet workbooks, repeating card/list Excel export, and =IMAGE() formulas
 */

export const FREE_DAILY_XLSX_LIMIT = 3;
export const FREE_ROW_LIMIT = 100;

export const STORE_CONFIG = {
  provider: "creem",
  creemProductId: "prod_79DNaxPBOszkiGXMWEFqNv",
  checkoutUrl: "https://www.creem.io/product/prod_79DNaxPBOszkiGXMWEFqNv",
  creemActivateEndpoint: "https://api.creem.io/v1/client/licenses/activate",
};

export function todayKey(now = new Date()) {
  return now.toISOString().slice(0, 10);
}

export function canExportXlsx(state = {}, now = new Date()) {
  if (state.isPro) {
    return { allowed: true, remaining: Infinity, rowLimit: Infinity, isPro: true };
  }
  const today = todayKey(now);
  const used = state.lastXlsxDate === today ? Number(state.xlsxUsedToday || 0) : 0;
  const remaining = Math.max(0, FREE_DAILY_XLSX_LIMIT - used);
  return { allowed: remaining > 0, remaining, used, rowLimit: FREE_ROW_LIMIT, isPro: false };
}

export function recordXlsxUsage(state = {}, now = new Date()) {
  const today = todayKey(now);
  const used = state.lastXlsxDate === today ? Number(state.xlsxUsedToday || 0) : 0;
  return {
    ...state,
    lastXlsxDate: today,
    xlsxUsedToday: used + 1,
  };
}

/**
 * Activate a Creem.io Pro License Key via Creem's keyless client endpoint (zero backend, zero secret API key).
 */
export async function activateLicenseKey(licenseKey, fetchImpl = fetch, instanceName = "TableSnap Browser") {
  const cleanKey = String(licenseKey || "").trim();
  if (cleanKey.length < 8) {
    return { ok: false, error: "Please enter a valid license key." };
  }
  try {
    const res = await fetchImpl(STORE_CONFIG.creemActivateEndpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ key: cleanKey, instance_name: instanceName }),
    });
    const data = await res.json().catch(() => ({}));
    if (res.ok && (data.status === "active" || data.activated === true || data.id)) {
      return {
        ok: true,
        isPro: true,
        licenseKey: cleanKey,
        instanceId: data.instance?.id || data.id || "",
        activatedAt: new Date().toISOString(),
      };
    }
    const errMsg = Array.isArray(data.message)
      ? data.message.join("; ")
      : (data.message || data.error || `Invalid license key (HTTP ${res.status})`);
    return { ok: false, error: errMsg };
  } catch (err) {
    return { ok: false, error: `Network error: ${err.message}` };
  }
}
