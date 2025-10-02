// bulkCreateCustomers.js
// Usage: node bulkCreateCustomers.js "./file.xlsx"

const axios = require("axios");
const XLSX = require("xlsx");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

// ---- Config da ENV (non hardcodare segreti in codice)
const API_URL = process.env.API_URL;
const API_BEARER = process.env.API_BEARER; // "Bearer eyJ..."
const API_SUBSCRIPTION_KEY = process.env.API_SUBSCRIPTION_KEY;
const testStart = 1000;
const testStop = 100000;

const url = API_URL+"/backoffice/customers";

if (!API_BEARER || !API_SUBSCRIPTION_KEY) {
  console.error("Errore: API_BEARER e/o API_SUBSCRIPTION_KEY mancanti. Impostali nel file .env.");
  process.exit(1);
}

// ---- Helper: genera VAT a 11 cifre (non leading zeros garantito)
function genVat11() {
  // prima cifra 1-9, poi 10 cifre 0-9
  const first = Math.floor(Math.random() * 9) + 1;
  let rest = "";
  for (let i = 0; i < 10; i++) rest += Math.floor(Math.random() * 10).toString();
  return `${first}${rest}`;
}

// ---- Helper: parsing sicuro di numeri, con default
function toNumberOr(value, fallback = 0) {
  const n = Number(String(value).toString().replace(",", ".").trim());
  return Number.isFinite(n) ? n : fallback;
}

// ---- HTTP client headers
function buildHeaders() {
  return {
    "sec-ch-ua-platform": '"Windows"',
    "Authorization": API_BEARER,
    "Referer": "",
    "sec-ch-ua": '"Chromium";v="140", "Not=A?Brand";v="24", "Google Chrome";v="140"',
    "sec-ch-ua-mobile": "?0",
    "Ocp-Apim-Subscription-Key": API_SUBSCRIPTION_KEY,
    "Accept": "application/json, text/plain, */*",
    "Content-Type": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36",
  };
}

// ---- Mappa colonne (0-based index su header:1)
const COLS = {
  B_name: 1,   // "name" + "company_name" + billing.company_name
  C_email: 2,  // email + billing.company_email
  E_teamName: 4,
  I_currency: 8,
  K_exchangePct: 10,
  L_advPct: 11,
  Z_hatId: 25,
};

async function main() {
  const xlsxPath = process.argv[2];
  if (!xlsxPath) {
    console.error("Specifica il percorso del file xlsx. Esempio: node bulkCreateCustomers.js \"Copia di Missing teams da associare .xlsx\"");
    process.exit(1);
  }

  const absPath = path.resolve(xlsxPath);
  if (!fs.existsSync(absPath)) {
    console.error(`File non trovato: ${absPath}`);
    process.exit(1);
  }

  // Legge workbook
  const wb = XLSX.readFile(absPath);
  const firstSheetName = wb.SheetNames[0];
  const ws = wb.Sheets[firstSheetName];

  // sheet_to_json con header:1 -> matrice [ [row0], [row1], ... ]
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

  if (!rows || rows.length < 2) {
    console.error("Il foglio sembra vuoto o senza righe dati (serve almeno header + una riga).");
    process.exit(1);
  }

  // Assumiamo header in riga 0; dati da riga 1 in poi.
  const dataRows = rows.slice(1);

  const seenCustomers = new Set(); // dedup su COL B (name/company)
  let success = 0;
  let skipped = 0;
  let failed = 0;

  for (let i = testStart; i < dataRows.length; i++) {

    if (i === testStop) {
      console.log(`\n[DEBUG] testStop raggiunto a riga ${i}. Interrompo qui.`);
      break;
    }
    const r = dataRows[i];

    const name = String(r[COLS.B_name] ?? "").trim();
    if (!name) {
      skipped++;
      continue; // niente cliente senza nome
    }

    if (seenCustomers.has(name)) {
      skipped++;
      continue; // 1 richiesta per cliente (COL B) unico
    }
    seenCustomers.add(name);

    const email = String(r[COLS.C_email] ?? "").trim();
    const teamName = String(r[COLS.E_teamName] ?? "").trim() || `Team ${name}`;
    const currency = String(r[COLS.I_currency] ?? "").trim() || "USD";

    const exchangePct = toNumberOr(r[COLS.K_exchangePct], 0);
    const advPct = toNumberOr(r[COLS.L_advPct], 0);
    const hatIdRaw = toNumberOr(r[COLS.Z_hatId], 1);
    const hat_id = Number.isFinite(hatIdRaw) && hatIdRaw > 0 ? Math.floor(hatIdRaw) : 1;

    const vat = parseInt(genVat11());

    // payload conforme alle tue specifiche
    const payload = {
      name: name,
      email: email || `noemail+${name.replace(/\s+/g, ".").toLowerCase()}@example.com`, // fallback minimale
      language: "EN",
      is_trusted: false,
      data_consent: true,
      type: "B2C_PRIVATE",
      status: "ACTIVE",
      tenant_id: 1,
      sales_acquisition_id: "nello.s@whitelist.pro",
      sales_retention_id: "nello.s@whitelist.pro",
      team: {
        name: teamName,
        social: "META",
        ad_accounts_requests_limit: 0,
        currency: currency,
        adv_percentage: advPct,
        exchange_percentage: exchangePct,
        hat_id: hat_id,
        is_sheet: true,
        type: "STANDARD",
        low_alert_percentage: 0,
        high_alert_percentage: 0
      },
      signed_with_id: 2,
      company_name: name,
      vat_number: vat,
      plan: {
        required: false,
        tier: 1
      },
      billing_address: {
        company_name: name,
        company_email: email,
        company_address: "-",
        company_city: "-",
        company_state: "-",
        company_zip_code: "-",
        country_id: 103,
        vat_number: vat,
        automatic_quote: false
      }
    };

    try {
      const res = await axios.post(url, payload, { headers: buildHeaders(), timeout: 30000 });
      console.log(`[OK] Row ${i + 2} - ${name} -> id:`, res.data?.id ?? "(no id)");
      success++;
      // rate limit prudente (se serve)
      await new Promise((r) => setTimeout(r, 200));
    } catch (err) {
      failed++;
      const errData = err.response?.data;
      console.error(`[ERR] Row ${i + 2} - ${name}`, errData || err.message);
      // continua con il prossimo
      await new Promise((r) => setTimeout(r, 200));
    }
  }

  console.log(`\nFATTO. Successi: ${success}, Skippati: ${skipped}, Falliti: ${failed}. Unici (COL B): ${seenCustomers.size}`);
}

main().catch((e) => {
  console.error("Errore non gestito:", e);
  process.exit(1);
});
