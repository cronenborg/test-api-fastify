// bulkCreateCustomers.js
// Usage: node bulkCreateCustomers2.js "./file.xlsx"

const axios = require("axios");
const XLSX = require("xlsx");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

// ---- Config da ENV
const API_URL = process.env.API_URL;
const API_BEARER = process.env.API_BEARER;
const API_SUBSCRIPTION_KEY = process.env.API_SUBSCRIPTION_KEY;

const urlCustomers = API_URL + "/backoffice/customers";
const urlTeams = API_URL + "/backoffice/teams";

if (!API_BEARER || !API_SUBSCRIPTION_KEY) {
  console.error("Errore: API_BEARER e/o API_SUBSCRIPTION_KEY mancanti. Impostali nel file .env.");
  process.exit(1);
}

// ---- Range di test
const testStart = 1;   // prima riga dati (Excel row 2)
const testStop  = 20000; // esclusivo

// ---- Helpers
function genVat11() {
  const first = Math.floor(Math.random() * 9) + 1;
  let rest = "";
  for (let i = 0; i < 10; i++) rest += Math.floor(Math.random() * 10).toString();
  return `${first}${rest}`;
}
function toNumberOr(value, fallback = 0) {
  const n = Number(String(value).toString().replace(",", ".").trim());
  return Number.isFinite(n) ? n : fallback;
}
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
    "User-Agent": "Mozilla/5.0",
  };
}

// ---- Colonne (0-based index in sheet_to_json {header:1})
const COLS = {
  B_name: 1,
  C_email: 2,
  E_teamName: 4,
  I_currency: 8,
  K_exchangePct: 10,
  L_advPct: 11,
  Z_hatId: 25,
  O_customerId: 14, // col O
  AA_teamId: 26,    // col AA
  AF_flag: 31,      // col AF
  AG_teamFlag: 32,  // col AG
};

async function fetchTeamId(teamName) {
  try {
    const res = await axios.get(urlTeams, {
      headers: buildHeaders(),
      params: {
        limit: 1,
        offset: 0,
        search: teamName,
        social: "META"
      },
      timeout: 30000
    });
    if (res.data?.items?.length > 0) {
      return res.data.items[0].id;
    }
    return null;
  } catch (err) {
    console.error(`[ERR] fetchTeamId(${teamName})`, err.response?.data || err.message);
    return null;
  }
}

async function main() {
  const xlsxPath = process.argv[2];
  if (!xlsxPath) {
    console.error('Specifica il percorso del file. Esempio: node bulkCreateCustomers.js "./file.xlsx"');
    process.exit(1);
  }

  const absPath = path.resolve(xlsxPath);
  if (!fs.existsSync(absPath)) {
    console.error(`File non trovato: ${absPath}`);
    process.exit(1);
  }

  const wb = XLSX.readFile(absPath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  const dataRows = rows.slice(1);

  // Applica filtro range
  const filteredRows = dataRows.map((r, idx) => ({ row: r, idx }))
                               .filter(e => e.idx >= testStart && e.idx < testStop);

  // Group by customer name (col B)
  const grouped = {};
  filteredRows.forEach(e => {
    const name = String(e.row[COLS.B_name]).trim();
    if (!name) return;
    if (!grouped[name]) grouped[name] = [];
    grouped[name].push(e);
  });

  for (const [custName, entries] of Object.entries(grouped)) {
    // Skip se AF = 1
    if (entries.some(e => String(e.row[COLS.AF_flag]).trim() === "1")) {
      console.log(`[SKIP] ${custName} già processato (AF=1)`);
      continue;
    }

    const sample = entries[0].row;
    const email = String(sample[COLS.C_email]).trim() || `noemail+${custName}@example.com`;
    const teamName = String(sample[COLS.E_teamName]).trim() || `Team ${custName}`;
    let currency = String(sample[COLS.I_currency]).trim() || "USD";
    if (currency !== "USD" || currency !== "EUR" || currency !== "ARS") {
      currency = "USD";
    }

    let exchangePct = toNumberOr(sample[COLS.K_exchangePct], 0);
    if (exchangePct < 0) exchangePct = 0;
    let advPct = toNumberOr(sample[COLS.L_advPct], 0);
    if (advPct < 0) advPct = 0;

    // HAT ID logico su "White/Grey"
    let hatId = 1;
    const hatValue = String(sample[COLS.Z_hatId]).trim().toLowerCase();
    if (hatValue === "grey") {
      hatId = 2;
    } else if (hatValue === "white") {
      hatId = 1;
    }

    const vat = genVat11();

    const payload = {
      name: custName,
      email,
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
        currency,
        adv_percentage: advPct,
        exchange_percentage: exchangePct,
        hat_id: hatId,
        is_sheet: true,
        type: "STANDARD",
        low_alert_percentage: 0,
        high_alert_percentage: 0
      },
      signed_with_id: 2,
      company_name: custName,
      vat_number: vat,
      plan: { required: false, tier: 1 },
      billing_address: {
        company_name: custName,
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
      const res = await axios.post(urlCustomers, payload, { headers: buildHeaders(), timeout: 30000 });
      const custId = res.data?.id || "";

      // Aggiorna excel: customerId + AF=1
      entries.forEach(e => {
        e.row[COLS.O_customerId] = custId;
        e.row[COLS.AF_flag] = 1;
      });

      // Cerca il teamId
      const teamId = await fetchTeamId(teamName);
      if (teamId) {
        dataRows.forEach(r => {
          if (String(r[COLS.E_teamName]).trim() === teamName) {
            r[COLS.AA_teamId] = teamId;
            r[COLS.AG_teamFlag] = 1;
          }
        });
      }

      console.log(`[OK] ${custName} -> customerId=${custId}, teamId=${teamId || "?"}`);
    } catch (err) {
      if (err.response?.status === 409) {
        entries.forEach(e => { e.row[COLS.AF_flag] = 1; });
        console.log(`[CONFLICT] ${custName} -> AF=1`);
      } else {
        console.error(`[ERR] ${custName}`, err.response?.data || err.message);
      }
    }
  }

  // ---- FIX: normalizza righe per scrittura
  const newData = [rows[0], ...dataRows];
  const maxCols = 40; // assicurati che copra AF/AG
  newData.forEach(r => {
    for (let i = 0; i < maxCols; i++) {
      if (typeof r[i] === "undefined") r[i] = "";
    }
  });

  const newWs = XLSX.utils.aoa_to_sheet(newData);
  wb.Sheets[wb.SheetNames[0]] = newWs;
  XLSX.writeFile(wb, absPath);
  console.log(`Aggiornato file: ${absPath}`);
}

main().catch(e => {
  console.error("Errore non gestito:", e);
  process.exit(1);
});
