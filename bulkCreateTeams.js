// bulkCreateTeams.js
// Usage: node bulkCreateTeams.js "./file.xlsx"

const axios = require("axios");
const XLSX = require("xlsx");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

// ---- ENV
const API_META_URL = process.env.API_META_URL;
const API_URL = process.env.API_URL;
const API_BEARER = process.env.API_BEARER;
const API_SUBSCRIPTION_KEY = process.env.API_SUBSCRIPTION_KEY;

if (!API_BEARER || !API_SUBSCRIPTION_KEY) {
  console.error("Errore: manca API_BEARER o API_SUBSCRIPTION_KEY nel .env");
  process.exit(1);
}

const urlCreateTeam = API_META_URL + "/backoffice/teams";
const urlSearchTeams = API_URL + "/backoffice/teams";

// ---- Range di test (header=0, prima riga dati=1)
const testStart = 1;   // inclusivo → Excel row 2
const testStop  = 12000; // esclusivo

// ---- Colonne (0-based)
const COLS = {
  B_name: 1,         // customer name (non usato qui, ma utile per debug)
  C_email: 2,        // email (non usata qui)
  E_teamName: 4,     // TEAM NAME
  I_currency: 8,     // currency
  K_exchangePct: 10, // exchange %
  L_advPct: 11,      // adv %
  O_customerId: 14,  // customer_id richiesto dall'API
  Z_hat: 25,         // "White" | "Grey"
  AA_teamId: 26      // TEAM ID da scrivere
};

// ---- Headers
function buildMetaHeaders() {
  return {
    "Accept": "application/json, text/plain, */*",
    "Authorization": API_BEARER,
    "Content-Type": "application/json",
    "Ocp-Apim-Subscription-Key": API_SUBSCRIPTION_KEY,
  };
}
function buildRegistryHeaders() {
  return {
    "Authorization": API_BEARER,
    "Ocp-Apim-Subscription-Key": API_SUBSCRIPTION_KEY,
    "Content-Type": "application/json",
  };
}

// ---- Utils
function toNumberOr(v, fallback = 0) {
  const n = Number(String(v ?? "").toString().replace(",", ".").trim());
  return Number.isFinite(n) ? n : fallback;
}
function hatIdFromCell(v) {
  const t = String(v ?? "").trim().toLowerCase();
  if (t === "grey") return 2;
  // default / "white"
  return 1;
}

async function fetchTeamIdByName(teamName) {
  try {
    const res = await axios.get(urlSearchTeams, {
      headers: buildRegistryHeaders(),
      params: {
        limit: 1,
        offset: 0,
        search: teamName,
        social: "META"
      },
      timeout: 30000
    });
    return res.data?.items?.[0]?.id ?? null;
  } catch (err) {
    console.error(`[ERR] fetchTeamIdByName("${teamName}")`, err.response?.data || err.message);
    return null;
  }
}

async function createTeam(payload) {
  const res = await axios.post(urlCreateTeam, payload, { headers: buildMetaHeaders(), timeout: 30000 });
  console.log("createTeam response:", res.data);
  return res.data;
}

async function main() {
  const xlsxPath = process.argv[2];
  if (!xlsxPath) {
    console.error('Specifica il file Excel. Esempio: node bulkCreateTeams.js "./file.xlsx"');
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
  if (!rows || rows.length < 2) {
    console.error("Foglio vuoto o senza righe dati.");
    process.exit(1);
  }
  const dataRows = rows.slice(1);

  // Applica range e raggruppa per TEAM NAME
  const filtered = dataRows.map((r, idx) => ({ row: r, idx }))
                           .filter(e => e.idx >= testStart && e.idx < testStop);

  const groups = new Map(); // teamName -> [entries]
  for (const e of filtered) {
    const teamName = String(e.row[COLS.E_teamName] || "").trim();
    if (!teamName) continue;
    if (!groups.has(teamName)) groups.set(teamName, []);
    groups.get(teamName).push(e);
  }

  // Cache per team già gestiti
  const doneTeams = new Set();

  for (const [teamName, entries] of groups.entries()) {
    if (doneTeams.has(teamName)) continue;

    // Se AA già presente in una riga del gruppo, NON ricreare
    const hasTeamIdAlready = entries.some(e => String(e.row[COLS.AA_teamId] || "").trim() !== "");
    if (hasTeamIdAlready) {
      console.log(`[SKIP] "${teamName}" già con TEAM ID in AA`);
      doneTeams.add(teamName);
      continue;
    }

    // customer_id: prendi dalla O della prima riga valida nel gruppo
    const sampleWithCust = entries.find(e => String(e.row[COLS.O_customerId] || "").trim() !== "");
    if (!sampleWithCust) {
      console.log(`[SKIP] "${teamName}" - nessun customerId in colonna O`);
      doneTeams.add(teamName);
      continue;
    }

    const sample = sampleWithCust.row;
    const customerId = Number(String(sample[COLS.O_customerId]).trim());
    if (!Number.isFinite(customerId)) {
      console.log(`[SKIP] "${teamName}" - customerId non valido in colonna O`);
      doneTeams.add(teamName);
      continue;
    }

    // Parametri team dal sample
    let currency = String(sample[COLS.I_currency] || "").trim() || "USD";
    if (currency !== "USD" && currency !== "EUR" && currency !== "ARS" ) {
      console.log(`[WARN] "${teamName}" - currency "${currency}" non valida, uso "USD"`);
      currency = "USD";
    }

    let advPct = toNumberOr(sample[COLS.L_advPct], 0);
    if (advPct < 0) {
      console.log(`[WARN] "${teamName}" - advPct < 0, uso 0`);
      advPct = 0;
    }

    let exchPct = toNumberOr(sample[COLS.K_exchangePct], 0);
    if (exchPct < 0) {
      console.log(`[WARN] "${teamName}" - exchangePct < 0, uso 0`);
      exchPct = 0;
    }

    let hatId = 1;
    const hatValue = String(sample[COLS.Z_hat]).trim().toLowerCase();
    if (hatValue === "grey") {
      hatId = 2;
    } else if (hatValue === "white") {
      hatId = 1;
    }

    const payload = {
      name: teamName,
      ad_accounts_requests_limit: 0,
      currency: currency,
      customer_id: customerId,
      tenant_id: 1,
      adv_percentage: advPct,
      exchange_percentage: exchPct,
      hat_id: hatId,
      is_sheet: true,
      type: "STANDARD",
      low_alert_percentage: 0,
      high_alert_percentage: 0
    };

    try {
      const created = await createTeam(payload);
      const teamId = created?.id;
      if (!teamId) {
        console.warn(`[WARN] Creato team "${teamName}" ma nessun id in risposta`);
      }

      // Scrivi TEAM ID in AA su tutte le righe dello stesso team
      dataRows.forEach(r => {
        if (String(r[COLS.E_teamName]).trim() === teamName) {
          r[COLS.AA_teamId] = teamId || "";
        }
      });

      console.log(`[OK] Team "${teamName}" creato -> id=${teamId}`);
      doneTeams.add(teamName);

    } catch (err) {
      if (err.response?.status === 409) {
        // Team esiste già: prova a recuperare l'id e scriverlo
        const existingId = await fetchTeamIdByName(teamName);
        if (existingId) {
          dataRows.forEach(r => {
            if (String(r[COLS.E_teamName]).trim() === teamName) {
              r[COLS.AA_teamId] = existingId;
            }
          });
          console.log(`[CONFLICT] "${teamName}" già esiste -> id=${existingId} (scritto in AA)`);
        } else {
          console.log(`[CONFLICT] "${teamName}" già esiste ma non sono riuscito a leggerne l'id`);
        }
        doneTeams.add(teamName);
      } else {
        console.error(`[ERR] Creazione team "${teamName}"`, err.response?.data || err.message);
        // non bloccare: passa al prossimo
      }
    }
  }

  // Normalizza e salva
  const newData = [rows[0], ...dataRows];
  const maxCols = 40; // assicurati che copra AA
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

main().catch(err => {
  console.error("Errore non gestito:", err);
  process.exit(1);
});
