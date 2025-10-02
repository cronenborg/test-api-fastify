// findTeams_optimized_fixed.js
// Usage: node findTeams_optimized.js "./file.xlsx"

const axios = require("axios");
const XLSX = require("xlsx");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

// ==== CONFIG
// ATTENZIONE: per i TEAM usa /dev/registry (NON v2)
const API_URL_REGISTRY = (process.env.API_URL);
const API_BEARER = process.env.API_BEARER;
const API_SUBSCRIPTION_KEY = process.env.API_SUBSCRIPTION_KEY;

if (!API_BEARER || !API_SUBSCRIPTION_KEY) {
  console.error("Errore: API_BEARER e/o API_SUBSCRIPTION_KEY mancanti. Impostali nel file .env.");
  process.exit(1);
}

const urlTeams = API_URL_REGISTRY + "/backoffice/teams";

// Range di test (header=0, prima riga dati=1)
const testStart = 1;   // inclusivo → Excel row 2
const testStop  = 100000; // esclusivo (metti un numero alto per tutto il file)

// ==== HEADERS
function buildHeaders() {
  return {
    "Authorization": API_BEARER,
    "Ocp-Apim-Subscription-Key": API_SUBSCRIPTION_KEY,
    "Accept": "application/json, text/plain, */*",
    "Content-Type": "application/json",
    "User-Agent": "Mozilla/5.0"
  };
}

// ==== COLONNE (0-based)
const COLS = {
  E_teamName: 4,   // Nome team
  AA_teamId: 26,   // TEAM ID
  AG_flag: 32      // AG: 1 se trovato, 0 se non trovato
};

// ==== SEARCH
async function searchTeamByNameStrict(teamName) {
  // 1) chiama API con search=<teamName>, social=META
  const params = {
    search: teamName,
    social: "META",
    offset: 0,
    limit: 1,
  };

  const res = await axios.get(urlTeams, { headers: buildHeaders(), params, timeout: 30000 });
  const items = res.data?.items || [];

  if (items.length === 0) return null;

  // 2) prova match ESATTO (case-sensitive, poi case-insensitive)
  let exact = items.find(x => String(x.name) === teamName);
  if (exact) return exact.id ?? null;

  exact = items.find(x => String(x.name).trim().toLowerCase() === teamName.trim().toLowerCase());
  if (exact) return exact.id ?? null;

  // 3) fallback: se proprio non c'è esatto, prendi il primo (ma lo logghiamo)
  // Questo evita "sempre lo stesso" solo se la search è coerente per teamName distinto
  const fallback = items[0];
  console.warn(`[WARN] Nessun match esatto per "${teamName}". Uso fallback: "" (id=)`);
  return "";
}

async function main() {
  const xlsxPath = process.argv[2];
  if (!xlsxPath) {
    console.error('Specifica il percorso del file. Esempio: node findTeams_optimized_fixed.js "./file.xlsx"');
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
  const filtered = dataRows.map((r, idx) => ({ row: r, idx }))
                           .filter(e => e.idx >= testStart && e.idx < testStop);

  // Cache per nome team: name -> { id: string|null, found: 1|0 }
  const cache = new Map();

  let prevName = null;
  let prevResult = null; // { id, found }

  for (const { row, idx } of filtered) {
    const teamName = String(row[COLS.E_teamName] || "").trim();

    if (!teamName) {
      row[COLS.AA_teamId] = "";
      row[COLS.AG_flag] = 0;
      continue;
    }

    // Short-circuit: stesso nome della riga precedente
    if (prevName && teamName === prevName && prevResult) {
      if (prevResult.found === 1) {
        row[COLS.AA_teamId] = prevResult.id;
        row[COLS.AG_flag] = 1;
      } else {
        row[COLS.AA_teamId] = "";
        row[COLS.AG_flag] = 0;
      }
      continue;
    }

    // Cache globale
    if (cache.has(teamName)) {
      const cached = cache.get(teamName);
      row[COLS.AA_teamId] = cached.found ? cached.id : "";
      row[COLS.AG_flag] = cached.found;
      prevName = teamName;
      prevResult = cached;
      continue;
    }

    // Chiamata API una sola volta per teamName
    try {
      const id = await searchTeamByNameStrict(teamName);
      const found = id ? 1 : 0;

      if (found) {
        row[COLS.AA_teamId] = id;
        row[COLS.AG_flag] = 1;
        console.log(`[FOUND] riga ${idx + 2}: "${teamName}" -> id=${id}`);
      } else {
        row[COLS.AA_teamId] = "";
        row[COLS.AG_flag] = 0;
        console.log(`[NOT FOUND] riga ${idx + 2}: "${teamName}"`);
      }

      const result = { id: id || null, found };
      cache.set(teamName, result);
      prevName = teamName;
      prevResult = result;

    } catch (err) {
      row[COLS.AA_teamId] = "";
      row[COLS.AG_flag] = 0;
      prevName = teamName;
      prevResult = { id: null, found: 0 };
      console.error(`[ERR] riga ${idx + 2}: "${teamName}"`, err.response?.data || err.message);
    }
  }

  // Scrittura file: normalizza
  const newData = [rows[0], ...dataRows];
  const maxCols = 40; // copre AA(26) e AG(32)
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
