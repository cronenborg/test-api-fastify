// findCustomers_optimized.js
// Usage: node findCustomers.js "./file.xlsx"

const axios = require("axios");
const XLSX = require("xlsx");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

const API_URL = process.env.API_URL;
const API_BEARER = process.env.API_BEARER;
const API_SUBSCRIPTION_KEY = process.env.API_SUBSCRIPTION_KEY;

if (!API_BEARER || !API_SUBSCRIPTION_KEY) {
  console.error("Errore: API_BEARER e/o API_SUBSCRIPTION_KEY mancanti. Impostali nel file .env.");
  process.exit(1);
}

const urlCustomers = API_URL + "/backoffice/customers";

function buildHeaders() {
  return {
    "Authorization": API_BEARER,
    "Ocp-Apim-Subscription-Key": API_SUBSCRIPTION_KEY,
    "Accept": "application/json, text/plain, */*",
    "Content-Type": "application/json",
    "User-Agent": "Mozilla/5.0"
  };
}

// Colonne (0-based)
const COLS = {
  B_name: 1,        // Nome customer
  O_customerId: 14, // Customer ID
  AF_flag: 31       // AF: 1 se trovato, 0 se non trovato
};

async function searchCustomerByName(name) {
  const params = { search: name, offset: 0, limit: 1 };
  const res = await axios.get(urlCustomers, { headers: buildHeaders(), params, timeout: 30000 });
  const id = res.data?.items?.length > 0 ? res.data.items[0].id : null;
  return id;
}

async function main() {
  const xlsxPath = process.argv[2];
  if (!xlsxPath) {
    console.error('Specifica il percorso del file. Esempio: node findCustomers_optimized.js "./file.xlsx"');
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

  // Cache per nome: { name -> { id: string|null, found: 1|0 } }
  const cache = new Map();

  let prevName = null;
  let prevResult = null; // { id, found }

  for (let i = 0; i < dataRows.length; i++) {
    const row = dataRows[i];
    const name = String(row[COLS.B_name] || "").trim();
    if (!name) {
      // Nessun nome: svuota ID e metti AF=0
      row[COLS.O_customerId] = "";
      row[COLS.AF_flag] = 0;
      continue;
    }

    // Se stesso nome della riga precedente -> riusa prevResult
    if (prevName && name === prevName && prevResult) {
      if (prevResult.found === 1) {
        row[COLS.O_customerId] = prevResult.id;
        row[COLS.AF_flag] = 1;
      } else {
        row[COLS.O_customerId] = "";
        row[COLS.AF_flag] = 0;
      }
      // passa avanti senza chiamare API
      continue;
    }

    // Se in cache (anche non consecutivo), riusa cache
    if (cache.has(name)) {
      const cached = cache.get(name);
      if (cached.found === 1) {
        row[COLS.O_customerId] = cached.id;
        row[COLS.AF_flag] = 1;
      } else {
        row[COLS.O_customerId] = "";
        row[COLS.AF_flag] = 0;
      }
      // aggiorna "previous"
      prevName = name;
      prevResult = cached;
      continue;
    }

    // Nome nuovo: chiama API una volta
    try {
      const id = await searchCustomerByName(name);
      const found = id ? 1 : 0;

      if (found) {
        row[COLS.O_customerId] = id;
        row[COLS.AF_flag] = 1;
        console.log(`[FOUND] riga ${i + 2}: ${name} -> ${id}`);
      } else {
        row[COLS.O_customerId] = "";
        row[COLS.AF_flag] = 0;
        console.log(`[NOT FOUND] riga ${i + 2}: ${name}`);
      }

      const result = { id: id || null, found };
      cache.set(name, result);
      prevName = name;
      prevResult = result;

    } catch (err) {
      // In caso di errore API: non segniamo trovato, svuotiamo ID
      row[COLS.O_customerId] = "";
      row[COLS.AF_flag] = 0;
      prevName = name;
      prevResult = { id: null, found: 0 };
      console.error(`[ERR] riga ${i + 2}: ${name}`, err.response?.data || err.message);
      // Continua con la riga successiva
    }
  }

  // Normalizza e salva
  const newData = [rows[0], ...dataRows];
  const maxCols = 40;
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
