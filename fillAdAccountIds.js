// fillAdAccountIds.js
// Usage: node fillAdAccountIds.js "./file.xlsx"

const XLSX = require("xlsx");
const { Pool } = require("pg");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

const pool = new Pool({
  host: process.env.PGHOST,
  port: Number(process.env.PGPORT || 5432),
  database: process.env.PGDATABASE,
  user: process.env.PGUSER,
  password: process.env.PGPASSWORD,
  ssl: process.env.PGSSL === "true" ? { rejectUnauthorized: false } : undefined,
});

// ---- Colonne (0-based)
const COLS = {
  G_metaAdAccountId: 6, // "id_account" in Excel
  AI_adAccountId: 34,   // nuova colonna "ad_account_id"
};

// ---- Query (prepared)
const SQL_FIND = `
  SELECT id
  FROM ad_accounts
  WHERE meta_ad_account_id = $1
  LIMIT 1
`;

async function main() {
  const xlsxPath = process.argv[2];
  if (!xlsxPath) {
    console.error('Specifica il percorso del file. Esempio: node fillAdAccountIds.js "./file.xlsx"');
    process.exit(1);
  }

  const absPath = path.resolve(xlsxPath);
  if (!fs.existsSync(absPath)) {
    console.error(`File non trovato: ${absPath}`);
    process.exit(1);
  }

  // Carica Excel
  const wb = XLSX.readFile(absPath);
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  if (!rows || rows.length < 2) {
    console.error("Foglio vuoto o senza righe dati.");
    process.exit(1);
  }

  // Assicura header "ad_account_id" su AI
  rows[0][COLS.AI_adAccountId] = rows[0][COLS.AI_adAccountId] || "ad_account_id";

  const dataRows = rows.slice(1);

  const client = await pool.connect();
  try {
    // Cache locale: meta_ad_account_id -> id | null
    const cache = new Map();

    for (let i = 0; i < dataRows.length; i++) {
      const row = dataRows[i];
      const excelRowNum = i + 2; // per log

      const metaIdRaw = row[COLS.G_metaAdAccountId];
      const metaId = String(metaIdRaw || "").trim();

      if (!metaId) {
        // nessun id account in G → pulisci AI
        row[COLS.AI_adAccountId] = "";
        continue;
      }

      // Se già presente un valore in AI, non lo sovrascrivo
      if (String(row[COLS.AI_adAccountId] || "").trim() !== "") {
        continue;
      }

      // Cache hit
      if (cache.has(metaId)) {
        const cached = cache.get(metaId);
        row[COLS.AI_adAccountId] = cached ?? "";
        continue;
      }

      // Query DB
      try {
        const { rows: dbRows } = await client.query(SQL_FIND, [metaId]);
        const foundId = dbRows?.[0]?.id ?? null;

        // Scrive in Excel
        row[COLS.AI_adAccountId] = foundId ?? "";

        // Aggiorna cache
        cache.set(metaId, foundId);

        if (foundId) {
          console.log(`[FOUND] riga ${excelRowNum}: meta_ad_account_id="${metaId}" -> id=${foundId}`);
        } else {
          console.log(`[NOT FOUND] riga ${excelRowNum}: meta_ad_account_id="${metaId}"`);
        }
      } catch (err) {
        console.error(`[ERR] riga ${excelRowNum} query DB`, err.message || err);
        // in caso di errore non scrivo niente
        row[COLS.AI_adAccountId] = "";
      }
    }
  } finally {
    client.release();
    await pool.end();
  }

  // Normalizza righe e salva
  const newData = [rows[0], ...dataRows];
  const maxCols = Math.max(
    ...newData.map(r => r.length),
    COLS.AI_adAccountId + 1
  );
  newData.forEach(r => {
    for (let c = 0; c < maxCols; c++) {
      if (typeof r[c] === "undefined") r[c] = "";
    }
  });

  const newWs = XLSX.utils.aoa_to_sheet(newData);
  wb.Sheets[sheetName] = newWs;
  XLSX.writeFile(wb, absPath);
  console.log(`Aggiornato file: ${absPath}`);
}

main().catch(err => {
  console.error("Errore non gestito:", err);
  process.exit(1);
});
