// insertTeamAdAccounts.js
// Usage: node insertTeamAdAccounts.js "./file.xlsx"

const XLSX = require("xlsx");
const { Pool } = require("pg");
require("dotenv").config();
const fs = require("fs");
const path = require("path");

// ====== Config: range di test (header=0, prima riga dati=1)
const testStart = 1;    // inclusivo → Excel row 2
const testStop  = 100000;  // esclusivo; metti un numero più piccolo per test
const DRY_RUN   = false; // true = non inserisce, logga soltanto

// ====== Colonne (0-based)
const COLS = {
  F_alias: 5,      // "ad_account_alias"
  AA_teamId: 26,   // team_id
  AI_adAccId: 34,  // ad_account_id
};

// ====== Postgres
const pool = new Pool({
  host: process.env.PGHOST,
  port: Number(process.env.PGPORT || 5432),
  database: process.env.PGDATABASE,
  user: process.env.PGUSER,
  password: process.env.PGPASSWORD,
  // Forza TLS se il server lo richiede. Metti PGSSL=true nel .env se vuoi controllarlo da env.
  ssl: /^true|1|require$/i.test(process.env.PGSSL || "") ? { rejectUnauthorized: false } : undefined,
});

// SQL come richiesto (con cast dello status)
const SQL_INSERT = `
  INSERT INTO public.team_ad_account
    (team_id, ad_account_id, created_at, updated_at, partner_ids, status, user_note, ad_account_alias, assigned_at, detached_at)
  VALUES
    ($1, $2, NOW(), NOW(), ARRAY[]::text[], 'ACTIVE'::public."logical_status", NULL, $3, NOW(), NULL)
`;

const SQL_SELECT = `
  SELECT FROM public.team_ad_account WHERE team_id = $1 AND ad_account_id = $2 LIMIT 1`;

function toIntOrNull(v) {
  const n = Number(String(v ?? "").trim());
  return Number.isFinite(n) ? n : null;
}

async function main() {
  const xlsxPath = process.argv[2];
  if (!xlsxPath) {
    console.error('Specify the Excel path. Example: node insertTeamAdAccounts.js "./file.xlsx"');
    process.exit(1);
  }

  const absPath = path.resolve(xlsxPath);
  if (!fs.existsSync(absPath)) {
    console.error(`File not found: ${absPath}`);
    process.exit(1);
  }

  // Load Excel
  const wb = XLSX.readFile(absPath);
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  if (!rows || rows.length < 2) {
    console.error("Empty sheet or no data rows.");
    process.exit(1);
  }
  const dataRows = rows.slice(1);

  const client = await pool.connect();
  const dedup = new Set(); // avoid duplicate inserts in one run: `${teamId}-${adAccId}`

  let attempted = 0, inserted = 0, skipped = 0, failed = 0;

  try {
    console.log(`Processing ${dataRows.length} data rows from "${sheetName}" in ${absPath}`);
    for (let idx = 0; idx < dataRows.length; idx++) {
      if (idx < testStart || idx >= testStop) continue; // apply test range

      const row = dataRows[idx];
      const excelRowNum = idx + 2;

      const rawTeamId = row[COLS.AA_teamId];
      const rawAdAccId = row[COLS.AI_adAccId];
      const alias = String(row[COLS.F_alias] ?? "").trim() || null;

      const teamId = toIntOrNull(rawTeamId);
      const adAccId = toIntOrNull(rawAdAccId);

      if (!teamId || !adAccId) {
        console.log(`[SKIP] row ${excelRowNum}: invalid team_id (${rawTeamId}) or ad_account_id (${rawAdAccId})`);
        skipped++;
        // Optional: verbose reason
        // console.log(`[SKIP] row ${excelRowNum}: missing team_id or ad_account_id`);
        continue;
      }

      const key = `${teamId}-${adAccId}`;
      if (dedup.has(key)) {
        console.log(`[SKIP] row ${excelRowNum}: duplicate pair ${key} in this run`);
        skipped++;
        // console.log(`[SKIP] row ${excelRowNum}: duplicate pair ${key} in this run`);
        continue;
      }
      dedup.add(key);

      attempted++;

      if (DRY_RUN) {
        console.log(`[DRY] row ${excelRowNum}: INSERT team_id=${teamId}, ad_account_id=${adAccId}, alias=${alias ?? "NULL"}`);
        continue;
      }

      try {
        console.log(`Attempting row ${excelRowNum}: team_id=${teamId}, ad_account_id=${adAccId}, alias=${alias ?? "NULL"}`);
        const resSelect = await client.query(SQL_SELECT, [teamId, adAccId]);
        if (resSelect.rows.length === 0) {
          console.log(`Inserting row ${excelRowNum}: team_id=${teamId}, ad_account_id=${adAccId}, alias=${alias ?? "NULL"}`);
          await client.query(SQL_INSERT, [teamId, adAccId, alias]);
          inserted++;
          console.log(`[OK] row ${excelRowNum}: team_id=${teamId}, ad_account_id=${adAccId}`);
        } else {
          console.log(`[SKIP] row ${excelRowNum}: team_id=${teamId}, ad_account_id=${adAccId} already exists`);
          skipped++;
        }
      } catch (err) {
        failed++;
        // If you expect duplicates at DB-level (unique constraints), you can optionally handle:
        // if (err.code === '23505') { console.log(`[DUP] row ${excelRowNum} ...`); continue; }
        console.error(`[ERR] row ${excelRowNum}: team_id=${teamId}, ad_account_id=${adAccId} ->`, err.message || err);
      }
    }
  } finally {
    client.release();
    await pool.end();
  }

  console.log(`\nDONE. attempted=${attempted}, inserted=${inserted}, skipped=${skipped}, failed=${failed}`);
}

main().catch(err => {
  console.error("Unhandled error:", err);
  process.exit(1);
});
