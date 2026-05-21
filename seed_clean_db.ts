import Database from 'better-sqlite3';
import fs from 'fs';
import fetch from 'node-fetch';
import Papa from 'papaparse';

function parseNumeric(valStr: any): number {
  if (typeof valStr === 'number') return valStr;
  if (!valStr) return 0;
  const s = String(valStr).trim();
  if (s.includes(",") && !s.includes(".")) {
    return parseFloat(s.replace(",", ".")) || 0;
  }
  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      return parseFloat(s.replace(/\./g, "").replace(",", ".")) || 0;
    } else {
      return parseFloat(s.replace(/,/g, "")) || 0;
    }
  }
  if (s.includes(",")) {
    return parseFloat(s.replace(/\./g, "").replace(",", ".")) || 0;
  }
  return parseFloat(s) || 0;
}

const normalizeCompare = (str: string) => {
  return String(str || '')
    .trim()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "") // Remove accents
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, ''); // Keep only letters and digits
};

async function test() {
  const dbPath = './maintenance.db';
  if (fs.existsSync(dbPath)) {
    fs.unlinkSync(dbPath);
    console.log("Deleted old maintenance.db");
  }

  const db = new Database(dbPath);
  db.exec(`
    CREATE TABLE IF NOT EXISTS maintenance (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      type TEXT,
      prefix TEXT,
      date TEXT,
      document TEXT,
      quantity REAL,
      value REAL,
      discount REAL,
      nf TEXT,
      os TEXT,
      material_code TEXT,
      material_desc TEXT,
      grc_code TEXT,
      grc_desc TEXT,
      gre_code TEXT,
      gre_desc TEXT,
      grd_code TEXT,
      grd_desc TEXT,
      classification TEXT,
      month_year TEXT,
      month_year_order TEXT,
      year TEXT,
      month_name TEXT,
      company_code TEXT,
      branch_code TEXT,
      supplier_num TEXT,
      supplier_name TEXT,
      service TEXT,
      material_avulso_code TEXT,
      ncm_code TEXT,
      original_desc TEXT,
      historico TEXT,
      codigogrc TEXT,
      codigogre TEXT,
      codigogrd TEXT,
      UNIQUE(type, prefix, date, document, material_code, quantity, value, os, nf)
    )
  `);

  const insertStmt = db.prepare(`
    INSERT OR IGNORE INTO maintenance (
      type, prefix, date, document, quantity, value, discount, nf, os, 
      material_code, material_desc, grc_desc, gre_desc, grd_desc, classification, month_year, year, month_name, 
      month_year_order, company_code, branch_code, supplier_num, supplier_name, service, 
      material_avulso_code, ncm_code, original_desc, historico, codigogrc, codigogre, codigogrd
    ) VALUES (
      ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
    )
  `);

  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";
  const nfUrl = "https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/export?format=csv&gid=903833010";

  console.log("Fetching and parsing estoque...");
  const textEstoque = await (await fetch(estoqueUrl)).text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  db.transaction(() => {
    rEstoque.data.forEach((r: any) => {
      // Filter: Saida por Requisição
      const histVal = String(r.HISTORICO || '').trim();
      const greCode = parseInt(r.CODIGOGRE || '0');
      // If HAS historico field and it is not Saida, skip.
      if (histVal && normalizeCompare(histVal) !== normalizeCompare('Saida por Requisição')) return;
      if (greCode === 260) return;

      const val = parseNumeric(r.VALORITEM || '0');
      const prefix = r.PREFIXOVEIC || 'N/A';

      insertStmt.run(
        'estoque', prefix, r.DATAMOVTO || '', r.DOCUMENTO || '',
        parseFloat(r.QTDEITEM || '1'), val, parseFloat(r.VALORDESCONTOITEM || '0'),
        r.NUMERONF || '', r.NUMEROOS || '', r.CODIGOINTERNOMATERIAL || '',
        r.DESCRICAOMAT || '', r.DESCRICAOGRC || '', r.DESCRICAOGRE || '', r.DESCRICAOGRD || '',
        r["Classificacao Despesa Estoque"] || '', r['Mes/Ano'] || '', r.Ano || '', r['Nome do Mês'] || '',
        r['Mes/Ano Ordem'] || '', r.CODIGOEMPRESA || '', r.CODIGOFL || '', '', '', '', '', '', '',
        r.HISTORICO || '', r.CODIGOGRC || '', r.CODIGOGRE || '', r.CODIGOGRD || ''
      );
    });
  })();

  console.log("Fetching and parsing NF...");
  const textNf = await (await fetch(nfUrl)).text();
  const rNf = Papa.parse(textNf, { header: true, skipEmptyLines: true });

  db.transaction(() => {
    rNf.data.forEach((r: any) => {
      const empStr = String(r.CODIGOEMPRESA || '0').trim();
      const empCode = parseInt(empStr.split(' ')[0]) || 0;
      if (empCode === 5 || empCode === 8) return;

      const val = parseNumeric(r.VLR_TOTAL || '0');
      const prefix = r.PREFIXOVEIC || 'N/A';

      insertStmt.run(
        'nf', prefix, r.ENTRADASAIDANF || '', r.NUMERONF || '',
        1, val, 0, r.NUMERONF || '', '', r.CODIGOMATAVULSO || '',
        r.DESCRICAONFSERVICO || '', r.DESCRICAOGRC || '', r.DESCRICAOGRE || '', r.DESCRICAOGRD || '',
        'Avulso', '', '', '', '', r.CODIGOEMPRESA || '', r.CODIGOFL || '', r.NRFORN || '', r.RSOCIALFORN || '',
        r.SERVICO || '', r.CODIGOMATAVULSO || '', r.CODNCM || '', r.DES_ORIGINAL || '', '', r.GRUPO_COMPRA || '',
        r.GRUPO_ESTOQUE || '', r.GRUPO_DESPESA || ''
      );
    });
  })();

  const estoqueStats = db.prepare("SELECT COUNT(*) as count, SUM(value) as total FROM maintenance WHERE type = 'estoque'").get() as any;
  const nfStats = db.prepare("SELECT COUNT(*) as count, SUM(value) as total FROM maintenance WHERE type = 'nf'").get() as any;

  console.log("\n--- Clean SQLite DB Results ---");
  console.log("Estoque stats:", estoqueStats);
  console.log("NF stats:", nfStats);
  console.log("Total Maintenance stored: R$", (estoqueStats.total + nfStats.total).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
}

test().catch(console.error);
