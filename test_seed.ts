import Database from 'better-sqlite3';
import fs from 'fs';
import path from 'path';

const db = new Database(':memory:');

db.exec(`
  CREATE TABLE maintenance (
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
    grc_desc TEXT,
    gre_desc TEXT,
    grd_desc TEXT,
    classification TEXT,
    month_year TEXT,
    year TEXT,
    month_name TEXT,
    month_year_order TEXT,
    company_code TEXT,
    branch_code TEXT,
    supplier_num TEXT,
    supplier_name TEXT,
    service TEXT,
    material_avulso_code TEXT,
    ncm_code TEXT,
    original_desc TEXT,
    UNIQUE(type, prefix, date, document, material_code, quantity, value, os, nf)
  )
`);

const rootFiles = fs.readdirSync(process.cwd());
const jsonFleetFiles = rootFiles.filter(f => f.startsWith('fleet') && f.endsWith('.json'));
console.log('Files found:', jsonFleetFiles);

const insert = db.prepare(`
  INSERT OR IGNORE INTO maintenance (
    type, prefix, date, document, quantity, value, discount, nf, os, 
    material_code, material_desc, grc_desc, gre_desc, grd_desc, classification, month_year, year, month_name, 
    month_year_order, company_code, branch_code, supplier_num, supplier_name, service, 
    material_avulso_code, ncm_code, original_desc
  ) VALUES (
    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
  )
`);

let count = 0;
jsonFleetFiles.forEach(file => {
  const content = fs.readFileSync(file, 'utf8');
  const data = JSON.parse(content);
  data.forEach((r: any) => {
    const val = r.val || r.VALORITEM || r.VALOR_AVULSO || r['Valor Estoque'] || r.vlr_total || 0;
    const nfNum = r.nf || r.NUMERONF || r.numeronf || '';
    const type = (nfNum && nfNum !== "") ? 'nf' : 'estoque';
    const prefix = r.pre || r.PREFIXOVEIC || r.prefixoveic || 'N/A';
    
    insert.run(
      type, prefix, r.dat || r.DATAMOVTO || r.dataemissaonf || r.entradasaidanf || '', 
      r.doc || r.DOCUMENTO || r.numeroos || r.numeronf || '', 
      r.qtd || r.QTDEITEM || 1, val, r.dsc || r.VALORDESCONTOITEM || 0, 
      nfNum, r.os || r.NUMEROOS || r.numeroos || '', 
      r.cod || r.CODIGOINTERNOMATERIAL || r.codigomatavulso || '', 
      r.mat || r.DESCRICAOMAT || r.descricaonfservico || r.descricaomatavulso || '', 
      r.grc || r.DESCRICAOGRC || r.descricaogrc || '', 
      r.gre || r.DESCRICAOGRE || r.descricaogre || '', 
      r.grd || r.DESCRICAOGRD || r.descricaogrd || '', 
      r.cls || r.ClassificacaoDespesaEstoque || r['Classificacao Despesa Estoque'] || '',
      r.ma || r['Mes/Ano'] || '', r.ano || r.Ano || '', r.m || r['Nome do Mês'] || '', 
      r.mao || r['Mes/Ano Ordem'] || '', r.codigoempresa || '', r.codigofl || '', 
      r.nrforn || '', r.rsocialforn || '', r.servico || '', r.codigomatavulso || '', 
      r.codncm || '', r.des_original || ''
    );
    count++;
  });
});

console.log('Seeded:', count);
const rows = db.prepare('SELECT COUNT(*) as total FROM maintenance').get();
console.log('Database total:', rows);
