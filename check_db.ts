
import Database from "better-sqlite3";
import fs from "fs";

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
    grc TEXT,
    gre TEXT,
    grd TEXT,
    classification TEXT,
    month_year TEXT,
    month_year_order TEXT,
    year TEXT,
    month_name TEXT,
    UNIQUE(type, prefix, date, document, material_code, quantity, value)
  )
`);

function seedDatabase() {
  const rootFiles = fs.readdirSync(process.cwd());
  const jsonFleetFiles = rootFiles.filter(f => f.startsWith('fleet') && f.endsWith('.json'));
  
  const insert = db.prepare(`
    INSERT OR IGNORE INTO maintenance (
      type, prefix, date, document, quantity, value, discount, nf, os, 
      material_code, material_desc, grc, gre, grd, classification, month_year, year, month_name, 
      month_year_order
    ) VALUES (
      ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
    )
  `);

  const transaction = db.transaction(() => {
    jsonFleetFiles.forEach(file => {
      try {
        const content = fs.readFileSync(file, 'utf8');
        const data = JSON.parse(content);
        
        data.forEach((r: any) => {
          const val = r.val || r.VALORITEM || r.VALOR_AVULSO || r['Valor Estoque'] || 0;
          const nfNum = r.nf || r.NUMERONF || '';
          const type = (nfNum && nfNum !== "") ? 'nf' : 'estoque';
          const prefix = r.pre || r.PREFIXOVEIC || 'N/A';
          
          insert.run(
            type, 
            prefix, 
            r.dat || r.DATAMOVTO || '', 
            r.doc || r.DOCUMENTO || '', 
            r.qtd || r.QTDEITEM || 0, 
            val, 
            r.dsc || r.VALORDESCONTOITEM || 0, 
            nfNum, 
            r.os || r.NUMEROOS || '', 
            r.cod || r.CODIGOINTERNOMATERIAL || '', 
            r.mat || r.DESCRICAOMAT || '', 
            r.grc || r.DESCRICAOGRC || '', 
            r.gre || r.DESCRICAOGRE || '', 
            r.grd || r.DESCRICAOGRD || '', 
            r.cls || r.ClassificacaoDespesaEstoque || r['Classificacao Despesa Estoque'] || '',
            r.ma || r['Mes/Ano'] || '', 
            r.ano || r.Ano || '', 
            r.m || r['Nome do Mês'] || '', 
            r.mao || r['Mes/Ano Ordem'] || ''
          );
        });
      } catch (e) {
      }
    });
  });

  transaction();
}

seedDatabase();

const stats = db.prepare("SELECT COUNT(*) as count, SUM(value) as total FROM maintenance").get() as { count: number, total: number };
console.log(JSON.stringify(stats, null, 2));
