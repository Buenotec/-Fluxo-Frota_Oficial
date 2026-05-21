
import fs from "fs";
import path from "path";
import Papa from "papaparse";

const rootFiles = fs.readdirSync(process.cwd());
const jsonFleetFiles = rootFiles.filter(f => f.startsWith('fleet') && f.endsWith('.json'));
const csvFiles = rootFiles.filter(f => f.endsWith('.csv'));

let totalValue = 0;
let totalRecords = 0;
let typeCounts: { [key: string]: { count: number, value: number } } = {
  'nf': { count: 0, value: 0 },
  'estoque': { count: 0, value: 0 }
};

console.log(`Processing ${jsonFleetFiles.length} JSON files...`);
jsonFleetFiles.forEach(file => {
  const content = fs.readFileSync(file, 'utf8');
  const data = JSON.parse(content);
  data.forEach((r: any) => {
    const val = r.val || r.VALORITEM || r.VALOR_AVULSO || r['Valor Estoque'] || r.vlr_total || 0;
    const nfNum = r.nf || r.NUMERONF || r.numeronf || '';
    const type = (nfNum && nfNum !== "") ? 'nf' : 'estoque';
    
    totalValue += val;
    totalRecords++;
    typeCounts[type].count++;
    typeCounts[type].value += val;
  });
});

console.log(`Processing ${csvFiles.length} CSV files...`);
csvFiles.forEach(file => {
  const content = fs.readFileSync(file, 'utf8');
  let results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ';' });
  if (results.data.length > 0 && !(results.data[0] as any).DATAMOVTO && !(results.data[0] as any).DOCUMENTO && !(results.data[0] as any)['Valor Estoque']) {
    results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ',' });
  }

  (results.data as any[]).forEach(r => {
    const valStr = r.VALORITEM || r['Valor Estoque'] || r.vlr_total || r.VALOR_AVULSO || '0';
    const val = typeof valStr === 'number' ? valStr : parseFloat(String(valStr).replace(/\./g, '').replace(',', '.'));
    if (isNaN(val)) return;

    const nfNum = r.NUMERONF || r.numeronf || r.nf || '';
    const type = (nfNum && nfNum !== "") ? 'nf' : 'estoque';

    totalValue += val;
    totalRecords++;
    typeCounts[type].count++;
    typeCounts[type].value += val;
  });
});

console.log("--- RESULTS ---");
console.log("Total Records:", totalRecords);
console.log("Total Value:", totalValue.toLocaleString('pt-BR', { minimumFractionDigits: 2 }));
console.log("Breakdown:");
console.log("NF Avulso:", typeCounts['nf'].count, "records,", typeCounts['nf'].value.toLocaleString('pt-BR', { minimumFractionDigits: 2 }));
console.log("Estoque:", typeCounts['estoque'].count, "records,", typeCounts['estoque'].value.toLocaleString('pt-BR', { minimumFractionDigits: 2 }));
