import fetch from 'node-fetch';
import Papa from 'papaparse';

async function test() {
  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";

  const resEstoque = await fetch(estoqueUrl);
  const textEstoque = await resEstoque.text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  console.log("Analyzing atypical values in VALORITEM:");
  rEstoque.data.forEach((r: any, idx: number) => {
    const raw = r.VALORITEM || '';
    if (raw.includes(',') || (raw.split('.').length > 2)) {
      console.log(`Row ${idx}: Raw = "${raw}", Material = "${r.DESCRICAOMAT}", Hist = "${r.HISTORICO}"`);
    }
  });
}

test().catch(console.error);
