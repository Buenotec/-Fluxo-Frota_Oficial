import fetch from 'node-fetch';
import Papa from 'papaparse';

function parseNumericWithFirstDotOnly(valStr: any): number {
  if (typeof valStr === 'number') return valStr;
  if (!valStr) return 0;
  let s = String(valStr).trim();
  
  // If there's a comma and a dot, e.g. "1.234,56", convert to "1234.56"
  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      // BR format: e.g. 1.234,56 -> 1234.56
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      // US format: e.g. 1,234.56 -> 1234.56
      s = s.replace(/,/g, "");
    }
    return parseFloat(s) || 0;
  }
  
  // If it only has commas, replace with dots
  if (s.includes(",") && !s.includes(".")) {
    s = s.replace(",", ".");
    return parseFloat(s) || 0;
  }

  // If it has multiple dots, e.g. "13.436.364", it's a corrupted 13.436364.
  // We keep the first dot as decimal point, and remove the other dots.
  if (s.includes(".")) {
    const parts = s.split(".");
    if (parts.length > 2) {
      // Multiple dots! e.g. "13.436.364" -> "13" + "." + "436364"
      s = parts[0] + "." + parts.slice(1).join("");
    }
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
  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";
  const nfUrl = "https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/export?format=csv&gid=903833010";

  console.log("Fetching and parsing estoque CSV...");
  const textEstoque = await (await fetch(estoqueUrl)).text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  let totalEstoque = 0;
  let estoqueCount = 0;
  rEstoque.data.forEach((r: any) => {
    const histVal = String(r.HISTORICO || '').trim();
    const greCode = parseInt(r.CODIGOGRE || '0');
    if (histVal && normalizeCompare(histVal) !== normalizeCompare('Saida por Requisição')) return;
    if (greCode === 260) return;

    const val = parseNumericWithFirstDotOnly(r.VALORITEM);
    totalEstoque += val;
    estoqueCount++;
  });

  console.log(`Estoque parsed with first-dot-only rule: Count = ${estoqueCount}, Total = R$ ${totalEstoque.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`);


  console.log("\nFetching and parsing NF CSV...");
  const textNf = await (await fetch(nfUrl)).text();
  const rNf = Papa.parse(textNf, { header: true, skipEmptyLines: true });

  let totalNf = 0;
  let nfCount = 0;
  rNf.data.forEach((r: any) => {
    const empStr = String(r.CODIGOEMPRESA || '0').trim();
    const empCode = parseInt(empStr.split(' ')[0]) || 0;
    if (empCode === 5 || empCode === 8) return;

    const val = parseNumericWithFirstDotOnly(r.VLR_TOTAL);
    totalNf += val;
    nfCount++;
  });

  console.log(`NF parsed with first-dot-only rule: Count = ${nfCount}, Total = R$ ${totalNf.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`);
  console.log("Calculated Combined Total: R$", (totalEstoque + totalNf).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
}

test().catch(console.error);
