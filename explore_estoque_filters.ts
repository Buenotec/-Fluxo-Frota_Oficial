import fetch from 'node-fetch';
import Papa from 'papaparse';

function parseCorruptedNumeric(valStr: any): number {
  if (typeof valStr === 'number') return valStr;
  if (!valStr) return 0;
  let s = String(valStr).trim();
  
  if (s.toLowerCase().includes('e')) {
    s = s.replace(',', '.');
    const parsed = parseFloat(s);
    return isNaN(parsed) ? 0 : parsed;
  }

  s = s.replace(/[R$\s]/g, '');

  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
    return parseFloat(s) || 0;
  }
  
  if (s.includes(",") && !s.includes(".")) {
    s = s.replace(",", ".");
    return parseFloat(s) || 0;
  }

  if (s.includes(".")) {
    const dotsCount = s.split(".").length - 1;
    const digitsOnly = s.replace(/\./g, "");
    const lastPart = s.split(".").pop() || "";
    
    if (dotsCount > 1 || (dotsCount === 1 && digitsOnly.length >= 7 && lastPart.length === 3)) {
      if (digitsOnly.length > 6) {
        const intPart = digitsOnly.substring(0, digitsOnly.length - 6);
        const decPart = digitsOnly.substring(digitsOnly.length - 6);
        s = intPart + "." + decPart;
      } else {
        s = "0." + digitsOnly.padStart(6, '0');
      }
      return parseFloat(s) || 0;
    }
  }

  return parseFloat(s) || 0;
}

const normalizeCompare = (str: string) => {
  return String(str || '')
    .trim()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
};

async function test() {
  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";
  const nfUrl = "https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/export?format=csv&gid=903833010";

  console.log("Fetching datasets...");
  const textEstoque = await (await fetch(estoqueUrl)).text();
  const textNf = await (await fetch(nfUrl)).text();

  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  const rNf = Papa.parse(textNf, { header: true, skipEmptyLines: true });

  console.log("\n--- ESTOQUE ANALYSIS ---");
  const histCounts = new Map();
  const greCounts = new Map();
  rEstoque.data.forEach((r: any) => {
    const hist = String(r.HISTORICO || '').trim();
    const gre = String(r.CODIGOGRE || '0').trim();
    const val = parseCorruptedNumeric(r.VALORITEM);
    
    histCounts.set(hist, (histCounts.get(hist) || 0) + val);
    greCounts.set(gre, (greCounts.get(gre) || 0) + val);
  });

  console.log("Estoque HISTORICO value sums:");
  console.log(Object.fromEntries(histCounts));
  console.log("Estoque CODIGOGRE value sums:");
  console.log(Object.fromEntries(greCounts));

  console.log("\n--- NF ANALYSIS ---");
  const empCounts = new Map();
  const grcCounts = new Map();
  rNf.data.forEach((r: any) => {
    const emp = String(r.CODIGOEMPRESA || '0').trim();
    const grc = String(r.CODIGOGRC || '').trim();
    const val = parseCorruptedNumeric(r.VLR_TOTAL);

    empCounts.set(emp, (empCounts.get(emp) || 0) + val);
    grcCounts.set(grc, (grcCounts.get(grc) || 0) + val);
  });

  console.log("NF CODIGOEMPRESA value sums:");
  console.log(Object.fromEntries(empCounts));
  console.log("NF CODIGOGRC value sums:");
  console.log(Object.fromEntries(grcCounts));
}

test().catch(console.error);
