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
    .replace(/[\u0300-\u036f]/g, "") // Remove accents
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, ''); // Keep only letters and digits
};

async function test() {
  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";
  const nfUrl = "https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/export?format=csv&gid=903833010";

  console.log("Fetching estoque...");
  const textEstoque = await (await fetch(estoqueUrl)).text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  const estoqueMonths = new Map();
  rEstoque.data.forEach((r: any) => {
    const histVal = String(r.HISTORICO || '').trim();
    const greCode = parseInt(r.CODIGOGRE || '0');
    if (histVal && normalizeCompare(histVal) !== normalizeCompare('Saida por Requisição')) return;
    if (greCode === 260) return;

    const val = parseCorruptedNumeric(r.VALORITEM);
    const date = r.DATAMOVTO || '';
    const ym = date.substring(0, 7); // e.g. "2026-01"
    estoqueMonths.set(ym, (estoqueMonths.get(ym) || 0) + val);
  });
  console.log("Estoque by Month sums:", Object.fromEntries(new Map([...estoqueMonths.entries()].sort())));


  console.log("\nFetching NF...");
  const textNf = await (await fetch(nfUrl)).text();
  const rNf = Papa.parse(textNf, { header: true, skipEmptyLines: true });

  const nfMonths = new Map();
  rNf.data.forEach((r: any) => {
    const empStr = String(r.CODIGOEMPRESA || '0').trim();
    const empCode = parseInt(empStr.split(' ')[0]) || 0;
    if (empCode === 5 || empCode === 8) return;

    const val = parseCorruptedNumeric(r.VLR_TOTAL);
    const date = r.ENTRADASAIDANF || '';
    const ym = date.substring(0, 7); // e.g. "2026-01"
    nfMonths.set(ym, (nfMonths.get(ym) || 0) + val);
  });
  console.log("NF by Month sums:", Object.fromEntries(new Map([...nfMonths.entries()].sort())));
}

test().catch(console.error);
