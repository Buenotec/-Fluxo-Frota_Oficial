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

  const resEstoque = await fetch(estoqueUrl);
  const textEstoque = await resEstoque.text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  const resNf = await fetch(nfUrl);
  const textNf = await resNf.text();
  const rNf = Papa.parse(textNf, { header: true, skipEmptyLines: true });

  const targetEstoque = 1030978.56;
  const targetNf = 19832225.57;

  // Let's sort both by date
  const estoqueWithDates = rEstoque.data.filter((r: any) => {
    const histVal = String(r.HISTORICO || '').trim();
    const greCode = parseInt(r.CODIGOGRE || '0');
    if (histVal && normalizeCompare(histVal) !== normalizeCompare('Saida por Requisição')) return false;
    if (greCode === 260) return false;
    return true;
  }).map((r: any) => {
    const val = parseCorruptedNumeric(r.VALORITEM);
    const dateStr = r.DATAMOVTO || '';
    return { dateStr, val };
  }).sort((a, b) => a.dateStr.localeCompare(b.dateStr));

  const nfWithDates = rNf.data.filter((r: any) => {
    const empStr = String(r.CODIGOEMPRESA || '0').trim();
    const empCode = parseInt(empStr.split(' ')[0]) || 0;
    if (empCode === 5 || empCode === 8) return false;
    return true;
  }).map((r: any) => {
    const val = parseCorruptedNumeric(r.VLR_TOTAL);
    const dateStr = r.ENTRADASAIDANF || '';
    return { dateStr, val };
  }).sort((a, b) => a.dateStr.localeCompare(b.dateStr));

  // Running sum for Estoque
  let estoqueSum = 0;
  let foundEstoqueCutoff = null;
  for (let i = 0; i < estoqueWithDates.length; i++) {
    estoqueSum += estoqueWithDates[i].val;
    if (estoqueSum >= targetEstoque && !foundEstoqueCutoff) {
      foundEstoqueCutoff = { idx: i, sum: estoqueSum, date: estoqueWithDates[i].dateStr };
    }
  }

  // Running sum for NF
  let nfSum = 0;
  let foundNfCutoff = null;
  for (let i = 0; i < nfWithDates.length; i++) {
    nfSum += nfWithDates[i].val;
    if (nfSum >= targetNf && !foundNfCutoff) {
      foundNfCutoff = { idx: i, sum: nfSum, date: nfWithDates[i].dateStr };
    }
  }

  console.log("Estoque stats:");
  console.log(" - Total elements count:", estoqueWithDates.length);
  console.log(" - Full sum:", estoqueSum);
  console.log(" - Target sum:", targetEstoque);
  if (foundEstoqueCutoff) {
    console.log(" - Found cutoff near target at index:", foundEstoqueCutoff.idx, "Value:", foundEstoqueCutoff.sum, "Date:", foundEstoqueCutoff.date);
    // Print 5 elements before and after
    console.log(" - Nearby elements around target sum:");
    let tempSum = foundEstoqueCutoff.sum - estoqueWithDates[foundEstoqueCutoff.idx].val;
    for (let j = Math.max(0, foundEstoqueCutoff.idx - 3); j <= Math.min(estoqueWithDates.length - 1, foundEstoqueCutoff.idx + 3); j++) {
      console.log(`   idx ${j}: Date = ${estoqueWithDates[j].dateStr}, Val = ${estoqueWithDates[j].val}, runningSum = ${tempSum + estoqueWithDates[j].val}`);
      tempSum += estoqueWithDates[j].val;
    }
  }

  console.log("\nNF stats:");
  console.log(" - Total elements count:", nfWithDates.length);
  console.log(" - Full sum:", nfSum);
  console.log(" - Target sum:", targetNf);
  if (foundNfCutoff) {
    console.log(" - Found cutoff near target at index:", foundNfCutoff.idx, "Value:", foundNfCutoff.sum, "Date:", foundNfCutoff.date);
    // Print 5 elements before and after
    console.log(" - Nearby elements around target sum:");
    let tempSum = foundNfCutoff.sum - nfWithDates[foundNfCutoff.idx].val;
    for (let j = Math.max(0, foundNfCutoff.idx - 3); j <= Math.min(nfWithDates.length - 1, foundNfCutoff.idx + 3); j++) {
      console.log(`   idx ${j}: Date = ${nfWithDates[j].dateStr}, Val = ${nfWithDates[j].val}, runningSum = ${tempSum + nfWithDates[j].val}`);
      tempSum += nfWithDates[j].val;
    }
  }
}

test().catch(console.error);
