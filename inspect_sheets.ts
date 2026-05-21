import fetch from 'node-fetch';
import Papa from 'papaparse';

async function test() {
  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";
  const nfUrl = "https://docs.google.com/spreadsheets/d/1UYf0yEvWDZ-yvdvYyH-lR_dOIbAKE_bWUiUCHV47IKc/export?format=csv&gid=903833010";

  console.log("Fetching and parsing estoque CSV...");
  const textEstoque = await (await fetch(estoqueUrl)).text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  const estoqueYears = new Map();
  rEstoque.data.forEach((r: any) => {
    const d = r.DATAMOVTO || '';
    const year = d.split('-')[0] || 'N/A';
    estoqueYears.set(year, (estoqueYears.get(year) || 0) + 1);
  });
  console.log("Estoque years distribution:", Object.fromEntries(estoqueYears));

  console.log("\nFetching and parsing NF CSV...");
  const textNf = await (await fetch(nfUrl)).text();
  const rNf = Papa.parse(textNf, { header: true, skipEmptyLines: true });

  const nfYears = new Map();
  rNf.data.forEach((r: any) => {
    const d = r.ENTRADASAIDANF || r.DATAEMISSAONF || '';
    const year = d.split('-')[0] || 'N/A';
    nfYears.set(year, (nfYears.get(year) || 0) + 1);
  });
  console.log("NF years distribution:", Object.fromEntries(nfYears));
}

test().catch(console.error);
