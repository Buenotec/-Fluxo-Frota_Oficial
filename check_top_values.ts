import fetch from 'node-fetch';
import Papa from 'papaparse';

async function test() {
  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";

  const resEstoque = await fetch(estoqueUrl);
  const textEstoque = await resEstoque.text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  const parsedRows = rEstoque.data.map((r: any) => {
    const rawVal = r.VALORITEM || '';
    // Let's do a simple parse: keep raw price, parse standard float, parse other rules
    let cleaned = rawVal.replace(/[^\d.,]/g, '');
    let parsedFloat = parseFloat(cleaned);
    return {
      raw: rawVal,
      parsedFloat,
      r
    };
  });

  // Sort by raw string length or parsed value
  parsedRows.sort((a, b) => b.parsedFloat - a.parsedFloat);

  console.log("Top 20 highest parsed values in Estoque:");
  parsedRows.slice(0, 20).forEach((item, index) => {
    console.log(`${index + 1}: Raw = "${item.raw}", float parsed = ${item.parsedFloat}, Material = "${item.r.DESCRICAOMAT}"`);
  });
}

test().catch(console.error);
