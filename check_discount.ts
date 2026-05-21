import fetch from 'node-fetch';
import Papa from 'papaparse';

async function test() {
  const estoqueUrl = "https://docs.google.com/spreadsheets/d/11USLGKuFlRBNlLTyhA4GShWNadS0dCjCfhsYeoRY6Kc/export?format=csv&gid=1738303277";

  const resEstoque = await fetch(estoqueUrl);
  const textEstoque = await resEstoque.text();
  const rEstoque = Papa.parse(textEstoque, { header: true, skipEmptyLines: true });
  
  let totalDiscount = 0;
  let minDiscount = 0;
  let maxDiscount = 0;
  let nonZeroDiscountCount = 0;

  rEstoque.data.forEach((r: any) => {
    const dStr = r.VALORDESCONTOITEM || '0';
    const disc = parseFloat(dStr.replace(/\./g, "").replace(",", "."));
    if (isNaN(disc)) return;
    if (disc !== 0) {
      nonZeroDiscountCount++;
      if (disc < minDiscount) minDiscount = disc;
      if (disc > maxDiscount) maxDiscount = disc;
      totalDiscount += disc;
    }
  });

  console.log("Estoque Discount stats:");
  console.log(" - Non-zero discounts count:", nonZeroDiscountCount);
  console.log(" - Min discount:", minDiscount);
  console.log(" - Max discount:", maxDiscount);
  console.log(" - Total discount summed:", totalDiscount);
}

test().catch(console.error);
