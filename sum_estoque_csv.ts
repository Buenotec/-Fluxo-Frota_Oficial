
import fs from "fs";
import Papa from "papaparse";

const content = fs.readFileSync("all_data_part1.csv", "utf8");
const results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ';' });

let total = 0;
results.data.forEach((r: any) => {
    const valStr = r['Valor Estoque'] || '0';
    const val = parseFloat(valStr.replace(/\./g, "").replace(",", "."));
    total += val;
});

console.log("Total Valor Estoque in all_data_part1.csv:", total);
console.log("Record Count:", results.data.length);
