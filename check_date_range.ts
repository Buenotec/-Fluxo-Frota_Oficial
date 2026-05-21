
import fs from "fs";
import path from "path";
import Papa from "papaparse";

const rootFiles = fs.readdirSync(process.cwd());
const jsonFleetFiles = rootFiles.filter(f => f.startsWith('fleet') && f.endsWith('.json'));
const csvFiles = rootFiles.filter(f => f.endsWith('.csv'));

let dates: string[] = [];

jsonFleetFiles.forEach(file => {
  const data = JSON.parse(fs.readFileSync(file, 'utf8'));
  data.forEach((r: any) => {
    const d = r.dat || r.DATAMOVTO || '';
    if (d) dates.push(d);
  });
});

csvFiles.forEach(file => {
  const content = fs.readFileSync(file, 'utf8');
  let results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ';' });
  if (results.data.length > 0 && !(results.data[0] as any).DATAMOVTO) {
    results = Papa.parse(content, { header: true, skipEmptyLines: true, delimiter: ',' });
  }
  results.data.forEach((r: any) => {
    const d = r.DATAMOVTO || r.dat || '';
    if (d) dates.push(d);
  });
});

const uniqueDates = [...new Set(dates)].sort();
console.log("Unique Dates found:", uniqueDates.length);
console.log("First 5 dates:", uniqueDates.slice(0, 5));
console.log("Last 5 dates:", uniqueDates.slice(-5));
