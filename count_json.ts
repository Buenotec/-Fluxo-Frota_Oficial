import fs from 'fs';
const files = fs.readdirSync('.').filter(f => f.endsWith('.json') && f.startsWith('fleet'));
let total = 0;
files.forEach(f => {
  const content = fs.readFileSync(f, 'utf8');
  try {
    const data = JSON.parse(content);
    console.log(`${f}: ${data.length}`);
    total += data.length;
  } catch(e) {
    console.log(`${f}: ERROR`);
  }
});
console.log('TOTAL JSON RECORDS:', total);
