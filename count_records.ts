
import fs from 'fs';
const files = fs.readdirSync('.');
let total = 0;
files.forEach(f => {
  if (f.startsWith('fleet') && f.endsWith('.json')) {
    const data = JSON.parse(fs.readFileSync(f, 'utf8'));
    console.log(`${f}: ${data.length}`);
    total += data.length;
  }
});
console.log(`TOTAL: ${total}`);
