import fs from 'fs';
import path from 'path';

function processFile(filename) {
  if (!fs.existsSync(filename)) {
    console.log(`File ${filename} not found, skipping.`);
    return;
  }
  
  console.log(`Processing ${filename}...`);
  const csvContent = fs.readFileSync(filename, 'utf8');
  const lines = csvContent.split('\n');
  if (lines.length < 2) return;
  
  const headers = lines[0].trim().split(';');

  const fleets = {};

  for (let i = 1; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!line) continue;
    
    const values = line.split(';');
    const row = {};
    headers.forEach((header, index) => {
      row[header] = values[index];
    });
    
    const prefix = row['PREFIXOVEIC'];
    if (!prefix) continue;

    if (!fleets[prefix]) fleets[prefix] = [];
    
    // Normalize fields to the format used in .json files
    const normalizedRow = {
      dat: row['DATAMOVTO'],
      doc: row['DOCUMENTO'],
      qtd: parseFloat(row['QTDEITEM']?.replace(',', '.') || '0'),
      val: parseFloat(row['Valor Estoque']?.replace(/\./g, '').replace(',', '.') || '0'),
      dsc: parseFloat(row['VALORDESCONTOITEM']?.replace(/\./g, '').replace(',', '.') || '0'),
      nf: row['NUMERONF'] || "",
      pre: prefix,
      os: row['NUMEROOS'] || "",
      cod: row['CODIGOINTERNOMATERIAL'] || "",
      mat: row['DESCRICAOMAT'] || "",
      grc: row['DESCRICAOGRC'] || "",
      gre: row['DESCRICAOGRE'] || "",
      grd: row['DESCRICAOGRD'] || "",
      ma: row['Mes/Ano'],
      mao: (row['Ano'] || '') + (row['Mes/Ano']?.split('/')[0] === 'jan' ? '01' : 
                                 row['Mes/Ano']?.split('/')[0] === 'fev' ? '02' :
                                 row['Mes/Ano']?.split('/')[0] === 'mar' ? '03' :
                                 row['Mes/Ano']?.split('/')[0] === 'abr' ? '04' :
                                 row['Mes/Ano']?.split('/')[0] === 'mai' ? '05' :
                                 row['Mes/Ano']?.split('/')[0] === 'jun' ? '06' :
                                 row['Mes/Ano']?.split('/')[0] === 'jul' ? '07' :
                                 row['Mes/Ano']?.split('/')[0] === 'ago' ? '08' :
                                 row['Mes/Ano']?.split('/')[0] === 'set' ? '09' :
                                 row['Mes/Ano']?.split('/')[0] === 'out' ? '10' :
                                 row['Mes/Ano']?.split('/')[0] === 'nov' ? '11' :
                                 row['Mes/Ano']?.split('/')[0] === 'dez' ? '12' : '00'),
      ano: row['Ano'],
      m: row['Nome do Mês']
    };
    fleets[prefix].push(normalizedRow);
  }

  Object.keys(fleets).forEach(prefix => {
    const outputPath = `fleet${prefix}.json`;
    let existingData = [];
    if (fs.existsSync(outputPath)) {
        try {
            existingData = JSON.parse(fs.readFileSync(outputPath, 'utf8'));
        } catch (e) {
          console.error(`Error reading ${outputPath}:`, e);
        }
    }
    
    // Simple deduplication based on doc and dat
    const newData = fleets[prefix];
    const combinedData = [...existingData];
    
    newData.forEach(newItem => {
      const isDuplicate = existingData.some(oldItem => 
        oldItem.dat === newItem.dat && 
        oldItem.doc === newItem.doc && 
        oldItem.cod === newItem.cod &&
        oldItem.val === newItem.val
      );
      if (!isDuplicate) {
        combinedData.push(newItem);
      }
    });

    fs.writeFileSync(outputPath, JSON.stringify(combinedData, null, 2));
    console.log(`Updated ${outputPath} with ${newData.length} new records. Total: ${combinedData.length}`);
  });
}

// Order matters if you want to prioritize some data, but deduplication should handle it
processFile('raw_data.csv');
processFile('all_data_part1.csv');
processFile('fleet45.csv');
processFile('fleet46.csv');
processFile('fleet47.csv');

