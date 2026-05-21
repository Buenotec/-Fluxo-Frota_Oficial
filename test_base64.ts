import * as XLSX from 'xlsx';

async function testAllOrigins() {
  const originalUrl = "https://1drv.ms/x/c/993c15d8c13fa4d2/IQCLJmHIruf-SpjNT-oYM0sUAQlbjWDjfqImPuarNKVw7tY?e=wmh0so";
  
  // Prepare with download=1
  let downloadUrl = originalUrl;
  if (!downloadUrl.includes('download=1')) {
    downloadUrl = downloadUrl.includes('?') ? downloadUrl.replace('?', '?download=1&') : downloadUrl + '?download=1';
  }
  
  const proxyUrl = `https://api.allorigins.win/raw?url=${encodeURIComponent(downloadUrl)}`;
  console.log(`[AllOrigins] Testing fetch via: ${proxyUrl}`);
  
  try {
    const res = await fetch(proxyUrl);
    console.log(`[AllOrigins] Status: ${res.status} ${res.statusText}`);
    
    if (res.ok) {
       const buf = await res.arrayBuffer();
       console.log(`[AllOrigins] 🎉 Direct download succeeded! Downloaded size: ${buf.byteLength} bytes.`);
       
       const workbook = XLSX.read(new Uint8Array(buf), { type: 'array' });
       console.log(`[AllOrigins] Parsed Sheet Names:`, workbook.SheetNames);
    } else {
       console.log(`[AllOrigins] Fail text preview:`, (await res.text()).slice(0, 300));
    }
  } catch (err: any) {
    console.error(`[AllOrigins] Error:`, err.message);
  }
}

testAllOrigins();
