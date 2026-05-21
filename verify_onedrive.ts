import * as XLSX from 'xlsx';

const url = "https://1drv.ms/x/c/993c15d8c13fa4d2/IQCLJmHIruf-SpjNT-oYM0sUAQlbjWDjfqImPuarNKVw7tY?e=wmh0so";

const getOneDriveDirectUrl = (sharedUrl: string): string => {
  try {
    if (!sharedUrl) return '';
    let url = sharedUrl.trim();
    if (url.includes('download=1') || url.includes('/root/content')) return url;
    let base64 = btoa(unescape(encodeURIComponent(url)));
    let safeBase64 = base64
      .replace(/\+/g, '-')
      .replace(/\//g, '_')
      .replace(/=+$/, '');
    return `https://api.onedrive.com/v1.0/shares/u!${safeBase64}/root/content`;
  } catch (e) {
    return sharedUrl.trim();
  }
};

async function check() {
  const directUrl = getOneDriveDirectUrl(url);
  console.log("Direct URL:", directUrl);
  try {
    const res = await fetch(directUrl);
    if (!res.ok) {
      console.error("HTTP error:", res.status, res.statusText);
      return;
    }
    const arrayBuffer = await res.arrayBuffer();
    const data = new Uint8Array(arrayBuffer);
    const workbook = XLSX.read(data, { type: 'array' });
    const firstSheetName = workbook.SheetNames[0];
    console.log("Sheet names:", workbook.SheetNames);
    const worksheet = workbook.Sheets[firstSheetName];
    const rawRows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
    console.log("Total rows found:", rawRows.length);
    if (rawRows.length > 0) {
      console.log("Keys in first row:", Object.keys(rawRows[0] as object));
      console.log("First row content:", rawRows[0]);
      
      // Let's count how many have HISTORICO
      const withHist = rawRows.filter((r: any) => {
        const histKey = Object.keys(r).find(k => k.toLowerCase() === 'historico');
        return histKey && String(r[histKey]).trim().toLowerCase().includes('requi');
      });
      console.log("Rows matching historico requisition filter:", withHist.length);
      if (withHist.length > 0) {
        console.log("Sample matched row:", withHist[0]);
      } else {
        console.log("No rows matched requisitions. Let's look at unique HISTORICO values:");
        const uniqueHists = new Set();
        rawRows.forEach((r: any) => {
          const histKey = Object.keys(r).find(k => k.toLowerCase() === 'historico');
          if (histKey) uniqueHists.add(r[histKey]);
        });
        console.log("Unique HISTORICO values:", Array.from(uniqueHists).slice(0, 10));
      }
    }
  } catch (e) {
    console.error("Error reading file:", e);
  }
}

check();
