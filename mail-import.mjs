import {headerPriority,isHeader,splitCodeList} from './core.mjs';

const clean = value => String(value ?? '').replace(/[\u00a0\u202f]/gu,' ').replace(/[\u200b\ufeff]/gu,'').trim();
const mailHeading = /SER[İIıi]\s*S[İIıi]RA\s*BARKOD/iu;
const importError = row => new Error(`${row}. tablo satırındaki barkod ayırt edilemedi. BARKOD sütununu eksiksiz kopyalayıp yeniden yapıştır.`);

// Called with cell text, never link URLs. Empty cells keep their column positions.
export function barcodeColumnFromRows(rows) {
  const normalized=rows.map(row=>row.map(clean));
  let header=-1,column=-1,priority=0;
  for(let r=0;r<normalized.length;r++){
    for(let c=0;c<normalized[r].length;c++){
      const rank=headerPriority(normalized[r][c]);
      if(rank>priority){header=r;column=c;priority=rank;}
    }
    if(priority===2)break;
  }
  if(header<0)return null;
  const codes=[];
  for(let r=header+1;r<normalized.length;r++){
    const row=normalized[r];
    if(!row.some(Boolean)||row.some(cell=>headerPriority(cell)===priority))continue;
    const code=row[column]??'';
    const otherNumbers=row.some((cell,c)=>c!==column&&/\d/u.test(cell));
    if(!code||/\s/u.test(code)||!/[\p{L}\d]/u.test(code)){
      if(otherNumbers)throw importError(r+1);
      continue;
    }
    // Non-data table footers must not become QR codes.
    if(!/\d/u.test(code)){
      if(otherNumbers)throw importError(r+1);
      continue;
    }
    if(/[\t;,]/u.test(code)||new TextEncoder().encode(code).length>1000)throw importError(r+1);
    codes.push(code);
  }
  if(!codes.length)throw new Error('BARKOD başlığı bulundu ancak altında barkod okunamadı. Tabloyu başlığı ve satırlarıyla birlikte kopyala.');
  return codes;
}

export function mailTextBarcodes(text) {
  const value=clean(text).replace(/\r\n?/gu,'\n');
  const lines=value.split('\n');
  // Excel and mail clients may preserve tabs or aligned plain-text columns.
  const rows=lines.map(line=>line.split(/\t|\s*\|\s*|;|,| {2,}/u));
  // Outlook can flatten SERİ / SIRA / BARKOD cells into one long line or put
  // each cell on a new line. TF + 12-digit sıra + barcode defines each row.
  const heading=mailHeading.exec(value);
  const hasHeading=!!heading;
  const tableText=heading?value.slice(heading.index+heading[0].length):value;
  const startPattern=/(?<!\p{L})TF(?=\s|\d)/giu;
  const starts=[...tableText.matchAll(startPattern)];
  const firstStart=starts[0];
  const looksLikeRows=firstStart&&/^\s*TF[\s|;]*\d{12}[\s|;]*0?\d{10}(?=$|[\s|;]|TF(?=\s|\d))/iu.test(tableText.slice(firstStart.index));
  if(starts.length&&(hasHeading||looksLikeRows)){
    const codes=[];
    for(let i=0;i<starts.length;i++){
      const segment=tableText.slice(starts[i].index,starts[i+1]?.index??tableText.length);
      const match=/^[\s|;]*TF[\s|;]*(\d{12})[\s|;]*(0?\d{10})(?=$|[\s|;])/iu.exec(segment);
      let code=match?.[2];
      if(!code){
        // Mail comments can occur between the source number and its barcode.
        // Accept them only when exactly one unambiguous numeric value remains.
        const prefix=/^[\s|;]*TF[\s|;]*(\d{12})(?=\s|[|;])/iu.exec(segment);
        if(prefix){
          const tail=segment.slice(prefix[0].length);
          const candidates=[...tail.matchAll(/(?:^|[\s|;])(0?\d{10})(?=$|[\s|;])/gu)];
          if(candidates.length===1&&(tail.match(/\d+/gu)||[]).length===1)code=candidates[0][1];
        }
      }
      if(!code)throw importError(i+1);
      codes.push(code);
    }
    return codes;
  }
  const headerRow=rows.findIndex(row=>row.length>1&&row.some(cell=>headerPriority(clean(cell))===2));
  if(headerRow>=0&&rows.slice(headerRow+1).some(row=>row.length>1&&row.some(cell=>/\d/u.test(cell)))){
    return barcodeColumnFromRows(rows.slice(headerRow));
  }
  // A copied single barcode column may include its header.
  const column=splitCodeList(value);
  if(column.length>1&&isHeader(column[0])&&column.slice(1).every(code=>/^\S+$/u.test(code)))return column.slice(1);
  if(hasHeading)throw new Error('Mail tablosu tanındı ancak sütunlar ayrılamadı. Tabloyu tekrar kopyala veya yalnızca BARKOD sütununu yapıştır.');
  return null;
}

export function parseBarcodePaste({text='',html='',Parser=globalThis.DOMParser}={}) {
  if(html&&typeof Parser==='function'){
    const document=new Parser().parseFromString(html,'text/html');
    const codes=[];
    for(const table of document.querySelectorAll('table')){
      // Ignore surrounding Outlook layout tables and nested-table duplicates.
      const rows=Array.from(table.rows).filter(row=>row.closest('table')===table)
        .map(row=>Array.from(row.cells,cell=>cell.textContent));
      const hasHeader=rows.some(row=>row.some(cell=>headerPriority(clean(cell))===2));
      if(!hasHeader)continue;
      const found=barcodeColumnFromRows(rows);
      if(found)codes.push(...found);
    }
    if(codes.length)return {codes,mode:'mail'};
  }
  const codes=mailTextBarcodes(text);
  if(codes)return {codes,mode:'mail'};
  return {codes:splitCodeList(text),mode:'list'};
}
