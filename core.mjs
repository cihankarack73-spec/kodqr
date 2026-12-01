export const LIMIT = 5000;
// Spreadsheet header labels (trailing "." / ":" / "#" ignored), e.g. "Barkod No.", "Kargo Takip No", "ISBN", "SKU".
export const HEADER_RE = /^(kargo\s*)?(barkod|barcode|kod|code|takip|gönderi|gonderi|shipment|tracking|isbn|ean(\s*-?\s*13)?|gtin|upc|sku|ürün(\s*kodu)?|urun(\s*kodu)?|stok(\s*kodu)?)(\s*(no|numarası|numarasi|numara|kodu|number|num))?$/iu;
export function isHeader(value){return HEADER_RE.test(String(value??'').trim().replace(/[\s.:#]+$/u,''));}
export function headerPriority(value){const v=String(value??'').trim().replace(/[\s.:#]+$/u,'');return /^(barkod|barcode)(\s*(no|numarası|numarasi|numara|kodu|number|num))?$/iu.test(v)?2:isHeader(v)?1:0;}
export function addNumericZero(code){return /^\d+$/.test(code)&&!code.startsWith('0')?`0${code}`:code;}
export function exportBaseName(sourceName,count){const stem=String(sourceName??'').replace(/\.[^.]*$/u,'').normalize('NFC').replace(/[^\p{L}\p{N}_-]+/gu,'_').replace(/^_+|_+$/g,'').slice(0,80);return `${stem||'QR_Kodlari'}_${count}_A4`;}
// One code per line; semicolons, commas and tabs also separate codes in pasted lists.
export const SEPARATOR_RE=/\r\n|\r|\n|\t|;|,/;
export function splitCodeList(text){return String(text??'').replace(/^\uFEFF/,'').split(SEPARATOR_RE).map(s=>s.trim()).filter(Boolean);}
export function singleCode(value){
  const v=String(value??'').trim();
  if(/[\r\n\t;,]/.test(v))throw new Error('Bu alana tek bir kod yaz. Birden çok kodu aşağıdaki kod listesine yapıştır.');
  return v;
}
// Imported values are written into the shared list; a separator inside one would silently split it later.
export function assertNoSeparators(values){
  const i=values.findIndex(v=>/[\t;,]/.test(v));
  if(i!==-1)throw new Error(`${i+1}. kod virgül, noktalı virgül veya sekme içeriyor (“${values[i].slice(0,40)}”). Bu karakterler kodları ayırmak için kullanıldığından bu kod desteklenmiyor.`);
}
export function prepareCodes(text, deduplicate=false, numericZero=false){
  const values=splitCodeList(text);
  if(!values.length)throw new Error('Henüz kod yok. Bir dosya seç veya her satıra bir kod yapıştır.');
  if(values.length>LIMIT)throw new Error(`Tek seferde en fazla ${LIMIT.toLocaleString('tr-TR')} kod işlenebilir. Listeyi birkaç dosyaya böl.`);
  const encoder=new TextEncoder();
  for(let i=0;i<values.length;i++){
    if(/[\u0000-\u001F\u007F]/.test(values[i]))throw new Error(`${i+1}. kodda görünmeyen bir karakter var. Excel’den yalnızca kod sütununu kopyala.`);
    if(encoder.encode(values[i]).length>1000)throw new Error(`${i+1}. kod çok uzun. Her satırda yalnızca tek bir kod bulunmalı (en fazla 1.000 bayt).`);
    if(/^[+-]?\d+[.]?\d*[eE][+-]?\d+$/.test(values[i]))throw new Error(`${i+1}. kod bilimsel gösterimde: ${values[i]}. Tam kodu Excel’de metin olarak kaydedip yeniden yükle.`);
  }
  const output=numericZero?values.map(addNumericZero):values;
  const unique=new Set(output);
  return {codes:deduplicate?[...unique]:output,total:values.length,unique:unique.size,duplicates:values.length-unique.size};
}
// Reading order: group symbols whose vertical centres are close into rows, then left to right.
export function sortReadingOrder(results,tolerance=10){
  const items=results.map(r=>{const p=r.position||{};const pts=[p.topLeft,p.topRight,p.bottomLeft,p.bottomRight].filter(Boolean);const ys=pts.map(q=>q.y),xs=pts.map(q=>q.x);const top=ys.length?Math.min(...ys):0,bottom=ys.length?Math.max(...ys):0;return {r,cy:(top+bottom)/2,h:bottom-top,x:xs.length?Math.min(...xs):0};}).sort((a,b)=>a.cy-b.cy);
  const rows=[];
  for(const it of items){const row=rows.at(-1);if(row&&it.cy-row.cy<=Math.max(row.h,it.h)/2+tolerance)row.items.push(it);else rows.push({cy:it.cy,h:it.h,items:[it]});}
  return rows.flatMap(row=>row.items.sort((a,b)=>a.x-b.x).map(i=>i.r));
}
export function cellCode(cell,row){
  if(!cell||cell.v===undefined||cell.v===null||cell.t==='z')return '';
  if(cell.t==='e')throw new Error(`${row}. satırdaki Excel hücresinde hata var. Önce kaynak dosyadaki hatayı düzelt.`);
  if(cell.t==='n'){
    if(!Number.isInteger(cell.v))throw new Error(`${row}. satırdaki değer ondalıklı bir sayı (${cell.w??cell.v}). Kod sütununu Excel’de metin olarak biçimlendirip yeniden yükle.`);
    if(!Number.isSafeInteger(cell.v)||Math.abs(cell.v)>=1e15)throw new Error(`${row}. satırdaki uzun kod Excel’de sayı olarak saklanmış. Excel 15 haneden sonrasını değiştirmiş olabilir. Doğru kodu kaynak sistemden metin biçiminde alıp yeniden yükle.`);
    const formatted=String(cell.w??'');
    if(/^0+$/.test(cell.z||'')&&/^\d+$/.test(formatted))return formatted;
    return String(cell.v);
  }
  if(cell.t==='d')throw new Error(`${row}. satır bir tarih olarak kaydedilmiş. Kod sütununu metin biçiminde yükle.`);
  return String(cell.v).trim();
}
// Only explicit totals are excluded; identifiers keep their general format support.
function sheetTotalRow(sheet,r,col,XLSX){
  const cell=sheet[XLSX.utils.encode_cell({r,c:col})];
  if(/^\s*(?:_xlfn\.)?(?:SUM|SUBTOTAL|AGGREGATE)\s*\(/iu.test(cell?.f??''))return true;
  const total=/^(?:genel\s+toplam|ara\s+toplam|toplam|grand\s+total|sub\s*total|total)\s*[:：]?$/iu;
  if(total.test(String(cell?.v??'').trim()))return true;
  for(let c=0;c<col;c++)if(total.test(String(sheet[XLSX.utils.encode_cell({r,c})]?.v??'').trim()))return true;
  return false;
}
export function codesFromSheet(sheet,col,header,XLSX,stats={}){
  stats.hidden=0;stats.visible=0;
  if(!sheet['!ref'])return [];
  const range=XLSX.utils.decode_range(sheet['!ref']);
  if(range.e.r-range.s.r>200000)throw new Error('Bu sayfa çok büyük. Kod sütununu ayrı bir dosyaya kopyalayıp yükle.');
  const codes=[];
  for(let r=range.s.r+(header?1:0);r<=range.e.r;r++){
    const cell=sheet[XLSX.utils.encode_cell({r,c:col})];
    if(!cell||cell.t==='z'||cell.v===undefined||cell.v===null||!String(cell.v).trim()||sheetTotalRow(sheet,r,col,XLSX))continue;
    // Inspect visibility before decoding: hidden errors/unsafe numbers must not fail an import.
    if(sheet['!rows']?.[r]?.hidden){stats.hidden++;continue;}
    const code=cellCode(cell,r+1);
    if(code)codes.push(code);
  }
  stats.visible=codes.length;
  return codes;
}
export function pdfTextCandidates(items){
  const sorted=items.filter(i=>typeof i.str==='string'&&i.str.trim()).map(i=>({...i,x:i.transform?.[4]??0,y:i.transform?.[5]??0})).sort((a,b)=>b.y-a.y||a.x-b.x);
  const lines=[];
  for(const item of sorted){
    let line=lines.findLast(l=>Math.abs(l.y-item.y)<3);
    if(!line){line={y:item.y,items:[]};lines.push(line);}line.items.push(item);
  }
  const codes=[];let ignored=0;
  for(const line of lines){
    const segments=line.items.sort((a,b)=>a.x-b.x).map(i=>i.str.trim());
    const matches=[];
    for(const seg of segments){
      const raw=seg.replace(/^(barkod|barcode|kod|takip\s*(?:no|numarası)?|gönderi\s*(?:no|numarası)?)\s*[:：]\s*/iu,'').trim();
      if(isHeader(raw))continue;
      const tokens=raw.split(/\s+/).filter(Boolean);
      for(const token of tokens){
        // Identifiers only; avoid turning dates, prices, page numbers or prose into QR codes.
        if(token.length>=4&&token.length<=150&&/^[\p{L}\d][\p{L}\d._\/-]*$/u.test(token)&&/\d/.test(token)&&!/^\d{1,4}[./-]\d{1,2}[./-]\d{1,4}$/.test(token)&&!/^\d+[.,]\d{1,2}$/.test(token))matches.push(token);
        else ignored++;
      }
    }
    codes.push(...matches);
  }
  return {codes,ignored};
}
export function qrMatrix(code){
  globalThis.qrcode.stringToBytes=s=>Array.from(new TextEncoder().encode(s));
  const qr=globalThis.qrcode(0,'M');qr.addData(String(code),'Byte');qr.make();return qr;
}
export function qrCanvas(code){
  const qr=qrMatrix(code),n=qr.getModuleCount(),scale=6;
  const canvas=document.createElement('canvas');canvas.width=canvas.height=(n+8)*scale;
  const ctx=canvas.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,canvas.width,canvas.height);ctx.fillStyle='#000';
  for(let r=0;r<n;r++)for(let c=0;c<n;c++)if(qr.isDark(r,c))ctx.fillRect((c+4)*scale,(r+4)*scale,scale,scale);
  canvas.setAttribute('role','img');canvas.setAttribute('aria-label',`${code} için QR kodu`);return canvas;
}
export async function buildPrintDocument(codes,{perPage=20,onProgress=()=>{}}={}){
  const escape=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const pages=Math.ceil(codes.length/perPage),sheets=[];let labels=[];
  for(let i=0;i<codes.length;i++){
    const image=qrCanvas(codes[i]).toDataURL('image/png');
    labels.push(`<article class="print-label"><div class="label-text"><small>${String(i+1).padStart(3,'0')}</small><code>${escape(codes[i])}</code></div><img src="${image}" alt="${escape(codes[i])} için QR kodu"></article>`);
    if(labels.length===perPage||i===codes.length-1){const page=sheets.length+1;sheets.push(`<section class="sheet"><header><strong>kodqr. / QR Kod Listesi</strong><span>${codes.length} kod · ${page} / ${pages}</span></header><div class="labels">${labels.join('')}</div><footer>Kodlar orijinal sırasıyla listelenmiştir.</footer></section>`);labels=[];}
    if(i%10===0){onProgress(i+1,codes.length);await new Promise(r=>setTimeout(r,0));}
  }
  onProgress(codes.length,codes.length);
  return `<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Kod QR · ${pages} A4 sayfa</title><style>*{box-sizing:border-box}body{margin:0;background:#edf0e8;color:#172e22;font-family:Arial,Helvetica,sans-serif}.toolbar{position:sticky;top:0;z-index:1;background:#fff;border-bottom:1px solid #d9e1d0;padding:14px 20px;display:flex;align-items:center;gap:12px;flex-wrap:wrap;font-size:13px}.toolbar small{display:block;color:#6b795f;line-height:1.6;margin-top:5px}.toolbar button{border:1px solid #d4dfca;border-radius:7px;background:white;padding:10px 16px;color:#31553e;cursor:pointer;font:inherit}.toolbar #printNow{background:#294e40;color:white;margin-left:auto}.sheet{width:190mm;height:276mm;margin:18px auto;background:#fff;padding:0;break-after:page;page-break-after:always}.sheet:last-child{break-after:auto;page-break-after:auto}.sheet header{height:12mm;display:flex;align-items:center;justify-content:space-between;font-size:11px}.sheet header span{font-size:9px;color:#6b795f}.labels{height:256mm;display:grid;grid-template-columns:repeat(2,minmax(0,1fr));grid-template-rows:repeat(${perPage/2},minmax(0,1fr));gap:2mm}.print-label{border:.2mm solid #dfe6d7;display:flex;align-items:center;justify-content:space-between;gap:2mm;padding:1.5mm;min-width:0;min-height:0}.label-text{min-width:0;flex:1}.label-text small{display:block;color:#6b795f;font-size:8px;margin-bottom:2mm}.label-text code{display:block;font-family:Consolas,'Courier New',monospace;color:#000;font-size:11px;line-height:1.35;overflow-wrap:anywhere}.print-label img{width:${perPage===20?'20':'32'}mm;height:${perPage===20?'20':'32'}mm;object-fit:contain;flex-shrink:0;image-rendering:pixelated}.sheet footer{height:6mm;padding-top:2mm;font-size:8px;color:#738268}@page{size:A4 portrait;margin:10mm}@media print{body{background:white}.toolbar{display:none}.sheet{margin:0;box-shadow:none}*{-webkit-print-color-adjust:exact;print-color-adjust:exact}}@media screen{.sheet{box-shadow:0 2px 12px #233b2820}.pages{overflow-x:auto;padding:0 14px}.sheet{padding:0 3mm;width:196mm}}</style></head><body><div class="toolbar"><div><strong>${codes.length} kod · ${pages} A4 sayfa</strong><small>A4 · %100 ölçek · Başlık ve altbilgileri kapat. Görünüm: ${perPage} kod / sayfa.</small></div><button id="printNow" type="button">Yazdır</button><button id="closePrint" type="button">Kapat</button></div><main class="pages">${sheets.join('')}</main></body></html>`;
}
export async function buildPdf(codes,{perPage=20,fontBytes,onProgress=()=>{}}={}){
  const {PDFDocument,rgb}=globalThis.PDFLib,doc=await PDFDocument.create();
  doc.registerFontkit(globalThis.fontkit);const font=await doc.embedFont(fontBytes,{subset:true});
  const black=rgb(0,0,0),ink=rgb(.17,.29,.23),muted=rgb(.51,.57,.47),line=rgb(.88,.91,.85);
  const W=595.28,H=841.89,margin=32,gap=13,cols=2,rows=perPage/2,cellW=(W-2*margin-gap)/2,cellH=(H-120)/rows;
  const pages=Math.ceil(codes.length/perPage);let done=0;
  for(let p=0;p<pages;p++){
    const page=doc.addPage([W,H]);
    page.drawText('kodqr. / QR Kod Listesi',{x:margin,y:H-35,size:13,font,color:ink});
    page.drawText(`${codes.length} kod  ·  ${p+1} / ${pages}`,{x:W-margin-140,y:H-34,size:9,font,color:muted});
    for(let k=0;k<perPage&&p*perPage+k<codes.length;k++){
      const index=p*perPage+k,code=codes[index],col=k%cols,row=Math.floor(k/cols),x=margin+col*(cellW+gap),top=H-62-row*cellH,y=top-cellH+5;
      page.drawRectangle({x,y,width:cellW,height:cellH-5,borderWidth:.5,borderColor:line});
      const size=Math.min(perPage===20?61:94,cellH-13),qx=x+cellW-size-6,qy=y+(cellH-5-size)/2;
      page.drawText(String(index+1).padStart(3,'0'),{x:x+9,y:top-18,size:7,font,color:muted});
      const textW=qx-x-15;let fs=10;while(fs>6.5&&font.widthOfTextAtSize(code,fs)>textW)fs-=.5;
      const lines=[];let current='';for(const ch of code){if(current&&font.widthOfTextAtSize(current+ch,fs)>textW){lines.push(current);current=ch;}else current+=ch;}if(current)lines.push(current);
      if(lines.length*9>cellH-31)throw new Error(`${index+1}. kod seçilen PDF düzeni için çok uzun. Büyük düzeni seç veya Excel indir.`);
      for(let j=0;j<lines.length;j++)page.drawText(lines[j],{x:x+9,y:top-33-j*(fs+2),size:fs,font,color:black});
      const qr=qrMatrix(code),n=qr.getModuleCount(),u=size/(n+8);
      // Draw consecutive black modules as vector runs; white quiet zone stays empty.
      for(let r=0;r<n;r++)for(let c=0;c<n;c++){if(!qr.isDark(r,c))continue;const start=c;while(c+1<n&&qr.isDark(r,c+1))c++;page.drawRectangle({x:qx+(start+4)*u,y:qy+(n+3-r)*u,width:(c-start+1)*u,height:u,color:black});}
      done++;if(done%10===0){onProgress(done,codes.length);await new Promise(r=>setTimeout(r,0));}
    }
    page.drawText('Kodlar orijinal sirasiyla listelenmistir.',{x:margin,y:25,size:7,font,color:muted});
  }
  doc.setTitle('QR Kod Listesi');doc.setCreator('Kod QR');onProgress(codes.length,codes.length);return doc.save();
}
export async function buildXlsx(codes,{onProgress=()=>{}}={}){
  const workbook=new globalThis.ExcelJS.Workbook();workbook.creator='Kod QR';
  const sheet=workbook.addWorksheet('Kod ve QR',{views:[{state:'frozen',ySplit:1}],pageSetup:{paperSize:9,orientation:'portrait',fitToPage:true,fitToWidth:1,fitToHeight:0}});
  sheet.columns=[{header:'Sıra',key:'index',width:8},{header:'Kod',key:'code',width:45},{header:'QR kodu',key:'qr',width:22}];
  sheet.getRow(1).height=28;sheet.getRow(1).eachCell(c=>{c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF294E40'}};c.font={bold:true,color:{argb:'FFFFFFFF'},size:11};c.alignment={vertical:'middle'};});
  sheet.getColumn('code').numFmt='@';
  for(let i=0;i<codes.length;i++){
    const row=sheet.addRow({index:i+1,code:String(codes[i]),qr:''});row.height=82;row.alignment={vertical:'middle',wrapText:true};row.getCell('code').font={name:'Consolas',size:12};row.getCell('index').font={color:{argb:'FF86967A'},size:10};
    const image=qrCanvas(codes[i]);const id=workbook.addImage({base64:image.toDataURL('image/png'),extension:'png'});
    sheet.addImage(id,{tl:{col:2.12,row:i+1.08},ext:{width:100,height:100},editAs:'oneCell'});
    if(i%10===0){onProgress(i+1,codes.length);await new Promise(r=>setTimeout(r,0));}
  }
  sheet.autoFilter={from:'A1',to:`C${codes.length+1}`};sheet.pageSetup.printTitlesRow='1:1';sheet.pageSetup.printArea=`A1:C${codes.length+1}`;
  onProgress(codes.length,codes.length);return workbook.xlsx.writeBuffer();
}
