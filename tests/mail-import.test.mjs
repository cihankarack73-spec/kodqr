import test from 'node:test';
import assert from 'node:assert/strict';
import {barcodeColumnFromRows,mailTextBarcodes,parseBarcodePaste} from '../mail-import.mjs';
import {prepareCodes} from '../core.mjs';

const rows=[
  ['SERİ','SIRA','BARKOD'],
  ['TF','100000000001','1290000001'],
  ['TF','100000000002','1290000002'],
  ['TF','100000000003','1290000003'],
];
const expected=rows.slice(1).map(row=>row[2]);

test('HTML cell extraction chooses BARKOD, never the 12-digit SIRA',()=>{
  assert.deepEqual(barcodeColumnFromRows(rows),expected);
  assert.deepEqual(barcodeColumnFromRows(rows.map(row=>[...row].reverse())),expected);
});

for(const [name,separator,lineSeparator] of [
  ['tab-separated','\t','\n'],['aligned spaces','  ','\n'],
  ['flattened Outlook mail',' ',' '],['one cell per line','\n','\n'],
  ['nonbreaking spaces','\u00a0','\n'],['Windows line endings',' ','\r\n'],
]){
  test(name+' keeps all source rows in order',()=>{
    const table=rows.map(row=>row.join(separator)).join(lineSeparator);
    assert.deepEqual(mailTextBarcodes('Merhaba Banu,\nBirimlerin teslimatlarını kapatalım.\n'+table+'\nİyi çalışmalar.\nTelefon: 05551234567'),expected);
  });
}

test('headerless TF rows and their duplicates are preserved',()=>{
  const text=[...rows.slice(1),rows[1]].map(row=>row.join(' ')).join('\n');
  assert.deepEqual(mailTextBarcodes(text),[...expected,expected[0]]);
});

test('existing 0 is preserved and numeric-zero adds exactly one 0',()=>{
  const result=parseBarcodePaste({text:'SERİ SIRA BARKOD TF 100000000001 01290000001 TF 100000000002 1290000002'});
  assert.deepEqual(prepareCodes(result.codes.join('\n'),false,true).codes,['01290000001','01290000002']);
});

test('an incomplete table fails instead of silently dropping a row',()=>{
  assert.throws(()=>mailTextBarcodes('SERİ SIRA BARKOD\nTF 100000000001 1290000001\nTF 100000000002'),/2\. tablo satır/);
  assert.throws(()=>barcodeColumnFromRows([...rows,['TF','100000000002','']]),/tablo satır/);
});

test('an overlong numeric barcode is not truncated to a plausible barcode',()=>{
  assert.throws(()=>mailTextBarcodes('SERİ SIRA BARKOD\nTF 100000000001 1290000001123'),/tablo satır/);
});

test('a single copied barcode column loses only its header',()=>{
  assert.deepEqual(mailTextBarcodes('BARKOD\n01290000001\n01290000002'),['01290000001','01290000002']);
});

test('normal lists, URLs, identifiers and duplicates retain existing behavior',()=>{
  const text='000123\nTR-000042\nhttps://example.com/42\nTR-000042';
  const parsed=parseBarcodePaste({text});
  assert.equal(parsed.mode,'list');
  assert.deepEqual(parsed.codes,text.split('\n'));
});

test('mail text containing only a header does not become a barcode',()=>{
  assert.throws(()=>mailTextBarcodes('Merhaba\nSERİ SIRA BARKOD\nİyi çalışmalar'),/sütunlar ayrılamadı/);
});

test('a table flattened without any cell or row separators is still separated',()=>{
  const compact=rows.map(row=>row.join('')).join('');
  assert.deepEqual(mailTextBarcodes(compact),expected);
  assert.deepEqual(mailTextBarcodes(rows.slice(1).map(row=>row.join('')).join('')),expected);
});

test('pasted CSV tables choose the barcode column as well',()=>{
  assert.deepEqual(mailTextBarcodes(rows.map(row=>row.join(',')).join('\n')),expected);
});

test('the user mail layout accepts dotted SİRA and intervening prose',()=>{
  const text='SERİ         SİRA                     BARKOD\nTF\n100000000001\n1290000001\nTF\n100000000002 diyelim bunu böyle kopyaladık kendisi yine liste oluşturamaz mı ? algılayıp\n1290000002\nTF\n100000000003\n1290000003\ndiyelim siteme bunu kopyala';
  assert.deepEqual(mailTextBarcodes(text),expected);
});

test('intervening prose with two possible barcode values is rejected',()=>{
  assert.throws(()=>mailTextBarcodes('SERİ SIRA BARKOD\nTF 100000000001 açıklama 1290000001 1290000002'),/tablo satır/);
});
