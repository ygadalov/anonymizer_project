// Newly written recovery verification; not extracted from HTML.
const test = require('node:test');
const assert = require('node:assert/strict');
const L = require('../src/limits.js');
const Zip = require('../vendor/jszip.min.js');
test('6.2 resource checks accept valid ZIP and reject invalid XML/grid/archive', async () => {
 const z = new Zip(); z.file('xl/worksheets/sheet1.xml','<worksheet><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>');
 const b = await z.generateAsync({type:'nodebuffer'});
 assert.equal((await L.validateZip(b,Zip)).entries,3);
 assert.throws(()=>L.checkGrid(100001,1));
 assert.throws(()=>L.checkFile(26*1024*1024));
 assert.throws(()=>L.checkZip(new Uint8Array(30)));
 assert.throws(()=>L.inspectXml('<a><b></a>'));
});

test('ZIP preflight reads UTF-16 XML and still rejects broken XML and oversized sheets', async () => {
  const part = 'customXml/item1.xml';
  const text = '<?xml version="1.0" encoding="UTF-16"?><root><label>Пример</label></root>';
  const le = Buffer.from(text, 'utf16le');
  const be = Buffer.from(le).swap16();
  async function archive(path, bytes) {
    const zip = new Zip();
    zip.file(path, bytes);
    return zip.generateAsync({ type: 'nodebuffer' });
  }
  for (const bytes of [Buffer.concat([Buffer.from([0xff, 0xfe]), le]),
    Buffer.concat([Buffer.from([0xfe, 0xff]), be]), le, be]) {
    assert.equal((await L.validateZip(await archive(part, bytes), Zip)).entries, 2);
  }
  const broken = Buffer.from('\uFEFF<root><label></root>', 'utf16le');
  await assert.rejects(L.validateZip(await archive(part, broken), Zip), /незакрытые элементы/);
  const oversized = Buffer.from('\uFEFF<worksheet><sheetData><row r="100001"/></sheetData></worksheet>', 'utf16le');
  await assert.rejects(L.validateZip(await archive('xl/worksheets/sheet1.xml', oversized), Zip), /Лист слишком большой/);
  await assert.rejects(L.validateZip(await archive(part, le.subarray(0, -1)), Zip), /кодировку XML/);
});
