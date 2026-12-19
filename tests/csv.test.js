'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { parseCsv, verifyCsv, verifiedCsvBlob } = require('../src/engine.js');

test('CSV preserves identifiers and large decimal values before converting numbers', () => {
  const { grid, delim, decSep } = parseCsv(
    '\uFEFFКод;Номер;Сумма;Точная сумма\r\n000123;123456789012345678;-12,50;12345678901234,56\r\n'
  );
  assert.equal(delim, ';');
  assert.equal(decSep, ',');
  assert.deepEqual(grid.rows[2].slice(1).map(cell => cell.v), [
    '000123', '123456789012345678', -12.5, '12345678901234,56',
  ]);
});

test('CSV delimiter detection respects quotes, decimal points and logical records', () => {
  const { grid, delim } = parseCsv('Сумма,Текст\n-12.5,"первая;строка |\nвторая;строка, ""цитата"""\n');
  assert.equal(delim, ',');
  assert.deepEqual(grid.rows[2].slice(1).map(cell => cell.v), [-12.5, 'первая;строка |\nвторая;строка, "цитата"']);
  assert.equal(parseCsv('Код\tСумма\n000123\t-0.25').delim, '\t');
  assert.equal(parseCsv('Код|Сумма\n000123|42').delim, '|');
  assert.throws(() => parseCsv('Код,Текст\n123,"обрыв'), /незакрытое поле/);
});

test('CSV verifies exact fields after protecting text and preserving signed numbers', async () => {
  const { grid, delim, decSep } = parseCsv('Код;Сумма;Текст\n000123;-12,5;  =1+1\n\n000124;0,25;"строка\nвторая; ""цитата"""\n');
  const changes = new Map([['4:1', '123456789012345678'], ['4:3', '\n+1']]);
  const text = await (await verifiedCsvBlob(grid, changes, delim, decSep)).text();
  assert.ok(text.includes('000123;"-12,5";\'  =1+1\r\n\r\n'));
  assert.ok(text.includes('123456789012345678;"0,25";"\'\n+1"'));
  assert.equal(parseCsv(text).grid.rows[2][2].v, -12.5);
  assert.doesNotThrow(() => verifyCsv(text, grid, changes, delim, decSep));
  assert.throws(() => verifyCsv(text.replace("'  =1+1", '  =1+1'), grid, changes, delim, decSep), /C2/);
  assert.throws(() => verifyCsv(text.replace('000123', '123'), grid, changes, delim, decSep), /A2/);
  assert.throws(() => verifyCsv(text.replace('000123;', '000123;;'), grid, changes, delim, decSep), /полей/);
  assert.throws(() => verifyCsv(text + '\r\n', grid, changes, delim, decSep), /строк/);
});
