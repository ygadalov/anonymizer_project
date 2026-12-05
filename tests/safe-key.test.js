const test = require('node:test');
const assert = require('node:assert/strict');
const key = require('../src/safe-key.js');

test('Key binds typed original values to the exact export and authenticates encrypted data', async () => {
  const bytes = Uint8Array.of(10, 23);
  const records = [{address:'C5',value:false},{address:'B4',value:'000123'}];
  const password = 'локальная парольная фраза';
  const json = await key.seal(records, bytes, password);
  assert.deepEqual(await key.open(json,bytes,password),records);
  assert.ok(!json.includes('000123'));
  await assert.rejects(key.open(json,Uint8Array.of(10,24),password));
  await assert.rejects(key.open(json,bytes,'другая парольная фраза'));
  const envelope = JSON.parse(json);
  envelope.data = (envelope.data[0]==='A'?'B':'A')+envelope.data.slice(1);
  await assert.rejects(key.open(JSON.stringify(envelope),bytes,password));
  await assert.rejects(key.seal(records,bytes,'коротко'));
});

test('Text aliases repeat within a group and change across independent exports', async () => {
  const first = await key.pseudonyms();
  const second = await key.pseudonyms();
  const entity = 'Тестовый контрагент';
  assert.equal(await first(entity),await first(entity));
  assert.notEqual(await first(entity),await second(entity));
});
