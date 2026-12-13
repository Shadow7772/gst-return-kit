import test from 'node:test';
import assert from 'node:assert/strict';

import {
  crc32,
  writeZip,
  readZipEntries,
  extractZipEntry,
  extractJsonFromZip
} from '../lib/zip.js';

const decoder = new TextDecoder();

test('crc32 matches the standard check value', () => {
  assert.equal(crc32(new TextEncoder().encode('123456789')), 0xcbf43926);
});

test('writeZip and readZipEntries round-trip text and binary entries', async () => {
  const binary = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x00, 0xff]);
  const bytes = await writeZip([
    { name: 'folder/hello.txt', data: 'Hello, GST!' },
    { name: 'folder/data.bin', data: binary }
  ]);
  const entries = readZipEntries(bytes);
  assert.deepEqual(entries.map((entry) => entry.name), ['folder/hello.txt', 'folder/data.bin']);
  assert.equal(entries[0].method, 8);
  assert.equal(entries[0].crc, crc32(new TextEncoder().encode('Hello, GST!')));

  const text = await extractZipEntry(bytes, 'folder/hello.txt');
  assert.equal(decoder.decode(text), 'Hello, GST!');
  const data = await extractZipEntry(bytes, 'folder/data.bin');
  assert.deepEqual([...data], [...binary]);
});

test('writeZip supports stored entries when compression is disabled', async () => {
  const bytes = await writeZip([{ name: 'plain.json', data: '{"ok":true}' }], { compress: false });
  const entries = readZipEntries(bytes);
  assert.equal(entries[0].method, 0);
  const data = await extractZipEntry(bytes, 'plain.json');
  assert.equal(decoder.decode(data), '{"ok":true}');
});

test('extractJsonFromZip selects the JSON payload and preserves UTF-8', async () => {
  const payload = { gstin: '27ABCDE1234F1Z5', fp: '042025', b2b: [] };
  const bytes = await writeZip([
    { name: 'readme.txt', data: 'not the payload' },
    { name: 'returns_offline_others_0.json', data: JSON.stringify(payload) }
  ]);
  const extracted = await extractJsonFromZip(bytes);
  assert.equal(extracted.ok, true);
  assert.equal(extracted.name, 'returns_offline_others_0.json');
  assert.deepEqual(JSON.parse(extracted.text), payload);
});

test('extractJsonFromZip reports a ZIP without JSON', async () => {
  const bytes = await writeZip([{ name: 'readme.txt', data: 'no json here' }]);
  const extracted = await extractJsonFromZip(bytes);
  assert.equal(extracted.ok, false);
  assert.match(extracted.error, /does not contain a JSON/i);
});
