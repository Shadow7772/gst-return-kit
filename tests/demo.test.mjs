import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

import { normalizeGstr1Return, buildGstr1Workbook } from '../lib/gstr1.js';
import { normalizeGstr2bReturn, buildGstr2bWorkbook } from '../lib/gstr2b.js';

const generatedAt = new Date('2026-12-13T00:00:00Z');

test('the public GSTR-1 demo fixture builds its workbook', () => {
  const payload = JSON.parse(
    readFileSync(new URL('../demo/sample-gstr1.json', import.meta.url), 'utf8')
  );
  const ret = normalizeGstr1Return(payload, { source: { jsonName: 'sample-gstr1.json' } });
  assert.equal(ret.meta.period, '042025');
  assert.equal(ret.meta.gstin, '27ABCDE1234F1Z5');

  const workbook = buildGstr1Workbook({
    gstin: ret.meta.gstin,
    periods: [ret.meta.period],
    returns: [ret],
    generatedAt
  });
  assert.equal(workbook.sheets.length, 29);
  assert.equal(workbook.summary.available, 1);
  assert.equal(workbook.summary.totals.totalTaxable, 390000);
  assert.equal(workbook.summary.totals.totalTax, 70200);
  assert.ok(workbook.sheets.some((sheet) => sheet.name === 'B2B Invoices'));
  assert.ok(workbook.sheets.some((sheet) => sheet.name === 'HSN Summary'));
});

test('the public GSTR-2B demo fixture builds its workbook', () => {
  const payload = JSON.parse(
    readFileSync(new URL('../demo/sample-gstr2b.json', import.meta.url), 'utf8')
  );
  const ret = normalizeGstr2bReturn(payload, { source: { jsonName: 'sample-gstr2b.json' } });
  assert.equal(ret.meta.period, '042025');
  assert.equal(ret.meta.gstin, '27ABCDE1234F1Z5');

  const workbook = buildGstr2bWorkbook({
    gstin: ret.meta.gstin,
    periods: [ret.meta.period],
    returns: [ret],
    generatedAt
  });
  assert.equal(workbook.sheets.length, 19);
  assert.equal(workbook.summary.available, 1);
  assert.equal(workbook.summary.totals.itcAvailable, 19800);
  assert.ok(workbook.sheets.some((sheet) => sheet.name === 'B2B'));
  assert.ok(workbook.sheets.some((sheet) => sheet.name === 'Supplier Summary'));
});
