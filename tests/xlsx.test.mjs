import test from 'node:test';
import assert from 'node:assert/strict';

import { buildXlsx, buildXlsxParts } from '../lib/xlsx.js';
import { readZipEntries, extractZipEntry } from '../lib/zip.js';

const decoder = new TextDecoder();

function sampleWorkbook() {
  return {
    meta: {
      title: 'Test GSTR-1 workbook',
      subject: 'Test',
      creator: 'GST Return Kit',
      created: new Date('2026-12-12T00:00:00Z')
    },
    sheets: [
      {
        name: 'Summary',
        title: 'GSTR-1 - SUMMARY',
        subtitle: 'GSTIN 27TEST | Apr 2025 – Mar 2026',
        columns: [
          { header: 'Month', width: 16, type: 'text' },
          { header: 'Taxable', width: 15, type: 'money' },
          { header: 'Invoices', width: 11, type: 'int' },
          { header: 'Filed On', width: 13, type: 'date' },
          { header: 'Status', width: 14, type: 'text' }
        ],
        rows: [
          { cells: ['April 2025', 2474891.5, 10, new Date(Date.UTC(2025, 4, 11)), 'Available'] },
          { cells: ['May 2025', 1308063, 9, new Date(Date.UTC(2025, 5, 11)), 'Available'] },
          { style: 'subtotal', cells: ['FY 2025-26 total', 3782954.5, 19, '', ''] },
          { style: 'total', cells: ['GRAND TOTAL', 3782954.5, 19, '', ''] },
          {
            style: 'note',
            height: 30,
            cells: [{ v: 'UTF-8 & <XML> "quotes" ₹', span: 5 }]
          }
        ],
        autoFilter: false
      },
      {
        name: 'B2B Invoices',
        title: 'B2B - Registered invoices',
        subtitle: 'One row per invoice',
        titleSize: 'detail',
        columns: [
          { header: 'Month', width: 14, type: 'text' },
          { header: 'Customer GSTIN', width: 18, type: 'text' },
          { header: 'Invoice No', width: 16, type: 'text' },
          { header: 'Rate %', width: 9, type: 'rate' },
          { header: 'Taxable', width: 15, type: 'money' },
          { header: 'IGST', width: 11, type: 'money' }
        ],
        rows: [
          { cells: ['April 2025', '27DKYPP0982H1ZB', 'VM/01', 18, 100000, 0] },
          { cells: ['April 2025', '27AACCD7714K1ZH', 'VM25-26/02', 18, 701098, 0] },
          { style: 'total', cells: ['TOTAL', '', '', '', 801098, 0] }
        ]
      }
    ]
  };
}

test('buildXlsxParts creates the required OOXML parts', () => {
  const parts = buildXlsxParts(sampleWorkbook());
  const names = parts.map((part) => part.name);
  assert.ok(names.includes('[Content_Types].xml'));
  assert.ok(names.includes('_rels/.rels'));
  assert.ok(names.includes('xl/workbook.xml'));
  assert.ok(names.includes('xl/styles.xml'));
  assert.ok(names.includes('xl/worksheets/sheet1.xml'));
  assert.ok(names.includes('xl/worksheets/sheet2.xml'));
});

test('buildXlsx produces a readable ZIP with styles, merges and filters', async () => {
  const bytes = await buildXlsx(sampleWorkbook());
  const entries = readZipEntries(bytes);
  assert.ok(entries.length >= 8);

  const workbook = decoder.decode(await extractZipEntry(bytes, 'xl/workbook.xml'));
  assert.match(workbook, /name="Summary"/);
  assert.match(workbook, /name="B2B Invoices"/);

  const summary = decoder.decode(await extractZipEntry(bytes, 'xl/worksheets/sheet1.xml'));
  assert.match(summary, /<mergeCell ref="A1:E1"\/>/);
  assert.match(summary, /<mergeCell ref="A2:E2"\/>/);
  assert.match(summary, /UTF-8 &amp; &lt;XML&gt; &quot;quotes&quot; ₹/);
  assert.match(summary, /<v>45788<\/v>/);
  assert.match(summary, /t="inlineStr"/);
  assert.match(summary, /<pane ySplit="3"/);

  const b2b = decoder.decode(await extractZipEntry(bytes, 'xl/worksheets/sheet2.xml'));
  assert.match(b2b, /<autoFilter ref="A3:F5"\/>/);
  assert.match(b2b, /<mergeCell ref="A1:F1"\/>/);
  assert.match(b2b, /<v>801098<\/v>/);

  const styles = decoder.decode(await extractZipEntry(bytes, 'xl/styles.xml'));
  assert.match(styles, /<numFmt numFmtId="164" formatCode="#,##0.00"\/>/);
  assert.match(styles, /<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/);
  assert.match(styles, /<border><left style="thin">/);
});

test('sheet names are sanitised, unique and limited to 31 characters', () => {
  const workbook = sampleWorkbook();
  workbook.sheets[0].name = 'A/B:C*D?E[F]G';
  workbook.sheets[1].name = 'A/B:C*D?E[F]G';
  const parts = buildXlsxParts(workbook);
  const workbookXml = parts.find((part) => part.name === 'xl/workbook.xml').data;
  assert.match(workbookXml, /name="A B C D E F G"/);
  assert.match(workbookXml, /name="A B C D E F G 2"/);

  const long = sampleWorkbook();
  long.sheets[0].name = 'X'.repeat(60);
  const longParts = buildXlsxParts(long);
  const longXml = longParts.find((part) => part.name === 'xl/workbook.xml').data;
  const match = longXml.match(/name="(X+)"/);
  assert.equal(match[1].length, 31);
});
