import test from 'node:test';
import assert from 'node:assert/strict';

import {
  normalizeGstr2bReturn,
  readGstr2bFiles,
  buildGstr2bWorkbook,
  buildGstr2bFilename,
  buildGstr2bDownloadPath
} from '../lib/gstr2b.js';
import { writeZip } from '../lib/zip.js';

const GSTIN = '27ABCDE1234F1Z5';

function fixture() {
  return {
    gstin: GSTIN,
    rtnprd: '042025',
    gendt: '14-05-2025',
    version: '1.0',
    docdata: {
      b2b: [{
        ctin: '27AAAAA0000A1Z5',
        trdnm: 'Alpha Supplies',
        supprd: '042025',
        supfildt: '09-05-2025',
        inv: [{
          inum: 'INV/1',
          dt: '01-04-2025',
          val: 118000,
          txval: 100000,
          igst: 0,
          cgst: 9000,
          sgst: 9000,
          cess: 0,
          itcavl: 'Y',
          rsn: '',
          imsStatus: 'N',
          typ: 'R',
          pos: '27',
          rev: 'N',
          srctyp: 'E-Invoice',
          irn: 'irn-1',
          irngendate: '02-04-2025'
        }]
      }],
      b2ba: [{
        ctin: '27AAAAA0000A1Z5',
        trdnm: 'Alpha Supplies',
        inv: [{
          inum: 'INV/1',
          dt: '01-04-2025',
          oinum: 'INV/0',
          oidt: '01-03-2025',
          val: 118000,
          txval: 100000,
          cgst: 9000,
          sgst: 9000,
          itcavl: 'Y',
          typ: 'R',
          pos: '27'
        }]
      }],
      cdnr: [{
        ctin: '27AAAAA0000A1Z5',
        trdnm: 'Alpha Supplies',
        nt: [{
          ntnum: 'CN/1',
          dt: '03-04-2025',
          val: 11800,
          txval: 10000,
          cgst: 900,
          sgst: 900,
          itcavl: 'Y',
          typ: 'C',
          suptyp: 'R',
          pos: '27',
          rev: 'N'
        }]
      }],
      cdnra: [{
        ctin: '27AAAAA0000A1Z5',
        trdnm: 'Alpha Supplies',
        nt: [{
          ntnum: 'CN/1',
          dt: '03-04-2025',
          ont_num: 'CN/0',
          ont_dt: '01-03-2025',
          val: 11800,
          txval: 10000,
          cgst: 900,
          sgst: 900,
          itcavl: 'Y',
          typ: 'C',
          pos: '27'
        }]
      }],
      isd: [{
        ctin: '27ISD00000A1Z5',
        trdnm: 'ISD Co',
        doclist: [{
          doctyp: 'ISD',
          docnum: 'ISD/1',
          docdt: '04-04-2025',
          oinum: 'INV/1',
          oidt: '01-04-2025',
          txval: 50000,
          igst: 9000,
          itcavl: 'Y',
          isdprd: '042025',
          isdfldt: '10-05-2025'
        }]
      }],
      isda: [],
      impg: [{
        stin: '27IMPORTER1Z5',
        inv: [{
          inum: 'BOE/1',
          idt: '05-04-2025',
          val: 118000,
          txval: 100000,
          igst: 18000,
          portcode: 'INMAA1',
          icegatedt: '04-04-2025'
        }]
      }],
      impgsez: [{
        stin: '27SEZ00000A1Z5',
        inv: [{
          inum: 'BOE/2',
          idt: '06-04-2025',
          val: 59000,
          txval: 50000,
          igst: 9000,
          portcode: 'INMAA1'
        }]
      }],
      ecom: [{
        ctin: '27ECO00000A1Z5',
        etin: '27ECO00000A1Z5',
        trdnm: 'ECO Co',
        inv: [{
          inum: 'EC/1',
          dt: '07-04-2025',
          val: 11800,
          txval: 10000,
          cgst: 900,
          sgst: 900,
          itcavl: 'Y',
          pos: '27'
        }]
      }],
      ecoma: [{
        ctin: '27ECO00000A1Z5',
        etin: '27ECO00000A1Z5',
        trdnm: 'ECO Co',
        inv: [{
          inum: 'EC/1',
          dt: '07-04-2025',
          oinum: 'EC/0',
          oidt: '01-03-2025',
          val: 11800,
          txval: 10000,
          cgst: 900,
          sgst: 900,
          itcavl: 'Y',
          pos: '27'
        }]
      }]
    },
    docdataRej: {
      b2b: [{
        ctin: '27REJECTED1Z5',
        trdnm: 'Rejected Co',
        inv: [{
          inum: 'REJ/1',
          dt: '08-04-2025',
          val: 11800,
          txval: 10000,
          cgst: 900,
          sgst: 900,
          itcavl: 'N',
          imsStatus: 'R',
          pos: '27'
        }]
      }]
    },
    itcsumm: {
      itcavl: {
        nonrevsup: {
          b2b: { txval: 100000, igst: 0, cgst: 9000, sgst: 9000, cess: 0 },
          igst: 0, cgst: 9000, sgst: 9000, cess: 0
        },
        othersup: {
          cdnr: { txval: 10000, igst: 0, cgst: 900, sgst: 900, cess: 0 },
          igst: 0, cgst: 900, sgst: 900, cess: 0
        }
      },
      itcnotavl: {},
      itcrej: {}
    },
    cpsumm: {
      b2b: [{
        ctin: '27AAAAA0000A1Z5',
        trdnm: 'Alpha Supplies',
        ttldocs: 1,
        txval: 100000,
        igst: 0,
        cgst: 9000,
        sgst: 9000,
        cess: 0,
        supprd: '042025',
        supfildt: '09-05-2025'
      }],
      cdnr: [{
        ctin: '27AAAAA0000A1Z5',
        trdnm: 'Alpha Supplies',
        ttldocs: 1,
        txval: 10000,
        igst: 0,
        cgst: 900,
        sgst: 900,
        cess: 0,
        nttyp: 'C',
        supprd: '042025',
        supfildt: '09-05-2025'
      }]
    },
    hsnsumm: {
      data: [{ hsn_sc: '998362', desc: 'Advertising', uqc: 'NA', qty: 0, rt: 18, txval: 100000, camt: 9000, samt: 9000 }]
    }
  };
}

test('normalizeGstr2bReturn covers B2B, notes, ISD, imports, ECO and rejected sections', () => {
  const ret = normalizeGstr2bReturn(fixture(), {
    source: { jsonName: 'GSTR2B_TEST_042025.json', size: 1024 }
  });
  assert.equal(ret.meta.gstin, GSTIN);
  assert.equal(ret.meta.period, '042025');
  assert.equal(ret.b2bInvoices.length, 1);
  assert.equal(ret.b2baInvoices.length, 1);
  assert.equal(ret.cdnrNotes.length, 1);
  assert.equal(ret.cdnraNotes.length, 1);
  assert.equal(ret.isdDocs.length, 1);
  assert.equal(ret.impgBills.length, 1);
  assert.equal(ret.impgsezBills.length, 1);
  assert.equal(ret.ecomInvoices.length, 1);
  assert.equal(ret.ecomaInvoices.length, 1);
  assert.equal(ret.rejected.length, 1);
  assert.equal(ret.hsnRows.length, 1);
  assert.ok(ret.itcSummary.length >= 2);
  assert.equal(ret.b2bInvoices[0].supplierName, 'Alpha Supplies');
  assert.equal(ret.b2bInvoices[0].status, 'ITC Available');
  assert.equal(ret.cdnrNotes[0].documentType, 'Credit Note');
  assert.equal(ret.rejected[0].status, 'Rejected');
});

test('normalizeGstr2bReturn supports the older R2A invoice+items shape', () => {
  const older = {
    gstin: GSTIN,
    fp: '052025',
    b2b: [{
      ctin: '27AAAAA0000A1Z5',
      inv: [{
        inum: 'INV/2',
        idt: '01-05-2025',
        val: 118000,
        itms: [{ num: 1, itm_det: { rt: 18, txval: 100000, camt: 9000, samt: 9000 } }]
      }]
    }],
    cdn: [{
      ctin: '27AAAAA0000A1Z5',
      nt: [{ nt_num: 'CN/2', nt_dt: '02-05-2025', val: 11800, itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, camt: 900, samt: 900 } }] }]
    }]
  };
  const ret = normalizeGstr2bReturn(older, {});
  assert.equal(ret.meta.period, '052025');
  assert.equal(ret.b2bInvoices.length, 1);
  assert.equal(ret.b2bInvoices[0].taxable, 100000);
  assert.equal(ret.b2bInvoices[0].cgst, 9000);
  assert.equal(ret.cdnrNotes.length, 1);
  assert.equal(ret.cdnrNotes[0].taxable, 10000);
});

test('buildGstr2bWorkbook creates ITC, detail, supplier, rejected and quality sheets', () => {
  const ret = normalizeGstr2bReturn(fixture(), { source: {} });
  const workbook = buildGstr2bWorkbook({
    gstin: GSTIN,
    periods: ['042025', '052025'],
    returns: [ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });
  const names = workbook.sheets.map((sheet) => sheet.name);
  for (const name of [
    'Summary', 'ITC Available', 'ITC Not Available', 'ITC Rejected',
    'B2B', 'B2BA', 'CDNR', 'CDNRA', 'ISD', 'IMPG', 'IMPGSEZ',
    'ECOM', 'ECOMA', 'Rejected & Pending', 'Supplier Summary',
    'HSN Summary', 'Data Quality & Checks', 'Source Files', 'Notes'
  ]) {
    assert.ok(names.includes(name), name);
  }
  assert.equal(workbook.summary.available, 1);
  assert.equal(workbook.summary.totals.b2bInvoices, 1);
  assert.equal(workbook.summary.totals.b2bTaxable, 100000);
  assert.equal(workbook.summary.totals.b2bSuppliers, 1);
  assert.equal(workbook.summary.totals.cdnrTaxable, -10000);
  assert.equal(workbook.summary.totals.totalTaxable, 300000);
  assert.equal(workbook.summary.totals.itcAvailable, 19800);
  assert.equal(workbook.summary.totals.rejectedDocs, 1);

  const summary = workbook.sheets.find((sheet) => sheet.name === 'Summary');
  const rows = summary.rows.filter((row) => row.style === 'body' || row.style === 'muted');
  assert.equal(rows.length, 2);
  assert.equal(rows[1].cells[3].v, 'Not available');
  const quality = workbook.sheets.find((sheet) => sheet.name === 'Data Quality & Checks');
  assert.match(JSON.stringify(quality.rows), /No GSTR-2B JSON/);
});

test('buildGstr2bWorkbook handles a full 24-month range across three financial years', () => {
  const ret = normalizeGstr2bReturn(fixture(), { source: {} });
  const periods = [];
  for (let index = 0; index < 24; index += 1) {
    const month = (index % 12) + 1;
    const year = 2025 + Math.floor(index / 12);
    periods.push(String(month).padStart(2, '0') + year);
  }
  const workbook = buildGstr2bWorkbook({
    gstin: GSTIN,
    periods,
    returns: [ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });
  const summary = workbook.sheets.find((sheet) => sheet.name === 'Summary');
  assert.equal(summary.rows.filter((row) => row.style === 'body' || row.style === 'muted').length, 24);
  assert.ok(summary.rows.some((row) => row.style === 'subtotal'));
  assert.equal(
    buildGstr2bDownloadPath({ gstin: GSTIN, periods }),
    '27ABCDE1234F1Z5/2024-25_to_2026-27/GSTR2B/GSTR-2B_27ABCDE1234F1Z5_012025-122026.xlsx'
  );
});

test('readGstr2bFiles reads JSON and ZIP files and reports failures', async () => {
  const json = new TextEncoder().encode(JSON.stringify(fixture()));
  const zip = await writeZip([{ name: 'GSTR2B_TEST_052025.json', data: JSON.stringify({ ...fixture(), rtnprd: '052025' }) }]);
  const result = await readGstr2bFiles([
    { name: 'return.json', bytes: json },
    { name: 'return.zip', bytes: zip },
    { name: 'broken.json', bytes: new TextEncoder().encode('not json') }
  ]);
  assert.equal(result.ok, true);
  assert.equal(result.returns.length, 2);
  assert.equal(result.failures.length, 1);
});

test('GSTR-2B filenames and paths handle single, annual and cross-FY ranges', () => {
  assert.equal(
    buildGstr2bFilename({ gstin: GSTIN, periods: ['042025'] }),
    'GSTR2B_27ABCDE1234F1Z5_042025.xlsx'
  );
  assert.equal(
    buildGstr2bFilename({
      gstin: GSTIN,
      periods: ['042025', '052025', '062025', '072025', '082025', '092025', '102025', '112025', '122025', '012026', '022026', '032026']
    }),
    'GSTR-2B_FY2025-26_27ABCDE1234F1Z5.xlsx'
  );
  assert.equal(
    buildGstr2bDownloadPath({ gstin: GSTIN, periods: ['042025', '042026'] }),
    '27ABCDE1234F1Z5/2025-26_to_2026-27/GSTR2B/GSTR-2B_27ABCDE1234F1Z5_042025-042026.xlsx'
  );
});
