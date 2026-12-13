import test from 'node:test';
import assert from 'node:assert/strict';

import {
  normalizeGstr1Return,
  normalizePeriods,
  readGstr1Files,
  buildGstr1Workbook,
  buildGstr1Filename,
  buildGstr1DownloadPath,
  parseGstr1Date
} from '../lib/gstr1.js';
import { writeZip } from '../lib/zip.js';

const GSTIN = '27ABCDE1234F1Z5';

function fixture() {
  return {
    gstin: GSTIN,
    fp: '042025',
    filing_typ: 'M',
    fil_dt: '11-05-2025',
    gt: 1000000,
    cur_gt: 500000,
    hash: 'abc123',
    b2b: [{
      ctin: '27AAAAA0000A1Z5',
      cfs: 'N',
      inv: [{
        inum: 'INV/1',
        idt: '01-04-2025',
        val: 118000,
        pos: '27',
        rchrg: 'N',
        inv_typ: 'R',
        cflag: 'N',
        flag: 'U',
        updby: 'S',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 100000, iamt: 0, camt: 9000, samt: 9000, csamt: 0 } }]
      }]
    }],
    b2ba: [{
      ctin: '27AAAAA0000A1Z5',
      inv: [{
        inum: 'INV/1',
        idt: '01-04-2025',
        oinum: 'INV/0',
        oidt: '01-03-2025',
        val: 118000,
        pos: '27',
        rchrg: 'N',
        inv_typ: 'R',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 100000, iamt: 0, camt: 9000, samt: 9000 } }]
      }]
    }],
    b2cl: [{
      pos: '29',
      inv: [{
        inum: 'B2CL/1',
        idt: '02-04-2025',
        val: 236000,
        pos: '29',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 200000, iamt: 36000 } }]
      }]
    }],
    b2cla: [{
      pos: '29',
      inv: [{
        inum: 'B2CL/1',
        idt: '02-04-2025',
        oinum: 'B2CL/0',
        oidt: '01-02-2025',
        val: 236000,
        pos: '29',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 200000, iamt: 36000 } }]
      }]
    }],
    b2cs: [{ sply_ty: 'INTRA', pos: '27', typ: 'OE', rt: 18, txval: 10000, camt: 900, samt: 900, flag: 'N' }],
    b2csa: [{ sply_ty: 'INTRA', pos: '27', typ: 'OE', rt: 18, txval: 10000, camt: 900, samt: 900, omon: '032025' }],
    cdnr: [{
      ctin: '27AAAAA0000A1Z5',
      nt: [{
        nt_num: 'CN/1',
        nt_dt: '03-04-2025',
        val: 11800,
        pos: '27',
        rchrg: 'N',
        ntty: 'C',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, camt: 900, samt: 900 } }]
      }]
    }],
    cdnra: [{
      ctin: '27AAAAA0000A1Z5',
      nt: [{
        nt_num: 'CN/1',
        nt_dt: '03-04-2025',
        ont_num: 'CN/0',
        ont_dt: '01-03-2025',
        val: 11800,
        pos: '27',
        rchrg: 'N',
        ntty: 'C',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, camt: 900, samt: 900 } }]
      }]
    }],
    cdnur: [{
      typ: 'B2CS',
      nt_num: 'CNU/1',
      nt_dt: '04-04-2025',
      val: 11800,
      pos: '27',
      ntty: 'C',
      itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, camt: 900, samt: 900 } }]
    }],
    cdnura: [{
      typ: 'B2CS',
      nt_num: 'CNU/1',
      nt_dt: '04-04-2025',
      ont_num: 'CNU/0',
      ont_dt: '01-03-2025',
      val: 11800,
      pos: '27',
      ntty: 'C',
      itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, camt: 900, samt: 900 } }]
    }],
    exp: [{
      exp_typ: 'WPAY',
      inv: [{
        inum: 'EXP/1',
        idt: '05-04-2025',
        val: 118000,
        sbpcode: 'INMAA1',
        sbnum: 'SB1',
        sbdt: '06-04-2025',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 100000, iamt: 18000 } }]
      }]
    }],
    expa: [{
      exp_typ: 'WPAY',
      inv: [{
        inum: 'EXP/1',
        idt: '05-04-2025',
        oinum: 'EXP/0',
        oidt: '01-03-2025',
        val: 118000,
        sbpcode: 'INMAA1',
        sbnum: 'SB1',
        sbdt: '06-04-2025',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 100000, iamt: 18000 } }]
      }]
    }],
    at: [{ pos: '27', sply_ty: 'INTRA', itms: [{ rt: 18, ad_amt: 5000, camt: 450, samt: 450 }] }],
    ata: [{ pos: '27', sply_ty: 'INTRA', omon: '032025', itms: [{ rt: 18, ad_amt: 5000, camt: 450, samt: 450 }] }],
    txp: [{ typ: 'TXP', txval: 20000, camt: 1800, samt: 1800 }],
    txpd: [{ typ: 'TXP', txval: 20000, camt: 1800, samt: 1800, omon: '032025' }],
    hsn: {
      hsn_b2b: [{ num: 1, hsn_sc: '998362', desc: 'Advertising', uqc: 'NA', qty: 0, rt: 18, txval: 100000, camt: 9000, samt: 9000 }],
      hsn_b2c: [{ num: 2, hsn_sc: '998362', desc: 'Advertising', uqc: 'NA', qty: 0, rt: 18, txval: 10000, camt: 900, samt: 900 }],
      data: [{ num: 3, hsn_sc: '998362', desc: 'Advertising', uqc: 'NA', qty: 0, rt: 18, txval: 12345 }]
    },
    doc_issue: {
      doc_det: [
        { doc_num: 1, docs: [{ from: 'INV/1', to: 'INV/1', totnum: 1, cancel: 0, net_issue: 1 }] },
        { doc_num: 5, docs: [{ from: 'CN/1', to: 'CN/1', totnum: 1, cancel: 0, net_issue: 1 }] }
      ]
    },
    nil: { inv: [{ sply_ty: 'INTRAB2B', nil_amt: 100, expt_amt: 200, ngsup_amt: 300 }] },
    ecom: [{
      ctin: '27AAAAA0000A1Z5',
      etin: '27ECOMM0000E1Z5',
      inv: [{
        inum: 'EC/1',
        idt: '07-04-2025',
        val: 11800,
        pos: '27',
        rchrg: 'N',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, camt: 900, samt: 900 } }]
      }]
    }],
    ecoma: [{
      ctin: '27AAAAA0000A1Z5',
      etin: '27ECOMM0000E1Z5',
      inv: [{
        inum: 'EC/1',
        idt: '07-04-2025',
        oinum: 'EC/0',
        oidt: '01-03-2025',
        val: 11800,
        pos: '27',
        rchrg: 'N',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, camt: 900, samt: 900 } }]
      }]
    }],
    impg: [{
      stin: '27AAAAA0000A1Z5',
      inv: [{
        inum: 'IMP/1',
        idt: '08-04-2025',
        val: 11800,
        port_code: 'INMAA1',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, iamt: 1800 } }]
      }]
    }],
    impgsez: [{
      stin: '27AAAAA0000A1Z5',
      inv: [{
        inum: 'IMP/2',
        idt: '09-04-2025',
        val: 11800,
        port_code: 'INMAA1',
        itms: [{ num: 1, itm_det: { rt: 18, txval: 10000, iamt: 1800 } }]
      }]
    }],
    custom_section: [{ foo: 'bar', nested: { a: 1, b: 2 } }]
  };
}

test('parseGstr1Date handles the portal date formats', () => {
  assert.equal(parseGstr1Date('11-05-2025').toISOString().slice(0, 10), '2025-05-11');
  assert.equal(parseGstr1Date('11/05/2025').toISOString().slice(0, 10), '2025-05-11');
  assert.equal(parseGstr1Date('2025-05-11').toISOString().slice(0, 10), '2025-05-11');
  assert.equal(parseGstr1Date('11-May-2025').toISOString().slice(0, 10), '2025-05-11');
  assert.equal(parseGstr1Date('bad'), null);
});

test('normalizeGstr1Return covers every GSTR-1 section', () => {
  const ret = normalizeGstr1Return(fixture(), {
    source: { zipName: 'GSTR1_TEST_042025.zip', jsonName: 'returns.json', size: 2048 }
  });
  assert.equal(ret.meta.gstin, GSTIN);
  assert.equal(ret.meta.period, '042025');
  assert.equal(ret.meta.filedOn.toISOString().slice(0, 10), '2025-05-11');
  assert.equal(ret.meta.source.zipName, 'GSTR1_TEST_042025.zip');

  const expected = {
    b2bInvoices: 1,
    b2bItems: 1,
    b2baInvoices: 1,
    b2baItems: 1,
    b2clInvoices: 1,
    b2clItems: 1,
    b2claInvoices: 1,
    b2claItems: 1,
    b2csRows: 1,
    b2csaRows: 1,
    cdnrNotes: 1,
    cdnrItems: 1,
    cdnraNotes: 1,
    cdnraItems: 1,
    cdnurNotes: 1,
    cdnurItems: 1,
    cdnuraNotes: 1,
    cdnuraItems: 1,
    expInvoices: 1,
    expItems: 1,
    expaInvoices: 1,
    expaItems: 1,
    atRows: 1,
    ataRows: 1,
    txpRows: 1,
    txpdRows: 1,
    hsnRows: 3,
    docRows: 2,
    nilRows: 1,
    ecomInvoices: 1,
    ecomItems: 1,
    ecomaInvoices: 1,
    ecomaItems: 1,
    impgInvoices: 1,
    impgItems: 1,
    impgsezInvoices: 1,
    impgsezItems: 1
  };
  for (const [key, count] of Object.entries(expected)) {
    assert.equal(ret[key].length, count, key);
  }
  assert.ok(ret.otherRows.length >= 1);
  assert.ok(ret.issues.some((issue) => issue.code === 'UNKNOWN_SECTION'));
});

test('buildGstr1Workbook builds all detail sheets and handles missing periods', () => {
  const ret = normalizeGstr1Return(fixture(), { source: {} });
  const workbook = buildGstr1Workbook({
    gstin: GSTIN,
    periods: ['042025', '052025', '042026'],
    returns: [ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });

  const names = workbook.sheets.map((sheet) => sheet.name);
  for (const name of [
    'Summary', 'B2B Invoices', 'B2B Items', 'B2BA Amendments',
    'B2CL', 'B2CLA', 'B2CS', 'B2CSA', 'CDNR', 'CDNRA', 'CDNUR',
    'CDNURA', 'Exports', 'Export Amendments', 'Advances',
    'Advance Amendments', 'TXP', 'TXP Amendments', 'HSN Summary',
    'Documents Issued', 'Nil Exempt', 'E-commerce',
    'E-commerce Amendments', 'Imports', 'All Items', 'Turnover', 'Other Data',
    'Data Quality & Checks', 'Source Files', 'Notes'
  ]) {
    assert.ok(names.includes(name), name);
  }

  assert.equal(workbook.summary.available, 1);
  assert.equal(workbook.summary.totals.b2bTaxable, 100000);
  assert.equal(workbook.summary.totals.b2clTaxable, 200000);
  assert.equal(workbook.summary.totals.b2csTaxable, 10000);
  assert.equal(workbook.summary.totals.cdnrTaxable, -10000);
  assert.equal(workbook.summary.totals.cdnurTaxable, -10000);
  assert.equal(workbook.summary.totals.expTaxable, 100000);
  assert.equal(workbook.summary.totals.totalTaxable, 390000);
  assert.equal(workbook.summary.totals.hsnTaxable, 122345);
  assert.equal(workbook.summary.totals.hsnDiff, 267655);
  assert.equal(workbook.summary.totals.noteCount, 2);
  assert.equal(workbook.summary.totals.advanceReceived, 5000);

  const summary = workbook.sheets.find((sheet) => sheet.name === 'Summary');
  const dataRows = summary.rows.filter((row) => row.style === 'body' || row.style === 'muted');
  assert.equal(dataRows.length, 3);
  assert.equal(dataRows[1].cells[3].v, 'Not available');
  assert.equal(dataRows[2].cells[3].v, 'Not available');

  const quality = workbook.sheets.find((sheet) => sheet.name === 'Data Quality & Checks');
  assert.ok(quality.rows.length >= 3);
});

test('buildGstr1Workbook handles a full 24-month range across three financial years', () => {
  const ret = normalizeGstr1Return(fixture(), { source: {} });
  const periods = [];
  for (let index = 0; index < 24; index += 1) {
    const month = (index % 12) + 1;
    const year = 2025 + Math.floor(index / 12);
    periods.push(String(month).padStart(2, '0') + year);
  }
  const workbook = buildGstr1Workbook({
    gstin: GSTIN,
    periods,
    returns: [ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });
  const summary = workbook.sheets.find((sheet) => sheet.name === 'Summary');
  assert.equal(summary.rows.filter((row) => row.style === 'body' || row.style === 'muted').length, 24);
  assert.ok(summary.rows.some((row) => row.style === 'subtotal'));
  assert.equal(
    buildGstr1DownloadPath({ gstin: GSTIN, periods }),
    '27ABCDE1234F1Z5/2024-25_to_2026-27/GSTR1/GSTR-1_27ABCDE1234F1Z5_012025-122026.xlsx'
  );
});

test('buildGstr1Workbook reports duplicate periods and GSTIN mismatches', () => {
  const ret = normalizeGstr1Return(fixture(), { source: {} });
  const other = normalizeGstr1Return({ ...fixture(), gstin: '29ABCDE1234F1Z5' }, { source: {} });
  const workbook = buildGstr1Workbook({
    gstin: GSTIN,
    periods: ['042025'],
    returns: [ret, other],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });
  const quality = workbook.sheets.find((sheet) => sheet.name === 'Data Quality & Checks');
  const text = JSON.stringify(quality.rows);
  assert.match(text, /DUPLICATE_PERIOD|More than one JSON/);
  assert.equal(workbook.summary.available, 1);
});

test('readGstr1Files reads portal ZIPs and plain JSON files locally', async () => {
  const zipBytes = await writeZip([
    { name: 'returns_offline_others_0.json', data: JSON.stringify(fixture()) }
  ]);
  const second = { ...fixture(), fp: '052025', fil_dt: '11-06-2025' };
  const jsonBytes = new TextEncoder().encode(JSON.stringify(second));
  const result = await readGstr1Files([
    { name: 'return.zip', bytes: zipBytes },
    { name: 'return.json', bytes: jsonBytes },
    { name: 'broken.json', bytes: new TextEncoder().encode('not json') }
  ]);
  assert.equal(result.ok, true);
  assert.equal(result.returns.length, 2);
  assert.equal(result.failures.length, 1);
  assert.equal(result.returns[0].meta.period, '042025');
  assert.equal(result.returns[1].meta.period, '052025');

  const workbook = buildGstr1Workbook({
    gstin: GSTIN,
    periods: ['042025', '052025'],
    returns: result.returns,
    fileIssues: result.failures.map((failure) => ({
      severity: 'Warning',
      code: 'FILE_UNREADABLE',
      issue: failure.error,
      reference: failure.name
    })),
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });
  const quality = workbook.sheets.find((sheet) => sheet.name === 'Data Quality & Checks');
  assert.match(JSON.stringify(quality.rows), /broken\.json|FILE_UNREADABLE|not json/);
});

test('filenames and paths handle single, annual and cross-FY ranges', () => {
  assert.equal(
    buildGstr1Filename({ gstin: GSTIN, periods: ['042025'] }),
    'GSTR1_27ABCDE1234F1Z5_042025.xlsx'
  );
  assert.equal(
    buildGstr1Filename({
      gstin: GSTIN,
      periods: ['042025', '052025', '062025', '072025', '082025', '092025', '102025', '112025', '122025', '012026', '022026', '032026']
    }),
    'GSTR-1_FY2025-26_27ABCDE1234F1Z5.xlsx'
  );
  assert.equal(
    buildGstr1Filename({ gstin: GSTIN, periods: ['042025', '042026'] }),
    'GSTR-1_27ABCDE1234F1Z5_042025-042026.xlsx'
  );
  assert.equal(
    buildGstr1DownloadPath({ gstin: GSTIN, periods: ['042025', '042026'] }),
    '27ABCDE1234F1Z5/2025-26_to_2026-27/GSTR1/GSTR-1_27ABCDE1234F1Z5_042025-042026.xlsx'
  );
});

test('normalizePeriods sorts chronologically and rejects more than 24 months', () => {
  const periods = normalizePeriods(['032026', '042025', '012026', '132025', 'bad']);
  assert.deepEqual(periods.map((item) => item.period), ['042025', '012026', '032026']);
  const twentyFive = [];
  let index = 0;
  let year = 2024;
  while (twentyFive.length < 25) {
    const month = (index % 12) + 1;
    twentyFive.push(String(month).padStart(2, '0') + year);
    index += 1;
    if (index % 12 === 0) year += 1;
  }
  assert.throws(() => normalizePeriods(twentyFive), /24 months/);
});
