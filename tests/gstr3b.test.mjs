import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

import {
  normalizeGstr3bReturn,
  readGstr3bFiles,
  buildGstr3bWorkbook,
  buildGstr3bFilename,
  buildGstr3bDownloadPath
} from '../lib/gstr3b.js';
import { writeZip } from '../lib/zip.js';

const GSTIN = '27ABCDE1234F1Z5';

function fixture() {
  return {
    gstin: GSTIN,
    ret_period: '042025',
    sysint_updated: 'Y',
    sup_details: {
      osup_det: { txval: 100000, iamt: 1800, camt: 9000, samt: 9000, csamt: 0 },
      osup_zero: { txval: 5000, iamt: 0, camt: 0, samt: 0, csamt: 0 },
      osup_nil_exmp: { txval: 2000, iamt: 0, camt: 0, samt: 0, csamt: 0 },
      isup_rev: { txval: 0, iamt: 0, camt: 0, samt: 0, csamt: 0 },
      osup_nongst: { txval: 500, iamt: 0, camt: 0, samt: 0, csamt: 0 }
    },
    inter_sup: {
      unreg_details: [{ pos: '27', txval: 10000, iamt: 1800 }],
      comp_details: [{ pos: '29', txval: 5000, iamt: 900 }],
      uin_details: []
    },
    eco_dtls: {
      eco_sup: { txval: 3000, camt: 270, samt: 270 },
      eco_reg_sup: { txval: 1000 }
    },
    inward_sup: {
      isup_details: [
        { ty: 'GST', inter: 500, intra: 800 },
        { ty: 'NONGST', inter: 0, intra: 200 }
      ]
    },
    itc_elg: {
      itc_avl: [
        { ty: 'IMPG', iamt: 1000 },
        { ty: 'ISRC', iamt: 500 },
        { ty: 'ISD', camt: 300, samt: 300 },
        { ty: 'IMPS', camt: 100, samt: 100 },
        { ty: 'OTH', camt: 2000, samt: 2000, csamt: 50 }
      ],
      itc_rev: [
        { ty: 'RUL', camt: 100, samt: 100, csamt: 10 },
        { ty: 'OTH', camt: 50, samt: 50 }
      ],
      itc_inelg: [
        { ty: 'RUL', camt: 200, samt: 200 },
        { ty: 'OTH', camt: 25, samt: 25 }
      ],
      itc_net: { iamt: 1500, camt: 2250, samt: 2250, csamt: 40 }
    },
    intr_ltfee: {
      intr_details: { iamt: 18.25, camt: 90.75, samt: 90.75, csamt: 0 },
      ltfee_details: { iamt: 0, camt: 50, samt: 50, csamt: 0 }
    },
    taxpayble: {
      returnsDbCdredList: {
        tax_pay: [{
          igst: { tx: 1800, intr: 18, pen: 0, fee: 0, oth: 0, tot: 1818 },
          cgst: { tx: 9000, intr: 91, pen: 25, fee: 25, oth: 0, tot: 9141 },
          sgst: { tx: 9000, intr: 91, pen: 25, fee: 25, oth: 0, tot: 9141 },
          cess: { tx: 0, intr: 0, pen: 0, fee: 0, oth: 0, tot: 0 },
          debit_id: 'DC-1',
          trandate: '20-05-2025'
        }],
        net_tax_pay: [{
          igst: { tx: 1800, tot: 1800 },
          cgst: { tx: 9000, tot: 9000 },
          sgst: { tx: 9000, tot: 9000 },
          debit_id: 'AC-1',
          trandate: '20-05-2025'
        }],
        tax_paid: {
          pd_by_cash: [{
            igst: { tx: 0, tot: 0 },
            cgst: { tx: 7141, tot: 7141 },
            sgst: { tx: 7141, tot: 7141 },
            cess: { tx: 0, tot: 0 },
            debit_id: 'DC-1',
            trandate: '20-05-2025'
          }],
          pd_by_itc: [{
            igst_igst_amt: 1000,
            cgst_cgst_amt: 2000,
            sgst_sgst_amt: 2000,
            igst_cgst_amt: 0,
            igst_sgst_amt: 0,
            cgst_igst_amt: 0,
            sgst_igst_amt: 0,
            cess_cess_amt: 0,
            debit_id: 'DI-1',
            trandate: '20-05-2025'
          }],
          pd_by_nls: [{
            igst: { tx: 818, tot: 818 },
            cgst: { tx: 0, tot: 0 },
            sgst: { tx: 0, tot: 0 },
            cess: { tx: 0, tot: 0 },
            debit_id: 'AC-1',
            trandate: '20-05-2025'
          }]
        }
      },
      bal: {
        cash_bal: { igst_tot_bal: 100, cgst_tot_bal: 0, sgst_tot_bal: 0, cess_tot_bal: 0 },
        itc_bal: { igst_bal: 500, cgst_bal: 250, sgst_bal: 250, cess_bal: 40 }
      },
      status: 2
    },
    tt_val: { tt_csh_pd: 14282, tt_itc_pd: 5000, tt_pay: 818 },
    qn: { q1: 'N', q2: 'Y', q3: 'Y', q4: 'Y', q5: 'Y', q6: 'Y', q7: 'N' },
    liab_breakup: [
      { ret_period: '042025', liability: { iamt: 1800, camt: 7500, samt: 7500, csamt: 0 } },
      { ret_period: '032025', liability: { iamt: 0, camt: 1500, samt: 1500, csamt: 0 } }
    ]
  };
}

test('normalizeGstr3bReturn reads supplies, ITC, funding, balances and declaration', () => {
  const ret = normalizeGstr3bReturn(fixture(), {
    source: { jsonName: 'GSTR3B_TEST_042025.json', size: 2048 }
  });

  assert.equal(ret.meta.gstin, GSTIN);
  assert.equal(ret.meta.period, '042025');
  assert.equal(ret.meta.status, 'Filed');
  assert.equal(ret.meta.source.jsonName, 'GSTR3B_TEST_042025.json');
  assert.equal(ret.meta.paidOn.toISOString().slice(0, 10), '2025-05-20');

  assert.equal(ret.supplyRows.length, 5);
  assert.equal(ret.supplyRows[0].table, '3.1(a)');
  assert.equal(ret.supplyRows[0].taxable, 100000);
  assert.equal(ret.supplyRows[0].igst, 1800);
  assert.equal(ret.interStateRows.length, 2);
  assert.equal(ret.ecoRows.length, 2);
  assert.equal(ret.ecoRows[0].section, 'ECO supplies');
  assert.equal(ret.inwardRows.length, 2);

  assert.equal(ret.itcRows.filter((row) => row.table === '4(A)').length, 5);
  assert.equal(ret.itcRows.find((row) => row.table === '4(B)' && row.code === 'OTH').description,
    'Other reversals');
  assert.equal(ret.itcRows.find((row) => row.table === '4(D)' && row.code === 'RUL').description,
    'Ineligible ITC - section 17(5) and rules');
  assert.equal(ret.itcRows.find((row) => row.table === '4(C)').code, 'NET');

  assert.equal(ret.totals.outputTaxable, 100000);
  assert.equal(ret.totals.outputTax, 19800);
  assert.equal(ret.totals.itcAvailable, 6350);
  assert.equal(ret.totals.itcReversed, 310);
  assert.equal(ret.totals.itcNet, 6040);
  assert.equal(ret.totals.taxDebit, 20100);
  assert.equal(ret.totals.taxPaid, 20100);
  assert.equal(ret.totals.cashPaid, 14282);
  assert.equal(ret.totals.itcPaid, 5000);
  assert.equal(ret.totals.nlsPaid, 818);
  assert.equal(ret.totals.interest, 199.75);
  assert.equal(ret.totals.lateFee, 100);
  assert.equal(ret.totals.ttTotal, 20100);

  const igst = ret.taxRows.find((row) => row.head === 'IGST');
  const cgst = ret.taxRows.find((row) => row.head === 'CGST');
  assert.equal(igst.interest, 18.25);
  assert.equal(igst.tax, 1799.75);
  assert.equal(igst.totalDebit, 1818);
  assert.equal(igst.cash, 0);
  assert.equal(igst.itc, 1000);
  assert.equal(igst.nls, 818);
  assert.equal(igst.settled, 1818);
  assert.equal(cgst.interest, 90.75);
  assert.equal(cgst.lateFee, 50);
  assert.equal(cgst.tax, 9000.25);
  assert.equal(cgst.cash, 7141);
  assert.equal(cgst.itc, 2000);
  for (const row of ret.taxRows) {
    assert.equal(row.tax + row.interest + row.lateFee + row.other, row.totalDebit);
    assert.equal(row.settled, row.totalDebit);
  }

  assert.equal(ret.closing.cashIgst, 100);
  assert.equal(ret.closing.itcIgst, 500);
  assert.equal(ret.closing.itcCess, 40);
  assert.equal(ret.liabilityRows.length, 2);
  assert.equal(ret.declaration.q2, 'Y');
  assert.deepEqual(ret.issues, []);
});

test('normalizeGstr3bReturn handles a negative liability through NLS and keeps rupee rounding', () => {
  const payload = fixture();
  payload.sup_details.osup_det.iamt = -100;
  payload.taxpayble.returnsDbCdredList.tax_pay[0].igst = {
    tx: -100, intr: 0, pen: 0, fee: 0, oth: 0, tot: 0
  };
  payload.intr_ltfee.intr_details.iamt = 0;
  payload.taxpayble.returnsDbCdredList.tax_paid.pd_by_itc[0].igst_igst_amt = 0;
  payload.taxpayble.returnsDbCdredList.tax_paid.pd_by_nls = [];
  payload.tt_val.tt_itc_pd = 4000;
  payload.tt_val.tt_pay = 0;

  const ret = normalizeGstr3bReturn(payload, {});
  const igst = ret.taxRows.find((row) => row.head === 'IGST');
  assert.equal(igst.tax, 0);
  assert.equal(igst.totalDebit, 0);
  assert.equal(igst.settled, 0);
  assert.equal(ret.totals.outputTax, 17900);
  assert.equal(ret.issues.some((issue) => issue.code === 'NEGATIVE_VALUE'), true);
  assert.equal(ret.issues.some((issue) => issue.code === 'TAX_PAID_MISMATCH'), false);
});

test('normalizeGstr3bReturn assigns cross-utilisation to the liability head', () => {
  const payload = fixture();
  payload.taxpayble.returnsDbCdredList.tax_paid.pd_by_itc[0] = {
    igst_igst_amt: 0,
    igst_cgst_amt: 1000,
    igst_sgst_amt: 0,
    cgst_cgst_amt: 1000,
    cgst_igst_amt: 1000,
    sgst_sgst_amt: 2000,
    sgst_igst_amt: 0,
    cess_cess_amt: 0,
    debit_id: 'DI-2',
    trandate: '20-05-2025'
  };
  const ret = normalizeGstr3bReturn(payload, {});
  assert.equal(ret.taxRows.find((row) => row.head === 'IGST').itc, 1000);
  assert.equal(ret.taxRows.find((row) => row.head === 'CGST').itc, 2000);
  assert.equal(ret.taxRows.find((row) => row.head === 'SGST').itc, 2000);
  assert.equal(ret.totals.itcPaid, 5000);
});

test('normalizeGstr3bReturn flags an empty return and accepts a body wrapper', () => {
  const empty = normalizeGstr3bReturn({
    data: { gstin: GSTIN, ret_period: '022025', taxpayble: {} }
  }, {});
  assert.equal(empty.meta.period, '022025');
  assert.equal(empty.meta.status, 'Unknown');
  assert.equal(empty.issues.some((issue) => issue.code === 'EMPTY_RETURN'), true);
  assert.equal(empty.supplyRows.length, 5);
  assert.equal(empty.totals.outputTax, 0);
});

test('buildGstr3bWorkbook creates every sheet and carries the month figures', () => {
  const ret = normalizeGstr3bReturn(fixture(), { source: { jsonName: 'GSTR3B_TEST_042025.json' } });
  const workbook = buildGstr3bWorkbook({
    gstin: GSTIN,
    periods: ['032025', '042025', '052025'],
    returns: [ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });

  const names = workbook.sheets.map((sheet) => sheet.name);
  for (const name of [
    'Summary', 'Outward Supplies', 'Inter-State Supplies', 'E-Commerce',
    'Inward Supplies', 'ITC', 'Tax Paid', 'Closing Balances', 'Declaration',
    'Liability Breakup', 'Reconciliation', 'Data Quality & Checks',
    'Source Files', 'Notes'
  ]) {
    assert.ok(names.includes(name), name);
  }
  assert.equal(workbook.summary.available, 1);
  assert.equal(workbook.summary.totals.outputTax, 19800);
  assert.equal(workbook.summary.totals.itcAvailable, 6350);
  assert.equal(workbook.summary.totals.totalPaid, 20100);

  const summary = workbook.sheets.find((sheet) => sheet.name === 'Summary');
  const body = summary.rows.filter((row) => row.style === 'body' || row.style === 'muted');
  assert.equal(body.length, 3);
  const april = body.find((row) => row.cells[1] === '042025');
  assert.equal(april.cells[3].v, 'Filed');
  assert.equal(april.cells[4] instanceof Date, true);
  assert.equal(april.cells[5], 100000);
  assert.equal(april.cells[10], 19800);
  assert.equal(april.cells[11], 6350);
  assert.equal(april.cells[14], 5000);
  assert.equal(april.cells[15], 14282);
  assert.equal(april.cells[16], 818);
  assert.equal(april.cells[17], 199.75);
  assert.equal(april.cells[18], 100);
  assert.equal(april.cells[19], 20100);
  assert.equal(april.cells[20], 100);
  assert.equal(april.cells[21], 1040);

  const itc = workbook.sheets.find((sheet) => sheet.name === 'ITC');
  assert.ok(itc.rows.some((row) => row.style === 'subtotal' && row.cells[0] === '4(A) TOTAL'));
  assert.ok(itc.rows.some((row) => row.style === 'subtotal' && row.cells[0] === '4(D) TOTAL'));
  const total4a = itc.rows.find((row) => row.cells[0] === '4(A) TOTAL');
  assert.equal(total4a.cells[7], 1500);
  assert.equal(total4a.cells[8], 2400);

  const tax = workbook.sheets.find((sheet) => sheet.name === 'Tax Paid');
  const taxBody = tax.rows.filter((row) => row.style === 'body');
  assert.equal(taxBody.length, 4);
  const taxTotal = tax.rows.find((row) => row.style === 'total');
  assert.equal(taxTotal.cells[4], 19800.25);
  assert.equal(taxTotal.cells[5], 199.75);
  assert.equal(taxTotal.cells[6], 100);
  assert.equal(taxTotal.cells[9], 14282);
  assert.equal(taxTotal.cells[10], 5000);
  assert.equal(taxTotal.cells[11], 818);
  assert.equal(taxTotal.cells[12], 20100);
  assert.equal(taxTotal.cells[13], 0);

  const reconciliation = workbook.sheets.find((sheet) => sheet.name === 'Reconciliation');
  const hasReview = reconciliation.rows.some((row) => {
    const status = row.cells && row.cells[5];
    const value = status && typeof status === 'object' ? status.v : status;
    return value === 'Review';
  });
  assert.equal(hasReview, false);

  const quality = workbook.sheets.find((sheet) => sheet.name === 'Data Quality & Checks');
  assert.match(JSON.stringify(quality.rows), /No GSTR-3B JSON/);
});

test('buildGstr3bWorkbook appends sheet notes to every table sheet', () => {
  const ret = normalizeGstr3bReturn(fixture(), { source: {} });
  const workbook = buildGstr3bWorkbook({
    gstin: GSTIN,
    periods: ['042025'],
    returns: [ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });
  const documented = [
    'Summary', 'Outward Supplies', 'Inter-State Supplies', 'E-Commerce',
    'Inward Supplies', 'ITC', 'Tax Paid', 'Closing Balances', 'Declaration',
    'Liability Breakup', 'Reconciliation', 'Data Quality & Checks', 'Source Files'
  ];
  for (const name of documented) {
    const sheet = workbook.sheets.find((entry) => entry.name === name);
    assert.ok(sheet, name);
    assert.equal(sheet.rows.some((row) => row.cells?.[0]?.v === 'SHEET NOTES'), true, name);
  }
  const liability = workbook.sheets.find((sheet) => sheet.name === 'Liability Breakup');
  assert.match(JSON.stringify(liability.rows), /original return period/);
  assert.match(JSON.stringify(liability.rows), /earlier-period amendments/);
});

test('buildGstr3bWorkbook adds FY subtotals for a 24-month cross-FY range', () => {
  const ret = normalizeGstr3bReturn(fixture(), { source: {} });
  const periods = [];
  for (let index = 0; index < 24; index += 1) {
    const month = (index % 12) + 1;
    const year = 2025 + Math.floor(index / 12);
    periods.push(String(month).padStart(2, '0') + year);
  }
  const workbook = buildGstr3bWorkbook({
    gstin: GSTIN,
    periods,
    returns: [ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });

  const summary = workbook.sheets.find((sheet) => sheet.name === 'Summary');
  const subtotals = summary.rows.filter((row) => row.style === 'subtotal');
  assert.equal(subtotals.length, 3);
  assert.deepEqual(subtotals.map((row) => row.cells[0]), [
    'FY 2024-25 TOTAL', 'FY 2025-26 TOTAL', 'FY 2026-27 TOTAL'
  ]);
  const total = summary.rows.find((row) => row.style === 'total');
  assert.equal(total.cells[0], 'GRAND TOTAL');
  assert.equal(
    buildGstr3bDownloadPath({ gstin: GSTIN, periods }),
    '27ABCDE1234F1Z5/2024-25_to_2026-27/GSTR3B/GSTR-3B_27ABCDE1234F1Z5_012025-122026.xlsx'
  );
});

test('buildGstr3bWorkbook reports duplicate and missing periods', () => {
  const ret = normalizeGstr3bReturn(fixture(), { source: {} });
  const workbook = buildGstr3bWorkbook({
    gstin: GSTIN,
    periods: ['042025', '052025'],
    returns: [ret, ret],
    generatedAt: new Date('2026-12-12T00:00:00Z')
  });
  const quality = workbook.sheets.find((sheet) => sheet.name === 'Data Quality & Checks');
  const text = JSON.stringify(quality.rows);
  assert.match(text, /DUPLICATE_PERIOD|More than one GSTR-3B JSON/);
  assert.match(text, /MISSING_PERIOD|No GSTR-3B JSON was available/);
  assert.equal(workbook.summary.available, 1);
});

test('readGstr3bFiles reads JSON and ZIP files and reports unusable files', async () => {
  const json = new TextEncoder().encode(JSON.stringify(fixture()));
  const zip = await writeZip([{
    name: 'GSTR3B_TEST_052025.json',
    data: JSON.stringify({ ...fixture(), ret_period: '052025' })
  }]);
  const result = await readGstr3bFiles([
    { name: 'return.json', bytes: json },
    { name: 'return.zip', bytes: zip },
    { name: 'broken.json', bytes: new TextEncoder().encode('not json') },
    { name: 'other.json', bytes: new TextEncoder().encode(JSON.stringify({ hello: 'world' })) }
  ]);
  assert.equal(result.ok, true);
  assert.equal(result.returns.length, 2);
  assert.equal(result.failures.length, 2);
  assert.equal(result.returns[1].meta.period, '052025');
});

test('GSTR-3B filenames and paths handle single, annual and cross-FY ranges', () => {
  assert.equal(
    buildGstr3bFilename({ gstin: GSTIN, periods: ['042025'] }),
    'GSTR3B_27ABCDE1234F1Z5_042025.xlsx'
  );
  assert.equal(
    buildGstr3bFilename({
      gstin: GSTIN,
      periods: ['042025', '052025', '062025', '072025', '082025', '092025', '102025', '112025', '122025', '012026', '022026', '032026']
    }),
    'GSTR-3B_FY2025-26_27ABCDE1234F1Z5.xlsx'
  );
  assert.equal(
    buildGstr3bDownloadPath({ gstin: GSTIN, periods: ['042025', '042026'] }),
    '27ABCDE1234F1Z5/2025-26_to_2026-27/GSTR3B/GSTR-3B_27ABCDE1234F1Z5_042025-042026.xlsx'
  );
  const tooMany = [];
  for (let index = 0; index < 25; index += 1) {
    const month = (index % 12) + 1;
    const year = 2025 + Math.floor(index / 12);
    tooMany.push(String(month).padStart(2, '0') + year);
  }
  assert.throws(
    () => buildGstr3bFilename({ gstin: GSTIN, periods: tooMany }),
    /GSTR-3B workbook is limited to 24 months/
  );
});

test('the public demo fixture builds the three-period workbook used on the site', () => {
  const payload = JSON.parse(
    readFileSync(new URL('../demo/sample-gstr3b.json', import.meta.url), 'utf8')
  );
  const returns = payload.returns.map((item) =>
    normalizeGstr3bReturn(item, { source: { jsonName: 'sample-gstr3b.json' } })
  );
  assert.equal(returns.length, 3);
  assert.deepEqual(returns.map((ret) => ret.meta.period), ['042025', '052025', '062025']);
  assert.deepEqual(returns.map((ret) => ret.meta.status), ['Filed', 'Filed', 'Filed']);

  const workbook = buildGstr3bWorkbook({
    gstin: returns[0].meta.gstin,
    periods: returns.map((ret) => ret.meta.period),
    returns,
    generatedAt: new Date('2026-12-13T00:00:00Z')
  });
  assert.equal(workbook.sheets.length, 14);
  assert.equal(workbook.summary.available, 3);
  assert.equal(workbook.summary.totals.outputTaxable, 3870000);
  assert.equal(workbook.summary.totals.outputTax, 716600);
  assert.equal(workbook.summary.totals.itcAvailable, 251500);
  assert.equal(workbook.summary.totals.cashPaid, 477850);
  assert.equal(workbook.summary.totals.totalPaid, 722850);
  assert.equal(workbook.summary.totals.nlsPaid, 0);
  assert.equal(workbook.summary.totals.lateFee, 200);
  assert.equal(workbook.summary.totals.warnings, 0);
  assert.equal(workbook.summary.issues, 1);
});
