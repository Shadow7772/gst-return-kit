/**
 * GSTR-3B parser, normalizer and workbook builder.
 *
 * GSTR-3B is a summary return. The JSON contains:
 *   sup_details, inter_sup, eco_dtls, inward_sup, itc_elg, intr_ltfee,
 *   taxpayble, tt_val, qn, liab_breakup
 *
 * This module is pure: no chrome.*, no DOM. The worker fetches the JSON and
 * lib/xlsx.js writes the workbook.
 */

import { fyFromPeriod, monthLabel, sanitizeFilename } from './portal.js';
import { normalizePeriods } from './gstr1.js';
import { extractJsonFromZip } from './zip.js';

export const GSTR3B_MAX_ISSUES = 400;

const HEADS = ['igst', 'cgst', 'sgst', 'cess'];
const HEAD_LABELS = { igst: 'IGST', cgst: 'CGST', sgst: 'SGST', cess: 'Cess' };
const SUPPLY_TABLES = [
  { key: 'osup_det', table: '3.1(a)', label: 'Outward taxable supplies (other than zero rated, nil rated and exempted)' },
  { key: 'osup_zero', table: '3.1(b)', label: 'Outward taxable supplies (zero rated)' },
  { key: 'osup_nil_exmp', table: '3.1(c)', label: 'Other outward supplies (nil rated, exempted)' },
  { key: 'isup_rev', table: '3.1(d)', label: 'Inward supplies liable to reverse charge' },
  { key: 'osup_nongst', table: '3.1(e)', label: 'Non-GST outward supplies' }
];
const KNOWN_ROOT_KEYS = new Set([
  'gstin', 'ret_period', 'sup_details', 'inter_sup', 'eco_dtls', 'inward_sup',
  'itc_elg', 'intr_ltfee', 'taxpayble', 'tt_val', 'qn', 'liab_breakup',
  'sysint_updated', 'isnil', 'arn', 'fil_dt', 'gstr3b', 'gstr3bSummary',
  'status', 'form_typ', 'version'
]);
const ITC_CODES = {
  IMPG: 'Import of goods',
  ISRC: 'Import of services',
  ISD: 'Input service distributor',
  IMPS: 'Inward supplies from SEZ units',
  OTH: 'All other ITC',
  RUL: 'As per rules 38, 42, 43 and 17(5)'
};

function asArray(value) {
  if (Array.isArray(value)) return value;
  if (value && typeof value === 'object') return [value];
  return [];
}

function text(value) {
  return String(value ?? '').trim();
}

function amount(value, fallback = 0) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (typeof value === 'string' && value.trim() !== '') {
    const number = Number(value.replace(/,/g, '').trim());
    if (Number.isFinite(number)) return number;
  }
  return fallback;
}

function round2(value) {
  return Math.round((Number(value) || 0) * 100) / 100;
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  const string = text(value);
  if (!string) return null;
  let match = string.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
  if (match) {
    const day = Number(match[1]);
    const month = Number(match[2]);
    const year = Number(match[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return new Date(Date.UTC(year, month - 1, day));
    }
  }
  match = string.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
  if (match) {
    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return new Date(Date.UTC(year, month - 1, day));
    }
  }
  return null;
}

function baseRow(meta) {
  return {
    month: monthLabel(meta.period),
    period: meta.period,
    fy: fyFromPeriod(meta.period),
    sourceName: meta.source?.jsonName || ''
  };
}

function pushIssue(collection, severity, code, message, details = {}) {
  if (!collection || collection.length >= GSTR3B_MAX_ISSUES) return;
  collection.push({
    severity: severity === 'error' ? 'Error' : severity === 'warn' ? 'Warning' : 'Info',
    code,
    issue: message,
    period: details.period || '',
    fy: details.fy || (details.period ? fyFromPeriod(details.period) : ''),
    scope: details.scope || '',
    reference: details.reference || '',
    expected: details.expected === undefined ? '' : details.expected,
    actual: details.actual === undefined ? '' : details.actual,
    difference: details.difference === undefined ? '' : details.difference
  });
}

function taxValues(object) {
  return {
    igst: round2(amount(object?.iamt ?? object?.igst)),
    cgst: round2(amount(object?.camt ?? object?.cgst)),
    sgst: round2(amount(object?.samt ?? object?.sgst)),
    cess: round2(amount(object?.csamt ?? object?.cess))
  };
}

function statusOf(taxpayble) {
  const status = taxpayble?.status;
  const number = Number(status);
  if (number === 2) return 'Filed';
  if (number === 1) return 'Draft';
  if (number === 0) return 'Not filed';
  return status === undefined || status === null || status === '' ? 'Unknown' : 'Status ' + text(status);
}

function paidOn(taxpayble) {
  const records = [
    ...asArray(taxpayble?.returnsDbCdredList?.tax_pay),
    ...asArray(taxpayble?.returnsDbCdredList?.net_tax_pay),
    ...asArray(taxpayble?.returnsDbCdredList?.tax_paid?.pd_by_cash),
    ...asArray(taxpayble?.returnsDbCdredList?.tax_paid?.pd_by_nls),
    ...asArray(taxpayble?.returnsDbCdredList?.tax_paid?.pd_by_itc)
  ];
  for (const record of records) {
    const date = parseDate(record?.trandate);
    if (date) return date;
  }
  return null;
}

function collectSupplies(supDetails, meta, result) {
  for (const definition of SUPPLY_TABLES) {
    const raw = supDetails?.[definition.key];
    if (!raw || typeof raw !== 'object') {
      result.supplyRows.push({
        ...baseRow(meta),
        table: definition.table,
        nature: definition.label,
        taxable: 0,
        igst: 0,
        cgst: 0,
        sgst: 0,
        cess: 0
      });
      continue;
    }
    const taxes = taxValues(raw);
    result.supplyRows.push({
      ...baseRow(meta),
      table: definition.table,
      nature: definition.label,
      taxable: round2(amount(raw.txval)),
      ...taxes
    });
  }
}

function collectInterState(interSup, meta, result) {
  const groups = [
    ['unreg_details', 'Unregistered persons'],
    ['comp_details', 'Composition dealers'],
    ['uin_details', 'UIN holders']
  ];
  for (const [key, label] of groups) {
    for (const raw of asArray(interSup?.[key])) {
      if (!raw || typeof raw !== 'object') continue;
      result.interStateRows.push({
        ...baseRow(meta),
        category: label,
        placeOfSupply: text(raw.pos),
        taxable: round2(amount(raw.txval)),
        ...taxValues(raw)
      });
    }
  }
}

function collectEco(ecoDetails, meta, result) {
  const groups = [
    ['eco_sup', 'ECO supplies'],
    ['eco_reg_sup', 'ECO registered supplies']
  ];
  for (const [key, label] of groups) {
    const raw = ecoDetails?.[key];
    if (!raw || typeof raw !== 'object') continue;
    result.ecoRows.push({
      ...baseRow(meta),
      section: label,
      taxable: round2(amount(raw.txval)),
      ...taxValues(raw)
    });
  }
}

function collectInward(inwardSup, meta, result) {
  for (const raw of asArray(inwardSup?.isup_details)) {
    if (!raw || typeof raw !== 'object') continue;
    result.inwardRows.push({
      ...baseRow(meta),
      type: text(raw.ty),
      interState: round2(amount(raw.inter)),
      intraState: round2(amount(raw.intra))
    });
  }
}

function collectItc(itcElg, meta, result) {
  const groups = [
    ['itc_avl', '4(A)', 'ITC Available'],
    ['itc_rev', '4(B)', 'ITC Reversed'],
    ['itc_inelg', '4(D)', 'ITC Ineligible']
  ];
  for (const [key, table, label] of groups) {
    for (const raw of asArray(itcElg?.[key])) {
      if (!raw || typeof raw !== 'object') continue;
      const code = text(raw.ty).toUpperCase();
      result.itcRows.push({
        ...baseRow(meta),
        table,
        section: label,
        code,
        description: itcDescription(table, code),
        ...taxValues(raw)
      });
    }
  }
  const net = itcElg?.itc_net;
  if (net && typeof net === 'object') {
    result.itcRows.push({
      ...baseRow(meta),
      table: '4(C)',
      section: 'Net ITC',
      code: 'NET',
      description: 'Net ITC available (4A less 4B)',
      ...taxValues(net)
    });
  }
}

function sumHeadRecords(records, head) {
  let total = 0;
  for (const record of asArray(records)) {
    const value = record?.[head];
    if (value && typeof value === 'object') total += amount(value.tot);
    else total += amount(value);
  }
  return round2(total);
}

const HEAD_JSON_KEYS = {
  igst: ['iamt', 'igst'],
  cgst: ['camt', 'cgst'],
  sgst: ['samt', 'sgst'],
  cess: ['csamt', 'cess']
};

function declaredHeadValue(section, head) {
  if (!section || typeof section !== 'object') return null;
  for (const key of HEAD_JSON_KEYS[head]) {
    if (key in section) return round2(amount(section[key]));
  }
  return null;
}

function itcDescription(table, code) {
  if (code === 'RUL') {
    if (table === '4(D)') return 'Ineligible ITC - section 17(5) and rules';
    return 'As per rules 38, 42, 43 and 17(5)';
  }
  if (code === 'OTH') {
    if (table === '4(B)') return 'Other reversals';
    if (table === '4(D)') return 'Ineligible ITC - other';
    return 'All other ITC';
  }
  return ITC_CODES[code] || code;
}

function collectTaxPay(taxpayble, intrLtfee, meta, result) {
  const ledger = taxpayble?.returnsDbCdredList || {};
  const payRecords = asArray(ledger.tax_pay);
  const netRecords = asArray(ledger.net_tax_pay);
  const cashRecords = asArray(ledger.tax_paid?.pd_by_cash);
  const nlsRecords = asArray(ledger.tax_paid?.pd_by_nls);
  const itcRecords = asArray(ledger.tax_paid?.pd_by_itc);

  for (const head of HEADS) {
    let ledgerTax = 0;
    let ledgerInterest = 0;
    let ledgerLateFee = 0;
    let ledgerOther = 0;
    let ledgerTotal = 0;
    let ledgerRecords = 0;
    let netPayable = 0;
    for (const record of payRecords) {
      const value = record?.[head];
      if (!value || typeof value !== 'object') continue;
      ledgerRecords += 1;
      ledgerTax += amount(value.tx);
      ledgerInterest += amount(value.intr);
      ledgerLateFee += amount(value.pen) + amount(value.fee);
      ledgerOther += amount(value.oth);
      ledgerTotal += amount(value.tot);
    }
    for (const record of netRecords) {
      netPayable += amount(record?.[head]?.tx);
    }

    const declaredInterest = declaredHeadValue(intrLtfee?.intr_details, head);
    const declaredLateFee = declaredHeadValue(intrLtfee?.ltfee_details, head);
    const interest = declaredInterest === null ? round2(ledgerInterest) : declaredInterest;
    const lateFee = declaredLateFee === null ? round2(ledgerLateFee) : declaredLateFee;
    const other = round2(ledgerOther);
    let tax;
    let debit;
    if (ledgerRecords) {
      debit = round2(ledgerTotal);
      tax = round2(debit - interest - lateFee - other);
    } else {
      tax = round2(ledgerTax || netPayable);
      debit = round2(tax + interest + lateFee + other);
    }

    const cash = sumHeadRecords(cashRecords, head);
    const nls = sumHeadRecords(nlsRecords, head);
    const itc = round2(itcRecords.reduce((total, record) => {
      if (!record || typeof record !== 'object') return total;
      // Field names are <liability-head>_<credit-head>_amt. For example,
      // cgst_igst_amt is IGST credit used against the CGST liability.
      if (head === 'igst') {
        return total + amount(record.igst_igst_amt) + amount(record.igst_cgst_amt) + amount(record.igst_sgst_amt);
      }
      if (head === 'cgst') return total + amount(record.cgst_cgst_amt) + amount(record.cgst_igst_amt);
      if (head === 'sgst') return total + amount(record.sgst_sgst_amt) + amount(record.sgst_igst_amt);
      return total + amount(record.cess_cess_amt);
    }, 0));
    const settled = round2(cash + itc + nls);
    const recordWithDate = [...payRecords, ...cashRecords, ...nlsRecords, ...itcRecords]
      .find((record) => parseDate(record?.trandate));
    const reference = text(
      [...cashRecords, ...nlsRecords].find((record) => text(record?.debit_id))?.debit_id ||
      payRecords.find((record) => text(record?.debit_id))?.debit_id ||
      itcRecords.find((record) => text(record?.debit_id))?.debit_id
    );
    result.taxRows.push({
      ...baseRow(meta),
      head: HEAD_LABELS[head],
      tax,
      interest,
      lateFee,
      other,
      totalDebit: debit,
      cash,
      itc,
      nls,
      settled,
      difference: round2(settled - debit),
      reference,
      paidOn: parseDate(recordWithDate?.trandate)
    });
  }
}

function collectClosing(taxpayble, meta, result) {
  const cash = taxpayble?.bal?.cash_bal || {};
  const itc = taxpayble?.bal?.itc_bal || {};
  result.closing = {
    ...baseRow(meta),
    cashIgst: amount(cash.igst_tot_bal ?? cash.igst?.tx),
    cashCgst: amount(cash.cgst_tot_bal ?? cash.cgst?.tx),
    cashSgst: amount(cash.sgst_tot_bal ?? cash.sgst?.tx),
    cashCess: amount(cash.cess_tot_bal ?? cash.cess?.tx),
    itcIgst: amount(itc.igst_bal),
    itcCgst: amount(itc.cgst_bal),
    itcSgst: amount(itc.sgst_bal),
    itcCess: amount(itc.cess_bal)
  };
}

function collectLiabilityBreakup(section, meta, result) {
  for (const raw of asArray(section)) {
    if (!raw || typeof raw !== 'object') continue;
    result.liabilityRows.push({
      ...baseRow(meta),
      liabilityPeriod: text(raw.ret_period),
      ...taxValues(raw.liability)
    });
  }
}

export function normalizeGstr3bReturn(payload, options = {}) {
  let root = payload;
  if (typeof root === 'string') {
    try {
      root = JSON.parse(root);
    } catch {
      return null;
    }
  }
  if (!root || typeof root !== 'object') return null;
  if (root.data && typeof root.data === 'object' &&
      (root.data.ret_period || root.data.gstin || root.data.sup_details)) {
    root = root.data;
  }

  const period = /^\d{6}$/.test(text(root.ret_period))
    ? text(root.ret_period)
    : text(options.period);
  const meta = {
    gstin: text(root.gstin).toUpperCase(),
    period,
    status: statusOf(root.taxpayble),
    paidOn: paidOn(root.taxpayble),
    source: options.source || {},
    sysintUpdated: text(root.sysint_updated)
  };

  const result = {
    meta,
    issues: [],
    supplyRows: [],
    interStateRows: [],
    ecoRows: [],
    inwardRows: [],
    itcRows: [],
    taxRows: [],
    closing: null,
    liabilityRows: [],
    declaration: {
      ...baseRow(meta),
      q1: text(root.qn?.q1),
      q2: text(root.qn?.q2),
      q3: text(root.qn?.q3),
      q4: text(root.qn?.q4),
      q5: text(root.qn?.q5),
      q6: text(root.qn?.q6),
      q7: text(root.qn?.q7)
    }
  };

  if (!meta.gstin) {
    pushIssue(result.issues, 'error', 'GSTIN_MISSING',
      'The GSTR-3B JSON does not contain a GSTIN.', { period });
  }
  if (!meta.period) {
    pushIssue(result.issues, 'error', 'PERIOD_MISSING',
      'The GSTR-3B JSON does not contain a return period.', { scope: 'GSTR-3B' });
  }
  if (meta.status === 'Unknown') {
    pushIssue(result.issues, 'info', 'STATUS_MISSING',
      'The JSON does not contain a filing status; it is shown as Unknown.',
      { period: meta.period, scope: 'Status' });
  }
  const unknownKeys = Object.keys(root).filter((key) => !KNOWN_ROOT_KEYS.has(key));
  if (unknownKeys.length) {
    pushIssue(result.issues, 'info', 'UNKNOWN_SECTION',
      'Unrecognised JSON fields were ignored: ' + unknownKeys.join(', '),
      { period: meta.period, scope: 'JSON', reference: unknownKeys.join(', ') });
  }
  const ledgerData = root.taxpayble?.returnsDbCdredList;
  if (!root.sup_details && !root.itc_elg && !ledgerData) {
    pushIssue(result.issues, 'warn', 'EMPTY_RETURN',
      'The GSTR-3B JSON contains no supply, ITC or payment data. It may be an incomplete download.',
      { period: meta.period, scope: 'GSTR-3B', expected: 'Return data', actual: 'Empty' });
  } else {
    if (!root.sup_details) {
      pushIssue(result.issues, 'warn', 'SUP_DETAILS_MISSING',
        'sup_details is missing; table 3.1 is shown as zero.',
        { period: meta.period, scope: '3.1', expected: 'sup_details', actual: 'Missing' });
    }
    if (!root.itc_elg) {
      pushIssue(result.issues, 'warn', 'ITC_MISSING',
        'itc_elg is missing; table 4 is shown as zero.',
        { period: meta.period, scope: 'ITC', expected: 'itc_elg', actual: 'Missing' });
    }
  }

  collectSupplies(root.sup_details, meta, result);
  collectInterState(root.inter_sup, meta, result);
  collectEco(root.eco_dtls, meta, result);
  collectInward(root.inward_sup, meta, result);
  collectItc(root.itc_elg, meta, result);
  collectTaxPay(root.taxpayble, root.intr_ltfee, meta, result);
  collectClosing(root.taxpayble, meta, result);
  collectLiabilityBreakup(root.liab_breakup || root.taxpayble?.liab_breakup, meta, result);

  const outputTax = result.supplyRows.reduce((total, row) =>
    total + row.igst + row.cgst + row.sgst + row.cess, 0);
  const itcAvailable = round2(result.itcRows
    .filter((row) => row.table === '4(A)')
    .reduce((total, row) => total + row.igst + row.cgst + row.sgst + row.cess, 0));
  const itcReversed = round2(result.itcRows
    .filter((row) => row.table === '4(B)')
    .reduce((total, row) => total + row.igst + row.cgst + row.sgst + row.cess, 0));
  const itcNetRow = result.itcRows.find((row) => row.table === '4(C)');
  const itcNet = itcNetRow ? round2(itcNetRow.igst + itcNetRow.cgst + itcNetRow.sgst + itcNetRow.cess) : 0;
  const taxPaid = result.taxRows.reduce((total, row) => total + row.settled, 0);
  const taxDebit = result.taxRows.reduce((total, row) => total + row.totalDebit, 0);

  if (Math.abs(round2(itcAvailable - itcReversed - itcNet)) > 1) {
    pushIssue(result.issues, 'warn', 'ITC_NET_MISMATCH',
      'ITC 4(C) does not equal 4(A) less 4(B).', {
        period: meta.period, scope: 'ITC',
        expected: round2(itcAvailable - itcReversed), actual: itcNet,
        difference: round2(itcNet - (itcAvailable - itcReversed))
      });
  }
  if (Math.abs(round2(taxPaid - taxDebit)) > 1) {
    pushIssue(result.issues, 'warn', 'TAX_PAID_MISMATCH',
      'Tax settled does not equal the ledger debit total.', {
        period: meta.period, scope: 'Tax Paid',
        expected: taxDebit, actual: taxPaid, difference: round2(taxPaid - taxDebit)
      });
  }
  for (const row of result.taxRows) {
    if (Math.abs(row.difference) > 1) {
      pushIssue(result.issues, 'warn', 'HEAD_PAYMENT_MISMATCH',
        row.head + ' settled does not match its ledger debit.', {
          period: meta.period, scope: 'Tax Paid - ' + row.head,
          expected: row.totalDebit, actual: row.settled, difference: row.difference
        });
    }
  }
  const ttCash = amount(root.tt_val?.tt_csh_pd);
  const ttItc = amount(root.tt_val?.tt_itc_pd);
  const ttNls = amount(root.tt_val?.tt_pay);
  const ttTotal = round2(ttCash + ttItc + ttNls);
  if ((ttCash || ttItc || ttNls) && Math.abs(round2(ttTotal - taxPaid)) > 1) {
    pushIssue(result.issues, 'warn', 'TT_VAL_MISMATCH',
      'TT_VAL paid totals do not match the ledger settlement totals.', {
        period: meta.period, scope: 'TT_VAL',
        expected: ttTotal, actual: taxPaid, difference: round2(taxPaid - ttTotal)
      });
  }
  if (result.supplyRows.every((row) => row.taxable === 0)) {
    pushIssue(result.issues, 'info', 'NIL_RETURN',
      'All outward supply taxable values are zero.', { period: meta.period, scope: '3.1' });
  }
  for (const row of [...result.supplyRows, ...result.itcRows, ...result.taxRows]) {
    const values = [row.taxable, row.igst, row.cgst, row.sgst, row.cess, row.tax, row.totalDebit]
      .filter((value) => typeof value === 'number');
    if (values.some((value) => value < 0)) {
      pushIssue(result.issues, 'info', 'NEGATIVE_VALUE',
        'The return contains negative values; they are kept as filed.', {
          period: meta.period, scope: row.table || row.head || ''
        });
    }
  }

  result.totals = {
    outputTaxable: round2(result.supplyRows.find((row) => row.table === '3.1(a)')?.taxable || 0),
    outputTax: round2(outputTax),
    itcAvailable,
    itcReversed,
    itcNet,
    taxDebit: round2(taxDebit),
    taxPaid: round2(taxPaid),
    cashPaid: round2(result.taxRows.reduce((total, row) => total + row.cash, 0)),
    itcPaid: round2(result.taxRows.reduce((total, row) => total + row.itc, 0)),
    nlsPaid: round2(result.taxRows.reduce((total, row) => total + row.nls, 0)),
    interest: round2(result.taxRows.reduce((total, row) => total + row.interest, 0)),
    lateFee: round2(result.taxRows.reduce((total, row) => total + row.lateFee, 0)),
    ttCash: round2(ttCash),
    ttItc: round2(ttItc),
    ttNls: round2(ttNls),
    ttTotal: round2(ttTotal)
  };
  return result;
}

export async function readGstr3bFiles(files, options = {}) {
  const list = Array.isArray(files) ? files : [];
  const returns = [];
  const failures = [];
  let cancelled = false;
  for (let index = 0; index < list.length; index += 1) {
    if (options.shouldStop && options.shouldStop()) {
      cancelled = true;
      break;
    }
    const file = list[index];
    const name = text(file?.name) || ('file ' + (index + 1));
    if (options.onProgress) options.onProgress({ index: index + 1, total: list.length, name });
    try {
      let bytes;
      if (file && file.bytes instanceof Uint8Array) bytes = file.bytes;
      else if (file && file.bytes instanceof ArrayBuffer) bytes = new Uint8Array(file.bytes);
      else if (file && typeof file.arrayBuffer === 'function') bytes = new Uint8Array(await file.arrayBuffer());
      else if (file && typeof file.text === 'function') bytes = new TextEncoder().encode(await file.text());
      else throw new Error('The file could not be read.');

      const isZip = (bytes.length > 3 && bytes[0] === 0x50 && bytes[1] === 0x4b) || /\.zip$/i.test(name);
      let payload;
      let source;
      if (isZip) {
        const extracted = await extractJsonFromZip(bytes);
        if (!extracted.ok) throw new Error(extracted.error || 'The ZIP has no readable JSON.');
        payload = JSON.parse(extracted.text);
        source = { zipName: name, jsonName: extracted.name, size: bytes.length };
      } else {
        let content = new TextDecoder().decode(bytes);
        if (content.charCodeAt(0) === 0xfeff) content = content.slice(1);
        payload = JSON.parse(content);
        source = { jsonName: name, size: bytes.length };
      }
      const root = payload && payload.data && typeof payload.data === 'object' ? payload.data : payload;
      if (!root || (!root.sup_details && !root.itc_elg && !root.taxpayble && !root.ret_period)) {
        throw new Error('This is not a GSTR-3B JSON file.');
      }
      const ret = normalizeGstr3bReturn(payload, { source });
      if (!ret) throw new Error('The file does not contain a GSTR-3B JSON object.');
      returns.push(ret);
    } catch (error) {
      failures.push({ name, error: error && error.message ? error.message : 'The file could not be read.' });
    }
  }
  return { ok: returns.length > 0, returns, failures, cancelled };
}

function stats(rows) {
  const result = { count: rows.length, taxable: 0, igst: 0, cgst: 0, sgst: 0, cess: 0, value: 0, taxes: 0 };
  for (const row of rows) {
    result.taxable = round2(result.taxable + amount(row.taxable));
    result.igst = round2(result.igst + amount(row.igst));
    result.cgst = round2(result.cgst + amount(row.cgst));
    result.sgst = round2(result.sgst + amount(row.sgst));
    result.cess = round2(result.cess + amount(row.cess));
  }
  result.taxes = round2(result.igst + result.cgst + result.sgst + result.cess);
  return result;
}

function sumField(rows, key) {
  return round2(rows.reduce((total, row) => total + amount(row[key]), 0));
}

function periodSortValue(period) {
  const value = text(period);
  if (!/^\d{6}$/.test(value)) return 0;
  return Number(value.slice(2)) * 100 + Number(value.slice(0, 2));
}

function sortRows(rows, dateField, numberField) {
  return rows.slice().sort((left, right) => {
    const leftPeriod = periodSortValue(left.period);
    const rightPeriod = periodSortValue(right.period);
    if (leftPeriod !== rightPeriod) return leftPeriod - rightPeriod;
    const leftDate = left[dateField] instanceof Date ? left[dateField].getTime() : 0;
    const rightDate = right[dateField] instanceof Date ? right[dateField].getTime() : 0;
    if (leftDate !== rightDate) return leftDate - rightDate;
    return text(left[numberField]).localeCompare(text(right[numberField]), undefined, { numeric: true });
  });
}

function column(key, header, width, type, total = true) {
  return { key, header, width, type, total };
}

function detailRows(rows, columns) {
  return rows.map((row) => ({
    cells: columns.map((definition) => row[definition.key] ?? ''),
    style: 'body'
  }));
}

function totalRow(columns, totals, rows = []) {
  return {
    style: 'total',
    cells: columns.map((definition, index) => {
      if (index === 0) return 'TOTAL';
      if (definition.total === false) return '';
      if (definition.type === 'money' || definition.type === 'int' || definition.type === 'rate') {
        if (totals && totals[definition.key] !== undefined) return totals[definition.key];
        return sumField(rows, definition.key);
      }
      return '';
    })
  };
}

function makeDetailSheet({ name, title, subtitle, columns, rows, totals = null }) {
  if (!rows.length) return null;
  const sheetRows = detailRows(rows, columns);
  if (totals) sheetRows.push(totalRow(columns, totals, rows));
  return {
    name,
    title,
    subtitle,
    titleSize: 'detail',
    columns,
    rows: sheetRows,
    freeze: true,
    autoFilter: true,
    landscape: true
  };
}

function subtitleFor(gstin, periodItems, description) {
  const first = periodItems[0];
  const last = periodItems[periodItems.length - 1];
  const fys = [...new Set(periodItems.map((item) => item.fy))];
  const range = first.period === last.period ? first.label : first.label + ' – ' + last.label;
  return 'GSTIN ' + (gstin || '—') + '  |  ' + range + '  |  ' +
    periodItems.length + ' period' + (periodItems.length === 1 ? '' : 's') +
    '  |  FY ' + fys.join(' / ') + '  |  ' + description;
}

function summaryTitle(periodItems) {
  if (periodItems.length === 1) return 'GSTR-3B - PERIOD SUMMARY';
  const fys = [...new Set(periodItems.map((item) => item.fy))];
  if (fys.length === 1 && periodItems.length === 12) return 'GSTR-3B - ANNUAL SUMMARY';
  return 'GSTR-3B - RANGE SUMMARY';
}

function issueKey(issue) {
  return [issue.severity, issue.period, issue.scope, issue.reference, issue.code, issue.issue].join('|');
}

function addIssue(target, issue) {
  if (!issue || target.length >= GSTR3B_MAX_ISSUES) return;
  const key = issueKey(issue);
  if (target.some((item) => issueKey(item) === key)) return;
  target.push(issue);
}

const SHEET_NOTES = {
  Summary: [
    'One row per selected GSTR-3B period, in period order. Amounts are as filed in the return.',
    'ITC Utilised is the credit actually set off. Total Paid = Cash Paid + ITC Utilised + NLS Paid.',
    'Closing Cash and Closing ITC are point-in-time balances from taxpayble.bal; they are not added across months.',
    'Warnings counts Error and Warning items only. Info items are listed on Data Quality & Checks.'
  ],
  'Outward Supplies': [
    'Table 3.1(a)-(e) for every period. Nil sub-heads are kept so the return is complete.',
    '3.1(d) is inward supplies liable to reverse charge. 3.1(e) is non-GST outward supplies.',
    'Taxable Value is as filed for each sub-head; tax can be zero on zero-rated, nil/exempt and non-GST supplies.'
  ],
  'Inter-State Supplies': [
    'Table 3.2: inter-state supplies to unregistered persons, composition dealers and UIN holders.',
    'POS is the place-of-supply code from the JSON.',
    'The sheet appears only when the JSON contains at least one 3.2 row.'
  ],
  'E-Commerce': [
    'ECO supplies and ECO registered supplies from eco_dtls, as reported in the return.',
    'Nil ECO sections are retained when the JSON includes them.',
    'The sheet appears only when the JSON contains eco_dtls.'
  ],
  'Inward Supplies': [
    'inward_sup.isup_details: GST and non-GST inward supplies, split into inter-state and intra-state values.',
    'These are summary values reported in the return, not an invoice-level inward register.',
    'The sheet appears only when the JSON contains inward_sup.'
  ],
  ITC: [
    'Table 4: 4(A) ITC available, 4(B) ITC reversed, 4(C) net ITC and 4(D) ineligible ITC.',
    'Code descriptions follow the portal categories. RUL means rules 38, 42, 43 and 17(5); OTH is other/all other.',
    'Section subtotals appear after each block. 4(C) is already 4(A) less 4(B), so do not add 4(C) back in.'
  ],
  'Tax Paid': [
    'Per head: tax, declared interest and late fee, total ledger debit, and how it was settled.',
    'Tax = Total Debit less declared interest, late fee and other charges, so the components add up to the debit.',
    'Paid by ITC includes cross-utilisation. Paid by NLS is set-off of a negative liability carried forward.',
    'Difference = Total Settled less Total Debit. A negative liability raises no debit in that month.'
  ],
  'Closing Balances': [
    'Closing cash and ITC balances by head from taxpayble.bal at the end of each return period.',
    'These are point-in-time balances. Do not sum them across months; use the Summary for monthly movement.'
  ],
  Declaration: [
    'qn.q1-q7 exactly as filed. Y/N values are not decoded; the JSON carries no question text.',
    'One row per period. Blank cells mean the JSON did not contain qn.'
  ],
  'Liability Breakup': [
    'Splits the liability declared in this return by the original return period it belongs to.',
    'Liability Period is the period the liability relates to. Period is the return in which it is declared.',
    'Rows where Liability Period differs from Period are earlier-period amendments or adjustments included here.',
    'The total reconciles to 3.1 output tax for the filing period; this is checked on Reconciliation.'
  ],
  Reconciliation: [
    'Internal GSTR-3B checks only: output tax vs ledger tax, ITC 4(A)-4(B) vs 4(C), debit vs settled, TT_VAL, liability breakup and closing balances.',
    'OK = within tolerance. Review = investigate. Tolerances allow the portal rupee rounding.',
    'Matching 3.1 with GSTR-1 or 4(C) with GSTR-2B needs those returns and is outside this workbook.'
  ],
  'Data Quality & Checks': [
    'Errors, warnings and information items found while reading the JSON or building the workbook.',
    'Error = data is missing or contradictory. Warning = review. Info = noted but does not change totals.',
    'A period with no JSON is listed here as a Warning.'
  ],
  'Source Files': [
    'Each selected period, whether a return was available, and the JSON file actually used.',
    'Portal Status is taxpayble.status (2 = Filed). System Updated is the portal sysint_updated flag.'
  ]
};

function withSheetNotes(sheet, lines) {
  if (!sheet || !Array.isArray(lines) || !lines.length) return sheet;
  const span = Math.max(1, Array.isArray(sheet.columns) ? sheet.columns.length : 1);
  const rows = sheet.rows.slice();
  rows.push({ cells: [], height: 8 });
  rows.push({
    style: 'section',
    cells: [{ v: 'SHEET NOTES', span, s: 'section' }]
  });
  for (const line of lines) {
    rows.push({
      style: 'note',
      height: line.length > 140 ? 30 : 15,
      cells: [{ v: line, span, s: 'note' }]
    });
  }
  return { ...sheet, rows };
}

function normalize3bPeriods(periods) {
  try {
    return normalizePeriods(periods);
  } catch {
    throw new Error('A GSTR-3B workbook is limited to 24 months.');
  }
}

export function buildGstr3bWorkbook(options = {}) {
  const periodItems = normalize3bPeriods(options.periods);
  if (!periodItems.length) throw new Error('Choose at least one GSTR-3B period.');
  const gstin = text(options.gstin).toUpperCase() || 'GSTIN';
  const returns = Array.isArray(options.returns) ? options.returns.filter(Boolean) : [];
  const generatedAt = options.generatedAt instanceof Date ? options.generatedAt : new Date();
  const application = text(options.application) || 'GSTR-3B';

  const issues = [];
  for (const issue of Array.isArray(options.fileIssues) ? options.fileIssues : []) {
    addIssue(issues, {
      severity: issue.severity || 'Warning',
      code: issue.code || 'FILE_ISSUE',
      issue: issue.issue || 'A source file could not be used.',
      period: issue.period || '',
      fy: issue.fy || '',
      scope: issue.scope || 'File',
      reference: issue.reference || '',
      expected: issue.expected === undefined ? '' : issue.expected,
      actual: issue.actual === undefined ? '' : issue.actual,
      difference: issue.difference === undefined ? '' : issue.difference
    });
  }

  const byPeriod = new Map();
  for (const ret of returns) {
    const period = text(ret.meta?.period);
    if (!period) continue;
    if (byPeriod.has(period)) {
      addIssue(issues, {
        severity: 'Error', code: 'DUPLICATE_PERIOD',
        issue: 'More than one GSTR-3B JSON was supplied for this period; the first was used.',
        period, fy: fyFromPeriod(period), scope: 'Period', reference: period,
        expected: 'One return per period', actual: 'Duplicate', difference: ''
      });
      continue;
    }
    byPeriod.set(period, ret);
    if (ret.meta?.gstin && ret.meta.gstin !== gstin) {
      addIssue(issues, {
        severity: 'Error', code: 'GSTIN_MISMATCH',
        issue: 'A GSTR-3B return belongs to a different GSTIN.',
        period, fy: fyFromPeriod(period), scope: 'GSTIN', reference: ret.meta.gstin,
        expected: gstin, actual: ret.meta.gstin, difference: ''
      });
    }
    for (const issue of ret.issues || []) addIssue(issues, issue);
  }
  for (const item of periodItems) {
    if (!byPeriod.has(item.period)) {
      addIssue(issues, {
        severity: 'Warning', code: 'MISSING_PERIOD',
        issue: 'No GSTR-3B JSON was available for this period.',
        period: item.period, fy: item.fy, scope: 'Period', reference: item.label,
        expected: 'Return data', actual: 'Not available', difference: ''
      });
    }
  }

  const ordered = periodItems.map((item) => byPeriod.get(item.period)).filter(Boolean);
  const summaryRows = periodItems.map((item) => {
    const ret = byPeriod.get(item.period);
    const totals = ret?.totals || {};
    const periodIssues = issues.filter((issue) => issue.period === item.period);
    return {
      month: item.label,
      period: item.period,
      fy: item.fy,
      status: ret?.meta?.status || 'Not available',
      paidOn: ret?.meta?.paidOn || '',
      outputTaxable: totals.outputTaxable || 0,
      outputIgst: ret ? sumField(ret.supplyRows, 'igst') : 0,
      outputCgst: ret ? sumField(ret.supplyRows, 'cgst') : 0,
      outputSgst: ret ? sumField(ret.supplyRows, 'sgst') : 0,
      outputCess: ret ? sumField(ret.supplyRows, 'cess') : 0,
      outputTax: totals.outputTax || 0,
      itcAvailable: totals.itcAvailable || 0,
      itcReversed: totals.itcReversed || 0,
      itcNet: totals.itcNet || 0,
      itcPaid: totals.itcPaid || 0,
      cashPaid: totals.cashPaid || 0,
      nlsPaid: totals.nlsPaid || 0,
      interest: totals.interest || 0,
      lateFee: totals.lateFee || 0,
      totalPaid: totals.taxPaid || 0,
      closingCash: ret?.closing ? round2(ret.closing.cashIgst + ret.closing.cashCgst + ret.closing.cashSgst + ret.closing.cashCess) : 0,
      closingItc: ret?.closing ? round2(ret.closing.itcIgst + ret.closing.itcCgst + ret.closing.itcSgst + ret.closing.itcCess) : 0,
      warnings: periodIssues.filter((issue) => issue.severity !== 'Info').length
    };
  });

  const summaryFields = [
    'outputTaxable', 'outputIgst', 'outputCgst', 'outputSgst', 'outputCess', 'outputTax',
    'itcAvailable', 'itcReversed', 'itcNet', 'itcPaid', 'cashPaid', 'nlsPaid',
    'interest', 'lateFee', 'totalPaid'
  ];
  const grand = {};
  for (const field of summaryFields) {
    grand[field] = round2(summaryRows.reduce((total, row) => total + amount(row[field]), 0));
  }
  grand.warnings = issues.filter((issue) => issue.severity !== 'Info').length;

  const summaryColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('status', 'Status', 10, 'text', false),
    column('paidOn', 'Paid On', 12, 'date', false),
    column('outputTaxable', 'Outward Taxable', 15, 'money'),
    column('outputIgst', 'Output IGST', 12, 'money'),
    column('outputCgst', 'Output CGST', 12, 'money'),
    column('outputSgst', 'Output SGST', 12, 'money'),
    column('outputCess', 'Output Cess', 10, 'money'),
    column('outputTax', 'Total Output Tax', 14, 'money'),
    column('itcAvailable', 'ITC Available', 13, 'money'),
    column('itcReversed', 'ITC Reversed', 13, 'money'),
    column('itcNet', 'Net ITC', 12, 'money'),
    column('itcPaid', 'ITC Utilised', 12, 'money'),
    column('cashPaid', 'Cash Paid', 12, 'money'),
    column('nlsPaid', 'NLS Paid', 11, 'money'),
    column('interest', 'Interest', 10, 'money'),
    column('lateFee', 'Late Fee', 10, 'money'),
    column('totalPaid', 'Total Paid', 13, 'money'),
    column('closingCash', 'Closing Cash', 12, 'money'),
    column('closingItc', 'Closing ITC', 12, 'money'),
    column('warnings', 'Warnings', 9, 'int')
  ];

  const summaryCells = (row) => [
    row.month, row.period, row.fy,
    { v: row.status, tone: row.status === 'Filed' ? 'success' : 'muted' },
    row.paidOn || '', row.outputTaxable, row.outputIgst, row.outputCgst, row.outputSgst,
    row.outputCess, row.outputTax, row.itcAvailable, row.itcReversed, row.itcNet,
    row.itcPaid, row.cashPaid, row.nlsPaid, row.interest, row.lateFee,
    row.totalPaid, row.closingCash, row.closingItc, row.warnings
  ];
  const fys = [...new Set(summaryRows.map((row) => row.fy))];
  const multipleFys = fys.length > 1;
  const summaryBody = [];
  for (const fy of fys) {
    const group = summaryRows.filter((row) => row.fy === fy);
    for (const row of group) {
      summaryBody.push({
        style: row.status === 'Filed' ? 'body' : 'muted',
        cells: summaryCells(row)
      });
    }
    if (multipleFys) {
      const subtotal = {};
      for (const field of summaryFields) {
        subtotal[field] = round2(group.reduce((total, row) => total + amount(row[field]), 0));
      }
      summaryBody.push({
        style: 'subtotal',
        cells: [
          'FY ' + fy + ' TOTAL', '', '', '', '',
          subtotal.outputTaxable, subtotal.outputIgst, subtotal.outputCgst,
          subtotal.outputSgst, subtotal.outputCess, subtotal.outputTax,
          subtotal.itcAvailable, subtotal.itcReversed, subtotal.itcNet,
          subtotal.itcPaid, subtotal.cashPaid, subtotal.nlsPaid,
          subtotal.interest, subtotal.lateFee, subtotal.totalPaid,
          '', '',
          group.reduce((total, row) => total + amount(row.warnings), 0)
        ]
      });
    }
  }
  const summaryTotal = {
    style: 'total',
    cells: [
      summaryRows.length === 1 ? 'TOTAL' : 'GRAND TOTAL',
      '', '', '', '', grand.outputTaxable, grand.outputIgst, grand.outputCgst,
      grand.outputSgst, grand.outputCess, grand.outputTax, grand.itcAvailable,
      grand.itcReversed, grand.itcNet, grand.itcPaid, grand.cashPaid, grand.nlsPaid,
      grand.interest, grand.lateFee, grand.totalPaid, '', '',
      grand.warnings
    ]
  };
  const summarySheet = {
    name: 'Summary',
    title: summaryTitle(periodItems),
    subtitle: subtitleFor(gstin, periodItems,
      'Source: ' + ordered.length + ' of ' + periodItems.length + ' GSTR-3B returns'),
    columns: summaryColumns,
    rows: [...summaryBody, summaryTotal],
    freeze: true,
    autoFilter: false,
    landscape: true
  };
  const sheets = [summarySheet];

  const supplyColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('table', 'Table', 9, 'text', false),
    column('nature', 'Nature of Supply', 52, 'text', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money')
  ];
  sheets.push(makeDetailSheet({
    name: 'Outward Supplies',
    title: 'TABLE 3.1 - OUTWARD SUPPLIES',
    subtitle: subtitleFor(gstin, periodItems, 'All five 3.1 sub-heads for each period'),
    columns: supplyColumns,
    rows: sortRows(ordered.flatMap((ret) => ret.supplyRows), 'period', 'table'),
    totals: stats(ordered.flatMap((ret) => ret.supplyRows))
  }));

  const interRows = ordered.flatMap((ret) => ret.interStateRows);
  if (interRows.length) {
    const interColumns = [
      column('month', 'Month', 12, 'text', false),
      column('period', 'Period', 9, 'text', false),
      column('fy', 'FY', 9, 'text', false),
      column('category', 'Category', 20, 'text', false),
      column('placeOfSupply', 'POS', 8, 'text', false),
      column('taxable', 'Taxable Value', 15, 'money'),
      column('igst', 'IGST', 11, 'money'),
      column('cgst', 'CGST', 11, 'money'),
      column('sgst', 'SGST', 11, 'money'),
      column('cess', 'Cess', 9, 'money')
    ];
    sheets.push(makeDetailSheet({
      name: 'Inter-State Supplies',
      title: 'TABLE 3.2 - INTER-STATE SUPPLIES',
      subtitle: subtitleFor(gstin, periodItems, 'Unregistered, composition and UIN details'),
      columns: interColumns,
      rows: sortRows(interRows, 'period', 'placeOfSupply'),
      totals: stats(interRows)
    }));
  }

  const ecoRows = ordered.flatMap((ret) => ret.ecoRows);
  if (ecoRows.length) {
    const ecoColumns = [
      column('month', 'Month', 12, 'text', false),
      column('period', 'Period', 9, 'text', false),
      column('fy', 'FY', 9, 'text', false),
      column('section', 'Section', 24, 'text', false),
      column('taxable', 'Taxable Value', 15, 'money'),
      column('igst', 'IGST', 11, 'money'),
      column('cgst', 'CGST', 11, 'money'),
      column('sgst', 'SGST', 11, 'money'),
      column('cess', 'Cess', 9, 'money')
    ];
    sheets.push(makeDetailSheet({
      name: 'E-Commerce',
      title: 'ECOMMERCE SUPPLIES',
      subtitle: subtitleFor(gstin, periodItems, 'ECO supplies and ECO registered supplies'),
      columns: ecoColumns,
      rows: ecoRows,
      totals: stats(ecoRows)
    }));
  }

  const inwardRows = ordered.flatMap((ret) => ret.inwardRows);
  if (inwardRows.length) {
    const inwardColumns = [
      column('month', 'Month', 12, 'text', false),
      column('period', 'Period', 9, 'text', false),
      column('fy', 'FY', 9, 'text', false),
      column('type', 'Type', 12, 'text', false),
      column('interState', 'Inter-State', 15, 'money'),
      column('intraState', 'Intra-State', 15, 'money')
    ];
    sheets.push(makeDetailSheet({
      name: 'Inward Supplies',
      title: 'INWARD SUPPLIES',
      subtitle: subtitleFor(gstin, periodItems, 'GST and non-GST inward supplies'),
      columns: inwardColumns,
      rows: sortRows(inwardRows, 'period', 'type'),
      totals: { interState: sumField(inwardRows, 'interState'), intraState: sumField(inwardRows, 'intraState') }
    }));
  }

  const itcRows = ordered.flatMap((ret) => ret.itcRows);
  const itcColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('table', 'Table', 8, 'text', false),
    column('section', 'Section', 16, 'text', false),
    column('code', 'Code', 8, 'text', false),
    column('description', 'Description', 40, 'text', false),
    column('igst', 'IGST', 12, 'money'),
    column('cgst', 'CGST', 12, 'money'),
    column('sgst', 'SGST', 12, 'money'),
    column('cess', 'Cess', 10, 'money')
  ];
  const itcSheetRows = [];
  const itcTableLabels = {
    '4(A)': 'ITC Available',
    '4(B)': 'ITC Reversed',
    '4(C)': 'Net ITC',
    '4(D)': 'ITC Ineligible'
  };
  const itcCodeOrder = { IMPG: 0, ISRC: 1, ISD: 2, IMPS: 3, OTH: 4, RUL: 0, NET: 0 };
  for (const table of ['4(A)', '4(B)', '4(C)', '4(D)']) {
    const block = itcRows.filter((row) => row.table === table).sort((left, right) => {
      const periodDiff = periodSortValue(left.period) - periodSortValue(right.period);
      if (periodDiff) return periodDiff;
      return (itcCodeOrder[left.code] ?? 9) - (itcCodeOrder[right.code] ?? 9);
    });
    if (!block.length) continue;
    itcSheetRows.push(...detailRows(block, itcColumns));
    const subtotal = stats(block);
    itcSheetRows.push({
      style: 'subtotal',
      cells: [
        table + ' TOTAL', '', '', table, itcTableLabels[table], '', '',
        subtotal.igst, subtotal.cgst, subtotal.sgst, subtotal.cess
      ]
    });
  }
  sheets.push({
    name: 'ITC',
    title: 'TABLE 4 - INPUT TAX CREDIT',
    subtitle: subtitleFor(gstin, periodItems,
      '4(A) available, 4(B) reversed, 4(C) net and 4(D) ineligible, with section-wise totals'),
    titleSize: 'detail',
    columns: itcColumns,
    rows: itcSheetRows,
    freeze: true,
    autoFilter: true,
    landscape: true
  });

  const taxRows = ordered.flatMap((ret) => ret.taxRows);
  const taxColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('head', 'Head', 8, 'text', false),
    column('tax', 'Tax', 12, 'money'),
    column('interest', 'Interest', 11, 'money'),
    column('lateFee', 'Late Fee', 11, 'money'),
    column('other', 'Other / Penalty', 12, 'money'),
    column('totalDebit', 'Total Debit', 13, 'money'),
    column('cash', 'Paid by Cash', 12, 'money'),
    column('itc', 'Paid by ITC', 12, 'money'),
    column('nls', 'Paid by NLS', 11, 'money'),
    column('settled', 'Total Settled', 13, 'money'),
    column('difference', 'Difference', 11, 'money'),
    column('reference', 'Debit / Challan', 18, 'text', false),
    column('paidOn', 'Paid On', 12, 'date', false)
  ];
  sheets.push(makeDetailSheet({
    name: 'Tax Paid',
    title: 'TAX PAYABLE AND PAID',
    subtitle: subtitleFor(gstin, periodItems,
      'Head-wise debit vs cash/ITC/NLS settlement; tax excludes declared interest and late fee'),
    columns: taxColumns,
    rows: taxRows,
    totals: {
      tax: sumField(taxRows, 'tax'),
      interest: sumField(taxRows, 'interest'),
      lateFee: sumField(taxRows, 'lateFee'),
      other: sumField(taxRows, 'other'),
      totalDebit: sumField(taxRows, 'totalDebit'),
      cash: sumField(taxRows, 'cash'),
      itc: sumField(taxRows, 'itc'),
      nls: sumField(taxRows, 'nls'),
      settled: sumField(taxRows, 'settled'),
      difference: sumField(taxRows, 'difference')
    }
  }));

  const closingRows = ordered.filter((ret) => ret.closing).map((ret) => ret.closing);
  const closingColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('cashIgst', 'Cash IGST', 11, 'money'),
    column('cashCgst', 'Cash CGST', 11, 'money'),
    column('cashSgst', 'Cash SGST', 11, 'money'),
    column('cashCess', 'Cash Cess', 10, 'money'),
    column('itcIgst', 'ITC IGST', 11, 'money'),
    column('itcCgst', 'ITC CGST', 11, 'money'),
    column('itcSgst', 'ITC SGST', 11, 'money'),
    column('itcCess', 'ITC Cess', 10, 'money')
  ];
  sheets.push(makeDetailSheet({
    name: 'Closing Balances',
    title: 'CLOSING CASH AND ITC BALANCES',
    subtitle: subtitleFor(gstin, periodItems,
      'Point-in-time closing balances from taxpayble.bal; do not add across months'),
    columns: closingColumns,
    rows: closingRows
  }));

  const declarationRows = ordered.map((ret) => ret.declaration);
  const declarationColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('q1', 'Q1', 6, 'center', false),
    column('q2', 'Q2', 6, 'center', false),
    column('q3', 'Q3', 6, 'center', false),
    column('q4', 'Q4', 6, 'center', false),
    column('q5', 'Q5', 6, 'center', false),
    column('q6', 'Q6', 6, 'center', false),
    column('q7', 'Q7', 6, 'center', false)
  ];
  sheets.push({
    name: 'Declaration',
    title: 'RETURN DECLARATION FLAGS (qn)',
    subtitle: subtitleFor(gstin, periodItems, 'Declaration flags reproduced exactly as filed'),
    titleSize: 'detail',
    columns: declarationColumns,
    rows: detailRows(declarationRows, declarationColumns),
    freeze: true,
    autoFilter: true,
    landscape: true
  });

  const liabilityRows = ordered.flatMap((ret) => ret.liabilityRows);
  if (liabilityRows.length) {
    const liabilityColumns = [
      column('month', 'Month', 12, 'text', false),
      column('period', 'Period', 9, 'text', false),
      column('fy', 'FY', 9, 'text', false),
      column('liabilityPeriod', 'Liability Period', 12, 'text', false),
      column('igst', 'IGST', 12, 'money'),
      column('cgst', 'CGST', 12, 'money'),
      column('sgst', 'SGST', 12, 'money'),
      column('cess', 'Cess', 10, 'money')
    ];
    sheets.push(makeDetailSheet({
      name: 'Liability Breakup',
      title: 'LIABILITY BREAKUP',
      subtitle: subtitleFor(gstin, periodItems,
        'Liability declared in this return split by original return period; earlier-period rows are amendments'),
      columns: liabilityColumns,
      rows: liabilityRows,
      totals: stats(liabilityRows)
    }));
  }

  const reconciliationRows = [];
  const pushCheck = (period, label, expected, actual, tolerance = 1) => {
    const difference = round2(actual - expected);
    reconciliationRows.push({
      cells: [
        period,
        label,
        { v: round2(expected), s: 'money' },
        { v: round2(actual), s: 'money' },
        { v: difference, s: 'money' },
        Math.abs(difference) <= tolerance
          ? { v: 'OK', tone: 'success' } : { v: 'Review', tone: 'warn' }
      ]
    });
  };

  for (const ret of ordered) {
    const outputTax = ret.totals?.outputTax || 0;
    const taxDebit = ret.totals?.taxDebit || 0;
    const taxPaid = ret.totals?.taxPaid || 0;
    const ledgerTax = round2(ret.taxRows.reduce((total, row) => total + amount(row.tax), 0));
    const positiveOutputTax = round2(HEADS.reduce((total, head) => {
      const headLabel = HEAD_LABELS[head].toLowerCase();
      const sum = ret.supplyRows.reduce((headTotal, row) =>
        headTotal + amount(row[headLabel]), 0);
      return total + Math.max(0, sum);
    }, 0));
    const itcCheck = round2((ret.totals?.itcAvailable || 0) - (ret.totals?.itcReversed || 0));
    const itcNet = ret.totals?.itcNet || 0;
    const ttCash = amount(ret.totals?.ttCash);
    const ttItc = amount(ret.totals?.ttItc);
    const ttNls = amount(ret.totals?.ttNls);

    pushCheck(ret.meta.period, '3.1 output tax vs ledger tax (credits excluded)',
      positiveOutputTax, ledgerTax, 5);
    if (Math.abs(positiveOutputTax - ledgerTax) > 5) {
      addIssue(issues, {
        severity: 'Warning', code: 'OUTPUT_TAX_MISMATCH',
        issue: 'Table 3.1 output tax does not match the tax debited in the payment ledger.',
        period: ret.meta.period, fy: fyFromPeriod(ret.meta.period), scope: 'Reconciliation',
        reference: '3.1 vs ledger tax', expected: positiveOutputTax, actual: ledgerTax,
        difference: round2(ledgerTax - positiveOutputTax)
      });
    }
    pushCheck(ret.meta.period, 'ITC 4(A) less 4(B) vs 4(C)', itcCheck, itcNet, 1);
    pushCheck(ret.meta.period, 'Ledger debit vs total settled', taxDebit, taxPaid, 1);
    if (ttCash || ttItc || ttNls) {
      pushCheck(ret.meta.period, 'TT_VAL paid vs ledger settled',
        round2(ttCash + ttItc + ttNls), taxPaid, 1);
    }
    const liabilityTotal = round2(ret.liabilityRows
      .reduce((total, row) => total + row.igst + row.cgst + row.sgst + row.cess, 0));
    if (ret.liabilityRows.length) {
      pushCheck(ret.meta.period, 'Liability breakup vs 3.1 output tax',
        liabilityTotal, outputTax, 2);
      if (Math.abs(liabilityTotal - outputTax) > 2) {
        addIssue(issues, {
          severity: 'Warning', code: 'LIABILITY_BREAKUP_MISMATCH',
          issue: 'The liability breakup total does not match table 3.1 output tax.',
          period: ret.meta.period, fy: fyFromPeriod(ret.meta.period), scope: 'Reconciliation',
          reference: 'liab_breakup vs 3.1', expected: outputTax, actual: liabilityTotal,
          difference: round2(liabilityTotal - outputTax)
        });
      }
    }
    if (ret.closing) {
      const closingValues = [
        ret.closing.cashIgst, ret.closing.cashCgst, ret.closing.cashSgst, ret.closing.cashCess,
        ret.closing.itcIgst, ret.closing.itcCgst, ret.closing.itcSgst, ret.closing.itcCess
      ].map((value) => amount(value));
      const lowest = Math.min(...closingValues);
      if (lowest < -0.01) {
        pushCheck(ret.meta.period, 'Closing balances are non-negative', 0, lowest, 0);
        addIssue(issues, {
          severity: 'Warning', code: 'NEGATIVE_CLOSING_BALANCE',
          issue: 'A closing cash or ITC balance is negative.',
          period: ret.meta.period, fy: fyFromPeriod(ret.meta.period), scope: 'Closing Balances',
          reference: 'taxpayble.bal', expected: 0, actual: lowest, difference: lowest
        });
      }
    }
  }
  if (!reconciliationRows.length) {
    reconciliationRows.push({
      cells: ['', 'No GSTR-3B return was available to reconcile.', '', '', '', ''],
      style: 'body'
    });
  }
  const reconciliationColumns = [
    column('period', 'Period', 10, 'text', false),
    column('check', 'Check', 30, 'text', false),
    column('expected', 'Expected', 15, 'money'),
    column('actual', 'Actual', 15, 'money'),
    column('difference', 'Difference', 15, 'money'),
    column('status', 'Status', 12, 'text', false)
  ];
  sheets.push({
    name: 'Reconciliation',
    title: 'INTERNAL GSTR-3B RECONCILIATION',
    subtitle: subtitleFor(gstin, periodItems,
      'Internal checks; tolerances allow portal rupee rounding, not GSTR-1/GSTR-2B matching'),
    titleSize: 'detail',
    columns: reconciliationColumns,
    rows: reconciliationRows,
    freeze: true,
    autoFilter: true,
    landscape: true
  });

  const qualityColumns = [
    column('severity', 'Severity', 10, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('scope', 'Scope', 14, 'text', false),
    column('reference', 'Reference', 20, 'text', false),
    column('issue', 'Issue', 52, 'text', false),
    column('expected', 'Expected', 15, 'text', false),
    column('actual', 'Actual', 15, 'text', false),
    column('difference', 'Difference', 12, 'text', false)
  ];
  const severityOrder = { Error: 0, Warning: 1, Info: 2 };
  const qualityRows = issues.slice().sort((left, right) =>
    (severityOrder[left.severity] ?? 3) - (severityOrder[right.severity] ?? 3));
  const qualitySheetRows = qualityRows.map((issue) => ({
    cells: [
      { v: issue.severity, tone: issue.severity === 'Error' ? 'error' : issue.severity === 'Warning' ? 'warn' : 'muted' },
      issue.period, issue.fy, issue.scope, issue.reference, issue.issue,
      issue.expected, issue.actual, issue.difference
    ],
    style: 'body'
  }));
  if (!qualitySheetRows.length) {
    qualitySheetRows.push({
      cells: [{ v: 'Info', tone: 'muted' }, '', '', 'Workbook', '',
        'No data-quality or reconciliation issues were found.', '', '', ''],
      style: 'body'
    });
  }
  sheets.push({
    name: 'Data Quality & Checks',
    title: 'Data quality and reconciliation checks',
    subtitle: subtitleFor(gstin, periodItems, 'Errors, warnings and information items'),
    titleSize: 'detail',
    columns: qualityColumns,
    rows: qualitySheetRows,
    freeze: true,
    autoFilter: true,
    landscape: true
  });

  const sourceColumns = [
    column('period', 'Period', 10, 'text', false),
    column('month', 'Month', 12, 'text', false),
    column('fy', 'FY', 8, 'text', false),
    column('status', 'Portal Status', 12, 'text', false),
    column('jsonFile', 'JSON File', 50, 'text', false),
    column('gstin', 'GSTIN', 18, 'text', false),
    column('sysintUpdated', 'System Updated', 16, 'text', false)
  ];
  const sourceRows = periodItems.map((item) => {
    const ret = byPeriod.get(item.period);
    return {
      cells: [
        item.period, item.label, item.fy,
        ret?.meta?.status || '',
        ret?.meta?.source?.jsonName || ret?.meta?.source?.zipName || '',
        ret?.meta?.gstin || '',
        ret?.meta?.sysintUpdated || ''
      ],
      style: 'body'
    };
  });
  sheets.push({
    name: 'Source Files',
    title: 'Source GSTR-3B files',
    subtitle: subtitleFor(gstin, periodItems, 'Each selected period and the JSON used'),
    titleSize: 'detail',
    columns: sourceColumns,
    rows: sourceRows,
    freeze: true,
    autoFilter: true,
    landscape: true
  });

  const noteRows = [
    'METHODOLOGY',
    '',
    '1. GSTR-3B is a summary return; there is no invoice-level data.',
    '2. Table 3.1(a)-(e) comes from sup_details; 3.2 from inter_sup; ECO from eco_dtls.',
    '3. Table 4 comes from itc_elg: 4(A) available, 4(B) reversed, 4(C) net, 4(D) ineligible.',
    '4. Interest and late fee are the amounts declared in intr_ltfee. Tax in Tax Paid is the total ledger debit less those declared amounts, so Tax + Interest + Late Fee + Other = Total Debit. The portal rounds each debit to the rupee, so paise differences can appear.',
    '5. Paid by ITC includes cross-utilisation: IGST, CGST and SGST credit used against each liability head. Paid by NLS is the negative-liability (carry-forward) set-off.',
    '6. Total Paid is cash + ITC + NLS and therefore includes interest and late fee.',
    '7. A negative liability is kept as filed; it raises no debit in that month and is carried forward through the NLS column. Status 2 is shown as Filed.',
    '8. Closing balances come from taxpayble.bal. Paid On is the ledger debit date, not the filing acknowledgement date. Declaration flags come from qn, as filed.',
    '9. Liability Breakup uses the optional liab_breakup array, which lists earlier-period liabilities included in the current return.',
    '10. Reconciliation is internal to GSTR-3B. Reconciling 3.1 with GSTR-1 or 4(C) with GSTR-2B requires those returns and is outside this workbook.',
    '11. A period with no JSON is shown as Not available and listed in Data Quality & Checks.',
    '12. Each table sheet ends with a SHEET NOTES block explaining its columns and caveats.',
    '13. This workbook was generated locally by GST Return Kit. No data was uploaded.',
    '',
    'Generated: ' + generatedAt.toISOString().slice(0, 19).replace('T', ' ') + ' UTC',
    'Application: ' + application,
    'GSTIN: ' + gstin
  ];
  sheets.push({
    name: 'Notes',
    title: 'Notes and methodology',
    subtitle: 'How this GSTR-3B workbook was built',
    titleSize: 'detail',
    columns: [{ key: 'note', header: '', width: 140, type: 'text' }],
    rows: noteRows.map((note) => ({
      cells: [note],
      style: note === 'METHODOLOGY' ? 'section' : 'note',
      height: note.length > 120 ? 30 : 15
    })),
    header: false,
    freeze: false,
    autoFilter: false,
    landscape: false
  });

  return {
    meta: {
      title: 'GSTR-3B ' + periodItems[0].period + '-' + periodItems[periodItems.length - 1].period,
      subject: 'GSTR-3B data for ' + gstin,
      creator: application,
      company: '',
      application,
      created: generatedAt
    },
    sheets: sheets
      .filter(Boolean)
      .map((sheet) => withSheetNotes(sheet, SHEET_NOTES[sheet.name])),
    summary: {
      gstin,
      periodItems,
      available: ordered.length,
      issues: issues.length,
      totals: grand
    }
  };
}

export function buildGstr3bFilename({ gstin, periods }) {
  const list = normalize3bPeriods(periods);
  if (!list.length) throw new Error('Choose at least one GSTR-3B period.');
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  if (list.length === 1) return 'GSTR3B_' + safeGstin + '_' + list[0].period + '.xlsx';
  const fys = [...new Set(list.map((item) => item.fy))];
  if (fys.length === 1 && list.length === 12) {
    return 'GSTR-3B_FY' + sanitizeFilename(fys[0], 'FY') + '_' + safeGstin + '.xlsx';
  }
  return 'GSTR-3B_' + safeGstin + '_' + list[0].period + '-' +
    list[list.length - 1].period + '.xlsx';
}

export function buildGstr3bDownloadPath({ gstin, periods }) {
  const list = normalize3bPeriods(periods);
  if (!list.length) throw new Error('Choose at least one GSTR-3B period.');
  const fys = [...new Set(list.map((item) => item.fy))];
  const folderFy = fys.length === 1 ? fys[0] : fys[0] + '_to_' + fys[fys.length - 1];
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  return safeGstin + '/' + sanitizeFilename(folderFy, 'FY') + '/GSTR3B/' +
    buildGstr3bFilename({ gstin, periods: list });
}
