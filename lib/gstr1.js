/**
 * GSTR-1 offline JSON parser, normalizer, merger and workbook builder.
 *
 * This module is pure: no chrome.*, no DOM, no portal access. The service
 * worker fetches the portal offline ZIP, extracts the JSON, and hands the
 * parsed object to normalizeGstr1Return(). The popup never sees raw GST data.
 *
 * Covered sections:
 *   b2b, b2ba, b2cl, b2cla, b2cs, b2csa, cdnr, cdnra, cdnur, cdnura,
 *   exp, expa, at, ata, txp, txpd, hsn, doc_issue, nil,
 *   ecom, ecoma, impg, impgsez
 *
 * Unknown top-level sections are flattened into Other Data instead of being
 * silently dropped. Every invoice/note is kept at both document and item level.
 */

import { fyFromPeriod, monthLabel, sanitizeFilename } from './portal.js';
import { extractJsonFromZip } from './zip.js';

export const GSTR1_MAX_MONTHS = 24;
export const GSTR1_MAX_ISSUES = 500;

const META_KEYS = new Set([
  'gstin', 'fp', 'filing_typ', 'fil_dt', 'gt', 'cur_gt', 'hash', 'chksum', 'version'
]);

const SECTION_KEYS = new Set([
  'b2b', 'b2ba', 'b2cl', 'b2cla', 'b2cs', 'b2csa', 'cdnr', 'cdnra',
  'cdnur', 'cdnura', 'exp', 'expa', 'at', 'ata', 'txp', 'txpd',
  'hsn', 'doc_issue', 'nil', 'ecom', 'ecoma', 'impg', 'impgsez'
]);

const DOC_TYPES = {
  1: 'Invoices for outward supply',
  2: 'Invoices for inward supply from unregistered person',
  3: 'Revised Invoice',
  4: 'Debit Note',
  5: 'Credit Note',
  6: 'Receipt Voucher',
  7: 'Payment Voucher',
  8: 'Refund Voucher',
  9: 'Delivery Challan',
  10: 'Bill of Supply',
  11: 'Receipt Voucher (e-commerce)',
  12: 'Self Invoice',
  13: 'Payment Voucher (e-commerce)'
};

const INVOICE_TYPES = {
  R: 'Regular',
  SEZ: 'SEZ',
  DE: 'Deemed Export',
  EWP: 'E-way bill',
  EXP: 'Export'
};

const MONTH_NAMES = {
  jan: 1, january: 1, feb: 2, february: 2, mar: 3, march: 3,
  apr: 4, april: 4, may: 5, jun: 6, june: 6, jul: 7, july: 7,
  aug: 8, august: 8, sep: 9, sept: 9, september: 9, oct: 10, october: 10,
  nov: 11, november: 11, dec: 12, december: 12
};

function asArray(value) {
  if (Array.isArray(value)) return value;
  if (value && typeof value === 'object') return [value];
  return [];
}

function text(value) {
  return String(value ?? '').trim();
}

function hasNumber(value) {
  if (typeof value === 'number') return Number.isFinite(value);
  if (typeof value === 'string' && value.trim() !== '') {
    return Number.isFinite(Number(value.replace(/,/g, '').trim()));
  }
  return false;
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

export function parseGstr1Date(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  const string = text(value);
  if (!string) return null;

  let match = string.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (match) {
    const day = Number(match[1]);
    const month = Number(match[2]);
    const year = Number(match[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return new Date(Date.UTC(year, month - 1, day));
    }
  }

  match = string.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})$/);
  if (match) {
    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return new Date(Date.UTC(year, month - 1, day));
    }
  }

  match = string.match(/^(\d{1,2})[\s\-]([A-Za-z]{3,})[\s\-](\d{4})$/);
  if (match) {
    const day = Number(match[1]);
    const month = MONTH_NAMES[match[2].toLowerCase()];
    const year = Number(match[3]);
    if (month && day >= 1 && day <= 31) {
      return new Date(Date.UTC(year, month - 1, day));
    }
  }
  return null;
}

function invoiceType(value) {
  const code = text(value).toUpperCase();
  return INVOICE_TYPES[code] || code || '';
}

function documentType(code) {
  return DOC_TYPES[Number(code)] || ('Document type ' + text(code));
}

function flagsText(object) {
  const parts = [];
  if (object && object.cflag !== undefined && object.cflag !== '') parts.push('cflag=' + text(object.cflag));
  if (object && object.flag !== undefined && object.flag !== '') parts.push('flag=' + text(object.flag));
  if (object && object.updby !== undefined && object.updby !== '') parts.push('updby=' + text(object.updby));
  if (object && object.diff_percent !== undefined && object.diff_percent !== '') {
    parts.push('diff=' + text(object.diff_percent));
  }
  return parts.join('; ');
}

function uniqueRate(items) {
  const values = items
    .map((item) => item.rate)
    .filter((value) => typeof value === 'number' && Number.isFinite(value));
  const unique = [...new Set(values.map((value) => round2(value)))];
  if (!unique.length) return '';
  if (unique.length === 1) return unique[0];
  return 'Mixed';
}

function firstValue(...values) {
  for (const value of values) {
    if (value !== undefined && value !== null && text(value) !== '') return value;
  }
  return '';
}

function baseRow(meta) {
  return {
    month: monthLabel(meta.period),
    period: meta.period,
    fy: fyFromPeriod(meta.period),
    filedOn: meta.filedOn || ''
  };
}

function pushIssue(collection, severity, code, message, details = {}) {
  if (!collection || collection.length >= GSTR1_MAX_ISSUES) return;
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

function collectItems(rawItems, context, issues) {
  const items = asArray(rawItems);
  const rows = [];
  let taxable = 0;
  let igst = 0;
  let cgst = 0;
  let sgst = 0;
  let cess = 0;

  items.forEach((raw, index) => {
    if (!raw || typeof raw !== 'object') return;
    const detail = raw.itm_det && typeof raw.itm_det === 'object' ? raw.itm_det : raw;
    const rate = hasNumber(detail.rt) ? amount(detail.rt) : '';
    const itemTaxable = round2(amount(detail.txval));
    const itemIgst = round2(amount(detail.iamt));
    const itemCgst = round2(amount(detail.camt));
    const itemSgst = round2(amount(detail.samt));
    const itemCess = round2(amount(detail.csamt));
    const itemValue = round2(itemTaxable + itemIgst + itemCgst + itemSgst + itemCess);

    taxable = round2(taxable + itemTaxable);
    igst = round2(igst + itemIgst);
    cgst = round2(cgst + itemCgst);
    sgst = round2(sgst + itemSgst);
    cess = round2(cess + itemCess);

    rows.push({
      ...context.base,
      section: context.section,
      documentDate: context.documentDate || '',
      partyGstin: context.partyGstin || '',
      documentNo: context.documentNo || '',
      itemSr: firstValue(raw.num, raw.item_num, raw.sl_no, index + 1),
      rate,
      taxable: itemTaxable,
      igst: itemIgst,
      cgst: itemCgst,
      sgst: itemSgst,
      cess: itemCess,
      value: itemValue
    });
  });

  if (!items.length && context.allowEmpty) {
    pushIssue(issues, 'warn', 'NO_ITEMS',
      'The document has no line items; the document-level row is still included.',
      {
        period: context.base.period,
        scope: context.section,
        reference: context.documentNo || context.partyGstin || ''
      });
  }

  return {
    rows,
    count: items.length,
    taxable,
    igst,
    cgst,
    sgst,
    cess,
    taxes: round2(igst + cgst + sgst + cess),
    value: round2(taxable + igst + cgst + sgst + cess),
    rate: uniqueRate(rows)
  };
}

function invoiceFields(invoice, group, groupKey) {
  return {
    customerGstin: text(group.ctin),
    invoiceNo: text(firstValue(invoice.inum, invoice.invoice_no, invoice.doc_num)),
    invoiceDate: parseGstr1Date(firstValue(invoice.idt, invoice.invoice_date, invoice.doc_date)),
    invoiceType: invoiceType(invoice.inv_typ),
    placeOfSupply: text(firstValue(invoice.pos, group.pos)),
    reverseCharge: text(invoice.rchrg),
    originalInvoiceNo: text(firstValue(invoice.oinum, invoice.original_invoice_no)),
    originalInvoiceDate: parseGstr1Date(firstValue(invoice.oidt, invoice.original_invoice_date)),
    flags: flagsText(invoice),
    groupKey
  };
}

function collectB2b(section, amended, meta, result) {
  const label = amended ? 'B2BA' : 'B2B';
  const invoiceRows = amended ? result.b2baInvoices : result.b2bInvoices;
  const itemRows = amended ? result.b2baItems : result.b2bItems;

  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const invoices = asArray(group.inv).length ? asArray(group.inv) : (group.inum ? [group] : []);
    for (const invoice of invoices) {
      if (!invoice || typeof invoice !== 'object') continue;
      const fields = invoiceFields(invoice, group, 'b2b');
      const items = collectItems(invoice.itms, {
        base: baseRow(meta),
        section: label,
        documentDate: fields.invoiceDate,
        partyGstin: fields.customerGstin,
        documentNo: fields.invoiceNo,
        allowEmpty: true
      }, result.issues);
      const shownValue = hasNumber(invoice.val) ? round2(amount(invoice.val)) : items.value;
      const taxable = items.count
        ? items.taxable
        : Math.max(0, round2(shownValue - items.taxes));
      const row = {
        ...baseRow(meta),
        ...fields,
        section: label,
        rate: items.rate,
        taxable,
        igst: items.igst,
        cgst: items.cgst,
        sgst: items.sgst,
        cess: items.cess,
        value: shownValue,
        items: items.count
      };
      invoiceRows.push(row);
      itemRows.push(...items.rows);

      if (items.count && hasNumber(invoice.val) &&
          Math.abs(round2(items.value - shownValue)) > 1) {
        pushIssue(result.issues, 'warn', 'INVOICE_VALUE_MISMATCH',
          'Invoice value does not match the sum of its line items.',
          {
            period: meta.period,
            scope: label,
            reference: (fields.customerGstin || '') + ' / ' + (fields.invoiceNo || ''),
            expected: items.value,
            actual: shownValue,
            difference: round2(shownValue - items.value)
          });
      }
      if (!fields.invoiceNo) {
        pushIssue(result.issues, 'warn', 'INVOICE_NO_MISSING',
          'An invoice has no invoice number.', {
            period: meta.period, scope: label, reference: fields.customerGstin
          });
      }
      if (!fields.invoiceDate) {
        pushIssue(result.issues, 'warn', 'INVOICE_DATE_MISSING',
          'An invoice has no valid invoice date.', {
            period: meta.period, scope: label, reference: fields.invoiceNo
          });
      }
      if (amended && !fields.originalInvoiceNo) {
        pushIssue(result.issues, 'warn', 'ORIGINAL_INVOICE_MISSING',
          'An amended B2B invoice has no original invoice number.', {
            period: meta.period, scope: label, reference: fields.invoiceNo
          });
      }
      if (row.taxable < 0 || row.igst < 0 || row.cgst < 0 || row.sgst < 0 || row.cess < 0) {
        pushIssue(result.issues, 'info', 'NEGATIVE_VALUE',
          'A B2B invoice contains negative values. It is kept exactly as filed.', {
            period: meta.period, scope: label, reference: fields.invoiceNo
          });
      }
    }
  }
}

function collectB2cl(section, amended, meta, result) {
  const label = amended ? 'B2CLA' : 'B2CL';
  const invoiceRows = amended ? result.b2claInvoices : result.b2clInvoices;
  const itemRows = amended ? result.b2claItems : result.b2clItems;

  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const invoices = asArray(group.inv).length ? asArray(group.inv) : (group.inum ? [group] : []);
    for (const invoice of invoices) {
      if (!invoice || typeof invoice !== 'object') continue;
      const fields = invoiceFields(invoice, group, 'b2cl');
      const items = collectItems(invoice.itms, {
        base: baseRow(meta),
        section: label,
        documentDate: fields.invoiceDate,
        partyGstin: '',
        documentNo: fields.invoiceNo,
        allowEmpty: true
      }, result.issues);
      const shownValue = hasNumber(invoice.val) ? round2(amount(invoice.val)) : items.value;
      const taxable = items.count ? items.taxable : Math.max(0, round2(shownValue - items.taxes));
      invoiceRows.push({
        ...baseRow(meta),
        ...fields,
        customerGstin: '',
        section: label,
        rate: items.rate,
        taxable,
        igst: items.igst,
        cgst: items.cgst,
        sgst: items.sgst,
        cess: items.cess,
        value: shownValue,
        items: items.count
      });
      itemRows.push(...items.rows);
      if (!fields.invoiceNo) {
        pushIssue(result.issues, 'warn', 'INVOICE_NO_MISSING',
          'A B2CL invoice has no invoice number.', {
            period: meta.period, scope: label, reference: fields.placeOfSupply
          });
      }
    }
  }
}

function collectB2cs(section, amended, meta, result) {
  const label = amended ? 'B2CSA' : 'B2CS';
  const rows = amended ? result.b2csaRows : result.b2csRows;
  for (const raw of asArray(section)) {
    if (!raw || typeof raw !== 'object') continue;
    const taxable = round2(amount(raw.txval));
    const igst = round2(amount(raw.iamt));
    const cgst = round2(amount(raw.camt));
    const sgst = round2(amount(raw.samt));
    const cess = round2(amount(raw.csamt));
    rows.push({
      ...baseRow(meta),
      section: label,
      supplyType: text(raw.sply_ty),
      placeOfSupply: text(raw.pos),
      type: text(raw.typ),
      rate: hasNumber(raw.rt) ? amount(raw.rt) : '',
      taxable,
      igst,
      cgst,
      sgst,
      cess,
      value: round2(taxable + igst + cgst + sgst + cess),
      originalPeriod: text(raw.omon),
      flags: flagsText(raw)
    });
  }
}

function collectCdnr(section, amended, meta, result) {
  const label = amended ? 'CDNRA' : 'CDNR';
  const noteRows = amended ? result.cdnraNotes : result.cdnrNotes;
  const itemRows = amended ? result.cdnraItems : result.cdnrItems;

  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const notes = asArray(group.nt).length ? asArray(group.nt) : (group.nt_num ? [group] : []);
    for (const note of notes) {
      if (!note || typeof note !== 'object') continue;
      const noteDate = parseGstr1Date(note.nt_dt);
      const noteNo = text(firstValue(note.nt_num, note.note_no));
      const noteType = text(note.ntty).toUpperCase() === 'D' ? 'Debit Note' : 'Credit Note';
      const items = collectItems(note.itms, {
        base: baseRow(meta),
        section: label,
        documentDate: noteDate,
        partyGstin: text(group.ctin),
        documentNo: noteNo,
        allowEmpty: true
      }, result.issues);
      const shownValue = hasNumber(note.val) ? round2(amount(note.val)) : items.value;
      const taxable = items.count ? items.taxable : Math.max(0, round2(shownValue - items.taxes));
      noteRows.push({
        ...baseRow(meta),
        section: label,
        customerGstin: text(group.ctin),
        noteNo,
        noteDate,
        noteType,
        sign: noteType === 'Credit Note' ? -1 : 1,
        placeOfSupply: text(note.pos),
        reverseCharge: text(note.rchrg),
        invoiceType: invoiceType(note.inv_typ),
        rate: items.rate,
        taxable,
        igst: items.igst,
        cgst: items.cgst,
        sgst: items.sgst,
        cess: items.cess,
        value: shownValue,
        originalInvoiceNo: text(firstValue(note.oinum, note.original_invoice_no)),
        originalInvoiceDate: parseGstr1Date(firstValue(note.oidt, note.original_invoice_date)),
        originalNoteNo: text(firstValue(note.ont_num, note.original_note_no)),
        originalNoteDate: parseGstr1Date(firstValue(note.ont_dt, note.original_note_date)),
        items: items.count,
        flags: flagsText(note)
      });
      itemRows.push(...items.rows);
      if (!noteNo) {
        pushIssue(result.issues, 'warn', 'NOTE_NO_MISSING',
          'A credit/debit note has no note number.', {
            period: meta.period, scope: label, reference: text(group.ctin)
          });
      }
    }
  }
}

function collectCdnur(section, amended, meta, result) {
  const label = amended ? 'CDNURA' : 'CDNUR';
  const noteRows = amended ? result.cdnuraNotes : result.cdnurNotes;
  const itemRows = amended ? result.cdnuraItems : result.cdnurItems;

  for (const raw of asArray(section)) {
    if (!raw || typeof raw !== 'object') continue;
    const notes = asArray(raw.nt).length ? asArray(raw.nt) : [raw];
    for (const note of notes) {
      if (!note || typeof note !== 'object') continue;
      const noteDate = parseGstr1Date(note.nt_dt);
      const noteNo = text(firstValue(note.nt_num, note.note_no));
      const noteType = text(note.ntty).toUpperCase() === 'D' ? 'Debit Note' : 'Credit Note';
      const items = collectItems(note.itms, {
        base: baseRow(meta),
        section: label,
        documentDate: noteDate,
        partyGstin: '',
        documentNo: noteNo,
        allowEmpty: true
      }, result.issues);
      const shownValue = hasNumber(note.val) ? round2(amount(note.val)) : items.value;
      const taxable = items.count ? items.taxable : Math.max(0, round2(shownValue - items.taxes));
      noteRows.push({
        ...baseRow(meta),
        section: label,
        customerGstin: '',
        noteNo,
        noteDate,
        noteType,
        sign: noteType === 'Credit Note' ? -1 : 1,
        supplyType: text(firstValue(note.typ, raw.typ)),
        placeOfSupply: text(firstValue(note.pos, raw.pos)),
        reverseCharge: text(note.rchrg),
        rate: items.rate,
        taxable,
        igst: items.igst,
        cgst: items.cgst,
        sgst: items.sgst,
        cess: items.cess,
        value: shownValue,
        originalNoteNo: text(firstValue(note.ont_num, note.original_note_no)),
        originalNoteDate: parseGstr1Date(firstValue(note.ont_dt, note.original_note_date)),
        items: items.count,
        flags: flagsText(note)
      });
      itemRows.push(...items.rows);
    }
  }
}

function collectExp(section, amended, meta, result) {
  const label = amended ? 'EXPA' : 'EXP';
  const invoiceRows = amended ? result.expaInvoices : result.expInvoices;
  const itemRows = amended ? result.expaItems : result.expItems;

  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const invoices = asArray(group.inv).length ? asArray(group.inv) : (group.inum ? [group] : []);
    for (const invoice of invoices) {
      if (!invoice || typeof invoice !== 'object') continue;
      const fields = invoiceFields(invoice, group, 'exp');
      const items = collectItems(invoice.itms, {
        base: baseRow(meta),
        section: label,
        documentDate: fields.invoiceDate,
        partyGstin: '',
        documentNo: fields.invoiceNo,
        allowEmpty: true
      }, result.issues);
      const shownValue = hasNumber(invoice.val) ? round2(amount(invoice.val)) : items.value;
      const taxable = items.count ? items.taxable : Math.max(0, round2(shownValue - items.taxes));
      const row = {
        ...baseRow(meta),
        ...fields,
        customerGstin: '',
        section: label,
        exportType: text(firstValue(group.exp_typ, invoice.exp_typ)),
        portCode: text(firstValue(invoice.sbpcode, invoice.port_code)),
        shippingBillNo: text(firstValue(invoice.sbnum, invoice.shipping_bill_no)),
        shippingBillDate: parseGstr1Date(firstValue(invoice.sbdt, invoice.shipping_bill_date)),
        rate: items.rate,
        taxable,
        igst: items.igst,
        cgst: items.cgst,
        sgst: items.sgst,
        cess: items.cess,
        value: shownValue,
        items: items.count
      };
      invoiceRows.push(row);
      itemRows.push(...items.rows);
      if (!row.shippingBillNo && row.exportType !== 'WOPAY') {
        pushIssue(result.issues, 'warn', 'SHIPPING_BILL_MISSING',
          'An export invoice has no shipping bill number.', {
            period: meta.period, scope: label, reference: row.invoiceNo
          });
      }
    }
  }
}

function collectAt(section, amended, meta, result) {
  const label = amended ? 'ATA' : 'AT';
  const rows = amended ? result.ataRows : result.atRows;

  for (const raw of asArray(section)) {
    if (!raw || typeof raw !== 'object') continue;
    const items = asArray(raw.itms);
    const list = items.length ? items : [raw];
    for (const item of list) {
      const detail = item && item.itm_det && typeof item.itm_det === 'object' ? item.itm_det : item;
      const advance = round2(amount(detail.ad_amt));
      const igst = round2(amount(detail.iamt));
      const cgst = round2(amount(detail.camt));
      const sgst = round2(amount(detail.samt));
      const cess = round2(amount(detail.csamt));
      rows.push({
        ...baseRow(meta),
        section: label,
        placeOfSupply: text(raw.pos),
        supplyType: text(raw.sply_ty),
        rate: hasNumber(detail.rt) ? amount(detail.rt) : '',
        advance,
        igst,
        cgst,
        sgst,
        cess,
        value: round2(advance + igst + cgst + sgst + cess),
        originalPeriod: text(raw.omon),
        flags: flagsText(raw)
      });
    }
  }
}

function collectTxp(section, amended, meta, result) {
  const label = amended ? 'TXPD' : 'TXP';
  const rows = amended ? result.txpdRows : result.txpRows;
  for (const raw of asArray(section)) {
    if (!raw || typeof raw !== 'object') continue;
    const taxable = round2(amount(raw.txval));
    const igst = round2(amount(raw.iamt));
    const cgst = round2(amount(raw.camt));
    const sgst = round2(amount(raw.samt));
    const cess = round2(amount(raw.csamt));
    rows.push({
      ...baseRow(meta),
      section: label,
      type: text(raw.typ),
      taxable,
      igst,
      cgst,
      sgst,
      cess,
      value: round2(taxable + igst + cgst + sgst + cess),
      originalPeriod: text(raw.omon),
      flags: flagsText(raw)
    });
  }
}

function collectHsn(section, meta, result) {
  if (!section) return;
  const container = Array.isArray(section) ? { data: section } : section;
  const groups = [
    { key: 'hsn_b2b', category: 'B2B' },
    { key: 'hsn_b2c', category: 'B2C' },
    { key: 'data', category: 'All supplies' },
    { key: 'hsn', category: 'All supplies' }
  ];

  for (const group of groups) {
    const rows = Array.isArray(container[group.key]) ? container[group.key] : [];
    for (const raw of rows) {
      if (!raw || typeof raw !== 'object') continue;
      const taxable = round2(amount(raw.txval));
      const igst = round2(amount(raw.iamt));
      const cgst = round2(amount(raw.camt));
      const sgst = round2(amount(raw.samt));
      const cess = round2(amount(raw.csamt));
      const suppliedValue = hasNumber(raw.val) ? round2(amount(raw.val)) : 0;
      const computedValue = round2(taxable + igst + cgst + sgst + cess);
      const value = suppliedValue > 0 ? suppliedValue : computedValue;
      result.hsnRows.push({
        ...baseRow(meta),
        section: 'HSN',
        category: group.category,
        hsn: text(firstValue(raw.hsn_sc, raw.hsn, raw.hsn_code)),
        description: text(raw.desc || raw.description),
        uqc: text(raw.uqc),
        quantity: amount(raw.qty),
        rate: hasNumber(raw.rt) ? amount(raw.rt) : '',
        taxable,
        igst,
        cgst,
        sgst,
        cess,
        value,
        serial: firstValue(raw.num, raw.sl_no)
      });
    }
  }
}

function collectDocs(section, meta, result) {
  if (!section) return;
  const container = Array.isArray(section) ? { doc_det: section } : section;
  const details = asArray(container.doc_det).length
    ? asArray(container.doc_det)
    : (container.docs ? [{ docs: container.docs, doc_num: container.doc_num }] : []);

  for (const detail of details) {
    if (!detail || typeof detail !== 'object') continue;
    const code = firstValue(detail.doc_num, detail.doc_type, detail.doc_typ);
    for (const doc of asArray(detail.docs)) {
      if (!doc || typeof doc !== 'object') continue;
      const total = hasNumber(doc.totnum) ? round2(amount(doc.totnum)) : round2(amount(doc.num));
      const cancelled = round2(amount(doc.cancel));
      const net = hasNumber(doc.net_issue) ? round2(amount(doc.net_issue)) : round2(total - cancelled);
      result.docRows.push({
        ...baseRow(meta),
        section: 'DOCS',
        docCode: code,
        documentType: documentType(code),
        seriesFrom: text(doc.from),
        seriesTo: text(doc.to),
        totalIssued: total,
        cancelled,
        netIssued: net
      });
    }
  }
}

function collectNil(section, meta, result) {
  if (!section) return;
  const container = Array.isArray(section) ? { inv: section } : section;
  const rows = asArray(container.inv).length ? asArray(container.inv) : asArray(container.nil);
  for (const raw of rows) {
    if (!raw || typeof raw !== 'object') continue;
    const nilRated = round2(amount(raw.nil_amt));
    const exempted = round2(amount(raw.expt_amt));
    const nonGst = round2(amount(raw.ngsup_amt));
    result.nilRows.push({
      ...baseRow(meta),
      section: 'NIL',
      supplyType: text(raw.sply_ty),
      nilRated,
      exempted,
      nonGst,
      total: round2(nilRated + exempted + nonGst)
    });
  }
}

function collectEcom(section, amended, meta, result) {
  const label = amended ? 'ECOMA' : 'ECOM';
  const invoiceRows = amended ? result.ecomaInvoices : result.ecomInvoices;
  const itemRows = amended ? result.ecomaItems : result.ecomItems;

  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const invoices = asArray(group.inv).length ? asArray(group.inv) : (group.inum ? [group] : []);
    for (const invoice of invoices) {
      if (!invoice || typeof invoice !== 'object') continue;
      const fields = invoiceFields(invoice, group, 'ecom');
      const items = collectItems(invoice.itms, {
        base: baseRow(meta),
        section: label,
        documentDate: fields.invoiceDate,
        partyGstin: fields.customerGstin,
        documentNo: fields.invoiceNo,
        allowEmpty: true
      }, result.issues);
      const shownValue = hasNumber(invoice.val) ? round2(amount(invoice.val)) : items.value;
      const taxable = items.count ? items.taxable : Math.max(0, round2(shownValue - items.taxes));
      invoiceRows.push({
        ...baseRow(meta),
        ...fields,
        section: label,
        operatorGstin: text(group.etin),
        rate: items.rate,
        taxable,
        igst: items.igst,
        cgst: items.cgst,
        sgst: items.sgst,
        cess: items.cess,
        value: shownValue,
        items: items.count
      });
      itemRows.push(...items.rows);
    }
  }
}

function collectImpg(section, amended, meta, result) {
  const label = amended ? 'IMPGSEZ' : 'IMPG';
  const invoiceRows = amended ? result.impgsezInvoices : result.impgInvoices;
  const itemRows = amended ? result.impgsezItems : result.impgItems;

  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const invoices = asArray(group.inv).length ? asArray(group.inv) : (group.inum ? [group] : []);
    for (const invoice of invoices) {
      if (!invoice || typeof invoice !== 'object') continue;
      const items = collectItems(invoice.itms, {
        base: baseRow(meta),
        section: label,
        documentDate: parseGstr1Date(invoice.idt),
        partyGstin: text(group.stin),
        documentNo: text(invoice.inum),
        allowEmpty: true
      }, result.issues);
      const shownValue = hasNumber(invoice.val) ? round2(amount(invoice.val)) : items.value;
      const taxable = items.count ? items.taxable : Math.max(0, round2(shownValue - items.taxes));
      invoiceRows.push({
        ...baseRow(meta),
        section: label,
        supplierGstin: text(group.stin),
        invoiceNo: text(invoice.inum),
        invoiceDate: parseGstr1Date(invoice.idt),
        portCode: text(firstValue(invoice.port_code, group.port_code, invoice.portcode)),
        rate: items.rate,
        taxable,
        igst: items.igst,
        cgst: items.cgst,
        sgst: items.sgst,
        cess: items.cess,
        value: shownValue,
        items: items.count,
        flags: flagsText(invoice)
      });
      itemRows.push(...items.rows);
    }
  }
}

function flattenLeafRows(value, prefix, depth, output) {
  if (output.length > 2000) return;
  if (depth > 4) {
    output.push({ field: prefix, value: JSON.stringify(value) });
    return;
  }
  if (Array.isArray(value)) {
    value.forEach((item, index) => flattenLeafRows(item, prefix + '[' + index + ']', depth + 1, output));
    return;
  }
  if (value && typeof value === 'object') {
    const keys = Object.keys(value);
    if (!keys.length) {
      output.push({ field: prefix, value: '' });
      return;
    }
    for (const key of keys) {
      flattenLeafRows(value[key], prefix ? prefix + '.' + key : key, depth + 1, output);
    }
    return;
  }
  output.push({ field: prefix, value: value === undefined || value === null ? '' : value });
}

function collectUnknown(root, meta, result) {
  for (const key of Object.keys(root)) {
    if (META_KEYS.has(key) || SECTION_KEYS.has(key)) continue;
    const value = root[key];
    const records = Array.isArray(value)
      ? value
      : (value && typeof value === 'object' ? [value] : [{ value }]);
    pushIssue(result.issues, 'info', 'UNKNOWN_SECTION',
      'An unrecognised GSTR-1 section was preserved in Other Data.', {
        period: meta.period, scope: key
      });
    records.forEach((record, index) => {
      const leaves = [];
      flattenLeafRows(record, '', 0, leaves);
      if (!leaves.length) leaves.push({ field: '', value: '' });
      const raw = JSON.stringify(record);
      for (const leaf of leaves) {
        result.otherRows.push({
          ...baseRow(meta),
          section: key,
          record: index + 1,
          field: leaf.field,
          value: leaf.value,
          raw: raw.length > 12000 ? raw.slice(0, 12000) : raw
        });
      }
    });
  }
}

/**
 * Normalize one parsed GSTR-1 JSON object.
 *
 * @param {object|string} payload
 * @param {{period?: string, source?: object}} [options]
 * @returns {object}
 */
export function normalizeGstr1Return(payload, options = {}) {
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
      (root.data.gstin || root.data.fp) && !root.gstin) {
    root = root.data;
  }

  const period = /^\d{6}$/.test(text(root.fp)) ? text(root.fp) : text(options.period);
  const gstin = text(root.gstin).toUpperCase();
  const filedOn = parseGstr1Date(root.fil_dt);
  const meta = {
    period,
    gstin,
    filedOn,
    filedOnText: text(root.fil_dt),
    filingType: text(root.filing_typ),
    gt: amount(root.gt),
    curGt: amount(root.cur_gt),
    hash: text(firstValue(root.hash, root.chksum)),
    version: text(root.version),
    source: options.source || {}
  };

  const result = {
    meta,
    issues: [],
    b2bInvoices: [], b2bItems: [],
    b2baInvoices: [], b2baItems: [],
    b2clInvoices: [], b2clItems: [],
    b2claInvoices: [], b2claItems: [],
    b2csRows: [], b2csaRows: [],
    cdnrNotes: [], cdnrItems: [],
    cdnraNotes: [], cdnraItems: [],
    cdnurNotes: [], cdnurItems: [],
    cdnuraNotes: [], cdnuraItems: [],
    expInvoices: [], expItems: [],
    expaInvoices: [], expaItems: [],
    atRows: [], ataRows: [],
    txpRows: [], txpdRows: [],
    ecomInvoices: [], ecomItems: [],
    ecomaInvoices: [], ecomaItems: [],
    impgInvoices: [], impgItems: [],
    impgsezInvoices: [], impgsezItems: [],
    hsnRows: [], docRows: [], nilRows: [], otherRows: []
  };

  if (!meta.gstin) {
    pushIssue(result.issues, 'error', 'GSTIN_MISSING',
      'The GSTR-1 JSON does not contain a GSTIN.', { period });
  }
  if (!meta.period) {
    pushIssue(result.issues, 'error', 'PERIOD_MISSING',
      'The GSTR-1 JSON does not contain a return period.', { scope: 'GSTR-1' });
  }
  if (!meta.filedOn) {
    pushIssue(result.issues, 'warn', 'FILED_DATE_MISSING',
      'The GSTR-1 JSON does not contain a valid filed date.', { period });
  }

  collectB2b(root.b2b, false, meta, result);
  collectB2b(root.b2ba, true, meta, result);
  collectB2cl(root.b2cl, false, meta, result);
  collectB2cl(root.b2cla, true, meta, result);
  collectB2cs(root.b2cs, false, meta, result);
  collectB2cs(root.b2csa, true, meta, result);
  collectCdnr(root.cdnr, false, meta, result);
  collectCdnr(root.cdnra, true, meta, result);
  collectCdnur(root.cdnur, false, meta, result);
  collectCdnur(root.cdnura, true, meta, result);
  collectExp(root.exp, false, meta, result);
  collectExp(root.expa, true, meta, result);
  collectAt(root.at, false, meta, result);
  collectAt(root.ata, true, meta, result);
  collectTxp(root.txp, false, meta, result);
  collectTxp(root.txpd, true, meta, result);
  collectHsn(root.hsn, meta, result);
  collectDocs(root.doc_issue, meta, result);
  collectNil(root.nil, meta, result);
  collectEcom(root.ecom, false, meta, result);
  collectEcom(root.ecoma, true, meta, result);
  collectImpg(root.impg, false, meta, result);
  collectImpg(root.impgsez, true, meta, result);
  collectUnknown(root, meta, result);

  return result;
}

export function normalizePeriods(periods) {
  const list = [];
  for (const item of Array.isArray(periods) ? periods : []) {
    const value = typeof item === 'string' ? item : item && item.period;
    const period = text(value);
    if (!/^\d{6}$/.test(period)) continue;
    const month = Number(period.slice(0, 2));
    const year = Number(period.slice(2));
    if (month < 1 || month > 12 || year < 2017 || year > 2099) continue;
    if (list.some((entry) => entry.period === period)) continue;
    list.push({ period, label: monthLabel(period), fy: fyFromPeriod(period) });
  }
  list.sort((left, right) => {
    const leftValue = Number(left.period.slice(2)) * 100 + Number(left.period.slice(0, 2));
    const rightValue = Number(right.period.slice(2)) * 100 + Number(right.period.slice(0, 2));
    return leftValue - rightValue;
  });
  if (list.length > GSTR1_MAX_MONTHS) {
    throw new Error('A GSTR-1 workbook is limited to 24 months.');
  }
  return list;
}

/**
 * Read GSTR-1 returns from user-selected local files.
 *
 * Accepts File objects (popup file picker) or {name, bytes} objects (tests).
 * ZIP files are unpacked; plain JSON files are parsed directly. A failure on
 * one file never aborts the remaining files.
 *
 * @param {Array<File|{name: string, bytes: Uint8Array|ArrayBuffer}>} files
 * @param {{onProgress?: Function, shouldStop?: Function}} [options]
 * @returns {Promise<{ok: boolean, returns: object[], failures: object[], cancelled: boolean}>}
 */
export async function readGstr1Files(files, options = {}) {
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
    if (options.onProgress) {
      options.onProgress({ index: index + 1, total: list.length, name });
    }

    try {
      let bytes;
      if (file && file.bytes instanceof Uint8Array) {
        bytes = file.bytes;
      } else if (file && file.bytes instanceof ArrayBuffer) {
        bytes = new Uint8Array(file.bytes);
      } else if (file && typeof file.arrayBuffer === 'function') {
        bytes = new Uint8Array(await file.arrayBuffer());
      } else if (file && typeof file.text === 'function') {
        bytes = new TextEncoder().encode(await file.text());
      } else {
        throw new Error('The file could not be read.');
      }

      const isZip = (bytes.length > 3 && bytes[0] === 0x50 && bytes[1] === 0x4b) ||
        /\.zip$/i.test(name);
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

      const root = payload && payload.data && typeof payload.data === 'object'
        ? payload.data
        : payload;
      if (root && (root.docdata || root.cpsumm || root.itcsumm)) {
        throw new Error('This looks like a GSTR-2B JSON, not GSTR-1. Use Convert GSTR-2B instead.');
      }
      const ret = normalizeGstr1Return(payload, { source });
      if (!ret) throw new Error('The file does not contain a GSTR-1 JSON object.');
      returns.push(ret);
    } catch (error) {
      failures.push({
        name,
        error: error && error.message ? error.message : 'The file could not be read.'
      });
    }
  }

  return {
    ok: returns.length > 0,
    returns,
    failures,
    cancelled
  };
}

function stats(rows) {
  const result = {
    count: rows.length,
    taxable: 0,
    igst: 0,
    cgst: 0,
    sgst: 0,
    cess: 0,
    value: 0,
    advance: 0,
    taxes: 0
  };
  for (const row of rows) {
    result.taxable = round2(result.taxable + amount(row.taxable));
    result.igst = round2(result.igst + amount(row.igst));
    result.cgst = round2(result.cgst + amount(row.cgst));
    result.sgst = round2(result.sgst + amount(row.sgst));
    result.cess = round2(result.cess + amount(row.cess));
    result.value = round2(result.value + amount(row.value));
    result.advance = round2(result.advance + amount(row.advance));
  }
  result.taxes = round2(result.igst + result.cgst + result.sgst + result.cess);
  return result;
}

function signedStats(rows) {
  const result = stats(rows.map((row) => ({
    ...row,
    taxable: amount(row.taxable) * (row.sign || 1),
    igst: amount(row.igst) * (row.sign || 1),
    cgst: amount(row.cgst) * (row.sign || 1),
    sgst: amount(row.sgst) * (row.sign || 1),
    cess: amount(row.cess) * (row.sign || 1),
    value: amount(row.value) * (row.sign || 1)
  })));
  return result;
}

function nilStats(rows) {
  const result = stats(rows.map((row) => ({
    ...row,
    taxable: row.total,
    value: row.total
  })));
  return result;
}

function periodTotals(ret) {
  const b2b = stats(ret.b2bInvoices);
  const b2cl = stats(ret.b2clInvoices);
  const b2cs = stats(ret.b2csRows);
  const cdnr = signedStats(ret.cdnrNotes);
  const cdnur = signedStats(ret.cdnurNotes);
  const exp = stats(ret.expInvoices);
  const hsn = stats(ret.hsnRows);
  const at = stats(ret.atRows);
  const totalTaxable = round2(
    b2b.taxable + b2cl.taxable + b2cs.taxable + cdnr.taxable + cdnur.taxable + exp.taxable
  );
  const totalTax = round2(
    b2b.taxes + b2cl.taxes + b2cs.taxes + cdnr.taxes + cdnur.taxes + exp.taxes
  );
  return {
    b2bCount: b2b.count,
    b2bTaxable: b2b.taxable,
    b2bIgst: b2b.igst,
    b2bCgst: b2b.cgst,
    b2bSgst: b2b.sgst,
    b2bCess: b2b.cess,
    b2bValue: b2b.value,
    b2clTaxable: b2cl.taxable,
    b2csTaxable: b2cs.taxable,
    cdnrTaxable: cdnr.taxable,
    cdnurTaxable: cdnur.taxable,
    expTaxable: exp.taxable,
    totalTaxable,
    totalTax,
    hsnTaxable: hsn.taxable,
    hsnDiff: round2(totalTaxable - hsn.taxable),
    noteCount: cdnr.count + cdnur.count,
    advanceReceived: at.advance,
    b2b: b2b,
    b2cl: b2cl,
    b2cs: b2cs,
    cdnr: cdnr,
    cdnur: cdnur,
    exp: exp,
    hsn: hsn,
    at: at
  };
}

function zeroTotals() {
  return {
    b2bCount: 0, b2bTaxable: 0, b2bIgst: 0, b2bCgst: 0, b2bSgst: 0, b2bCess: 0,
    b2bValue: 0, b2clTaxable: 0, b2csTaxable: 0, cdnrTaxable: 0, cdnurTaxable: 0,
    expTaxable: 0, totalTaxable: 0, totalTax: 0, hsnTaxable: 0, hsnDiff: 0,
    noteCount: 0, advanceReceived: 0
  };
}

function subtotalRows(summaries, fields) {
  const output = {};
  for (const field of fields) {
    output[field] = round2(summaries.reduce((total, row) => total + amount(row[field]), 0));
  }
  return output;
}

function issueKey(issue) {
  return [issue.severity, issue.period, issue.scope, issue.reference, issue.code, issue.issue].join('|');
}

function addIssue(target, issue) {
  if (!issue || target.length >= GSTR1_MAX_ISSUES) return;
  const key = issueKey(issue);
  if (target.some((item) => issueKey(item) === key)) return;
  target.push(issue);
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

function sumField(rows, key) {
  return round2(rows.reduce((total, row) => total + amount(row[key]), 0));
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

function makeDetailSheet({ name, title, subtitle, columns, rows, totals = null, autoFilter = true }) {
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
    autoFilter,
    landscape: true
  };
}

function subtitleFor(gstin, periodItems, description) {
  const first = periodItems[0];
  const last = periodItems[periodItems.length - 1];
  const fys = [...new Set(periodItems.map((item) => item.fy))];
  const range = first.period === last.period
    ? first.label
    : first.label + ' – ' + last.label;
  return 'GSTIN ' + (gstin || '—') + '  |  ' + range + '  |  ' +
    periodItems.length + ' period' + (periodItems.length === 1 ? '' : 's') +
    '  |  FY ' + fys.join(' / ') + '  |  ' + description;
}

function summaryTitle(periodItems) {
  if (periodItems.length === 1) return 'GSTR-1 - PERIOD SUMMARY';
  const fys = [...new Set(periodItems.map((item) => item.fy))];
  if (fys.length === 1 && periodItems.length === 12) return 'GSTR-1 - ANNUAL SUMMARY';
  return 'GSTR-1 - RANGE SUMMARY';
}

function buildSummarySheet({ gstin, periodItems, summaries, allIssues, sectionStats, totals, b2bItemValue }) {
  const columns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('status', 'Status', 13, 'text', false),
    column('filedOn', 'Filed On', 12, 'date', false),
    column('b2bCount', 'B2B Invoices', 11, 'int'),
    column('b2bTaxable', 'B2B Taxable', 15, 'money'),
    column('b2bIgst', 'B2B IGST', 12, 'money'),
    column('b2bCgst', 'B2B CGST', 12, 'money'),
    column('b2bSgst', 'B2B SGST', 12, 'money'),
    column('b2bCess', 'B2B Cess', 10, 'money'),
    column('b2bValue', 'B2B Invoice Value', 15, 'money'),
    column('b2clTaxable', 'B2CL Taxable', 13, 'money'),
    column('b2csTaxable', 'B2CS Taxable', 13, 'money'),
    column('cdnrTaxable', 'CDNR Taxable (net)', 14, 'money'),
    column('cdnurTaxable', 'CDNUR Taxable (net)', 14, 'money'),
    column('expTaxable', 'Exports Taxable', 13, 'money'),
    column('totalTaxable', 'Total Taxable', 16, 'money'),
    column('totalTax', 'Total Tax', 14, 'money'),
    column('hsnTaxable', 'HSN Taxable', 14, 'money'),
    column('hsnDiff', 'HSN vs Total Diff', 14, 'money'),
    column('noteCount', 'Note Count', 10, 'int'),
    column('advanceReceived', 'Advance Received', 14, 'money'),
    column('warnings', 'Warnings', 9, 'int')
  ];

  const rows = [];
  const distinctFys = [...new Set(summaries.map((summary) => summary.fy))];
  const multipleFys = distinctFys.length > 1;
  let currentFy = '';
  let group = [];

  const flushGroup = () => {
    if (!group.length) return;
    const subtotal = subtotalRows(group, [
      'b2bCount', 'b2bTaxable', 'b2bIgst', 'b2bCgst', 'b2bSgst', 'b2bCess',
      'b2bValue', 'b2clTaxable', 'b2csTaxable', 'cdnrTaxable', 'cdnurTaxable',
      'expTaxable', 'totalTaxable', 'totalTax', 'hsnTaxable', 'hsnDiff',
      'noteCount', 'advanceReceived', 'warnings'
    ]);
    rows.push({
      style: 'subtotal',
      cells: [
        'FY ' + currentFy + ' total', '', currentFy, '', '',
        subtotal.b2bCount, subtotal.b2bTaxable, subtotal.b2bIgst, subtotal.b2bCgst,
        subtotal.b2bSgst, subtotal.b2bCess, subtotal.b2bValue, subtotal.b2clTaxable,
        subtotal.b2csTaxable, subtotal.cdnrTaxable, subtotal.cdnurTaxable,
        subtotal.expTaxable, subtotal.totalTaxable, subtotal.totalTax,
        subtotal.hsnTaxable, subtotal.hsnDiff, subtotal.noteCount,
        subtotal.advanceReceived, subtotal.warnings
      ]
    });
    group = [];
  };

  for (const summary of summaries) {
    if (multipleFys && currentFy && summary.fy !== currentFy) flushGroup();
    currentFy = summary.fy;
    if (multipleFys) group.push(summary);
    const statusCell = summary.status === 'Available'
      ? { v: summary.status, tone: 'success' }
      : { v: summary.status, tone: 'muted' };
    rows.push({
      style: summary.status === 'Available' ? 'body' : 'muted',
      cells: [
        summary.month,
        summary.period,
        summary.fy,
        statusCell,
        summary.filedOn || '',
        summary.b2bCount,
        summary.b2bTaxable,
        summary.b2bIgst,
        summary.b2bCgst,
        summary.b2bSgst,
        summary.b2bCess,
        summary.b2bValue,
        summary.b2clTaxable,
        summary.b2csTaxable,
        summary.cdnrTaxable,
        summary.cdnurTaxable,
        summary.expTaxable,
        summary.totalTaxable,
        summary.totalTax,
        summary.hsnTaxable,
        summary.hsnDiff,
        summary.noteCount,
        summary.advanceReceived,
        summary.warnings
      ]
    });
  }
  if (multipleFys) flushGroup();

  rows.push({
    style: 'total',
    cells: [
      multipleFys
        ? 'GRAND TOTAL – ' + periodItems.length + ' periods'
        : 'TOTAL - FY ' + (distinctFys[0] || ''), '', '', '', '',
      totals.b2bCount, totals.b2bTaxable, totals.b2bIgst, totals.b2bCgst,
      totals.b2bSgst, totals.b2bCess, totals.b2bValue, totals.b2clTaxable,
      totals.b2csTaxable, totals.cdnrTaxable, totals.cdnurTaxable,
      totals.expTaxable, totals.totalTaxable, totals.totalTax, totals.hsnTaxable,
      totals.hsnDiff, totals.noteCount, totals.advanceReceived, totals.warnings
    ]
  });

  rows.push({ cells: [{ v: 'SECTION-WISE TOTALS (as filed)', span: 24, s: 'section' }] });
  rows.push({
    cells: [
      { v: 'Section', s: 'subheader' }, { v: 'GSTR-1 Table', s: 'subheader' },
      { v: 'Records', s: 'subheader' }, { v: 'Taxable Value', s: 'subheader' },
      { v: 'IGST', s: 'subheader' }, { v: 'CGST', s: 'subheader' },
      { v: 'SGST', s: 'subheader' }, { v: 'Cess', s: 'subheader' },
      { v: 'Value', s: 'subheader' }
    ]
  });
  for (const section of sectionStats) {
    rows.push({
      cells: [
        section.label,
        section.table || '',
        { v: section.stats.count, s: 'int' },
        { v: section.stats.taxable, s: 'money' },
        { v: section.stats.igst, s: 'money' },
        { v: section.stats.cgst, s: 'money' },
        { v: section.stats.sgst, s: 'money' },
        { v: section.stats.cess, s: 'money' },
        { v: section.stats.value, s: 'money' }
      ]
    });
  }

  rows.push({ cells: [{ v: 'RECONCILIATION CHECKS', span: 24, s: 'section' }] });
  rows.push({
    cells: [
      { v: 'Check', s: 'subheader' }, { v: 'Expected', s: 'subheader' },
      { v: 'Actual', s: 'subheader' }, { v: 'Difference', s: 'subheader' },
      { v: 'Status', s: 'subheader' }
    ]
  });

  const hsnDifference = totals.hsnDiff;
  const hsnStatus = Math.abs(hsnDifference) <= 1
    ? { v: 'OK', tone: 'success' }
    : { v: 'Review', tone: 'warn' };
  rows.push({
    cells: [
      'Total taxable vs HSN taxable',
      { v: totals.totalTaxable, s: 'money' },
      { v: totals.hsnTaxable, s: 'money' },
      { v: hsnDifference, s: 'money' },
      hsnStatus
    ]
  });
  const b2bDifference = round2(totals.b2bValue - amount(b2bItemValue));
  rows.push({
    cells: [
      'B2B invoice value vs line-item sum',
      { v: totals.b2bValue, s: 'money' },
      { v: amount(b2bItemValue), s: 'money' },
      { v: b2bDifference, s: 'money' },
      Math.abs(b2bDifference) <= 1
        ? { v: 'OK', tone: 'success' }
        : { v: 'Review', tone: 'warn' }
    ]
  });
  rows.push({
    cells: [
      'Selected periods vs returns available',
      { v: periodItems.length, s: 'int' },
      { v: summaries.filter((summary) => summary.status === 'Available').length, s: 'int' },
      { v: summaries.filter((summary) => summary.status !== 'Available').length, s: 'int' },
      summaries.some((summary) => summary.status !== 'Available')
        ? { v: 'Review', tone: 'warn' }
        : { v: 'OK', tone: 'success' }
    ]
  });
  const issueCount = allIssues.length;
  rows.push({
    cells: [
      'Open data-quality items',
      { v: 0, s: 'int' },
      { v: issueCount, s: 'int' },
      { v: issueCount, s: 'int' },
      issueCount ? { v: 'Review', tone: 'warn' } : { v: 'OK', tone: 'success' }
    ]
  });

  rows.push({ cells: [{ v: 'Notes', span: 24, s: 'section' }] });
  const notes = [
    '1. Amounts are exactly as filed in each GSTR-1 return. No adjustment, re-computation or netting is applied to the detail sheets.',
    '2. Total Taxable = B2B + B2CL + B2CS + CDNR (net) + CDNUR (net) + Exports. HSN is a cross-check, not an additive section.',
    '3. B2BA, B2CLA, B2CSA, CDNRA, CDNURA, EXPA, ATA, TXPD and ECOMA are amendments. They are shown separately and are not added into the original section totals.',
    '4. Credit notes reduce the summary totals; the detail sheets show the amounts as filed (positive).',
    '5. Receiver names are not present in the GSTR-1 offline JSON; only GSTINs are available.',
    '6. E-commerce and import sections are shown separately because they can overlap with B2B/B2CS reporting.',
    '7. Periods with no generated offline JSON are shown as Not available and are listed in Data Quality & Checks.',
    '8. This workbook was generated locally by GST Return Kit. No data was uploaded anywhere.'
  ];
  notes.forEach((note) => {
    const length = note.length;
    rows.push({
      height: length > 120 ? 30 : 15,
      cells: [{ v: note, span: 24, s: 'note' }]
    });
  });

  return {
    name: 'Summary',
    title: summaryTitle(periodItems),
    subtitle: subtitleFor(gstin, periodItems,
      'Source: ' + summaries.filter((summary) => summary.status === 'Available').length +
      ' of ' + periodItems.length + ' offline JSON returns'),
    columns,
    rows,
    freeze: true,
    autoFilter: false,
    landscape: true
  };
}

function buildSectionStats(ret) {
  return [
    { label: 'B2B - Registered (original)', table: '4A / 4B', stats: stats(ret.b2bInvoices) },
    { label: 'B2BA - Amended invoices', table: '9A', stats: stats(ret.b2baInvoices) },
    { label: 'B2CL - Large unregistered invoices', table: '5A', stats: stats(ret.b2clInvoices) },
    { label: 'B2CLA - Amended B2CL', table: '9A', stats: stats(ret.b2claInvoices) },
    { label: 'B2CS - Unregistered / consolidated', table: '7', stats: stats(ret.b2csRows) },
    { label: 'B2CSA - Amended B2CS', table: '9A', stats: stats(ret.b2csaRows) },
    { label: 'CDNR - Credit / debit notes', table: '9B', stats: signedStats(ret.cdnrNotes) },
    { label: 'CDNRA - Amended CDNR', table: '9B', stats: signedStats(ret.cdnraNotes) },
    { label: 'CDNUR - Unregistered notes', table: '9B', stats: signedStats(ret.cdnurNotes) },
    { label: 'CDNURA - Amended CDNUR', table: '9B', stats: signedStats(ret.cdnuraNotes) },
    { label: 'Exports - With / without payment', table: '6A', stats: stats(ret.expInvoices) },
    { label: 'EXPA - Amended exports', table: '9A', stats: stats(ret.expaInvoices) },
    { label: 'AT - Advances received', table: '11A', stats: stats(ret.atRows) },
    { label: 'ATA - Amended advances', table: '11A', stats: stats(ret.ataRows) },
    { label: 'TXP - Taxable supplies', table: '10', stats: stats(ret.txpRows) },
    { label: 'TXPD - Amended taxable supplies', table: '10', stats: stats(ret.txpdRows) },
    { label: 'HSN summary (cross-check)', table: '12', stats: stats(ret.hsnRows) },
    { label: 'Nil rated / Exempted / Non-GST', table: '8', stats: nilStats(ret.nilRows) },
    { label: 'Documents issued', table: '13', stats: { count: ret.docRows.length, taxable: 0, igst: 0, cgst: 0, sgst: 0, cess: 0, value: 0 } },
    { label: 'E-commerce supplies', table: 'E-commerce', stats: stats(ret.ecomInvoices) },
    { label: 'ECOMA - Amended e-commerce', table: 'E-commerce', stats: stats(ret.ecomaInvoices) },
    { label: 'Imports', table: 'Imports', stats: stats(ret.impgInvoices) },
    { label: 'IMPGSEZ - Imports from SEZ', table: 'Imports', stats: stats(ret.impgsezInvoices) }
  ];
}

function mergeReturnArrays(returns) {
  const output = {
    b2bInvoices: [], b2bItems: [], b2baInvoices: [], b2baItems: [],
    b2clInvoices: [], b2clItems: [], b2claInvoices: [], b2claItems: [],
    b2csRows: [], b2csaRows: [],
    cdnrNotes: [], cdnrItems: [], cdnraNotes: [], cdnraItems: [],
    cdnurNotes: [], cdnurItems: [], cdnuraNotes: [], cdnuraItems: [],
    expInvoices: [], expItems: [], expaInvoices: [], expaItems: [],
    atRows: [], ataRows: [], txpRows: [], txpdRows: [],
    ecomInvoices: [], ecomItems: [], ecomaInvoices: [], ecomaItems: [],
    impgInvoices: [], impgItems: [], impgsezInvoices: [], impgsezItems: [],
    hsnRows: [], docRows: [], nilRows: [], otherRows: []
  };
  for (const ret of returns) {
    for (const key of Object.keys(output)) {
      if (Array.isArray(ret[key])) output[key].push(...ret[key]);
    }
  }
  return output;
}

function detailRecordCount(ret) {
  return [
    ret.b2bInvoices, ret.b2baInvoices, ret.b2clInvoices, ret.b2claInvoices,
    ret.b2csRows, ret.b2csaRows, ret.cdnrNotes, ret.cdnraNotes,
    ret.cdnurNotes, ret.cdnuraNotes, ret.expInvoices, ret.expaInvoices,
    ret.atRows, ret.ataRows, ret.txpRows, ret.txpdRows, ret.hsnRows,
    ret.docRows, ret.nilRows, ret.ecomInvoices, ret.ecomaInvoices,
    ret.impgInvoices, ret.impgsezInvoices, ret.otherRows
  ].reduce((total, rows) => total + (Array.isArray(rows) ? rows.length : 0), 0);
}

function allItemRows(data) {
  return [
    ...data.b2bItems.map((row) => ({ ...row, section: 'B2B' })),
    ...data.b2baItems.map((row) => ({ ...row, section: 'B2BA' })),
    ...data.b2clItems.map((row) => ({ ...row, section: 'B2CL' })),
    ...data.b2claItems.map((row) => ({ ...row, section: 'B2CLA' })),
    ...data.cdnrItems.map((row) => ({ ...row, section: 'CDNR' })),
    ...data.cdnraItems.map((row) => ({ ...row, section: 'CDNRA' })),
    ...data.cdnurItems.map((row) => ({ ...row, section: 'CDNUR' })),
    ...data.cdnuraItems.map((row) => ({ ...row, section: 'CDNURA' })),
    ...data.expItems.map((row) => ({ ...row, section: 'EXP' })),
    ...data.expaItems.map((row) => ({ ...row, section: 'EXPA' })),
    ...data.ecomItems.map((row) => ({ ...row, section: 'ECOM' })),
    ...data.ecomaItems.map((row) => ({ ...row, section: 'ECOMA' })),
    ...data.impgItems.map((row) => ({ ...row, section: 'IMPG' })),
    ...data.impgsezItems.map((row) => ({ ...row, section: 'IMPGSEZ' }))
  ];
}

/**
 * Build the workbook model consumed by lib/xlsx.js.
 *
 * @param {object} options
 * @param {string} options.gstin
 * @param {Array<string|object>} options.periods
 * @param {Array<object>} options.returns normalized returns
 * @param {Date} [options.generatedAt]
 * @param {string} [options.application]
 * @returns {object}
 */
export function buildGstr1Workbook(options = {}) {
  const periodItems = normalizePeriods(options.periods);
  if (!periodItems.length) throw new Error('Choose at least one GSTR-1 period.');
  const gstin = text(options.gstin).toUpperCase() || 'GSTIN';
  const returns = Array.isArray(options.returns) ? options.returns.filter(Boolean) : [];
  const generatedAt = options.generatedAt instanceof Date ? options.generatedAt : new Date();
  const application = text(options.application) || 'GST Return Kit';

  const byPeriod = new Map();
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
  for (const ret of returns) {
    const period = text(ret.meta?.period);
    if (!period) {
      addIssue(issues, {
        severity: 'Error', code: 'PERIOD_MISSING', issue: 'A return had no period and was skipped.',
        period: '', fy: '', scope: 'GSTR-1', reference: ret.meta?.gstin || '',
        expected: '', actual: '', difference: ''
      });
      continue;
    }
    if (byPeriod.has(period)) {
      addIssue(issues, {
        severity: 'Error', code: 'DUPLICATE_PERIOD',
        issue: 'More than one JSON was supplied for the same period; the first was used.',
        period, fy: fyFromPeriod(period), scope: 'Period', reference: period,
        expected: 'One return per period', actual: 'Duplicate', difference: ''
      });
      continue;
    }
    byPeriod.set(period, ret);
    if (ret.meta?.gstin && ret.meta.gstin !== gstin) {
      addIssue(issues, {
        severity: 'Error', code: 'GSTIN_MISMATCH',
        issue: 'A return belongs to a different GSTIN.',
        period, fy: fyFromPeriod(period), scope: 'GSTIN', reference: ret.meta.gstin,
        expected: gstin, actual: ret.meta.gstin, difference: ''
      });
    }
    for (const issue of ret.issues || []) addIssue(issues, issue);
    const totals = periodTotals(ret);
    if (Math.abs(totals.hsnDiff) > 1) {
      addIssue(issues, {
        severity: 'Warning', code: 'HSN_MISMATCH',
        issue: 'Total taxable and HSN taxable do not agree.',
        period, fy: fyFromPeriod(period), scope: 'HSN', reference: 'Table 12',
        expected: totals.totalTaxable, actual: totals.hsnTaxable, difference: totals.hsnDiff
      });
    }
  }

  const orderedReturns = [];
  for (const item of periodItems) {
    const ret = byPeriod.get(item.period);
    if (!ret) {
      addIssue(issues, {
        severity: 'Warning', code: 'MISSING_PERIOD',
        issue: 'No offline GSTR-1 JSON was available for this period.',
        period: item.period, fy: item.fy, scope: 'Period', reference: item.label,
        expected: 'Return available', actual: 'Not available', difference: ''
      });
    } else {
      orderedReturns.push(ret);
    }
  }

  const summaries = periodItems.map((item) => {
    const ret = byPeriod.get(item.period);
    const totals = ret ? periodTotals(ret) : zeroTotals();
    const periodIssues = issues.filter((issue) => issue.period === item.period);
    return {
      month: item.label,
      period: item.period,
      fy: item.fy,
      status: ret ? 'Available' : 'Not available',
      filedOn: ret?.meta?.filedOn || '',
      b2bCount: totals.b2bCount,
      b2bTaxable: totals.b2bTaxable,
      b2bIgst: totals.b2bIgst,
      b2bCgst: totals.b2bCgst,
      b2bSgst: totals.b2bSgst,
      b2bCess: totals.b2bCess,
      b2bValue: totals.b2bValue,
      b2clTaxable: totals.b2clTaxable,
      b2csTaxable: totals.b2csTaxable,
      cdnrTaxable: totals.cdnrTaxable,
      cdnurTaxable: totals.cdnurTaxable,
      expTaxable: totals.expTaxable,
      totalTaxable: totals.totalTaxable,
      totalTax: totals.totalTax,
      hsnTaxable: totals.hsnTaxable,
      hsnDiff: totals.hsnDiff,
      noteCount: totals.noteCount,
      advanceReceived: totals.advanceReceived,
      warnings: periodIssues.length,
      totals
    };
  });

  const numericFields = [
    'b2bCount', 'b2bTaxable', 'b2bIgst', 'b2bCgst', 'b2bSgst', 'b2bCess',
    'b2bValue', 'b2clTaxable', 'b2csTaxable', 'cdnrTaxable', 'cdnurTaxable',
    'expTaxable', 'totalTaxable', 'totalTax', 'hsnTaxable', 'hsnDiff',
    'noteCount', 'advanceReceived'
  ];
  const grandTotals = subtotalRows(summaries, numericFields);
  grandTotals.warnings = issues.length;

  const data = mergeReturnArrays(orderedReturns);
  const summarySheet = buildSummarySheet({
    gstin,
    periodItems,
    summaries,
    allIssues: issues,
    sectionStats: buildSectionStats({
      ...data,
      b2bInvoices: data.b2bInvoices,
      b2baInvoices: data.b2baInvoices,
      b2clInvoices: data.b2clInvoices,
      b2claInvoices: data.b2claInvoices,
      b2csRows: data.b2csRows,
      b2csaRows: data.b2csaRows,
      cdnrNotes: data.cdnrNotes,
      cdnraNotes: data.cdnraNotes,
      cdnurNotes: data.cdnurNotes,
      cdnuraNotes: data.cdnuraNotes,
      expInvoices: data.expInvoices,
      expaInvoices: data.expaInvoices,
      atRows: data.atRows,
      ataRows: data.ataRows,
      txpRows: data.txpRows,
      txpdRows: data.txpdRows,
      hsnRows: data.hsnRows,
      docRows: data.docRows,
      nilRows: data.nilRows,
      ecomInvoices: data.ecomInvoices,
      ecomaInvoices: data.ecomaInvoices,
      impgInvoices: data.impgInvoices,
      impgsezInvoices: data.impgsezInvoices
    }),
    totals: grandTotals,
    b2bItemValue: sumField(data.b2bItems, 'value')
  });

  const sheets = [summarySheet];
  const subtitle = (description) => subtitleFor(gstin, periodItems, description);

  const b2bColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('invoiceDate', 'Invoice Date', 12, 'date', false),
    column('customerGstin', 'Customer GSTIN', 18, 'text', false),
    column('invoiceNo', 'Invoice No', 16, 'text', false),
    column('invoiceType', 'Invoice Type', 12, 'text', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('reverseCharge', 'Reverse Charge', 10, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Invoice Value', 15, 'money'),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const b2bSheet = makeDetailSheet({
    name: 'B2B Invoices',
    title: 'B2B - Registered invoices (invoice level)',
    subtitle: subtitle('One row per invoice; tax amounts summed from line items'),
    columns: b2bColumns,
    rows: sortRows(data.b2bInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.b2bInvoices)
  });
  if (b2bSheet) sheets.push(b2bSheet);

  const itemColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('documentDate', 'Invoice Date', 12, 'date', false),
    column('partyGstin', 'Customer GSTIN', 18, 'text', false),
    column('documentNo', 'Invoice No', 16, 'text', false),
    column('itemSr', 'Item Sr', 8, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Item Value', 13, 'money')
  ];
  const b2bItems = data.b2bItems;
  const b2bItemsSheet = makeDetailSheet({
    name: 'B2B Items',
    title: 'B2B - Item level detail',
    subtitle: subtitle('One row per invoice line item, exactly as filed'),
    columns: itemColumns,
    rows: sortRows(b2bItems, 'documentDate', 'documentNo'),
    totals: stats(b2bItems)
  });
  if (b2bItemsSheet) sheets.push(b2bItemsSheet);

  const b2baColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('invoiceDate', 'Amended Date', 12, 'date', false),
    column('customerGstin', 'Customer GSTIN', 18, 'text', false),
    column('invoiceNo', 'Invoice No', 16, 'text', false),
    column('originalInvoiceNo', 'Original Invoice No', 18, 'text', false),
    column('originalInvoiceDate', 'Original Date', 12, 'date', false),
    column('invoiceType', 'Invoice Type', 12, 'text', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('reverseCharge', 'Reverse Charge', 10, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Invoice Value', 15, 'money'),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const b2baSheet = makeDetailSheet({
    name: 'B2BA Amendments',
    title: 'B2BA - Amended B2B invoices',
    subtitle: subtitle('Each row amends an invoice already reported in an earlier return'),
    columns: b2baColumns,
    rows: sortRows(data.b2baInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.b2baInvoices)
  });
  if (b2baSheet) sheets.push(b2baSheet);

  const b2clColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('invoiceDate', 'Invoice Date', 12, 'date', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('invoiceNo', 'Invoice No', 16, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Invoice Value', 15, 'money'),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const b2clSheet = makeDetailSheet({
    name: 'B2CL',
    title: 'B2CL - Large unregistered invoices',
    subtitle: subtitle('Inter-State supplies to unregistered persons above the threshold'),
    columns: b2clColumns,
    rows: sortRows(data.b2clInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.b2clInvoices)
  });
  if (b2clSheet) sheets.push(b2clSheet);

  const b2claColumns = [
    ...b2clColumns.slice(0, 6),
    column('originalInvoiceNo', 'Original Invoice No', 18, 'text', false),
    column('originalInvoiceDate', 'Original Date', 12, 'date', false),
    ...b2clColumns.slice(6)
  ];
  const b2claSheet = makeDetailSheet({
    name: 'B2CLA',
    title: 'B2CLA - Amended B2CL invoices',
    subtitle: subtitle('Amendments to large unregistered invoices'),
    columns: b2claColumns,
    rows: sortRows(data.b2claInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.b2claInvoices)
  });
  if (b2claSheet) sheets.push(b2claSheet);

  const b2csColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('supplyType', 'Supply Type', 12, 'text', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('type', 'Type', 8, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Total Value', 13, 'money'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const b2csSheet = makeDetailSheet({
    name: 'B2CS',
    title: 'B2CS - Consolidated supplies to unregistered persons',
    subtitle: subtitle('OE = Other than e-commerce; OI = E-commerce operator'),
    columns: b2csColumns,
    rows: sortRows(data.b2csRows, 'period', 'placeOfSupply'),
    totals: stats(data.b2csRows)
  });
  if (b2csSheet) sheets.push(b2csSheet);

  const b2csaColumns = [
    ...b2csColumns.slice(0, 3),
    column('originalPeriod', 'Original Period', 12, 'text', false),
    ...b2csColumns.slice(3)
  ];
  const b2csaSheet = makeDetailSheet({
    name: 'B2CSA',
    title: 'B2CSA - Amended B2CS',
    subtitle: subtitle('Amendments to consolidated unregistered supplies'),
    columns: b2csaColumns,
    rows: sortRows(data.b2csaRows, 'period', 'placeOfSupply'),
    totals: stats(data.b2csaRows)
  });
  if (b2csaSheet) sheets.push(b2csaSheet);

  const cdnrColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('noteDate', 'Note Date', 12, 'date', false),
    column('customerGstin', 'Customer GSTIN', 18, 'text', false),
    column('noteNo', 'Note No', 16, 'text', false),
    column('noteType', 'Note Type', 11, 'text', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('reverseCharge', 'Reverse Charge', 10, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Note Value', 13, 'money'),
    column('originalInvoiceNo', 'Original Invoice No', 18, 'text', false),
    column('originalInvoiceDate', 'Original Date', 12, 'date', false),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const cdnrSheet = makeDetailSheet({
    name: 'CDNR',
    title: 'CDNR - Credit / debit notes to registered persons',
    subtitle: subtitle('Note value includes tax; amounts are shown as filed (positive)'),
    columns: cdnrColumns,
    rows: sortRows(data.cdnrNotes, 'noteDate', 'noteNo'),
    totals: stats(data.cdnrNotes)
  });
  if (cdnrSheet) sheets.push(cdnrSheet);

  const cdnraColumns = [
    ...cdnrColumns.slice(0, 18),
    column('originalNoteNo', 'Original Note No', 18, 'text', false),
    column('originalNoteDate', 'Original Note Date', 13, 'date', false),
    ...cdnrColumns.slice(18)
  ];
  const cdnraSheet = makeDetailSheet({
    name: 'CDNRA',
    title: 'CDNRA - Amended registered notes',
    subtitle: subtitle('Amendments to registered credit / debit notes'),
    columns: cdnraColumns,
    rows: sortRows(data.cdnraNotes, 'noteDate', 'noteNo'),
    totals: stats(data.cdnraNotes)
  });
  if (cdnraSheet) sheets.push(cdnraSheet);

  const cdnurColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('noteDate', 'Note Date', 12, 'date', false),
    column('supplyType', 'Type', 8, 'text', false),
    column('noteNo', 'Note No', 16, 'text', false),
    column('noteType', 'Note Type', 11, 'text', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Note Value', 13, 'money'),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const cdnurSheet = makeDetailSheet({
    name: 'CDNUR',
    title: 'CDNUR - Credit / debit notes to unregistered persons',
    subtitle: subtitle('Notes under B2CL / B2CS; amounts are shown as filed (positive)'),
    columns: cdnurColumns,
    rows: sortRows(data.cdnurNotes, 'noteDate', 'noteNo'),
    totals: stats(data.cdnurNotes)
  });
  if (cdnurSheet) sheets.push(cdnurSheet);

  const cdnuraColumns = [
    ...cdnurColumns.slice(0, 15),
    column('originalNoteNo', 'Original Note No', 18, 'text', false),
    column('originalNoteDate', 'Original Note Date', 13, 'date', false),
    ...cdnurColumns.slice(15)
  ];
  const cdnuraSheet = makeDetailSheet({
    name: 'CDNURA',
    title: 'CDNURA - Amended unregistered notes',
    subtitle: subtitle('Amendments to unregistered credit / debit notes'),
    columns: cdnuraColumns,
    rows: sortRows(data.cdnuraNotes, 'noteDate', 'noteNo'),
    totals: stats(data.cdnuraNotes)
  });
  if (cdnuraSheet) sheets.push(cdnuraSheet);

  const expColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('invoiceDate', 'Invoice Date', 12, 'date', false),
    column('exportType', 'Export Type', 12, 'text', false),
    column('invoiceNo', 'Invoice No', 16, 'text', false),
    column('portCode', 'Port Code', 10, 'text', false),
    column('shippingBillNo', 'Shipping Bill No', 16, 'text', false),
    column('shippingBillDate', 'Shipping Bill Date', 14, 'date', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Invoice Value', 15, 'money'),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const expSheet = makeDetailSheet({
    name: 'Exports',
    title: 'EXPORTS - With / without payment of IGST',
    subtitle: subtitle('Table 6A export invoices'),
    columns: expColumns,
    rows: sortRows(data.expInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.expInvoices)
  });
  if (expSheet) sheets.push(expSheet);

  const expaColumns = [
    ...expColumns.slice(0, 6),
    column('originalInvoiceNo', 'Original Invoice No', 18, 'text', false),
    column('originalInvoiceDate', 'Original Date', 12, 'date', false),
    ...expColumns.slice(6)
  ];
  const expaSheet = makeDetailSheet({
    name: 'Export Amendments',
    title: 'EXPA - Amended export invoices',
    subtitle: subtitle('Amendments to export invoices'),
    columns: expaColumns,
    rows: sortRows(data.expaInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.expaInvoices)
  });
  if (expaSheet) sheets.push(expaSheet);

  const atColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('supplyType', 'Supply Type', 12, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('advance', 'Advance Received', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Total Value', 13, 'money'),
    column('originalPeriod', 'Original Period', 12, 'text', false),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const atSheet = makeDetailSheet({
    name: 'Advances',
    title: 'AT - Advances received',
    subtitle: subtitle('Table 11A advances; not part of the outward taxable total'),
    columns: atColumns,
    rows: sortRows(data.atRows, 'period', 'placeOfSupply'),
    totals: stats(data.atRows)
  });
  if (atSheet) sheets.push(atSheet);

  const ataSheet = makeDetailSheet({
    name: 'Advance Amendments',
    title: 'ATA - Amended advances',
    subtitle: subtitle('Amendments to advances received'),
    columns: atColumns,
    rows: sortRows(data.ataRows, 'period', 'placeOfSupply'),
    totals: stats(data.ataRows)
  });
  if (ataSheet) sheets.push(ataSheet);

  const txpColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('type', 'Type', 12, 'text', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Total Value', 13, 'money'),
    column('originalPeriod', 'Original Period', 12, 'text', false),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const txpSheet = makeDetailSheet({
    name: 'TXP',
    title: 'TXP - Taxable supplies',
    subtitle: subtitle('Table 10 taxable supplies'),
    columns: txpColumns,
    rows: sortRows(data.txpRows, 'period', 'type'),
    totals: stats(data.txpRows)
  });
  if (txpSheet) sheets.push(txpSheet);

  const txpdSheet = makeDetailSheet({
    name: 'TXP Amendments',
    title: 'TXPD - Amended taxable supplies',
    subtitle: subtitle('Amendments to taxable supplies'),
    columns: txpColumns,
    rows: sortRows(data.txpdRows, 'period', 'type'),
    totals: stats(data.txpdRows)
  });
  if (txpdSheet) sheets.push(txpdSheet);

  const hsnColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('category', 'Category', 12, 'text', false),
    column('hsn', 'HSN / SAC', 12, 'text', false),
    column('description', 'Description', 42, 'text', false),
    column('uqc', 'UQC', 8, 'text', false),
    column('quantity', 'Quantity', 10, 'int'),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Total Value', 13, 'money')
  ];
  const hsnSheet = makeDetailSheet({
    name: 'HSN Summary',
    title: 'HSN / SAC - Summary of outward supplies',
    subtitle: subtitle('Table 12; B2B and B2C categories are shown separately where reported'),
    columns: hsnColumns,
    rows: sortRows(data.hsnRows, 'period', 'hsn'),
    totals: stats(data.hsnRows)
  });
  if (hsnSheet) sheets.push(hsnSheet);

  const docColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('docCode', 'Doc Code', 9, 'text', false),
    column('documentType', 'Document Type', 38, 'text', false),
    column('seriesFrom', 'Series From', 18, 'text', false),
    column('seriesTo', 'Series To', 18, 'text', false),
    column('totalIssued', 'Total Issued', 12, 'int'),
    column('cancelled', 'Cancelled', 10, 'int'),
    column('netIssued', 'Net Issued', 10, 'int')
  ];
  const docSheet = makeDetailSheet({
    name: 'Documents Issued',
    title: 'Documents issued during the period',
    subtitle: subtitle('Table 13 document series'),
    columns: docColumns,
    rows: sortRows(data.docRows, 'period', 'seriesFrom'),
    totals: stats(data.docRows)
  });
  if (docSheet) sheets.push(docSheet);

  const nilColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('supplyType', 'Supply Type', 13, 'text', false),
    column('nilRated', 'Nil Rated', 11, 'money'),
    column('exempted', 'Exempted', 11, 'money'),
    column('nonGst', 'Non-GST', 11, 'money'),
    column('total', 'Total', 13, 'money')
  ];
  const nilSheet = makeDetailSheet({
    name: 'Nil Exempt',
    title: 'Nil rated, exempted and non-GST outward supplies',
    subtitle: subtitle('Table 8 of each return'),
    columns: nilColumns,
    rows: sortRows(data.nilRows, 'period', 'supplyType'),
    totals: {
      nilRated: sumField(data.nilRows, 'nilRated'),
      exempted: sumField(data.nilRows, 'exempted'),
      nonGst: sumField(data.nilRows, 'nonGst'),
      total: sumField(data.nilRows, 'total')
    }
  });
  if (nilSheet) {
    nilSheet.rows = detailRows(sortRows(data.nilRows, 'period', 'supplyType'), nilColumns);
    nilSheet.rows.push({
      style: 'total',
      cells: ['TOTAL', '', '', '',
        sumField(data.nilRows, 'nilRated'),
        sumField(data.nilRows, 'exempted'),
        sumField(data.nilRows, 'nonGst'),
        sumField(data.nilRows, 'total')]
    });
    sheets.push(nilSheet);
  }

  const ecomColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('operatorGstin', 'Operator GSTIN', 18, 'text', false),
    column('customerGstin', 'Customer GSTIN', 18, 'text', false),
    column('invoiceNo', 'Invoice No', 16, 'text', false),
    column('invoiceDate', 'Invoice Date', 12, 'date', false),
    column('placeOfSupply', 'Place of Supply', 10, 'text', false),
    column('reverseCharge', 'RCHRG', 8, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Invoice Value', 15, 'money'),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const ecomSheet = makeDetailSheet({
    name: 'E-commerce',
    title: 'E-commerce supplies',
    subtitle: subtitle('Supplies reported through e-commerce operators'),
    columns: ecomColumns,
    rows: sortRows(data.ecomInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.ecomInvoices)
  });
  if (ecomSheet) sheets.push(ecomSheet);

  const ecomaSheet = makeDetailSheet({
    name: 'E-commerce Amendments',
    title: 'ECOMA - Amended e-commerce supplies',
    subtitle: subtitle('Amendments to e-commerce supplies'),
    columns: ecomColumns,
    rows: sortRows(data.ecomaInvoices, 'invoiceDate', 'invoiceNo'),
    totals: stats(data.ecomaInvoices)
  });
  if (ecomaSheet) sheets.push(ecomaSheet);

  const impgColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('section', 'Section', 10, 'text', false),
    column('supplierGstin', 'Supplier GSTIN', 18, 'text', false),
    column('invoiceNo', 'Invoice No', 16, 'text', false),
    column('invoiceDate', 'Invoice Date', 12, 'date', false),
    column('portCode', 'Port Code', 10, 'text', false),
    column('rate', 'Rate %', 9, 'rate', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('value', 'Invoice Value', 15, 'money'),
    column('items', 'Items', 8, 'int'),
    column('flags', 'Flags', 14, 'text', false)
  ];
  const impgSheet = makeDetailSheet({
    name: 'Imports',
    title: 'Imports - IMPG / IMPGSEZ',
    subtitle: subtitle('Import invoices reported in GSTR-1'),
    columns: impgColumns,
    rows: sortRows([...data.impgInvoices, ...data.impgsezInvoices], 'invoiceDate', 'invoiceNo'),
    totals: stats([...data.impgInvoices, ...data.impgsezInvoices])
  });
  if (impgSheet) sheets.push(impgSheet);

  const allItems = allItemRows(data);
  if (allItems.length) {
    const allItemColumns = [
      column('section', 'Section', 10, 'text', false),
      column('month', 'Month', 14, 'text', false),
      column('period', 'Period', 10, 'text', false),
      column('fy', 'FY', 10, 'text', false),
      column('documentDate', 'Document Date', 12, 'date', false),
      column('partyGstin', 'Party GSTIN', 18, 'text', false),
      column('documentNo', 'Document No', 16, 'text', false),
      column('itemSr', 'Item Sr', 8, 'text', false),
      column('rate', 'Rate %', 9, 'rate', false),
      column('taxable', 'Taxable Value', 15, 'money'),
      column('igst', 'IGST', 11, 'money'),
      column('cgst', 'CGST', 11, 'money'),
      column('sgst', 'SGST', 11, 'money'),
      column('cess', 'Cess', 9, 'money'),
      column('value', 'Item Value', 13, 'money')
    ];
    sheets.push({
      name: 'All Items',
      title: 'All line items - every GSTR-1 section',
      subtitle: subtitle('One row per line item across B2B, B2CL, notes, exports, e-commerce and imports'),
      titleSize: 'detail',
      columns: allItemColumns,
      rows: [
        ...detailRows(sortRows(allItems, 'documentDate', 'documentNo'), allItemColumns),
        totalRow(allItemColumns, stats(allItems))
      ],
      freeze: true,
      autoFilter: true,
      landscape: true
    });
  }

  const turnoverRows = orderedReturns
    .filter((ret) => ret.meta.gt || ret.meta.curGt)
    .map((ret) => ({
      month: monthLabel(ret.meta.period),
      period: ret.meta.period,
      fy: fyFromPeriod(ret.meta.period),
      filedOn: ret.meta.filedOn || '',
      gt: ret.meta.gt,
      curGt: ret.meta.curGt
    }));
  if (turnoverRows.length) {
    const turnoverColumns = [
      column('month', 'Month', 14, 'text', false),
      column('period', 'Period', 10, 'text', false),
      column('fy', 'FY', 10, 'text', false),
      column('filedOn', 'Filed On', 12, 'date', false),
      column('gt', 'Gross Turnover (GT)', 18, 'money'),
      column('curGt', 'Current Turnover (CUR_GT)', 22, 'money')
    ];
    sheets.push({
      name: 'Turnover',
      title: 'Turnover reported in GSTR-1',
      subtitle: subtitle('GT and CUR_GT values from each selected return'),
      titleSize: 'detail',
      columns: turnoverColumns,
      rows: [
        ...detailRows(turnoverRows, turnoverColumns),
        totalRow(turnoverColumns, {
          gt: sumField(turnoverRows, 'gt'),
          curGt: sumField(turnoverRows, 'curGt')
        }, turnoverRows)
      ],
      freeze: true,
      autoFilter: true,
      landscape: true
    });
  }

  if (data.otherRows.length) {
    const otherColumns = [
      column('month', 'Month', 14, 'text', false),
      column('period', 'Period', 10, 'text', false),
      column('fy', 'FY', 10, 'text', false),
      column('section', 'Section', 18, 'text', false),
      column('record', 'Record #', 9, 'int', false),
      column('field', 'Field', 32, 'text', false),
      column('value', 'Value', 36, 'text', false),
      column('raw', 'Raw JSON', 60, 'text', false)
    ];
    sheets.push({
      name: 'Other Data',
      title: 'Other / unmapped GSTR-1 data',
      subtitle: subtitle('Unrecognised sections are preserved here; nothing is silently dropped'),
      titleSize: 'detail',
      columns: otherColumns,
      rows: detailRows(data.otherRows, otherColumns),
      freeze: true,
      autoFilter: true,
      landscape: true
    });
  }

  const qualityColumns = [
    column('severity', 'Severity', 10, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('scope', 'Scope', 14, 'text', false),
    column('reference', 'Reference', 24, 'text', false),
    column('issue', 'Issue', 52, 'text', false),
    column('expected', 'Expected', 18, 'text', false),
    column('actual', 'Actual', 18, 'text', false),
    column('difference', 'Difference', 13, 'text', false)
  ];
  const severityOrder = { Error: 0, Warning: 1, Info: 2 };
  const qualityRows = issues.slice().sort((left, right) =>
    (severityOrder[left.severity] ?? 3) - (severityOrder[right.severity] ?? 3)
  );
  const qualitySheetRows = qualityRows.map((issue) => ({
    cells: [
      {
        v: issue.severity,
        tone: issue.severity === 'Error' ? 'error' : issue.severity === 'Warning' ? 'warn' : 'muted'
      },
      issue.period,
      issue.fy,
      issue.scope,
      issue.reference,
      issue.issue,
      issue.expected,
      issue.actual,
      issue.difference
    ],
    style: 'body'
  }));
  if (!qualitySheetRows.length) {
    qualitySheetRows.push({
      cells: [
        { v: 'Info', tone: 'muted' }, '', '', 'Workbook', '',
        'No data-quality or reconciliation issues were found.', '', '', ''
      ],
      style: 'body'
    });
  }
  sheets.push({
    name: 'Data Quality & Checks',
    title: 'Data quality and reconciliation checks',
    subtitle: subtitle('Errors, warnings and information items found while building this workbook'),
    titleSize: 'detail',
    columns: qualityColumns,
    rows: qualitySheetRows,
    freeze: true,
    autoFilter: true,
    landscape: true
  });

  const sourceColumns = [
    column('period', 'Period', 10, 'text', false),
    column('month', 'Month', 14, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('filingType', 'Filing Type', 10, 'text', false),
    column('filedOn', 'Filed On', 12, 'date', false),
    column('zipFile', 'ZIP File', 36, 'text', false),
    column('jsonMember', 'JSON File', 42, 'text', false),
    column('sizeKb', 'Size (KB)', 10, 'rate', false),
    column('records', 'Records', 9, 'int'),
    column('hash', 'JSON Hash', 46, 'text', false),
    column('status', 'Status', 14, 'text', false)
  ];
  const sourceRows = periodItems.map((item) => {
    const ret = byPeriod.get(item.period);
    const source = ret?.meta?.source || {};
    return {
      period: item.period,
      month: item.label,
      fy: item.fy,
      filingType: ret?.meta?.filingType || '',
      filedOn: ret?.meta?.filedOn || '',
      zipFile: source.zipName || '',
      jsonMember: source.jsonName || '',
      sizeKb: source.size ? Math.round((Number(source.size) / 1024) * 10) / 10 : '',
      records: ret ? detailRecordCount(ret) : 0,
      hash: ret?.meta?.hash || '',
      status: ret ? 'Available' : 'Not available'
    };
  }).map((row) => ({
    cells: [
      row.period,
      row.month,
      row.fy,
      row.filingType,
      row.filedOn,
      row.zipFile,
      row.jsonMember,
      row.sizeKb,
      row.records,
      row.hash,
      {
        v: row.status,
        tone: row.status === 'Available' ? 'success' : 'muted'
      }
    ],
    style: 'body'
  }));
  sheets.push({
    name: 'Source Files',
    title: 'Source return files used to build this workbook',
    subtitle: subtitle('Each selected period, the portal ZIP and the JSON member used'),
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
    '1. Source: the GST portal GSTR-1 offline ZIP for each selected period. The JSON inside the ZIP is parsed directly.',
    '2. Amounts: every invoice, note and item amount is shown as filed. No re-computation, rounding adjustment or netting is applied to detail sheets.',
    '3. Total Taxable: B2B + B2CL + B2CS + CDNR (net) + CDNUR (net) + Exports. HSN is a cross-check and is not added again.',
    '4. Amendments: B2BA, B2CLA, B2CSA, CDNRA, CDNURA, EXPA, ATA, TXPD and ECOMA are shown in their own sheets. They are not added to the original section totals.',
    '5. Credit notes: detail sheets show the amount as filed (positive); the Summary applies the credit/debit sign to the net column.',
    '6. Customer names: the GSTR-1 offline JSON contains GSTINs, not receiver names. No name column is fabricated.',
    '7. E-commerce and imports: shown separately because they may overlap with B2B/B2CS reporting.',
    '8. Missing periods: a period with no generated offline JSON remains in Summary as Not available and is listed in Data Quality & Checks.',
    '9. Checks: invoice value vs line-item sum, HSN vs total taxable, GSTIN consistency, duplicate periods, missing dates and unknown sections.',
    '10. Privacy: this workbook was generated locally by GST Return Kit. No data was uploaded to any server.',
    '',
    'Generated: ' + generatedAt.toISOString().slice(0, 19).replace('T', ' ') + ' UTC',
    'Application: ' + application,
    'GSTIN: ' + gstin,
    'Periods: ' + periodItems.map((item) => item.period).join(', ')
  ];
  sheets.push({
    name: 'Notes',
    title: 'Notes and methodology',
    subtitle: 'How this workbook was built and what each section means',
    titleSize: 'detail',
    columns: [{ key: 'note', header: '', width: 140, type: 'text' }],
    rows: noteRows.map((note) => ({
      cells: [note],
      style: note && note === note.toUpperCase() && note.length > 5 ? 'section' : 'note',
      height: note.length > 120 ? 30 : 15
    })),
    header: false,
    freeze: false,
    autoFilter: false,
    landscape: false
  });

  return {
    meta: {
      title: 'GSTR-1 ' + periodItems[0].period + '-' + periodItems[periodItems.length - 1].period,
      subject: 'GSTR-1 data for ' + gstin + ' (' + periodItems.length + ' periods)',
      creator: application,
      company: '',
      application,
      created: generatedAt
    },
    sheets,
    summary: {
      gstin,
      periodItems,
      available: orderedReturns.length,
      issues: issues.length,
      totals: grandTotals
    }
  };
}

export function buildGstr1Filename({ gstin, periods }) {
  const list = normalizePeriods(periods);
  if (!list.length) throw new Error('Choose at least one GSTR-1 period.');
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  if (list.length === 1) {
    return 'GSTR1_' + safeGstin + '_' + list[0].period + '.xlsx';
  }
  const fys = [...new Set(list.map((item) => item.fy))];
  if (fys.length === 1 && list.length === 12) {
    return 'GSTR-1_FY' + sanitizeFilename(fys[0], 'FY') + '_' + safeGstin + '.xlsx';
  }
  return 'GSTR-1_' + safeGstin + '_' + list[0].period + '-' +
    list[list.length - 1].period + '.xlsx';
}

export function buildGstr1DownloadPath({ gstin, periods }) {
  const list = normalizePeriods(periods);
  if (!list.length) throw new Error('Choose at least one GSTR-1 period.');
  const fys = [...new Set(list.map((item) => item.fy))];
  const folderFy = fys.length === 1 ? fys[0] : fys[0] + '_to_' + fys[fys.length - 1];
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  const safeFolder = sanitizeFilename(folderFy, 'FY');
  return safeGstin + '/' + safeFolder + '/GSTR1/' + buildGstr1Filename({ gstin, periods: list });
}
