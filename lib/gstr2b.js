/**
 * GSTR-2B parser, normalizer and workbook builder.
 *
 * Supports both portal JSON shapes seen in practice:
 *   1. The downloaded getjson shape: root { gstin, rtnprd, gendt, docdata,
 *      docdataRej, itcsumm, cpsumm, version } with invoice-level tax fields.
 *   2. The older R2A ZIP shape: root { gstin, fp, b2b, cdn } with tax fields
 *      inside item arrays.
 *
 * The module is pure: no chrome.*, no DOM. The worker fetches the JSON; the
 * workbook is written by lib/xlsx.js.
 */

import { fyFromPeriod, monthLabel, sanitizeFilename } from './portal.js';
import { normalizePeriods } from './gstr1.js';
import { extractJsonFromZip } from './zip.js';

export const GSTR2B_MAX_ISSUES = 500;

const DOC_META = new Set([
  'gstin', 'rtnprd', 'fp', 'gendt', 'version', 'docdata', 'docdataRej',
  'itcsumm', 'cpsumm', 'hsnsumm', 'itc', 'igst', 'cgst', 'sgst', 'cess',
  'isNil', 'fc', 'fcRej'
]);

const SECTION_KEYS = new Set([
  'b2b', 'b2ba', 'cdn', 'cdnr', 'cdnra', 'isd', 'isda',
  'impg', 'impgsez', 'ecom', 'ecoma', 'eco', 'ecoa'
]);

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

function parseDate(value) {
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
  match = string.match(/^(\d{1,2})[\s\-]([A-Za-z]{3,})[\s\-](\d{2}|\d{4})$/);
  if (match) {
    const months = {
      jan: 1, january: 1, feb: 2, february: 2, mar: 3, march: 3,
      apr: 4, april: 4, may: 5, jun: 6, june: 6, jul: 7, july: 7,
      aug: 8, august: 8, sep: 9, sept: 9, september: 9, oct: 10, october: 10,
      nov: 11, november: 11, dec: 12, december: 12
    };
    const month = months[match[2].toLowerCase()];
    if (month) {
      const year = match[3].length === 2 ? 2000 + Number(match[3]) : Number(match[3]);
      return new Date(Date.UTC(year, month - 1, Number(match[1])));
    }
  }
  return null;
}

function yesNo(value) {
  const string = text(value).toUpperCase();
  if (string === 'Y' || string === 'YES') return 'Yes';
  if (string === 'N' || string === 'NO') return 'No';
  return text(value);
}

function invoiceType(value) {
  const code = text(value).toUpperCase();
  if (code === 'R') return 'Regular';
  if (code === 'SEZ') return 'SEZ';
  if (code === 'DE') return 'Deemed Export';
  if (code === 'IMP') return 'Import';
  if (code === 'C') return 'Credit Note';
  if (code === 'D') return 'Debit Note';
  return code || '';
}

function noteType(value) {
  return text(value).toUpperCase() === 'D' ? 'Debit Note' : 'Credit Note';
}

function statusOf(document, rejected = false) {
  if (rejected) return 'Rejected';
  const ims = text(document?.imsStatus || document?.ims_status || document?.imsact || document?.ims_action).toUpperCase();
  if (['R', 'RJ', 'REJ', 'REJECTED'].includes(ims)) return 'Rejected';
  if (['P', 'PENDING', 'PEN'].includes(ims)) return 'Pending';
  if (['A', 'AC', 'ACCEPTED'].includes(ims)) return 'Accepted';
  const available = text(document?.itcavl || document?.itc_avl).toUpperCase();
  if (available === 'N' || available === 'NO') return 'ITC Not Available';
  if (available === 'Y' || available === 'YES') return 'ITC Available';
  return 'Not specified';
}

function itcAvailability(document) {
  const value = yesNo(document?.itcavl ?? document?.itc_avl ?? document?.itcEligibility ?? '');
  return value;
}

function flagsText(object) {
  const parts = [];
  if (object?.cfs !== undefined && object.cfs !== '') parts.push('cfs=' + text(object.cfs));
  if (object?.cfs3b !== undefined && object.cfs3b !== '') parts.push('cfs3b=' + text(object.cfs3b));
  if (object?.updby !== undefined && object.updby !== '') parts.push('updby=' + text(object.updby));
  if (object?.diff_percent !== undefined && object.diff_percent !== '') {
    parts.push('diff=' + text(object.diff_percent));
  }
  return parts.join('; ');
}

function sumItems(items) {
  let taxable = 0;
  let igst = 0;
  let cgst = 0;
  let sgst = 0;
  let cess = 0;
  for (const raw of asArray(items)) {
    if (!raw || typeof raw !== 'object') continue;
    const detail = raw.itm_det && typeof raw.itm_det === 'object' ? raw.itm_det : raw;
    taxable = round2(taxable + amount(detail.txval ?? detail.taxableValue));
    igst = round2(igst + amount(detail.iamt ?? detail.igst ?? detail.integratedTax));
    cgst = round2(cgst + amount(detail.camt ?? detail.cgst ?? detail.centralTax));
    sgst = round2(sgst + amount(detail.samt ?? detail.sgst ?? detail.stateTax));
    cess = round2(cess + amount(detail.csamt ?? detail.cess));
  }
  return { taxable, igst, cgst, sgst, cess };
}

function documentTax(document) {
  const items = sumItems(document?.itms || document?.items || document?.itemList);
  const itemCount = asArray(document?.itms || document?.items || document?.itemList).length;
  const direct = {
    taxable: amount(document?.txval ?? document?.taxableValue ?? document?.taxable),
    igst: amount(document?.igst ?? document?.iamt ?? document?.integratedTax),
    cgst: amount(document?.cgst ?? document?.camt ?? document?.centralTax),
    sgst: amount(document?.sgst ?? document?.samt ?? document?.stateTax),
    cess: amount(document?.cess ?? document?.csamt)
  };
  const taxes = itemCount ? items : direct;
  const value = hasNumber(document?.val ?? document?.value)
    ? round2(amount(document?.val ?? document?.value))
    : round2(taxes.taxable + taxes.igst + taxes.cgst + taxes.sgst + taxes.cess);
  return {
    ...taxes,
    taxes: round2(taxes.igst + taxes.cgst + taxes.sgst + taxes.cess),
    value
  };
}

function baseRow(meta) {
  return {
    month: monthLabel(meta.period),
    period: meta.period,
    fy: fyFromPeriod(meta.period),
    generatedOn: meta.generatedOn || '',
    sourceName: meta.source?.jsonName || meta.source?.zipName || ''
  };
}

function pushIssue(collection, severity, code, message, details = {}) {
  if (!collection || collection.length >= GSTR2B_MAX_ISSUES) return;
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

function supplierName(group, names) {
  const direct = text(group?.trdnm || group?.tradeName || group?.trade_name || group?.lgnm);
  if (direct) return direct;
  return names.get(text(group?.ctin).toUpperCase()) || '';
}

function documentNumber(document) {
  return text(first(
    document?.inum, document?.docnum, document?.doc_num, document?.docno,
    document?.ntnum, document?.nt_num, document?.benum, document?.boenum,
    document?.boe_num
  ));
}

function documentDate(document) {
  return parseDate(first(
    document?.dt, document?.idt, document?.docdt, document?.doc_dt,
    document?.nt_dt, document?.nedt, document?.bedt, document?.boe_dt,
    document?.date
  ));
}

function first(...values) {
  for (const value of values) {
    if (value !== undefined && value !== null && text(value) !== '') return value;
  }
  return '';
}

function supplierPeriod(group) {
  return text(first(group?.supprd, group?.supplierPeriod, group?.flpr, group?.flprdr1, group?.period));
}

function supplierFiledDate(group, document) {
  return parseDate(first(
    document?.fldt, document?.supfildt, document?.filingDate,
    group?.supfildt, group?.fldtr1, group?.filingDate
  ));
}

function normalizeDocumentRow(document, group, meta, section, names, rejected = false) {
  const tax = documentTax(document);
  const status = statusOf(document, rejected);
  return {
    ...baseRow(meta),
    section,
    supplierGstin: text(first(group?.ctin, group?.stin, group?.etin)),
    supplierName: supplierName(group, names),
    documentNo: documentNumber(document),
    documentDate: documentDate(document),
    documentType: invoiceType(first(document?.typ, document?.inv_typ, document?.doctyp, document?.doc_typ)),
    documentValue: tax.value,
    placeOfSupply: text(document?.pos),
    reverseCharge: yesNo(document?.rev ?? document?.rchrg),
    taxable: tax.taxable,
    igst: tax.igst,
    cgst: tax.cgst,
    sgst: tax.sgst,
    cess: tax.cess,
    itcAvailability: itcAvailability(document),
    reason: text(document?.rsn || document?.reason),
    imsStatus: text(document?.imsStatus || document?.ims_status || document?.imsact || document?.ims_action),
    imsRemarks: text(document?.imsRemarks || document?.ims_remarks || document?.remarks),
    supplierPeriod: supplierPeriod(group),
    supplierFiledDate: supplierFiledDate(group, document),
    source: text(document?.srctyp || document?.source),
    irn: text(document?.irn),
    irnDate: parseDate(document?.irngendate || document?.irndt),
    status,
    rejected,
    flags: flagsText(document)
  };
}

function itemRows(document, row, meta) {
  const items = asArray(document?.itms || document?.items || document?.itemList);
  return items.map((raw, index) => {
    if (!raw || typeof raw !== 'object') return null;
    const detail = raw.itm_det && typeof raw.itm_det === 'object' ? raw.itm_det : raw;
    const taxable = round2(amount(detail.txval ?? detail.taxableValue));
    const igst = round2(amount(detail.iamt ?? detail.igst));
    const cgst = round2(amount(detail.camt ?? detail.cgst));
    const sgst = round2(amount(detail.samt ?? detail.sgst));
    const cess = round2(amount(detail.csamt ?? detail.cess));
    return {
      ...baseRow(meta),
      section: row.section,
      documentNo: row.documentNo,
      documentDate: row.documentDate,
      supplierGstin: row.supplierGstin,
      itemSr: first(raw.num, raw.item_num, raw.sl_no, index + 1),
      rate: hasNumber(detail.rt) ? amount(detail.rt) : '',
      taxable,
      igst,
      cgst,
      sgst,
      cess,
      value: round2(taxable + igst + cgst + sgst + cess)
    };
  }).filter(Boolean);
}

function collectB2b(section, meta, result, amended = false) {
  const label = amended ? 'B2BA' : 'B2B';
  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const invoices = asArray(group.inv).length ? asArray(group.inv) : (group.inum ? [group] : []);
    for (const invoice of invoices) {
      if (!invoice || typeof invoice !== 'object') continue;
      const row = normalizeDocumentRow(invoice, group, meta, label, result.supplierNames);
      row.originalDocumentNo = text(first(invoice.oinum, invoice.originalInvoiceNumber, invoice.odocnum));
      row.originalDocumentDate = parseDate(first(invoice.oidt, invoice.originalInvoiceDate, invoice.odocdt));
      row.originalDocumentValue = hasNumber(invoice.oval) ? round2(amount(invoice.oval)) : '';
      result[label === 'B2B' ? 'b2bInvoices' : 'b2baInvoices'].push(row);
      const items = itemRows(invoice, row, meta);
      result[label === 'B2B' ? 'b2bItems' : 'b2baItems'].push(...items);
      if (taxMismatch(row, invoice)) {
        pushIssue(result.issues, 'warn', 'DOCUMENT_VALUE_MISMATCH',
          'Invoice value does not match taxable value plus tax.', {
            period: meta.period, scope: label, reference: row.documentNo,
            expected: round2(row.taxable + row.igst + row.cgst + row.sgst + row.cess),
            actual: row.documentValue,
            difference: round2(row.documentValue - (row.taxable + row.igst + row.cgst + row.sgst + row.cess))
          });
      }
      checkCommon(row, meta, result, label);
    }
  }
}

function collectCdnr(section, meta, result, amended = false) {
  const label = amended ? 'CDNRA' : 'CDNR';
  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const notes = asArray(group.nt).length ? asArray(group.nt) : (group.ntnum ? [group] : (group.nt_num ? [group] : []));
    for (const note of notes) {
      if (!note || typeof note !== 'object') continue;
      const row = normalizeDocumentRow(note, group, meta, label, result.supplierNames);
      row.documentType = noteType(note.typ ?? note.ntty);
      row.noteSupplyType = text(note.suptyp || note.sply_ty);
      row.originalDocumentNo = text(first(note.ont_num, note.ontnum, note.oinum));
      row.originalDocumentDate = parseDate(first(note.ont_dt, note.ontdt, note.oidt));
      result[label === 'CDNR' ? 'cdnrNotes' : 'cdnraNotes'].push(row);
      result[label === 'CDNR' ? 'cdnrItems' : 'cdnraItems'].push(...itemRows(note, row, meta));
      checkCommon(row, meta, result, label);
    }
  }
}

function collectIsd(section, meta, result, amended = false) {
  const label = amended ? 'ISDA' : 'ISD';
  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const docs = asArray(group.doclist).length
      ? asArray(group.doclist)
      : (asArray(group.docs).length ? asArray(group.docs) : (group.docnum ? [group] : []));
    for (const doc of docs) {
      if (!doc || typeof doc !== 'object') continue;
      const row = normalizeDocumentRow(doc, group, meta, label, result.supplierNames);
      row.documentType = text(first(doc.doctyp, doc.doc_typ, doc.documentType, 'ISD'));
      row.originalDocumentNo = text(first(doc.oinum, doc.originalInvoiceNumber, doc.odocnum));
      row.originalDocumentDate = parseDate(first(doc.oidt, doc.originalInvoiceDate, doc.odocdt));
      row.isdPeriod = text(first(doc.isdprd, doc.isd_period, group.supprd));
      row.isdFiledDate = parseDate(first(doc.isdfldt, doc.isd_filed_date, group.supfildt));
      row.itcEligibility = yesNo(first(doc.itcavl, doc.itc_elig, doc.itcEligibility));
      result[label === 'ISD' ? 'isdDocs' : 'isdaDocs'].push(row);
      checkCommon(row, meta, result, label);
    }
  }
}

function collectImpg(section, meta, result, sez = false) {
  const label = sez ? 'IMPGSEZ' : 'IMPG';
  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const docs = asArray(group.inv).length
      ? asArray(group.inv)
      : (asArray(group.boe).length
        ? asArray(group.boe)
        : (asArray(group.doclist).length ? asArray(group.doclist) : (group.inum ? [group] : [])));
    for (const doc of docs) {
      if (!doc || typeof doc !== 'object') continue;
      const row = normalizeDocumentRow(doc, group, meta, label, result.supplierNames);
      row.documentType = 'Bill of Entry';
      row.portCode = text(first(doc.portcode, doc.port_code, group.portcode, group.port_code));
      row.icegateDate = parseDate(first(doc.icegatedt, doc.icegate_date, doc.icegateDate));
      row.amended = yesNo(first(doc.amd, doc.amended, doc.amend));
      result[label === 'IMPG' ? 'impgBills' : 'impgsezBills'].push(row);
      checkCommon(row, meta, result, label);
    }
  }
}

function collectEcom(section, meta, result, amended = false) {
  const label = amended ? 'ECOMA' : 'ECOM';
  for (const group of asArray(section)) {
    if (!group || typeof group !== 'object') continue;
    const invoices = asArray(group.inv).length ? asArray(group.inv) : (group.inum ? [group] : []);
    for (const invoice of invoices) {
      if (!invoice || typeof invoice !== 'object') continue;
      const row = normalizeDocumentRow(invoice, group, meta, label, result.supplierNames);
      row.operatorGstin = text(first(group.ctin, group.etin, invoice.etin));
      row.originalDocumentNo = text(first(invoice.oinum, invoice.originalInvoiceNumber));
      row.originalDocumentDate = parseDate(first(invoice.oidt, invoice.originalInvoiceDate));
      result[label === 'ECOM' ? 'ecomInvoices' : 'ecomaInvoices'].push(row);
      result[label === 'ECOM' ? 'ecomItems' : 'ecomaItems'].push(...itemRows(invoice, row, meta));
      checkCommon(row, meta, result, label);
    }
  }
}

function checkCommon(row, meta, result, label) {
  if (row.status === 'Rejected' || row.status === 'Pending') {
    result.rejected.push({ ...row, rejected: true });
  }
  if (!row.documentNo) {
    pushIssue(result.issues, 'warn', 'DOCUMENT_NO_MISSING',
      'A document has no number.', {
        period: meta.period, scope: label, reference: row.supplierGstin
      });
  }
  if (!row.documentDate) {
    pushIssue(result.issues, 'warn', 'DOCUMENT_DATE_MISSING',
      'A document has no valid date.', {
        period: meta.period, scope: label, reference: row.documentNo
      });
  }
  if (!row.supplierGstin) {
    pushIssue(result.issues, 'warn', 'SUPPLIER_GSTIN_MISSING',
      'A document has no supplier GSTIN.', {
        period: meta.period, scope: label, reference: row.documentNo
      });
  }
  if (row.taxable < 0 || row.igst < 0 || row.cgst < 0 || row.sgst < 0 || row.cess < 0) {
    pushIssue(result.issues, 'info', 'NEGATIVE_VALUE',
      'A document contains negative values. It is kept as received.', {
        period: meta.period, scope: label, reference: row.documentNo
      });
  }
}

function taxMismatch(row, document) {
  if (!hasNumber(document?.val ?? document?.value)) return false;
  const expected = round2(row.taxable + row.igst + row.cgst + row.sgst + row.cess);
  return Math.abs(round2(row.documentValue - expected)) > 1;
}

function collectItcSummary(itcsumm, meta, result) {
  if (!itcsumm || typeof itcsumm !== 'object') return;
  const hasTaxFields = (value) =>
    ['txval', 'igst', 'cgst', 'sgst', 'cess', 'iamt', 'camt', 'samt', 'csamt']
      .some((key) => hasNumber(value[key]));
  const walk = (bucket, path, value) => {
    if (!value || typeof value !== 'object' || Array.isArray(value)) return;
    const childTaxKeys = Object.keys(value).filter((key) =>
      value[key] && typeof value[key] === 'object' && !Array.isArray(value[key]) &&
      hasTaxFields(value[key])
    );
    const section = path.length ? path[path.length - 1] : bucket;
    if (hasTaxFields(value) && !childTaxKeys.length) {
      result.itcSummary.push({
        ...baseRow(meta),
        bucket: text(bucket).toLowerCase(),
        path: path.join('.'),
        section: text(section),
        taxable: amount(value.txval ?? value.taxable),
        igst: amount(value.igst ?? value.iamt),
        cgst: amount(value.cgst ?? value.camt),
        sgst: amount(value.sgst ?? value.samt),
        cess: amount(value.cess ?? value.csamt),
        source: 'Portal ITCSUMM'
      });
    }
    for (const key of Object.keys(value)) {
      if (key === 'txval' || key === 'igst' || key === 'cgst' || key === 'sgst' || key === 'cess' ||
          key === 'iamt' || key === 'camt' || key === 'samt' || key === 'csamt') continue;
      if (value[key] && typeof value[key] === 'object' && !Array.isArray(value[key])) {
        walk(bucket, [...path, key], value[key]);
      }
    }
  };
  for (const bucket of Object.keys(itcsumm)) {
    walk(bucket, [], itcsumm[bucket]);
  }
}

function collectCpSummary(cpsumm, result) {
  if (!cpsumm || typeof cpsumm !== 'object') return;
  for (const section of Object.keys(cpsumm)) {
    for (const row of asArray(cpsumm[section])) {
      if (!row || typeof row !== 'object') continue;
      result.cpSummary.push({
        section,
        supplierGstin: text(row.ctin),
        supplierName: text(row.trdnm),
        documents: amount(row.ttldocs),
        taxable: amount(row.txval),
        igst: amount(row.igst),
        cgst: amount(row.cgst),
        sgst: amount(row.sgst),
        cess: amount(row.cess),
        supplierPeriod: text(row.supprd),
        supplierFiledDate: parseDate(row.supfildt)
      });
    }
  }
}

function collectHsn(hsnsumm, meta, result) {
  if (!hsnsumm) return;
  const values = Array.isArray(hsnsumm)
    ? hsnsumm
    : (Array.isArray(hsnsumm.data) ? hsnsumm.data : (Array.isArray(hsnsumm.hsn) ? hsnsumm.hsn : []));
  for (const row of values) {
    if (!row || typeof row !== 'object') continue;
    result.hsnRows.push({
      ...baseRow(meta),
      hsn: text(first(row.hsn_sc, row.hsn, row.hsnCode)),
      description: text(row.desc || row.description),
      uqc: text(row.uqc),
      quantity: amount(row.qty),
      rate: hasNumber(row.rt) ? amount(row.rt) : '',
      taxable: amount(row.txval),
      igst: amount(row.iamt ?? row.igst),
      cgst: amount(row.camt ?? row.cgst),
      sgst: amount(row.samt ?? row.sgst),
      cess: amount(row.csamt ?? row.cess)
    });
  }
}

function collectRejected(container, meta, result) {
  if (!container || typeof container !== 'object') return;
  for (const section of Object.keys(container)) {
    const alias = section === 'eco' ? 'ECOM' : section === 'ecoa' ? 'ECOMA' : section.toUpperCase();
    const groups = asArray(container[section]);
    for (const group of groups) {
      if (!group || typeof group !== 'object') continue;
      const docs = asArray(group.inv).length
        ? asArray(group.inv)
        : (asArray(group.nt).length
          ? asArray(group.nt)
          : (asArray(group.doclist).length
            ? asArray(group.doclist)
            : (asArray(group.boe).length
              ? asArray(group.boe)
              : (group.inum || group.ntnum || group.docnum ? [group] : []))));
      for (const doc of docs) {
        if (!doc || typeof doc !== 'object') continue;
        const row = normalizeDocumentRow(doc, group, meta, alias, result.supplierNames, true);
        result.rejected.push(row);
      }
    }
  }
}

function collectOther(root, result) {
  for (const key of Object.keys(root)) {
    if (DOC_META.has(key) || SECTION_KEYS.has(key) || key === 'data') continue;
    const value = root[key];
    if (value === undefined || value === null) continue;
    pushIssue(result.issues, 'info', 'UNKNOWN_SECTION',
      'An unrecognised GSTR-2B section was preserved in Other Data.', {
        period: result.meta.period, scope: key
      });
    const records = Array.isArray(value) ? value : (typeof value === 'object' ? [value] : [{ value }]);
    records.forEach((record, index) => {
      const json = JSON.stringify(record);
      result.otherRows.push({
        ...baseRow(result.meta),
        section: key,
        record: index + 1,
        field: '',
        value: typeof record === 'object' ? '' : record,
        raw: json.length > 12000 ? json.slice(0, 12000) : json
      });
    });
  }
}

/**
 * Normalize one GSTR-2B JSON object.
 *
 * @param {object|string} payload
 * @param {{period?: string, source?: object}} [options]
 * @returns {object|null}
 */
export function normalizeGstr2bReturn(payload, options = {}) {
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
      (root.data.docdata || root.data.rtnprd || root.data.gstin)) {
    root = root.data;
  }

  const period = /^\d{6}$/.test(text(root.rtnprd))
    ? text(root.rtnprd)
    : (/^\d{6}$/.test(text(root.fp)) ? text(root.fp) : text(options.period));
  const meta = {
    gstin: text(root.gstin).toUpperCase(),
    period,
    generatedOn: parseDate(root.gendt),
    generatedOnText: text(root.gendt),
    version: text(root.version),
    source: options.source || {}
  };

  const result = {
    meta,
    issues: [],
    b2bInvoices: [], b2bItems: [],
    b2baInvoices: [], b2baItems: [],
    cdnrNotes: [], cdnrItems: [],
    cdnraNotes: [], cdnraItems: [],
    isdDocs: [], isdaDocs: [],
    impgBills: [], impgsezBills: [],
    ecomInvoices: [], ecomItems: [],
    ecomaInvoices: [], ecomaItems: [],
    rejected: [],
    itcSummary: [],
    cpSummary: [],
    hsnRows: [],
    otherRows: [],
    supplierNames: new Map()
  };

  const docdata = root.docdata && typeof root.docdata === 'object' ? root.docdata : root;
  collectCpSummary(root.cpsumm, result);
  for (const row of result.cpSummary) {
    if (row.supplierGstin && row.supplierName) {
      result.supplierNames.set(row.supplierGstin.toUpperCase(), row.supplierName);
    }
  }

  if (!meta.gstin) {
    pushIssue(result.issues, 'error', 'GSTIN_MISSING',
      'The GSTR-2B JSON does not contain a GSTIN.', { period });
  }
  if (!meta.period) {
    pushIssue(result.issues, 'error', 'PERIOD_MISSING',
      'The GSTR-2B JSON does not contain a return period.', { scope: 'GSTR-2B' });
  }
  if (!meta.generatedOn) {
    pushIssue(result.issues, 'warn', 'GENERATED_DATE_MISSING',
      'The GSTR-2B JSON does not contain a valid generation date.', { period });
  }

  collectB2b(docdata.b2b, meta, result, false);
  collectB2b(docdata.b2ba, meta, result, true);
  collectCdnr(docdata.cdnr || docdata.cdn, meta, result, false);
  collectCdnr(docdata.cdnra, meta, result, true);
  collectIsd(docdata.isd, meta, result, false);
  collectIsd(docdata.isda, meta, result, true);
  collectImpg(docdata.impg, meta, result, false);
  collectImpg(docdata.impgsez, meta, result, true);
  collectEcom(docdata.ecom || docdata.eco, meta, result, false);
  collectEcom(docdata.ecoma || docdata.ecoa, meta, result, true);
  collectItcSummary(root.itcsumm, meta, result);
  collectHsn(root.hsnsumm, meta, result);
  collectRejected(root.docdataRej, meta, result);
  collectOther(root, result);

  for (const row of result.b2bInvoices) {
    if (!row.itcAvailability) {
      pushIssue(result.issues, 'warn', 'ITC_STATUS_MISSING',
        'A B2B invoice has no ITC availability flag.', {
          period: meta.period, scope: 'B2B', reference: row.documentNo
        });
    }
  }

  return result;
}

/**
 * Read GSTR-2B returns from user-selected local files.
 *
 * Accepts File objects or {name, bytes}; ZIPs are unpacked.
 */
export async function readGstr2bFiles(files, options = {}) {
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
      const root = payload && payload.data && typeof payload.data === 'object'
        ? payload.data
        : payload;
      const has2bMarker = Boolean(
        root && (root.docdata || root.cpsumm || root.itcsumm || root.rtnprd || root.gendt)
      );
      const gstr1Only = ['b2cs', 'b2csa', 'cdnur', 'cdnura', 'exp', 'expa', 'at', 'ata',
        'txp', 'txpd', 'doc_issue', 'nil'].some((key) => root && key in root);
      if (!has2bMarker && gstr1Only) {
        throw new Error('This looks like a GSTR-1 JSON, not GSTR-2B. Use Convert GSTR-1 instead.');
      }
      const ret = normalizeGstr2bReturn(payload, { source });
      if (!ret) throw new Error('The file does not contain a GSTR-2B JSON object.');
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
    result.value = round2(result.value + amount(row.documentValue ?? row.value));
  }
  result.taxes = round2(result.igst + result.cgst + result.sgst + result.cess);
  return result;
}

function bucketDocuments(ret) {
  return [
    ...(ret?.b2bInvoices || []), ...(ret?.b2baInvoices || []),
    ...(ret?.cdnrNotes || []), ...(ret?.cdnraNotes || []),
    ...(ret?.isdDocs || []), ...(ret?.isdaDocs || []),
    ...(ret?.impgBills || []), ...(ret?.impgsezBills || []),
    ...(ret?.ecomInvoices || []), ...(ret?.ecomaInvoices || []),
    ...(ret?.rejected || [])
  ];
}

function computedBucketTax(ret, bucket) {
  const rows = bucketDocuments(ret).filter((row) => {
    if (bucket === 'ITC Rejected') {
      return row.rejected || row.status === 'Rejected' || row.status === 'Pending';
    }
    if (bucket === 'ITC Not Available') return row.status === 'ITC Not Available';
    return row.status === 'ITC Available';
  });
  return round2(rows.reduce((total, row) =>
    total + amount(row.igst) + amount(row.cgst) + amount(row.sgst) + amount(row.cess), 0));
}

function signedStats(rows) {
  return stats(rows.map((row) => {
    const sign = text(row.documentType).toLowerCase().includes('credit') ? -1 : 1;
    return {
      ...row,
      taxable: amount(row.taxable) * sign,
      igst: amount(row.igst) * sign,
      cgst: amount(row.cgst) * sign,
      sgst: amount(row.sgst) * sign,
      cess: amount(row.cess) * sign,
      documentValue: amount(row.documentValue) * sign
    };
  }));
}

function sumField(rows, key) {
  return round2(rows.reduce((total, row) => total + amount(row[key]), 0));
}

function aggregateSuppliers(rows) {
  const map = new Map();
  for (const row of rows) {
    const key = text(row.supplierGstin) || text(row.supplierName) || 'UNKNOWN';
    if (!map.has(key)) {
      map.set(key, {
        section: row.section || '',
        supplierGstin: text(row.supplierGstin),
        supplierName: text(row.supplierName),
        documents: 0,
        taxable: 0,
        igst: 0,
        cgst: 0,
        sgst: 0,
        cess: 0,
        supplierPeriod: '',
        supplierFiledDate: null
      });
    }
    const target = map.get(key);
    target.documents = round2(target.documents + amount(row.documents));
    target.taxable = round2(target.taxable + amount(row.taxable));
    target.igst = round2(target.igst + amount(row.igst));
    target.cgst = round2(target.cgst + amount(row.cgst));
    target.sgst = round2(target.sgst + amount(row.sgst));
    target.cess = round2(target.cess + amount(row.cess));
    if (!target.supplierName && row.supplierName) target.supplierName = row.supplierName;
    if (row.supplierPeriod) {
      const periods = target.supplierPeriod ? target.supplierPeriod.split(' / ') : [];
      if (!periods.includes(row.supplierPeriod)) periods.push(row.supplierPeriod);
      target.supplierPeriod = periods.slice(-3).join(' / ');
    }
    if (row.supplierFiledDate instanceof Date &&
        (!target.supplierFiledDate || row.supplierFiledDate > target.supplierFiledDate)) {
      target.supplierFiledDate = row.supplierFiledDate;
    }
  }
  return [...map.values()].sort((left, right) =>
    text(left.supplierGstin).localeCompare(text(right.supplierGstin)));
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
  if (periodItems.length === 1) return 'GSTR-2B - PERIOD SUMMARY';
  const fys = [...new Set(periodItems.map((item) => item.fy))];
  if (fys.length === 1 && periodItems.length === 12) return 'GSTR-2B - ANNUAL SUMMARY';
  return 'GSTR-2B - RANGE SUMMARY';
}

function bucketLabel(bucket) {
  const value = text(bucket).toLowerCase();
  if (value.includes('not')) return 'ITC Not Available';
  if (value.includes('rej')) return 'ITC Rejected';
  return 'ITC Available';
}

function itcTitle(bucket) {
  const label = bucketLabel(bucket);
  return label === 'ITC Available' ? 'ITC Available' : label;
}

function issueKey(issue) {
  return [issue.severity, issue.period, issue.scope, issue.reference, issue.code, issue.issue].join('|');
}

function addIssue(target, issue) {
  if (!issue || target.length >= GSTR2B_MAX_ISSUES) return;
  const key = issueKey(issue);
  if (target.some((item) => issueKey(item) === key)) return;
  target.push(issue);
}

/**
 * Build the GSTR-2B workbook model consumed by lib/xlsx.js.
 */
export function buildGstr2bWorkbook(options = {}) {
  const periodItems = normalizePeriods(options.periods);
  if (!periodItems.length) throw new Error('Choose at least one GSTR-2B period.');
  const gstin = text(options.gstin).toUpperCase() || 'GSTIN';
  const returns = Array.isArray(options.returns) ? options.returns.filter(Boolean) : [];
  const generatedAt = options.generatedAt instanceof Date ? options.generatedAt : new Date();
  const application = text(options.application) || 'GST Return Kit';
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
    if (!period) {
      addIssue(issues, {
        severity: 'Error', code: 'PERIOD_MISSING',
        issue: 'A GSTR-2B return had no period and was skipped.',
        period: '', fy: '', scope: 'GSTR-2B', reference: ret.meta?.gstin || '',
        expected: '', actual: '', difference: ''
      });
      continue;
    }
    if (byPeriod.has(period)) {
      addIssue(issues, {
        severity: 'Error', code: 'DUPLICATE_PERIOD',
        issue: 'More than one GSTR-2B JSON was supplied for this period; the first was used.',
        period, fy: fyFromPeriod(period), scope: 'Period', reference: period,
        expected: 'One return per period', actual: 'Duplicate', difference: ''
      });
      continue;
    }
    byPeriod.set(period, ret);
    if (ret.meta?.gstin && ret.meta.gstin !== gstin) {
      addIssue(issues, {
        severity: 'Error', code: 'GSTIN_MISMATCH',
        issue: 'A GSTR-2B return belongs to a different GSTIN.',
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
        issue: 'No GSTR-2B JSON was available for this period.',
        period: item.period, fy: item.fy, scope: 'Period', reference: item.label,
        expected: 'Return data', actual: 'Not available', difference: ''
      });
    }
  }

  const ordered = periodItems.map((item) => byPeriod.get(item.period)).filter(Boolean);
  const data = {
    b2bInvoices: [], b2bItems: [], b2baInvoices: [], b2baItems: [],
    cdnrNotes: [], cdnrItems: [], cdnraNotes: [], cdnraItems: [],
    isdDocs: [], isdaDocs: [], impgBills: [], impgsezBills: [],
    ecomInvoices: [], ecomItems: [], ecomaInvoices: [], ecomaItems: [],
    rejected: [], itcSummary: [], cpSummary: [], hsnRows: [], otherRows: []
  };
  for (const ret of ordered) {
    for (const key of Object.keys(data)) {
      if (Array.isArray(ret[key])) data[key].push(...ret[key]);
    }
  }

  const cpDetailMap = {
    b2b: data.b2bInvoices,
    b2ba: data.b2baInvoices,
    cdnr: data.cdnrNotes,
    cdnra: data.cdnraNotes,
    isd: data.isdDocs,
    isda: data.isdaDocs,
    impg: data.impgBills,
    impgsez: data.impgsezBills,
    ecom: data.ecomInvoices,
    eco: data.ecomInvoices,
    ecoma: data.ecomaInvoices,
    ecoa: data.ecomaInvoices
  };
  const cpSections = new Set(data.cpSummary.map((row) => text(row.section).toLowerCase()));
  for (const sectionKey of cpSections) {
    const cpRows = data.cpSummary.filter((row) => text(row.section).toLowerCase() === sectionKey);
    const detailRows = cpDetailMap[sectionKey];
    if (!detailRows) continue;
    const cpTaxable = sumField(cpRows, 'taxable');
    const detailTaxable = sumField(detailRows, 'taxable');
    const difference = round2(cpTaxable - detailTaxable);
    if (Math.abs(difference) > 1) {
      addIssue(issues, {
        severity: 'Warning', code: 'CPSUMM_MISMATCH',
        issue: 'The portal supplier summary total does not match the detail rows.',
        period: '', fy: '', scope: 'CPSUMM', reference: sectionKey.toUpperCase(),
        expected: cpTaxable, actual: detailTaxable, difference
      });
    }
  }

  const periodRows = periodItems.map((item) => {
    const ret = byPeriod.get(item.period);
    const b2b = stats(ret?.b2bInvoices || []);
    const cdnr = signedStats(ret?.cdnrNotes || []);
    const isd = stats(ret?.isdDocs || []);
    const impg = stats(ret?.impgBills || []);
    const impgsez = stats(ret?.impgsezBills || []);
    const ecom = stats(ret?.ecomInvoices || []);
    const itcAvailable = (ret?.itcSummary || []).filter((row) => bucketLabel(row.bucket) === 'ITC Available');
    const itcNot = (ret?.itcSummary || []).filter((row) => bucketLabel(row.bucket) === 'ITC Not Available');
    const itcRej = (ret?.itcSummary || []).filter((row) => bucketLabel(row.bucket) === 'ITC Rejected');
    const bucketTax = (rows, bucket) => rows.length
      ? round2(rows.reduce((total, row) => total + row.igst + row.cgst + row.sgst + row.cess, 0))
      : computedBucketTax(ret, bucket);
    const periodIssues = issues.filter((issue) => issue.period === item.period);
    return {
      month: item.label,
      period: item.period,
      fy: item.fy,
      generatedOn: ret?.meta?.generatedOn || '',
      status: ret ? 'Available' : 'Not available',
      b2bSuppliers: new Set((ret?.b2bInvoices || []).map((row) => row.supplierGstin)).size,
      b2bInvoices: b2b.count,
      b2bTaxable: b2b.taxable,
      b2bIgst: b2b.igst,
      b2bCgst: b2b.cgst,
      b2bSgst: b2b.sgst,
      b2bCess: b2b.cess,
      b2bValue: b2b.value,
      cdnrNotes: cdnr.count,
      cdnrTaxable: cdnr.taxable,
      cdnrTax: cdnr.taxes,
      isdDocs: isd.count,
      isdTax: isd.taxes,
      impgBills: impg.count,
      impgTax: impg.taxes,
      impgsezBills: impgsez.count,
      impgsezTax: impgsez.taxes,
      ecomDocs: ecom.count,
      ecomTax: ecom.taxes,
      totalTaxable: round2(b2b.taxable + cdnr.taxable + isd.taxable + impg.taxable + impgsez.taxable + ecom.taxable),
      totalTax: round2(b2b.taxes + cdnr.taxes + isd.taxes + impg.taxes + impgsez.taxes + ecom.taxes),
      itcAvailable: bucketTax(itcAvailable, 'ITC Available'),
      itcNotAvailable: bucketTax(itcNot, 'ITC Not Available'),
      itcRejected: bucketTax(itcRej, 'ITC Rejected'),
      rejectedDocs: (ret?.rejected || []).length,
      warnings: periodIssues.length
    };
  });

  const summaryFields = [
    'b2bSuppliers', 'b2bInvoices', 'b2bTaxable', 'b2bIgst', 'b2bCgst', 'b2bSgst',
    'b2bCess', 'b2bValue', 'cdnrNotes', 'cdnrTaxable', 'cdnrTax', 'isdDocs',
    'isdTax', 'impgBills', 'impgTax', 'impgsezBills', 'impgsezTax', 'ecomDocs',
    'ecomTax', 'totalTaxable', 'totalTax', 'itcAvailable', 'itcNotAvailable',
    'itcRejected', 'rejectedDocs'
  ];
  const grand = {};
  for (const field of summaryFields) {
    grand[field] = round2(periodRows.reduce((total, row) => total + amount(row[field]), 0));
  }
  grand.b2bSuppliers = new Set(
    data.b2bInvoices.map((row) => text(row.supplierGstin)).filter(Boolean)
  ).size;
  grand.warnings = issues.length;

  const summaryColumns = [
    column('month', 'Month', 14, 'text', false),
    column('period', 'Period', 10, 'text', false),
    column('fy', 'FY', 10, 'text', false),
    column('status', 'Status', 13, 'text', false),
    column('generatedOn', 'Generated On', 12, 'date', false),
    column('b2bSuppliers', 'B2B Suppliers', 11, 'int'),
    column('b2bInvoices', 'B2B Invoices', 11, 'int'),
    column('b2bTaxable', 'B2B Taxable', 15, 'money'),
    column('b2bIgst', 'B2B IGST', 11, 'money'),
    column('b2bCgst', 'B2B CGST', 11, 'money'),
    column('b2bSgst', 'B2B SGST', 11, 'money'),
    column('b2bCess', 'B2B Cess', 9, 'money'),
    column('b2bValue', 'B2B Invoice Value', 15, 'money'),
    column('cdnrNotes', 'CDNR Notes', 10, 'int'),
    column('cdnrTaxable', 'CDNR Taxable (net)', 14, 'money'),
    column('cdnrTax', 'CDNR Tax (net)', 13, 'money'),
    column('isdDocs', 'ISD Docs', 9, 'int'),
    column('isdTax', 'ISD Tax', 12, 'money'),
    column('impgBills', 'IMPG Bills', 10, 'int'),
    column('impgTax', 'IMPG Tax', 12, 'money'),
    column('impgsezBills', 'IMPGSEZ Bills', 11, 'int'),
    column('impgsezTax', 'IMPGSEZ Tax', 12, 'money'),
    column('ecomDocs', 'ECOM Docs', 10, 'int'),
    column('ecomTax', 'ECOM Tax', 12, 'money'),
    column('totalTaxable', 'Total Taxable', 15, 'money'),
    column('totalTax', 'Total Tax', 13, 'money'),
    column('itcAvailable', 'ITC Available', 13, 'money'),
    column('itcNotAvailable', 'ITC Not Available', 14, 'money'),
    column('itcRejected', 'ITC Rejected', 13, 'money'),
    column('rejectedDocs', 'Rejected Docs', 10, 'int'),
    column('warnings', 'Warnings', 9, 'int')
  ];

  const summaryRows = [];
  const distinctFys = [...new Set(periodRows.map((row) => row.fy))];
  const multipleFys = distinctFys.length > 1;
  let currentFy = '';
  let group = [];
  const flush = () => {
    if (!group.length) return;
    const subtotal = {};
    for (const field of summaryFields) {
      subtotal[field] = round2(group.reduce((total, row) => total + amount(row[field]), 0));
    }
    subtotal.b2bSuppliers = new Set(
      data.b2bInvoices
        .filter((row) => row.fy === currentFy)
        .map((row) => text(row.supplierGstin))
        .filter(Boolean)
    ).size;
    summaryRows.push({
      style: 'subtotal',
      cells: [
        'FY ' + currentFy + ' total', '', currentFy, '', '',
        subtotal.b2bSuppliers, subtotal.b2bInvoices, subtotal.b2bTaxable,
        subtotal.b2bIgst, subtotal.b2bCgst, subtotal.b2bSgst, subtotal.b2bCess,
        subtotal.b2bValue, subtotal.cdnrNotes, subtotal.cdnrTaxable, subtotal.cdnrTax,
        subtotal.isdDocs, subtotal.isdTax, subtotal.impgBills, subtotal.impgTax,
        subtotal.impgsezBills, subtotal.impgsezTax, subtotal.ecomDocs, subtotal.ecomTax,
        subtotal.totalTaxable, subtotal.totalTax, subtotal.itcAvailable,
        subtotal.itcNotAvailable, subtotal.itcRejected, subtotal.rejectedDocs,
        subtotal.warnings
      ]
    });
    group = [];
  };
  for (const row of periodRows) {
    if (multipleFys && currentFy && row.fy !== currentFy) flush();
    currentFy = row.fy;
    if (multipleFys) group.push(row);
    summaryRows.push({
      style: row.status === 'Available' ? 'body' : 'muted',
      cells: [
        row.month, row.period, row.fy,
        { v: row.status, tone: row.status === 'Available' ? 'success' : 'muted' },
        row.generatedOn || '', row.b2bSuppliers, row.b2bInvoices, row.b2bTaxable,
        row.b2bIgst, row.b2bCgst, row.b2bSgst, row.b2bCess, row.b2bValue,
        row.cdnrNotes, row.cdnrTaxable, row.cdnrTax, row.isdDocs, row.isdTax,
        row.impgBills, row.impgTax, row.impgsezBills, row.impgsezTax,
        row.ecomDocs, row.ecomTax, row.totalTaxable, row.totalTax,
        row.itcAvailable, row.itcNotAvailable, row.itcRejected, row.rejectedDocs,
        row.warnings
      ]
    });
  }
  if (multipleFys) flush();
  summaryRows.push({
    style: 'total',
    cells: [
      multipleFys ? 'GRAND TOTAL – ' + periodItems.length + ' periods'
        : 'TOTAL - FY ' + (distinctFys[0] || ''),
      '', '', '', '', grand.b2bSuppliers, grand.b2bInvoices, grand.b2bTaxable,
      grand.b2bIgst, grand.b2bCgst, grand.b2bSgst, grand.b2bCess, grand.b2bValue,
      grand.cdnrNotes, grand.cdnrTaxable, grand.cdnrTax, grand.isdDocs, grand.isdTax,
      grand.impgBills, grand.impgTax, grand.impgsezBills, grand.impgsezTax,
      grand.ecomDocs, grand.ecomTax, grand.totalTaxable, grand.totalTax,
      grand.itcAvailable, grand.itcNotAvailable, grand.itcRejected,
      grand.rejectedDocs, grand.warnings
    ]
  });

  const sectionStats = [
    { label: 'B2B invoices', table: '2B B2B', stats: stats(data.b2bInvoices) },
    { label: 'B2BA amendments', table: '2B B2BA', stats: stats(data.b2baInvoices) },
    { label: 'CDNR notes', table: '2B CDNR', stats: signedStats(data.cdnrNotes) },
    { label: 'CDNRA amendments', table: '2B CDNRA', stats: signedStats(data.cdnraNotes) },
    { label: 'ISD credits', table: '2B ISD', stats: stats(data.isdDocs) },
    { label: 'ISDA amendments', table: '2B ISDA', stats: stats(data.isdaDocs) },
    { label: 'IMPG imports', table: '2B IMPG', stats: stats(data.impgBills) },
    { label: 'IMPGSEZ imports', table: '2B IMPGSEZ', stats: stats(data.impgsezBills) },
    { label: 'ECOM documents', table: '2B ECOM', stats: stats(data.ecomInvoices) },
    { label: 'ECOMA amendments', table: '2B ECOMA', stats: stats(data.ecomaInvoices) },
    { label: 'HSN summary', table: '2B HSN', stats: stats(data.hsnRows) },
    { label: 'Rejected / pending', table: 'IMS / 2B Rejected', stats: stats(data.rejected) }
  ];
  summaryRows.push({ cells: [{ v: 'SECTION-WISE TOTALS', span: 31, s: 'section' }] });
  summaryRows.push({
    cells: [
      { v: 'Section', s: 'subheader' }, { v: 'Reference', s: 'subheader' },
      { v: 'Records', s: 'subheader' }, { v: 'Taxable', s: 'subheader' },
      { v: 'IGST', s: 'subheader' }, { v: 'CGST', s: 'subheader' },
      { v: 'SGST', s: 'subheader' }, { v: 'Cess', s: 'subheader' },
      { v: 'Value', s: 'subheader' }
    ]
  });
  for (const section of sectionStats) {
    summaryRows.push({
      cells: [
        section.label, section.table,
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

  const portalItc = (bucket) => round2((data.itcSummary || [])
    .filter((row) => bucketLabel(row.bucket) === bucket)
    .reduce((total, row) => total + row.igst + row.cgst + row.sgst + row.cess, 0));
  const computedItc = (bucket) => {
    const rows = [
      ...data.b2bInvoices,
      ...data.b2baInvoices,
      ...data.cdnrNotes,
      ...data.cdnraNotes,
      ...data.isdDocs,
      ...data.isdaDocs,
      ...data.impgBills,
      ...data.impgsezBills,
      ...data.ecomInvoices,
      ...data.ecomaInvoices
    ];
    const filtered = rows.filter((row) => {
      if (bucket === 'ITC Rejected') return row.rejected || row.status === 'Rejected' || row.status === 'Pending';
      if (bucket === 'ITC Not Available') return row.status === 'ITC Not Available';
      return row.status === 'ITC Available';
    });
    return round2(filtered.reduce((total, row) => total + row.igst + row.cgst + row.sgst + row.cess, 0));
  };
  summaryRows.push({ cells: [{ v: 'RECONCILIATION CHECKS', span: 31, s: 'section' }] });
  summaryRows.push({
    cells: [
      { v: 'Check', s: 'subheader' }, { v: 'Portal', s: 'subheader' },
      { v: 'Computed', s: 'subheader' }, { v: 'Difference', s: 'subheader' },
      { v: 'Status', s: 'subheader' }
    ]
  });
  for (const bucket of ['ITC Available', 'ITC Not Available', 'ITC Rejected']) {
    const portal = portalItc(bucket);
    const computed = computedItc(bucket);
    const difference = round2(portal - computed);
    summaryRows.push({
      cells: [
        bucket, { v: portal, s: 'money' }, { v: computed, s: 'money' },
        { v: difference, s: 'money' },
        Math.abs(difference) <= 1
          ? { v: 'OK', tone: 'success' }
          : { v: 'Review', tone: 'warn' }
      ]
    });
  }
  summaryRows.push({
    cells: [
      'Selected periods vs returns available',
      { v: periodItems.length, s: 'int' },
      { v: ordered.length, s: 'int' },
      { v: periodItems.length - ordered.length, s: 'int' },
      ordered.length === periodItems.length
        ? { v: 'OK', tone: 'success' } : { v: 'Review', tone: 'warn' }
    ]
  });
  const cpTaxable = sumField(data.cpSummary, 'taxable');
  const cpDetailTaxable = round2(
    stats(data.b2bInvoices).taxable + stats(data.b2baInvoices).taxable +
    stats(data.cdnrNotes).taxable + stats(data.cdnraNotes).taxable +
    stats(data.isdDocs).taxable + stats(data.isdaDocs).taxable +
    stats(data.impgBills).taxable + stats(data.impgsezBills).taxable +
    stats(data.ecomInvoices).taxable + stats(data.ecomaInvoices).taxable
  );
  const cpDifference = round2(cpTaxable - cpDetailTaxable);
  summaryRows.push({
    cells: [
      'CPSUMM taxable vs detail documents',
      { v: cpTaxable, s: 'money' },
      { v: cpDetailTaxable, s: 'money' },
      { v: cpDifference, s: 'money' },
      Math.abs(cpDifference) <= 1
        ? { v: 'OK', tone: 'success' } : { v: 'Review', tone: 'warn' }
    ]
  });

  summaryRows.push({ cells: [{ v: 'Notes', span: 31, s: 'section' }] });
  const notes = [
    '1. Amounts are taken as reported in GSTR-2B. No re-computation or netting is applied to detail sheets.',
    '2. ITC Available / Not Available / Rejected follow the document ITC flag and IMS status; the portal itcsumm is shown beside computed totals.',
    '3. B2BA, CDNRA, ISDA and ECOMA are amendments and are not added into the original section totals.',
    '4. Credit notes are shown as reported in detail sheets; the Summary nets their effect.',
    '5. Rejected & Pending includes docdataRej and documents whose IMS status is rejected or pending.',
    '6. Supplier names come from the JSON (trdnm / cpsumm). They are never invented.',
    '7. A period with no GSTR-2B JSON is shown as Not available and listed in Data Quality & Checks.',
    '8. This workbook was generated locally by GST Return Kit. No data was uploaded.'
  ];
  notes.forEach((note) => {
    summaryRows.push({
      height: note.length > 120 ? 30 : 15,
      cells: [{ v: note, span: 31, s: 'note' }]
    });
  });

  const summarySheet = {
    name: 'Summary',
    title: summaryTitle(periodItems),
    subtitle: subtitleFor(gstin, periodItems,
      'Source: ' + ordered.length + ' of ' + periodItems.length + ' GSTR-2B returns'),
    columns: summaryColumns,
    rows: summaryRows,
    freeze: true,
    autoFilter: false,
    landscape: true
  };

  const sheets = [summarySheet];

  const itcColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('bucketLabel', 'ITC Bucket', 15, 'text', false),
    column('path', 'Portal Category', 38, 'text', false),
    column('section', 'Section', 18, 'text', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 12, 'money'),
    column('cgst', 'CGST', 12, 'money'),
    column('sgst', 'SGST', 12, 'money'),
    column('cess', 'Cess', 10, 'money'),
    column('source', 'Source', 16, 'text', false)
  ];
  const detailDocs = [
    ...data.b2bInvoices, ...data.b2baInvoices, ...data.cdnrNotes, ...data.cdnraNotes,
    ...data.isdDocs, ...data.isdaDocs, ...data.impgBills, ...data.impgsezBills,
    ...data.ecomInvoices, ...data.ecomaInvoices, ...data.rejected
  ];
  const computedItcRow = (bucket) => {
    const rows = detailDocs.filter((row) => {
      if (bucket === 'ITC Rejected') return row.rejected || row.status === 'Rejected' || row.status === 'Pending';
      if (bucket === 'ITC Not Available') return row.status === 'ITC Not Available';
      return row.status === 'ITC Available';
    });
    return {
      bucketLabel: bucket,
      path: 'Computed from detail documents',
      section: 'All sections',
      taxable: sumField(rows, 'taxable'),
      igst: sumField(rows, 'igst'),
      cgst: sumField(rows, 'cgst'),
      sgst: sumField(rows, 'sgst'),
      cess: sumField(rows, 'cess'),
      source: 'Computed'
    };
  };
  for (const bucket of ['ITC Available', 'ITC Not Available', 'ITC Rejected']) {
    const rows = (data.itcSummary || [])
      .filter((row) => bucketLabel(row.bucket) === bucket)
      .map((row) => ({ ...row, bucketLabel: bucket }));
    if (!rows.length) {
      rows.push({
        bucketLabel: bucket,
        path: 'No portal ITCSUMM data supplied',
        section: '',
        taxable: 0, igst: 0, cgst: 0, sgst: 0, cess: 0,
        source: '—'
      });
      rows.push(computedItcRow(bucket));
    }
    sheets.push({
      name: itcTitle(bucket),
      title: itcTitle(bucket) + ' - portal and computed summary',
      subtitle: subtitleFor(gstin, periodItems, 'Flat view of GSTR-2B ITC summary categories'),
      titleSize: 'detail',
      columns: itcColumns,
      rows: [
        ...detailRows(rows, itcColumns),
        totalRow(itcColumns, {}, rows)
      ],
      freeze: true,
      autoFilter: true,
      landscape: true
    });
  }

  const documentColumns = [
    column('month', 'Month', 12, 'text', false),
    column('period', 'Period', 9, 'text', false),
    column('fy', 'FY', 9, 'text', false),
    column('supplierGstin', 'Supplier GSTIN', 18, 'text', false),
    column('supplierName', 'Supplier Name', 32, 'text', false),
    column('documentNo', 'Document No', 16, 'text', false),
    column('documentDate', 'Document Date', 12, 'date', false),
    column('documentType', 'Document Type', 14, 'text', false),
    column('placeOfSupply', 'POS', 6, 'text', false),
    column('reverseCharge', 'Reverse Charge', 10, 'text', false),
    column('taxable', 'Taxable Value', 15, 'money'),
    column('igst', 'IGST', 11, 'money'),
    column('cgst', 'CGST', 11, 'money'),
    column('sgst', 'SGST', 11, 'money'),
    column('cess', 'Cess', 9, 'money'),
    column('documentValue', 'Document Value', 15, 'money'),
    column('itcAvailability', 'ITC Available', 11, 'text', false),
    column('reason', 'Reason', 20, 'text', false),
    column('imsStatus', 'IMS Status', 10, 'text', false),
    column('supplierPeriod', 'GSTR-1/5 Period', 12, 'text', false),
    column('supplierFiledDate', 'Filing Date', 12, 'date', false),
    column('status', 'ITC Status', 14, 'text', false),
    column('source', 'Source', 12, 'text', false),
    column('irn', 'IRN', 28, 'text', false)
  ];

  const addDocumentSheet = (name, title, description, rows, amended = false, totals = null) => {
    if (!rows.length) return;
    const columns = amended
      ? [
        ...documentColumns.slice(0, 6),
        column('originalDocumentNo', 'Original Document No', 18, 'text', false),
        column('originalDocumentDate', 'Original Date', 12, 'date', false),
        ...documentColumns.slice(6)
      ]
      : documentColumns;
    sheets.push(makeDetailSheet({
      name,
      title,
      subtitle: subtitleFor(gstin, periodItems, description),
      columns,
      rows: sortRows(rows, 'documentDate', 'documentNo'),
      totals: totals || stats(rows)
    }));
  };

  addDocumentSheet('B2B', 'B2B - Inward supplies from registered persons',
    'One row per B2B invoice', data.b2bInvoices);
  addDocumentSheet('B2BA', 'B2BA - Amended B2B invoices',
    'Amendments to earlier B2B invoices', data.b2baInvoices, true);
  addDocumentSheet('CDNR', 'CDNR - Credit / debit notes',
    'Credit and debit notes from registered suppliers', data.cdnrNotes);
  addDocumentSheet('CDNRA', 'CDNRA - Amended credit / debit notes',
    'Amendments to earlier credit / debit notes', data.cdnraNotes, true);

  const isdColumns = [
    ...documentColumns,
    column('isdPeriod', 'ISD GSTR-6 Period', 13, 'text', false),
    column('isdFiledDate', 'ISD Filing Date', 13, 'date', false),
    column('itcEligibility', 'ITC Eligibility', 12, 'text', false)
  ];
  if (data.isdDocs.length) {
    sheets.push(makeDetailSheet({
      name: 'ISD',
      title: 'ISD - Input service distributor credits',
      subtitle: subtitleFor(gstin, periodItems, 'ISD credit documents'),
      columns: isdColumns,
      rows: sortRows(data.isdDocs, 'documentDate', 'documentNo'),
      totals: stats(data.isdDocs)
    }));
  }
  if (data.isdaDocs.length) {
    const isdaColumns = [
      ...isdColumns.slice(0, 6),
      column('originalDocumentNo', 'Original Document No', 18, 'text', false),
      column('originalDocumentDate', 'Original Date', 12, 'date', false),
      ...isdColumns.slice(6)
    ];
    sheets.push(makeDetailSheet({
      name: 'ISDA',
      title: 'ISDA - Amended ISD credits',
      subtitle: subtitleFor(gstin, periodItems, 'Amendments to ISD credit documents'),
      columns: isdaColumns,
      rows: sortRows(data.isdaDocs, 'documentDate', 'documentNo'),
      totals: stats(data.isdaDocs)
    }));
  }

  if (data.impgBills.length) {
    sheets.push(makeDetailSheet({
      name: 'IMPG',
      title: 'IMPG - Imports of goods from overseas',
      subtitle: subtitleFor(gstin, periodItems, 'Bill of entry details'),
      columns: [
        ...documentColumns.slice(0, 7),
        column('portCode', 'Port Code', 10, 'text', false),
        column('icegateDate', 'ICEGATE Date', 12, 'date', false),
        column('amended', 'Amended', 9, 'text', false),
        ...documentColumns.slice(7)
      ],
      rows: sortRows(data.impgBills, 'documentDate', 'documentNo'),
      totals: stats(data.impgBills)
    }));
  }
  if (data.impgsezBills.length) {
    sheets.push(makeDetailSheet({
      name: 'IMPGSEZ',
      title: 'IMPGSEZ - Imports from SEZ',
      subtitle: subtitleFor(gstin, periodItems, 'SEZ bill of entry details'),
      columns: [
        ...documentColumns.slice(0, 7),
        column('portCode', 'Port Code', 10, 'text', false),
        column('icegateDate', 'ICEGATE Date', 12, 'date', false),
        column('amended', 'Amended', 9, 'text', false),
        ...documentColumns.slice(7)
      ],
      rows: sortRows(data.impgsezBills, 'documentDate', 'documentNo'),
      totals: stats(data.impgsezBills)
    }));
  }
  if (data.ecomInvoices.length) {
    sheets.push(makeDetailSheet({
      name: 'ECOM',
      title: 'ECOM - E-commerce operator documents',
      subtitle: subtitleFor(gstin, periodItems, 'Documents reported by e-commerce operators'),
      columns: [
        ...documentColumns.slice(0, 4),
        column('operatorGstin', 'ECO GSTIN', 18, 'text', false),
        ...documentColumns.slice(4)
      ],
      rows: sortRows(data.ecomInvoices, 'documentDate', 'documentNo'),
      totals: stats(data.ecomInvoices)
    }));
  }
  if (data.ecomaInvoices.length) {
    sheets.push(makeDetailSheet({
      name: 'ECOMA',
      title: 'ECOMA - Amended e-commerce documents',
      subtitle: subtitleFor(gstin, periodItems, 'Amendments to e-commerce documents'),
      columns: [
        ...documentColumns.slice(0, 4),
        column('operatorGstin', 'ECO GSTIN', 18, 'text', false),
        ...documentColumns.slice(4, 6),
        column('originalDocumentNo', 'Original Document No', 18, 'text', false),
        column('originalDocumentDate', 'Original Date', 12, 'date', false),
        ...documentColumns.slice(6)
      ],
      rows: sortRows(data.ecomaInvoices, 'documentDate', 'documentNo'),
      totals: stats(data.ecomaInvoices)
    }));
  }

  {
    const rejectedColumns = [
      ...documentColumns.slice(0, 8),
      column('rejected', 'Rejected', 9, 'text', false),
      ...documentColumns.slice(8)
    ];
    if (data.rejected.length) {
      sheets.push(makeDetailSheet({
        name: 'Rejected & Pending',
        title: 'Rejected and pending documents',
        subtitle: subtitleFor(gstin, periodItems, 'docdataRej and IMS rejected/pending documents'),
        columns: rejectedColumns,
        rows: sortRows(data.rejected, 'documentDate', 'documentNo'),
        totals: stats(data.rejected)
      }));
    } else {
      sheets.push({
        name: 'Rejected & Pending',
        title: 'Rejected and pending documents',
        subtitle: subtitleFor(gstin, periodItems, 'No rejected or pending documents were supplied'),
        titleSize: 'detail',
        columns: rejectedColumns,
        rows: [{ cells: ['No rejected or pending documents were supplied.'], style: 'body' }],
        freeze: true,
        autoFilter: false,
        landscape: true
      });
    }
  }

  {
    const cpColumns = [
      column('section', 'Section', 10, 'text', false),
      column('supplierGstin', 'Supplier GSTIN', 18, 'text', false),
      column('supplierName', 'Supplier Name', 34, 'text', false),
      column('documents', 'Documents', 10, 'int'),
      column('taxable', 'Taxable', 15, 'money'),
      column('igst', 'IGST', 11, 'money'),
      column('cgst', 'CGST', 11, 'money'),
      column('sgst', 'SGST', 11, 'money'),
      column('cess', 'Cess', 9, 'money'),
      column('supplierPeriod', 'Periods', 16, 'text', false),
      column('supplierFiledDate', 'Latest Filing Date', 14, 'date', false)
    ];
    const fallback = [
      ...data.b2bInvoices.map((row) => ({
        section: 'B2B', supplierGstin: row.supplierGstin, supplierName: row.supplierName,
        documents: 1, taxable: row.taxable, igst: row.igst, cgst: row.cgst,
        sgst: row.sgst, cess: row.cess, supplierPeriod: row.period,
        supplierFiledDate: row.supplierFiledDate
      })),
      ...data.cdnrNotes.map((row) => ({
        section: 'CDNR', supplierGstin: row.supplierGstin, supplierName: row.supplierName,
        documents: 1, taxable: row.taxable, igst: row.igst, cgst: row.cgst,
        sgst: row.sgst, cess: row.cess, supplierPeriod: row.period,
        supplierFiledDate: row.supplierFiledDate
      }))
    ];
    const supplierRows = aggregateSuppliers(data.cpSummary.length ? data.cpSummary : fallback);
    if (supplierRows.length) {
      sheets.push(makeDetailSheet({
        name: 'Supplier Summary',
        title: 'Supplier summary',
        subtitle: subtitleFor(gstin, periodItems,
          data.cpSummary.length ? 'Supplier-level totals reported by the portal (cpsumm)'
            : 'Supplier totals computed from detail documents'),
        columns: cpColumns,
        rows: supplierRows,
        totals: {
          documents: sumField(supplierRows, 'documents'),
          taxable: sumField(supplierRows, 'taxable'),
          igst: sumField(supplierRows, 'igst'),
          cgst: sumField(supplierRows, 'cgst'),
          sgst: sumField(supplierRows, 'sgst'),
          cess: sumField(supplierRows, 'cess')
        }
      }));
    } else {
      sheets.push({
        name: 'Supplier Summary',
        title: 'Supplier summary',
        subtitle: subtitleFor(gstin, periodItems, 'No supplier-level records were supplied'),
        titleSize: 'detail',
        columns: cpColumns,
        rows: [{ cells: ['No supplier summary data was supplied.'], style: 'body' }],
        freeze: true,
        autoFilter: false,
        landscape: true
      });
    }
  }

  if (data.hsnRows.length) {
    const hsnColumns = [
      column('month', 'Month', 12, 'text', false),
      column('period', 'Period', 9, 'text', false),
      column('fy', 'FY', 9, 'text', false),
      column('hsn', 'HSN / SAC', 12, 'text', false),
      column('description', 'Description', 40, 'text', false),
      column('uqc', 'UQC', 8, 'text', false),
      column('quantity', 'Quantity', 10, 'int'),
      column('rate', 'Rate %', 9, 'rate', false),
      column('taxable', 'Taxable Value', 15, 'money'),
      column('igst', 'IGST', 11, 'money'),
      column('cgst', 'CGST', 11, 'money'),
      column('sgst', 'SGST', 11, 'money'),
      column('cess', 'Cess', 9, 'money')
    ];
    sheets.push(makeDetailSheet({
      name: 'HSN Summary',
      title: 'HSN / SAC summary from GSTR-2B',
      subtitle: subtitleFor(gstin, periodItems, 'Only shown when hsnsumm is present in the JSON'),
      columns: hsnColumns,
      rows: sortRows(data.hsnRows, 'period', 'hsn'),
      totals: stats(data.hsnRows)
    }));
  }

  if (data.otherRows.length) {
    const otherColumns = [
      column('month', 'Month', 12, 'text', false),
      column('period', 'Period', 9, 'text', false),
      column('fy', 'FY', 9, 'text', false),
      column('section', 'Section', 20, 'text', false),
      column('record', 'Record #', 9, 'int', false),
      column('field', 'Field', 28, 'text', false),
      column('value', 'Value', 30, 'text', false),
      column('raw', 'Raw JSON', 60, 'text', false)
    ];
    sheets.push({
      name: 'Other Data',
      title: 'Other / unmapped GSTR-2B data',
      subtitle: subtitleFor(gstin, periodItems, 'Unknown sections are preserved here'),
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
    column('reference', 'Reference', 22, 'text', false),
    column('issue', 'Issue', 52, 'text', false),
    column('expected', 'Expected', 16, 'text', false),
    column('actual', 'Actual', 16, 'text', false),
    column('difference', 'Difference', 12, 'text', false)
  ];
  const severityOrder = { Error: 0, Warning: 1, Info: 2 };
  const qualityRows = issues.slice().sort((left, right) =>
    (severityOrder[left.severity] ?? 3) - (severityOrder[right.severity] ?? 3));
  const qualitySheetRows = qualityRows.map((issue) => ({
    cells: [
      {
        v: issue.severity,
        tone: issue.severity === 'Error' ? 'error' : issue.severity === 'Warning' ? 'warn' : 'muted'
      },
      issue.period, issue.fy, issue.scope, issue.reference, issue.issue,
      issue.expected, issue.actual, issue.difference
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
    column('fy', 'FY', 10, 'text', false),
    column('generatedOn', 'Generated On', 12, 'date', false),
    column('version', 'Version', 9, 'text', false),
    column('jsonFile', 'JSON File', 44, 'text', false),
    column('gstin', 'GSTIN', 18, 'text', false),
    column('status', 'Status', 14, 'text', false)
  ];
  const sourceRows = periodItems.map((item) => {
    const ret = byPeriod.get(item.period);
    return {
      cells: [
        item.period, item.label, item.fy,
        ret?.meta?.generatedOn || '',
        ret?.meta?.version || '',
        ret?.meta?.source?.jsonName || ret?.meta?.source?.zipName || '',
        ret?.meta?.gstin || '',
        {
          v: ret ? 'Available' : 'Not available',
          tone: ret ? 'success' : 'muted'
        }
      ],
      style: 'body'
    };
  });
  sheets.push({
    name: 'Source Files',
    title: 'Source GSTR-2B files',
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
    '1. Source: the GST portal GSTR-2B JSON for each selected period.',
    '2. Amounts are shown as reported. No re-computation or netting is applied to detail sheets.',
    '3. ITC status combines the document itcavl flag, IMS status and whether the record came from docdataRej.',
    '4. B2BA, CDNRA, ISDA and ECOMA are amendments and are not added into the original section totals.',
    '5. Credit notes are shown as reported in detail sheets; the Summary nets their effect.',
    '6. Rejected & Pending includes docdataRej and IMS rejected/pending documents.',
    '7. Supplier names come from trdnm / cpsumm in the JSON; no external name lookup is performed.',
    '8. The portal itcsumm is shown beside computed detail totals in the reconciliation block.',
    '9. Missing periods remain in Summary as Not available and are listed in Data Quality & Checks.',
    '',
    'Generated: ' + generatedAt.toISOString().slice(0, 19).replace('T', ' ') + ' UTC',
    'Application: ' + application,
    'GSTIN: ' + gstin
  ];
  sheets.push({
    name: 'Notes',
    title: 'Notes and methodology',
    subtitle: 'How this GSTR-2B workbook was built',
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
      title: 'GSTR-2B ' + periodItems[0].period + '-' + periodItems[periodItems.length - 1].period,
      subject: 'GSTR-2B data for ' + gstin,
      creator: application,
      company: '',
      application,
      created: generatedAt
    },
    sheets,
    summary: {
      gstin,
      periodItems,
      available: ordered.length,
      issues: issues.length,
      totals: grand
    }
  };
}

export function buildGstr2bFilename({ gstin, periods }) {
  const list = normalizePeriods(periods);
  if (!list.length) throw new Error('Choose at least one GSTR-2B period.');
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  if (list.length === 1) {
    return 'GSTR2B_' + safeGstin + '_' + list[0].period + '.xlsx';
  }
  const fys = [...new Set(list.map((item) => item.fy))];
  if (fys.length === 1 && list.length === 12) {
    return 'GSTR-2B_FY' + sanitizeFilename(fys[0], 'FY') + '_' + safeGstin + '.xlsx';
  }
  return 'GSTR-2B_' + safeGstin + '_' + list[0].period + '-' +
    list[list.length - 1].period + '.xlsx';
}

export function buildGstr2bDownloadPath({ gstin, periods }) {
  const list = normalizePeriods(periods);
  if (!list.length) throw new Error('Choose at least one GSTR-2B period.');
  const fys = [...new Set(list.map((item) => item.fy))];
  const folderFy = fys.length === 1 ? fys[0] : fys[0] + '_to_' + fys[fys.length - 1];
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  const safeFolder = sanitizeFilename(folderFy, 'FY');
  return safeGstin + '/' + safeFolder + '/GSTR2B/' +
    buildGstr2bFilename({ gstin, periods: list });
}
