/**
 * Pure GST portal helpers.
 *
 * This module is deliberately free of chrome.* and DOM access so it can be
 * unit-tested with node:test and shared by the popup and service worker.
 */

const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTHS_FULL = [
  'january', 'february', 'march', 'april', 'may', 'june',
  'july', 'august', 'september', 'october', 'november', 'december'
];

export const RETURN_META = Object.freeze({
  G3B: { key: 'G3B', api: 'GSTR3B', folder: 'GSTR3B', label: 'GSTR-3B' },
  G1: { key: 'G1', api: 'GSTR1', folder: 'GSTR1', label: 'GSTR-1' },
  G2B: { key: 'G2B', api: 'GSTR2B', folder: 'GSTR2B', label: 'GSTR-2B' },
  G9: { key: 'G9', api: 'GSTR9', folder: 'GSTR9', label: 'GSTR-9', annual: true }
});

export function normalizeReturnKey(value) {
  const key = String(value || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (key === 'G3B' || key === 'GSTR3B' || key === '3B') return 'G3B';
  if (key === 'G1' || key === 'GSTR1' || key === '1') return 'G1';
  if (key === 'G2B' || key === 'GSTR2B' || key === '2B') return 'G2B';
  if (key === 'G9' || key === 'GSTR9' || key === '9') return 'G9';
  return '';
}

export function normalizeFy(value) {
  const text = String(value || '').trim().replace(/^FY\s*/i, '');
  const match = text.match(/^(\d{4})-(\d{2}|\d{4})$/);
  if (!match) return '';
  return `${match[1]}-${match[2].slice(-2)}`;
}

export function getCurrentFy(date = new Date()) {
  const year = date.getFullYear();
  const month = date.getMonth() + 1;
  const start = month >= 4 ? year : year - 1;
  return `${start}-${String((start + 1) % 100).padStart(2, '0')}`;
}

export function fyFromPeriod(period) {
  const text = String(period || '');
  if (!/^\d{6}$/.test(text)) return '';
  const month = Number(text.slice(0, 2));
  const year = Number(text.slice(2));
  if (month < 1 || month > 12) return '';
  const start = month >= 4 ? year : year - 1;
  return `${start}-${String((start + 1) % 100).padStart(2, '0')}`;
}

export function annualPeriodFromFy(fy) {
  const normalized = normalizeFy(fy);
  if (!normalized) return '';
  const endYear = 2000 + Number(normalized.slice(-2));
  if (!Number.isInteger(endYear) || endYear < 2018 || endYear > 2100) return '';
  return '03' + endYear;
}

export function buildPeriodRange({
  fromMonth,
  fromYear,
  toMonth,
  toYear,
  maxMonths = 24
} = {}) {
  const startMonth = Number(fromMonth);
  const startYear = Number(fromYear);
  const endMonth = Number(toMonth);
  const endYear = Number(toYear);

  if (!Number.isInteger(startMonth) || startMonth < 1 || startMonth > 12 ||
      !Number.isInteger(endMonth) || endMonth < 1 || endMonth > 12 ||
      !Number.isInteger(startYear) || startYear < 2017 || startYear > 2100 ||
      !Number.isInteger(endYear) || endYear < 2017 || endYear > 2100) {
    return { error: 'Choose a valid From and To month/year.' };
  }

  const start = startYear * 12 + (startMonth - 1);
  const end = endYear * 12 + (endMonth - 1);
  if (start > end) return { error: 'From period must be before To period.' };

  const count = end - start + 1;
  if (count > maxMonths) {
    return { error: 'Custom range is limited to ' + maxMonths + ' months.' };
  }

  const items = [];
  for (let index = start; index <= end; index += 1) {
    const year = Math.floor(index / 12);
    const month = (index % 12) + 1;
    const period = `${pad2(month)}${year}`;
    items.push({
      period,
      fy: fyFromPeriod(period),
      label: monthLabel(period)
    });
  }
  return { items };
}

export function monthOrder(monthNumber) {
  return monthNumber >= 4 ? monthNumber - 4 : monthNumber + 8;
}

export function monthLabel(period) {
  const text = String(period || '');
  if (!/^\d{6}$/.test(text)) return text;
  const month = Number(text.slice(0, 2));
  const year = text.slice(2);
  if (month < 1 || month > 12) return text;
  return `${MONTHS_SHORT[month - 1]} ${year}`;
}

function pad2(value) {
  return String(value).padStart(2, '0');
}

function validPeriod(period) {
  if (!/^\d{6}$/.test(period)) return false;
  const month = Number(period.slice(0, 2));
  const year = Number(period.slice(2));
  return month >= 1 && month <= 12 && year >= 2017 && year <= 2099;
}

export function parseMonthNumber(value) {
  if (typeof value === 'number' && Number.isInteger(value)) {
    return value >= 1 && value <= 12 ? value : null;
  }
  const text = String(value || '').trim();
  if (!text) return null;
  if (/^\d{6}$/.test(text)) {
    const month = Number(text.slice(0, 2));
    return month >= 1 && month <= 12 ? month : null;
  }
  if (/^\d{1,2}$/.test(text)) {
    const month = Number(text);
    return month >= 1 && month <= 12 ? month : null;
  }
  const numeric = text.match(/^(\d{1,2})[\/-](\d{4})$/);
  if (numeric) {
    const month = Number(numeric[1]);
    return month >= 1 && month <= 12 ? month : null;
  }
  const lower = text.toLowerCase();
  const fullIndex = MONTHS_FULL.findIndex((name) => lower === name || lower.includes(name));
  if (fullIndex >= 0) return fullIndex + 1;
  const shortIndex = MONTHS_SHORT.findIndex((name) => lower.startsWith(name.toLowerCase()));
  return shortIndex >= 0 ? shortIndex + 1 : null;
}

function makePeriod(month, year) {
  return `${pad2(month)}${year}`;
}

function makePeriodEntry(month, year) {
  const period = makePeriod(month, year);
  return {
    period,
    label: `${MONTHS_SHORT[month - 1]} ${year}`,
    month,
    year
  };
}

function fallbackMonthsForYear(startYear) {
  const entries = [];
  for (let month = 4; month <= 12; month += 1) entries.push(makePeriodEntry(month, startYear));
  for (let month = 1; month <= 3; month += 1) entries.push(makePeriodEntry(month, startYear + 1));
  return entries;
}

export function normalizeYearMonths(year, months) {
  const startYear = Number(String(year || '').slice(0, 4));
  if (!Number.isInteger(startYear) || startYear < 2000 || startYear > 2100) return [];

  const entries = [];
  const seen = new Set();

  if (Array.isArray(months)) {
    for (const item of months) {
      let period = '';
      if (typeof item === 'string') {
        const text = item.trim();
        if (validPeriod(text)) {
          period = text;
        } else {
          const month = parseMonthNumber(text);
          if (month) period = makePeriod(month, month >= 4 ? startYear : startYear + 1);
        }
      } else if (item && typeof item === 'object') {
        const rawValue = String(
          item.value ?? item.period ?? item.rtn_prd ?? item.rtnprd ??
          item.returnPeriod ?? item.return_period ?? ''
        ).trim();

        if (validPeriod(rawValue)) {
          period = rawValue;
        } else {
          const month = parseMonthNumber(rawValue) ??
            parseMonthNumber(item.month) ??
            parseMonthNumber(item.label) ??
            parseMonthNumber(item.name) ??
            parseMonthNumber(item.monthNumber);
          if (month) {
            const itemYear = Number(item.year);
            const resolvedYear = Number.isInteger(itemYear) && itemYear >= 2017
              ? itemYear
              : (month >= 4 ? startYear : startYear + 1);
            period = makePeriod(month, resolvedYear);
          }
        }
      }

      if (!validPeriod(period) || seen.has(period)) continue;
      seen.add(period);
      const month = Number(period.slice(0, 2));
      const resolvedYear = Number(period.slice(2));
      entries.push({
        period,
        label: `${MONTHS_SHORT[month - 1]} ${resolvedYear}`,
        month,
        year: resolvedYear
      });
    }
  }

  if (!entries.length) return fallbackMonthsForYear(startYear);

  entries.sort((a, b) => monthOrder(a.month) - monthOrder(b.month));
  return entries;
}

export function fallbackYears(date = new Date()) {
  const currentFy = getCurrentFy(date);
  const startYear = Number(currentFy.slice(0, 4));
  const years = [];
  for (let year = startYear; year >= 2017; year -= 1) {
    const fy = `${year}-${String((year + 1) % 100).padStart(2, '0')}`;
    years.push({ year: fy, months: fallbackMonthsForYear(year) });
  }
  return years;
}

function tryParseJson(value) {
  if (typeof value !== 'string') return value;
  const text = value.trim();
  if (!text || text.startsWith('<')) return null;
  try {
    return JSON.parse(text);
  } catch {
    return null;
  }
}

export function normalizeTaxpayerStatus(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  const upper = text.toUpperCase();
  if (upper === 'ACT' || upper === 'A' || upper.includes('ACTIVE')) return 'Active';
  if (upper === 'SUS' || upper === 'S' || upper.includes('SUSPEND')) return 'Suspended';
  if (upper === 'CNL' || upper === 'C' || upper.includes('CANCEL')) return 'Cancelled';
  return text;
}

export function parseUstatus(payload) {
  const root = tryParseJson(payload);
  if (!root || typeof root !== 'object') {
    return { gstin: '', name: '', status: '', regType: '' };
  }
  const data = root.data && typeof root.data === 'object' ? root.data : root;
  const record = Array.isArray(data) ? data[0] : data;
  if (!record || typeof record !== 'object') {
    return { gstin: '', name: '', status: '', regType: '' };
  }
  const gstin = String(
    record.gstin || record.authGstin || record.GSTIN || record.gstinNo || ''
  ).trim().toUpperCase();
  const name = String(
    record.tradeNam || record.tradeName || record.bname || record.legalName ||
    record.lgnm || record.userName || record.name || ''
  ).trim();
  const status = normalizeTaxpayerStatus(
    record.sts || record.statusDesc || record.taxpayerStatus ||
    record.appStatus || record.status || ''
  );
  const regType = String(
    record.regType || record.dty || record.userType || record.utype || ''
  ).trim();
  return { gstin, name, status, regType };
}

export function parseDropdown(payload) {
  const root = tryParseJson(payload);
  if (!root || typeof root !== 'object') return [];
  let data = root.data && typeof root.data === 'object' ? root.data : root;
  if (data.data && typeof data.data === 'object' && Array.isArray(data.data.Years)) {
    data = data.data;
  }
  const rawYears = Array.isArray(data.Years) ? data.Years : [];
  if (!rawYears.length) return [];

  const years = [];
  const seen = new Set();
  for (const item of rawYears) {
    if (!item || typeof item !== 'object') continue;
    const fy = normalizeFy(item.year ?? item.value ?? item.fy);
    if (!fy || seen.has(fy)) continue;
    seen.add(fy);
    years.push({
      year: fy,
      months: normalizeYearMonths(fy, item.months || item.monthList || item.periods)
    });
  }
  years.sort((a, b) => Number(b.year.slice(0, 4)) - Number(a.year.slice(0, 4)));
  return years;
}

function arrayify(value) {
  if (Array.isArray(value)) return value;
  if (value && typeof value === 'object') return [value];
  return [];
}

function filingLabel(status, isFiled, isSubmitted) {
  if (isFiled) return 'Filed';
  if (isSubmitted) return 'Submitted';
  if (['NF', 'NOT_FILED', 'RTF', 'NCNF', 'NOT FILED'].includes(status)) return 'Not filed';
  return status || '—';
}

export function parseRoleStatus(payload, returnCode) {
  const root = tryParseJson(payload);
  if (!root || typeof root !== 'object') {
    return { found: false, status: '', label: '—', isFiled: false, isSubmitted: false, notFiled: false };
  }
  let data = root.data && typeof root.data === 'object' ? root.data : root;
  if (data.data && typeof data.data === 'object' && (data.data.user || data.data.returns)) {
    data = data.data;
  }

  const users = arrayify(data.user || data.users);
  const returns = [];
  for (const user of users) {
    returns.push(...arrayify(user?.returns));
    returns.push(...arrayify(user?.returnsList));
    returns.push(...arrayify(user?.returnList));
  }
  returns.push(...arrayify(data.returns));

  const code = String(returnCode || '').toUpperCase();
  const alt = code === 'GSTR3B' ? 'GSTR-3B'
    : code === 'GSTR1' ? 'GSTR-1'
      : code === 'GSTR2B' ? 'GSTR-2B' : code;

  const info = returns.find((record) => {
    if (!record || typeof record !== 'object') return false;
    const type = String(
      record.return_ty || record.rtn_typ || record.returnType || record.return_type || ''
    ).toUpperCase().replace(/-/g, '');
    return type === code.replace(/-/g, '') || type === alt.replace(/-/g, '');
  }) || null;

  const status = String(
    info?.status || info?.rtn_status || info?.filingStatus || ''
  ).trim().toUpperCase();
  const isFiled = ['FIL', 'FILED', 'NIL_FILED'].includes(status) || Boolean(info?.arn);
  const isSubmitted = ['FRZ', 'SUBMITTED'].includes(status);
  const notFiled = ['NF', 'NOT_FILED', 'RTF', 'NCNF', 'NOT FILED'].includes(status);

  return {
    found: Boolean(info),
    status,
    label: info ? filingLabel(status, isFiled, isSubmitted) : '—',
    isFiled,
    isSubmitted,
    notFiled,
    arn: String(info?.arn || ''),
    due: String(info?.due_dt || info?.dueDate || ''),
    userPref: String(data.userPref || ''),
    raw: info
  };
}

export function parseFileInfo(payload) {
  const root = tryParseJson(payload);
  if (!root || typeof root !== 'object') {
    return { state: 'UNKNOWN', urls: [], date: '', time: '', message: '' };
  }
  let data = root.data && typeof root.data === 'object' ? root.data : root;
  if (data.data && typeof data.data === 'object' &&
      ('status' in data.data || 'url' in data.data || 'msg' in data.data)) {
    data = data.data;
  }

  const status = data.status !== undefined && data.status !== null ? Number(data.status) : -1;
  const rawUrl = data.url;
  const urls = (Array.isArray(rawUrl) ? rawUrl : (typeof rawUrl === 'string' ? [rawUrl] : []))
    .map((value) => String(value || '').trim())
    .filter(Boolean);
  const errorCode = String(
    root.error?.error_cd || root.error?.errorCode || root.errorCode || ''
  ).trim();
  const message = String(
    data.msg || data.message || root.error?.message || errorCode ||
    root.message || ''
  ).trim();
  const date = String(data.date || data.gendt || data.gen_dt || data.generatedDate || '').trim();
  const time = String(data.time || '').trim();
  const lower = message.toLowerCase();

  if (status === 0 && urls.length) {
    return { state: 'AVAILABLE', urls, date, time, message, status, errorCode };
  }
  if (status === 1 || /^RTN_24/i.test(errorCode) ||
      /generat|progress|under processing|accepted|take upto|take up to/i.test(lower)) {
    return {
      state: 'GENERATING',
      urls: [],
      date,
      time,
      message: message || 'Generating on portal',
      status,
      errorCode
    };
  }
  if (status === 0 && !urls.length) {
    return { state: 'NOT_GENERATED', urls: [], date, time, message: message || 'No file link returned', status };
  }
  if (/not generated|no records|no data|not filed|expired|not available/i.test(lower)) {
    return { state: 'NOT_GENERATED', urls: [], date, time, message, status };
  }
  if (status < 0 && !message) {
    return { state: 'UNKNOWN', urls: [], date, time, message: '', status };
  }
  return { state: 'ERROR', urls: [], date, time, message: message || `Portal status ${status}`, status };
}

export function classifyFilePayload(payload = {}) {
  const contentType = String(payload.contentType || '').toLowerCase();
  const text = String(payload.text || '');
  const bytes = payload.bytes;
  const lower = text.toLowerCase();

  const isZip = bytes && typeof bytes.length === 'number' && bytes.length >= 4 &&
    bytes[0] === 0x50 && bytes[1] === 0x4b;
  if (isZip) return { ok: true, kind: 'zip' };

  if (/access\s*denied|accessdenied/.test(lower)) {
    return {
      ok: false,
      code: 'ACCESS_DENIED',
      error: 'The GST portal returned Access Denied for the generated file. Repair the portal session, then retry.'
    };
  }
  if (/session\s*(?:has\s*)?expired|login\s*page|logged\s*out|please\s+login|authtoken\s*missing/.test(lower)) {
    return {
      ok: false,
      code: 'SESSION',
      error: 'The GST session expired while downloading the file. Log in again, then retry.'
    };
  }
  if (/expired|not\s+available|not\s+generated|no\s+file/.test(lower)) {
    return {
      ok: false,
      code: 'EXPIRED',
      error: 'The portal file link has expired. Generate a fresh file, then download it.'
    };
  }
  if (/text\/html|text\/plain|application\/xml|application\/json/.test(contentType) || /^\s*</.test(text)) {
    return {
      ok: false,
      code: 'INVALID_FILE',
      error: 'The portal returned a page instead of a ZIP file.'
    };
  }
  if (!bytes || !bytes.length) {
    return {
      ok: false,
      code: 'EMPTY_FILE',
      error: 'The GST portal returned an empty file.'
    };
  }
  return {
    ok: false,
    code: 'INVALID_FILE',
    error: 'The portal returned data that is not a valid ZIP file.'
  };
}

export function parse2bJson(payload) {
  const root = tryParseJson(payload);
  if (!root || typeof root !== 'object') {
    return { ok: false, gstin: '', hasDoc: false, count: 0, gendt: '', error: 'Invalid response from GSTR-2B API', raw: null };
  }
  let data = root.data && typeof root.data === 'object' ? root.data : root;
  let guard = 0;
  while (data && data.data && typeof data.data === 'object' &&
         (data.data.docdata || data.data.gstin) && !data.docdata && !data.gstin && guard < 3) {
    data = data.data;
    guard += 1;
  }

  const error = String(
    root.error?.message || root.error?.error_cd || root.error?.errorCode ||
    root.errorCode || data.error_msg || data.message || ''
  ).trim();
  const gstin = String(data.gstin || root.gstin || '').trim().toUpperCase();
  const docdata = data.docdata || data.documentData || null;
  const hasDoc = Boolean(docdata && typeof docdata === 'object' &&
    Object.values(docdata).some((value) => {
      if (Array.isArray(value)) return value.length > 0;
      return Boolean(value && typeof value === 'object' && Object.keys(value).length);
    }));
  const count = Number(data.fc || data.fcRej || 0) || 0;
  const gendt = String(data.gendt || data.genDate || data.generatedDate || '').trim();

  return {
    ok: Boolean(gstin || hasDoc),
    gstin,
    hasDoc,
    count,
    gendt,
    error,
    raw: root
  };
}

export function parse2bProbe(result) {
  if (!result || typeof result !== 'object') {
    return { available: null, label: 'Check failed', error: 'No response from GSTR-2B.' };
  }
  if (result.session) {
    return {
      available: null,
      label: 'Check failed',
      error: 'Your GST portal session has expired. Log in again.',
      session: true
    };
  }
  if (!result.ok) {
    return {
      available: null,
      label: 'Check failed',
      error: String(result.error || 'Could not check GSTR-2B.')
    };
  }

  const gendt = String(result.gendt || '').trim();
  const error = String(result.error || '').trim();
  if (error && /no data|not generated|not available|no records|not filed|no document|GTR2B-?0*2/i.test(error)) {
    return { available: false, label: 'Not generated', gendt, error };
  }
  if (result.gstin || result.hasDoc) {
    return { available: true, label: 'Available', gendt, error: '' };
  }
  if (!error) {
    return {
      available: false,
      label: 'Not generated',
      gendt,
      error: 'GSTR-2B is not generated for this period.'
    };
  }
  return { available: null, label: 'Check failed', error };
}

export function sanitizeFilename(value, fallback = 'file') {
  let text = String(value ?? '').trim();
  if (!text) return fallback;
  text = text
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_')
    .replace(/\s+/g, ' ')
    .replace(/\.{2,}/g, '.')
    .replace(/^\.+/, '')
    .replace(/\.+$/, '')
    .trim()
    .slice(0, 120);
  return text || fallback;
}

export function buildBareName({ gstin, returnKey, period, ext = 'zip' }) {
  const normalized = normalizeReturnKey(returnKey);
  const meta = RETURN_META[normalized] || { folder: 'RETURNS' };
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  const safePeriod = sanitizeFilename(period, 'period');
  const safeExt = sanitizeFilename(String(ext || 'dat').replace(/^\./, '').toLowerCase(), 'dat');
  return `${meta.folder}_${safeGstin}_${safePeriod}.${safeExt}`;
}

export function buildDownloadPath({ gstin, fy, returnKey, period, ext = 'zip' }) {
  const normalized = normalizeReturnKey(returnKey);
  const meta = RETURN_META[normalized] || { folder: 'RETURNS' };
  const safeGstin = sanitizeFilename(String(gstin || 'GSTIN').toUpperCase(), 'GSTIN');
  const safeFy = sanitizeFilename(fy || 'FY', 'FY');
  const bare = buildBareName({ gstin, returnKey, period, ext });
  return `${safeGstin}/${safeFy}/${meta.folder}/${bare}`;
}

export function friendlyError(input, statusCode = 0) {
  const text = input && typeof input === 'object'
    ? String(input.message || input.error || input.msg || '')
    : String(input || '');
  const lower = text.toLowerCase();
  if (statusCode === 401 || statusCode === 403 ||
      /session\s*(?:has\s*)?expired|authtoken|logged out|login page|please login|login required|not logged in|access denied|unauthorized/.test(lower)) {
    return 'Your GST portal session has expired. Log in again on the portal, then refresh this popup.';
  }
  if (statusCode === 429 || /too many|toomanyreq|rate limit/.test(lower)) {
    return 'The GST portal is rate-limiting requests. Wait a minute and try again.';
  }
  if (/generat|in progress|under processing|accepted|take up to/.test(lower)) {
    return 'The GST portal is still generating this file. Try again in a few minutes.';
  }
  if (/not generated|no records|no data|not filed|expired|not available/.test(lower)) {
    return 'The GST portal has no file for this period yet. Use Generate (3B/1) or check the period on the portal.';
  }
  if (/s0000|system error|retweb|server error|http 5\d\d/.test(lower) || statusCode >= 500) {
    return 'The GST portal returned a server error. Try again later.';
  }
  if (statusCode === 0 || /failed to fetch|network|offline|connection/.test(lower)) {
    return 'Could not reach the GST portal. Check your internet connection and that you are logged in.';
  }
  if (/^\s*</.test(text)) {
    return 'The GST portal returned a login or error page. Log in again and refresh.';
  }
  return text ? text.slice(0, 220) : `The GST portal request failed${statusCode ? ` (HTTP ${statusCode})` : ''}.`;
}

export function formatBytes(value) {
  const bytes = Number(value);
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB'];
  let size = bytes;
  let index = 0;
  while (size >= 1024 && index < units.length - 1) {
    size /= 1024;
    index += 1;
  }
  return `${size.toFixed(index === 0 ? 0 : 1)} ${units[index]}`;
}
