import test from 'node:test';
import assert from 'node:assert/strict';

import {
  normalizeReturnKey,
  normalizeFy,
  getCurrentFy,
  fyFromPeriod,
  annualPeriodFromFy,
  buildPeriodRange,
  monthLabel,
  normalizeYearMonths,
  fallbackYears,
  parseUstatus,
  parseDropdown,
  parseRoleStatus,
  parseFileInfo,
  classifyFilePayload,
  parse2bJson,
  parse2bProbe,
  buildDownloadPath,
  sanitizeFilename,
  friendlyError
} from '../lib/portal.js';

test('normalizeReturnKey accepts common aliases', () => {
  assert.equal(normalizeReturnKey('G3B'), 'G3B');
  assert.equal(normalizeReturnKey('GSTR-3B'), 'G3B');
  assert.equal(normalizeReturnKey('gstr1'), 'G1');
  assert.equal(normalizeReturnKey('2B'), 'G2B');
  assert.equal(normalizeReturnKey('GSTR9'), 'G9');
  assert.equal(normalizeReturnKey('nonsense'), '');
});

test('annualPeriodFromFy builds the March period of the FY end', () => {
  assert.equal(annualPeriodFromFy('2025-26'), '032026');
  assert.equal(annualPeriodFromFy('FY 2025-2026'), '032026');
  assert.equal(annualPeriodFromFy('2024-25'), '032025');
  assert.equal(fyFromPeriod('032026'), '2025-26');
  assert.equal(annualPeriodFromFy('bad'), '');
});

test('normalizeFy and monthLabel', () => {
  assert.equal(normalizeFy('2025-2026'), '2025-26');
  assert.equal(normalizeFy('FY 2025-26'), '2025-26');
  assert.equal(monthLabel('042025'), 'Apr 2025');
  assert.equal(monthLabel('bad'), 'bad');
});

test('getCurrentFy respects the April boundary', () => {
  assert.equal(getCurrentFy(new Date(2026, 1, 15)), '2025-26');
  assert.equal(getCurrentFy(new Date(2026, 3, 1)), '2026-27');
});

test('fyFromPeriod handles the April boundary and invalid periods', () => {
  assert.equal(fyFromPeriod('042026'), '2026-27');
  assert.equal(fyFromPeriod('032027'), '2026-27');
  assert.equal(fyFromPeriod('012026'), '2025-26');
  assert.equal(fyFromPeriod('122026'), '2026-27');
  assert.equal(fyFromPeriod('bad'), '');
  assert.equal(fyFromPeriod('132026'), '');
});

test('buildPeriodRange builds inclusive ranges and crosses FYs', () => {
  const range = buildPeriodRange({ fromMonth: 4, fromYear: 2026, toMonth: 9, toYear: 2026 });
  assert.deepEqual(
    range.items.map((item) => item.period),
    ['042026', '052026', '062026', '072026', '082026', '092026']
  );
  assert.equal(range.items[0].fy, '2026-27');
  assert.equal(range.items[0].label, 'Apr 2026');

  const cross = buildPeriodRange({ fromMonth: 1, fromYear: 2027, toMonth: 3, toYear: 2027 });
  assert.deepEqual(cross.items.map((item) => item.period), ['012027', '022027', '032027']);
  assert.equal(cross.items[0].fy, '2026-27');

  assert.match(buildPeriodRange({ fromMonth: 9, fromYear: 2026, toMonth: 4, toYear: 2026 }).error, /before/);
  assert.match(buildPeriodRange({ fromMonth: 1, fromYear: 2026, toMonth: 1, toYear: 2028 }).error, /24/);
  assert.match(buildPeriodRange({ fromMonth: 0, fromYear: 2026, toMonth: 3, toYear: 2026 }).error, /valid/);
});

test('buildPeriodRange returns all 19 months when a range crosses two FYs', () => {
  const range = buildPeriodRange({ fromMonth: 4, fromYear: 2025, toMonth: 10, toYear: 2026 });
  assert.equal(range.items.length, 19);
  assert.equal(range.items[0].period, '042025');
  assert.equal(range.items[0].fy, '2025-26');
  assert.equal(range.items[18].period, '102026');
  assert.equal(range.items[18].fy, '2026-27');
  assert.deepEqual(
    [...new Set(range.items.map((item) => item.fy))],
    ['2025-26', '2026-27']
  );
});

test('normalizeYearMonths parses objects, sorts by FY order and dedupes', () => {
  const months = normalizeYearMonths('2025-26', [
    { value: '032026', month: 'March' },
    { value: '042025', month: 'April' },
    { value: '052025', month: 'May' },
    { value: '042025', month: 'April duplicate' }
  ]);
  assert.deepEqual(months.map((item) => item.period), ['042025', '052025', '032026']);
  assert.equal(months[0].label, 'Apr 2025');
  assert.equal(months[2].label, 'Mar 2026');
});

test('normalizeYearMonths parses strings and falls back to a full 12-month FY', () => {
  const parsed = normalizeYearMonths('2024-25', ['April 2024', '202405', '05/2024']);
  assert.deepEqual(parsed.map((item) => item.period), ['042024', '052024']);

  const fallback = normalizeYearMonths('2025-26', []);
  assert.equal(fallback.length, 12);
  assert.equal(fallback[0].period, '042025');
  assert.equal(fallback[11].period, '032026');
});

test('fallbackYears starts with the current FY', () => {
  const years = fallbackYears(new Date(2026, 5, 1));
  assert.equal(years[0].year, '2026-27');
  assert.equal(years[0].months.length, 12);
  assert.ok(years.some((item) => item.year === '2017-18'));
});

test('parseDropdown handles nested Years and sorts newest first', () => {
  const years = parseDropdown({
    status: 1,
    data: {
      Years: [
        { year: '2024-25', months: [{ value: '042024', month: 'April' }] },
        { year: '2025-26', months: [{ value: '042025', month: 'April' }] }
      ]
    }
  });
  assert.equal(years.length, 2);
  assert.equal(years[0].year, '2025-26');
  assert.equal(years[0].months[0].period, '042025');
});

test('parseUstatus handles nested and direct payloads', () => {
  const nested = parseUstatus({
    status: 1,
    data: {
      gstin: '27aabcu9603r1zm',
      tradeNam: 'Acme Traders',
      sts: 'ACT',
      regType: 'Regular'
    }
  });
  assert.equal(nested.gstin, '27AABCU9603R1ZM');
  assert.equal(nested.name, 'Acme Traders');
  assert.equal(nested.status, 'Active');
  assert.equal(nested.regType, 'Regular');

  const direct = parseUstatus({
    gstin: '29AABCU9603R1Z5',
    bname: 'Direct Co',
    appStatus: 'S'
  });
  assert.equal(direct.name, 'Direct Co');
  assert.equal(direct.status, 'Suspended');
});

test('parseRoleStatus finds the requested return', () => {
  const payload = {
    status: 1,
    data: {
      userPref: 'M',
      user: [
        {
          returns: [
            { return_ty: 'GSTR1', status: 'FIL', arn: 'AA270425000001' },
            { return_ty: 'GSTR3B', status: 'NF' }
          ]
        }
      ]
    }
  };

  const g1 = parseRoleStatus(payload, 'GSTR1');
  assert.equal(g1.found, true);
  assert.equal(g1.isFiled, true);
  assert.equal(g1.label, 'Filed');
  assert.equal(g1.arn, 'AA270425000001');

  const g3b = parseRoleStatus(payload, 'GSTR3B');
  assert.equal(g3b.found, true);
  assert.equal(g3b.isFiled, false);
  assert.equal(g3b.notFiled, true);
  assert.equal(g3b.label, 'Not filed');

  const g2b = parseRoleStatus(payload, 'GSTR2B');
  assert.equal(g2b.found, false);
  assert.equal(g2b.label, '—');
});

test('parseFileInfo classifies available, generating and missing files', () => {
  const available = parseFileInfo({
    status: 1,
    data: {
      status: 0,
      url: ['https://files.gst.gov.in/returns/abc.zip'],
      date: '01-04-2026',
      time: '10:30'
    }
  });
  assert.equal(available.state, 'AVAILABLE');
  assert.equal(available.urls.length, 1);
  assert.equal(available.date, '01-04-2026');

  const generating = parseFileInfo({
    status: 1,
    data: { status: 1, msg: 'File generation is in progress' }
  });
  assert.equal(generating.state, 'GENERATING');

  const missing = parseFileInfo({
    status: 1,
    data: { status: 0, msg: 'No records found' }
  });
  assert.equal(missing.state, 'NOT_GENERATED');

  const rtn24 = parseFileInfo({
    status: 0,
    error: { error_cd: 'RTN_24', message: 'Not ready' }
  });
  assert.equal(rtn24.state, 'GENERATING');
  assert.equal(rtn24.errorCode, 'RTN_24');
});

test('classifyFilePayload accepts ZIP bytes and rejects portal error pages', () => {
  const zip = classifyFilePayload({
    contentType: 'application/zip',
    bytes: new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x00])
  });
  assert.equal(zip.ok, true);

  const denied = classifyFilePayload({
    contentType: 'text/html',
    text: '<html><body>Access Denied</body></html>',
    bytes: new Uint8Array([0x3c, 0x68, 0x74, 0x6d, 0x6c])
  });
  assert.equal(denied.ok, false);
  assert.equal(denied.code, 'ACCESS_DENIED');

  const login = classifyFilePayload({
    contentType: 'text/html',
    text: '<html><body>Please login</body></html>',
    bytes: new Uint8Array([0x3c])
  });
  assert.equal(login.code, 'SESSION');

  const expired = classifyFilePayload({
    contentType: 'text/html',
    text: '<html><body>The file link has expired</body></html>',
    bytes: new Uint8Array([0x3c])
  });
  assert.equal(expired.code, 'EXPIRED');

  const invalid = classifyFilePayload({
    contentType: 'application/octet-stream',
    bytes: new Uint8Array([0x00, 0x01, 0x02, 0x03])
  });
  assert.equal(invalid.code, 'INVALID_FILE');

  const empty = classifyFilePayload({ contentType: 'application/zip', bytes: new Uint8Array() });
  assert.equal(empty.code, 'EMPTY_FILE');
});

test('parse2bJson detects data and portal errors', () => {
  const good = parse2bJson({
    status: 1,
    data: {
      gstin: '27AABCU9603R1ZM',
      docdata: { b2b: [{ ctin: '27AABCU9603R1Z5' }] },
      fc: 2,
      gendt: '14-04-2026'
    }
  });
  assert.equal(good.ok, true);
  assert.equal(good.gstin, '27AABCU9603R1ZM');
  assert.equal(good.hasDoc, true);
  assert.equal(good.count, 2);

  const bad = parse2bJson({
    error: { error_cd: 'GTR2B-002', message: 'No data found' }
  });
  assert.equal(bad.ok, false);
  assert.match(bad.error, /No data found/);
});

test('parse2bProbe classifies availability without downloading a file', () => {
  const available = parse2bProbe({
    ok: true,
    gstin: '27AABCU9603R1ZM',
    gendt: '14-04-2026'
  });
  assert.equal(available.available, true);
  assert.equal(available.label, 'Available');
  assert.equal(available.gendt, '14-04-2026');

  const documents = parse2bProbe({ ok: true, hasDoc: true });
  assert.equal(documents.available, true);

  const missing = parse2bProbe({ ok: true, error: 'No data found for the period' });
  assert.equal(missing.available, false);
  assert.equal(missing.label, 'Not generated');

  const missingWithGstin = parse2bProbe({
    ok: true,
    gstin: '27AABCU9603R1ZM',
    error: 'No data found for the period'
  });
  assert.equal(missingWithGstin.available, false);

  const missingByCode = parse2bProbe({ ok: true, error: 'GTR2B-002' });
  assert.equal(missingByCode.available, false);

  const failed = parse2bProbe({ ok: false, error: 'The GSTR-2B endpoint returned HTTP 500.' });
  assert.equal(failed.available, null);
  assert.equal(failed.label, 'Check failed');

  const session = parse2bProbe({ session: true });
  assert.equal(session.session, true);
  assert.equal(session.available, null);

  const empty = parse2bProbe(null);
  assert.equal(empty.available, null);
  assert.equal(empty.label, 'Check failed');
});

test('buildDownloadPath creates a safe Chrome download path', () => {
  const path = buildDownloadPath({
    gstin: '27AABCU9603R1ZM',
    fy: '2025-26',
    returnKey: 'G9',
    period: '032026',
    ext: 'pdf'
  });
  assert.equal(
    path,
    '27AABCU9603R1ZM/2025-26/GSTR9/GSTR9_27AABCU9603R1ZM_032026.pdf'
  );

  const path3b = buildDownloadPath({
    gstin: '27AABCU9603R1ZM',
    fy: '2025-26',
    returnKey: 'G3B',
    period: '042025',
    ext: 'zip'
  });
  assert.equal(
    path3b,
    '27AABCU9603R1ZM/2025-26/GSTR3B/GSTR3B_27AABCU9603R1ZM_042025.zip'
  );

  const weird = buildDownloadPath({
    gstin: 'A/B..C',
    fy: 'FY*2025',
    returnKey: 'G1',
    period: '052025',
    ext: '.PDF'
  });
  assert.equal(weird.includes('..'), false);
  assert.equal(weird.includes('*'), false);
  assert.match(weird, /\.pdf$/);
});

test('sanitizeFilename removes path and control characters', () => {
  assert.equal(sanitizeFilename('a/b\\c:d*e?f"g<h>i|j', 'fallback'), 'a_b_c_d_e_f_g_h_i_j');
  assert.equal(sanitizeFilename('..', 'fallback'), 'fallback');
  assert.equal(sanitizeFilename('', 'fallback'), 'fallback');
});

test('friendlyError maps the common portal failures', () => {
  assert.match(friendlyError('anything', 401), /session has expired/i);
  assert.match(friendlyError('Too many requests', 429), /rate-limiting/i);
  assert.match(friendlyError('No records found', 200), /no file for this period/i);
  assert.match(friendlyError('Failed to fetch', 0), /Could not reach/i);
  assert.match(friendlyError('S0000 Downstream database', 500), /server error/i);
});
