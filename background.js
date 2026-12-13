/**
 * GST Return Kit - service worker.
 *
 * No backend, no account system, no telemetry. All GST requests run in the
 * user's authenticated return.gst.gov.in / gstr2b.gst.gov.in page context via
 * chrome.scripting, so the extension never handles or stores GST credentials.
 */

import {
  RETURN_META,
  normalizeReturnKey,
  parseUstatus,
  parseDropdown,
  parseRoleStatus,
  parseFileInfo,
  classifyFilePayload,
  parse2bJson,
  parse2bProbe,
  buildDownloadPath,
  friendlyError,
  fallbackYears,
  fyFromPeriod,
  annualPeriodFromFy
} from './lib/portal.js';
import {
  normalizeGstr1Return,
  buildGstr1Workbook,
  buildGstr1DownloadPath,
  normalizePeriods
} from './lib/gstr1.js';
import { buildXlsx, xlsxMimeType } from './lib/xlsx.js';
import { extractJsonFromZip } from './lib/zip.js';
import {
  normalizeGstr2bReturn,
  buildGstr2bWorkbook,
  buildGstr2bDownloadPath
} from './lib/gstr2b.js';
import {
  normalizeGstr3bReturn,
  buildGstr3bWorkbook,
  buildGstr3bDownloadPath
} from './lib/gstr3b.js';

const RETURN_RE = /^https:\/\/return\.gst\.gov\.in\//i;
const GSTR2B_RE = /^https:\/\/gstr2b\.gst\.gov\.in\//i;
const ANNUAL_RETURN_RE = /\/returns2\/auth\/annualreturn/i;
const ANNUAL_GSTR9_RE = /\/returns2\/auth\/gstr9(?:\/|$)/i;
const LOGIN_RE = /\/(?:login|logout)\b|accessdenied|error\/accessdenied/i;

const CONTEXT_TTL_MS = 15000;
const STATUS_TTL_MS = 30000;
const MAX_2B_JSON_BYTES = 45000000;
const FILE_STATE_PREFIX = 'gk_fs|';
const FILE_STATE_TTL_MS = 45 * 24 * 60 * 60 * 1000;
const PORTAL_FILE_EXPIRY_MS = 5 * 24 * 60 * 60 * 1000;
const GENERATION_GRACE_MS = 3 * 60 * 1000;
const MAX_PORTAL_FILE_BYTES = 60 * 1024 * 1024;
const MAX_GSTR1_XLSX_BYTES = 30 * 1024 * 1024;

let generationJob = null;
let gstr1XlsxJob = null;
let gstr2bXlsxJob = null;
let gstr3bXlsxJob = null;
let annualDashboard = { tabId: 0, fy: '' };

const cache = new Map();

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function cacheSet(key, value, ttlMs) {
  cache.set(key, { value, expires: Date.now() + ttlMs });
}

function cacheGet(key) {
  const hit = cache.get(key);
  if (!hit) return null;
  if (Date.now() > hit.expires) {
    cache.delete(key);
    return null;
  }
  return hit.value;
}

function parseJson(text) {
  if (typeof text !== 'string') return null;
  const value = text.trim();
  if (!value || value.startsWith('<')) return null;
  try {
    return JSON.parse(value);
  } catch {
    return null;
  }
}

function isSessionResponse(response) {
  if (!response) return false;
  if (response.status === 401 || response.status === 403) return true;
  const text = String(response.text || '');
  if (/^\s*</.test(text)) {
    return /login|user_pass|username|session\s*(?:has\s*)?expired|access\s*denied/i.test(text);
  }
  return /session\s*(?:has\s*)?expired|authtoken|logged out|login page|please login|login required|not logged in|access denied|unauthorized|signed out/i.test(text);
}

function sessionFailure(response) {
  const text = String(response?.text || '');
  const denied = /access\s*denied|accessdenied/i.test(text);
  return {
    ok: false,
    code: denied ? 'ACCESS_DENIED' : 'SESSION',
    state: denied ? 'ACCESS_DENIED' : 'SESSION',
    error: denied
      ? 'The GST portal returned Access Denied. Click Repair portal session, then retry.'
      : friendlyError(text || 'Session expired', response?.status || 401)
  };
}

function classifyOperationError(error, fallbackMessage) {
  const message = error && error.message ? error.message : fallbackMessage;
  if (error && error.code === 'ACCESS_DENIED') {
    return { ok: false, code: 'ACCESS_DENIED', state: 'ACCESS_DENIED', needsManual: false, error: message };
  }
  if (error && error.code === 'LOGIN') {
    return { ok: false, code: 'SESSION', state: 'SESSION', needsManual: false, error: message };
  }
  if (error && (error.code === 'HANDOFF_FAILED' || error.code === 'TIMEOUT' || error.code === 'TAB_CLOSED')) {
    return { ok: false, code: error.code, state: 'ERROR', needsManual: true, error: message };
  }
  const session = /session\s*(?:has\s*)?expired|please login|login required|not logged in|access denied|authtoken|logged out/i.test(message);
  return {
    ok: false,
    state: session ? 'SESSION' : 'ERROR',
    needsManual: !session,
    error: message
  };
}

async function queryTabs(patterns) {
  try {
    // Query without a URL filter, then match host prefixes ourselves. This
    // keeps the extension working with host permissions alone (no "tabs"
    // permission) while still exposing only GST tabs.
    const tabs = await chrome.tabs.query({});
    const prefixes = patterns.map((pattern) =>
      pattern.endsWith('*') ? pattern.slice(0, -1) : pattern
    );
    return tabs.filter((tab) => {
      const url = String(tab.url || '');
      return Boolean(url) && prefixes.some((prefix) => url.startsWith(prefix));
    });
  } catch {
    return [];
  }
}

async function getReturnTab() {
  const tabs = await queryTabs(['https://return.gst.gov.in/*']);
  if (!tabs.length) return null;
  const usable = tabs.filter((tab) =>
    !/accessdenied|\/(?:login|logout)\b/i.test(tab.url || ''));
  const pool = usable.length ? usable : tabs;
  const selected = pool.find((tab) => tab.active && /\/returns\/auth\//i.test(tab.url || '')) ||
    pool.find((tab) => /\/returns\/auth\//i.test(tab.url || '')) ||
    pool.find((tab) => tab.active) ||
    pool[0];
  if (selected && selected.status === 'loading') {
    try {
      await waitForTab(selected.id, RETURN_RE, 8000);
      return await chrome.tabs.get(selected.id);
    } catch {
      return await chrome.tabs.get(selected.id).catch(() => selected);
    }
  }
  return selected;
}

async function get2bTab() {
  const tabs = await queryTabs(['https://gstr2b.gst.gov.in/*']);
  return tabs.find((tab) => tab.active && GSTR2B_RE.test(tab.url || '')) ||
    tabs.find((tab) => GSTR2B_RE.test(tab.url || '')) ||
    tabs[0] ||
    null;
}

async function execInTab(tabId, func, args = []) {
  const results = await chrome.scripting.executeScript({
    target: { tabId },
    world: 'MAIN',
    func,
    args
  });
  return results && results[0] ? results[0].result : undefined;
}

function waitForTab(tabId, urlRe, timeoutMs = 25000) {
  return new Promise((resolve, reject) => {
    let done = false;
    let timer = null;
    const started = Date.now();

    const finish = (callback, value) => {
      if (done) return;
      done = true;
      if (timer) clearInterval(timer);
      try {
        chrome.tabs.onRemoved.removeListener(onRemoved);
      } catch {
        // no-op
      }
      callback(value);
    };

    const onRemoved = (removedId) => {
      if (removedId === tabId) finish(reject, new Error('The GST portal tab was closed.'));
    };

    const check = async () => {
      if (done) return;
      try {
        const tab = await chrome.tabs.get(tabId);
        if (done) return;
        const url = String(tab.url || '');
        if (LOGIN_RE.test(url)) {
          finish(reject, new Error('GST session expired. Log in again on the portal.'));
          return;
        }
        if (urlRe.test(url) && tab.status === 'complete') {
          finish(resolve, tab);
          return;
        }
        if (Date.now() - started > timeoutMs) {
          finish(reject, new Error('Timed out waiting for the GST page to load.'));
        }
      } catch {
        if (Date.now() - started > timeoutMs) {
          finish(reject, new Error('The GST portal tab is unavailable.'));
        }
      }
    };

    chrome.tabs.onRemoved.addListener(onRemoved);
    timer = setInterval(check, 500);
    check();
  });
}

async function reloadTabAndWait(tabId, urlRe) {
  await new Promise((resolve) => {
    try {
      chrome.tabs.reload(tabId, () => resolve());
    } catch {
      resolve();
    }
  });

  // tabs.reload's callback fires when the reload is initiated. Wait until the
  // tab is observably loading so waitForTab cannot accept the pre-reload page.
  for (let index = 0; index < 30; index += 1) {
    let tab = null;
    try {
      tab = await chrome.tabs.get(tabId);
    } catch {
      break;
    }
    if (!tab || tab.status === 'loading') break;
    await sleep(100);
  }

  await waitForTab(tabId, urlRe, 30000);
  await sleep(1500);
}

function portalError(code, message) {
  const error = new Error(message);
  error.code = code;
  return error;
}

function waitForTabComplete(tabId, timeoutMs = 25000) {
  return new Promise((resolve, reject) => {
    let done = false;
    let timer = null;
    const started = Date.now();

    const finish = (callback, value) => {
      if (done) return;
      done = true;
      if (timer) clearInterval(timer);
      try {
        chrome.tabs.onRemoved.removeListener(onRemoved);
      } catch {
        // no-op
      }
      callback(value);
    };

    const onRemoved = (removedId) => {
      if (removedId === tabId) finish(reject, portalError('TAB_CLOSED', 'The GST portal tab was closed.'));
    };

    const check = async () => {
      if (done) return;
      try {
        const tab = await chrome.tabs.get(tabId);
        if (done) return;
        if (tab.status === 'complete') {
          finish(resolve, tab);
          return;
        }
        if (Date.now() - started > timeoutMs) {
          finish(reject, portalError('TIMEOUT', 'Timed out waiting for the GST page to load.'));
        }
      } catch {
        if (Date.now() - started > timeoutMs) {
          finish(reject, portalError('TAB_CLOSED', 'The GST portal tab is unavailable.'));
        }
      }
    };

    chrome.tabs.onRemoved.addListener(onRemoved);
    timer = setInterval(check, 400);
    check();
  });
}

function getReturnTabBlocker(tab) {
  const url = String(tab && tab.url || '');
  if (/accessdenied/i.test(url)) {
    return {
      ok: false,
      code: 'ACCESS_DENIED',
      error: 'The GST portal is showing Access Denied on the return tab. Click Repair portal session, or log in again from services.gst.gov.in.'
    };
  }
  if (/\/(?:login|logout)\b/i.test(url)) {
    return {
      ok: false,
      code: 'SESSION',
      error: 'The GST portal tab is on the login/logout page. Log in again, then click Refresh.'
    };
  }
  return null;
}

async function findReturnOutcome(originTabId, timeoutMs = 20000) {
  const started = Date.now();
  while (Date.now() - started < timeoutMs) {
    const tabs = await queryTabs(['https://return.gst.gov.in/*']);
    const denied = tabs.find((tab) => /accessdenied/i.test(tab.url || ''));
    if (denied) return { state: 'ACCESS_DENIED', tab: denied };

    const ready = tabs.find((tab) =>
      /\/returns\/auth\/dashboard/i.test(tab.url || '') && tab.status === 'complete');
    if (ready) return { state: 'READY', tab: ready };

    if (originTabId) {
      const origin = await chrome.tabs.get(originTabId).catch(() => null);
      if (origin) {
        const url = String(origin.url || '');
        if (/accessdenied/i.test(url)) return { state: 'ACCESS_DENIED', tab: origin };
        if (/\/(?:login|logout)\b/i.test(url)) return { state: 'LOGIN', tab: origin };
        if (/\/returns\/auth\/dashboard/i.test(url) && origin.status === 'complete') {
          return { state: 'READY', tab: origin };
        }
      }
    }

    await sleep(400);
  }
  return { state: 'TIMEOUT', tab: null };
}

async function navigateTabAndWait(tabId, url, urlRe, timeoutMs = 25000) {
  try {
    await chrome.tabs.update(tabId, { url });
  } catch {
    throw portalError('TAB_CLOSED', 'The GST portal tab was closed.');
  }

  // Wait for the destination URL to appear. A reload of the old page can also
  // be "loading", so a loading check alone would race the old document.
  const start = Date.now();
  while (Date.now() - start < 10000) {
    const tab = await chrome.tabs.get(tabId).catch(() => null);
    if (!tab) throw portalError('TAB_CLOSED', 'The GST portal tab was closed.');
    if (urlRe.test(String(tab.url || ''))) break;
    await sleep(100);
  }

  return waitForTabComplete(tabId, timeoutMs);
}

async function openServicesLogin(tabId) {
  if (!tabId) return null;
  try {
    const tab = await navigateTabAndWait(
      tabId,
      'https://services.gst.gov.in/services/login',
      /\/services\/(?:login|auth\/login)/i,
      20000
    );
    await activateTab(tab);
    return {
      ok: false,
      code: 'LOGIN',
      tabId: tab.id,
      message: 'Your GST session is not active. Log in at services.gst.gov.in, then click Retry.'
    };
  } catch {
    return null;
  }
}

async function recoverFromAccessDenied(tab, options = {}) {
  const activate = Boolean(options.activate);
  if (!tab || !tab.id) {
    return {
      ok: false,
      code: 'ACCESS_DENIED',
      message: 'The GST portal denied access and no recovery tab was available. Log in again from services.gst.gov.in.'
    };
  }

  const tabId = tab.id;
  let servicesTab;
  try {
    servicesTab = await navigateTabAndWait(
      tabId,
      'https://services.gst.gov.in/services/auth/fowelcome',
      /^https:\/\/services\.gst\.gov\.in\//i,
      20000
    );
  } catch {
    return {
      ok: false,
      code: 'ACCESS_DENIED',
      message: 'Could not return to the services dashboard. Open services.gst.gov.in, log in, then click Retry.'
    };
  }

  const servicesUrl = String(servicesTab.url || '');
  if (/\/(?:login|logout)\b/i.test(servicesUrl)) {
    await activateTab(servicesTab);
    return {
      ok: false,
      code: 'LOGIN',
      tabId,
      message: 'Log in at services.gst.gov.in, then click Retry.'
    };
  }
  if (/accessdenied/i.test(servicesUrl)) {
    const login = await openServicesLogin(tabId);
    if (login) return login;
    return {
      ok: false,
      code: 'ACCESS_DENIED',
      tabId,
      message: 'The services dashboard also returned Access Denied. Log out, clear cookies for gst.gov.in, and log in again.'
    };
  }

  const click = await execInTab(tabId, pageClickReturnDashboard).catch(() => null);
  if (!click || !click.ok) {
    return {
      ok: false,
      code: 'HANDOFF_FAILED',
      tabId,
      message: 'Could not find the Return Dashboard link. Open it manually from the services dashboard, then click Retry.'
    };
  }

  const outcome = await findReturnOutcome(tabId, 20000);
  if (outcome.state === 'READY') {
    if (activate) await activateTab(outcome.tab);
    return { ok: true, tabId: outcome.tab.id, state: 'RETURN_READY' };
  }
  if (outcome.state === 'LOGIN') {
    await activateTab(outcome.tab);
    return {
      ok: false,
      code: 'LOGIN',
      tabId: outcome.tab.id,
      message: 'Log in at services.gst.gov.in, then click Retry.'
    };
  }
  return {
    ok: false,
    code: 'ACCESS_DENIED',
    tabId: outcome.tab?.id || tabId,
    message: 'The GST portal denied the return-dashboard handoff even after retrying. Log out, clear cookies for gst.gov.in, log in again from services.gst.gov.in, and click Retry.'
  };
}

async function ensureReturnHandoff(options = {}) {
  const activate = options.activate !== false;

  const returnTabs = await queryTabs(['https://return.gst.gov.in/*']);
  const deniedTab = returnTabs.find((tab) => /accessdenied/i.test(tab.url || ''));
  const readyTab = returnTabs.find((tab) =>
    /\/returns\/auth\/dashboard/i.test(tab.url || '') && tab.status === 'complete');

  if (readyTab) {
    if (activate) await activateTab(readyTab);
    return { ok: true, tabId: readyTab.id, state: 'RETURN_READY' };
  }
  if (deniedTab) {
    return recoverFromAccessDenied(deniedTab, { activate });
  }

  const restoredReturn = await ensureReturnsDashboardFromAnnual();
  if (restoredReturn) {
    if (activate) await activateTab(restoredReturn);
    return { ok: true, tabId: restoredReturn.id, state: 'RETURN_READY' };
  }

  const servicesTabs = await queryTabs(['https://services.gst.gov.in/*']);
  let servicesTab = servicesTabs.find((tab) =>
    /\/services\/auth\/(?:dashboard|fowelcome|taxpayerdashboard|welcome)/i.test(tab.url || ''));

  if (!servicesTab) {
    const annualTab = await getAnnualTab();
    if (annualTab) {
      const click = await execInTab(annualTab.id, pageClickServicesDashboard).catch(() => null);
      if (click && click.ok) {
        servicesTab = await waitForTabUrl(
          annualTab.id,
          /services\.gst\.gov\.in\/services\/auth\/(?:dashboard|fowelcome)/i,
          20000
        ).catch(() => null);
      }
    }
  }

  if (!servicesTab) {
    const loginTab = servicesTabs.find((tab) =>
      /\/services\/(?:login|auth\/login)/i.test(tab.url || ''));
    if (loginTab) {
      await activateTab(loginTab);
      return {
        ok: false,
        code: 'LOGIN',
        tabId: loginTab.id,
        message: 'Log in at services.gst.gov.in, then click Retry.'
      };
    }

    let created;
    try {
      created = await chrome.tabs.create({
        url: 'https://services.gst.gov.in/services/auth/fowelcome',
        active: false
      });
    } catch {
      return {
        ok: false,
        code: 'HANDOFF_FAILED',
        message: 'Could not open the GST services dashboard. Open it manually, log in, then click Retry.'
      };
    }

    try {
      servicesTab = await waitForTabComplete(created.id, 25000);
    } catch {
      return {
        ok: false,
        code: 'HANDOFF_FAILED',
        message: 'The GST services dashboard did not load. Open services.gst.gov.in, log in, then click Retry.'
      };
    }
  } else if (servicesTab.status === 'loading') {
    servicesTab = await waitForTabComplete(servicesTab.id, 15000).catch(() => servicesTab);
  }

  const servicesUrl = String(servicesTab.url || '');
  if (/\/(?:login|logout)\b/i.test(servicesUrl)) {
    await activateTab(servicesTab);
    return {
      ok: false,
      code: 'LOGIN',
      tabId: servicesTab.id,
      message: 'Log in at services.gst.gov.in, then click Retry.'
    };
  }
  if (/accessdenied/i.test(servicesUrl)) {
    const login = await openServicesLogin(servicesTab.id);
    if (login) return login;
    return recoverFromAccessDenied(servicesTab, { activate });
  }

  const click = await execInTab(servicesTab.id, pageClickReturnDashboard).catch(() => null);
  if (!click || !click.ok) {
    return {
      ok: false,
      code: 'HANDOFF_FAILED',
      message: 'Could not find the Return Dashboard link. Open it manually from the services dashboard, then click Retry.'
    };
  }

  const outcome = await findReturnOutcome(servicesTab.id, 20000);
  if (outcome.state === 'READY') {
    if (activate) await activateTab(outcome.tab);
    return { ok: true, tabId: outcome.tab.id, state: 'RETURN_READY' };
  }
  if (outcome.state === 'LOGIN') {
    await activateTab(outcome.tab);
    return {
      ok: false,
      code: 'LOGIN',
      tabId: outcome.tab.id,
      message: 'Log in at services.gst.gov.in, then click Retry.'
    };
  }
  if (outcome.state === 'ACCESS_DENIED') {
    return recoverFromAccessDenied(outcome.tab, { activate });
  }

  return {
    ok: false,
    code: 'TIMEOUT',
    message: 'The GST portal did not open the Return Dashboard. Open it manually from the services dashboard, then click Retry.'
  };
}

async function ensureDashboardTab() {
  const handoff = await ensureReturnHandoff({ activate: false });
  if (!handoff.ok) {
    throw portalError(handoff.code, handoff.message || 'Could not open the GST Return Dashboard.');
  }
  const tab = await chrome.tabs.get(handoff.tabId).catch(() => null);
  if (!tab) {
    throw portalError('HANDOFF_FAILED', 'The Return Dashboard tab was closed.');
  }
  await sleep(800);
  return tab;
}

async function ensureG1Tab() {
  const tabs = await queryTabs(['https://return.gst.gov.in/*']);
  let existing = tabs.find((tab) => /\/returns\/auth\/gstr1(?:\/|$)/i.test(tab.url || ''));
  if (existing && /accessdenied/i.test(existing.url || '')) {
    try {
      await chrome.tabs.remove(existing.id);
    } catch {
      // no-op
    }
    existing = null;
  }
  if (existing) {
    if (/\/(?:login|logout)\b/i.test(existing.url || '')) {
      throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
    }
    if (existing.status === 'loading') {
      try {
        existing = await waitForTabComplete(existing.id, 12000);
      } catch {
        existing = await chrome.tabs.get(existing.id).catch(() => existing);
      }
    }
    const existingUrl = String(existing.url || '');
    if (/accessdenied/i.test(existingUrl)) {
      throw portalError('ACCESS_DENIED', 'GSTR-1 is showing Access Denied. Open GSTR-1 from the Return Dashboard, then retry.');
    }
    if (/\/(?:login|logout)\b/i.test(existingUrl)) {
      throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
    }
    await sleep(700);
    return existing;
  }

  const handoff = await ensureReturnHandoff({ activate: false });
  if (!handoff.ok) {
    throw portalError(handoff.code, handoff.message || 'Could not establish the GST return session.');
  }

  const created = await chrome.tabs.create({
    url: 'https://return.gst.gov.in/returns/auth/gstr1',
    active: false
  });
  let tab;
  try {
    tab = await waitForTabComplete(created.id, 30000);
  } catch (error) {
    throw portalError('HANDOFF_FAILED', error.message || 'The GSTR-1 page did not load.');
  }

  const url = String(tab.url || '');
  if (/accessdenied/i.test(url)) {
    throw portalError('ACCESS_DENIED', 'GSTR-1 is showing Access Denied. Open GSTR-1 from the Return Dashboard, then retry.');
  }
  if (/\/(?:login|logout)\b/i.test(url)) {
    throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
  }
  if (!/\/returns\/auth\/gstr1(?:\/|$)/i.test(url)) {
    throw portalError('HANDOFF_FAILED', 'The GSTR-1 page did not open. Open it manually from the Return Dashboard.');
  }
  await sleep(1500);
  return tab;
}

async function ensure3bTab() {
  const tabs = await queryTabs(['https://return.gst.gov.in/*']);
  let existing = tabs.find((tab) => /\/returns\/auth\/gstr3b(?:\/|$)/i.test(tab.url || ''));
  if (existing && /accessdenied/i.test(existing.url || '')) {
    try {
      await chrome.tabs.remove(existing.id);
    } catch {
      // no-op
    }
    existing = null;
  }
  if (existing) {
    if (/\/(?:login|logout)\b/i.test(existing.url || '')) {
      throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
    }
    if (existing.status === 'loading') {
      try {
        existing = await waitForTabComplete(existing.id, 12000);
      } catch {
        existing = await chrome.tabs.get(existing.id).catch(() => existing);
      }
    }
    const existingUrl = String(existing.url || '');
    if (/accessdenied/i.test(existingUrl)) {
      throw portalError('ACCESS_DENIED', 'GSTR-3B is showing Access Denied. Open GSTR-3B from the Return Dashboard, then retry.');
    }
    if (/\/(?:login|logout)\b/i.test(existingUrl)) {
      throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
    }
    await sleep(700);
    return existing;
  }

  const handoff = await ensureReturnHandoff({ activate: false });
  if (!handoff.ok) {
    throw portalError(handoff.code, handoff.message || 'Could not establish the GST return session.');
  }

  const created = await chrome.tabs.create({
    url: 'https://return.gst.gov.in/returns/auth/gstr3b',
    active: false
  });
  let tab;
  try {
    tab = await waitForTabComplete(created.id, 30000);
  } catch (error) {
    throw portalError('HANDOFF_FAILED', error.message || 'The GSTR-3B page did not load.');
  }

  const url = String(tab.url || '');
  if (/accessdenied/i.test(url)) {
    throw portalError('ACCESS_DENIED', 'GSTR-3B is showing Access Denied. Open GSTR-3B from the Return Dashboard, then retry.');
  }
  if (/\/(?:login|logout)\b/i.test(url)) {
    throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
  }
  if (!/\/returns\/auth\/(?:gstr3b|dashboard)/i.test(url)) {
    throw portalError('HANDOFF_FAILED', 'The GSTR-3B page did not open. Open it manually from the Return Dashboard.');
  }
  await sleep(1500);
  return tab;
}

async function ensure2bTab(period = '', fy = '') {
  let existing = await get2bTab();
  if (existing && /accessdenied/i.test(existing.url || '')) {
    try {
      await chrome.tabs.remove(existing.id);
    } catch {
      // no-op
    }
    existing = null;
  }
  if (existing) {
    if (/\/(?:login|logout)\b/i.test(existing.url || '')) {
      throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
    }
    if (existing.status === 'loading') {
      try {
        existing = await waitForTabComplete(existing.id, 12000);
      } catch {
        existing = await chrome.tabs.get(existing.id).catch(() => existing);
      }
    }
    const existingUrl = String(existing.url || '');
    if (/accessdenied/i.test(existingUrl)) {
      throw portalError('ACCESS_DENIED', 'GSTR-2B is showing Access Denied. Open GSTR-2B once from the portal Return Dashboard, then retry.');
    }
    if (/\/(?:login|logout)\b/i.test(existingUrl)) {
      throw portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
    }
    await sleep(500);
    return existing;
  }

  // Never direct-open the GSTR-2B subdomain: GSTN treats that as a second
  // session and can invalidate the whole login. Open it through the Return
  // Dashboard's own GSTR-2B DOWNLOAD link instead.
  const handoff = await ensureReturnHandoff({ activate: false });
  if (!handoff.ok) {
    throw portalError(handoff.code, handoff.message || 'Could not open the GST Return Dashboard.');
  }
  const dashboard = await chrome.tabs.get(handoff.tabId).catch(() => null);
  if (!dashboard) throw portalError('HANDOFF_FAILED', 'The Return Dashboard tab was closed.');

  if (/^\d{6}$/.test(String(period || ''))) {
    const selected = await setDashboardPeriod(dashboard.id, period, fy);
    if (!selected.ok) {
      throw portalError(
        'HANDOFF_FAILED',
        'Could not select ' + period + ' on the GST Return Dashboard for GSTR-2B.'
      );
    }
  }

  const action = await clickTileWithRetry(dashboard.id, 'G2B', 'DOWNLOAD', 15000);
  if (!action.ok) {
    throw portalError(
      'HANDOFF_FAILED',
      'Could not open GSTR-2B from the Return Dashboard. Make sure GSTR-2B is available for this period.'
    );
  }

  const tab = await waitForTabUrl(
    dashboard.id,
    /gstr2b\.gst\.gov\.in\/gstr2b\/auth\/gstr2bdwld/i,
    20000
  );
  if (!tab) {
    throw portalError('HANDOFF_FAILED', 'The GSTR-2B download page did not open from the Return Dashboard.');
  }
  await waitForTabComplete(tab.id, 20000).catch(() => null);
  await sleep(800);
  return tab;
}

async function getAnnualTab() {
  const tabs = await queryTabs(['https://return.gst.gov.in/*']);
  return tabs.find((tab) => /\/returns2\/auth\/(?:annualreturn|gstr9(?:\/|$))/i.test(tab.url || '')) || null;
}

async function getActivePortalTab() {
  try {
    const tabs = await chrome.tabs.query({ active: true });
    const tab = (tabs || []).find((item) => /gst\.gov\.in\//i.test(item.url || '')) ||
      (tabs && tabs[0]) || null;
    const url = String(tab?.url || '');
    const annualTab = await getAnnualTab();
    const returnTab = await getReturnTab();
    if (/\/returns2\/auth\/(?:annualreturn|gstr9(?:\/|$))/i.test(url)) {
      return { ok: true, kind: 'annual', url, annualTab: Boolean(annualTab), returnTab: Boolean(returnTab) };
    }
    if (/\/returns\/auth\//i.test(url)) {
      return { ok: true, kind: 'returns', url, annualTab: Boolean(annualTab), returnTab: Boolean(returnTab) };
    }
    if (/services\.gst\.gov\.in\/services\/auth\//i.test(url)) {
      return { ok: true, kind: 'services', url, annualTab: Boolean(annualTab), returnTab: Boolean(returnTab) };
    }
    return { ok: true, kind: 'other', url, annualTab: Boolean(annualTab), returnTab: Boolean(returnTab) };
  } catch {
    return { ok: false, kind: 'other', url: '', annualTab: false, returnTab: false };
  }
}

async function getServicesTab() {
  const tabs = await queryTabs(['https://services.gst.gov.in/*']);
  return tabs.find((tab) =>
    /\/services\/auth\/(?:fowelcome|taxpayerdashboard|dashboard|welcome)/i.test(tab.url || '')) ||
    tabs.find((tab) => /\/services\/auth\//i.test(tab.url || '')) ||
    null;
}

async function waitForAnnualTab(previousIds = null, timeoutMs = 25000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const tabs = await queryTabs(['https://return.gst.gov.in/*']);
    const tab = tabs.find((candidate) =>
      ANNUAL_RETURN_RE.test(candidate.url || '') &&
      (!previousIds || !previousIds.has(candidate.id)));
    if (tab) return tab;
    await sleep(250);
  }
  return null;
}

async function annualTabFailure(tabId) {
  const tab = await chrome.tabs.get(tabId).catch(() => null);
  const url = String(tab?.url || '');
  if (/accessdenied|services\/error\/accessdenied/i.test(url)) {
    return portalError(
      'ACCESS_DENIED',
      'The GST portal returned Access Denied. Log in again from services.gst.gov.in, then retry.'
    );
  }
  if (/\/(?:login|logout)\b/i.test(url)) {
    return portalError('LOGIN', 'Log in at services.gst.gov.in, then retry.');
  }
  return null;
}

async function ensureServicesDashboard() {
  const existing = await getServicesTab();
  if (existing) return existing;

  const returnTab = await getReturnTab();
  if (!returnTab) return null;

  const click = await execInTab(returnTab.id, pageClickServicesDashboard).catch(() => null);
  if (!click || !click.ok) return null;

  const tab = await waitForTabUrl(
    returnTab.id,
    /services\.gst\.gov\.in\/services\/auth\/(?:dashboard|fowelcome)/i,
    20000
  ).catch(() => null);
  if (tab) {
    await waitForTabComplete(tab.id, 20000).catch(() => null);
    return tab;
  }

  const failure = await annualTabFailure(returnTab.id);
  if (failure) throw failure;
  return null;
}

async function ensureAnnualReturnPage() {
  let tab = await getAnnualTab();
  if (tab && ANNUAL_RETURN_RE.test(tab.url || '')) return tab;

  if (tab) {
    const previous = new Set(
      (await queryTabs(['https://return.gst.gov.in/*'])).map((item) => item.id)
    );
    const click = await execInTab(tab.id, pageClickAnnualReturn).catch(() => null);
    if (click && click.ok) {
      const annual = await waitForAnnualTab(previous, 15000) ||
        await waitForTabUrl(tab.id, ANNUAL_RETURN_RE, 15000).catch(() => null);
      if (annual) return annual;
      const failure = await annualTabFailure(tab.id);
      if (failure) throw failure;
    }
  }

  let services = await getServicesTab();
  if (!services) {
    services = await ensureServicesDashboard();
  }
  if (!services) {
    throw portalError(
      'NO_TAB',
      'Open the GST Return Dashboard or services dashboard first, then retry.'
    );
  }

  const previous = new Set(
    (await queryTabs(['https://return.gst.gov.in/*'])).map((item) => item.id)
  );
  await waitForTabComplete(services.id, 20000).catch(() => null);
  await activateTab(services);
  await sleep(400);
  const click = await retryPageAction(services.id, pageClickAnnualReturn, [], 15000);
  if (!click || !click.ok) {
    throw portalError(
      'HANDOFF_FAILED',
      'Could not find the Annual Return link on the services dashboard. Open the Annual Return page manually and retry.'
    );
  }

  let annual = await waitForAnnualTab(previous, 20000);
  if (!annual) {
    annual = await waitForTabUrl(services.id, ANNUAL_RETURN_RE, 20000).catch(() => null);
  }
  if (!annual) {
    const failure = await annualTabFailure(services.id);
    if (failure) throw failure;
    throw portalError('HANDOFF_FAILED', 'The GST Annual Return page did not open.');
  }
  return annual;
}

async function waitForAnnualTiles(tabId, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  let last = null;
  while (Date.now() < deadline) {
    const tiles = await execInTab(tabId, pageReadAnnualTiles).catch(() => null);
    if (tiles && tiles.gstr9) return tiles;
    last = tiles;
    await sleep(300);
  }
  return last;
}

async function selectAnnualFy(tabId, fy) {
  let selected = null;
  const deadline = Date.now() + 12000;
  while (Date.now() < deadline) {
    selected = await execInTab(tabId, pageSelectAnnualFy, [fy]).catch(() => null);
    if (selected && selected.ok) break;
    await sleep(300);
  }
  if (!selected || !selected.ok) {
    throw portalError(
      'HANDOFF_FAILED',
      'Could not select FY ' + fy + ' on the GST Annual Return page.'
    );
  }
  await sleep(1200);
  const tiles = await waitForAnnualTiles(tabId);
  if (!tiles || !tiles.gstr9) {
    throw portalError(
      'HANDOFF_FAILED',
      'Could not read the GSTR-9 tile for FY ' + fy + '. Open the Annual Return page and retry.'
    );
  }
  return tiles;
}

async function waitForGstr9Page(tabId, timeoutMs = 20000, dashboardOnly = false, before = null) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const tab = await chrome.tabs.get(tabId).catch(() => null);
    const url = String(tab?.url || '');
    if (/\/returns2\/auth\/gstr9\/dashboard/i.test(url)) return tab;
    if (!dashboardOnly && /\/returns2\/auth\/gstr9\/questionnaire/i.test(url)) return tab;

    const tabs = await queryTabs(['https://return.gst.gov.in/*']);
    const candidates = tabs.filter((candidate) =>
      candidate.id === tabId || !before || !before.has(candidate.id));
    const g9 = candidates.find((candidate) => /\/returns2\/auth\/gstr9\/dashboard/i.test(candidate.url || '')) ||
      (!dashboardOnly
        ? candidates.find((candidate) => /\/returns2\/auth\/gstr9\/questionnaire/i.test(candidate.url || ''))
        : null);
    if (g9) return g9;
    await sleep(250);
  }
  return null;
}

async function openGstr9Dashboard(fy) {
  const current = await getAnnualTab();
  if (current && /\/returns2\/auth\/gstr9\/dashboard/i.test(current.url || '')) {
    const dash = await execInTab(current.id, pageReadGstr9DashboardStatus).catch(() => null);
    if (dash && dash.fy === fy) {
      annualDashboard = { tabId: current.id, fy };
      return current;
    }
  }

  if (annualDashboard.tabId && annualDashboard.fy === fy) {
    const existing = await chrome.tabs.get(annualDashboard.tabId).catch(() => null);
    if (existing && /\/returns2\/auth\/gstr9\/dashboard/i.test(existing.url || '')) {
      return existing;
    }
    annualDashboard = { tabId: 0, fy: '' };
  }

  const tab = await ensureAnnualReturnPage();
  const tiles = await selectAnnualFy(tab.id, fy);
  const action = tiles.gstr9.filed ? 'view' : 'auto';
  const before = new Set(
    (await queryTabs(['https://return.gst.gov.in/*'])).map((item) => item.id)
  );
  const click = await execInTab(tab.id, pageClickGstr9Tile, [action]).catch(() => null);
  if (!click || !click.ok) {
    throw portalError(
      'HANDOFF_FAILED',
      'Could not open the GSTR-9 dashboard for FY ' + fy + '.'
    );
  }

  let g9 = await waitForGstr9Page(tab.id, 20000, false, before);
  if (!g9) {
    throw portalError('HANDOFF_FAILED', 'The GSTR-9 page did not open from the Annual Return page.');
  }

  if (/\/returns2\/auth\/gstr9\/questionnaire/i.test(g9.url || '')) {
    await waitForTabComplete(g9.id, 20000).catch(() => null);
    await sleep(400);

    let answer = null;
    let dashboard = null;
    for (let attempt = 0; attempt < 2; attempt += 1) {
      if (attempt > 0) await sleep(600);
      answer = await execInTab(g9.id, pageAnswerAnnualQuestionnaire).catch(() => null);
      dashboard = await waitForGstr9Page(g9.id, 20000, true, before);
      if (dashboard) break;
    }

    if (!dashboard) {
      throw portalError(
        'HANDOFF_FAILED',
        'Could not continue from the GSTR-9 questionnaire (' +
          (answer?.reason || 'no dashboard') + ').'
      );
    }
    g9 = dashboard;
  }

  await waitForTabComplete(g9.id, 30000).catch(() => null);
  await sleep(1000);
  annualDashboard = { tabId: g9.id, fy };
  return g9;
}

async function ensureReturnsDashboardFromAnnual() {
  const annualTab = await getAnnualTab();
  if (!annualTab) return null;

  const click = await retryPageAction(annualTab.id, pageClickReturnsDashboard, [], 10000);
  if (!click || !click.ok) return null;

  const tab = await waitForTabUrl(
    annualTab.id,
    /\/returns\/auth\/dashboard/i,
    20000
  ).catch(() => null);
  if (!tab) return null;
  await waitForTabComplete(tab.id, 20000).catch(() => null);
  return tab;
}

function annualStatusResult(fy, gstin, gstr9, gstr9c) {
  return {
    ok: true,
    fy,
    period: annualPeriodFromFy(fy),
    gstin: String(gstin || '').toUpperCase(),
    gstr9: {
      filed: Boolean(gstr9?.filed),
      label: gstr9?.filed ? 'Filed' : 'Not filed',
      due: String(gstr9?.due || '')
    },
    gstr9c: {
      locked: !gstr9?.filed,
      label: !gstr9?.filed ? 'Locked until GSTR-9 is filed' : 'Available',
      due: String(gstr9c?.due || '')
    }
  };
}

async function getAnnualStatus(fy, gstin) {
  const current = await getAnnualTab();
  if (!current) {
    return {
      ok: false,
      code: 'ANNUAL_NOT_OPEN',
      error: 'Open Annual Return for FY ' + fy + ', then retry.'
    };
  }

  const url = String(current.url || '');
  if (/\/returns2\/auth\/gstr9\/dashboard/i.test(url)) {
    const dash = await execInTab(current.id, pageReadGstr9DashboardStatus).catch(() => null);
    if (dash && dash.fy === fy) {
      annualDashboard = { tabId: current.id, fy };
      return annualStatusResult(fy, gstin, dash, null);
    }
    return {
      ok: false,
      code: 'ANNUAL_NOT_OPEN',
      error: 'Open Annual Return for FY ' + fy + ', then retry.'
    };
  }

  if (ANNUAL_RETURN_RE.test(url)) {
    const tiles = await selectAnnualFy(current.id, fy);
    annualDashboard = { tabId: 0, fy: '' };
    return annualStatusResult(fy, gstin, tiles.gstr9, tiles.gstr9c);
  }

  return {
    ok: false,
    code: 'ANNUAL_NOT_OPEN',
    error: 'Open Annual Return for FY ' + fy + ', then retry.'
  };
}

async function openAnnualReturn() {
  const tab = await ensureAnnualReturnPage();
  await activateTab(tab);
  return { ok: true, tabId: tab.id, url: tab.url };
}

function downloadSuffix(filename, suffix) {
  const safe = String(suffix || '').replace(/[^a-z0-9_-]/gi, '_').slice(0, 40);
  return safe
    ? String(filename).replace(/(\.[a-z0-9]+)$/i, '_' + safe + '$1')
    : String(filename);
}

function annualDownloadFailure(result, fallback) {
  const message = String(result?.message || result?.error || fallback);
  const generating = result?.code === 'GENERATING' ||
    /generat|in progress|accepted|wait up to|revisit/i.test(message);
  if (generating) {
    return {
      ok: false,
      code: 'GENERATING',
      state: 'GENERATING',
      error: message
    };
  }
  if (result?.code === 'LOGIN') {
    return {
      ok: false,
      code: 'SESSION',
      state: 'SESSION',
      error: message
    };
  }
  return {
    ok: false,
    code: result?.code || 'ANNUAL_DOC_FAILED',
    state: 'ERROR',
    error: message
  };
}

function annualArchiveResult(results, label) {
  const saved = results
    .filter((result) => result.status === 'fulfilled')
    .map((result) => result.value.filename);
  const failures = results
    .filter((result) => result.status === 'rejected')
    .map((result) => result.reason?.message || String(result.reason || ''))
    .filter(Boolean);

  if (!saved.length) {
    const firstFailure = results.find((result) => result.status === 'rejected')?.reason;
    if (firstFailure && firstFailure.code) throw firstFailure;
    throw portalError('DOWNLOAD_FAILED', failures[0] || ('Could not save the ' + label + '.'));
  }

  const message = saved.length === 1
    ? 'Saved ' + saved[0]
    : 'Saved ' + saved.length + ' ' + label + 's.';
  return {
    ok: true,
    partial: failures.length > 0,
    filename: saved.length === 1 ? saved[0] : saved[0] + ' +' + (saved.length - 1) + ' more',
    message: failures.length
      ? message + ' ' + failures.length + ' failed: ' + failures[0]
      : message
  };
}

async function downloadAnnualArchive(tab, fy, docId, gstin) {
  const period = annualPeriodFromFy(fy);
  if (docId === 'table8a') {
    const info = await retryPageAction(
      tab.id,
      pageGstr9Table8a,
      [gstin, fy, period],
      30000
    );
    if (!info || !info.ok) {
      return annualDownloadFailure(info, 'Could not read the Table 8A documents.');
    }

    const ids = Array.isArray(info.docIds) && info.docIds.length
      ? info.docIds
      : Array.from(
          { length: Math.max(0, Number(info.docCount) || 0) },
          (_, index) => index + 1
        );
    if (!ids.length) {
      return {
        ok: false,
        code: 'NO_DOCUMENTS',
        state: 'ERROR',
        error: info.message || 'The portal did not return a Table 8A document.'
      };
    }

    const gstinValue = String(info.gstin || gstin || '').toUpperCase() || 'GSTIN';
    const fyValue = String(info.fy || fy || '');
    const results = await Promise.allSettled(ids.map(async (docNumber) => {
      let file = await execInTab(
        tab.id,
        pageFetchGstr9Table8aFile,
        [gstinValue, fyValue, docNumber]
      ).catch(() => null);
      if (file && file.code === 'NOT_READY') {
        await sleep(1500);
        file = await execInTab(
          tab.id,
          pageFetchGstr9Table8aFile,
          [gstinValue, fyValue, docNumber]
        ).catch(() => null);
      }
      if (!file || !file.ok) {
        throw portalError(
          file?.code || 'DOWNLOAD_FAILED',
          file?.message || 'Could not fetch the Table 8A document from the portal.'
        );
      }
      const saved = await savePortalArchive(file, {
        gstin: gstinValue,
        fy: fyValue,
        period,
        docSuffix: '8A-' + docNumber
      });
      if (!saved.ok) {
        throw portalError(saved.code || 'DOWNLOAD_FAILED', saved.error || 'Could not save the Table 8A document.');
      }
      return saved;
    }));
    return annualArchiveResult(results, 'Table 8A document');
  }

  if (docId === 'table12') {
    const info = await retryPageAction(tab.id, pageGstr9Table12, [period], 30000);
    if (!info || !info.ok) {
      return annualDownloadFailure(info, 'Could not read the Table 12 HSN file.');
    }

    const numbers = Array.isArray(info.fileNums) && info.fileNums.length
      ? info.fileNums
      : Array.from(
          { length: Math.max(0, Number(info.fileCount) || 0) },
          (_, index) => index + 1
        );
    const directUrls = Array.isArray(info.fileUrls) ? info.fileUrls : [];
    if (!numbers.length && !directUrls.length) {
      return {
        ok: false,
        code: 'NO_DOCUMENTS',
        state: 'ERROR',
        error: info.message || 'The portal did not return a Table 12 HSN file.'
      };
    }

    const gstinValue = String(info.gstin || gstin || '').toUpperCase() || 'GSTIN';
    const targets = directUrls.length
      ? directUrls
      : numbers.map((fileNumber) =>
          'https://return.gst.gov.in/returns/auth/api/offline/download/url' +
          '?rtn_prd=' + encodeURIComponent(period) +
          '&rtn_typ=GSTR9&file_num=' + encodeURIComponent(fileNumber) +
          '&file_type=R9_HSN'
        );
    const results = await Promise.allSettled(targets.map(async (url, index) => {
      const value = String(url || '');
      const match = /_(\d+)\.zip(?:\?|$)/i.exec(value);
      const fileNumber = match ? match[1] : index + 1;
      const ext = /\.xlsx(?:\?|$)/i.test(value) ? 'xlsx' : 'zip';
      const filename = downloadSuffix(buildDownloadPath({
        gstin: gstinValue,
        fy,
        returnKey: 'G9',
        period,
        ext
      }), 'HSN-' + fileNumber);
      return startDownloadAndWait(url, filename, 180000);
    }));
    return annualArchiveResult(results, 'Table 12 HSN file');
  }

  return null;
}

async function downloadAnnualDocument(fy, docId, gstin) {
  try {
    const tab = await openGstr9Dashboard(fy);
    const archive = await downloadAnnualArchive(tab, fy, docId, gstin);
    if (archive) return archive;

    await execInTab(tab.id, pageInstallFileCapture, ['pdf']).catch(() => null);
    const click = await retryPageAction(tab.id, pageClickGstr9Pdf, [docId], 15000);
    if (!click || !click.ok) {
      return {
        ok: false,
        state: 'ERROR',
        error: pageFailureText(click, 'Could not find the GSTR-9 document button.')
      };
    }

    const capture = await waitForPageCapture(tab.id, 'pdf', 45000);
    if (!capture) {
      return {
        ok: false,
        state: 'ERROR',
        error: 'The portal did not produce the GSTR-9 PDF. The dashboard is open; click the document button and retry.'
      };
    }

    const saved = await savePortalCapture(capture, {
      returnKey: 'G9',
      period: annualPeriodFromFy(fy),
      fy,
      gstin,
      docSuffix: docId
    });
    return { ...saved, docId };
  } catch (error) {
    return classifyOperationError(error, 'Could not download the GSTR-9 document.');
  }
}

function startDownloadApi(options) {
  return new Promise((resolve, reject) => {
    chrome.downloads.download(options, (downloadId) => {
      if (chrome.runtime.lastError) {
        reject(new Error(chrome.runtime.lastError.message));
        return;
      }
      resolve(downloadId);
    });
  });
}

function searchDownload(downloadId) {
  return new Promise((resolve) => {
    chrome.downloads.search({ id: downloadId }, (items) => {
      resolve(items && items[0] ? items[0] : null);
    });
  });
}

async function startDownload(url, filename) {
  const value = String(url || '');
  if (!/^(https:\/\/|data:)/i.test(value)) {
    throw new Error('The portal returned an invalid file URL.');
  }
  const downloadId = await startDownloadApi({
    url: value,
    filename,
    saveAs: false,
    conflictAction: 'uniquify'
  });
  await sleep(800);
  const item = await searchDownload(downloadId);
  if (item && item.state === 'interrupted') {
    throw new Error(item.error || 'Chrome could not save the downloaded file.');
  }
  return { downloadId, filename };
}

async function discardDownload(downloadId) {
  await new Promise((resolve) => {
    try {
      chrome.downloads.removeFile(downloadId, () => {
        void chrome.runtime.lastError;
        resolve();
      });
    } catch {
      resolve();
    }
  });
  await new Promise((resolve) => {
    try {
      chrome.downloads.erase({ id: downloadId }, () => {
        void chrome.runtime.lastError;
        resolve();
      });
    } catch {
      resolve();
    }
  });
}

async function startDownloadAndWait(url, filename, timeoutMs = 180000) {
  const value = String(url || '');
  if (!/^(https:\/\/|data:)/i.test(value)) {
    throw new Error('The portal returned an invalid file URL.');
  }
  const downloadId = await startDownloadApi({
    url: value,
    filename,
    saveAs: false,
    conflictAction: 'uniquify'
  });

  const deadline = Date.now() + timeoutMs;
  let item = null;
  while (Date.now() < deadline) {
    await sleep(500);
    item = await searchDownload(downloadId);
    if (!item) continue;
    if (item.state === 'interrupted') {
      throw new Error(item.error || 'Chrome could not save the downloaded file.');
    }
    if (item.state === 'complete') break;
  }

  if (!item || item.state !== 'complete') {
    try {
      chrome.downloads.cancel(downloadId);
    } catch {
      // no-op
    }
    throw new Error('The download did not finish. Try again.');
  }

  const mime = String(item.mime || '').toLowerCase();
  const errorPage = /text\/html|application\/json|text\/plain/.test(mime);
  if (!item.fileSize || errorPage) {
    await discardDownload(downloadId);
    throw portalError(
      errorPage ? 'LOGIN' : 'DOWNLOAD_FAILED',
      errorPage
        ? 'The portal returned a login or error page instead of the file. Log in again and retry.'
        : 'Chrome saved an empty file. Try again.'
    );
  }

  const actual = String(item.filename || '').split(/[\\/]/).pop() || filename;
  return {
    downloadId,
    filename: actual,
    path: String(item.filename || ''),
    size: item.fileSize,
    mime
  };
}

function textToBase64(text) {
  const bytes = new TextEncoder().encode(text);
  let binary = '';
  const chunkSize = 0x8000;
  for (let index = 0; index < bytes.length; index += chunkSize) {
    binary += String.fromCharCode.apply(null, bytes.subarray(index, index + chunkSize));
  }
  return btoa(binary);
}

function bytesToBase64(bytes) {
  let binary = '';
  const chunkSize = 0x8000;
  for (let index = 0; index < bytes.length; index += chunkSize) {
    binary += String.fromCharCode.apply(null, bytes.subarray(index, index + chunkSize));
  }
  return btoa(binary);
}

/* ------------------------------------------------------------------------- */
/* Persistent file state (survives popup close, worker restart and browser   */
/* restart). No credentials or file contents are stored, only status flags.  */
/* ------------------------------------------------------------------------- */

function localGet(keys) {
  return new Promise((resolve) => {
    try {
      chrome.storage.local.get(keys, (items) => {
        void chrome.runtime.lastError;
        resolve(items || {});
      });
    } catch {
      resolve({});
    }
  });
}

function localSet(items) {
  return new Promise((resolve) => {
    try {
      chrome.storage.local.set(items, () => {
        void chrome.runtime.lastError;
        resolve();
      });
    } catch {
      resolve();
    }
  });
}

function localRemove(keys) {
  return new Promise((resolve) => {
    try {
      chrome.storage.local.remove(keys, () => {
        void chrome.runtime.lastError;
        resolve();
      });
    } catch {
      resolve();
    }
  });
}

function fileStateKey(gstin, fy, returnKey, period) {
  return FILE_STATE_PREFIX +
    String(gstin || '').trim().toUpperCase() + '|' +
    String(fy || '').trim() + '|' +
    String(returnKey || '').trim().toUpperCase() + '|' +
    String(period || '').trim();
}

async function readFileRecord(gstin, fy, returnKey, period) {
  const key = fileStateKey(gstin, fy, returnKey, period);
  const items = await localGet(key);
  const record = items[key];
  return record && typeof record === 'object' ? record : null;
}

async function writeFileRecord(gstin, fy, returnKey, period, patch) {
  const key = fileStateKey(gstin, fy, returnKey, period);
  const items = await localGet(key);
  const previous = items[key] && typeof items[key] === 'object' ? items[key] : {};
  const record = { ...previous, ...patch, updatedAt: Date.now() };
  if (record.value === 'generating' && !record.startedAt) record.startedAt = Date.now();
  if (!record.checkedAt) record.checkedAt = Date.now();
  await localSet({ [key]: record });
  return record;
}

function fileValueForInfo(state) {
  if (state === 'AVAILABLE') return 'ready';
  if (state === 'GENERATING') return 'generating';
  if (state === 'NOT_GENERATED') return 'none';
  return 'error';
}

async function persistFileInfo(gstin, fy, returnKey, period, info, extra = {}) {
  const previous = await readFileRecord(gstin, fy, returnKey, period);
  const value = fileValueForInfo(info?.state);
  const patch = {
    value,
    checkedAt: Date.now(),
    genDate: String(info?.date || ''),
    genTime: String(info?.time || ''),
    message: String(info?.message || ''),
    ...extra
  };
  if (value === 'generating') {
    patch.startedAt = previous?.value === 'generating' && previous.startedAt
      ? previous.startedAt
      : Date.now();
  } else {
    patch.startedAt = 0;
  }
  return writeFileRecord(gstin, fy, returnKey, period, patch);
}

function isFreshReadyRecord(record) {
  return record?.value === 'ready' &&
    Date.now() - Number(record.checkedAt || record.updatedAt || 0) < PORTAL_FILE_EXPIRY_MS;
}

function isRecentGenerationRecord(record) {
  return record?.value === 'generating' &&
    Date.now() - Number(record.startedAt || record.checkedAt || 0) < GENERATION_GRACE_MS;
}

async function listFileRecords(gstin, fy) {
  const all = await localGet(null);
  const wantedGstin = String(gstin || '').trim().toUpperCase();
  const wantedFy = String(fy || '').trim();
  const now = Date.now();
  const records = { G3B: {}, G1: {}, G2B: {} };
  const staleUpdates = {};
  const staleRemovals = [];

  for (const [key, record] of Object.entries(all)) {
    if (!key.startsWith(FILE_STATE_PREFIX) || !record || typeof record !== 'object') continue;
    const parts = key.slice(FILE_STATE_PREFIX.length).split('|');
    if (parts.length !== 4) continue;
    const [recordGstin, recordFy, returnKey, period] = parts;
    if (recordGstin !== wantedGstin || recordFy !== wantedFy) continue;
    if (!records[returnKey]) continue;

    const touched = Number(record.updatedAt || record.checkedAt || 0);
    if (touched && now - touched > FILE_STATE_TTL_MS) {
      staleRemovals.push(key);
      continue;
    }

    const copy = { ...record };
    if (copy.value === 'ready') {
      const checked = Number(copy.checkedAt || copy.updatedAt || 0);
      if (checked && now - checked > PORTAL_FILE_EXPIRY_MS) {
        copy.value = 'expired';
        copy.message = 'The portal file link is older than 5 days. Generate a fresh file.';
        staleUpdates[key] = { ...copy, updatedAt: now };
      }
    }
    records[returnKey][period] = copy;
  }

  if (staleRemovals.length) await localRemove(staleRemovals);
  if (Object.keys(staleUpdates).length) await localSet(staleUpdates);
  return records;
}

function isGstFileUrl(value) {
  try {
    const url = new URL(value);
    return url.protocol === 'https:' && /(^|\.)gst\.gov\.in$/i.test(url.hostname);
  } catch {
    return false;
  }
}

async function fetchPortalFile(url, timeoutMs = 120000) {
  let value = String(url || '').trim();
  if (value.startsWith('//')) value = 'https:' + value;
  else if (value.startsWith('/')) value = 'https://return.gst.gov.in' + value;
  if (!isGstFileUrl(value)) {
    return {
      ok: false,
      code: 'INVALID_URL',
      error: 'The GST portal returned an unexpected file URL.'
    };
  }

  let response;
  try {
    response = await fetch(value, {
      credentials: 'include',
      cache: 'no-store',
      redirect: 'follow',
      signal: AbortSignal.timeout(timeoutMs)
    });
  } catch (error) {
    return {
      ok: false,
      code: 'NETWORK',
      error: 'Could not fetch the generated file from the GST portal: ' +
        String(error && error.message || error)
    };
  }

  if (/(?:\/login|\/logout|accessdenied)/i.test(String(response.url || ''))) {
    return {
      ok: false,
      code: 'SESSION',
      error: 'The GST session expired while downloading the file. Log in again, then retry.'
    };
  }

  const contentType = response.headers.get('content-type') || '';
  const declaredLength = Number(response.headers.get('content-length') || 0);
  if (declaredLength > MAX_PORTAL_FILE_BYTES) {
    return {
      ok: false,
      code: 'TOO_LARGE',
      error: 'The generated file is larger than this extension will save in one piece.'
    };
  }

  let buffer;
  try {
    buffer = await response.arrayBuffer();
  } catch (error) {
    return {
      ok: false,
      code: 'NETWORK',
      error: 'The GST portal file download was interrupted: ' +
        String(error && error.message || error)
    };
  }

  const bytes = new Uint8Array(buffer);
  if (bytes.length > MAX_PORTAL_FILE_BYTES) {
    return {
      ok: false,
      code: 'TOO_LARGE',
      error: 'The generated file is larger than this extension will save in one piece.'
    };
  }

  let text = '';
  if (/text\/|html|xml|json/i.test(contentType) || (bytes.length && bytes[0] === 0x3c)) {
    try {
      text = new TextDecoder().decode(bytes.slice(0, 12000));
    } catch {
      text = '';
    }
  }

  const verdict = classifyFilePayload({ contentType, text, bytes });
  if (!verdict.ok) {
    if ((response.status === 401 || response.status === 403) && verdict.code === 'INVALID_FILE') {
      return {
        ok: false,
        code: 'SESSION',
        error: 'The GST session expired while downloading the file. Log in again, then retry.'
      };
    }
    if (!response.ok && verdict.code === 'INVALID_FILE') {
      return {
        ok: false,
        code: 'HTTP_' + response.status,
        error: 'The portal file download failed (HTTP ' + response.status + ').'
      };
    }
    return verdict;
  }

  return { ok: true, bytes, contentType: contentType || 'application/zip' };
}

async function downloadPortalZip(url, filename) {
  const fetched = await fetchPortalFile(url);
  if (!fetched.ok) return fetched;

  try {
    const dataUrl = 'data:application/zip;base64,' + bytesToBase64(fetched.bytes);
    const download = await startDownload(dataUrl, filename);
    return { ok: true, downloadId: download.downloadId, filename: download.filename };
  } catch (error) {
    return {
      ok: false,
      code: 'DOWNLOAD_FAILED',
      error: error && error.message ? error.message : 'Chrome could not save the downloaded file.'
    };
  }
}

function createDownloadCapture(kind, timeoutMs) {
  let settled = false;
  let timer = null;
  let resolvePromise;
  const promise = new Promise((resolve) => {
    resolvePromise = resolve;
  });

  const cleanup = () => {
    if (timer) clearTimeout(timer);
    try {
      chrome.downloads.onCreated.removeListener(onCreated);
    } catch {
      // no-op
    }
  };

  const finish = (item) => {
    if (settled) return;
    settled = true;
    cleanup();
    resolvePromise(item || null);
  };

  const matches = (item) => {
    const hay = [item?.url, item?.finalUrl, item?.filename, item?.mime]
      .filter(Boolean)
      .join(' ')
      .toLowerCase();
    if (!hay || /application\/json|\.json\b/i.test(hay)) return false;
    if (kind === 'pdf') return /pdf/i.test(hay) || /^blob:/i.test(hay);
    if (kind === 'excel') return /xls|spreadsheet|excel|\.zip\b/i.test(hay) || /^blob:/i.test(hay);
    return /gst\.gov\.in|^blob:|^data:/i.test(hay);
  };

  const onCreated = (item) => {
    if (matches(item)) finish(item);
  };

  chrome.downloads.onCreated.addListener(onCreated);
  timer = setTimeout(() => finish(null), timeoutMs);
  return { promise, cancel: () => finish(null) };
}

async function triggerWithDownloadCapture(tabId, func, args, kind, timeoutMs) {
  const capture = createDownloadCapture(kind, timeoutMs);
  let result;
  try {
    result = await execInTab(tabId, func, args);
  } catch (error) {
    capture.cancel();
    return {
      ok: false,
      reason: 'inject_failed',
      error: String(error && error.message || error)
    };
  }

  if (!result || !result.ok) {
    capture.cancel();
    return {
      ok: false,
      reason: result?.reason || 'trigger_failed',
      result
    };
  }

  const download = await capture.promise;
  if (download) {
    return { ok: true, download, result };
  }
  return { ok: false, reason: 'download_timeout', result };
}

function base64ToBytes(base64) {
  const binary = atob(String(base64 || ''));
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

async function waitForTabUrl(tabId, urlRe, timeoutMs = 25000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const tab = await chrome.tabs.get(tabId).catch(() => null);
    if (!tab) return null;
    if (urlRe.test(String(tab.url || ''))) return tab;
    await sleep(150);
  }
  return null;
}

async function clickTileWithRetry(tabId, returnKey, action, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  let last = null;
  while (Date.now() < deadline) {
    last = await execInTab(tabId, pageFindReturnTileAction, [returnKey, action]).catch(() => null);
    if (last && last.ok) return last;
    await sleep(500);
  }
  return last || { ok: false, reason: 'tile_timeout' };
}

async function waitForPageCapture(tabId, kind, timeoutMs = 45000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const capture = await execInTab(tabId, pageReadCapturedFile, [kind]).catch(() => null);
    if (capture && capture.base64) return capture;
    await sleep(500);
  }
  return null;
}

async function savePortalCapture(capture, meta) {
  const kind = meta.returnKey === 'G2B' ? 'xlsx' : 'pdf';
  if (!capture || !capture.base64) {
    return { ok: false, code: 'NO_CAPTURE', error: 'The portal did not produce file data.' };
  }

  let bytes;
  try {
    bytes = base64ToBytes(capture.base64);
  } catch {
    return { ok: false, code: 'INVALID_FILE', error: 'The captured file could not be decoded.' };
  }

  const valid = kind === 'pdf'
    ? bytes.length > 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46
    : bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4b;
  if (!valid) {
    return {
      ok: false,
      code: 'INVALID_FILE',
      error: kind === 'pdf'
        ? 'The portal returned data that is not a valid PDF.'
        : 'The portal returned data that is not a valid XLSX file.'
    };
  }

  const ext = kind === 'pdf' ? 'pdf' : 'xlsx';
  let filename = buildDownloadPath({
    gstin: meta.gstin || 'GSTIN',
    fy: meta.fy,
    returnKey: meta.returnKey,
    period: meta.period,
    ext
  });
  if (meta.docSuffix) {
    const suffix = String(meta.docSuffix).replace(/[^a-z0-9_-]/gi, '_').slice(0, 40);
    if (suffix) filename = filename.replace(/(\.[a-z0-9]+)$/i, '_' + suffix + '$1');
  }
  const mime = kind === 'pdf'
    ? 'application/pdf'
    : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  try {
    const dataUrl = 'data:' + mime + ';base64,' + capture.base64;
    const download = await startDownload(dataUrl, filename);
    return {
      ok: true,
      downloadId: download.downloadId,
      filename: download.filename,
      message: 'Saved ' + download.filename
    };
  } catch (error) {
    return {
      ok: false,
      code: 'DOWNLOAD_FAILED',
      error: error && error.message ? error.message : 'Chrome could not save the captured file.'
    };
  }
}

async function savePortalArchive(capture, meta) {
  if (!capture || !capture.base64) {
    return { ok: false, code: 'NO_CAPTURE', error: 'The portal did not produce file data.' };
  }

  let bytes;
  try {
    bytes = base64ToBytes(capture.base64);
  } catch {
    return { ok: false, code: 'INVALID_FILE', error: 'The captured file could not be decoded.' };
  }

  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    return {
      ok: false,
      code: 'INVALID_FILE',
      error: 'The portal returned data that is not a valid ZIP file.'
    };
  }

  let filename = buildDownloadPath({
    gstin: meta.gstin || 'GSTIN',
    fy: meta.fy,
    returnKey: 'G9',
    period: meta.period,
    ext: 'zip'
  });
  if (meta.docSuffix) {
    filename = downloadSuffix(filename, meta.docSuffix);
  }

  try {
    const dataUrl = 'data:application/zip;base64,' + capture.base64;
    const download = await startDownloadAndWait(dataUrl, filename, 120000);
    return {
      ok: true,
      downloadId: download.downloadId,
      filename: download.filename,
      message: 'Saved ' + download.filename
    };
  } catch (error) {
    return {
      ok: false,
      code: 'DOWNLOAD_FAILED',
      error: error && error.message ? error.message : 'Chrome could not save the captured file.'
    };
  }
}

/* ------------------------------------------------------------------------- */
/* Page-world functions (serialized into the GST tab by chrome.scripting).    */
/* They must be completely self-contained.                                    */
/* ------------------------------------------------------------------------- */

async function pageBootstrap() {
  const readAt = () => {
    try {
      const nodes = [document.body, document.documentElement, document.querySelector('[ng-app]')].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (!injector) continue;
          const http = injector.get('$http');
          const token = http && http.defaults && http.defaults.headers &&
            http.defaults.headers.common && http.defaults.headers.common.at;
          if (token) return token;
        } catch {
          // keep looking
        }
      }
      return sessionStorage.getItem('at') || localStorage.getItem('at') || '';
    } catch {
      return '';
    }
  };

  const request = async (url) => {
    try {
      const headers = {
        Accept: 'application/json, text/plain, */*',
        'X-Requested-With': 'XMLHttpRequest'
      };
      const at = readAt();
      if (at) headers.at = at;
      const response = await fetch(url, {
        credentials: 'include',
        cache: 'no-store',
        headers,
        signal: AbortSignal.timeout(15000)
      });
      return {
        status: response.status,
        ok: response.ok,
        text: await response.text(),
        contentType: response.headers.get('content-type') || '',
        error: ''
      };
    } catch (error) {
      return {
        status: 0,
        ok: false,
        text: '',
        contentType: '',
        error: String(error && error.message || error)
      };
    }
  };

  const [ustatus, dropdown] = await Promise.all([
    request('/services/api/ustatus'),
    request('/returns/auth/api/dropdown')
  ]);

  let ls = { gstin: '', name: '' };
  try {
    const raw = localStorage.getItem('userdetails');
    if (raw) {
      const parsed = JSON.parse(raw);
      ls = {
        gstin: String(parsed.gstin || parsed.authGstin || ''),
        name: String(parsed.tradeNam || parsed.tradeName || parsed.bname ||
          parsed.legalName || parsed.lgnm || parsed.userName || '')
      };
    }
    if (!ls.gstin) {
      ls.gstin = String(localStorage.getItem('gstin') ||
        localStorage.getItem('_rp_current_gstin') || '');
    }
  } catch {
    // no-op
  }

  return { ustatus, dropdown, ls };
}

async function pageRoleStatuses(periods) {
  const readAt = () => {
    try {
      const nodes = [document.body, document.documentElement, document.querySelector('[ng-app]')].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (!injector) continue;
          const http = injector.get('$http');
          const token = http && http.defaults && http.defaults.headers &&
            http.defaults.headers.common && http.defaults.headers.common.at;
          if (token) return token;
        } catch {
          // keep looking
        }
      }
      return sessionStorage.getItem('at') || localStorage.getItem('at') || '';
    } catch {
      return '';
    }
  };

  const headers = {
    Accept: 'application/json, text/plain, */*',
    'X-Requested-With': 'XMLHttpRequest'
  };
  const at = readAt();
  if (at) headers.at = at;

  const output = {};
  for (const period of periods) {
    try {
      const response = await fetch(
        '/returns/auth/api/rolestatus?rtn_prd=' + encodeURIComponent(period) + '&_=' + Date.now(),
        { credentials: 'include', cache: 'no-store', headers, signal: AbortSignal.timeout(12000) }
      );
      output[period] = {
        status: response.status,
        ok: response.ok,
        text: await response.text(),
        error: ''
      };
    } catch (error) {
      output[period] = {
        status: 0,
        ok: false,
        text: '',
        error: String(error && error.message || error)
      };
    }
    await new Promise((resolve) => setTimeout(resolve, 150));
  }
  return output;
}

async function pageOffline(apiType, period, flag) {
  const readAt = () => {
    try {
      const nodes = [document.body, document.documentElement, document.querySelector('[ng-app]')].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (!injector) continue;
          const http = injector.get('$http');
          const token = http && http.defaults && http.defaults.headers &&
            http.defaults.headers.common && http.defaults.headers.common.at;
          if (token) return token;
        } catch {
          // keep looking
        }
      }
      return sessionStorage.getItem('at') || localStorage.getItem('at') || '';
    } catch {
      return '';
    }
  };

  const headers = {
    Accept: 'application/json, text/plain, */*',
    'X-Requested-With': 'XMLHttpRequest'
  };
  const at = readAt();
  if (at) headers.at = at;

  const url = '/returns/auth/api/offline/download/generate?rtn_typ=' +
    encodeURIComponent(apiType) +
    '&rtn_prd=' + encodeURIComponent(period) +
    '&flag=' + (flag ? '1' : '0') +
    '&_=' + Date.now();

  try {
    const response = await fetch(url, {
      credentials: 'include',
      cache: 'no-store',
      headers,
      signal: AbortSignal.timeout(30000)
    });
    return {
      status: response.status,
      ok: response.ok,
      text: await response.text(),
      error: ''
    };
  } catch (error) {
    return {
      status: 0,
      ok: false,
      text: '',
      error: String(error && error.message || error)
    };
  }
}

async function pageGstr3bJson(period) {
  const readAt = () => {
    try {
      const nodes = [document.body, document.documentElement, document.querySelector('[ng-app]')].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (!injector) continue;
          const http = injector.get('$http');
          const token = http && http.defaults && http.defaults.headers &&
            http.defaults.headers.common && http.defaults.headers.common.at;
          if (token) return token;
        } catch {
          // keep looking
        }
      }
      return sessionStorage.getItem('at') || localStorage.getItem('at') || '';
    } catch {
      return '';
    }
  };

  const headers = {
    Accept: 'application/json, text/plain, */*',
    'X-Requested-With': 'XMLHttpRequest'
  };
  const at = readAt();
  if (at) headers.at = at;

  const request = async (url) => {
    try {
      const response = await fetch(url, {
        credentials: 'include',
        cache: 'no-store',
        headers,
        signal: AbortSignal.timeout(30000)
      });
      const text = await response.text();
      if (response.status === 401 || response.status === 403) {
        return { session: true, status: response.status, text };
      }
      if (!response.ok) return { status: response.status, text };
      let json = null;
      try {
        json = JSON.parse(text);
      } catch {
        return { status: response.status, text, invalid: true };
      }
      return { status: response.status, json, text };
    } catch (error) {
      return { status: 0, error: String(error && error.message || error), text: '' };
    }
  };

  const nilShape = () => ({
    sup_details: {
      osup_det: { txval: 0, iamt: 0, camt: 0, samt: 0, csamt: 0 },
      osup_zero: { txval: 0, iamt: 0, csamt: 0 },
      osup_nil_exmp: { txval: 0 },
      isup_rev: { txval: 0, iamt: 0, camt: 0, samt: 0, csamt: 0 },
      osup_nongst: { txval: 0 }
    },
    inter_sup: { unreg_details: [], comp_details: [], uin_details: [] },
    itc_elg: {
      itc_avl: [],
      itc_rev: [],
      itc_net: { iamt: 0, camt: 0, samt: 0, csamt: 0 },
      itc_inelg: []
    },
    intr_ltfee: {
      intr_details: { iamt: 0, camt: 0, samt: 0, csamt: 0 },
      ltfee_details: { iamt: 0, camt: 0, samt: 0, csamt: 0 }
    }
  });

  try {
    const summary = await request('/returns/auth/api/gstr3b/summary?rtn_prd=' + encodeURIComponent(period));
    if (summary.session) return { ok: false, session: true, status: summary.status, error: 'Session expired' };
    if (summary.error) return { ok: false, error: summary.error };

    const summaryRoot = summary.json;
    let data = summaryRoot?.data ?? summaryRoot;
    if (data && data.r3b && typeof data.r3b === 'object') data = data.r3b;
    if (data && data.data && typeof data.data === 'object' && !data.gstin && !data.sup_details) {
      data = data.data;
    }

    let usable = Boolean(data && typeof data === 'object' && !Array.isArray(data) &&
      (data.sup_details || data.gstr3b || data.gstr3bSummary || data.itc_elg));

    if (!usable) {
      const generated = await request('/returns/auth/api/gstr3b/getgenpdf?rtn_prd=' + encodeURIComponent(period));
      if (generated.session) {
        return { ok: false, session: true, status: generated.status, error: 'Session expired' };
      }
      let generatedData = generated.json?.data?.r3b || generated.json?.data || generated.json;
      if (generatedData && generatedData.data && typeof generatedData.data === 'object' &&
          !generatedData.gstin && !generatedData.sup_details) {
        generatedData = generatedData.data;
      }
      if (generatedData && typeof generatedData === 'object' &&
          (generatedData.gstin || generatedData.sup_details)) {
        data = generatedData;
        usable = true;
      }
    }

    if (!usable) {
      const form = await request('/returns/auth/api/formdetails?rtn_prd=' +
        encodeURIComponent(period) + '&rtn_typ=GSTR3B');
      if (form.session) return { ok: false, session: true, status: form.status, error: 'Session expired' };
      const formData = form.json?.data || form.json || {};
      const isNil = String(formData.isnil || '').toUpperCase() === 'Y';
      if (isNil) {
        data = {
          ...nilShape(),
          gstin: String(formData.gstin || ''),
          ret_period: period,
          isnil: 'Y',
          arn: formData.arn || '',
          fil_dt: formData.fil_dt || ''
        };
        usable = true;
      }
    }

    if (!usable) {
      return {
        ok: false,
        error: 'The GST portal did not return a GSTR-3B summary for this period. Check that it is filed and try Refresh first.'
      };
    }

    const payable = await request('/returns/auth/api/gstr3b/taxpayble?rtn_prd=' + encodeURIComponent(period));
    if (payable.session) {
      return { ok: false, session: true, status: payable.status, error: 'Session expired' };
    }
    const payableRoot = payable.json;
    const payableData = payableRoot?.data ??
      (payableRoot && (payableRoot.bal || payableRoot.returnsDbCdredList) ? payableRoot : null);
    if (payableData && typeof payableData === 'object') {
      data.taxpayble = payableData;
    } else if (!data.taxpayble || typeof data.taxpayble !== 'object') {
      data.taxpayble = {};
    }

    const rootGstin = summaryRoot?.gstin || summaryRoot?.data?.gstin || '';
    data.gstin = String(data.gstin || rootGstin || '');
    data.ret_period = String(data.ret_period || period);

    return { ok: true, json: data, gstin: data.gstin };
  } catch (error) {
    return { ok: false, error: String(error && error.message || error) };
  }
}

async function pageGet2bMerged(period) {
  const readAt = () => {
    try {
      const nodes = [document.body, document.documentElement, document.querySelector('[ng-app]')].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (!injector) continue;
          const http = injector.get('$http');
          const token = http && http.defaults && http.defaults.headers &&
            http.defaults.headers.common && http.defaults.headers.common.at;
          if (token) return token;
        } catch {
          // keep looking
        }
      }
      return sessionStorage.getItem('at') || localStorage.getItem('at') || '';
    } catch {
      return '';
    }
  };

  const headers = {
    Accept: 'application/json, text/plain, */*',
    'X-Requested-With': 'XMLHttpRequest'
  };
  const at = readAt();
  if (at) headers.at = at;

  const get = async (fn) => {
    const url = '/gstr2b/auth/api/gstr2b/getjson?rtnprd=' + encodeURIComponent(period) +
      (fn ? '&fn=' + encodeURIComponent(String(fn)) : '') +
      '&_=' + Date.now();
    try {
      const response = await fetch(url, {
        credentials: 'include',
        cache: 'no-store',
        headers,
        signal: AbortSignal.timeout(30000)
      });
      const text = await response.text();
      if (response.status === 401 || response.status === 403) {
        return { session: true, status: response.status, text };
      }
      if (!response.ok) return { status: response.status, text };
      let json;
      try {
        json = JSON.parse(text);
      } catch {
        return { invalid: true, status: response.status, text };
      }
      return { status: response.status, json, text };
    } catch (error) {
      return { status: 0, invalid: true, text: '', error: String(error && error.message || error) };
    }
  };

  const first = await get(null);
  if (first.session) return { ok: false, session: true, status: first.status, error: 'Session expired' };
  if (first.invalid) return { ok: false, error: 'GSTR-2B returned an invalid response', text: String(first.text || '').slice(0, 300) };
  if (!first.json) return { ok: false, error: 'GSTR-2B returned an empty response' };

  const root = first.json;
  let data = root.data && typeof root.data === 'object' ? root.data : root;
  const firstError = root.error?.message || root.error?.error_cd || root.errorCode ||
    data.error_msg || data.message || '';
  if (firstError && !data.docdata && !data.gstin) {
    return { ok: false, error: String(firstError), code: String(root.error?.error_cd || root.errorCode || '') };
  }

  const total = Math.max(Number(data.fc || 0) || 0, Number(data.fcRej || 0) || 0);
  if (total > 60) return { ok: false, error: 'GSTR-2B returned too many file chunks (' + total + ').' };

  const mergeSuppliers = (baseArr, addArr) => {
    for (const item of addArr) {
      if (!item || typeof item !== 'object') {
        baseArr.push(item);
        continue;
      }
      const key = item.ctin || item.gstin;
      if (!key) {
        baseArr.push(item);
        continue;
      }
      const existing = baseArr.find((candidate) => candidate &&
        (candidate.ctin === key || candidate.gstin === key));
      if (!existing) {
        baseArr.push(item);
        continue;
      }
      for (const prop of ['inv', 'nt', 'boe', 'doclist', 'docs', 'items']) {
        if (Array.isArray(item[prop])) {
          if (!Array.isArray(existing[prop])) existing[prop] = [];
          existing[prop].push(...item[prop]);
        }
      }
      for (const prop of ['trdnm', 'cname', 'trade_name', 'lgnm', 'supfildt', 'supprd', 'typ', 'cfs']) {
        if (!existing[prop] && item[prop]) existing[prop] = item[prop];
      }
    }
  };

  const mergeDocData = (base, add) => {
    if (!add || typeof add !== 'object') return;
    for (const key of Object.keys(add)) {
      if (!Array.isArray(add[key])) {
        if (!(key in base)) base[key] = add[key];
        continue;
      }
      if (!Array.isArray(base[key])) base[key] = [];
      if (['b2b', 'b2ba', 'cdnr', 'cdnra', 'isd', 'isda', 'impgsez', 'eco', 'ecoa', 'ecom', 'ecoma'].includes(key)) {
        mergeSuppliers(base[key], add[key]);
      } else {
        base[key].push(...add[key]);
      }
    }
  };

  const docdata = data.docdata && typeof data.docdata === 'object' ? data.docdata : {};
  const docdataRej = data.docdataRej && typeof data.docdataRej === 'object' ? data.docdataRej : {};

  for (let index = 1; index <= total; index += 1) {
    await new Promise((resolve) => setTimeout(resolve, 150));
    const chunk = await get(index);
    if (chunk.session) return { ok: false, session: true, status: chunk.status, error: 'Session expired' };
    if (chunk.invalid || !chunk.json) {
      return { ok: false, error: 'GSTR-2B chunk ' + index + ' returned an invalid response' };
    }
    const chunkRoot = chunk.json;
    const chunkData = chunkRoot.data && typeof chunkRoot.data === 'object' ? chunkRoot.data : chunkRoot;
    mergeDocData(docdata, chunkData.docdata);
    mergeDocData(docdataRej, chunkData.docdataRej);
  }

  if (Object.keys(docdata).length) data.docdata = docdata;
  if (Object.keys(docdataRej).length) data.docdataRej = docdataRej;

  return {
    ok: true,
    json: data,
    gstin: String(data.gstin || root.gstin || ''),
    chunks: total,
    hasDoc: Boolean(Object.keys(docdata).length)
  };
}

async function pageProbe2b(period) {
  const text = String(period || '');
  if (!/^\d{6}$/.test(text)) return { ok: false, status: 0, error: 'Invalid period.' };

  const readAt = () => {
    try {
      const nodes = [document.body, document.documentElement, document.querySelector('[ng-app]')].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (!injector) continue;
          const http = injector.get('$http');
          const token = http && http.defaults && http.defaults.headers &&
            http.defaults.headers.common && http.defaults.headers.common.at;
          if (token) return token;
        } catch {
          // keep looking
        }
      }
      return sessionStorage.getItem('at') || localStorage.getItem('at') || '';
    } catch {
      return '';
    }
  };

  const headers = {
    Accept: 'application/json, text/plain, */*',
    'X-Requested-With': 'XMLHttpRequest'
  };
  const at = readAt();
  if (at) headers.at = at;

  try {
    const response = await fetch(
      '/gstr2b/auth/api/gstr2b/getjson?rtnprd=' + encodeURIComponent(text) + '&_=' + Date.now(),
      {
        credentials: 'include',
        cache: 'no-store',
        headers,
        signal: AbortSignal.timeout(20000)
      }
    );
    const body = await response.text();
    if (response.status === 401 || response.status === 403) {
      return { session: true, status: response.status, text: body };
    }
    if (/^\s*</.test(body) &&
        /login|access\s*denied|session\s*(?:has\s*)?expired/i.test(body)) {
      return { session: true, status: response.status, text: body };
    }
    if (!response.ok) {
      return { ok: false, status: response.status, error: 'The GSTR-2B endpoint returned HTTP ' + response.status + '.' };
    }

    let root;
    try {
      root = JSON.parse(body);
    } catch {
      return {
        ok: false,
        status: response.status,
        error: 'GSTR-2B returned an invalid response.',
        text: String(body || '').slice(0, 300)
      };
    }

    const data = root.data && typeof root.data === 'object' ? root.data : root;
    const error = String(
      (typeof root.error === 'string' ? root.error : '') ||
      root.error?.message || root.error?.error_cd || root.errorCode ||
      data.error_msg || data.message || ''
    ).trim();
    const gstin = String(data.gstin || root.gstin || '').trim();
    const gendt = String(data.gendt || data.genDate || data.generatedDate || '').trim();
    const docdata = data.docdata || data.documentData || null;
    const hasDoc = Boolean(docdata && typeof docdata === 'object' &&
      Object.values(docdata).some((value) => {
        if (Array.isArray(value)) return value.length > 0;
        return Boolean(value && typeof value === 'object' && Object.keys(value).length);
      }));

    return {
      ok: true,
      status: response.status,
      gstin,
      gendt,
      fc: Number(data.fc || 0) || 0,
      hasDoc,
      error
    };
  } catch (error) {
    return { ok: false, status: 0, error: String(error && error.message || error) };
  }
}

async function pagePrepare2b(period, fy) {
  const set = (key, value) => {
    try {
      localStorage.setItem(key, value);
      sessionStorage.setItem(key, value);
    } catch {
      // no-op
    }
  };
  set('rtn_prd', period);
  set('ret_period', period);
  set('rtnprd', period);
  set('period', period);
  set('selectedPeriod', period);
  set('itcprd', period);
  set('fp', period);
  set('fin_year', fy);
  set('finyr', fy);
  set('fy', fy);
  try {
    const raw = localStorage.getItem('userdetails');
    const details = raw ? JSON.parse(raw) : {};
    details.rtnprd = period;
    details.ret_period = period;
    details.fp = period;
    details.fy = fy;
    localStorage.setItem('userdetails', JSON.stringify(details));
    sessionStorage.setItem('userdetails', JSON.stringify(details));
  } catch {
    // no-op
  }
  return true;
}

async function pageClick2b(kind, period, fy) {
  const periodValue = String(period || '');
  const set = (key, value) => {
    try {
      localStorage.setItem(key, value);
      sessionStorage.setItem(key, value);
    } catch {
      // no-op
    }
  };
  for (const key of ['rtn_prd', 'ret_period', 'rtnprd', 'period', 'selectedPeriod', 'itcprd', 'fp']) {
    if (periodValue) set(key, periodValue);
  }
  if (fy) set('fin_year', fy);

  try {
    const nodes = [
      document.body,
      document.documentElement,
      document.querySelector('[ng-app]'),
      document.querySelector('.ng-scope')
    ].filter(Boolean);
    let injector = null;
    for (const node of nodes) {
      try {
        injector = window.angular && window.angular.element(node).injector();
        if (injector) break;
      } catch {
        // keep looking
      }
    }
    if (injector) {
      if (injector.has('shareData') && periodValue) {
        try {
          Object.assign(injector.get('shareData'), {
            rtn_prd: periodValue,
            ret_period: periodValue,
            rtnprd: periodValue,
            itcprd: periodValue,
            fp: periodValue,
            fin_year: fy
          });
        } catch {
          // no-op
        }
      }
      const root = injector.get('$rootScope');
      if (root && periodValue) {
        for (const key of ['rtn_prd', 'ret_period', 'rtnprd', 'itcprd', 'fp']) {
          try {
            root[key] = periodValue;
          } catch {
            // no-op
          }
        }
        if (fy) {
          try {
            root.fin_year = fy;
          } catch {
            // no-op
          }
        }
        try {
          root.$apply();
        } catch {
          // no-op
        }
      }
    }
  } catch {
    // no-op
  }

  if (periodValue) {
    try {
      const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
      const human = /^\d{6}$/.test(periodValue)
        ? monthNames[Number(periodValue.slice(0, 2)) - 1] + ' ' + periodValue.slice(2)
        : '';
      const optionMatches = (item) =>
        String(item.value || '').includes(periodValue) ||
        String(item.textContent || '').includes(periodValue) ||
        Boolean(human && String(item.textContent || '').toLowerCase().includes(human.toLowerCase()));

      const allSelects = Array.from(document.querySelectorAll('select'));
      const preferred = allSelects.filter((select) =>
        /period|prd|return|itc/i.test(
          String(select.id || '') + ' ' + String(select.name || '') + ' ' +
          String(select.getAttribute('aria-label') || '')
        ));
      for (const select of (preferred.length ? preferred : allSelects)) {
        const option = Array.from(select.options).find(optionMatches);
        if (option) {
          select.value = option.value;
          select.dispatchEvent(new Event('change', { bubbles: true }));
          break;
        }
      }
      await new Promise((resolve) => setTimeout(resolve, 400));
    } catch {
      // no-op
    }
  }

  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const enabled = (element) => {
    try {
      return !element.disabled &&
        element.getAttribute('aria-disabled') !== 'true' &&
        !element.classList.contains('disabled');
    } catch {
      return true;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value || ''
  ).trim().replace(/\s+/g, ' ');
  const clickOf = (element) => String(
    element.getAttribute?.('ng-click') || element.getAttribute?.('data-ng-click') || ''
  ).trim();

  const matchers = kind === 'excel'
    ? [
        /GENERATE EXCEL FILE TO DOWNLOAD/i,
        /DOWNLOAD GSTR-2B DETAILS \(EXCEL\)/i,
        /GSTR-2B DETAILS \(EXCEL\)/i,
        /DOWNLOAD.*EXCEL/i
      ]
    : [
        /DOWNLOAD GSTR-2B/i,
        /GSTR-2B SUMMARY \(PDF\)/i,
        /SUMMARY \(PDF\)/i,
        /DOWNLOAD \(PDF\)/i
      ];

  let labels = [];
  for (let attempt = 0; attempt < 8; attempt += 1) {
    const nodes = Array.from(document.querySelectorAll(
      'button, a, input[type="button"], [role="button"], [ng-click], [data-ng-click]'
    ));
    const visibleNodes = nodes.filter((element) => visible(element) && enabled(element));
    labels = visibleNodes.map(labelOf).filter(Boolean).slice(0, 20);

    for (const matcher of matchers) {
      const match = visibleNodes.find((element) =>
        matcher.test(labelOf(element) + ' ' + clickOf(element)));
      if (match) {
        const text = labelOf(match) || clickOf(match);
        try {
          match.click();
        } catch {
          try {
            match.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: window }));
          } catch {
            return { ok: false, reason: 'click_failed', labels };
          }
        }
        return { ok: true, clicked: text };
      }
    }
    await new Promise((resolve) => setTimeout(resolve, 350));
  }
  return { ok: false, reason: 'button_not_found', labels };
}

async function pageSetDashboardPeriod(period, fy) {
  const text = String(period || '');
  if (!/^\d{6}$/.test(text)) return { ok: false, reason: 'invalid_period' };

  const month = Number(text.slice(0, 2));
  const monthNames = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];
  const monthName = monthNames[month - 1] || '';
  const quarterName = month >= 4 && month <= 6 ? 'Quarter 1'
    : month >= 7 && month <= 9 ? 'Quarter 2'
      : month >= 10 ? 'Quarter 3' : 'Quarter 4';
  const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

  const setSelect = (name, matcher) => {
    const select = document.querySelector('select[name="' + name + '"]');
    if (!select) return { ok: false, reason: 'select_' + name + '_missing' };
    const option = Array.from(select.options).find((item) =>
      matcher(
        String(item.label || item.textContent || '').trim(),
        String(item.value || '')
      ));
    if (!option) {
      return {
        ok: false,
        reason: 'option_' + name + '_missing',
        options: Array.from(select.options)
          .map((item) => String(item.label || item.textContent || '').trim())
          .filter(Boolean)
          .slice(0, 20)
      };
    }
    select.value = option.value;
    select.dispatchEvent(new Event('change', { bubbles: true }));
    return {
      ok: true,
      label: String(option.label || option.textContent || '').trim(),
      value: option.value
    };
  };

  const fin = setSelect('fin', (label, value) =>
    label.includes(String(fy)) || value.includes(String(fy)));
  if (fin.ok) await wait(350);

  const quarter = setSelect('quarter', (label) => label.includes(quarterName));
  if (quarter.ok) await wait(600);

  let mon = setSelect('mon', (label, value) =>
    label === monthName || label.includes(monthName) || value === text);

  if (!mon.ok) {
    // Fallback for layouts without the native month select: use the
    // dashboard scope's month objects and let Angular apply the change.
    const candidates = [
      document.body,
      document.documentElement,
      document.querySelector('.mypage'),
      document.querySelector('.content-pane-returns'),
      document.querySelector('form[name="dashboard"]')
    ];
    let injector = null;
    for (const element of candidates) {
      try {
        const candidate = element && window.angular && window.angular.element(element).injector();
        if (candidate) {
          injector = candidate;
          break;
        }
      } catch {
        // keep looking
      }
    }
    let scope = null;
    if (injector) {
      const root = injector.get('$rootScope');
      const queue = [root];
      const seen = new Set();
      while (queue.length) {
        const candidate = queue.shift();
        if (!candidate || candidate.$$destroyed || seen.has(candidate)) continue;
        seen.add(candidate);
        if (candidate.dropdownValues && candidate.reqmonths) {
          scope = candidate;
          break;
        }
        if (candidate.$$childHead) queue.push(candidate.$$childHead);
        if (candidate.$$nextSibling) queue.push(candidate.$$nextSibling);
      }
    }
    if (scope) {
      const monthObj = (scope.reqmonths || []).find((item) =>
        String(item.value) === text || Number(item.value) === Number(text));
      if (monthObj) {
        scope.dropdownValues.reqmonth = monthObj;
        try {
          scope.$apply();
        } catch {
          // no-op
        }
        mon = { ok: true, label: monthObj.month, value: monthObj.value };
      }
    }
  }

  if (!mon.ok) {
    return {
      ok: false,
      reason: 'period_not_in_dashboard',
      fy: fin,
      quarter,
      month: mon
    };
  }

  await wait(200);
  const search = document.querySelector('button.srchbtn') ||
    document.querySelector('form[name="dashboard"] button[type="submit"]');
  if (!search) return { ok: false, reason: 'search_button_not_found' };
  search.click();

  return {
    ok: true,
    fy: fin.ok ? fin.label : fy,
    quarter: quarter.ok ? quarter.label : quarterName,
    month: mon.label,
    value: text,
    mode: 'dom'
  };
}

async function pageFindReturnTileAction(returnKey, action) {
  const specs = {
    G3B: { label: 'GSTR-3B', hint: /Monthly Return/i },
    G1: { label: 'GSTR-1', hint: /Details of outward supplies/i },
    G2B: { label: 'GSTR-2B', hint: /Auto\s*-?\s*drafted\s+ITC\s+Statement/i }
  };
  const spec = specs[returnKey];
  if (!spec) return { ok: false, reason: 'unknown_return' };

  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const enabled = (element) => {
    try {
      return !element.disabled &&
        element.getAttribute('aria-disabled') !== 'true' &&
        !element.classList.contains('disabled');
    } catch {
      return true;
    }
  };

  const tiles = Array.from(document.querySelectorAll('.col-sm-4, .card, [ng-repeat]'))
    .filter((element) => {
      const text = String(element.innerText || '').replace(/\s+/g, ' ');
      return text.includes(spec.label) && spec.hint.test(text);
    })
    .sort((a, b) => String(a.innerText || '').length - String(b.innerText || '').length);

  const targetAction = String(action || '').trim().toUpperCase();
  let labels = [];
  for (const tile of tiles) {
    const controls = Array.from(tile.querySelectorAll('button, a, input[type="button"], [role="button"]'));
    const visibleControls = controls.filter((element) => visible(element) && enabled(element));
    labels = visibleControls.map((element) => String(element.innerText || element.textContent || '').trim())
      .filter(Boolean)
      .slice(0, 20);
    const button = visibleControls.find((element) =>
      String(element.innerText || element.textContent || '').trim().toUpperCase() === targetAction);
    if (button) {
      try {
        button.click();
      } catch {
        try {
          button.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: window }));
        } catch {
          return { ok: false, reason: 'click_failed', labels };
        }
      }
      return { ok: true, clicked: action, labels };
    }
  }

  return {
    ok: false,
    reason: tiles.length ? 'action_not_found' : 'tile_not_found',
    labels
  };
}

async function pageClickViewSummary() {
  if (/\/gstr1sum\b/i.test(location.pathname)) return { ok: true, already: true };
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const controls = Array.from(document.querySelectorAll('button, a, [role="button"], [ng-click]'));
  const labels = [];
  for (const element of controls) {
    if (!visible(element)) continue;
    if (element.disabled || element.getAttribute('aria-disabled') === 'true') continue;
    const text = String(element.innerText || element.textContent || '').trim().replace(/\s+/g, ' ');
    const click = String(element.getAttribute('ng-click') || '');
    if (!text) continue;
    labels.push(text);
    if (/VIEW SUMMARY|gstr1sum/i.test(text + ' ' + click)) {
      element.click();
      return { ok: true, clicked: text, labels: labels.slice(0, 20) };
    }
  }
  return { ok: false, reason: 'view_summary_not_found', labels: labels.slice(0, 20) };
}

async function pageClickG1PdfButton() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const controls = Array.from(document.querySelectorAll('button, a, [role="button"], [ng-click]'));
  const labels = [];
  for (const element of controls) {
    if (!visible(element)) continue;
    if (element.disabled || element.getAttribute('aria-disabled') === 'true') continue;
    const text = String(element.innerText || element.textContent || '').trim().replace(/\s+/g, ' ');
    const click = String(element.getAttribute('ng-click') || '');
    if (!text) continue;
    labels.push(text);
    if (/DOWNLOAD\s*\(PDF\)|DOWNLOAD GSTR-1|genratepdfNew|generateNILGstr1Pdf|getPdfData_gstr1/i.test(text + ' ' + click)) {
      element.click();
      return { ok: true, clicked: text, labels: labels.slice(0, 20) };
    }
  }
  return { ok: false, reason: 'g1_pdf_not_found', labels: labels.slice(0, 20) };
}

async function pageClick2bExcelButton() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const controls = Array.from(document.querySelectorAll('button, a, [role="button"], [ng-click]'));
  const labels = [];
  for (const element of controls) {
    if (!visible(element)) continue;
    if (element.disabled || element.getAttribute('aria-disabled') === 'true') continue;
    const text = String(element.innerText || element.textContent || '').trim().replace(/\s+/g, ' ');
    if (!text) continue;
    labels.push(text);
    if (/GENERATE EXCEL FILE TO DOWNLOAD|DOWNLOAD.*EXCEL|GSTR-2B DETAILS \(EXCEL\)/i.test(text)) {
      element.click();
      return { ok: true, clicked: text, labels: labels.slice(0, 20) };
    }
  }
  return { ok: false, reason: '2b_excel_not_found', labels: labels.slice(0, 20) };
}

async function pageInstallFileCapture(kind) {
  if (kind === 'pdf') {
    for (let attempt = 0; attempt < 32; attempt += 1) {
      if (window.pdfMake && typeof window.pdfMake.createPdf === 'function') break;
      await new Promise((resolve) => setTimeout(resolve, 250));
    }
  }
  window.__grkCapture = null;
  window.__grkBlobs = [];
  if (window.__grkHookInstalled) return { ok: true, already: true };

  window.__grkHookInstalled = true;
  const capture = (base64, mime, filename, source) => {
    if (!base64) return;
    window.__grkCapture = {
      base64,
      mime: mime || 'application/octet-stream',
      filename: filename || '',
      source,
      at: Date.now()
    };
  };
  const readBlob = (blob, filename, source) => {
    try {
      const reader = new FileReader();
      reader.onload = () => {
        const data = String(reader.result || '');
        capture(data.includes(',') ? data.split(',')[1] : '', blob.type, filename, source);
      };
      reader.readAsDataURL(blob);
    } catch {
      // no-op
    }
  };

  if (window.pdfMake && typeof window.pdfMake.createPdf === 'function') {
    const originalCreate = window.pdfMake.createPdf.bind(window.pdfMake);
    window.pdfMake.createPdf = function (docDefinition) {
      const pdf = originalCreate(docDefinition);
      for (const method of ['download', 'open', 'print']) {
        const original = pdf[method];
        if (typeof original !== 'function') continue;
        pdf[method] = function (...args) {
          try {
            pdf.getBase64((base64) => capture(
              base64,
              'application/pdf',
              args[0] || 'gst.pdf',
              'pdfMake.' + method
            ));
          } catch {
            // no-op
          }
        };
      }
      if (typeof pdf.getBase64 === 'function') {
        const originalBase64 = pdf.getBase64.bind(pdf);
        pdf.getBase64 = function (callback) {
          return originalBase64((base64) => {
            capture(base64, 'application/pdf', 'gst.pdf', 'pdfMake.getBase64');
            try {
              callback(base64);
            } catch {
              // no-op
            }
          });
        };
      }
      return pdf;
    };
  }

  if (typeof window.saveAs === 'function') {
    window.saveAs = function (blob, filename) {
      readBlob(blob, filename, 'saveAs');
    };
  }

  const originalCreateObjectUrl = URL.createObjectURL.bind(URL);
  window.__grkBlobMap = new Map();
  URL.createObjectURL = function (blob) {
    const url = originalCreateObjectUrl(blob);
    try {
      window.__grkBlobMap.set(url, blob);
      window.__grkBlobs.push({
        blob,
        url,
        type: blob.type,
        size: blob.size,
        filename: blob.name || '',
        at: Date.now()
      });
      if (window.__grkBlobs.length > 10) window.__grkBlobs.shift();
    } catch {
      // no-op
    }
    return url;
  };

  const originalAnchorClick = HTMLAnchorElement.prototype.click;
  HTMLAnchorElement.prototype.click = function () {
    try {
      const href = this.href || '';
      if (this.hasAttribute('download') && href.startsWith('blob:')) {
        const blob = window.__grkBlobMap.get(href);
        if (blob) {
          readBlob(blob, this.getAttribute('download') || 'gst.pdf', 'anchor');
          return;
        }
      }
    } catch {
      // no-op
    }
    return originalAnchorClick.call(this);
  };

  const originalOpen = window.open;
  window.open = function (url, ...args) {
    try {
      if (typeof url === 'string' && url.startsWith('blob:')) {
        const blob = window.__grkBlobMap.get(url);
        if (blob) {
          readBlob(blob, 'gst.pdf', 'window.open');
          return null;
        }
      }
    } catch {
      // no-op
    }
    return originalOpen.call(window, url, ...args);
  };

  return { ok: true };
}

async function pageReadCapturedFile(kind) {
  const direct = window.__grkCapture;
  if (direct && direct.base64) return direct;

  const blobs = Array.isArray(window.__grkBlobs) ? window.__grkBlobs : [];
  const wantPdf = kind === 'pdf';
  const target = blobs.slice().reverse().find((item) => {
    if (!item || !item.blob || !item.blob.size) return false;
    const type = String(item.blob.type || '').toLowerCase();
    if (wantPdf) return type.includes('pdf');
    return type.includes('spreadsheet') || type.includes('excel') ||
      type.includes('xlsx') || type.includes('zip');
  });
  if (!target) return null;

  const buffer = await target.blob.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  let binary = '';
  const chunkSize = 0x8000;
  for (let index = 0; index < bytes.length; index += chunkSize) {
    binary += String.fromCharCode.apply(null, bytes.subarray(index, index + chunkSize));
  }
  return {
    base64: btoa(binary),
    mime: target.blob.type || (wantPdf
      ? 'application/pdf'
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
    filename: target.filename || '',
    source: 'blob',
    size: bytes.length
  };
}

function pageShowPortalHint(message) {
  try {
    const previous = document.getElementById('grk-portal-hint');
    if (previous) previous.remove();
    const box = document.createElement('div');
    box.id = 'grk-portal-hint';
    box.textContent = String(message || 'GST Return Kit could not find the download button.');
    box.style.cssText = 'position:fixed;z-index:2147483647;left:16px;right:16px;bottom:16px;padding:11px 38px 11px 14px;border-radius:8px;background:#0f172a;color:#ffffff;font:600 12px/1.5 "Segoe UI",Arial,sans-serif;box-shadow:0 10px 30px rgba(0,0,0,.28)';
    const close = document.createElement('button');
    close.type = 'button';
    close.textContent = '×';
    close.setAttribute('aria-label', 'Close');
    close.style.cssText = 'position:absolute;right:8px;top:6px;border:0;background:transparent;color:#cbd5e1;font:700 16px/1 Arial;cursor:pointer;padding:2px 6px';
    close.addEventListener('click', () => box.remove());
    box.appendChild(close);
    document.body.appendChild(box);
    setTimeout(() => {
      try {
        box.remove();
      } catch {
        // no-op
      }
    }, 20000);
    return true;
  } catch {
    return false;
  }
}

function pageClickReturnDashboard() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };

  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value ||
    element.getAttribute?.('aria-label') || element.title || ''
  ).trim().replace(/\s+/g, ' ');

  const anchor = Array.from(document.querySelectorAll('a[href]')).find((element) =>
    visible(element) && /\/returns\/auth\/dashboard/i.test(element.getAttribute('href') || ''));
  if (anchor) {
    anchor.click();
    return { ok: true, mode: 'link' };
  }

  const control = Array.from(document.querySelectorAll(
    'a, button, input[type="button"], [role="button"], [ng-click], [data-ng-click], [onclick]'
  )).find((element) => visible(element) && /return(?:s)?\s+dashboard/i.test(labelOf(element)));
  if (control) {
    control.click();
    return { ok: true, mode: 'button' };
  }

  // Do not fall back to a direct URL jump. GSTN gates the return dashboard on
  // the portal's own handoff, and the direct jump is the access-denied trigger.
  return { ok: false, reason: 'not_found' };
}

function pageClickAnnualReturn() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value ||
    element.getAttribute?.('aria-label') || element.title || ''
  ).trim().replace(/\s+/g, ' ');

  const anchors = Array.from(document.querySelectorAll('a[href]'))
    .filter((element) => /\/returns2\/auth\/annualreturn/i.test(element.getAttribute('href') || ''));
  const anchor = anchors.find(visible) || anchors[0];
  if (anchor) {
    anchor.click();
    return { ok: true, mode: visible(anchor) ? 'link' : 'hidden-link' };
  }

  const control = Array.from(document.querySelectorAll(
    'a, button, input[type="button"], [role="button"], [ng-click], [data-ng-click]'
  )).find((element) => visible(element) && /^annual return$/i.test(labelOf(element)));
  if (control) {
    control.click();
    return { ok: true, mode: 'button' };
  }

  const labels = Array.from(document.querySelectorAll('a, button, [role="button"]'))
    .filter(visible)
    .map(labelOf)
    .filter(Boolean)
    .slice(0, 20);
  return { ok: false, reason: 'not_found', labels };
}

function pageClickServicesDashboard() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const anchors = Array.from(document.querySelectorAll('a[href]'))
    .filter((element) => /services\.gst\.gov\.in\/services\/auth\/dashboard/i.test(element.getAttribute('href') || ''));
  const anchor = anchors.find(visible) || anchors[0];
  if (anchor) {
    anchor.click();
    return { ok: true, mode: visible(anchor) ? 'link' : 'hidden-link' };
  }
  return { ok: false, reason: 'services_dashboard_link_missing' };
}

function pageClickReturnsDashboard() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const anchors = Array.from(document.querySelectorAll('a[href]'))
    .filter((element) => /\/returns\/auth\/dashboard/i.test(element.getAttribute('href') || ''));
  const anchor = anchors.find(visible) || anchors[0];
  if (anchor) {
    anchor.click();
    return { ok: true, mode: visible(anchor) ? 'link' : 'hidden-link' };
  }
  return { ok: false, reason: 'returns_dashboard_link_missing' };
}

async function pageSelectAnnualFy(fy) {
  const target = String(fy || '').trim();
  const select = document.querySelector('select[name="finyr"], select#finyr');
  if (!select) return { ok: false, reason: 'fy_select_missing' };

  const option = Array.from(select.options).find((item) => {
    const text = String(item.textContent || item.label || '').trim();
    const value = String(item.value || '');
    return text === target || text.includes(target) || value.includes(target);
  });
  if (!option) {
    return {
      ok: false,
      reason: 'fy_option_missing',
      options: Array.from(select.options).map((item) => String(item.textContent || '').trim()).slice(0, 12)
    };
  }

  select.value = option.value;
  select.dispatchEvent(new Event('change', { bubbles: true }));
  await new Promise((resolve) => setTimeout(resolve, 300));

  const search = Array.from(document.querySelectorAll('button'))
    .find((button) => /^\s*search\s*$/i.test(String(button.innerText || button.textContent || '').trim()));
  if (!search) return { ok: false, reason: 'search_missing' };
  search.click();
  return { ok: true, fy: target };
}

function pageReadAnnualTiles() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value || ''
  ).trim().replace(/\s+/g, ' ');

  const tiles = Array.from(document.querySelectorAll('.col-sm-4.tiles')).filter(visible);
  const busy = Array.from(document.querySelectorAll('.dimmer-holder, .blockUI, .loading'))
    .some(visible);
  if (busy) return { gstr9: null, gstr9c: null, busy: true };
  const read = (matcher) => {
    const tile = tiles.find((element) => matcher.test(String(element.innerText || '')));
    if (!tile) return null;
    const text = String(tile.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 600);
    const buttons = Array.from(tile.querySelectorAll('button, a')).filter(visible).map((button) => ({
      text: labelOf(button),
      ngClick: String(button.getAttribute('data-ng-click') || button.getAttribute('ng-click') || '')
    }));
    const due = (text.match(/Due Date\s*-\s*([0-9/]+)/i) || [])[1] || '';
    const filed = /Status\s*-\s*Filed/i.test(text) ||
      buttons.some((button) => /VIEW GSTR-9/i.test(button.text));
    return { text, due, filed, buttons };
  };

  return {
    gstr9: read(/GSTR-9(?!C)/i),
    gstr9c: read(/GSTR-9C/i)
  };
}

function pageReadGstr9DashboardStatus() {
  if (!/\/returns2\/auth\/gstr9\/dashboard/i.test(location.pathname)) return null;
  const text = String(document.body.innerText || '').replace(/\s+/g, ' ');
  const fy = (text.match(/FY\s*-\s*(\d{4}-\d{2})/i) || [])[1] || '';
  const due = (text.match(/Due Date\s*-\s*([0-9/]+)/i) || [])[1] || '';
  const filed = /Status\s*-\s*Filed/i.test(text) && !/Status\s*-\s*Not filed/i.test(text);
  return { fy, due, filed, status: filed ? 'Filed' : 'Not filed' };
}

function pageClickGstr9Tile(action) {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value || ''
  ).trim().replace(/\s+/g, ' ');

  const tile = Array.from(document.querySelectorAll('.col-sm-4.tiles'))
    .filter(visible)
    .find((element) => /GSTR-9(?!C)/i.test(String(element.innerText || '')));
  if (!tile) return { ok: false, reason: 'tile_missing' };

  const buttons = Array.from(tile.querySelectorAll('button, a')).filter(visible);
  const view = buttons.find((button) => /VIEW GSTR-9/i.test(labelOf(button)));
  const prepare = buttons.find((button) => /PREPARE[- ]?ONLINE/i.test(labelOf(button)));
  const button = String(action || 'auto') === 'view' ? view : (view || prepare);
  if (!button) {
    return {
      ok: false,
      reason: 'action_missing',
      labels: buttons.map(labelOf).filter(Boolean).slice(0, 16)
    };
  }
  const text = labelOf(button);
  button.click();
  return { ok: true, clicked: text, mode: /view/i.test(text) ? 'view' : 'prepare' };
}

async function pageAnswerAnnualQuestionnaire() {
  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value || ''
  ).trim().replace(/\s+/g, ' ');

  const findNext = () => Array.from(document.querySelectorAll(
    'button, input[type="button"], input[type="submit"], [role="button"]'
  )).filter(visible).find((element) => {
    if (element.disabled) return false;
    return /^next$/i.test(labelOf(element));
  });

  let next = null;
  for (let attempt = 0; attempt < 32; attempt += 1) {
    next = findNext();
    if (next) break;
    await new Promise((resolve) => setTimeout(resolve, 250));
  }
  if (!next) {
    return {
      ok: false,
      reason: 'next_missing',
      labels: Array.from(document.querySelectorAll('button, input[type="button"]'))
        .filter(visible)
        .map(labelOf)
        .filter(Boolean)
        .slice(0, 20)
    };
  }

  const radios = Array.from(document.querySelectorAll('input[type="radio"]')).filter(visible);
  const no = radios.find((radio) => /^(no|n)$/i.test(String(radio.value || '').trim())) ||
    radios.find((radio) => /^no$/i.test(String(
      radio.parentElement?.innerText || radio.nextElementSibling?.textContent || ''
    ).trim()));
  if (no && !no.checked) {
    no.click();
    await new Promise((resolve) => setTimeout(resolve, 250));
  }

  const clicked = labelOf(next);
  next.click();
  return { ok: true, clicked };
}

function pageClickGstr9Pdf(docId) {
  const patterns = {
    'system-summary': /SYSTEM COMPUTED SUMMARY/i,
    'gstr1-summary': /GSTR-1\/1A\/IFF SUMMARY/i,
    'gstr3b-summary': /GSTR-3B SUMMARY/i
  };
  const matcher = patterns[String(docId || '')];
  if (!matcher) return { ok: false, reason: 'unknown_document' };

  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value || ''
  ).trim().replace(/\s+/g, ' ');
  const buttons = Array.from(document.querySelectorAll('button, a, [role="button"]'))
    .filter(visible)
    .filter((button) => !button.disabled);
  const button = buttons.find((element) => matcher.test(labelOf(element)));
  if (!button) {
    return {
      ok: false,
      reason: 'button_missing',
      labels: buttons.map(labelOf).filter(Boolean).slice(0, 20)
    };
  }
  const text = labelOf(button);
  button.click();
  return { ok: true, clicked: text };
}

async function pageGstr9Table8a(gstin, fy, period) {
  const textOf = (element) => String(element?.innerText || element?.textContent || '').trim();
  const pageGstin = textOf(document.querySelector(
    '[ng-bind="gstin"], [data-ng-bind="gstin"]'
  )).toUpperCase();
  const pageFy = textOf(document.querySelector(
    '[ng-bind="fy"], [data-ng-bind="fy"]'
  ));
  const gstinValue = String(pageGstin || gstin || '').trim().toUpperCase();
  const fyValue = String(pageFy || fy || '').trim();
  const periodValue = /^\d{6}$/.test(String(period || '')) ? String(period) : '';

  if (!gstinValue) {
    return {
      ok: false,
      code: 'GSTIN_MISSING',
      message: 'The GSTIN is not visible on the GSTR-9 dashboard.'
    };
  }
  if (fy && pageFy && pageFy !== fy) {
    return {
      ok: false,
      code: 'WRONG_FY',
      message: 'The GSTR-9 dashboard is showing FY ' + pageFy + ', not ' + fy + '.'
    };
  }
  if (!periodValue) {
    return {
      ok: false,
      code: 'PERIOD_MISSING',
      message: 'The annual return period is missing.'
    };
  }

  const docIds = [];
  for (const anchor of document.querySelectorAll('a[href*="downloadAnnualDoc"]')) {
    try {
      const url = new URL(anchor.href, location.origin);
      if (!/\/downloadhb\/downloadAnnualDoc/i.test(url.pathname)) continue;
      if (String(url.searchParams.get('sec') || '').toUpperCase() !== '8A') continue;
      const docId = Number(url.searchParams.get('docId'));
      if (Number.isFinite(docId) && docId > 0 && !docIds.includes(docId)) {
        docIds.push(docId);
      }
    } catch {
      // ignore a malformed link
    }
  }
  if (docIds.length) {
    return {
      ok: true,
      docIds: docIds.sort((left, right) => left - right),
      gstin: gstinValue,
      fy: pageFy || fyValue,
      source: 'links'
    };
  }

  try {
    const url = '/returns2/auth/api/gstr9/8a/excel?fp=' + encodeURIComponent(periodValue) +
      '&gstin=' + encodeURIComponent(gstinValue);
    const response = await fetch(url, {
      credentials: 'include',
      headers: {
        Accept: 'application/json, text/plain, */*',
        'X-Requested-With': 'XMLHttpRequest'
      }
    });
    if (!/json/i.test(String(response.headers.get('content-type') || ''))) {
      return {
        ok: false,
        code: 'LOGIN',
        message: 'The portal returned a login or error page for Table 8A. Log in again and retry.'
      };
    }
    const data = await response.json().catch(() => null);
    const message = String(data?.data?.msg || data?.error?.message || '');
    if (response.ok && data && Number(data.status) === 1) {
      const count = Math.max(0, Number(data.data?.docCount) || 0);
      if (count > 0) {
        return {
          ok: true,
          docCount: count,
          gstin: gstinValue,
          fy: pageFy || fyValue,
          message,
          source: 'api'
        };
      }
      return {
        ok: false,
        code: /generat|progress|accepted|wait|revisit/i.test(message)
          ? 'GENERATING'
          : 'NO_DOCUMENTS',
        message: message || 'The portal did not return a Table 8A document.'
      };
    }
    return {
      ok: false,
      code: /generat|progress|accepted|wait|revisit/i.test(message)
        ? 'GENERATING'
        : 'PORTAL_ERROR',
      message: message || 'The portal could not prepare the Table 8A document.'
    };
  } catch (error) {
    return {
      ok: false,
      code: 'FETCH_FAILED',
      message: 'Could not reach the portal for Table 8A: ' +
        String(error?.message || error)
    };
  }
}

async function pageFetchGstr9Table8aFile(gstin, fy, docId) {
  const gstinValue = String(gstin || '').trim().toUpperCase();
  const fyValue = String(fy || '').trim();
  const docNumber = Number(docId);
  if (!gstinValue || !fyValue || !Number.isFinite(docNumber) || docNumber <= 0) {
    return {
      ok: false,
      code: 'INVALID_REQUEST',
      message: 'The Table 8A request is missing the GSTIN, FY, or document number.'
    };
  }

  const url = '/downloadhb/downloadAnnualDoc' +
    '?gstin=' + encodeURIComponent(gstinValue) +
    '&fy=' + encodeURIComponent(fyValue) +
    '&form=R9&sec=8A&docId=' + encodeURIComponent(docNumber);
  try {
    const response = await fetch(url, {
      credentials: 'include',
      headers: { Accept: 'application/zip, application/octet-stream, */*' }
    });
    const contentType = String(response.headers.get('content-type') || '').toLowerCase();
    if (!response.ok) {
      return {
        ok: false,
        code: response.status === 401 || response.status === 403
          ? 'LOGIN'
          : response.status === 404
            ? 'NOT_READY'
            : 'HTTP_ERROR',
        message: 'The portal returned HTTP ' + response.status + ' for the Table 8A document.'
      };
    }
    if (/text\/html|application\/json|text\/plain/.test(contentType)) {
      return {
        ok: false,
        code: 'LOGIN',
        message: 'The portal returned a login or error page for Table 8A. Log in again and retry.'
      };
    }

    const buffer = await response.arrayBuffer();
    const bytes = new Uint8Array(buffer);
    if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      return {
        ok: false,
        code: 'INVALID_FILE',
        message: 'The portal did not return a ZIP file for Table 8A.'
      };
    }

    let binary = '';
    const chunkSize = 0x8000;
    for (let index = 0; index < bytes.length; index += chunkSize) {
      binary += String.fromCharCode.apply(null, bytes.subarray(index, index + chunkSize));
    }
    return {
      ok: true,
      base64: btoa(binary),
      mime: contentType || 'application/zip',
      size: bytes.length
    };
  } catch (error) {
    return {
      ok: false,
      code: 'FETCH_FAILED',
      message: 'Could not fetch the Table 8A document: ' +
        String(error?.message || error)
    };
  }
}

async function pageGstr9Table12(period) {
  const periodValue = /^\d{6}$/.test(String(period || '')) ? String(period) : '';
  if (!periodValue) {
    return {
      ok: false,
      code: 'PERIOD_MISSING',
      message: 'The annual return period is missing.'
    };
  }

  const gstin = String(document.querySelector(
    '[ng-bind="gstin"], [data-ng-bind="gstin"]'
  )?.textContent || '')
    .trim()
    .toUpperCase();
  const fileNums = [];
  for (const anchor of document.querySelectorAll('a[href*="offline/download/url"]')) {
    try {
      const url = new URL(anchor.href, location.origin);
      if (!/\/returns\/auth\/api\/offline\/download\/url/i.test(url.pathname)) continue;
      if (String(url.searchParams.get('file_type') || '').toUpperCase() !== 'R9_HSN') continue;
      const fileNum = Number(url.searchParams.get('file_num'));
      if (Number.isFinite(fileNum) && fileNum > 0 && !fileNums.includes(fileNum)) {
        fileNums.push(fileNum);
      }
    } catch {
      // ignore a malformed link
    }
  }
  const hasLinks = fileNums.length > 0;
  const linkFallback = () => ({
    ok: true,
    fileNums: fileNums.sort((left, right) => left - right),
    gstin,
    source: 'links'
  });

  try {
    const url = '/returns/auth/api/offline/download/generate' +
      '?rtn_prd=' + encodeURIComponent(periodValue) +
      '&rtn_typ=GSTR9&flag=' + (hasLinks ? '1' : '0') +
      '&file_type=R9_HSN';
    const response = await fetch(url, {
      credentials: 'include',
      headers: {
        Accept: 'application/json, text/plain, */*',
        'X-Requested-With': 'XMLHttpRequest'
      }
    });
    if (!/json/i.test(String(response.headers.get('content-type') || ''))) {
      return {
        ok: false,
        code: 'LOGIN',
        message: 'The portal returned a login or error page for Table 12. Log in again and retry.'
      };
    }
    const data = await response.json().catch(() => null);
    const message = String(data?.data?.msg || data?.error?.message || '');
    if (response.ok && data && Number(data.status) === 1) {
      const count = Math.max(0, Number(data.data?.rc) || 0);
      const fileUrls = Array.isArray(data.data?.url)
        ? data.data.url
            .map((value) => String(value || ''))
            .filter((value) => /^https:\/\/(?:files|return)\.gst\.gov\.in\//i.test(value))
        : [];
      if (count > 0 || fileUrls.length) {
        return {
          ok: true,
          fileCount: fileUrls.length || count,
          fileUrls,
          fileNums: hasLinks ? fileNums.sort((left, right) => left - right) : [],
          gstin,
          message,
          source: 'api'
        };
      }
      if (hasLinks) return linkFallback();
      return {
        ok: false,
        code: /generat|progress|accepted|wait|revisit/i.test(message)
          ? 'GENERATING'
          : 'NO_DOCUMENTS',
        message: message || 'The portal did not return a Table 12 HSN file.'
      };
    }
    if (hasLinks) return linkFallback();
    return {
      ok: false,
      code: /generat|progress|accepted|wait|revisit/i.test(message)
        ? 'GENERATING'
        : 'PORTAL_ERROR',
      message: message || 'The portal could not prepare the Table 12 HSN file.'
    };
  } catch (error) {
    if (hasLinks) return linkFallback();
    return {
      ok: false,
      code: 'FETCH_FAILED',
      message: 'Could not reach the portal for Table 12: ' +
        String(error?.message || error)
    };
  }
}

async function pageTrigger3bPdf(period) {
  const set = (key, value) => {
    try {
      localStorage.setItem(key, value);
      sessionStorage.setItem(key, value);
    } catch {
      // no-op
    }
  };
  let fy = '';
  if (/^\d{6}$/.test(String(period || ''))) {
    const month = Number(period.slice(0, 2));
    const year = Number(period.slice(2));
    fy = month >= 4
      ? year + '-' + String(year + 1).slice(2)
      : (year - 1) + '-' + String(year).slice(2);
  }
  for (const key of ['rtn_prd', 'ret_period', 'retprd', 'fp', 'returnPeriod']) {
    set(key, period);
  }
  if (fy) {
    set('fin_year', fy);
    set('fy', fy);
  }

  // Set the Angular period before clicking a portal button so the button
  // cannot download whichever period happened to be selected before.
  try {
    const nodes = [
      document.body,
      document.documentElement,
      document.querySelector('[ng-app]'),
      document.querySelector('.ng-scope')
    ].filter(Boolean);
    let injector = null;
    for (const node of nodes) {
      try {
        injector = window.angular && window.angular.element(node).injector();
        if (injector) break;
      } catch {
        // keep looking
      }
    }
    if (injector) {
      if (injector.has('shareData')) {
        try {
          Object.assign(injector.get('shareData'), {
            rtn_prd: period,
            ret_period: period,
            retprd: period,
            fp: period,
            fin_year: fy
          });
        } catch {
          // no-op
        }
      }
      const root = injector.get('$rootScope');
      if (root) {
        for (const key of ['rtn_prd', 'ret_period', 'retprd', 'fp', 'returnPeriod']) {
          try {
            root[key] = period;
          } catch {
            // no-op
          }
        }
        if (fy) {
          try {
            root.fin_year = fy;
          } catch {
            // no-op
          }
        }
        try {
          root.$apply();
        } catch {
          // no-op
        }
      }
    }
  } catch {
    // no-op
  }

  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const enabled = (element) => {
    try {
      return !element.disabled &&
        element.getAttribute('aria-disabled') !== 'true' &&
        !element.classList.contains('disabled');
    } catch {
      return true;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value ||
    element.getAttribute?.('aria-label') || element.title || ''
  ).trim().replace(/\s+/g, ' ');
  const clickOf = (element) => String(
    element.getAttribute?.('ng-click') || element.getAttribute?.('data-ng-click') || ''
  ).trim();

  const controls = Array.from(document.querySelectorAll(
    'button, a, input[type="button"], [role="button"], [ng-click], [data-ng-click]'
  )).filter((element) => visible(element) && enabled(element));
  const labels = controls.map(labelOf).filter(Boolean).slice(0, 20);
  const button = controls.find((element) =>
    /DOWNLOAD FILED GSTR-3B|DOWNLOAD GSTR-3B|downloadGSTR3Bpdf|getPdfData_gstr3B/i
      .test(labelOf(element) + ' ' + clickOf(element)));
  if (button) {
    const text = labelOf(button) || clickOf(button);
    try {
      button.click();
    } catch {
      try {
        button.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: window }));
      } catch {
        return { ok: false, reason: 'click_failed', labels };
      }
    }
    return { ok: true, method: 'button', clicked: text };
  }

  const findInjector = () => {
    try {
      const nodes = [
        document.body,
        document.documentElement,
        document.querySelector('[ng-app]'),
        document.querySelector('.ng-scope')
      ].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (injector) return injector;
        } catch {
          // keep looking
        }
      }
    } catch {
      // no-op
    }
    return null;
  };

  const injector = findInjector();
  if (!injector) return { ok: false, reason: 'no_angular', labels };

  try {
    const root = injector.get('$rootScope');
    if (injector.has('shareData')) {
      try {
        const shareData = injector.get('shareData');
        Object.assign(shareData, {
          rtn_prd: period,
          ret_period: period,
          retprd: period,
          fp: period,
          fin_year: fy || shareData.fin_year
        });
      } catch {
        // no-op
      }
    }

    const queue = [root];
    const seen = new Set();
    while (queue.length) {
      const scope = queue.shift();
      if (!scope || scope.$$destroyed || seen.has(scope)) continue;
      seen.add(scope);
      for (const key of ['rtn_prd', 'ret_period', 'retprd', 'fp', 'returnPeriod']) {
        if (key in scope) {
          try {
            scope[key] = period;
          } catch {
            // no-op
          }
        }
      }
      if (fy && 'fin_year' in scope) {
        try {
          scope.fin_year = fy;
        } catch {
          // no-op
        }
      }
      if (typeof scope.downloadGSTR3Bpdf === 'function' ||
          typeof scope.downloadGSTR3BPdf === 'function') {
        const name = typeof scope.downloadGSTR3Bpdf === 'function'
          ? 'downloadGSTR3Bpdf'
          : 'downloadGSTR3BPdf';
        try {
          if (scope.$$phase || (scope.$root && scope.$root.$$phase)) {
            scope[name](period);
          } else {
            scope.$apply(() => scope[name](period));
          }
        } catch {
          try {
            scope[name](period);
          } catch (error) {
            return { ok: false, reason: 'call_failed', error: String(error && error.message || error), labels };
          }
        }
        return { ok: true, method: name, labels };
      }
      if (scope.$$childHead) queue.push(scope.$$childHead);
      if (scope.$$nextSibling) queue.push(scope.$$nextSibling);
    }
  } catch (error) {
    return { ok: false, reason: 'scope_walk_failed', error: String(error && error.message || error), labels };
  }

  return { ok: false, reason: 'function_not_found', labels };
}

async function pageTriggerG1Pdf(period, fy) {
  const set = (key, value) => {
    try {
      localStorage.setItem(key, value);
      sessionStorage.setItem(key, value);
    } catch {
      // no-op
    }
  };
  set('rtn_prd', period);
  set('ret_period', period);
  set('retprd', period);
  set('fp', period);
  set('fin_year', fy);

  try {
    const nodes = [
      document.body,
      document.documentElement,
      document.querySelector('[ng-app]'),
      document.querySelector('.ng-scope')
    ].filter(Boolean);
    let injector = null;
    for (const node of nodes) {
      try {
        injector = window.angular && window.angular.element(node).injector();
        if (injector) break;
      } catch {
        // keep looking
      }
    }
    if (injector) {
      if (injector.has('shareData')) {
        try {
          Object.assign(injector.get('shareData'), {
            rtn_prd: period,
            retprd: period,
            fp: period,
            fin_year: fy
          });
        } catch {
          // no-op
        }
      }
      const root = injector.get('$rootScope');
      if (root) {
        for (const key of ['rtn_prd', 'ret_period', 'retprd', 'fp', 'returnPeriod']) {
          try {
            root[key] = period;
          } catch {
            // no-op
          }
        }
        try {
          root.fin_year = fy;
        } catch {
          // no-op
        }
        try {
          root.$apply();
        } catch {
          // no-op
        }
      }
    }
  } catch {
    // no-op
  }

  const visible = (element) => {
    try {
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return Boolean(rect.width > 0 && rect.height > 0) || Boolean(element.offsetWidth || element.offsetHeight);
    } catch {
      return false;
    }
  };
  const enabled = (element) => {
    try {
      return !element.disabled &&
        element.getAttribute('aria-disabled') !== 'true' &&
        !element.classList.contains('disabled');
    } catch {
      return true;
    }
  };
  const labelOf = (element) => String(
    element.innerText || element.textContent || element.value ||
    element.getAttribute?.('aria-label') || element.title || ''
  ).trim().replace(/\s+/g, ' ');
  const clickOf = (element) => String(
    element.getAttribute?.('ng-click') || element.getAttribute?.('data-ng-click') || ''
  ).trim();

  const controls = Array.from(document.querySelectorAll(
    'button, a, input[type="button"], [role="button"], [ng-click], [data-ng-click]'
  )).filter((element) => visible(element) && enabled(element));
  const labels = controls.map(labelOf).filter(Boolean).slice(0, 20);
  const button = controls.find((element) =>
    /DOWNLOAD GSTR-1|DOWNLOAD \(PDF\)|GSTR-1 SUMMARY|genratepdfNew|generateNILGstr1Pdf|getPdfData_gstr1|getSummary/i
      .test(labelOf(element) + ' ' + clickOf(element)));
  if (button) {
    const text = labelOf(button) || clickOf(button);
    try {
      button.click();
    } catch {
      try {
        button.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: window }));
      } catch {
        return { ok: false, reason: 'click_failed', labels };
      }
    }
    return { ok: true, method: 'button', clicked: text };
  }

  const findInjector = () => {
    try {
      const nodes = [
        document.body,
        document.documentElement,
        document.querySelector('[ng-app]'),
        document.querySelector('.ng-scope')
      ].filter(Boolean);
      for (const node of nodes) {
        try {
          const injector = window.angular && window.angular.element(node).injector();
          if (injector) return injector;
        } catch {
          // keep looking
        }
      }
    } catch {
      // no-op
    }
    return null;
  };

  const injector = findInjector();
  if (!injector) return { ok: false, reason: 'no_angular' };

  try {
    const root = injector.get('$rootScope');
    const shareData = injector.has('shareData') ? injector.get('shareData') : null;
    if (shareData) {
      shareData.rtn_prd = period;
      shareData.retprd = period;
      shareData.fp = period;
      shareData.fin_year = fy;
    }

    const queue = [root];
    const seen = new Set();
    let scope = null;
    while (queue.length) {
      const current = queue.shift();
      if (!current || current.$$destroyed || seen.has(current)) continue;
      seen.add(current);
      if (typeof current.genratepdfNew === 'function' ||
          typeof current.getPdfData_gstr1 === 'function' ||
          typeof current.generateNILGstr1Pdf === 'function') {
        scope = current;
        break;
      }
      if (current.$$childHead) queue.push(current.$$childHead);
      if (current.$$nextSibling) queue.push(current.$$nextSibling);
    }
    if (!scope) return { ok: false, reason: 'function_not_found' };

    for (const key of ['rtn_prd', 'retprd', 'fp', 'fin_year', 'returnPeriod']) {
      if (key in scope) {
        try {
          scope[key] = key === 'fin_year' ? fy : period;
        } catch {
          // no-op
        }
      }
    }

    const invoke = (name) => {
      try {
        if (scope.$$phase || (scope.$root && scope.$root.$$phase)) {
          scope[name]();
        } else {
          scope.$apply(() => scope[name]());
        }
        return true;
      } catch {
        try {
          scope[name]();
          return true;
        } catch {
          return false;
        }
      }
    };

    if (typeof scope.genratepdfNew === 'function' && invoke('genratepdfNew')) {
      return { ok: true, method: 'genratepdfNew', labels };
    }
    if (typeof scope.generateNILGstr1Pdf === 'function' && invoke('generateNILGstr1Pdf')) {
      return { ok: true, method: 'generateNILGstr1Pdf', labels };
    }
    if (typeof scope.getPdfData_gstr1 === 'function' && invoke('getPdfData_gstr1')) {
      return { ok: true, method: 'getPdfData_gstr1', labels };
    }
  } catch (error) {
    return { ok: false, reason: 'scope_walk_failed', error: String(error && error.message || error), labels };
  }

  return { ok: false, reason: 'invoke_failed', labels };
}

/* ------------------------------------------------------------------------- */
/* Background handlers                                                        */
/* ------------------------------------------------------------------------- */

async function getContext(force = false) {
  let tab = await getReturnTab();
  if (!tab) {
    return {
      ok: false,
      code: 'NO_TAB',
      error: 'Open the Return Dashboard from the extension first. Click Open Return Dashboard to run the services-dashboard handoff.'
    };
  }

  const blocker = getReturnTabBlocker(tab);
  if (blocker) return blocker;

  if (tab.status === 'loading') {
    try {
      tab = await waitForTab(tab.id, RETURN_RE, 8000);
    } catch {
      tab = await chrome.tabs.get(tab.id).catch(() => tab);
    }
  }

  // The tab can land on Access Denied while we were waiting for it to load.
  const loadedBlocker = getReturnTabBlocker(tab);
  if (loadedBlocker) return loadedBlocker;

  if (force) cache.clear();
  const cacheKey = 'context:' + tab.id;
  if (!force) {
    const cached = cacheGet(cacheKey);
    if (cached) return cached;
  }

  let bootstrap;
  try {
    bootstrap = await execInTab(tab.id, pageBootstrap);
  } catch {
    return {
      ok: false,
      error: 'Could not read the GST portal tab. Refresh the Return Dashboard and retry.'
    };
  }

  if (!bootstrap) {
    return { ok: false, error: 'The GST portal tab returned no data. Refresh it and retry.' };
  }

  const ustatus = bootstrap.ustatus || {};
  const dropdown = bootstrap.dropdown || {};
  const ustatusJson = parseJson(ustatus.text);
  const dropdownJson = parseJson(dropdown.text);

  if (isSessionResponse(ustatus) || isSessionResponse(dropdown)) {
    const text = String(ustatus.text || dropdown.text || 'Session expired');
    const denied = /access\s*denied|accessdenied/i.test(text);
    return {
      ok: false,
      code: denied ? 'ACCESS_DENIED' : 'SESSION',
      state: denied ? 'ACCESS_DENIED' : 'SESSION',
      error: denied
        ? 'The GST portal returned Access Denied. Click Repair portal session, then retry.'
        : friendlyError(text, ustatus.status || dropdown.status || 401)
    };
  }

  const ustatusNetwork = !ustatusJson && (ustatus.status === 0 || Boolean(ustatus.error));
  const dropdownNetwork = !dropdownJson && (dropdown.status === 0 || Boolean(dropdown.error));
  if (ustatusNetwork && dropdownNetwork) {
    return {
      ok: false,
      error: 'Could not reach the GST portal. Check your internet connection, refresh the Return Dashboard, and retry.'
    };
  }

  if (!ustatusJson && !dropdownJson && !bootstrap.ls?.gstin) {
    return {
      ok: false,
      error: 'Could not read the portal session. Make sure the Return Dashboard is fully loaded and you are logged in.'
    };
  }

  const profile = parseUstatus(ustatusJson || {});
  if (!profile.gstin) profile.gstin = String(bootstrap.ls?.gstin || '').trim().toUpperCase();
  if (!profile.name) profile.name = String(bootstrap.ls?.name || '').trim();
  if (!profile.name) profile.name = 'Taxpayer';

  let years = parseDropdown(dropdownJson || {});
  if (!years.length) years = fallbackYears();

  const result = {
    ok: true,
    tabId: tab.id,
    tabUrl: tab.url,
    profile,
    years,
    fetchedAt: Date.now()
  };
  cacheSet(cacheKey, result, CONTEXT_TTL_MS);
  return result;
}

async function getStatuses(returnKey, periods) {
  const key = normalizeReturnKey(returnKey);
  if (!key) return { ok: false, error: 'Unknown return type.' };

  const list = (Array.isArray(periods) ? periods : [])
    .map((value) => String(value || ''))
    .filter((value) => /^\d{6}$/.test(value))
    .slice(0, 24);
  if (!list.length) return { ok: false, error: 'No periods supplied.' };

  const tab = await getReturnTab();
  if (!tab) {
    return {
      ok: false,
      code: 'NO_TAB',
      error: 'Open the Return Dashboard first. Click Open Return Dashboard in the extension to run the services-dashboard handoff.'
    };
  }
  const tabBlocker = getReturnTabBlocker(tab);
  if (tabBlocker) return tabBlocker;

  const cacheKey = 'status:' + tab.id + ':' + key + ':' + list.join(',');
  const cached = cacheGet(cacheKey);
  if (cached) return cached;

  let raw;
  try {
    raw = await execInTab(tab.id, pageRoleStatuses, [list]);
  } catch {
    return {
      ok: false,
      error: 'Could not read statuses from the GST portal. Refresh the Return Dashboard and retry.'
    };
  }
  if (!raw || typeof raw !== 'object') {
    return { ok: false, error: 'The GST portal returned no status data.' };
  }

  const meta = RETURN_META[key];
  const statuses = {};
  let sessionExpired = false;
  let accessDenied = false;

  for (const period of list) {
    const response = raw[period] || { status: 0, text: '', error: 'No response' };
    if (isSessionResponse(response)) {
      sessionExpired = true;
      if (/access\s*denied|accessdenied/i.test(String(response.text || ''))) accessDenied = true;
      break;
    }
    if (response.error) {
      statuses[period] = {
        found: false,
        label: '—',
        error: friendlyError(response.error, response.status)
      };
      continue;
    }
    const json = parseJson(response.text);
    if (!json) {
      statuses[period] = {
        found: false,
        label: '—',
        error: friendlyError(response.text, response.status)
      };
      continue;
    }
    const parsed = parseRoleStatus(json, meta.api);
    if (!parsed.found && /error/i.test(response.text)) {
      parsed.error = friendlyError(response.text, response.status);
    }
    statuses[period] = parsed;
  }

  if (sessionExpired) {
    return {
      ok: false,
      code: accessDenied ? 'ACCESS_DENIED' : 'SESSION',
      state: accessDenied ? 'ACCESS_DENIED' : 'SESSION',
      error: accessDenied
        ? 'The GST portal returned Access Denied. Click Repair portal session, then retry.'
        : 'Your GST portal session has expired. Log in again and refresh this popup.'
    };
  }

  const result = { ok: true, statuses };
  cacheSet(cacheKey, result, STATUS_TTL_MS);
  return result;
}

function is2bGenerationDue(period, now = new Date()) {
  const text = String(period || '');
  if (!/^\d{6}$/.test(text)) return false;
  const year = Number(text.slice(2));
  const month = Number(text.slice(0, 2));
  // GSTR-2B is normally generated on the 14th of the following month.
  return new Date(year, month, 14) <= now;
}

async function get2bStatuses(periods, gstin) {
  const list = (Array.isArray(periods) ? periods : [])
    .map((value) => String(value || ''))
    .filter((value) => /^\d{6}$/.test(value))
    .filter((value, index, all) => all.indexOf(value) === index)
    .slice(0, 24);
  if (!list.length) return { ok: true, statuses: {} };

  const cacheKey = 'status2b:' + String(gstin || '').toUpperCase() + ':' + list.join(',');
  const cached = cacheGet(cacheKey);
  if (cached) return cached;

  const now = new Date();
  const statuses = {};
  const due = [];
  for (const period of list) {
    if (is2bGenerationDue(period, now)) {
      due.push(period);
    } else {
      statuses[period] = {
        found: true,
        available: false,
        label: 'Not generated',
        gendt: '',
        error: 'GSTR-2B is normally generated by the 14th of the following month.'
      };
    }
  }

  if (!due.length) {
    const response = { ok: true, statuses };
    cacheSet(cacheKey, response, STATUS_TTL_MS);
    return response;
  }

  let tab = await get2bTab();
  if (tab && /accessdenied/i.test(tab.url || '')) {
    try {
      await chrome.tabs.remove(tab.id);
    } catch {
      // no-op
    }
    tab = null;
  }
  if (tab && /\/(?:login|logout)\b/i.test(tab.url || '')) {
    return {
      ok: false,
      code: 'SESSION',
      state: 'SESSION',
      error: 'Your GST portal session has expired. Log in again and refresh this popup.'
    };
  }
  if (tab && tab.status === 'loading') {
    try {
      tab = await waitForTabComplete(tab.id, 12000);
    } catch {
      tab = await chrome.tabs.get(tab.id).catch(() => tab);
    }
  }
  if (tab && /accessdenied/i.test(tab.url || '')) {
    try {
      await chrome.tabs.remove(tab.id);
    } catch {
      // no-op
    }
    tab = null;
  }

  if (!tab) {
    for (const period of due) {
      const fy = fyFromPeriod(period);
      const record = gstin && fy
        ? await readFileRecord(gstin, fy, 'G2B', period)
        : null;
      if (record?.value === 'ready') {
        statuses[period] = {
          found: true,
          available: true,
          label: 'Available',
          gendt: '',
          error: ''
        };
      } else {
        statuses[period] = {
          found: false,
          available: null,
          label: 'Open 2B',
          gendt: '',
          error: 'Open GSTR-2B once (or download a period) to check availability.'
        };
      }
    }
    return { ok: true, statuses };
  }

  const probeDeadline = Date.now() + 120000;
  for (const period of due) {
    if (Date.now() > probeDeadline) {
      statuses[period] = {
        found: false,
        available: null,
        label: 'Check failed',
        gendt: '',
        error: 'The GSTR-2B availability check timed out. Refresh to retry.'
      };
      continue;
    }
    const result = await execInTab(tab.id, pageProbe2b, [period]).catch(() => null);
    if (result && result.session) {
      return {
        ok: false,
        code: 'SESSION',
        state: 'SESSION',
        error: 'Your GST portal session has expired. Log in again and refresh this popup.'
      };
    }
    const probe = parse2bProbe(result);
    if (probe.available === false) {
      probe.error = 'GSTR-2B is not generated for this period yet.';
    } else if (probe.error) {
      probe.error = friendlyError(probe.error, result?.status || 0);
    }
    statuses[period] = { found: true, ...probe };
    await sleep(120);
  }

  const response = { ok: true, statuses };
  const hasFailure = Object.values(statuses).some((status) => status.available === null);
  if (!hasFailure) cacheSet(cacheKey, response, STATUS_TTL_MS);
  return response;
}

async function getGstr3bJson(tab, period, fy, gstin) {
  let result;
  try {
    result = await execInTab(tab.id, pageGstr3bJson, [period]);
  } catch {
    return {
      ok: false,
      state: 'ERROR',
      error: 'Could not read the GSTR-3B summary from the portal tab. Refresh the Return Dashboard and retry.'
    };
  }

  if (!result) {
    return { ok: false, state: 'ERROR', error: 'The GST portal returned no GSTR-3B summary.' };
  }
  if (!result.ok) {
    if (result.session) {
      return {
        ok: false,
        state: 'SESSION',
        error: 'Your GST portal session has expired. Log in again and refresh this popup.'
      };
    }
    return {
      ok: false,
      state: 'ERROR',
      error: friendlyError(result.error || 'GSTR-3B summary is not available for this period.', 0)
    };
  }
  if (!result.json || typeof result.json !== 'object') {
    return { ok: false, state: 'ERROR', error: 'The portal returned an empty GSTR-3B summary.' };
  }

  const text = JSON.stringify(result.json, null, 2);
  if (text.length > 25000000) {
    return {
      ok: false,
      state: 'ERROR',
      error: 'This GSTR-3B JSON is unexpectedly large. Download it from the GST portal instead.'
    };
  }

  const filename = buildDownloadPath({
    gstin: result.gstin || gstin || 'GSTIN',
    fy,
    returnKey: 'G3B',
    period,
    ext: 'json'
  });

  try {
    const dataUrl = 'data:application/json;base64,' + textToBase64(text);
    const download = await startDownload(dataUrl, filename);
    const record = await writeFileRecord(gstin || result.gstin || '', fy, 'G3B', period, {
      value: 'ready',
      checkedAt: Date.now(),
      downloadedAt: Date.now(),
      message: 'Downloaded'
    });
    return {
      ok: true,
      state: 'AVAILABLE',
      downloadId: download.downloadId,
      filename: download.filename,
      message: 'GSTR-3B JSON download started.',
      record
    };
  } catch (error) {
    return {
      ok: false,
      state: 'ERROR',
      error: error && error.message ? error.message : 'Chrome could not save the GSTR-3B JSON.'
    };
  }
}

async function getJsonDownload(returnKey, period, fy, gstin) {
  const key = normalizeReturnKey(returnKey);
  const meta = RETURN_META[key];
  if (!meta) return { ok: false, error: 'Unknown return type.' };

  const tab = await getReturnTab();
  if (!tab) {
    return {
      ok: false,
      code: 'NO_TAB',
      error: 'Open the Return Dashboard first. Click Open Return Dashboard in the extension to run the services-dashboard handoff.'
    };
  }
  const tabBlocker = getReturnTabBlocker(tab);
  if (tabBlocker) return tabBlocker;

  if (key === 'G3B') {
    return getGstr3bJson(tab, period, fy, gstin);
  }

  let response;
  try {
    response = await execInTab(tab.id, pageOffline, [meta.api, period, 0]);
  } catch {
    return { ok: false, error: 'Could not reach the GST portal tab. Refresh it and retry.' };
  }

  if (isSessionResponse(response)) {
    return sessionFailure(response);
  }

  const json = parseJson(response.text);
  const info = parseFileInfo(json || response.text || '');
  const previous = await readFileRecord(gstin, fy, key, period);

  if ((info.state === 'NOT_GENERATED' || info.state === 'UNKNOWN') &&
      previous?.value === 'generating' &&
      Date.now() - Number(previous.startedAt || 0) < GENERATION_GRACE_MS) {
    return {
      ok: false,
      state: 'GENERATING',
      message: 'The portal has accepted the generation request. It usually takes 5-20 minutes.',
      record: previous
    };
  }

  const record = await persistFileInfo(gstin, fy, key, period, info);

  if (info.state === 'AVAILABLE') {
    const urls = info.urls.slice(0, 6);
    const filenames = [];
    const downloadIds = [];
    try {
      for (let index = 0; index < urls.length; index += 1) {
        const suffix = urls.length > 1 ? '_part' + (index + 1) : '';
        const fullPath = buildDownloadPath({
          gstin: gstin || 'GSTIN',
          fy,
          returnKey: key,
          period,
          ext: 'zip'
        }).replace(/(\.[a-z0-9]+)$/i, suffix + '$1');
        const download = await downloadPortalZip(urls[index], fullPath);
        if (!download.ok) {
          let value = 'error';
          if (download.code === 'EXPIRED') value = 'expired';
          const failedRecord = await writeFileRecord(gstin, fy, key, period, {
            value,
            checkedAt: Date.now(),
            message: download.error || 'The portal file could not be downloaded.'
          });
          return {
            ok: false,
            state: value === 'expired' ? 'EXPIRED' : 'ERROR',
            code: download.code,
            error: download.error,
            record: failedRecord
          };
        }
        filenames.push(download.filename);
        downloadIds.push(download.downloadId);
        if (urls.length > 1) await sleep(300);
      }
    } catch (error) {
      return {
        ok: false,
        state: 'ERROR',
        error: error && error.message ? error.message : 'Chrome could not start the download.'
      };
    }

    const downloadedRecord = await writeFileRecord(gstin, fy, key, period, {
      value: 'ready',
      checkedAt: Date.now(),
      downloadedAt: Date.now(),
      message: 'Downloaded'
    });
    return {
      ok: true,
      state: 'AVAILABLE',
      downloadIds,
      filenames,
      filename: filenames[0],
      message: filenames.length > 1
        ? 'Started ' + filenames.length + ' downloads.'
        : 'Download started.',
      record: downloadedRecord
    };
  }

  if (info.state === 'GENERATING') {
    return {
      ok: false,
      state: 'GENERATING',
      message: 'The GST portal is still generating this file. Try again in a few minutes.',
      record
    };
  }

  if (info.state === 'NOT_GENERATED') {
    return {
      ok: false,
      state: 'NOT_GENERATED',
      message: info.message
        ? friendlyError(info.message, response.status)
        : 'No file is available for this period yet. Use Generate first.',
      record
    };
  }

  return {
    ok: false,
    state: 'ERROR',
    error: friendlyError(info.message || response.text || response.error, response.status),
    record
  };
}

async function generateFile(returnKey, period, fy, gstin) {
  const key = normalizeReturnKey(returnKey);
  const meta = RETURN_META[key];
  if (!meta) return { ok: false, error: 'Unknown return type.' };

  if (key === 'G3B') {
    return {
      ok: true,
      state: 'AVAILABLE',
      message: 'GSTR-3B JSON is assembled from the portal summary. Click JSON to download it.'
    };
  }

  const tab = await getReturnTab();
  if (!tab) {
    return {
      ok: false,
      code: 'NO_TAB',
      error: 'Open the Return Dashboard first. Click Open Return Dashboard in the extension to run the services-dashboard handoff.'
    };
  }
  const tabBlocker = getReturnTabBlocker(tab);
  if (tabBlocker) return tabBlocker;

  await writeFileRecord(gstin, fy, key, period, {
    value: 'generating',
    startedAt: Date.now(),
    checkedAt: Date.now(),
    message: 'Requesting generation…'
  });

  let response;
  try {
    response = await execInTab(tab.id, pageOffline, [meta.api, period, 1]);
  } catch {
    const record = await writeFileRecord(gstin, fy, key, period, {
      value: 'error',
      checkedAt: Date.now(),
      message: 'Could not reach the GST portal tab.'
    });
    return { ok: false, error: 'Could not reach the GST portal tab. Refresh it and retry.', record };
  }

  if (isSessionResponse(response)) {
    const failure = sessionFailure(response);
    const record = await writeFileRecord(gstin, fy, key, period, {
      value: 'error',
      checkedAt: Date.now(),
      message: failure.error
    });
    return { ...failure, record };
  }

  const json = parseJson(response.text);
  const info = parseFileInfo(json || response.text || '');
  const record = await persistFileInfo(gstin, fy, key, period, info);

  if (info.state === 'AVAILABLE') {
    return {
      ok: true,
      state: 'AVAILABLE',
      message: 'The file is already available. Click JSON to download it.',
      record
    };
  }
  if (info.state === 'GENERATING') {
    return {
      ok: true,
      state: 'GENERATING',
      message: 'Generation requested. The GST portal usually takes 5-20 minutes; check back later.',
      record
    };
  }
  if (info.state === 'NOT_GENERATED') {
    const lower = String(info.message || '').toLowerCase();
    if (!/not filed|no records|no data|not available|expired/.test(lower)) {
      const waitingRecord = await writeFileRecord(gstin, fy, key, period, {
        value: 'generating',
        checkedAt: Date.now(),
        message: info.message || 'Generation requested.'
      });
      return {
        ok: true,
        state: 'GENERATING',
        message: 'Generation requested. The GST portal usually takes 5-20 minutes; check back later.',
        record: waitingRecord
      };
    }
  }

  return {
    ok: false,
    state: info.state || 'ERROR',
    error: friendlyError(info.message || response.text || response.error, response.status),
    record: info.state === 'NOT_GENERATED' ? record : await writeFileRecord(gstin, fy, key, period, {
      value: 'error',
      checkedAt: Date.now(),
      message: info.message || 'Generation failed.'
    })
  };
}

function emitFileProgress(payload) {
  try {
    const enriched = {
      ...payload,
      fy: payload.fy || generationJob?.fy || '',
      gstin: payload.gstin || generationJob?.gstin || ''
    };
    chrome.runtime.sendMessage({ type: 'files:progress', ...enriched }, () => {
      void chrome.runtime.lastError;
    });
  } catch {
    // The popup may be closed; persistent state is the source of truth.
  }
}

async function probeFileRecord(returnKey, period, fy, gstin) {
  const key = normalizeReturnKey(returnKey);
  const meta = RETURN_META[key];
  if (!meta || key === 'G3B') {
    return { ok: true, state: 'AVAILABLE', record: null };
  }

  const tab = await getReturnTab();
  if (!tab) {
    return {
      ok: false,
      code: 'NO_TAB',
      error: 'Open the Return Dashboard first. Click Open Return Dashboard in the extension to run the services-dashboard handoff.'
    };
  }
  const tabBlocker = getReturnTabBlocker(tab);
  if (tabBlocker) return tabBlocker;

  let response;
  try {
    response = await execInTab(tab.id, pageOffline, [meta.api, period, 0]);
  } catch {
    return { ok: false, code: 'ERROR', error: 'Could not reach the GST portal tab.' };
  }
  if (isSessionResponse(response)) {
    return sessionFailure(response);
  }

  const json = parseJson(response.text);
  const info = parseFileInfo(json || response.text || '');
  const previous = await readFileRecord(gstin, fy, key, period);

  if ((info.state === 'NOT_GENERATED' || info.state === 'UNKNOWN') &&
      previous?.value === 'generating' &&
      Date.now() - Number(previous.startedAt || 0) < GENERATION_GRACE_MS) {
    const record = await writeFileRecord(gstin, fy, key, period, {
      value: 'generating',
      checkedAt: Date.now(),
      message: previous.message || 'Generation is still starting on the portal.'
    });
    return { ok: true, state: 'GENERATING', record };
  }

  const record = await persistFileInfo(gstin, fy, key, period, info);
  return { ok: true, state: info.state, record };
}

async function probeFiles(returnKey, periods, fy, gstin) {
  const key = normalizeReturnKey(returnKey);
  if (!key || key === 'G3B') {
    return { ok: true, results: {} };
  }

  const list = (Array.isArray(periods) ? periods : [])
    .map((value) => String(value || ''))
    .filter((value) => /^\d{6}$/.test(value))
    .slice(0, 24);
  if (!list.length) return { ok: true, results: {} };

  const results = {};
  for (const period of list) {
    const result = await probeFileRecord(key, period, fy, gstin);
    results[period] = result;
    if (result.code === 'SESSION' || result.code === 'ACCESS_DENIED' ||
        result.code === 'NO_TAB' || result.code === 'LOGIN') {
      return {
        ok: false,
        code: result.code,
        error: result.error,
        results
      };
    }
    await sleep(250);
  }
  return { ok: true, results };
}

async function fileStatesList(gstin, fy) {
  const records = await listFileRecords(gstin, fy);
  return { ok: true, records };
}

function cancelGenerationJob(jobId) {
  if (generationJob && (!jobId || generationJob.id === jobId)) {
    generationJob.cancel = true;
    return { ok: true, cancelled: true };
  }
  return { ok: true, cancelled: false };
}

async function generateAllFiles(returnKey, periods, fy, gstin, jobId) {
  const key = normalizeReturnKey(returnKey);
  if (key !== 'G1') {
    return {
      ok: false,
      code: 'NOT_APPLICABLE',
      error: 'Only GSTR-1 has a generation step. Use Download all for GSTR-3B and GSTR-2B.'
    };
  }
  if (generationJob) {
    return {
      ok: false,
      code: 'BUSY',
      error: 'A Generate all job is already running.'
    };
  }

  const list = (Array.isArray(periods) ? periods : [])
    .map((value) => String(value || ''))
    .filter((value) => /^\d{6}$/.test(value))
    .filter((value, index, all) => all.indexOf(value) === index)
    .slice(0, 24);
  if (!list.length) return { ok: false, error: 'No periods supplied.' };

  const job = {
    id: String(jobId || ('gen-' + Date.now())),
    cancel: false,
    fy,
    gstin
  };
  generationJob = job;
  const summary = { requested: 0, skipped: 0, failed: 0, errors: [] };

  try {
    for (let index = 0; index < list.length; index += 1) {
      if (job.cancel) break;
      const period = list[index];
      const itemFy = fyFromPeriod(period) || fy;
      const previous = await readFileRecord(gstin, itemFy, key, period);

      if (isFreshReadyRecord(previous) || isRecentGenerationRecord(previous)) {
        summary.skipped += 1;
        emitFileProgress({
          scope: 'generate-all',
          jobId: job.id,
          returnKey: key,
          period,
          fy: itemFy,
          index: index + 1,
          total: list.length,
          state: previous?.value === 'ready' ? 'AVAILABLE' : 'GENERATING',
          record: previous
        });
        continue;
      }

      if (previous?.value === 'generating') {
        const probe = await probeFileRecord(key, period, itemFy, gstin);
        if (probe.record?.value === 'ready' || probe.state === 'GENERATING') {
          summary.skipped += 1;
          emitFileProgress({
            scope: 'generate-all',
            jobId: job.id,
            returnKey: key,
            period,
            fy: itemFy,
            index: index + 1,
            total: list.length,
            state: probe.state,
            record: probe.record || previous
          });
          continue;
        }
      }

      const queuedRecord = await writeFileRecord(gstin, itemFy, key, period, {
        value: 'generating',
        checkedAt: Date.now(),
        message: 'Requesting generation…'
      });
      emitFileProgress({
        scope: 'generate-all',
        jobId: job.id,
        returnKey: key,
        period,
        fy: itemFy,
        index: index + 1,
        total: list.length,
        state: 'REQUESTING',
        record: queuedRecord
      });

      let result = await generateFile(key, period, itemFy, gstin);
      if (!result.ok &&
          /RETWEB_00|system failure|try again|temporar|busy/i.test(String(result.error || ''))) {
        await sleep(2000);
        result = await generateFile(key, period, itemFy, gstin);
      }
      if (result.code === 'SESSION' || result.code === 'ACCESS_DENIED' ||
          result.code === 'LOGIN' || result.code === 'NO_TAB') {
        await writeFileRecord(gstin, itemFy, key, period, {
          value: 'error',
          checkedAt: Date.now(),
          message: result.error || 'Could not request generation.'
        });
        emitFileProgress({
          scope: 'generate-all',
          jobId: job.id,
          returnKey: key,
          period,
          fy: itemFy,
          index: index + 1,
          total: list.length,
          state: result.state || 'ERROR',
          record: result.record || null,
          message: result.error || ''
        });
        return {
          ok: false,
          code: result.code,
          error: result.error,
          summary
        };
      }

      if (result.ok) {
        if (result.state === 'AVAILABLE') summary.skipped += 1;
        else summary.requested += 1;
      } else if (result.state === 'NOT_GENERATED') {
        summary.skipped += 1;
      } else {
        summary.failed += 1;
        if (result.error) summary.errors.push({ period, error: result.error });
      }

      emitFileProgress({
        scope: 'generate-all',
        jobId: job.id,
        returnKey: key,
        period,
        fy: itemFy,
        index: index + 1,
        total: list.length,
        state: result.state || '',
        record: result.record || null,
        message: result.message || result.error || ''
      });
      await sleep(1500);
    }

    return { ok: true, summary, cancelled: job.cancel };
  } finally {
    generationJob = null;
  }
}

async function get2bJson(period, fy, gstin) {
  let tab;
  try {
    tab = await ensure2bTab(period, fy);
  } catch (error) {
    return classifyOperationError(error, 'Could not open GSTR-2B for this session.');
  }

  let result;
  try {
    result = await execInTab(tab.id, pageGet2bMerged, [period]);
  } catch {
    return {
      ok: false,
      state: 'ERROR',
      error: 'Could not read GSTR-2B from the portal tab. Reload GSTR-2B and retry.'
    };
  }

  if (!result) {
    return { ok: false, state: 'ERROR', error: 'The GSTR-2B page returned no data.' };
  }
  if (!result.ok) {
    if (result.session) {
      return {
        ok: false,
        state: 'SESSION',
        error: 'Your GST portal session has expired. Log in again and refresh this popup.'
      };
    }
    return {
      ok: false,
      state: 'NOT_AVAILABLE',
      error: friendlyError(result.error || result.text || 'GSTR-2B data is not available for this period.', 0)
    };
  }

  if (!result.json || typeof result.json !== 'object') {
    return { ok: false, state: 'ERROR', error: 'The GSTR-2B page returned no JSON data.' };
  }

  const check = parse2bJson(result.json);
  if (!check.ok) {
    return {
      ok: false,
      state: 'NOT_AVAILABLE',
      error: friendlyError(check.error || 'No GSTR-2B data was returned for this period.', 0)
    };
  }

  const text = JSON.stringify(result.json, null, 2);
  if (text.length > MAX_2B_JSON_BYTES) {
    return {
      ok: false,
      state: 'ERROR',
      error: 'This GSTR-2B JSON is too large for the extension. Download it from the GST portal instead.'
    };
  }

  const filename = buildDownloadPath({
    gstin: check.gstin || gstin || 'GSTIN',
    fy,
    returnKey: 'G2B',
    period,
    ext: 'json'
  });

  try {
    const dataUrl = 'data:application/json;base64,' + textToBase64(text);
    const download = await startDownload(dataUrl, filename);
    const record = await writeFileRecord(gstin || check.gstin || '', fy, 'G2B', period, {
      value: 'ready',
      checkedAt: Date.now(),
      downloadedAt: Date.now(),
      message: 'Downloaded'
    });
    return {
      ok: true,
      state: 'AVAILABLE',
      downloadId: download.downloadId,
      filename: download.filename,
      gstin: check.gstin || gstin || '',
      chunks: result.chunks || 0,
      message: 'GSTR-2B JSON download started.',
      record
    };
  } catch (error) {
    return {
      ok: false,
      state: 'ERROR',
      error: error && error.message ? error.message : 'Chrome could not save the GSTR-2B JSON.'
    };
  }
}

async function setDashboardPeriod(tabId, period, fy) {
  const deadline = Date.now() + 12000;
  let last = null;
  while (Date.now() < deadline) {
    last = await execInTab(tabId, pageSetDashboardPeriod, [period, fy]).catch(() => null);
    if (last && last.ok) return last;
    if (last && (last.reason === 'period_not_in_dashboard' || last.reason === 'invalid_period')) {
      return last;
    }
    await sleep(500);
  }
  return last || { ok: false, reason: 'dashboard_timeout' };
}

async function retryPageAction(tabId, func, args = [], timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  let last = null;
  while (Date.now() < deadline) {
    last = await execInTab(tabId, func, args).catch(() => null);
    if (last && last.ok) return last;
    await sleep(500);
  }
  return last || { ok: false, reason: 'action_timeout' };
}

async function failPortalAction(tabId, message) {
  await execInTab(tabId, pageShowPortalHint, [message]).catch(() => {});
  return { ok: false, needsManual: true, error: message };
}

function pageFailureText(result, fallback) {
  const labels = result && Array.isArray(result.labels) && result.labels.length
    ? ' Visible controls: ' + result.labels.slice(0, 8).join(' | ')
    : '';
  return fallback + (result && result.reason ? ' (' + result.reason + ')' : '') + labels;
}

async function dashboardTabForFile() {
  const handoff = await ensureReturnHandoff({ activate: false });
  if (!handoff.ok) {
    throw portalError(handoff.code, handoff.message || 'Could not open the GST Return Dashboard.');
  }
  const tab = await chrome.tabs.get(handoff.tabId).catch(() => null);
  if (!tab) throw portalError('HANDOFF_FAILED', 'The Return Dashboard tab was closed.');
  await activateTab(tab);
  return tab;
}

async function getPdf(returnKey, period, fy, gstin) {
  const key = normalizeReturnKey(returnKey);
  if (!key) return { ok: false, error: 'Unknown return type.' };

  if (key === 'G2B') {
    return {
      ok: false,
      needsManual: true,
      error: 'GSTR-2B provides JSON and Excel on its download page. Use the XLS button for GSTR-2B; PDF is available for GSTR-3B and GSTR-1.'
    };
  }

  try {
    const tab = await dashboardTabForFile();
    const selected = await setDashboardPeriod(tab.id, period, fy);
    if (!selected.ok) {
      return failPortalAction(
        tab.id,
        pageFailureText(selected, 'Could not select ' + period + ' on the GST Return Dashboard.')
      );
    }

    if (key === 'G3B') {
      await execInTab(tab.id, pageInstallFileCapture, ['pdf']).catch(() => null);
      const action = await clickTileWithRetry(tab.id, 'G3B', 'DOWNLOAD', 15000);
      if (!action.ok) {
        return failPortalAction(
          tab.id,
          pageFailureText(action, 'Could not find the GSTR-3B DOWNLOAD button for this filed period.')
        );
      }
      const capture = await waitForPageCapture(tab.id, 'pdf', 45000);
      if (!capture) {
        return failPortalAction(
          tab.id,
          'The GSTR-3B PDF was not produced. The portal dashboard is open; click the GSTR-3B DOWNLOAD button.'
        );
      }
      return savePortalCapture(capture, { returnKey: 'G3B', period, fy, gstin });
    }

    const view = await clickTileWithRetry(tab.id, 'G1', 'VIEW', 15000);
    if (!view.ok) {
      return failPortalAction(
        tab.id,
        pageFailureText(view, 'Could not open the filed GSTR-1 page.')
      );
    }
    const g1Tab = await waitForTabUrl(tab.id, /\/returns\/auth\/gstr1(?:\/|\?|$)/i, 15000);
    if (!g1Tab) {
      return failPortalAction(tab.id, 'The GSTR-1 page did not open. Open GSTR-1 from the Return Dashboard, then retry.');
    }
    await waitForTabComplete(tab.id, 30000).catch(() => null);

    const summary = await retryPageAction(tab.id, pageClickViewSummary, [], 15000);
    if (!summary.ok) {
      return failPortalAction(
        tab.id,
        pageFailureText(summary, 'Could not open the GSTR-1 summary page.')
      );
    }
    const summaryTab = await waitForTabUrl(tab.id, /\/gstr1sum\b/i, 15000);
    if (!summaryTab) {
      return failPortalAction(tab.id, 'The GSTR-1 summary page did not open.');
    }
    await waitForTabComplete(tab.id, 30000).catch(() => null);

    await execInTab(tab.id, pageInstallFileCapture, ['pdf']).catch(() => null);
    const pdfAction = await retryPageAction(tab.id, pageClickG1PdfButton, [], 15000);
    if (!pdfAction.ok) {
      return failPortalAction(
        tab.id,
        pageFailureText(pdfAction, 'Could not find the GSTR-1 PDF button on the summary page.')
      );
    }
    const capture = await waitForPageCapture(tab.id, 'pdf', 45000);
    if (!capture) {
      return failPortalAction(
        tab.id,
        'The GSTR-1 PDF was not produced. The summary page is open; click DOWNLOAD (PDF).'
      );
    }
    return savePortalCapture(capture, { returnKey: 'G1', period, fy, gstin });
  } catch (error) {
    return classifyOperationError(error, 'Could not generate the portal PDF.');
  }
}

async function capture2bExcelOnTab(tab, period, fy, gstin) {
  await execInTab(tab.id, pageInstallFileCapture, ['excel']).catch(() => null);
  const excel = await retryPageAction(tab.id, pageClick2bExcelButton, [], 15000);
  if (!excel.ok) {
    await activateTab(tab);
    return failPortalAction(
      tab.id,
      pageFailureText(excel, 'Could not find the GSTR-2B Excel button on the download page.')
    );
  }

  const capture = await waitForPageCapture(tab.id, 'excel', 30000);
  if (!capture) {
    await activateTab(tab);
    return failPortalAction(
      tab.id,
      'No GSTR-2B Excel file was produced. The portal may not have GSTR-2B data for this period, or the page is open and needs the Excel button clicked manually.'
    );
  }

  const saved = await savePortalCapture(capture, { returnKey: 'G2B', period, fy, gstin });
  if (!saved.ok) {
    await activateTab(tab);
    await execInTab(tab.id, pageShowPortalHint, [saved.error || 'Could not save the GSTR-2B Excel file.'])
      .catch(() => {});
  }
  return saved;
}

async function get2bExcel(period, fy, gstin) {
  try {
    const tab = await dashboardTabForFile();
    const selected = await setDashboardPeriod(tab.id, period, fy);
    if (!selected.ok) {
      return failPortalAction(
        tab.id,
        pageFailureText(selected, 'Could not select ' + period + ' on the GST Return Dashboard.')
      );
    }

    const action = await clickTileWithRetry(tab.id, 'G2B', 'DOWNLOAD', 15000);
    if (!action.ok) {
      return failPortalAction(
        tab.id,
        pageFailureText(action, 'Could not find the GSTR-2B DOWNLOAD button for this period.')
      );
    }

    const dlTab = await waitForTabUrl(
      tab.id,
      /gstr2b\.gst\.gov\.in\/gstr2b\/auth\/gstr2bdwld/i,
      20000
    );
    if (!dlTab) {
      return failPortalAction(tab.id, 'The GSTR-2B download page did not open from the Return Dashboard.');
    }
    await waitForTabComplete(dlTab.id, 30000).catch(() => null);

    return capture2bExcelOnTab(dlTab, period, fy, gstin);
  } catch (error) {
    return classifyOperationError(error, 'Could not open the GSTR-2B download page.');
  }
}

async function activateTab(tab) {
  if (!tab || !tab.id) return;
  try {
    await chrome.tabs.update(tab.id, { active: true });
  } catch {
    // no-op
  }
  if (tab.windowId) {
    try {
      await chrome.windows.update(tab.windowId, { focused: true });
    } catch {
      // no-op
    }
  }
}

async function openPortal(target, activate = true) {
  if (target === 'login') {
    const tabs = await queryTabs(['https://services.gst.gov.in/*']);
    const login = tabs.find((tab) => /\/services\/(?:login|auth\/login)/i.test(tab.url || ''));
    if (login) {
      if (activate) await activateTab(login);
      return { ok: true };
    }
    await chrome.tabs.create({ url: 'https://services.gst.gov.in/services/login', active: activate });
    return { ok: true };
  }

  if (target === 'gstr1') {
    try {
      const tab = await ensureG1Tab();
      if (activate) await activateTab(tab);
      return { ok: true };
    } catch (error) {
      return classifyOperationError(error, 'Could not open GSTR-1.');
    }
  }

  if (target === '2b') {
    try {
      const tab = await ensure2bTab();
      if (activate) await activateTab(tab);
      return { ok: true };
    } catch (error) {
      return classifyOperationError(error, 'Could not open GSTR-2B.');
    }
  }

  if (target === 'annual') {
    try {
      const tab = await ensureAnnualReturnPage();
      if (activate) await activateTab(tab);
      return { ok: true, tabId: tab.id, url: tab.url };
    } catch (error) {
      return classifyOperationError(error, 'Could not open the GST Annual Return page.');
    }
  }

  return ensureReturnHandoff({ activate });
}

function gstr1ZipName(url, period) {
  try {
    const name = new URL(String(url || '')).pathname.split('/').pop();
    if (name) return decodeURIComponent(name);
  } catch {
    // fall through
  }
  return 'GSTR1_' + period + '.zip';
}

function gstr1XlsxFailure(fetched) {
  const state = fetched?.state || 'ERROR';
  const code = fetched?.code || (
    state === 'SESSION' || state === 'ACCESS_DENIED' || state === 'LOGIN' || state === 'NO_TAB'
      ? state
      : 'GSTR1_XLSX_FAILED'
  );
  return {
    ok: false,
    code,
    state,
    error: fetched?.error || fetched?.message ||
      'Could not build the GSTR-1 Excel workbook for this period.'
  };
}

async function fetchGstr1Return(period, gstin) {
  const tab = await getReturnTab();
  if (!tab) {
    return {
      ok: false,
      code: 'NO_TAB',
      error: 'Open the Return Dashboard first. Click Open Return Dashboard, then retry the Excel export.'
    };
  }
  const tabBlocker = getReturnTabBlocker(tab);
  if (tabBlocker) return tabBlocker;

  let response;
  try {
    response = await execInTab(tab.id, pageOffline, ['GSTR1', period, 0]);
  } catch {
    return {
      ok: false,
      code: 'ERROR',
      error: 'Could not read the GSTR-1 offline file from the portal tab. Refresh the Return Dashboard and retry.'
    };
  }

  if (isSessionResponse(response)) return sessionFailure(response);

  const json = parseJson(response.text);
  const info = parseFileInfo(json || response.text || '');
  if (info.state === 'GENERATING') {
    return {
      ok: false,
      state: 'GENERATING',
      error: 'The GST portal is still generating the GSTR-1 offline file. Wait for it to finish, then retry.'
    };
  }
  if (info.state !== 'AVAILABLE' || !info.urls.length) {
    return {
      ok: false,
      state: info.state || 'NOT_GENERATED',
      error: info.message
        ? friendlyError(info.message, response.status)
        : 'No GSTR-1 offline file is available for ' + period + '. Use Gen or Generate all first.'
    };
  }

  const url = info.urls[0];
  const fetched = await fetchPortalFile(url);
  if (!fetched.ok) return fetched;

  const extracted = await extractJsonFromZip(fetched.bytes);
  if (!extracted.ok) {
    return {
      ok: false,
      state: 'ERROR',
      error: extracted.error || 'The portal GSTR-1 ZIP does not contain a readable JSON file.'
    };
  }

  let payload;
  try {
    payload = JSON.parse(extracted.text);
  } catch {
    return {
      ok: false,
      state: 'ERROR',
      error: 'The GSTR-1 JSON inside the portal ZIP is not valid JSON.'
    };
  }

  const ret = normalizeGstr1Return(payload, {
    period,
    source: {
      zipName: gstr1ZipName(url, period),
      jsonName: extracted.name,
      size: fetched.bytes.length
    }
  });
  if (!ret) {
    return { ok: false, state: 'ERROR', error: 'The GSTR-1 JSON could not be normalised.' };
  }
  if (ret.meta.period !== period) {
    return {
      ok: false,
      state: 'ERROR',
      error: 'The portal returned a GSTR-1 for ' + (ret.meta.period || 'an unknown period') +
        ' instead of ' + period + '.'
    };
  }
  if (gstin && ret.meta.gstin && ret.meta.gstin !== String(gstin).toUpperCase()) {
    return {
      ok: false,
      state: 'ERROR',
      code: 'GSTIN_MISMATCH',
      error: 'The GSTR-1 JSON belongs to ' + ret.meta.gstin + ', not ' + gstin + '.'
    };
  }
  return { ok: true, return: ret };
}

function emitGstr1Progress(payload) {
  try {
    chrome.runtime.sendMessage({ type: 'xlsx:progress', ...payload }, () => {
      void chrome.runtime.lastError;
    });
  } catch {
    // The popup may be closed; the worker still finishes and saves the file.
  }
}

function cancelGstr1XlsxJob(jobId) {
  if (gstr1XlsxJob && (!jobId || gstr1XlsxJob.id === jobId)) {
    gstr1XlsxJob.cancel = true;
    return { ok: true, cancelled: true };
  }
  return { ok: true, cancelled: false };
}

async function buildGstr1Xlsx(message) {
  let periodItems;
  try {
    periodItems = normalizePeriods(message.periods || (message.period ? [message.period] : []));
  } catch (error) {
    return { ok: false, error: error && error.message ? error.message : 'Choose a valid period range.' };
  }
  if (!periodItems.length) {
    return { ok: false, error: 'Choose at least one GSTR-1 period.' };
  }
  if (gstr1XlsxJob) {
    return { ok: false, code: 'BUSY', error: 'A GSTR-1 Excel export is already running.' };
  }

  const gstin = String(message.gstin || '').trim().toUpperCase() || 'GSTIN';
  const job = {
    id: String(message.jobId || ('xlsx-' + Date.now())),
    cancel: false
  };
  gstr1XlsxJob = job;
  const returns = [];
  const failures = [];

  try {
    for (let index = 0; index < periodItems.length; index += 1) {
      if (job.cancel) break;
      const item = periodItems[index];
      emitGstr1Progress({
        jobId: job.id,
        phase: 'fetch',
        index: index + 1,
        total: periodItems.length,
        period: item.period,
        label: item.label,
        state: 'FETCHING'
      });

      let fetched;
      try {
        fetched = await fetchGstr1Return(item.period, gstin);
      } catch (error) {
        fetched = {
          ok: false,
          state: 'ERROR',
          error: String(error && error.message || error)
        };
      }

      if (!fetched.ok) {
        const failure = gstr1XlsxFailure(fetched);
        failures.push({ period: item.period, label: item.label, ...failure });
        emitGstr1Progress({
          jobId: job.id,
          phase: 'fetch',
          index: index + 1,
          total: periodItems.length,
          period: item.period,
          label: item.label,
          state: failure.state || 'ERROR',
          error: failure.error
        });
        if (failure.code === 'SESSION' || failure.state === 'SESSION' ||
            failure.code === 'ACCESS_DENIED' || failure.state === 'ACCESS_DENIED' ||
            failure.code === 'NO_TAB' || failure.code === 'LOGIN') {
          return { ok: false, code: failure.code || failure.state, error: failure.error, failures };
        }
        await sleep(250);
        continue;
      }

      returns.push(fetched.return);
      emitGstr1Progress({
        jobId: job.id,
        phase: 'fetch',
        index: index + 1,
        total: periodItems.length,
        period: item.period,
        label: item.label,
        state: 'AVAILABLE'
      });
      await sleep(200);
    }

    if (!returns.length) {
      const first = failures[0];
      return {
        ok: false,
        cancelled: job.cancel,
        code: job.cancel ? 'CANCELLED' : (first?.code || 'NO_DATA'),
        error: job.cancel
          ? 'The Excel export was stopped before any period was read.'
          : (first?.error || 'No GSTR-1 offline JSON was available for the selected periods.'),
        failures
      };
    }

    emitGstr1Progress({
      jobId: job.id,
      phase: 'build',
      index: returns.length,
      total: periodItems.length,
      state: 'BUILDING'
    });

    const workbook = buildGstr1Workbook({
      gstin,
      periods: periodItems.map((item) => item.period),
      returns,
      generatedAt: new Date(),
      application: 'GST Return Kit'
    });
    const bytes = await buildXlsx(workbook);
    if (bytes.length > MAX_GSTR1_XLSX_BYTES) {
      return {
        ok: false,
        code: 'TOO_LARGE',
        error: 'The GSTR-1 workbook is larger than the extension will save in one file. Choose fewer periods.'
      };
    }

    const filename = buildGstr1DownloadPath({
      gstin,
      periods: periodItems.map((item) => item.period)
    });
    const dataUrl = 'data:' + xlsxMimeType() + ';base64,' + bytesToBase64(bytes);
    const download = await startDownload(dataUrl, filename);
    const skipped = failures.length;
    const messageText = 'Saved ' + download.filename +
      (skipped ? ' (' + skipped + ' period' + (skipped === 1 ? '' : 's') + ' skipped)' : '') + '.';
    return {
      ok: true,
      filename: download.filename,
      downloadId: download.downloadId,
      message: messageText,
      failures,
      cancelled: job.cancel,
      summary: workbook.summary
    };
  } catch (error) {
    return {
      ok: false,
      state: 'ERROR',
      error: error && error.message ? error.message : 'Could not build the GSTR-1 Excel workbook.'
    };
  } finally {
    gstr1XlsxJob = null;
  }
}

async function fetchGstr2bReturn(period, fy, gstin) {
  let tab;
  try {
    tab = await ensure2bTab(period, fy);
  } catch (error) {
    return classifyOperationError(error, 'Could not open GSTR-2B for this period.');
  }

  let result;
  try {
    result = await execInTab(tab.id, pageGet2bMerged, [period]);
  } catch {
    return {
      ok: false,
      state: 'ERROR',
      error: 'Could not read GSTR-2B from the portal tab. Reload GSTR-2B and retry.'
    };
  }

  if (!result) {
    return { ok: false, state: 'ERROR', error: 'The GSTR-2B page returned no data.' };
  }
  if (!result.ok) {
    if (result.session) {
      return {
        ok: false, code: 'SESSION',
        state: 'SESSION',
        error: 'Your GST portal session has expired. Log in again and refresh this popup.'
      };
    }
    return {
      ok: false,
      state: 'NOT_AVAILABLE',
      error: friendlyError(result.error || result.text || 'GSTR-2B data is not available for this period.', 0)
    };
  }
  if (!result.json || typeof result.json !== 'object') {
    return { ok: false, state: 'ERROR', error: 'The GSTR-2B page returned no JSON data.' };
  }

  const ret = normalizeGstr2bReturn(result.json, {
    period,
    source: {
      jsonName: 'GSTR2B_' + String(gstin || 'GSTIN') + '_' + period + '.json',
      size: 0
    }
  });
  if (!ret) {
    return { ok: false, state: 'ERROR', error: 'The GSTR-2B JSON could not be normalised.' };
  }
  if (ret.meta.period !== period) {
    return {
      ok: false,
      state: 'ERROR',
      error: 'The portal returned GSTR-2B for ' + (ret.meta.period || 'an unknown period') +
        ' instead of ' + period + '.'
    };
  }
  if (gstin && ret.meta.gstin && ret.meta.gstin !== String(gstin).toUpperCase()) {
    return {
      ok: false,
      code: 'GSTIN_MISMATCH',
      state: 'ERROR',
      error: 'The GSTR-2B JSON belongs to ' + ret.meta.gstin + ', not ' + gstin + '.'
    };
  }
  return { ok: true, return: ret };
}

function cancelGstr2bXlsxJob(jobId) {
  if (gstr2bXlsxJob && (!jobId || gstr2bXlsxJob.id === jobId)) {
    gstr2bXlsxJob.cancel = true;
    return { ok: true, cancelled: true };
  }
  return { ok: true, cancelled: false };
}

async function buildGstr2bXlsx(message) {
  let periodItems;
  try {
    periodItems = normalizePeriods(message.periods || (message.period ? [message.period] : []));
  } catch (error) {
    return { ok: false, error: error && error.message ? error.message : 'Choose a valid period range.' };
  }
  if (!periodItems.length) {
    return { ok: false, error: 'Choose at least one GSTR-2B period.' };
  }
  if (gstr2bXlsxJob) {
    return { ok: false, code: 'BUSY', error: 'A GSTR-2B Excel export is already running.' };
  }

  const gstin = String(message.gstin || '').trim().toUpperCase() || 'GSTIN';
  const job = {
    id: String(message.jobId || ('xlsx2b-' + Date.now())),
    cancel: false
  };
  gstr2bXlsxJob = job;
  const returns = [];
  const failures = [];

  try {
    for (let index = 0; index < periodItems.length; index += 1) {
      if (job.cancel) break;
      const item = periodItems[index];
      emitGstr1Progress({
        jobId: job.id,
        returnKey: 'G2B',
        phase: 'fetch',
        index: index + 1,
        total: periodItems.length,
        period: item.period,
        label: item.label,
        state: 'FETCHING'
      });

      let fetched;
      try {
        fetched = await fetchGstr2bReturn(item.period, item.fy, gstin);
      } catch (error) {
        fetched = { ok: false, state: 'ERROR', error: String(error && error.message || error) };
      }

      if (!fetched.ok) {
        const failure = gstr1XlsxFailure(fetched);
        failures.push({ period: item.period, label: item.label, ...failure });
        emitGstr1Progress({
          jobId: job.id,
          returnKey: 'G2B',
          phase: 'fetch',
          index: index + 1,
          total: periodItems.length,
          period: item.period,
          label: item.label,
          state: failure.state || 'ERROR',
          error: failure.error
        });
        if (failure.code === 'SESSION' || failure.state === 'SESSION' ||
            failure.code === 'ACCESS_DENIED' || failure.state === 'ACCESS_DENIED' ||
            failure.code === 'NO_TAB' || failure.code === 'LOGIN') {
          return { ok: false, code: failure.code || failure.state, error: failure.error, failures };
        }
        await sleep(250);
        continue;
      }

      returns.push(fetched.return);
      emitGstr1Progress({
        jobId: job.id,
        returnKey: 'G2B',
        phase: 'fetch',
        index: index + 1,
        total: periodItems.length,
        period: item.period,
        label: item.label,
        state: 'AVAILABLE'
      });
      await sleep(200);
    }

    if (!returns.length) {
      const first = failures[0];
      return {
        ok: false,
        cancelled: job.cancel,
        code: job.cancel ? 'CANCELLED' : (first?.code || 'NO_DATA'),
        error: job.cancel
          ? 'The GSTR-2B Excel export was stopped before any period was read.'
          : (first?.error || 'No GSTR-2B data was available for the selected periods.'),
        failures
      };
    }

    emitGstr1Progress({
      jobId: job.id,
      returnKey: 'G2B',
      phase: 'build',
      index: returns.length,
      total: periodItems.length,
      state: 'BUILDING'
    });

    const workbook = buildGstr2bWorkbook({
      gstin,
      periods: periodItems.map((item) => item.period),
      returns,
      generatedAt: new Date(),
      application: 'GST Return Kit'
    });
    const bytes = await buildXlsx(workbook);
    if (bytes.length > MAX_GSTR1_XLSX_BYTES) {
      return {
        ok: false,
        code: 'TOO_LARGE',
        error: 'The GSTR-2B workbook is larger than the extension will save in one file. Choose fewer periods.'
      };
    }

    const filename = buildGstr2bDownloadPath({
      gstin,
      periods: periodItems.map((item) => item.period)
    });
    const dataUrl = 'data:' + xlsxMimeType() + ';base64,' + bytesToBase64(bytes);
    const download = await startDownload(dataUrl, filename);
    const skipped = failures.length;
    const messageText = 'Saved ' + download.filename +
      (skipped ? ' (' + skipped + ' period' + (skipped === 1 ? '' : 's') + ' skipped)' : '') + '.';
    return {
      ok: true,
      filename: download.filename,
      downloadId: download.downloadId,
      message: messageText,
      failures,
      cancelled: job.cancel,
      summary: workbook.summary
    };
  } catch (error) {
    return {
      ok: false,
      state: 'ERROR',
      error: error && error.message ? error.message : 'Could not build the GSTR-2B Excel workbook.'
    };
  } finally {
    gstr2bXlsxJob = null;
  }
}

async function fetchGstr3bReturn(period) {
  const tab = await getReturnTab();
  if (!tab) {
    return {
      ok: false,
      code: 'NO_TAB',
      error: 'Open the Return Dashboard first. Click Open Return Dashboard, then retry the Excel export.'
    };
  }
  const tabBlocker = getReturnTabBlocker(tab);
  if (tabBlocker) return tabBlocker;

  let result;
  try {
    result = await execInTab(tab.id, pageGstr3bJson, [period]);
  } catch {
    return {
      ok: false,
      state: 'ERROR',
      error: 'Could not read the GSTR-3B summary from the portal tab. Refresh the Return Dashboard and retry.'
    };
  }
  if (!result) {
    return { ok: false, state: 'ERROR', error: 'The GST portal returned no GSTR-3B summary.' };
  }
  if (!result.ok) {
    if (result.session) {
      return {
        ok: false,
        code: 'SESSION',
        state: 'SESSION',
        error: 'Your GST portal session has expired. Log in again and refresh this popup.'
      };
    }
    return {
      ok: false,
      state: 'ERROR',
      error: friendlyError(result.error || 'GSTR-3B summary is not available for this period.', 0)
    };
  }
  if (!result.json || typeof result.json !== 'object') {
    return { ok: false, state: 'ERROR', error: 'The portal returned an empty GSTR-3B summary.' };
  }

  const ret = normalizeGstr3bReturn(result.json, {
    period,
    source: {
      jsonName: 'GSTR3B_' + period + '.json',
      size: 0
    }
  });
  if (!ret) {
    return { ok: false, state: 'ERROR', error: 'The GSTR-3B JSON could not be normalised.' };
  }
  if (ret.meta.period !== period) {
    return {
      ok: false,
      state: 'ERROR',
      error: 'The portal returned GSTR-3B for ' + (ret.meta.period || 'an unknown period') +
        ' instead of ' + period + '.'
    };
  }
  return { ok: true, return: ret };
}

function cancelGstr3bXlsxJob(jobId) {
  if (gstr3bXlsxJob && (!jobId || gstr3bXlsxJob.id === jobId)) {
    gstr3bXlsxJob.cancel = true;
    return { ok: true, cancelled: true };
  }
  return { ok: true, cancelled: false };
}

async function buildGstr3bXlsx(message) {
  let periodItems;
  try {
    periodItems = normalizePeriods(message.periods || (message.period ? [message.period] : []));
  } catch {
    return { ok: false, error: 'A GSTR-3B workbook is limited to 24 months.' };
  }
  if (!periodItems.length) {
    return { ok: false, error: 'Choose at least one GSTR-3B period.' };
  }
  if (gstr3bXlsxJob) {
    return { ok: false, code: 'BUSY', error: 'A GSTR-3B Excel export is already running.' };
  }

  const gstin = String(message.gstin || '').trim().toUpperCase() || 'GSTIN';
  const job = {
    id: String(message.jobId || ('xlsx3b-' + Date.now())),
    cancel: false
  };
  gstr3bXlsxJob = job;
  const returns = [];
  const failures = [];

  try {
    for (let index = 0; index < periodItems.length; index += 1) {
      if (job.cancel) break;
      const item = periodItems[index];
      emitGstr1Progress({
        jobId: job.id,
        returnKey: 'G3B',
        phase: 'fetch',
        index: index + 1,
        total: periodItems.length,
        period: item.period,
        label: item.label,
        state: 'FETCHING'
      });

      let fetched;
      try {
        fetched = await fetchGstr3bReturn(item.period);
      } catch (error) {
        fetched = { ok: false, state: 'ERROR', error: String(error && error.message || error) };
      }

      if (!fetched.ok) {
        const failure = gstr1XlsxFailure(fetched);
        failures.push({ period: item.period, label: item.label, ...failure });
        emitGstr1Progress({
          jobId: job.id,
          returnKey: 'G3B',
          phase: 'fetch',
          index: index + 1,
          total: periodItems.length,
          period: item.period,
          label: item.label,
          state: failure.state || 'ERROR',
          error: failure.error
        });
        if (failure.code === 'SESSION' || failure.state === 'SESSION' ||
            failure.code === 'ACCESS_DENIED' || failure.state === 'ACCESS_DENIED' ||
            failure.code === 'NO_TAB' || failure.code === 'LOGIN') {
          return { ok: false, code: failure.code || failure.state, error: failure.error, failures };
        }
        await sleep(250);
        continue;
      }

      returns.push(fetched.return);
      emitGstr1Progress({
        jobId: job.id,
        returnKey: 'G3B',
        phase: 'fetch',
        index: index + 1,
        total: periodItems.length,
        period: item.period,
        label: item.label,
        state: 'AVAILABLE'
      });
      await sleep(200);
    }

    if (!returns.length) {
      const first = failures[0];
      return {
        ok: false,
        cancelled: job.cancel,
        code: job.cancel ? 'CANCELLED' : (first?.code || 'NO_DATA'),
        error: job.cancel
          ? 'The GSTR-3B Excel export was stopped before any period was read.'
          : (first?.error || 'No GSTR-3B data was available for the selected periods.'),
        failures
      };
    }

    emitGstr1Progress({
      jobId: job.id,
      returnKey: 'G3B',
      phase: 'build',
      index: returns.length,
      total: periodItems.length,
      state: 'BUILDING'
    });

    const workbook = buildGstr3bWorkbook({
      gstin,
      periods: periodItems.map((item) => item.period),
      returns,
      generatedAt: new Date(),
      application: 'GST Return Kit'
    });
    const bytes = await buildXlsx(workbook);
    if (bytes.length > MAX_GSTR1_XLSX_BYTES) {
      return {
        ok: false,
        code: 'TOO_LARGE',
        error: 'The GSTR-3B workbook is larger than the extension will save in one file. Choose fewer periods.'
      };
    }

    const filename = buildGstr3bDownloadPath({
      gstin,
      periods: periodItems.map((item) => item.period)
    });
    const dataUrl = 'data:' + xlsxMimeType() + ';base64,' + bytesToBase64(bytes);
    const download = await startDownload(dataUrl, filename);
    const skipped = failures.length;
    const messageText = 'Saved ' + download.filename +
      (skipped ? ' (' + skipped + ' period' + (skipped === 1 ? '' : 's') + ' skipped)' : '') + '.';
    return {
      ok: true,
      filename: download.filename,
      downloadId: download.downloadId,
      message: messageText,
      failures,
      cancelled: job.cancel,
      summary: workbook.summary
    };
  } catch (error) {
    return {
      ok: false,
      state: 'ERROR',
      error: error && error.message ? error.message : 'Could not build the GSTR-3B Excel workbook.'
    };
  } finally {
    gstr3bXlsxJob = null;
  }
}

async function handleMessage(message) {
  switch (message && message.type) {
    case 'context:get':
      return getContext(Boolean(message.force));
    case 'status:get':
      return getStatuses(message.returnKey, message.periods);
    case 'status:2b':
      return get2bStatuses(message.periods, message.gstin);
    case 'annual:status':
      return getAnnualStatus(message.fy, message.gstin);
    case 'portal:active':
      return getActivePortalTab();
    case 'annual:open':
      return openAnnualReturn();
    case 'annual:download':
      return downloadAnnualDocument(message.fy, message.docId, message.gstin);
    case 'json:get':
      return getJsonDownload(message.returnKey, message.period, message.fy, message.gstin);
    case 'json:generate':
      return generateFile(message.returnKey, message.period, message.fy, message.gstin);
    case 'json:generateAll':
      return generateAllFiles(message.returnKey, message.periods, message.fy, message.gstin, message.jobId);
    case 'json:2b':
      return get2bJson(message.period, message.fy, message.gstin);
    case 'files:list':
      return fileStatesList(message.gstin, message.fy);
    case 'files:probe':
      return probeFiles(message.returnKey, message.periods, message.fy, message.gstin);
    case 'files:cancel':
      return cancelGenerationJob(message.jobId);
    case 'pdf:get':
      return getPdf(message.returnKey, message.period, message.fy, message.gstin);
    case 'excel:2b':
      return get2bExcel(message.period, message.fy, message.gstin);
    case 'xlsx:gstr1':
      return buildGstr1Xlsx(message);
    case 'xlsx:gstr1All':
      return buildGstr1Xlsx(message);
    case 'xlsx:cancel':
      return cancelGstr1XlsxJob(message.jobId);
    case 'xlsx:gstr2b':
      return buildGstr2bXlsx(message);
    case 'xlsx:gstr2bAll':
      return buildGstr2bXlsx(message);
    case 'xlsx:gstr2bCancel':
      return cancelGstr2bXlsxJob(message.jobId);
    case 'xlsx:gstr3b':
      return buildGstr3bXlsx(message);
    case 'xlsx:gstr3bAll':
      return buildGstr3bXlsx(message);
    case 'xlsx:gstr3bCancel':
      return cancelGstr3bXlsxJob(message.jobId);
    case 'portal:open':
      return openPortal(message.target, message.activate !== false);
    case 'cache:clear':
      cache.clear();
      return { ok: true };
    default:
      return { ok: false, error: 'Unknown request.' };
  }
}

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (!message || typeof message.type !== 'string') return false;
  handleMessage(message)
    .then((response) => sendResponse(response))
    .catch((error) => {
      console.error('[GST Return Kit] request failed:', error);
      sendResponse({
        ok: false,
        code: error && error.code ? error.code : '',
        state: error && error.state ? error.state : '',
        error: error && error.message ? error.message : 'Unexpected extension error.'
      });
    });
  return true;
});
