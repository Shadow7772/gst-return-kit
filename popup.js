import { RETURN_META, normalizeReturnKey, buildPeriodRange, fyFromPeriod, getCurrentFy } from './lib/portal.js';
import {
  readGstr1Files,
  buildGstr1Workbook,
  buildGstr1DownloadPath,
  normalizePeriods
} from './lib/gstr1.js';
import { buildXlsx, xlsxMimeType } from './lib/xlsx.js';
import {
  readGstr2bFiles,
  buildGstr2bWorkbook,
  buildGstr2bDownloadPath
} from './lib/gstr2b.js';
import {
  readGstr3bFiles,
  buildGstr3bWorkbook,
  buildGstr3bDownloadPath
} from './lib/gstr3b.js';

const el = (id) => document.getElementById(id);

const ui = {
  openPortalBtn: el('openPortalBtn'),
  toast: el('toast'),
  connectPanel: el('connectPanel'),
  connectTitle: el('connectTitle'),
  connectMessage: el('connectMessage'),
  connectActionBtn: el('connectActionBtn'),
  retryBtn: el('retryBtn'),
  connectConvertBtn: el('connectConvertBtn'),
  connectConvert2bBtn: el('connectConvert2bBtn'),
  connectConvert3bBtn: el('connectConvert3bBtn'),
  jsonFileInput: el('jsonFileInput'),
  json2bFileInput: el('json2bFileInput'),
  json3bFileInput: el('json3bFileInput'),
  workspace: el('workspace'),
  taxpayerAvatar: el('taxpayerAvatar'),
  taxpayerName: el('taxpayerName'),
  taxpayerGstin: el('taxpayerGstin'),
  taxpayerStatus: el('taxpayerStatus'),
  connectionText: el('connectionText'),
  fySelect: el('fySelect'),
  fyField: el('fyField'),
  modeSwitch: el('modeSwitch'),
  refreshBtn: el('refreshBtn'),
  navSwitch: el('navSwitch'),
  navReturnsBtn: el('navReturnsBtn'),
  navAnnualBtn: el('navAnnualBtn'),
  monthlyTabs: el('monthlyTabs'),
  modeFyBtn: el('modeFyBtn'),
  modeCustomBtn: el('modeCustomBtn'),
  customRangePanel: el('customRangePanel'),
  bulkBar: el('bulkBar'),
  annualPanel: el('annualPanel'),
  annualFyLabel: el('annualFyLabel'),
  annualStatusPill: el('annualStatusPill'),
  annualDocs: el('annualDocs'),
  annualDownloadAllBtn: el('annualDownloadAllBtn'),
  annualOpenBtn: el('annualOpenBtn'),
  annualNote: el('annualNote'),
  periodTablePanel: el('periodTablePanel'),
  tabs: Array.from(document.querySelectorAll('.tab[data-return]')),
  bulkGenerateBtn: el('bulkGenerateBtn'),
  bulkDownloadBtn: el('bulkDownloadBtn'),
  bulkExcelBtn: el('bulkExcelBtn'),
  bulkConvertBtn: el('bulkConvertBtn'),
  bulkConvert2bBtn: el('bulkConvert2bBtn'),
  bulkConvert3bBtn: el('bulkConvert3bBtn'),
  bulkStatus: el('bulkStatus'),
  bulkStopBtn: el('bulkStopBtn'),
  rangeFromMonth: el('rangeFromMonth'),
  rangeFromYear: el('rangeFromYear'),
  rangeToMonth: el('rangeToMonth'),
  rangeToYear: el('rangeToYear'),
  rangeApplyBtn: el('rangeApplyBtn'),
  rangeGenerateBtn: el('rangeGenerateBtn'),
  rangeDownloadBtn: el('rangeDownloadBtn'),
  rangeExcelBtn: el('rangeExcelBtn'),
  rangeSummary: el('rangeSummary'),
  filingHeader: el('filingHeader'),
  periodRows: el('periodRows'),
  tableMessage: el('tableMessage'),
  hint: el('hint'),
  diag: el('diag'),
  logCount: el('logCount'),
  copyLogsBtn: el('copyLogsBtn'),
  clearLogsBtn: el('clearLogsBtn'),
  logList: el('logList')
};

const state = {
  context: null,
  years: [],
  fy: '',
  activeReturn: 'G3B',
  periods: [],
  allPeriods: [],
  status: { G3B: null, G1: null, G2B: null },
  statusLoading: { G3B: false, G1: false, G2B: false },
  fileState: { G3B: {}, G1: {}, G2B: {} },
  fileMeta: { G3B: {}, G1: {}, G2B: {} },
  fileGstin: '',
  busy: new Set(),
  bulk: null,
  pollTimer: null,
  polling: false,
  rangeLoaded: false,
  periodMode: 'fy',
  navMode: 'returns',
  monthlyReturn: 'G3B',
  monthlyFy: '',
  annual: {
    loading: false,
    loadingFy: '',
    opening: false,
    bulk: null,
    status: null,
    error: '',
    files: {}
  },
  logs: [],
  viewToken: 0,
  loadedFy: '',
  connectTarget: 'return',
  connecting: false,
  refreshing: false,
  toastTimer: null
};

function rpc(type, payload = {}, timeoutMs = 120000) {
  return new Promise((resolve) => {
    let settled = false;
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      resolve({ ok: false, error: 'The GST portal request timed out. Try again.' });
    }, timeoutMs);

    try {
      chrome.runtime.sendMessage({ type, ...payload }, (response) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        if (chrome.runtime.lastError) {
          resolve({ ok: false, error: chrome.runtime.lastError.message });
          return;
        }
        resolve(response || { ok: false, error: 'The extension worker returned no response.' });
      });
    } catch (error) {
      clearTimeout(timer);
      settled = true;
      resolve({ ok: false, error: String(error && error.message || error) });
    }
  });
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function storageGet(key) {
  return new Promise((resolve) => {
    try {
      chrome.storage.local.get([key], (items) => resolve(items ? items[key] ?? null : null));
    } catch {
      resolve(null);
    }
  });
}

function storageSet(value) {
  return new Promise((resolve) => {
    try {
      chrome.storage.local.set(value, () => resolve());
    } catch {
      resolve();
    }
  });
}

function toast(message, type = 'info') {
  if (!message) return;
  ui.toast.hidden = false;
  ui.toast.className = 'toast ' + type;
  ui.toast.textContent = String(message);
  if (state.toastTimer) clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(() => {
    ui.toast.hidden = true;
  }, type === 'error' ? 8000 : 5000);
}

function log(message, level = 'info') {
  if (!message) return;
  const text = String(message);
  state.logs.push({
    at: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }),
    message: text,
    level
  });
  if (state.logs.length > 100) state.logs.shift();
  renderLogs();
  if (level === 'error' && ui.diag) ui.diag.open = true;
}

function renderLogs() {
  if (!ui.logList) return;
  ui.logCount.textContent = String(state.logs.length);
  ui.logList.replaceChildren();
  for (const entry of state.logs) {
    const li = document.createElement('li');
    li.className = entry.level;
    const time = document.createElement('span');
    time.className = 'log-time';
    time.textContent = entry.at;
    const message = document.createElement('span');
    message.textContent = entry.message;
    li.append(time, message);
    ui.logList.appendChild(li);
  }
  ui.logList.scrollTop = ui.logList.scrollHeight;
}

function showConnect(result = {}) {
  stopFilePolling();
  if (ui.workspace) ui.workspace.hidden = true;
  if (ui.connectPanel) ui.connectPanel.hidden = false;
  if (ui.connectConvertBtn) ui.connectConvertBtn.disabled = Boolean(state.bulk);
  if (ui.connectConvert2bBtn) ui.connectConvert2bBtn.disabled = Boolean(state.bulk);
  if (ui.connectConvert3bBtn) ui.connectConvert3bBtn.disabled = Boolean(state.bulk);

  const code = String(result.code || '');
  let target = 'return';
  let title = 'Open the Return Dashboard';
  let message = result.error ||
    'The extension opens the GST services dashboard and clicks the portal\'s own Return Dashboard link. Log in first if the portal asks.';
  let action = 'Open Return Dashboard';

  if (code === 'SESSION' || code === 'LOGIN') {
    target = 'login';
    title = 'GST portal login required';
    message = result.error ||
      'Your GST session is missing or expired. Log in to the portal, then click Retry.';
    action = 'Log in to GST portal';
  } else if (code === 'ACCESS_DENIED') {
    target = 'return';
    title = 'GST portal access denied';
    message = result.error ||
      'The GST portal denied the return-dashboard handoff. Click Repair portal session. If it still fails, log out, clear cookies for gst.gov.in, and log in again from services.gst.gov.in.';
    action = 'Repair portal session';
  } else if (code === 'NO_TAB') {
    target = 'return';
    title = 'Open the Return Dashboard';
    message = result.error ||
      'Click Open Return Dashboard. The extension will use the services dashboard handoff rather than jumping directly to the return URL.';
    action = 'Open Return Dashboard';
  } else if (code === 'HANDOFF_FAILED' || code === 'TIMEOUT' || code === 'TAB_CLOSED') {
    target = 'return';
    title = 'Could not open the Return Dashboard';
    message = result.error ||
      'The services-dashboard handoff did not complete. Click Retry handoff. If it still fails, open the Return Dashboard manually from the services dashboard.';
    action = 'Retry handoff';
  } else if (result.error) {
    target = 'retry';
    title = 'Could not connect';
    message = result.error;
    action = 'Retry connection';
  }

  state.connectTarget = target;
  ui.connectTitle.textContent = title;
  ui.connectMessage.textContent = message;
  ui.connectActionBtn.textContent = action;
  ui.retryBtn.hidden = false;
}

function renderProfile() {
  const profile = state.context?.profile || {};
  const name = String(profile.name || 'Taxpayer').trim();
  const gstin = String(profile.gstin || '').trim();
  const status = String(profile.status || 'Unknown').trim();

  ui.taxpayerName.textContent = name;
  ui.taxpayerName.title = name;
  ui.taxpayerGstin.textContent = gstin || '—';
  ui.taxpayerGstin.title = gstin || 'No GSTIN available';
  ui.taxpayerStatus.textContent = status;
  ui.taxpayerAvatar.textContent = (name.charAt(0) || 'G').toUpperCase();

  const lower = status.toLowerCase();
  const cls = lower.includes('active') ? 'active'
    : lower.includes('suspend') ? 'suspended'
      : lower.includes('cancel') ? 'cancelled' : 'unknown';
  ui.taxpayerStatus.className = 'status-text ' + cls;

  ui.connectionText.textContent = 'Connected';
}

function renderYears() {
  ui.fySelect.replaceChildren();
  for (const year of state.years) {
    const option = document.createElement('option');
    option.value = year.year;
    option.textContent = 'FY ' + year.year;
    ui.fySelect.appendChild(option);
  }
  ui.fySelect.disabled = state.years.length === 0;
  if (state.fy && state.years.some((year) => year.year === state.fy)) {
    ui.fySelect.value = state.fy;
  } else {
    state.fy = state.years[0]?.year || '';
    if (state.fy) ui.fySelect.value = state.fy;
  }
}

function filingPillClass(status) {
  const label = String(status?.label || '').toLowerCase();
  if (!status || status.found === false) return 'pill muted';
  if (label.includes('checking')) return 'pill loading';
  if (label.includes('filed') && !label.includes('not filed')) return 'pill filed';
  if (label.includes('submitted')) return 'pill submitted';
  if (label.includes('not filed')) return 'pill notfiled';
  if (label.includes('delayed') || label.includes('busy')) return 'pill warn';
  if (label.includes('error') || label.includes('expired') || label.includes('offline')) return 'pill error';
  return 'pill muted';
}

function availabilityPillClass(status, loading) {
  if (!status) return loading ? 'pill loading' : 'pill muted';
  if (status.available === true) return 'pill filed';
  if (status.available === false) return 'pill warn';
  if (status.label === 'Open 2B') return 'pill muted';
  if (status.error) return 'pill error';
  return 'pill muted';
}

function availabilityLabel(status, loading) {
  if (status?.available === true) return 'Available';
  if (status?.available === false) return 'Not generated';
  if (status?.label === 'Open 2B') return 'Open 2B';
  if (status?.error) return 'Check failed';
  if (loading) return 'Checking…';
  return '—';
}

function filePillClass(value) {
  if (value === 'ready') return 'pill filed';
  if (value === 'generating') return 'pill warn';
  if (value === 'expired') return 'pill warn';
  if (value === 'downloading') return 'pill loading';
  if (value === 'error') return 'pill error';
  return 'pill muted';
}

function elapsedShort(timestamp) {
  const started = Number(timestamp || 0);
  if (!started) return '';
  const minutes = Math.max(0, Math.floor((Date.now() - started) / 60000));
  if (minutes < 1) return ' <1m';
  if (minutes < 60) return ' ' + minutes + 'm';
  const hours = Math.floor(minutes / 60);
  return ' ' + hours + 'h ' + (minutes % 60) + 'm';
}

function filePillLabel(value, meta = null) {
  if (value === 'ready') return 'Ready';
  if (value === 'generating') {
    return 'Generating' + elapsedShort(meta?.startedAt || meta?.checkedAt);
  }
  if (value === 'expired') return 'Expired';
  if (value === 'downloading') return 'Saving…';
  if (value === 'error') return 'Error';
  return '—';
}

function fileStateKey(period) {
  return (fyFromPeriod(period) || state.fy) + '|' + period;
}

function getFileState(returnKey, period) {
  return state.fileState[returnKey]?.[fileStateKey(period)] || '';
}

function getFileMeta(returnKey, period) {
  return state.fileMeta[returnKey]?.[fileStateKey(period)] || null;
}

function setFileState(returnKey, period, value, meta = {}) {
  if (!state.fileState[returnKey]) state.fileState[returnKey] = {};
  if (!state.fileMeta[returnKey]) state.fileMeta[returnKey] = {};
  const key = fileStateKey(period);
  const previous = state.fileMeta[returnKey][key] || {};
  const record = { ...previous, ...meta, value };
  if (!Object.prototype.hasOwnProperty.call(meta, 'message')) record.message = '';
  if (value === 'generating' && !record.startedAt) record.startedAt = Date.now();
  if (!record.checkedAt) record.checkedAt = Date.now();
  state.fileState[returnKey][key] = value;
  state.fileMeta[returnKey][key] = record;
  renderTable();
}

function actionKey(returnKey, period, action) {
  return returnKey + ':' + period + ':' + action;
}

function buildRowButton(returnKey, period, action, label, className, title, disabled) {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'btn row-btn ' + className;
  button.textContent = label;
  button.title = title || label;
  button.disabled = Boolean(disabled);
  button.addEventListener('click', (event) => {
    event.preventDefault();
    event.stopPropagation();
    runAction(returnKey, period, action);
  });
  return button;
}

function renderTable() {
  const returnKey = state.activeReturn;
  const meta = RETURN_META[returnKey] || RETURN_META.G3B;
  const annual = returnKey === 'G9';
  if (ui.annualPanel) ui.annualPanel.hidden = !annual;
  if (ui.periodTablePanel) ui.periodTablePanel.hidden = annual;
  if (annual) {
    ui.periodRows.replaceChildren();
    ui.tableMessage.hidden = true;
    renderAnnualPanel();
    updateHint();
    renderBulk();
    return;
  }

  ui.periodRows.replaceChildren();
  ui.tableMessage.hidden = true;
  const is2b = returnKey === 'G2B';
  if (ui.filingHeader) ui.filingHeader.textContent = is2b ? '2B data' : 'Filing';

  if (!state.periods.length) {
    ui.tableMessage.hidden = false;
    ui.tableMessage.textContent = state.years.length
      ? 'No periods were found for the selected range and financial year on the GST portal.'
      : 'No financial years were returned. Refresh the Return Dashboard and try again.';
    updateHint();
    renderBulk();
    return;
  }

  const loading = state.statusLoading[returnKey];
  const statuses = state.status[returnKey] || {};

  for (const period of state.periods) {
    const status = statuses[period.period] || null;
    const rowBusy = Boolean(state.bulk) ||
      ['json', 'generate', 'pdf', 'excel', 'xlsx', 'xlsx2b', 'xlsx3b']
        .some((action) => state.busy.has(actionKey(returnKey, period.period, action)));

    let label;
    let pillClass;
    let filingTitle;
    if (is2b) {
      label = availabilityLabel(status, loading);
      pillClass = availabilityPillClass(status, loading);
      filingTitle = status?.error ||
        (status?.gendt ? 'GSTR-2B generated: ' + status.gendt : '') ||
        (status?.available === true ? 'GSTR-2B data is available to download.' : label);
    } else {
      label = status?.label || (loading ? 'Checking…' : '—');
      pillClass = status?.found
        ? filingPillClass(status)
        : (loading ? 'pill loading' : 'pill muted');
      filingTitle = status?.error ||
        (status?.isFiled && status?.arn ? 'ARN: ' + status.arn : '') ||
        (status?.due ? 'Due date: ' + status.due : '') ||
        label;
    }

    const fileValue = getFileState(returnKey, period.period);
    const fileMeta = getFileMeta(returnKey, period.period);

    const tr = document.createElement('tr');

    const periodCell = document.createElement('td');
    const periodLabel = document.createElement('span');
    periodLabel.className = 'period-label';
    periodLabel.textContent = period.label;
    periodLabel.title = period.period;
    periodCell.appendChild(periodLabel);

    const filingCell = document.createElement('td');
    const filingPill = document.createElement('span');
    filingPill.className = pillClass;
    filingPill.textContent = label;
    filingPill.title = filingTitle;
    filingCell.appendChild(filingPill);

    const fileCell = document.createElement('td');
    const filePill = document.createElement('span');
    filePill.className = filePillClass(fileValue);
    filePill.textContent = filePillLabel(fileValue, fileMeta);
    filePill.title = fileMeta?.message ||
      (fileValue === 'generating'
        ? 'Generation requested. The portal usually takes 5-20 minutes.'
        : fileValue === 'expired'
          ? 'This portal file link is stale. Generate a fresh file.'
          : fileValue === 'ready'
            ? 'The file is available. Click JSON to download it.'
            : 'No generated file recorded for this period.');
    fileCell.appendChild(filePill);

    const actionsCell = document.createElement('td');
    const actions = document.createElement('div');
    actions.className = 'row-actions';
    const unavailable = is2b && status?.available === false;

    if (returnKey === 'G2B') {
      actions.appendChild(buildRowButton(
        returnKey, period.period, 'json', 'JSON', 'json',
        unavailable
          ? 'GSTR-2B is not generated for this period.'
          : 'Merge GSTR-2B chunks and download JSON',
        rowBusy || unavailable
      ));
      actions.appendChild(buildRowButton(
        returnKey, period.period, 'excel', 'XLS', 'excel',
        unavailable
          ? 'GSTR-2B is not generated for this period.'
          : 'Open the portal GSTR-2B download page and save the generated Excel file',
        rowBusy || unavailable
      ));
      actions.appendChild(buildRowButton(
        returnKey, period.period, 'xlsx2b', 'Excel', 'gen',
        'Build a detailed GSTR-2B workbook from the portal JSON',
        rowBusy || unavailable
      ));
    } else {
      if (returnKey !== 'G3B') {
        actions.appendChild(buildRowButton(
          returnKey, period.period, 'generate', 'Gen', 'gen',
          'Ask the GST portal to generate the offline file',
          rowBusy || fileValue === 'generating'
        ));
      }
      actions.appendChild(buildRowButton(
        returnKey, period.period, 'json', 'JSON', 'json',
        returnKey === 'G3B'
          ? 'Build and download GSTR-3B JSON from the portal summary'
          : 'Download the portal offline ZIP',
        rowBusy
      ));
      actions.appendChild(buildRowButton(
        returnKey, period.period, 'pdf', 'PDF', 'pdf',
        'Trigger the portal PDF download for this period',
        rowBusy || status?.notFiled
      ));
      if (returnKey === 'G1') {
        actions.appendChild(buildRowButton(
          returnKey, period.period, 'xlsx', 'XLS', 'excel',
          'Build and save this period as an Excel workbook',
          rowBusy || status?.notFiled
        ));
      }
      if (returnKey === 'G3B') {
        actions.appendChild(buildRowButton(
          returnKey, period.period, 'xlsx3b', 'Excel', 'gen',
          'Build a detailed GSTR-3B workbook from the portal JSON',
          rowBusy || status?.notFiled
        ));
      }
    }

    actionsCell.appendChild(actions);
    tr.append(periodCell, filingCell, fileCell, actionsCell);
    ui.periodRows.appendChild(tr);
  }

  updateHint(meta);
  renderBulk();
}

function updateHint(meta) {
  if (state.activeReturn === 'G9') {
    ui.hint.textContent = 'GSTR-9 system documents are generated by the GST portal for the selected financial year. GSTR-9C is locked until GSTR-9 is filed.';
    return;
  }
  if (state.activeReturn === 'G2B') {
    ui.hint.textContent = '2B data checks actual GSTR-2B availability. It needs an open GSTR-2B tab: the first 2B download opens it through the Return Dashboard, and the column refreshes after that. Download all JSON skips periods marked Not generated.';
    return;
  }
  if (state.activeReturn === 'G3B') {
    ui.hint.textContent = 'GSTR-3B JSON is assembled from the portal summary. Download all assembles every filed period; Excel builds a workbook from the same summary; PDF is generated by the portal.';
    return;
  }
  const label = meta?.label || 'return';
  ui.hint.textContent = label + ' JSON is the portal offline ZIP. Generate all queues every filed period; progress is saved, so closing the popup does not lose it.';
}

function countFileStates(returnKey) {
  const counts = { ready: 0, generating: 0, expired: 0, error: 0, none: 0 };
  for (const { period } of state.periods) {
    const value = getFileState(returnKey, period);
    if (counts[value] !== undefined) counts[value] += 1;
  }
  return counts;
}

function annualDefaultFy() {
  const current = getCurrentFy();
  const start = Number(current.slice(0, 4)) - 1;
  if (!Number.isInteger(start)) return current;
  return start + '-' + String((start + 1) % 100).padStart(2, '0');
}

function renderNav() {
  const annual = state.navMode === 'annual';
  const annualDownloading = Object.values(state.annual.files || {})
    .some((file) => file?.value === 'downloading');
  const busy = Boolean(state.bulk) || Boolean(state.annual.bulk) ||
    annualDownloading || state.refreshing;
  if (ui.navReturnsBtn) {
    ui.navReturnsBtn.classList.toggle('active', !annual);
    ui.navReturnsBtn.setAttribute('aria-pressed', String(!annual));
    ui.navReturnsBtn.disabled = busy;
  }
  if (ui.navAnnualBtn) {
    ui.navAnnualBtn.classList.toggle('active', annual);
    ui.navAnnualBtn.setAttribute('aria-pressed', String(annual));
    ui.navAnnualBtn.disabled = busy;
  }
  if (ui.monthlyTabs) ui.monthlyTabs.hidden = annual;
  if (ui.modeSwitch) ui.modeSwitch.hidden = annual;
  if (ui.fySelect) ui.fySelect.disabled = busy || state.years.length === 0;
  if (annual && ui.bulkBar) ui.bulkBar.hidden = true;
  if (ui.openPortalBtn) {
    const label = annual ? 'Open the GST Annual Return page' : 'Open the GST Return Dashboard';
    ui.openPortalBtn.title = label;
    ui.openPortalBtn.setAttribute('aria-label', label);
  }
}

async function setNavMode(mode) {
  const next = mode === 'annual' ? 'annual' : 'returns';
  if (state.refreshing || state.bulk || state.annual.bulk) return;
  if (!state.context) return;

  if (next === state.navMode) {
    if (next === 'annual' && !state.annual.status?.ok) {
      await openAnnualReturn();
    }
    return;
  }

  if (next === 'annual') {
    state.monthlyReturn = state.activeReturn === 'G9' ? state.monthlyReturn : state.activeReturn;
    state.monthlyFy = state.fy;
    state.navMode = 'annual';
    storageSet({
      gk_nav_mode: 'annual',
      gk_monthly_fy: state.monthlyFy,
      gk_monthly_return: state.monthlyReturn
    });
    state.activeReturn = 'G9';
    const fallbackFy = annualDefaultFy();
    if (state.fy === getCurrentFy() &&
        state.years.some((year) => year.year === fallbackFy)) {
      state.fy = fallbackFy;
      if (ui.fySelect) ui.fySelect.value = fallbackFy;
      storageSet({ gk_last_fy: fallbackFy });
    }
    state.annual.status = null;
    state.annual.error = '';
    state.annual.files = {};
    state.annual.loading = false;
    state.annual.loadingFy = '';
    renderNav();
    renderMode();
    renderTable();
    await loadAnnualStatus();
    if (!state.annual.status?.ok && !ui.workspace.hidden) {
      await openAnnualReturn();
    }
    return;
  }

  state.navMode = 'returns';
  storageSet({ gk_nav_mode: 'returns' });
  state.annual.loading = false;
  state.annual.loadingFy = '';
  state.activeReturn = state.monthlyReturn || 'G3B';
  if (state.monthlyFy && state.years.some((year) => year.year === state.monthlyFy)) {
    state.fy = state.monthlyFy;
  } else if (!state.years.some((year) => year.year === state.fy)) {
    state.fy = state.years[0]?.year || state.fy;
  }
  storageSet({ gk_last_fy: state.fy });
  if (ui.fySelect && state.fy) ui.fySelect.value = state.fy;
  for (const tab of ui.tabs) {
    const active = normalizeReturnKey(tab.dataset.return) === state.activeReturn;
    tab.classList.toggle('active', active);
    tab.setAttribute('aria-selected', String(active));
  }
  renderNav();
  renderMode();
  renderTable();

  const ensured = await rpc('portal:open', { target: 'return', activate: false }, 120000);
  if (!ensured.ok) {
    if (ensured.code === 'SESSION' || ensured.state === 'SESSION' ||
        ensured.code === 'ACCESS_DENIED' || ensured.state === 'ACCESS_DENIED') {
      showConnect({
        code: ensured.code === 'ACCESS_DENIED' || ensured.state === 'ACCESS_DENIED'
          ? 'ACCESS_DENIED'
          : 'SESSION',
        error: ensured.error
      });
    } else {
      toast(ensured.error || 'Could not restore the Return Dashboard.', 'error');
      log(ensured.error || 'Could not restore the Return Dashboard.', 'error');
    }
    return;
  }

  await loadPeriods(false);
}

function renderBulk() {
  if (!ui.bulkGenerateBtn) return;
  if (ui.connectConvertBtn) {
    ui.connectConvertBtn.disabled = Boolean(state.bulk) || state.refreshing;
  }
  if (ui.connectConvert2bBtn) {
    ui.connectConvert2bBtn.disabled = Boolean(state.bulk) || state.refreshing;
  }
  if (ui.connectConvert3bBtn) {
    ui.connectConvert3bBtn.disabled = Boolean(state.bulk) || state.refreshing;
  }
  renderNav();
  const returnKey = state.activeReturn;
  const annual = state.navMode === 'annual' || returnKey === 'G9';
  if (ui.bulkBar) ui.bulkBar.hidden = annual;
  if (annual) {
    renderRange();
    renderMode();
    renderAnnualPanel();
    return;
  }
  const busy = Boolean(state.bulk);
  const custom = state.periodMode === 'custom';
  const statusesReady = !state.statusLoading[returnKey] && state.status[returnKey] !== null;
  ui.bulkGenerateBtn.hidden = returnKey !== 'G1' || custom;
  ui.bulkGenerateBtn.disabled = busy || !state.periods.length || !statusesReady;
  ui.bulkDownloadBtn.hidden = custom;
  ui.bulkDownloadBtn.disabled = busy || !state.periods.length || !statusesReady;
  const excelAvailable = returnKey === 'G1' || returnKey === 'G2B' || returnKey === 'G3B';
  if (ui.bulkExcelBtn) {
    ui.bulkExcelBtn.hidden = !excelAvailable || custom;
    ui.bulkExcelBtn.disabled = busy || !state.periods.length;
    ui.bulkExcelBtn.textContent = 'Excel all';
    ui.bulkExcelBtn.title = 'Build one Excel workbook from every period currently shown';
  }
  if (ui.bulkConvertBtn) {
    ui.bulkConvertBtn.hidden = returnKey !== 'G1';
    ui.bulkConvertBtn.disabled = busy || state.refreshing;
    ui.bulkConvertBtn.textContent = 'Convert GSTR-1';
    ui.bulkConvertBtn.title = 'Convert already-downloaded GSTR-1 ZIP or JSON files';
  }
  if (ui.bulkConvert2bBtn) {
    ui.bulkConvert2bBtn.hidden = returnKey !== 'G2B';
    ui.bulkConvert2bBtn.disabled = busy || state.refreshing;
    ui.bulkConvert2bBtn.textContent = 'Convert GSTR-2B';
    ui.bulkConvert2bBtn.title = 'Convert already-downloaded GSTR-2B JSON or ZIP files';
  }
  if (ui.bulkConvert3bBtn) {
    ui.bulkConvert3bBtn.hidden = returnKey !== 'G3B';
    ui.bulkConvert3bBtn.disabled = busy || state.refreshing;
    ui.bulkConvert3bBtn.textContent = 'Convert GSTR-3B';
    ui.bulkConvert3bBtn.title = 'Convert already-downloaded GSTR-3B JSON files';
  }
  if (ui.connectConvertBtn) ui.connectConvertBtn.disabled = busy || state.refreshing;
  if (ui.connectConvert2bBtn) ui.connectConvert2bBtn.disabled = busy || state.refreshing;
  if (ui.connectConvert3bBtn) ui.connectConvert3bBtn.disabled = busy || state.refreshing;
  ui.bulkStopBtn.hidden = !busy;
  for (const tab of ui.tabs) tab.disabled = busy;
  ui.fySelect.disabled = busy || state.refreshing || state.years.length === 0;
  if (!state.refreshing) ui.refreshBtn.disabled = busy;
  ui.bulkGenerateBtn.textContent = 'Generate all';
  ui.bulkGenerateBtn.title = 'Generate every GSTR-1 period currently shown in the table';
  ui.bulkDownloadBtn.textContent = state.activeReturn === 'G2B' ? 'Download all JSON' : 'Download all';
  ui.bulkDownloadBtn.title = state.activeReturn === 'G2B'
    ? 'Download merged JSON for every available GSTR-2B period. Not generated periods are skipped; use the row XLS button for Excel.'
    : 'Download every period currently shown in the table, one at a time';
  renderRange();
  renderMode();

  if (busy) {
    ui.bulkStatus.textContent = state.bulk.text || 'Working…';
    return;
  }

  if (returnKey === 'G2B' && state.statusLoading[returnKey]) {
    ui.bulkStatus.textContent = 'Checking GSTR-2B availability…';
    return;
  }

  const counts = countFileStates(returnKey);
  if (counts.generating) {
    ui.bulkStatus.textContent = counts.generating + ' generating · ' + counts.ready + ' available';
  } else if (counts.ready) {
    const readyLabel = returnKey === 'G2B' ? 'downloaded' : 'available';
    ui.bulkStatus.textContent = counts.ready + ' of ' + state.periods.length + ' ' + readyLabel;
  } else if (counts.expired) {
    ui.bulkStatus.textContent = counts.expired + ' expired — generate again';
  } else {
    ui.bulkStatus.textContent = '';
  }
}

function setAnnualFileState(docId, value, meta = {}) {
  state.annual.files[docId] = { ...meta, value };
}

function renderAnnualPanel() {
  const annual = state.activeReturn === 'G9';
  renderNav();
  if (ui.annualPanel) ui.annualPanel.hidden = !annual;
  if (ui.periodTablePanel) ui.periodTablePanel.hidden = annual;
  if (!annual) return;

  const fy = state.fy || '';
  const status = state.annual.status;
  const gstr9 = status?.gstr9 || null;
  const busy = Boolean(state.annual.bulk);
  const downloading = ANNUAL_DOCS.some((doc) => state.annual.files[doc.id]?.value === 'downloading');

  if (ui.annualFyLabel) {
    ui.annualFyLabel.textContent = fy ? 'FY ' + fy : 'FY —';
  }

  if (ui.annualStatusPill) {
    let label = 'Not checked';
    let cls = 'muted';
    let title = 'Annual Return status has not been read yet.';
    if (state.annual.loading) {
      label = 'Checking…';
      cls = 'loading';
      title = 'Reading the GST Annual Return page for FY ' + fy + '.';
    } else if (state.annual.error) {
      label = 'Unavailable';
      cls = 'warn';
      title = state.annual.error;
    } else if (gstr9) {
      label = gstr9.filed ? 'Filed' : 'Not filed';
      cls = gstr9.filed ? 'filed' : 'warn';
      title = gstr9.due ? (gstr9.filed ? 'Filed · ' : 'Due ') + gstr9.due : label;
    }
    ui.annualStatusPill.textContent = label;
    ui.annualStatusPill.className = 'pill ' + cls;
    ui.annualStatusPill.title = title;
  }

  if (ui.annualDocs) {
    ui.annualDocs.replaceChildren();
    for (const doc of ANNUAL_DOCS) {
      const file = state.annual.files[doc.id] || null;
      const row = document.createElement('div');
      row.className = 'annual-doc';

      const info = document.createElement('div');
      info.className = 'annual-doc-info';
      const name = document.createElement('strong');
      name.textContent = doc.label;
      name.title = doc.title || doc.label;
      const format = document.createElement('span');
      format.textContent = doc.format;
      info.append(name, format);

      const pill = document.createElement('span');
      if (file?.value === 'downloading') {
        pill.className = 'pill loading';
        pill.textContent = 'Saving…';
      } else if (file?.value === 'ready') {
        pill.className = 'pill filed';
        pill.textContent = 'Saved';
      } else if (file?.value === 'pending') {
        pill.className = 'pill warn';
        pill.textContent = 'Pending';
      } else if (file?.value === 'error') {
        pill.className = 'pill error';
        pill.textContent = 'Error';
      } else {
        pill.className = 'pill muted';
        pill.textContent = gstr9 ? 'Ready' : '—';
      }
      pill.title = file?.filename || file?.message || doc.title || doc.label;

      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'btn tiny';
      button.textContent = file?.value === 'downloading'
        ? 'Saving…'
        : file?.value === 'ready'
          ? 'Again'
          : file?.value === 'error' || file?.value === 'pending'
            ? 'Retry'
            : 'Download';
      button.title = file?.message || ('Download ' + doc.label + ' for FY ' + fy);
      button.disabled = Boolean(state.annual.loading) || !gstr9 ||
        busy || file?.value === 'downloading';
      button.addEventListener('click', () => downloadAnnualDoc(doc.id));

      row.append(info, pill, button);
      ui.annualDocs.appendChild(row);
    }
  }

  if (ui.annualDownloadAllBtn) {
    ui.annualDownloadAllBtn.textContent = state.annual.bulk?.text || 'Download all system documents';
    ui.annualDownloadAllBtn.disabled = Boolean(state.annual.loading) || !gstr9 ||
      busy || downloading;
  }
  if (ui.annualOpenBtn) {
    ui.annualOpenBtn.textContent = state.annual.opening ? 'Opening…' : 'Open Annual Return';
    ui.annualOpenBtn.disabled = Boolean(state.annual.opening);
  }

  if (ui.annualNote) {
    const pendingCount = ANNUAL_DOCS.filter((doc) =>
      state.annual.files[doc.id]?.value === 'pending').length;
    let note = '';
    if (state.annual.error) {
      note = state.annual.error + ' Use Open Annual Return to load the portal page, then retry.';
    } else if (state.annual.loading) {
      note = 'Reading the GST Annual Return page…';
    } else if (state.annual.bulk) {
      note = state.annual.bulk.text || 'Downloading system documents…';
    } else if (pendingCount) {
      note = pendingCount + ' portal document' + (pendingCount === 1 ? ' is' : 's are') +
        ' still being generated. The portal can take up to 20 minutes; retry after it completes.';
    } else if (gstr9) {
      note = gstr9.filed
        ? 'GSTR-9 is filed for this FY. All five system-generated documents remain available.'
        : 'GSTR-9 offers five system documents before filing: three PDFs and the Table 8A/Table 12 ZIPs. GSTR-9C stays locked until GSTR-9 is filed.';
    } else {
      note = 'Open the GST Annual Return page to read the GSTR-9 status and enable downloads.';
    }
    ui.annualNote.textContent = note;
  }
}

async function loadAnnualStatus() {
  if (!state.context || state.activeReturn !== 'G9') return;
  const fy = state.fy;
  if (!fy) return;

  state.annual.loading = true;
  state.annual.loadingFy = fy;
  state.annual.status = null;
  state.annual.error = '';
  renderTable();

  const gstin = String(state.context?.profile?.gstin || '');
  const response = await rpc('annual:status', { fy, gstin }, 180000);

  if (state.activeReturn !== 'G9' || state.fy !== fy ||
      state.annual.loadingFy !== fy) {
    return;
  }

  state.annual.loading = false;
  if (response.ok) {
    state.annual.status = response;
    state.annual.error = '';
    const filed = Boolean(response.gstr9?.filed);
    log('GSTR-9 for FY ' + fy + ': ' + (filed ? 'filed' : 'not filed') + '.', 'info');
  } else {
    state.annual.status = null;
    state.annual.error = response.error || 'Could not read the GST Annual Return page.';
    if (response.code === 'LOGIN' || response.code === 'SESSION' || response.state === 'SESSION') {
      showConnect({ code: 'SESSION', error: response.error });
    } else if (response.code === 'ACCESS_DENIED' || response.state === 'ACCESS_DENIED') {
      showConnect({ code: 'ACCESS_DENIED', error: response.error });
    } else {
      log(state.annual.error, 'warn');
    }
  }
  renderTable();
}

async function downloadAnnualDoc(docId) {
  if (state.activeReturn !== 'G9' || !state.annual.status?.ok) return false;
  const doc = ANNUAL_DOCS.find((item) => item.id === docId);
  if (!doc) return false;
  if (state.annual.files[docId]?.value === 'downloading') return false;

  const fy = state.fy;
  setAnnualFileState(docId, 'downloading', { message: 'Downloading…' });
  renderAnnualPanel();

  const gstin = String(state.context?.profile?.gstin || '');
  const response = await rpc('annual:download', { fy, docId, gstin }, 300000);

  if (state.activeReturn !== 'G9' || state.fy !== fy) return false;

  if (response.ok) {
    setAnnualFileState(docId, 'ready', {
      filename: response.filename || '',
      message: response.message || 'Saved',
      checkedAt: Date.now()
    });
    const message = response.message || ('Saved ' + doc.label + '.');
    toast(message, response.partial ? 'warn' : 'success');
    log(message, response.partial ? 'warn' : 'success');
    renderAnnualPanel();
    return true;
  }

  if (response.code === 'GENERATING') {
    const message = response.error ||
      'The portal is still generating this document. Retry after it completes.';
    setAnnualFileState(docId, 'pending', {
      message,
      checkedAt: Date.now()
    });
    toast(message, 'info');
    log(message, 'warn');
    renderAnnualPanel();
    return false;
  }

  setAnnualFileState(docId, 'error', {
    message: response.error || 'The document could not be downloaded.',
    checkedAt: Date.now()
  });
  if (!handleConnectionResponse(response)) {
    const message = response.error || ('Could not download ' + doc.label + '.');
    toast(message, 'error');
    log(message, 'error');
  }
  renderAnnualPanel();
  return false;
}

async function downloadAllAnnual() {
  if (state.activeReturn !== 'G9' || !state.annual.status?.ok ||
      state.annual.loading || state.annual.bulk) {
    return;
  }

  const pending = ANNUAL_DOCS.filter((doc) =>
    state.annual.files[doc.id]?.value !== 'ready');
  if (!pending.length) {
    toast('All GSTR-9 system documents are already saved.', 'info');
    return;
  }

  const fy = state.fy;
  state.annual.bulk = {
    done: 0,
    total: pending.length,
    text: 'Starting downloads…'
  };
  renderAnnualPanel();

  let saved = 0;
  for (const [index, doc] of pending.entries()) {
    if (state.activeReturn !== 'G9' || state.fy !== fy || ui.workspace.hidden) break;
    state.annual.bulk.text = 'Downloading ' + (index + 1) + ' of ' + pending.length + '…';
    renderAnnualPanel();
    if (await downloadAnnualDoc(doc.id)) saved += 1;
    state.annual.bulk.done = saved;
  }

  state.annual.bulk = null;
  renderAnnualPanel();
  const waiting = ANNUAL_DOCS.filter((doc) =>
    state.annual.files[doc.id]?.value === 'pending').length;
  const message = saved === pending.length
    ? 'Saved all ' + saved + ' GSTR-9 document(s).'
    : waiting
      ? 'Saved ' + saved + ' of ' + pending.length + '; ' + waiting +
        ' still generating at the portal. Retry after it completes.'
      : 'Saved ' + saved + ' of ' + pending.length +
        ' GSTR-9 document(s). Check the errors and retry.';
  toast(message, saved === pending.length ? 'success' : 'warn');
  log(message, saved === pending.length ? 'success' : 'warn');
}

async function openAnnualReturn() {
  if (state.annual.opening) return;
  state.annual.opening = true;
  renderAnnualPanel();
  const response = await rpc('annual:open', {}, 120000);
  state.annual.opening = false;
  if (!response.ok) {
    if (!handleConnectionResponse(response)) {
      toast(response.error || 'Could not open the GST Annual Return page.', 'error');
      log(response.error || 'Could not open the GST Annual Return page.', 'error');
    }
    renderAnnualPanel();
    return;
  }
  toast('GST Annual Return page opened.', 'success');
  await loadAnnualStatus();
}

const RANGE_MONTHS = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'
];

const ANNUAL_DOCS = [
  {
    id: 'system-summary',
    label: 'System computed GSTR-9 summary',
    format: 'PDF',
    title: 'System-computed GSTR-9 summary generated by the GST portal'
  },
  {
    id: 'gstr1-summary',
    label: 'GSTR-1/1A/IFF annual summary',
    format: 'PDF',
    title: 'Consolidated GSTR-1/1A/IFF summary for the financial year'
  },
  {
    id: 'gstr3b-summary',
    label: 'GSTR-3B annual summary',
    format: 'PDF',
    title: 'Consolidated GSTR-3B summary for the financial year'
  },
  {
    id: 'table8a',
    label: 'Table 8A document details',
    format: 'ZIP',
    title: 'Portal-generated Table 8A document details for the financial year'
  },
  {
    id: 'table12',
    label: 'Table 12 GSTR-1/1A HSN details',
    format: 'ZIP',
    title: 'Portal-generated Table 12 HSN details for the financial year'
  }
];

function setupRangeControls() {
  for (const select of [ui.rangeFromMonth, ui.rangeToMonth]) {
    if (!select) continue;
    select.replaceChildren(...RANGE_MONTHS.map((name, index) => {
      const option = document.createElement('option');
      option.value = String(index + 1);
      option.textContent = name;
      return option;
    }));
  }
}

function setRangePeriods(from, to) {
  const pairs = [
    [from, ui.rangeFromMonth, ui.rangeFromYear],
    [to, ui.rangeToMonth, ui.rangeToYear]
  ];
  for (const [value, monthElement, yearElement] of pairs) {
    const text = String(value || '');
    if (!/^\d{6}$/.test(text)) continue;
    monthElement.value = String(Number(text.slice(0, 2)));
    yearElement.value = text.slice(2);
  }
}

function readRangeItems() {
  return buildPeriodRange({
    fromMonth: Number(ui.rangeFromMonth.value),
    fromYear: Number(ui.rangeFromYear.value),
    toMonth: Number(ui.rangeToMonth.value),
    toYear: Number(ui.rangeToYear.value)
  });
}

function updateRangeSummary() {
  if (!ui.rangeSummary) return;
  const range = readRangeItems();
  if (range.error) {
    ui.rangeSummary.textContent = range.error;
    ui.rangeSummary.title = range.error;
    return;
  }
  const first = range.items[0];
  const last = range.items[range.items.length - 1];
  const years = [...new Set(range.items.map((item) => item.fy))];
  const cross = years.length > 1 ? ' · ' + years.join(' / ') : '';
  const summary = first.label + ' – ' + last.label + ' · ' +
    range.items.length + ' period' + (range.items.length === 1 ? '' : 's') +
    cross;
  ui.rangeSummary.textContent = summary;
  ui.rangeSummary.title = summary;
}

async function ensureRangeDefaults(months = []) {
  if (state.rangeLoaded) return;
  const savedFrom = await storageGet('gk_range_from');
  const savedTo = await storageGet('gk_range_to');
  if (/^\d{6}$/.test(String(savedFrom || '')) && /^\d{6}$/.test(String(savedTo || ''))) {
    setRangePeriods(savedFrom, savedTo);
  } else {
    const list = Array.isArray(months) && months.length ? months : state.allPeriods;
    const first = list[0]?.period;
    const last = list[list.length - 1]?.period;
    if (first && last) setRangePeriods(first, last);
  }
  state.rangeLoaded = true;
  updateRangeSummary();
  renderRange();
}

function saveRangeSettings() {
  if (!state.rangeLoaded) return;
  const from = String(ui.rangeFromMonth.value).padStart(2, '0') +
    String(ui.rangeFromYear.value || '').trim();
  const to = String(ui.rangeToMonth.value).padStart(2, '0') +
    String(ui.rangeToYear.value || '').trim();
  if (/^\d{6}$/.test(from) && /^\d{6}$/.test(to)) {
    storageSet({ gk_range_from: from, gk_range_to: to });
  }
}

async function onRangeChanged() {
  if (state.bulk) return;
  if (state.navMode === 'annual' || state.activeReturn === 'G9') return;
  if (state.periodMode !== 'custom') return;
  updateRangeSummary();
  if (!state.rangeLoaded) return;
  saveRangeSettings();

  const range = readRangeItems();
  if (range.error) {
    state.periods = state.allPeriods.map((item) => ({
      period: item.period,
      label: item.label
    }));
    state.viewToken += 1;
    renderTable();
    return;
  }

  state.periods = range.items;
  state.viewToken += 1;
  const token = state.viewToken;
  state.statusLoading[state.activeReturn] = true;
  renderTable();

  await Promise.all([
    loadStoredFileStates(),
    state.periods.length ? loadStatuses(state.activeReturn, token) : Promise.resolve()
  ]);
  updateRangeSummary();
}

function renderRange() {
  const busy = Boolean(state.bulk);
  const connected = Boolean(state.context);
  const range = readRangeItems();
  const invalid = Boolean(range.error);
  if (ui.rangeGenerateBtn) {
    ui.rangeGenerateBtn.hidden = state.activeReturn !== 'G1';
    ui.rangeGenerateBtn.disabled = busy || !connected || !state.rangeLoaded || invalid;
  }
  if (ui.rangeDownloadBtn) {
    const availabilityLoading = state.activeReturn === 'G2B' &&
      Boolean(state.statusLoading.G2B);
    ui.rangeDownloadBtn.disabled = busy || !connected || !state.rangeLoaded ||
      invalid || availabilityLoading;
    ui.rangeDownloadBtn.textContent = state.activeReturn === 'G2B'
      ? 'Download range JSON'
      : 'Download range';
    ui.rangeDownloadBtn.title = state.activeReturn === 'G2B'
      ? 'Download merged JSON for the available GSTR-2B periods in this range'
      : 'Download every period in the range (JSON or offline ZIP)';
  }
  if (ui.rangeExcelBtn) {
    ui.rangeExcelBtn.hidden = !['G1', 'G2B', 'G3B'].includes(state.activeReturn);
    ui.rangeExcelBtn.disabled = busy || !connected || !state.rangeLoaded ||
      invalid || !state.periods.length;
    ui.rangeExcelBtn.title = 'Build one Excel workbook from every period in this range';
  }
  if (ui.rangeApplyBtn) {
    ui.rangeApplyBtn.disabled = busy || !connected || !state.rangeLoaded;
  }
}

function renderMode() {
  const annual = state.navMode === 'annual';
  const custom = state.periodMode === 'custom' && !annual;
  const busy = Boolean(state.bulk) || state.refreshing;
  const range = custom && state.rangeLoaded ? readRangeItems() : null;
  const rangeInvalid = Boolean(range && range.error);
  if (ui.modeSwitch) ui.modeSwitch.hidden = annual;
  if (ui.fyField) ui.fyField.hidden = annual ? false : (custom && !rangeInvalid);
  if (ui.customRangePanel) ui.customRangePanel.hidden = !custom;
  if (ui.modeFyBtn) {
    ui.modeFyBtn.classList.toggle('active', !custom);
    ui.modeFyBtn.setAttribute('aria-pressed', String(!custom));
    ui.modeFyBtn.disabled = busy;
  }
  if (ui.modeCustomBtn) {
    ui.modeCustomBtn.classList.toggle('active', custom);
    ui.modeCustomBtn.setAttribute('aria-pressed', String(custom));
    ui.modeCustomBtn.disabled = busy;
  }
}

async function setPeriodMode(mode) {
  if (state.navMode === 'annual' || state.activeReturn === 'G9') return;
  if (state.bulk || state.refreshing || !state.context) return;
  const next = mode === 'custom' ? 'custom' : 'fy';
  if (next === state.periodMode) return;

  state.periodMode = next;
  storageSet({ gk_period_mode: next });
  renderMode();

  if (next === 'custom') {
    await onRangeChanged();
    return;
  }

  state.periods = state.allPeriods.map((item) => ({
    period: item.period,
    label: item.label
  }));
  state.viewToken += 1;
  const token = state.viewToken;
  state.statusLoading[state.activeReturn] = true;
  renderTable();

  await Promise.all([
    loadStoredFileStates(),
    state.periods.length ? loadStatuses(state.activeReturn, token) : Promise.resolve()
  ]);
  updateRangeSummary();
}

async function loadPeriods(force = false) {
  const year = state.years.find((item) => item.year === state.fy) || state.years[0];
  if (!year) {
    state.allPeriods = [];
    state.periods = [];
    updateRangeSummary();
    renderTable();
    return;
  }

  state.fy = year.year;
  ui.fySelect.value = state.fy;

  if (state.loadedFy !== state.fy || force) {
    state.loadedFy = state.fy;
    state.status = { G3B: null, G1: null, G2B: null };
    state.statusLoading = { G3B: false, G1: false, G2B: false };
  }

  state.allPeriods = Array.isArray(year.months) ? year.months : [];
  const range = state.periodMode === 'custom' && state.rangeLoaded
    ? readRangeItems()
    : null;
  if (range && !range.error) {
    state.periods = range.items;
  } else {
    state.periods = state.allPeriods.map((item) => ({
      period: item.period,
      label: item.label
    }));
  }
  updateRangeSummary();
  state.viewToken += 1;
  const token = state.viewToken;
  state.statusLoading[state.activeReturn] = true;
  renderTable();

  const storedPromise = loadStoredFileStates();
  if (!state.periods.length) {
    await storedPromise;
    return;
  }
  await Promise.all([storedPromise, loadStatuses(state.activeReturn, token)]);
  ensureFilePolling();
  setTimeout(pollGenerating, 800);
}

async function loadStatuses(returnKey, token) {
  if (token !== state.viewToken) return;
  state.statusLoading[returnKey] = true;
  renderTable();

  const periods = state.periods.map((period) => period.period);
  const gstin = String(state.context?.profile?.gstin || '');
  if (returnKey === 'G2B') {
    log('Checking GSTR-2B availability for ' + periods.length + ' period(s)…', 'info');
  }
  const response = returnKey === 'G2B'
    ? await rpc('status:2b', { periods, gstin }, 180000)
    : await rpc('status:get', { returnKey, periods });

  if (token !== state.viewToken) return;
  state.statusLoading[returnKey] = false;

  if (response.ok) {
    state.status[returnKey] = response.statuses || {};
    renderTable();
    return;
  }

  if (response.code === 'SESSION' || response.state === 'SESSION') {
    log(response.error || 'GST session expired.', 'error');
    showConnect({ code: 'SESSION', error: response.error });
    return;
  }

  if (response.code === 'ACCESS_DENIED' || response.state === 'ACCESS_DENIED') {
    log(response.error || 'GST portal access denied.', 'error');
    showConnect({ code: 'ACCESS_DENIED', error: response.error });
    return;
  }

  if (response.code === 'NO_TAB') {
    log(response.error || 'The GST Return Dashboard tab is not open.', 'error');
    showConnect({ code: 'NO_TAB', error: response.error });
    return;
  }

  const message = response.error ||
    (returnKey === 'G2B' ? 'Could not check GSTR-2B availability.' : 'Could not read filing statuses.');
  log(message, 'error');
  toast(message, 'error');
  renderTable();
}

function schedule2bStatusRefresh() {
  if (state.activeReturn !== 'G2B' || !state.context || ui.workspace.hidden) return;
  const token = state.viewToken;
  setTimeout(() => {
    if (state.activeReturn !== 'G2B' || state.viewToken !== token) return;
    if (!state.context || ui.workspace.hidden) return;
    if (state.statusLoading.G2B) return;
    loadStatuses('G2B', token);
  }, 1000);
}

async function loadStoredFileStates() {
  if (!state.context) return;
  const gstin = String(state.context?.profile?.gstin || '').trim().toUpperCase();
  const years = [...new Set(state.periods.map((item) =>
    fyFromPeriod(item.period) || state.fy))];
  if (!years.length) years.push(state.fy);

  const responses = await Promise.all(years.map((fy) => rpc('files:list', { gstin, fy })));
  if (String(state.context?.profile?.gstin || '').trim().toUpperCase() !== gstin) return;

  const keys = new Set(state.periods.map((item) => fileStateKey(item.period)));
  for (const returnKey of ['G3B', 'G1', 'G2B']) {
    for (const key of Object.keys(state.fileState[returnKey] || {})) {
      if (keys.has(key)) {
        delete state.fileState[returnKey][key];
        delete state.fileMeta[returnKey][key];
      }
    }
    for (const response of responses) {
      if (!response || !response.ok) continue;
      const records = response.records?.[returnKey] || {};
      for (const [period, record] of Object.entries(records)) {
        const key = fileStateKey(period);
        if (!keys.has(key)) continue;
        state.fileState[returnKey][key] = record.value || '';
        state.fileMeta[returnKey][key] = record;
      }
    }
  }
  renderTable();
}

function ensureFilePolling() {
  if (ui.workspace.hidden) return;
  if (state.pollTimer) return;
  state.pollTimer = setInterval(() => {
    pollGenerating();
  }, 60000);
  setTimeout(() => {
    pollGenerating();
  }, 1200);
}

function stopFilePolling() {
  if (state.pollTimer) clearInterval(state.pollTimer);
  state.pollTimer = null;
}

async function pollGenerating() {
  if (state.polling || !state.periods.length || !state.context) return;
  if (ui.workspace.hidden) return;
  if (state.bulk) return;

  const groups = new Map();
  for (const item of state.periods) {
    if (getFileState('G1', item.period) !== 'generating') continue;
    const fy = fyFromPeriod(item.period) || state.fy;
    if (!groups.has(fy)) groups.set(fy, []);
    groups.get(fy).push(item.period);
  }
  if (!groups.size) {
    stopFilePolling();
    return;
  }

  state.polling = true;
  try {
    const gstin = String(state.context?.profile?.gstin || '').trim().toUpperCase();
    let becameReady = 0;

    for (const [fy, periods] of groups) {
      if (String(state.context?.profile?.gstin || '').trim().toUpperCase() !== gstin) {
        return;
      }
      const response = await rpc('files:probe', {
        returnKey: 'G1',
        periods,
        fy,
        gstin
      }, 120000);

      if (!response.ok) {
        if (handleConnectionResponse(response)) {
          stopFilePolling();
          return;
        }
        continue;
      }

      for (const [period, result] of Object.entries(response.results || {})) {
        if (!result?.record) continue;
        const previous = getFileState('G1', period);
        const value = result.record.value || '';
        if (!value) continue;
        if (value === 'ready' && previous !== 'ready') becameReady += 1;
        setFileState('G1', period, value, result.record);
      }
    }

    if (becameReady) {
      const message = becameReady === 1
        ? 'A GSTR-1 file is ready to download.'
        : becameReady + ' GSTR-1 files are ready to download.';
      toast(message, 'success');
      log(message, 'success');
    }
    if (!state.periods.some(({ period }) => getFileState('G1', period) === 'generating')) {
      stopFilePolling();
    }
  } finally {
    state.polling = false;
  }
}

function applyFileProgress(message) {
  if (!message) return;
  const job = state.bulk;
  const isCurrentJob = Boolean(job && job.kind === 'generate' && message.jobId === job.jobId);
  const currentGstin = String(state.context?.profile?.gstin || '').trim().toUpperCase();
  const sameGstin = !message.gstin ||
    String(message.gstin).trim().toUpperCase() === currentGstin;

  if (isCurrentJob) {
    job.done = Number(message.index || job.done || 0);
    job.text = 'Generating ' + job.done + ' of ' + job.total + '…';
  }

  if (sameGstin && message.record && message.period && message.returnKey) {
    setFileState(message.returnKey, message.period, message.record.value || 'generating', message.record);
  } else if (isCurrentJob) {
    renderBulk();
  }
}


function handleConnectionResponse(response) {
  if (!response) return false;
  if (response.code === 'LOGIN' || response.code === 'SESSION' || response.state === 'SESSION') {
    log(response.error || 'GST session expired.', 'error');
    showConnect({ code: 'SESSION', error: response.error });
    return true;
  }
  if (response.code === 'ACCESS_DENIED' || response.state === 'ACCESS_DENIED') {
    log(response.error || 'GST portal access denied.', 'error');
    showConnect({ code: 'ACCESS_DENIED', error: response.error });
    return true;
  }
  if (response.code === 'NO_TAB') {
    log(response.error || 'The GST Return Dashboard tab is not open.', 'error');
    showConnect({ code: 'NO_TAB', error: response.error });
    return true;
  }
  if (response.code === 'HANDOFF_FAILED' || response.code === 'TIMEOUT' || response.code === 'TAB_CLOSED') {
    log(response.error || 'The GST portal handoff did not complete.', 'error');
    showConnect({ code: response.code, error: response.error });
    return true;
  }
  return false;
}

async function downloadJson(returnKey, period) {
  const fy = fyFromPeriod(period) || state.fy;
  const response = await rpc('json:get', {
    returnKey,
    period,
    fy,
    gstin: state.context?.profile?.gstin || ''
  }, 300000);

  if (response.ok) {
    setFileState(returnKey, period, 'ready', response.record || {
      checkedAt: Date.now(),
      downloadedAt: Date.now(),
      message: response.message || 'Downloaded'
    });
    const message = response.message || 'Download started.';
    toast(message, 'success');
    log(message, 'success');
    return;
  }

  if (response.state === 'GENERATING') {
    setFileState(returnKey, period, 'generating', response.record || {
      startedAt: Date.now(),
      checkedAt: Date.now(),
      message: response.message || 'Generating on portal'
    });
    ensureFilePolling();
    toast(response.message || 'The portal is generating this file.', 'info');
    log(response.message || 'Generating on portal.', 'warn');
    return;
  }

  if (response.state === 'NOT_GENERATED') {
    setFileState(returnKey, period, 'none', response.record || {
      checkedAt: Date.now(),
      message: response.message || ''
    });
    const message = response.message || response.error || 'No file is available yet.';
    toast(message, 'warn');
    log(message, 'warn');
    return;
  }

  if (response.code === 'EXPIRED' || response.state === 'EXPIRED') {
    setFileState(returnKey, period, 'expired', response.record || {
      checkedAt: Date.now(),
      message: response.error || 'The portal file link expired.'
    });
    const message = response.error || 'The portal file link expired. Generate a fresh file.';
    toast(message, 'warn');
    log(message, 'warn');
    return;
  }

  if (response.record) {
    setFileState(returnKey, period, response.record.value || 'error', response.record);
  }
  if (handleConnectionResponse(response)) return;

  setFileState(returnKey, period, 'error', response.record || {
    checkedAt: Date.now(),
    message: response.error || 'The JSON download failed.'
  });
  const message = response.error || 'The JSON download failed.';
  toast(message, 'error');
  log(message, 'error');
}

async function download2bJson(period) {
  const fy = fyFromPeriod(period) || state.fy;
  const response = await rpc('json:2b', {
    period,
    fy,
    gstin: state.context?.profile?.gstin || ''
  }, 300000);

  if (response.ok) {
    setFileState('G2B', period, 'ready', response.record || {
      checkedAt: Date.now(),
      downloadedAt: Date.now(),
      message: response.message || 'Downloaded'
    });
    const message = response.message || 'GSTR-2B JSON download started.';
    toast(message, 'success');
    log(message, 'success');
    schedule2bStatusRefresh();
    return;
  }

  if (response.record) {
    setFileState('G2B', period, response.record.value || 'error', response.record);
  }
  if (handleConnectionResponse(response)) return;

  setFileState('G2B', period, 'error', response.record || {
    checkedAt: Date.now(),
    message: response.error || 'GSTR-2B JSON is not available.'
  });
  const message = response.error || 'GSTR-2B JSON is not available.';
  toast(message, 'error');
  log(message, 'error');
}

async function requestGeneration(returnKey, period) {
  if (getFileState(returnKey, period) === 'generating') {
    toast('The GST portal is already generating this file.', 'info');
    return;
  }
  const fy = fyFromPeriod(period) || state.fy;
  const response = await rpc('json:generate', {
    returnKey,
    period,
    fy,
    gstin: state.context?.profile?.gstin || ''
  }, 120000);

  if (response.ok) {
    const fileState = response.state === 'AVAILABLE' ? 'ready' : 'generating';
    setFileState(returnKey, period, fileState, response.record || {
      value: fileState,
      startedAt: fileState === 'generating' ? Date.now() : 0,
      checkedAt: Date.now(),
      message: response.message || 'Generation requested.'
    });
    if (fileState === 'generating') ensureFilePolling();
    const message = response.message || 'Generation requested.';
    toast(message, 'success');
    log(message, 'success');
    return;
  }

  if (response.state === 'NOT_GENERATED') {
    setFileState(returnKey, period, 'none', response.record || {
      value: 'none',
      checkedAt: Date.now(),
      message: response.error || 'No generation was started.'
    });
    const message = response.error || response.message || 'The portal did not start a generation for this period.';
    toast(message, 'warn');
    log(message, 'warn');
    return;
  }

  if (response.record) {
    setFileState(returnKey, period, response.record.value || 'error', response.record);
  }
  if (handleConnectionResponse(response)) return;

  setFileState(returnKey, period, 'error', response.record || {
    checkedAt: Date.now(),
    message: response.error || 'Could not request generation.'
  });
  const message = response.error || 'Could not request generation.';
  toast(message, 'error');
  log(message, 'error');
}

async function downloadPdf(returnKey, period) {
  const fy = fyFromPeriod(period) || state.fy;
  const response = await rpc('pdf:get', {
    returnKey,
    period,
    fy,
    gstin: state.context?.profile?.gstin || ''
  }, 300000);
  if (response.ok) {
    const message = response.message || 'The portal PDF download was triggered.';
    toast(message, 'success');
    log(message, 'success');
    return;
  }
  if (handleConnectionResponse(response)) return;

  if (response.needsManual) {
    const message = response.error || 'Open the portal page and download the PDF manually.';
    toast(message, 'warn');
    log(message, 'warn');
    return;
  }

  const message = response.error || 'The PDF download failed.';
  toast(message, 'error');
  log(message, 'error');
}

async function download2bExcel(period) {
  const fy = fyFromPeriod(period) || state.fy;
  const response = await rpc('excel:2b', {
    period,
    fy,
    gstin: state.context?.profile?.gstin || ''
  }, 300000);
  if (response.ok) {
    const message = response.message || 'The GSTR-2B Excel download was triggered.';
    toast(message, 'success');
    log(message, 'success');
    schedule2bStatusRefresh();
    return;
  }
  if (handleConnectionResponse(response)) return;

  if (response.needsManual) {
    const message = response.error || 'Open GSTR-2B and use the portal Excel option.';
    toast(message, 'warn');
    log(message, 'warn');
    return;
  }

  const message = response.error || 'The GSTR-2B Excel download failed.';
  toast(message, 'error');
  log(message, 'error');
}

function applyXlsxProgress(message) {
  if (!state.bulk || !['xlsx', 'xlsx2b', 'xlsx3b'].includes(state.bulk.kind) || !message) return;
  if (message.jobId && state.bulk.jobId !== message.jobId) return;
  if (message.phase === 'fetch' && message.index) {
    state.bulk.done = Number(message.index) || state.bulk.done;
    state.bulk.text = 'Building Excel ' + state.bulk.done + ' of ' + state.bulk.total + '…';
  } else if (message.phase === 'build') {
    state.bulk.text = 'Building workbook…';
  }
  renderBulk();
}

async function runXlsxExport(items, label) {
  if (state.bulk) return false;
  if (!items.length) {
    toast('No GSTR-1 periods are available for the Excel export.', 'info');
    return false;
  }
  if (!state.context) {
    showConnect({ code: 'NO_TAB' });
    return false;
  }

  const gstin = String(state.context?.profile?.gstin || '').trim().toUpperCase();
  const jobId = 'xlsx-' + Date.now();
  state.bulk = {
    kind: 'xlsx',
    jobId,
    total: items.length,
    done: 0,
    cancelled: false,
    text: 'Starting ' + label + '…'
  };
  renderTable();
  renderBulk();
  log(label + ' started for ' + items.length + ' GSTR-1 period(s).', 'info');

  let response;
  try {
    response = await rpc('xlsx:gstr1All', {
      periods: items.map((item) => item.period),
      fy: items[0]?.fy || state.fy,
      gstin,
      jobId
    }, 1800000);
  } catch (error) {
    response = { ok: false, error: String(error && error.message || error) };
  }

  const job = state.bulk;
  state.bulk = null;
  try {
    if (!response.ok) {
      if (response.code === 'BUSY') {
        toast(response.error || 'A GSTR-1 Excel export is already running.', 'warn');
      } else if (handleConnectionResponse(response)) {
        // The connect panel is already visible.
      } else if (response.code === 'CANCELLED' || response.cancelled) {
        toast(response.error || 'Excel export stopped.', 'info');
        log(response.error || 'Excel export stopped.', 'info');
      } else {
        const message = response.error || 'The GSTR-1 Excel export failed.';
        toast(message, 'error');
        log(message, 'error');
      }
      if (Array.isArray(response.failures)) {
        for (const failure of response.failures.slice(0, 6)) {
          log((failure.label || failure.period || 'Period') + ': ' + (failure.error || 'failed'), 'warn');
        }
      }
      return false;
    }

    const message = response.message ||
      ('Saved ' + (response.filename || 'the GSTR-1 Excel workbook') + '.');
    const level = response.cancelled || response.failures?.length ? 'warn' : 'success';
    toast(message, level);
    log(message, level);
    return true;
  } finally {
    if (job && state.bulk === job) state.bulk = null;
    renderTable();
    renderBulk();
  }
}

async function runXlsx2bExport(items, label) {
  if (state.bulk) return false;
  if (!items.length) {
    toast('No GSTR-2B periods are available for the Excel export.', 'info');
    return false;
  }
  if (!state.context) {
    showConnect({ code: 'NO_TAB' });
    return false;
  }

  const gstin = String(state.context?.profile?.gstin || '').trim().toUpperCase();
  const jobId = 'xlsx2b-' + Date.now();
  state.bulk = {
    kind: 'xlsx2b',
    jobId,
    total: items.length,
    done: 0,
    cancelled: false,
    text: 'Starting ' + label + '…'
  };
  renderTable();
  renderBulk();
  log(label + ' started for ' + items.length + ' GSTR-2B period(s).', 'info');

  let response;
  try {
    response = await rpc('xlsx:gstr2bAll', {
      periods: items.map((item) => item.period),
      fy: items[0]?.fy || state.fy,
      gstin,
      jobId
    }, 1800000);
  } catch (error) {
    response = { ok: false, error: String(error && error.message || error) };
  }

  const job = state.bulk;
  state.bulk = null;
  try {
    if (!response.ok) {
      if (response.code === 'BUSY') {
        toast(response.error || 'A GSTR-2B Excel export is already running.', 'warn');
      } else if (handleConnectionResponse(response)) {
        // The connect panel is already visible.
      } else if (response.code === 'CANCELLED' || response.cancelled) {
        toast(response.error || 'GSTR-2B Excel export stopped.', 'info');
        log(response.error || 'GSTR-2B Excel export stopped.', 'info');
      } else {
        const message = response.error || 'The GSTR-2B Excel export failed.';
        toast(message, 'error');
        log(message, 'error');
      }
      if (Array.isArray(response.failures)) {
        for (const failure of response.failures.slice(0, 6)) {
          log((failure.label || failure.period || 'Period') + ': ' + (failure.error || 'failed'), 'warn');
        }
      }
      return false;
    }

    const message = response.message ||
      ('Saved ' + (response.filename || 'the GSTR-2B Excel workbook') + '.');
    const level = response.cancelled || response.failures?.length ? 'warn' : 'success';
    toast(message, level);
    log(message, level);
    return true;
  } finally {
    if (job && state.bulk === job) state.bulk = null;
    renderTable();
    renderBulk();
  }
}

async function runXlsx3bExport(items, label) {
  if (state.bulk) return false;
  if (!items.length) {
    toast('No GSTR-3B periods are available for the Excel export.', 'info');
    return false;
  }
  if (!state.context) {
    showConnect({ code: 'NO_TAB' });
    return false;
  }

  const gstin = String(state.context?.profile?.gstin || '').trim().toUpperCase();
  const jobId = 'xlsx3b-' + Date.now();
  state.bulk = {
    kind: 'xlsx3b',
    jobId,
    total: items.length,
    done: 0,
    cancelled: false,
    text: 'Starting ' + label + '…'
  };
  renderTable();
  renderBulk();
  log(label + ' started for ' + items.length + ' GSTR-3B period(s).', 'info');

  let response;
  try {
    response = await rpc('xlsx:gstr3bAll', {
      periods: items.map((item) => item.period),
      fy: items[0]?.fy || state.fy,
      gstin,
      jobId
    }, 1800000);
  } catch (error) {
    response = { ok: false, error: String(error && error.message || error) };
  }

  const job = state.bulk;
  state.bulk = null;
  try {
    if (!response.ok) {
      if (response.code === 'BUSY') {
        toast(response.error || 'A GSTR-3B Excel export is already running.', 'warn');
      } else if (handleConnectionResponse(response)) {
        // The connect panel is already visible.
      } else if (response.code === 'CANCELLED' || response.cancelled) {
        toast(response.error || 'GSTR-3B Excel export stopped.', 'info');
        log(response.error || 'GSTR-3B Excel export stopped.', 'info');
      } else {
        const message = response.error || 'The GSTR-3B Excel export failed.';
        toast(message, 'error');
        log(message, 'error');
      }
      if (Array.isArray(response.failures)) {
        for (const failure of response.failures.slice(0, 6)) {
          log((failure.label || failure.period || 'Period') + ': ' + (failure.error || 'failed'), 'warn');
        }
      }
      return false;
    }

    const message = response.message ||
      ('Saved ' + (response.filename || 'the GSTR-3B Excel workbook') + '.');
    const level = response.cancelled || response.failures?.length ? 'warn' : 'success';
    toast(message, level);
    log(message, level);
    return true;
  } finally {
    if (job && state.bulk === job) state.bulk = null;
    renderTable();
    renderBulk();
  }
}

async function downloadGstr1Xlsx(period) {
  const fy = fyFromPeriod(period) || state.fy;
  return runXlsxExport([{ period, fy }], 'Excel');
}

async function downloadGstr2bXlsx(period) {
  const fy = fyFromPeriod(period) || state.fy;
  return runXlsx2bExport([{ period, fy }], 'Excel');
}

async function downloadGstr3bXlsx(period) {
  const fy = fyFromPeriod(period) || state.fy;
  return runXlsx3bExport([{ period, fy }], 'Excel');
}

function bulkExcel() {
  if (state.bulk) return;
  if (!['G1', 'G2B', 'G3B'].includes(state.activeReturn)) return;
  const items = state.periods.map(({ period }) => ({
    period,
    fy: fyFromPeriod(period) || state.fy
  }));
  if (state.activeReturn === 'G2B') return runXlsx2bExport(items, 'Excel all');
  if (state.activeReturn === 'G3B') return runXlsx3bExport(items, 'Excel all');
  return runXlsxExport(items, 'Excel all');
}

async function bulkExcelRange() {
  if (state.bulk) return;
  if (!['G1', 'G2B', 'G3B'].includes(state.activeReturn)) return;
  const returnKey = state.activeReturn;
  await onRangeChanged();
  if (!state.context || ui.workspace.hidden || state.activeReturn !== returnKey) return;
  const range = readRangeItems();
  if (range.error) {
    toast(range.error, 'warn');
    return;
  }
  if (returnKey === 'G2B') return runXlsx2bExport(range.items, 'Excel range');
  if (returnKey === 'G3B') return runXlsx3bExport(range.items, 'Excel range');
  return runXlsxExport(range.items, 'Excel range');
}

function downloadLocalXlsx(bytes, filename) {
  return new Promise((resolve, reject) => {
    let url = '';
    try {
      url = URL.createObjectURL(new Blob([bytes], { type: xlsxMimeType() }));
    } catch (error) {
      reject(new Error(error && error.message ? error.message : 'Could not prepare the workbook download.'));
      return;
    }
    try {
      chrome.downloads.download({
        url,
        filename,
        saveAs: false,
        conflictAction: 'uniquify'
      }, (downloadId) => {
        const error = chrome.runtime.lastError;
        setTimeout(() => {
          try {
            URL.revokeObjectURL(url);
          } catch {
            // no-op
          }
        }, 60000);
        if (error || !downloadId) {
          reject(new Error(error && error.message
            ? error.message
            : 'Chrome could not save the workbook.'));
          return;
        }
        resolve(downloadId);
      });
    } catch (error) {
      try {
        URL.revokeObjectURL(url);
      } catch {
        // no-op
      }
      reject(new Error(error && error.message ? error.message : 'Chrome could not save the workbook.'));
    }
  });
}

function fileFailureIssue(failure, returnLabel = 'GSTR-1',
  expected = 'A GSTR-1 offline ZIP or JSON') {
  return {
    severity: 'Warning',
    code: 'FILE_UNREADABLE',
    issue: 'A selected file could not be used as a ' + returnLabel + ' return: ' + failure.error,
    period: '',
    fy: '',
    scope: 'File',
    reference: failure.name,
    expected,
    actual: failure.error,
    difference: ''
  };
}

async function convertLocalFiles(fileList) {
  if (state.bulk) {
    toast('Another action is already running. Wait for it to finish.', 'warn');
    return false;
  }
  const files = Array.from(fileList || []);
  if (!files.length) return false;

  const jobId = 'local-' + Date.now();
  state.bulk = {
    kind: 'local',
    jobId,
    total: files.length,
    done: 0,
    cancelled: false,
    text: 'Reading ' + files.length + ' file' + (files.length === 1 ? '' : 's') + '…'
  };
  renderBulk();
  log('Reading ' + files.length + ' local GSTR-1 file(s).', 'info');

  try {
    const result = await readGstr1Files(files, {
      shouldStop: () => Boolean(state.bulk && state.bulk.kind === 'local' && state.bulk.cancelled),
      onProgress: ({ index, total, name }) => {
        if (!state.bulk || state.bulk.kind !== 'local') return;
        state.bulk.done = index;
        state.bulk.text = 'Reading ' + index + ' of ' + total + ': ' + name;
        renderBulk();
      }
    });

    if (Array.isArray(result.failures)) {
      for (const failure of result.failures.slice(0, 8)) {
        log(failure.name + ': ' + failure.error, 'warn');
      }
    }

    if (!result.returns.length) {
      const message = result.cancelled
        ? 'The local conversion was stopped before any file was read.'
        : (result.failures[0]?.error || 'No GSTR-1 return could be read from the selected files.');
      toast(message, result.cancelled ? 'info' : 'error');
      log(message, result.cancelled ? 'info' : 'error');
      return false;
    }

    let periodItems;
    try {
      periodItems = normalizePeriods(result.returns.map((ret) => ret.meta.period));
    } catch (error) {
      toast(error.message, 'error');
      log(error.message, 'error');
      return false;
    }
    if (!periodItems.length) {
      toast('No valid GSTR-1 periods were found in the selected files.', 'error');
      return false;
    }

    const gstin = String(
      result.returns.find((ret) => ret.meta.gstin)?.meta.gstin || 'GSTIN'
    ).toUpperCase();
    if (state.bulk) {
      state.bulk.text = 'Building workbook…';
      renderBulk();
    }

    const workbook = buildGstr1Workbook({
      gstin,
      periods: periodItems.map((item) => item.period),
      returns: result.returns,
      fileIssues: result.failures.map((failure) => fileFailureIssue(failure)),
      generatedAt: new Date(),
      application: 'GST Return Kit'
    });
    const bytes = await buildXlsx(workbook);
    if (bytes.length > 30 * 1024 * 1024) {
      toast('The workbook is larger than the extension will save in one file.', 'error');
      return false;
    }

    const filename = buildGstr1DownloadPath({
      gstin,
      periods: periodItems.map((item) => item.period)
    });
    await downloadLocalXlsx(bytes, filename);

    const skipped = result.failures.length;
    const message = 'Saved ' + filename +
      (skipped ? ' (' + skipped + ' file' + (skipped === 1 ? '' : 's') + ' skipped)' : '') +
      (result.cancelled ? ' — conversion stopped early.' : '.');
    toast(message, skipped || result.cancelled ? 'warn' : 'success');
    log(message, skipped || result.cancelled ? 'warn' : 'success');
    return true;
  } catch (error) {
    const message = error && error.message ? error.message : 'The local GSTR-1 conversion failed.';
    toast(message, 'error');
    log(message, 'error');
    return false;
  } finally {
    state.bulk = null;
    if (ui.jsonFileInput) ui.jsonFileInput.value = '';
    renderBulk();
  }
}

async function convertLocal2bFiles(fileList) {
  if (state.bulk) {
    toast('Another action is already running. Wait for it to finish.', 'warn');
    return false;
  }
  const files = Array.from(fileList || []);
  if (!files.length) return false;

  const jobId = 'local2b-' + Date.now();
  state.bulk = {
    kind: 'local2b',
    jobId,
    total: files.length,
    done: 0,
    cancelled: false,
    text: 'Reading ' + files.length + ' GSTR-2B file' + (files.length === 1 ? '' : 's') + '…'
  };
  renderBulk();
  log('Reading ' + files.length + ' local GSTR-2B file(s).', 'info');

  try {
    const result = await readGstr2bFiles(files, {
      shouldStop: () => Boolean(state.bulk && state.bulk.kind === 'local2b' && state.bulk.cancelled),
      onProgress: ({ index, total, name }) => {
        if (!state.bulk || state.bulk.kind !== 'local2b') return;
        state.bulk.done = index;
        state.bulk.text = 'Reading ' + index + ' of ' + total + ': ' + name;
        renderBulk();
      }
    });

    if (Array.isArray(result.failures)) {
      for (const failure of result.failures.slice(0, 8)) {
        log(failure.name + ': ' + failure.error, 'warn');
      }
    }

    if (!result.returns.length) {
      const message = result.cancelled
        ? 'The local GSTR-2B conversion was stopped before any file was read.'
        : (result.failures[0]?.error || 'No GSTR-2B return could be read from the selected files.');
      toast(message, result.cancelled ? 'info' : 'error');
      log(message, result.cancelled ? 'info' : 'error');
      return false;
    }

    let periodItems;
    try {
      periodItems = normalizePeriods(result.returns.map((ret) => ret.meta.period));
    } catch (error) {
      toast(error.message, 'error');
      log(error.message, 'error');
      return false;
    }
    if (!periodItems.length) {
      toast('No valid GSTR-2B periods were found in the selected files.', 'error');
      return false;
    }

    const gstin = String(
      result.returns.find((ret) => ret.meta.gstin)?.meta.gstin || 'GSTIN'
    ).toUpperCase();
    if (state.bulk) {
      state.bulk.text = 'Building GSTR-2B workbook…';
      renderBulk();
    }

    const workbook = buildGstr2bWorkbook({
      gstin,
      periods: periodItems.map((item) => item.period),
      returns: result.returns,
      fileIssues: result.failures.map((failure) => fileFailureIssue(
        failure, 'GSTR-2B', 'A GSTR-2B JSON or ZIP file')),
      generatedAt: new Date(),
      application: 'GST Return Kit'
    });
    const bytes = await buildXlsx(workbook);
    if (bytes.length > 30 * 1024 * 1024) {
      toast('The GSTR-2B workbook is larger than the extension will save in one file.', 'error');
      return false;
    }

    const filename = buildGstr2bDownloadPath({
      gstin,
      periods: periodItems.map((item) => item.period)
    });
    await downloadLocalXlsx(bytes, filename);

    const skipped = result.failures.length;
    const message = 'Saved ' + filename +
      (skipped ? ' (' + skipped + ' file' + (skipped === 1 ? '' : 's') + ' skipped)' : '') +
      (result.cancelled ? ' — conversion stopped early.' : '.');
    toast(message, skipped || result.cancelled ? 'warn' : 'success');
    log(message, skipped || result.cancelled ? 'warn' : 'success');
    return true;
  } catch (error) {
    const message = error && error.message ? error.message : 'The local GSTR-2B conversion failed.';
    toast(message, 'error');
    log(message, 'error');
    return false;
  } finally {
    state.bulk = null;
    if (ui.json2bFileInput) ui.json2bFileInput.value = '';
    renderBulk();
  }
}

async function convertLocal3bFiles(fileList) {
  if (state.bulk) {
    toast('Another action is already running. Wait for it to finish.', 'warn');
    return false;
  }
  const files = Array.from(fileList || []);
  if (!files.length) return false;

  const jobId = 'local3b-' + Date.now();
  state.bulk = {
    kind: 'local3b',
    jobId,
    total: files.length,
    done: 0,
    cancelled: false,
    text: 'Reading ' + files.length + ' GSTR-3B file' + (files.length === 1 ? '' : 's') + '…'
  };
  renderBulk();
  log('Reading ' + files.length + ' local GSTR-3B file(s).', 'info');

  try {
    const result = await readGstr3bFiles(files, {
      shouldStop: () => Boolean(state.bulk && state.bulk.kind === 'local3b' && state.bulk.cancelled),
      onProgress: ({ index, total, name }) => {
        if (!state.bulk || state.bulk.kind !== 'local3b') return;
        state.bulk.done = index;
        state.bulk.text = 'Reading ' + index + ' of ' + total + ': ' + name;
        renderBulk();
      }
    });

    if (Array.isArray(result.failures)) {
      for (const failure of result.failures.slice(0, 8)) {
        log(failure.name + ': ' + failure.error, 'warn');
      }
    }

    if (!result.returns.length) {
      const message = result.cancelled
        ? 'The local GSTR-3B conversion was stopped before any file was read.'
        : (result.failures[0]?.error || 'No GSTR-3B return could be read from the selected files.');
      toast(message, result.cancelled ? 'info' : 'error');
      log(message, result.cancelled ? 'info' : 'error');
      return false;
    }

    let periodItems;
    try {
      periodItems = normalizePeriods(result.returns.map((ret) => ret.meta.period));
    } catch {
      const message = 'A GSTR-3B workbook is limited to 24 months.';
      toast(message, 'error');
      log(message, 'error');
      return false;
    }
    if (!periodItems.length) {
      toast('No valid GSTR-3B periods were found in the selected files.', 'error');
      return false;
    }

    const gstin = String(
      result.returns.find((ret) => ret.meta.gstin)?.meta.gstin || 'GSTIN'
    ).toUpperCase();
    if (state.bulk) {
      state.bulk.text = 'Building GSTR-3B workbook…';
      renderBulk();
    }

    const workbook = buildGstr3bWorkbook({
      gstin,
      periods: periodItems.map((item) => item.period),
      returns: result.returns,
      fileIssues: result.failures.map((failure) => fileFailureIssue(
        failure, 'GSTR-3B', 'A GSTR-3B JSON file')),
      generatedAt: new Date(),
      application: 'GST Return Kit'
    });
    const bytes = await buildXlsx(workbook);
    if (bytes.length > 30 * 1024 * 1024) {
      toast('The GSTR-3B workbook is larger than the extension will save in one file.', 'error');
      return false;
    }

    const filename = buildGstr3bDownloadPath({
      gstin,
      periods: periodItems.map((item) => item.period)
    });
    await downloadLocalXlsx(bytes, filename);

    const skipped = result.failures.length;
    const message = 'Saved ' + filename +
      (skipped ? ' (' + skipped + ' file' + (skipped === 1 ? '' : 's') + ' skipped)' : '') +
      (result.cancelled ? ' — conversion stopped early.' : '.');
    toast(message, skipped || result.cancelled ? 'warn' : 'success');
    log(message, skipped || result.cancelled ? 'warn' : 'success');
    return true;
  } catch (error) {
    const message = error && error.message ? error.message : 'The local GSTR-3B conversion failed.';
    toast(message, 'error');
    log(message, 'error');
    return false;
  } finally {
    state.bulk = null;
    if (ui.json3bFileInput) ui.json3bFileInput.value = '';
    renderBulk();
  }
}

function isFuturePeriod(period) {
  const text = String(period || '');
  if (!/^\d{6}$/.test(text)) return false;
  const month = Number(text.slice(0, 2));
  const year = Number(text.slice(2));
  const now = new Date();
  return year > now.getFullYear() ||
    (year === now.getFullYear() && month > now.getMonth() + 1);
}

function isCurrentPeriod(period) {
  const text = String(period || '');
  if (!/^\d{6}$/.test(text)) return false;
  const now = new Date();
  return Number(text.slice(2)) === now.getFullYear() &&
    Number(text.slice(0, 2)) === now.getMonth() + 1;
}

function bulkEligiblePeriods(returnKey) {
  return state.periods
    .filter(({ period }) => {
      const status = state.status[returnKey]?.[period];
      if (returnKey === 'G3B') {
        return !isFuturePeriod(period) && !status?.notFiled;
      }
      if (returnKey === 'G2B') {
        if (isFuturePeriod(period) || isCurrentPeriod(period)) return false;
        return status?.available !== false;
      }
      return Boolean(status?.isFiled || status?.isSubmitted);
    })
    .map(({ period }) => period);
}

function shouldGeneratePeriod(period) {
  const status = state.status.G1?.[period];
  if (!status || (!status.isFiled && !status.isSubmitted)) return false;
  const value = getFileState('G1', period);
  const meta = getFileMeta('G1', period);
  if (value === 'ready' &&
      Date.now() - Number(meta?.checkedAt || meta?.updatedAt || 0) < 5 * 24 * 60 * 60 * 1000) {
    return false;
  }
  if (value === 'generating' &&
      Date.now() - Number(meta?.startedAt || meta?.checkedAt || 0) < 3 * 60 * 1000) {
    return false;
  }
  return true;
}

async function bulkGenerate() {
  if (state.bulk || state.activeReturn !== 'G1') return;

  const periods = state.periods
    .map(({ period }) => period)
    .filter(shouldGeneratePeriod);
  if (!periods.length) {
    toast('No eligible GSTR-1 periods: they are not filed, already ready, or already generating.', 'info');
    return;
  }

  return runBulkGenerate(
    periods.map((period) => ({ period, fy: fyFromPeriod(period) || state.fy })),
    'Generate all'
  );
}

async function bulkGenerateRange() {
  if (state.bulk || state.activeReturn !== 'G1') return;
  await onRangeChanged();
  if (!state.context || ui.workspace.hidden || state.activeReturn !== 'G1') return;
  const range = readRangeItems();
  if (range.error) {
    toast(range.error, 'warn');
    return;
  }
  return runBulkGenerate(range.items, 'Generate range');
}

async function runBulkGenerate(items, label) {
  if (state.bulk || state.activeReturn !== 'G1') return;
  if (!items.length) {
    toast('No periods in the selected range.', 'info');
    return;
  }

  const periods = items.map((item) => item.period);
  const gstin = state.context?.profile?.gstin || '';
  const jobId = 'gen-' + Date.now();
  state.bulk = {
    kind: 'generate',
    jobId,
    total: items.length,
    done: 0,
    cancelled: false,
    text: 'Starting ' + label + '…'
  };
  renderTable();
  renderBulk();
  log(label + ' started for ' + items.length + ' GSTR-1 period(s).', 'info');

  let response;
  try {
    response = await rpc('json:generateAll', {
      returnKey: 'G1',
      periods,
      fy: items[0]?.fy || state.fy,
      gstin,
      jobId
    }, 300000);
  } catch (error) {
    response = { ok: false, error: String(error && error.message || error) };
  }

  const job = state.bulk;
  state.bulk = null;
  let connectionBlocked = false;

  if (!response.ok) {
    if (response.code === 'BUSY') {
      toast(response.error || 'A ' + label + ' job is already running.', 'warn');
    } else if (handleConnectionResponse(response)) {
      connectionBlocked = true;
    } else {
      toast(response.error || label + ' failed.', 'error');
      log(response.error || label + ' failed.', 'error');
    }
  } else if (response.cancelled || job?.cancelled) {
    toast(label + ' stopped. Progress is saved.', 'info');
    log(label + ' stopped.', 'info');
  } else {
    const summary = response.summary || {};
    const parts = [];
    if (summary.requested) parts.push(summary.requested + ' requested');
    if (summary.skipped) parts.push(summary.skipped + ' skipped');
    if (summary.failed) parts.push(summary.failed + ' failed');
    const message = label + ': ' + (parts.join(', ') || 'done') + '.';
    toast(message, summary.failed ? 'warn' : 'success');
    log(message, summary.failed ? 'warn' : 'success');
  }

  renderTable();
  renderBulk();
  if (!connectionBlocked) {
    ensureFilePolling();
    setTimeout(pollGenerating, 3000);
  }
}

async function requestBulkJson(returnKey, period, gstin, fy) {
  const call = () => returnKey === 'G2B'
    ? rpc('json:2b', { period, fy, gstin }, 300000)
    : rpc('json:get', {
        returnKey,
        period,
        fy,
        gstin
      }, 300000);

  let response = await call();
  if (!response.ok) {
    const retryable = response.code === 'SESSION' || response.state === 'SESSION' ||
      response.code === 'ACCESS_DENIED' || response.state === 'ACCESS_DENIED' ||
      /try again|busy|RETWEB_00|timed out|network|failed to fetch/i.test(
        String(response.error || response.message || '')
      );
    if (retryable) {
      await sleep(returnKey === 'G3B' ? 2000 : 1000);
      response = await call();
    }
  }
  return response;
}

function setBulkFileState(returnKey, period, fy, value, meta) {
  setFileState(returnKey, period, value, meta);
}

async function bulkDownload() {
  if (state.bulk) return;

  const returnKey = state.activeReturn;
  const periods = bulkEligiblePeriods(returnKey);
  if (!periods.length) {
    if (returnKey === 'G2B') {
      toast('No GSTR-2B periods are marked Available to download. Check the 2B data column or refresh.', 'info');
    } else {
      toast('No filed periods to download for ' + (RETURN_META[returnKey]?.label || returnKey) + '.', 'info');
    }
    return;
  }

  return runBulkDownload(
    returnKey,
    periods.map((period) => ({ period, fy: fyFromPeriod(period) || state.fy })),
    'Download all'
  );
}

async function bulkDownloadRange() {
  if (state.bulk) return;
  const returnKey = state.activeReturn;
  await onRangeChanged();
  if (!state.context || ui.workspace.hidden || state.activeReturn !== returnKey) return;
  const range = readRangeItems();
  if (range.error) {
    toast(range.error, 'warn');
    return;
  }

  let items = range.items;
  if (returnKey === 'G2B') {
    items = items.filter((item) => state.status.G2B?.[item.period]?.available !== false);
    if (!items.length) {
      toast('No GSTR-2B periods in this range are available to download.', 'info');
      return;
    }
  }
  return runBulkDownload(returnKey, items, 'Download range');
}

async function runBulkDownload(returnKey, items, label) {
  if (state.bulk) return;
  if (!items.length) {
    toast('No periods in the selected range.', 'info');
    return;
  }

  const gstin = state.context?.profile?.gstin || '';
  const job = {
    kind: 'download',
    returnKey,
    total: items.length,
    ready: 0,
    skipped: 0,
    failed: 0,
    cancelled: false,
    stopped: false,
    consecutiveSession: 0,
    lastSessionError: null,
    text: 'Starting ' + label + '…'
  };
  state.bulk = job;
  renderTable();
  renderBulk();
  log(label + ' started for ' + items.length + ' ' + returnKey + ' period(s).', 'info');

  try {
    for (let index = 0; index < items.length; index += 1) {
      if (job.cancelled) break;
      const item = items[index];
      const period = item.period;
      const fy = item.fy;
      job.text = 'Downloading ' + (index + 1) + ' of ' + items.length + '…';
      renderBulk();
      setBulkFileState(returnKey, period, fy, 'downloading', {
        value: 'downloading',
        checkedAt: Date.now(),
        message: 'Downloading…'
      });

      const response = await requestBulkJson(returnKey, period, gstin, fy);
      if (!response || typeof response !== 'object') {
        job.failed += 1;
        job.consecutiveSession = 0;
        continue;
      }

      if (response.ok) {
        job.ready += 1;
        job.consecutiveSession = 0;
        setBulkFileState(returnKey, period, fy, 'ready', response.record || {
          value: 'ready',
          checkedAt: Date.now(),
          downloadedAt: Date.now(),
          message: response.message || 'Downloaded'
        });
      } else if (response.state === 'GENERATING') {
        job.skipped += 1;
        job.consecutiveSession = 0;
        setBulkFileState(returnKey, period, fy, 'generating', response.record || {
          value: 'generating',
          startedAt: Date.now(),
          checkedAt: Date.now(),
          message: response.message || 'Generating'
        });
        if (returnKey === 'G1') ensureFilePolling();
      } else if (response.state === 'NOT_GENERATED') {
        job.skipped += 1;
        job.consecutiveSession = 0;
        setBulkFileState(returnKey, period, fy, 'none', response.record || {
          value: 'none',
          checkedAt: Date.now(),
          message: response.message || ''
        });
      } else if (response.code === 'EXPIRED' || response.state === 'EXPIRED') {
        job.skipped += 1;
        job.consecutiveSession = 0;
        setBulkFileState(returnKey, period, fy, 'expired', response.record || {
          value: 'expired',
          checkedAt: Date.now(),
          message: response.error || 'Expired'
        });
      } else if (response.code === 'SESSION' || response.state === 'SESSION' ||
                 response.code === 'ACCESS_DENIED' || response.state === 'ACCESS_DENIED') {
        job.failed += 1;
        job.consecutiveSession += 1;
        job.lastSessionError = response;
        setBulkFileState(returnKey, period, fy, 'error', response.record || {
          value: 'error',
          checkedAt: Date.now(),
          message: response.error || 'Session or access error'
        });

        // A single GSTN error can be a false positive on one period. For
        // GSTR-3B, try the rest; stop only when two periods in a row fail.
        if (returnKey !== 'G3B' || job.consecutiveSession >= 2) {
          handleConnectionResponse(response);
          job.stopped = true;
          break;
        }
      } else if (handleConnectionResponse(response)) {
        job.stopped = true;
        break;
      } else {
        job.failed += 1;
        job.consecutiveSession = 0;
        setBulkFileState(returnKey, period, fy, 'error', response.record || {
          value: 'error',
          checkedAt: Date.now(),
          message: response.error || 'Download failed'
        });
      }
      await sleep(returnKey === 'G3B' ? 1500 : 500);
    }
  } finally {
    const stopped = job.cancelled || job.stopped;
    const message = (stopped ? label + ' stopped: ' : label + ': ') +
      job.ready + ' downloaded, ' + job.skipped + ' skipped, ' + job.failed + ' failed.';
    state.bulk = null;
    renderTable();
    renderBulk();
    toast(message, job.failed || stopped ? 'warn' : 'success');
    log(message, job.failed || stopped ? 'warn' : 'success');
    if (returnKey === 'G2B') schedule2bStatusRefresh();
    if (returnKey === 'G1') {
      ensureFilePolling();
      setTimeout(pollGenerating, 2000);
    }
  }
}

async function runAction(returnKey, period, action) {
  if (state.bulk) {
    toast('A bulk action is already running. Stop it first.', 'warn');
    return;
  }
  const key = actionKey(returnKey, period, action);
  if (state.busy.has(key)) return;
  state.busy.add(key);
  renderTable();
  try {
    if (action === 'json') {
      if (returnKey === 'G2B') await download2bJson(period);
      else await downloadJson(returnKey, period);
    } else if (action === 'generate') {
      await requestGeneration(returnKey, period);
    } else if (action === 'pdf') {
      await downloadPdf(returnKey, period);
    } else if (action === 'excel') {
      await download2bExcel(period);
    } else if (action === 'xlsx') {
      await downloadGstr1Xlsx(period);
    } else if (action === 'xlsx2b') {
      await downloadGstr2bXlsx(period);
    } else if (action === 'xlsx3b') {
      await downloadGstr3bXlsx(period);
    }
  } catch (error) {
    const message = error && error.message ? error.message : 'The action failed.';
    toast(message, 'error');
    log(message, 'error');
  } finally {
    state.busy.delete(key);
    renderTable();
  }
}

async function openPortal(target, activate = true) {
  const response = await rpc('portal:open', { target, activate }, 120000);
  if (!response.ok) {
    const message = response.error || response.message || 'Could not open the GST portal.';
    if (response.code === 'ACCESS_DENIED' || response.state === 'ACCESS_DENIED') {
      log(message, 'error');
      showConnect({ code: 'ACCESS_DENIED', error: message });
    } else if (response.code === 'LOGIN' || response.code === 'SESSION' || response.state === 'SESSION') {
      log(message, 'error');
      showConnect({ code: 'SESSION', error: message });
    } else if (response.code === 'HANDOFF_FAILED' || response.code === 'TIMEOUT' || response.code === 'TAB_CLOSED') {
      log(message, 'error');
      showConnect({ code: response.code, error: message });
    } else {
      toast(message, 'error');
      log(message, 'error');
    }
  }
  return response;
}

async function bootstrap(force = false) {
  if (state.refreshing) return;
  state.refreshing = true;
  ui.refreshBtn.disabled = true;
  ui.refreshBtn.textContent = 'Refreshing…';
  renderMode();
  log(force ? 'Refreshing GST portal data…' : 'Reading the GST portal session…');

  try {
    const response = await rpc('context:get', { force });
    if (!response.ok) {
      showConnect(response);
      log(response.error || 'Could not connect to the GST portal.', 'error');
      return;
    }

    state.context = response;
    state.years = Array.isArray(response.years) ? response.years : [];

    const gstin = String(response.profile?.gstin || '').trim().toUpperCase();
    if (gstin !== state.fileGstin) {
      state.fileGstin = gstin;
      state.fileState = { G3B: {}, G1: {}, G2B: {} };
      state.fileMeta = { G3B: {}, G1: {}, G2B: {} };
      state.annual = {
        loading: false,
        loadingFy: '',
        opening: false,
        bulk: null,
        status: null,
        error: '',
        files: {}
      };
    }

    const savedFy = await storageGet('gk_last_fy');
    state.fy = state.years.some((year) => year.year === savedFy)
      ? savedFy
      : (state.years[0]?.year || '');
    const savedMode = await storageGet('gk_period_mode');
    state.periodMode = savedMode === 'custom' ? 'custom' : 'fy';
    const savedNav = await storageGet('gk_nav_mode');
    state.navMode = savedNav === 'annual' ? 'annual' : 'returns';
    const savedMonthlyReturn = normalizeReturnKey(await storageGet('gk_monthly_return'));
    state.monthlyReturn = savedMonthlyReturn || 'G3B';
    const savedMonthlyFy = await storageGet('gk_monthly_fy');
    state.monthlyFy = state.years.some((year) => year.year === savedMonthlyFy)
      ? savedMonthlyFy
      : state.fy;
    const activePortal = await rpc('portal:active', {}, 5000);
    if (!activePortal.ok) {
      state.navMode = 'returns';
    } else if (activePortal.kind === 'annual') {
      state.navMode = 'annual';
    } else if (activePortal.kind === 'returns') {
      state.navMode = 'returns';
    } else if (activePortal.annualTab && !activePortal.returnTab) {
      state.navMode = 'annual';
    } else if (activePortal.returnTab && !activePortal.annualTab) {
      state.navMode = 'returns';
    }
    if (state.navMode === 'returns') {
      state.monthlyFy = state.fy;
    }

    if (force) {
      state.loadedFy = '';
      state.status = { G3B: null, G1: null, G2B: null };
      state.statusLoading = { G3B: false, G1: false, G2B: false };
      state.busy.clear();
      state.annual.status = null;
      state.annual.error = '';
      state.annual.files = {};
      state.annual.loading = false;
      state.annual.loadingFy = '';
    }

    ui.connectPanel.hidden = true;
    ui.workspace.hidden = false;
    renderProfile();
    renderYears();
    renderMode();

    const profile = response.profile || {};
    log('Connected to ' + (profile.name || 'GST portal') +
      (profile.gstin ? ' (' + profile.gstin + ')' : '') + '.', 'success');

    const selectedYear = state.years.find((year) => year.year === state.fy) || state.years[0];
    await ensureRangeDefaults(selectedYear?.months || []);
    if (state.navMode === 'annual') {
      const fallbackFy = annualDefaultFy();
      if (state.fy === getCurrentFy() &&
          state.years.some((year) => year.year === fallbackFy)) {
        state.fy = fallbackFy;
        if (ui.fySelect) ui.fySelect.value = fallbackFy;
      }
      state.activeReturn = 'G9';
      state.annual.status = null;
      state.annual.error = '';
      state.annual.files = {};
      state.annual.loading = false;
      state.annual.loadingFy = '';
      renderNav();
      renderMode();
      renderTable();
      await loadAnnualStatus();
    } else {
      state.activeReturn = ['G3B', 'G1', 'G2B'].includes(state.monthlyReturn)
        ? state.monthlyReturn
        : 'G3B';
      for (const tab of ui.tabs) {
        const active = normalizeReturnKey(tab.dataset.return) === state.activeReturn;
        tab.classList.toggle('active', active);
        tab.setAttribute('aria-selected', String(active));
      }
      renderNav();
      await loadPeriods(force);
    }
  } catch (error) {
    const message = error && error.message ? error.message : 'Unexpected popup error.';
    showConnect({ code: 'retry', error: message });
    log(message, 'error');
  } finally {
    state.refreshing = false;
    ui.refreshBtn.disabled = false;
    ui.refreshBtn.textContent = 'Refresh';
    renderMode();
    renderNav();
  }
}

function bindEvents() {
  ui.refreshBtn.addEventListener('click', () => bootstrap(true));
  ui.openPortalBtn.addEventListener('click', () => {
    const target = (!ui.workspace.hidden && state.navMode === 'annual') ? 'annual' : 'return';
    openPortal(target);
  });
  ui.navReturnsBtn.addEventListener('click', () => setNavMode('returns'));
  ui.navAnnualBtn.addEventListener('click', () => setNavMode('annual'));
  ui.modeFyBtn.addEventListener('click', () => setPeriodMode('fy'));
  ui.modeCustomBtn.addEventListener('click', () => setPeriodMode('custom'));
  ui.annualOpenBtn.addEventListener('click', () => openAnnualReturn());
  ui.annualDownloadAllBtn.addEventListener('click', () => downloadAllAnnual());
  ui.bulkGenerateBtn.addEventListener('click', () => bulkGenerate());
  ui.bulkDownloadBtn.addEventListener('click', () => bulkDownload());
  if (ui.bulkExcelBtn) ui.bulkExcelBtn.addEventListener('click', () => bulkExcel());
  if (ui.bulkConvertBtn) ui.bulkConvertBtn.addEventListener('click', () => {
    if (!state.bulk) ui.jsonFileInput?.click();
  });
  if (ui.bulkConvert2bBtn) ui.bulkConvert2bBtn.addEventListener('click', () => {
    if (!state.bulk) ui.json2bFileInput?.click();
  });
  if (ui.bulkConvert3bBtn) ui.bulkConvert3bBtn.addEventListener('click', () => {
    if (!state.bulk) ui.json3bFileInput?.click();
  });
  if (ui.connectConvertBtn) ui.connectConvertBtn.addEventListener('click', () => {
    if (!state.bulk) ui.jsonFileInput?.click();
  });
  if (ui.connectConvert2bBtn) ui.connectConvert2bBtn.addEventListener('click', () => {
    if (!state.bulk) ui.json2bFileInput?.click();
  });
  if (ui.connectConvert3bBtn) ui.connectConvert3bBtn.addEventListener('click', () => {
    if (!state.bulk) ui.json3bFileInput?.click();
  });
  if (ui.jsonFileInput) {
    ui.jsonFileInput.addEventListener('change', (event) => {
      convertLocalFiles(event.target.files);
    });
  }
  if (ui.json2bFileInput) {
    ui.json2bFileInput.addEventListener('change', (event) => {
      convertLocal2bFiles(event.target.files);
    });
  }
  if (ui.json3bFileInput) {
    ui.json3bFileInput.addEventListener('change', (event) => {
      convertLocal3bFiles(event.target.files);
    });
  }
  ui.rangeGenerateBtn.addEventListener('click', () => bulkGenerateRange());
  ui.rangeDownloadBtn.addEventListener('click', () => bulkDownloadRange());
  if (ui.rangeExcelBtn) ui.rangeExcelBtn.addEventListener('click', () => bulkExcelRange());
  ui.rangeApplyBtn.addEventListener('click', () => onRangeChanged());
  for (const element of [ui.rangeFromMonth, ui.rangeFromYear, ui.rangeToMonth, ui.rangeToYear]) {
    element.addEventListener('change', () => onRangeChanged());
  }
  ui.bulkStopBtn.addEventListener('click', () => {
    if (!state.bulk) return;
    state.bulk.cancelled = true;
    state.bulk.text = 'Stopping…';
    if (state.bulk.kind === 'generate') {
      rpc('files:cancel', { jobId: state.bulk.jobId }, 15000);
    } else if (state.bulk.kind === 'xlsx') {
      rpc('xlsx:cancel', { jobId: state.bulk.jobId }, 15000);
    } else if (state.bulk.kind === 'xlsx2b') {
      rpc('xlsx:gstr2bCancel', { jobId: state.bulk.jobId }, 15000);
    } else if (state.bulk.kind === 'xlsx3b') {
      rpc('xlsx:gstr3bCancel', { jobId: state.bulk.jobId }, 15000);
    } else if (state.bulk.kind === 'local' || state.bulk.kind === 'local2b' || state.bulk.kind === 'local3b') {
      // The local readers check this flag between files.
    }
    renderBulk();
    log('Stop requested for the bulk action.', 'info');
  });

  ui.fySelect.addEventListener('change', () => {
    if (state.bulk) return;
    const value = ui.fySelect.value;
    if (!value || value === state.fy) return;
    state.fy = value;
    state.viewToken += 1;
    storageSet({ gk_last_fy: value });
    if (state.navMode === 'annual' || state.activeReturn === 'G9') {
      state.annual.status = null;
      state.annual.error = '';
      state.annual.files = {};
      state.annual.loading = false;
      state.annual.loadingFy = '';
      renderTable();
      loadAnnualStatus();
      return;
    }
    state.monthlyFy = value;
    storageSet({ gk_monthly_fy: value });
    loadPeriods(false);
  });

  for (const tab of ui.tabs) {
    tab.addEventListener('click', () => {
      if (state.bulk) return;
      const key = normalizeReturnKey(tab.dataset.return);
      if (!key || key === state.activeReturn) return;
      state.navMode = 'returns';
      state.monthlyReturn = key;
      state.monthlyFy = state.fy;
      storageSet({
        gk_nav_mode: 'returns',
        gk_monthly_return: key,
        gk_monthly_fy: state.fy
      });
      state.activeReturn = key;
      for (const item of ui.tabs) {
        const active = item === tab;
        item.classList.toggle('active', active);
        item.setAttribute('aria-selected', String(active));
      }
      state.viewToken += 1;
      state.statusLoading[key] = false;
      state.annual.loading = false;
      renderNav();
      renderTable();
      if (!state.status[key]) loadStatuses(key, state.viewToken);
      if (key === 'G1') {
        ensureFilePolling();
        setTimeout(pollGenerating, 500);
      }
    });
  }

  ui.connectActionBtn.addEventListener('click', async () => {
    if (state.connecting) return;
    state.connecting = true;
    const previousLabel = ui.connectActionBtn.textContent;
    ui.connectActionBtn.disabled = true;
    ui.connectActionBtn.textContent = 'Connecting…';
    try {
      if (state.connectTarget === 'retry') {
        await bootstrap(true);
        return;
      }
      const activate = state.connectTarget === 'login';
      const response = await openPortal(state.connectTarget, activate);
      if (response.ok && state.connectTarget === 'return') {
        setTimeout(() => bootstrap(true), 1200);
      }
    } finally {
      state.connecting = false;
      ui.connectActionBtn.disabled = false;
      if (ui.connectActionBtn.textContent === 'Connecting…') {
        ui.connectActionBtn.textContent = previousLabel;
      }
    }
  });

  ui.retryBtn.addEventListener('click', () => bootstrap(true));

  ui.copyLogsBtn.addEventListener('click', async () => {
    const text = state.logs.map((entry) => '[' + entry.at + '] ' + entry.message).join('\n');
    try {
      await navigator.clipboard.writeText(text || 'No logs.');
      toast('Logs copied.', 'success');
    } catch {
      toast('Could not copy logs.', 'error');
    }
  });

  ui.clearLogsBtn.addEventListener('click', () => {
    state.logs = [];
    renderLogs();
  });
}

function init() {
  setupRangeControls();
  bindEvents();
  renderLogs();
  chrome.runtime.onMessage.addListener((message) => {
    if (!message) return;
    if (message.type === 'files:progress') applyFileProgress(message);
    else if (message.type === 'xlsx:progress') applyXlsxProgress(message);
  });
  window.addEventListener('unload', stopFilePolling);
  log('GST Return Kit ready.');
  bootstrap(true);
}

init();
