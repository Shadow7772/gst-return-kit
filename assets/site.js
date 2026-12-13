import {
  normalizeGstr1Return,
  buildGstr1Workbook,
  buildGstr1DownloadPath
} from '../lib/gstr1.js';
import {
  normalizeGstr2bReturn,
  buildGstr2bWorkbook,
  buildGstr2bDownloadPath
} from '../lib/gstr2b.js';
import {
  normalizeGstr3bReturn,
  buildGstr3bWorkbook,
  buildGstr3bDownloadPath
} from '../lib/gstr3b.js';
import { buildXlsx, xlsxMimeType } from '../lib/xlsx.js';

const prefersReduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));
const clamp = (value, min, max) => Math.min(max, Math.max(min, value));
const sleep = (ms) => new Promise((resolve) => window.setTimeout(resolve, ms));

/* --------------------------------------------------------------------------
   Boot
   -------------------------------------------------------------------------- */

let booted = false;

function boot() {
  if (booted) return;
  booted = true;
  document.body.classList.add('is-ready');
  window.setTimeout(() => {
    $('.preloader')?.remove();
  }, 1200);
}

if (prefersReduced) {
  boot();
} else if (document.readyState === 'complete') {
  window.setTimeout(boot, 140);
} else {
  window.addEventListener('load', () => window.setTimeout(boot, 140), { once: true });
  window.setTimeout(boot, 2600);
}

/* --------------------------------------------------------------------------
   Header, scroll line and active section
   -------------------------------------------------------------------------- */

const head = $('[data-head]');
const navLinks = $$('.site-nav a');
const navTargets = navLinks
  .map((link) => $(link.getAttribute('href')))
  .filter(Boolean);
let scrollQueued = false;

function onScroll() {
  scrollQueued = false;
  const y = window.scrollY;
  const max = document.documentElement.scrollHeight - window.innerHeight;
  document.documentElement.style.setProperty('--scroll', max > 0 ? (y / max).toFixed(4) : '0');
  head?.classList.toggle('is-scrolled', y > 24);
}

window.addEventListener('scroll', () => {
  if (scrollQueued) return;
  scrollQueued = true;
  window.requestAnimationFrame(onScroll);
}, { passive: true });
onScroll();

if ('IntersectionObserver' in window && navTargets.length) {
  const navObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const id = '#' + entry.target.id;
      for (const link of navLinks) {
        link.classList.toggle('is-current', link.getAttribute('href') === id);
      }
    }
  }, { rootMargin: '-42% 0px -50% 0px', threshold: 0 });
  for (const target of navTargets) navObserver.observe(target);
}

/* --------------------------------------------------------------------------
   Reveal on scroll
   -------------------------------------------------------------------------- */

const revealElements = $$('[data-reveal]');

if (!prefersReduced && 'IntersectionObserver' in window) {
  const revealObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      entry.target.classList.add('is-visible');
      revealObserver.unobserve(entry.target);
    }
  }, { threshold: 0.12, rootMargin: '0px 0px -8% 0px' });
  for (const element of revealElements) revealObserver.observe(element);
} else {
  for (const element of revealElements) element.classList.add('is-visible');
}

/* --------------------------------------------------------------------------
   Counters
   -------------------------------------------------------------------------- */

const counterFormat = new Intl.NumberFormat('en-IN');

function setCounterValue(element, value) {
  const prefix = element.dataset.prefix || '';
  const suffix = element.dataset.suffix || '';
  element.textContent = prefix + counterFormat.format(Math.round(value)) + suffix;
}

function animateCounter(element) {
  const target = Number(element.dataset.count) || 0;
  if (prefersReduced) {
    setCounterValue(element, target);
    return;
  }
  const start = performance.now();
  const duration = 1400;
  const tick = (now) => {
    const progress = clamp((now - start) / duration, 0, 1);
    const eased = 1 - Math.pow(1 - progress, 3);
    setCounterValue(element, target * eased);
    if (progress < 1) window.requestAnimationFrame(tick);
    else setCounterValue(element, target);
  };
  window.requestAnimationFrame(tick);
}

const counters = $$('[data-count]');
if (!prefersReduced && 'IntersectionObserver' in window) {
  const counterObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      animateCounter(entry.target);
      counterObserver.unobserve(entry.target);
    }
  }, { threshold: 0.4 });
  for (const counter of counters) counterObserver.observe(counter);
} else {
  for (const counter of counters) {
    setCounterValue(counter, Number(counter.dataset.count) || 0);
  }
}

/* --------------------------------------------------------------------------
   Hero spotlight and status ticker
   -------------------------------------------------------------------------- */

const hero = $('.hero');
const heroStatus = $('[data-hero-status]');

if (hero && !prefersReduced) {
  let spotQueued = false;
  let spotX = 50;
  let spotY = 40;
  hero.addEventListener('pointermove', (event) => {
    if (event.pointerType === 'touch') return;
    const rect = hero.getBoundingClientRect();
    spotX = ((event.clientX - rect.left) / rect.width) * 100;
    spotY = ((event.clientY - rect.top) / rect.height) * 100;
    if (spotQueued) return;
    spotQueued = true;
    window.requestAnimationFrame(() => {
      spotQueued = false;
      hero.style.setProperty('--spot-x', spotX.toFixed(2) + '%');
      hero.style.setProperty('--spot-y', spotY.toFixed(2) + '%');
    });
  }, { passive: true });
}

if (heroStatus) {
  const statuses = [
    'Reading portal JSON…',
    'Validating sections…',
    'Normalising 3 returns…',
    'Building 14 sheets…',
    'Reconciling totals…',
    'Saving locally…'
  ];
  if (prefersReduced) {
    heroStatus.textContent = 'Local-only · deterministic';
  } else {
    let statusIndex = 0;
    window.setInterval(() => {
      statusIndex = (statusIndex + 1) % statuses.length;
      heroStatus.classList.add('is-swapping');
      window.setTimeout(() => {
        heroStatus.textContent = statuses[statusIndex];
        heroStatus.classList.remove('is-swapping');
      }, 180);
    }, 2400);
  }
}

/* --------------------------------------------------------------------------
   Hero tilt
   -------------------------------------------------------------------------- */

const sheetScene = $('.sheet-scene');
const sheetCard = $('.sheet-card');

if (sheetScene && sheetCard && !prefersReduced) {
  sheetScene.addEventListener('pointermove', (event) => {
    if (event.pointerType === 'touch') return;
    const rect = sheetScene.getBoundingClientRect();
    const x = (event.clientX - rect.left) / rect.width - 0.5;
    const y = (event.clientY - rect.top) / rect.height - 0.5;
    sheetCard.style.setProperty('--ry', (x * 9 - 10).toFixed(2) + 'deg');
    sheetCard.style.setProperty('--rx', (-y * 7 + 5).toFixed(2) + 'deg');
  });
  sheetScene.addEventListener('pointerleave', () => {
    sheetCard.style.setProperty('--ry', '-13deg');
    sheetCard.style.setProperty('--rx', '7deg');
  });
}

/* --------------------------------------------------------------------------
   Pipeline scroll story
   -------------------------------------------------------------------------- */

const pipeline = $('[data-pipeline]');
const pipelineTrack = $('.pipeline__track');
const pipelineSteps = $$('.pipeline__step');
const pipelinePanels = $$('.stage-panel');
const pipelineProgress = $('.pipeline__progress');
const pipelineCount = $('[data-pipeline-count]');
const pipelineMedia = window.matchMedia('(min-width: 981px)');

function setPipelineStep(index) {
  pipelineSteps.forEach((step, stepIndex) => {
    const active = stepIndex === index;
    step.classList.toggle('is-active', active);
    step.classList.toggle('is-done', stepIndex < index);
    if (active) step.setAttribute('aria-current', 'step');
    else step.removeAttribute('aria-current');
  });
  pipelinePanels.forEach((panel, panelIndex) => {
    panel.classList.toggle('is-active', panelIndex === index);
  });
  if (pipelineCount) {
    pipelineCount.textContent =
      String(index + 1).padStart(2, '0') + ' / ' + String(pipelineSteps.length).padStart(2, '0');
  }
}

if (pipeline && pipelineTrack && pipelineSteps.length) {
  let queued = false;

  const pipelineEnabled = () => pipelineMedia.matches && !prefersReduced;

  const updatePipeline = () => {
    queued = false;
    if (!pipelineEnabled()) return;
    const rect = pipelineTrack.getBoundingClientRect();
    const total = pipelineTrack.offsetHeight - window.innerHeight;
    if (total <= 0) return;
    const rawProgress = clamp(-rect.top / total, 0, 1);
    if (pipelineProgress) {
      pipelineProgress.style.setProperty('--pipeline-progress', rawProgress.toFixed(3));
    }
    const index = Math.min(pipelineSteps.length - 1, Math.floor(rawProgress * pipelineSteps.length));
    setPipelineStep(index);
  };

  window.addEventListener('scroll', () => {
    if (queued) return;
    queued = true;
    window.requestAnimationFrame(updatePipeline);
  }, { passive: true });

  pipelineSteps.forEach((step) => {
    step.addEventListener('click', () => {
      if (!pipelineEnabled()) return;
      const index = Number(step.dataset.step);
      if (!Number.isFinite(index)) return;
      const trackTop = window.scrollY + pipelineTrack.getBoundingClientRect().top;
      const total = pipelineTrack.offsetHeight - window.innerHeight;
      const target = trackTop + ((index + 0.08) / pipelineSteps.length) * total;
      window.scrollTo({ top: target, behavior: prefersReduced ? 'auto' : 'smooth' });
    });
  });

  updatePipeline();
}

/* --------------------------------------------------------------------------
   Feature tabs
   -------------------------------------------------------------------------- */

const featureTabs = $$('.feature-tab');
const featurePanels = $$('[data-feature-panel]');
const featurePill = $('.feature-tabs__pill');

function moveFeaturePill(activeTab) {
  if (!featurePill || !activeTab) return;
  featurePill.style.width = activeTab.offsetWidth + 'px';
  featurePill.style.transform = 'translateX(' + activeTab.offsetLeft + 'px)';
}

function setFeature(key, focus = false) {
  const activeTab = featureTabs.find((tab) => tab.dataset.feature === key);
  if (!activeTab) return;
  for (const tab of featureTabs) {
    const active = tab === activeTab;
    tab.classList.toggle('is-active', active);
    tab.setAttribute('aria-selected', active ? 'true' : 'false');
    tab.setAttribute('tabindex', active ? '0' : '-1');
    if (active && focus) tab.focus();
  }
  for (const panel of featurePanels) {
    const active = panel.dataset.featurePanel === key;
    panel.hidden = !active;
    panel.classList.toggle('is-active', active);
  }
  moveFeaturePill(activeTab);
}

const featureSection = $('#features');
const featureProgress = $('[data-feature-progress]');
let featureAuto = !prefersReduced;
let featureIndex = Math.max(0, featureTabs.findIndex((tab) => tab.classList.contains('is-active')));
let featureTimer = 0;
let featureVisible = false;
let featureHovered = false;

function stopFeatureAuto() {
  featureAuto = false;
  window.clearTimeout(featureTimer);
  featureTimer = 0;
  featureProgress?.classList.remove('is-running');
}

function pauseFeatureAuto() {
  window.clearTimeout(featureTimer);
  featureTimer = 0;
  featureProgress?.classList.remove('is-running');
}

function startFeatureAuto() {
  if (!featureAuto || !featureVisible || featureHovered || featureTimer) return;
  featureProgress?.classList.remove('is-running');
  void featureProgress?.offsetWidth;
  featureProgress?.classList.add('is-running');
  featureTimer = window.setTimeout(() => {
    featureTimer = 0;
    if (!featureAuto || !featureVisible) return;
    featureIndex = (featureIndex + 1) % featureTabs.length;
    setFeature(featureTabs[featureIndex].dataset.feature);
    startFeatureAuto();
  }, 8000);
}

if (featureTabs.length) {
  featureTabs.forEach((tab) => {
    if (!tab.classList.contains('is-active')) tab.setAttribute('tabindex', '-1');
  });
  featureTabs.forEach((tab, index) => {
    tab.addEventListener('click', () => {
      stopFeatureAuto();
      featureIndex = index;
      setFeature(tab.dataset.feature);
    });
    tab.addEventListener('keydown', (event) => {
      let next = null;
      if (event.key === 'ArrowRight') next = (index + 1) % featureTabs.length;
      if (event.key === 'ArrowLeft') next = (index - 1 + featureTabs.length) % featureTabs.length;
      if (event.key === 'Home') next = 0;
      if (event.key === 'End') next = featureTabs.length - 1;
      if (next === null) return;
      event.preventDefault();
      stopFeatureAuto();
      featureIndex = next;
      setFeature(featureTabs[next].dataset.feature, true);
    });
  });

  if (featureSection && !prefersReduced) {
    const featureObserver = new IntersectionObserver((entries) => {
      featureVisible = entries.some((entry) => entry.isIntersecting);
      if (featureVisible) startFeatureAuto();
      else pauseFeatureAuto();
    }, { threshold: 0.28 });
    featureObserver.observe(featureSection);

    const featureTabsBar = $('.feature-tabs');
    featureTabsBar?.addEventListener('pointerenter', () => {
      featureHovered = true;
      pauseFeatureAuto();
    });
    featureTabsBar?.addEventListener('pointerleave', () => {
      featureHovered = false;
      startFeatureAuto();
    });
    featureTabsBar?.addEventListener('focusin', () => {
      featureHovered = true;
      pauseFeatureAuto();
    });
    featureTabsBar?.addEventListener('focusout', () => {
      featureHovered = false;
      startFeatureAuto();
    });
  }

  window.requestAnimationFrame(() => moveFeaturePill(featureTabs.find((tab) => tab.classList.contains('is-active'))));
  window.addEventListener('resize', () => {
    moveFeaturePill(featureTabs.find((tab) => tab.classList.contains('is-active')));
  });
}

/* --------------------------------------------------------------------------
   Demo workbench
   -------------------------------------------------------------------------- */

const demoRoot = $('[data-demo]');

const inr = new Intl.NumberFormat('en-IN', { maximumFractionDigits: 0 });

function formatINR(value) {
  return '₹' + inr.format(Math.round(Number(value) || 0));
}

function countTo(element, target, prefix = '') {
  if (!element) return;
  const end = Math.max(0, Number(target) || 0);
  if (prefersReduced) {
    element.textContent = prefix + inr.format(end);
    return;
  }
  const start = performance.now();
  const duration = 850;
  const startValue = 0;
  const tick = (now) => {
    const t = clamp((now - start) / duration, 0, 1);
    const eased = 1 - Math.pow(1 - t, 3);
    element.textContent = prefix + inr.format(Math.round(startValue + (end - startValue) * eased));
    if (t < 1) window.requestAnimationFrame(tick);
  };
  window.requestAnimationFrame(tick);
}

async function loadDemoPayload(file) {
  const embedded = window.__GST_DEMO_DATA__;
  if (embedded && embedded[file]) return embedded[file];
  const response = await fetch(new URL('demo/' + file, document.baseURI));
  if (!response.ok) {
    throw new Error('Could not load demo/' + file + ' (HTTP ' + response.status + ').');
  }
  return response.json();
}

const DEMO_TYPES = {
  g1: {
    label: 'GSTR-1',
    file: 'sample-gstr1.json',
    returnsLabel: '1 return',
    title: 'GSTR-1 · April 2025',
    description: '29 sheets, invoice-level detail: B2B, B2CL, B2CS, credit notes, exports, HSN and reconciliation.',
    statLabel: 'Taxable',
    statValue: (workbook) => workbook.summary.totals.totalTaxable,
    load: (payload) => {
      const ret = normalizeGstr1Return(payload, { source: { jsonName: 'sample-gstr1.json' } });
      return ret ? [ret] : [];
    },
    build: (options) => buildGstr1Workbook(options),
    path: buildGstr1DownloadPath
  },
  g2b: {
    label: 'GSTR-2B',
    file: 'sample-gstr2b.json',
    returnsLabel: '1 return',
    title: 'GSTR-2B · April 2025',
    description: '19 sheets, purchase-side detail: ITC available, credit notes, ISD, imports, rejected documents and reconciliation.',
    statLabel: 'ITC available',
    statValue: (workbook) => workbook.summary.totals.itcAvailable,
    load: (payload) => {
      const ret = normalizeGstr2bReturn(payload, { source: { jsonName: 'sample-gstr2b.json' } });
      return ret ? [ret] : [];
    },
    build: (options) => buildGstr2bWorkbook(options),
    path: buildGstr2bDownloadPath
  },
  g3b: {
    label: 'GSTR-3B',
    file: 'sample-gstr3b.json',
    returnsLabel: '3 returns',
    title: 'GSTR-3B · Apr–Jun 2025',
    description: '14 sheets, three periods, negative-liability handling and a liability breakup. Generated locally with the same code path as the extension.',
    statLabel: 'Total paid',
    statValue: (workbook) => workbook.summary.totals.totalPaid,
    load: (payload) => (payload.returns || []).map((item) =>
      normalizeGstr3bReturn(item, { source: { jsonName: 'sample-gstr3b.json' } })
    ),
    build: (options) => buildGstr3bWorkbook(options),
    path: buildGstr3bDownloadPath
  }
};

if (demoRoot) {
  const demoBar = $('[data-demo-bar]');
  const demoStatus = $('[data-demo-status]');
  const demoError = $('[data-demo-error]');
  const demoRun = $('[data-demo-run]');
  const demoResult = $('[data-demo-result]');
  const demoDownload = $('[data-demo-download]');
  const demoReset = $('[data-demo-reset]');
  const demoSteps = new Map(
    $$('[data-demo-step]').map((step) => [step.dataset.demoStep, step])
  );
  const demoTabs = $$('[data-demo-type]');
  const demoTitle = $('[data-demo-title]');
  const demoDescription = $('[data-demo-description]');
  const demoFile = $('[data-demo-file]');
  const demoReturns = $('[data-demo-returns]');
  const demoStatLabel = $('[data-demo-stat-label]');
  const demoCodeBlocks = $$('[data-demo-code]');
  let demoBusy = false;
  let demoUrl = '';
  let currentDemoType = 'g1';
  let autoRun = false;

  const setDemoTabsDisabled = (disabled) => {
    for (const tab of demoTabs) tab.disabled = disabled;
  };

  const setDemoStatus = (text, className = '') => {
    if (!demoStatus) return;
    demoStatus.textContent = text;
    demoStatus.className = 'panel-status' + (className ? ' ' + className : '');
  };

  const setDemoProgress = (value) => {
    demoRoot.style.setProperty('--demo-progress', clamp(value, 0, 100) + '%');
    if (demoBar) demoBar.style.width = clamp(value, 0, 100) + '%';
  };

  const setDemoStep = (name, state) => {
    const step = demoSteps.get(name);
    if (!step) return;
    step.classList.remove('is-active', 'is-done');
    if (state) step.classList.add('is-' + state);
  };

  const resetDemo = () => {
    demoBusy = false;
    if (demoUrl) {
      URL.revokeObjectURL(demoUrl);
      demoUrl = '';
    }
    if (demoError) {
      demoError.hidden = true;
      demoError.textContent = '';
    }
    if (demoResult) demoResult.hidden = true;
    if (demoRun) {
      demoRun.hidden = false;
      demoRun.disabled = false;
    }
    if (demoDownload) {
      demoDownload.removeAttribute('href');
      demoDownload.removeAttribute('download');
    }
    $('[data-demo-sheets]')?.replaceChildren();
    for (const step of demoSteps.values()) step.classList.remove('is-active', 'is-done');
    setDemoProgress(0);
    setDemoStatus('Ready');
    setDemoTabsDisabled(false);
  };

  const failDemo = (message) => {
    setDemoStatus('Error', 'is-error');
    if (demoError) {
      demoError.hidden = false;
      demoError.textContent = message;
    }
    if (demoRun) demoRun.disabled = false;
    setDemoProgress(0);
  };

  const generateDemo = async () => {
    if (demoBusy) return;
    demoBusy = true;
    const config = DEMO_TYPES[currentDemoType];
    setDemoTabsDisabled(true);
    if (demoError) {
      demoError.hidden = true;
      demoError.textContent = '';
    }
    if (demoResult) demoResult.hidden = true;
    if (demoRun) {
      demoRun.disabled = true;
      demoRun.hidden = false;
    }
    for (const step of demoSteps.values()) step.classList.remove('is-active', 'is-done');
    setDemoStatus('Reading', 'is-busy');
    setDemoProgress(6);
    setDemoStep('read', 'active');

    try {
      await sleep(520);
      const payload = await loadDemoPayload(config.file);
      const returns = config.load(payload).filter(Boolean);
      if (!returns.length) {
        throw new Error('The sample file did not contain a readable ' + config.label + ' return.');
      }

      setDemoStep('read', 'done');
      setDemoStep('normalize', 'active');
      setDemoStatus('Normalising', 'is-busy');
      setDemoProgress(32);
      await sleep(560);

      const gstin = returns.find((ret) => ret.meta && ret.meta.gstin)?.meta.gstin || 'GSTIN';
      const periods = returns.map((ret) => ret.meta.period).filter(Boolean);
      const workbook = config.build({
        gstin,
        periods,
        returns,
        generatedAt: new Date(),
        application: 'GST Return Kit demo'
      });

      setDemoStep('normalize', 'done');
      setDemoStep('build', 'active');
      setDemoStatus('Building', 'is-busy');
      setDemoProgress(62);
      await sleep(560);

      const bytes = await buildXlsx(workbook);
      setDemoStep('build', 'done');
      setDemoStep('write', 'active');
      setDemoStatus('Packaging', 'is-busy');
      setDemoProgress(86);
      await sleep(420);

      if (demoUrl) URL.revokeObjectURL(demoUrl);
      demoUrl = URL.createObjectURL(new Blob([bytes], { type: xlsxMimeType() }));
      const filename = config.path({ gstin, periods }).split('/').pop();
      if (demoDownload) {
        demoDownload.href = demoUrl;
        demoDownload.download = filename;
      }

      const rows = workbook.sheets.reduce((sum, sheet) => sum + sheet.rows.length, 0);
      const sheetsElement = $('[data-demo-sheets]');
      if (sheetsElement) {
        sheetsElement.replaceChildren();
        const names = workbook.sheets.map((sheet) => sheet.name);
        names.slice(0, 8).forEach((name, index) => {
          const chip = document.createElement('span');
          chip.textContent = name;
          chip.style.setProperty('--i', index);
          sheetsElement.appendChild(chip);
        });
        if (names.length > 8) {
          const more = document.createElement('span');
          more.textContent = '+' + (names.length - 8) + ' more';
          more.style.setProperty('--i', 8);
          sheetsElement.appendChild(more);
        }
      }
      if (demoResult) {
        demoResult.hidden = false;
        window.requestAnimationFrame(() => {
          const rect = demoResult.getBoundingClientRect();
          if (rect.top > window.innerHeight - 140) {
            demoResult.scrollIntoView({
              behavior: prefersReduced ? 'auto' : 'smooth',
              block: 'nearest'
            });
          }
        });
      }
      if (demoStatLabel) demoStatLabel.textContent = config.statLabel;
      countTo($('[data-demo-stat="periods"]'), periods.length);
      countTo($('[data-demo-stat="sheets"]'), workbook.sheets.length);
      countTo($('[data-demo-stat="rows"]'), rows);
      countTo($('[data-demo-stat="value"]'), config.statValue(workbook), '₹');

      setDemoStep('write', 'done');
      setDemoProgress(100);
      setDemoStatus('Ready', 'is-done');
      if (demoRun) demoRun.hidden = true;
      setDemoTabsDisabled(false);
      demoBusy = false;
    } catch (error) {
      demoBusy = false;
      setDemoTabsDisabled(false);
      console.error('[GST Return Kit demo]', error);
      const detail = error && error.message ? error.message : 'Unknown error.';
      const hint = window.__GST_SINGLE_FILE__
        ? ' Check the browser console for the failing bundled script.'
        : location.protocol === 'file:'
          ? ' Open the page through start-demo.bat or a local server, not by double-clicking index.html.'
          : ' Check the browser console for the failing module or file.';
      failDemo(detail + hint);
    }
  };

  const selectDemoType = (type, { auto = true } = {}) => {
    if (!DEMO_TYPES[type] || demoBusy) return;
    currentDemoType = type;
    const config = DEMO_TYPES[type];

    demoTabs.forEach((tab) => {
      const active = tab.dataset.demoType === type;
      tab.classList.toggle('is-active', active);
      tab.setAttribute('aria-pressed', active ? 'true' : 'false');
    });

    if (demoTitle) demoTitle.textContent = config.title;
    if (demoDescription) demoDescription.textContent = config.description;
    if (demoFile) demoFile.textContent = config.file;
    if (demoReturns) demoReturns.textContent = config.returnsLabel;
    if (demoStatLabel) demoStatLabel.textContent = config.statLabel;
    for (const block of demoCodeBlocks) {
      block.hidden = block.dataset.demoCode !== type;
    }

    autoRun = true;
    resetDemo();
    if (auto) {
      window.setTimeout(() => {
        if (!demoBusy) generateDemo();
      }, 280);
    }
  };

  demoTabs.forEach((tab) => {
    tab.addEventListener('click', () => selectDemoType(tab.dataset.demoType));
  });

  demoRun?.addEventListener('click', () => {
    autoRun = true;
    generateDemo();
  });
  demoReset?.addEventListener('click', resetDemo);

  if (!prefersReduced && 'IntersectionObserver' in window) {
    const demoObserver = new IntersectionObserver((entries) => {
      if (autoRun) return;
      if (!entries.some((entry) => entry.isIntersecting)) return;
      autoRun = true;
      demoObserver.disconnect();
      window.setTimeout(() => {
        if (!demoBusy) generateDemo();
      }, 700);
    }, { threshold: 0.22, rootMargin: '0px 0px -8% 0px' });
    demoObserver.observe(demoRoot);
  }
}

/* --------------------------------------------------------------------------
   Copy to clipboard
   -------------------------------------------------------------------------- */

for (const button of $$('[data-copy]')) {
  button.addEventListener('click', async () => {
    const value = button.dataset.copy || '';
    const original = button.textContent;
    try {
      if (navigator.clipboard && window.isSecureContext) {
        await navigator.clipboard.writeText(value);
      } else {
        const area = document.createElement('textarea');
        area.value = value;
        area.setAttribute('readonly', '');
        area.style.position = 'fixed';
        area.style.opacity = '0';
        document.body.appendChild(area);
        area.select();
        document.execCommand('copy');
        area.remove();
      }
      button.textContent = 'Copied';
      window.setTimeout(() => {
        button.textContent = original;
      }, 1600);
    } catch {
      button.textContent = 'Copy failed';
      window.setTimeout(() => {
        button.textContent = original;
      }, 1600);
    }
  });
}

/* --------------------------------------------------------------------------
   Mobile menu
   -------------------------------------------------------------------------- */

const menu = $('#mobile-menu');
const menuOpen = $('[data-menu-open]');
const menuClose = $('[data-menu-close]');
let menuTimer = 0;

function focusableInMenu() {
  if (!menu) return [];
  return $$('a, button', menu).filter((element) => !element.hasAttribute('disabled'));
}

function openMenu() {
  if (!menu || !menuOpen) return;
  window.clearTimeout(menuTimer);
  menu.hidden = false;
  document.body.style.overflow = 'hidden';
  menuOpen.setAttribute('aria-expanded', 'true');
  window.requestAnimationFrame(() => menu.classList.add('is-open'));
  window.setTimeout(() => {
    const first = focusableInMenu()[0];
    first?.focus();
  }, 80);
}

function closeMenu() {
  if (!menu || !menuOpen) return;
  menu.classList.remove('is-open');
  menuOpen.setAttribute('aria-expanded', 'false');
  document.body.style.overflow = '';
  menuTimer = window.setTimeout(() => {
    menu.hidden = true;
  }, 360);
  try {
    menuOpen.focus({ preventScroll: true });
  } catch {
    menuOpen.focus();
  }
}

menuOpen?.addEventListener('click', openMenu);
menuClose?.addEventListener('click', closeMenu);
$$('#mobile-menu a').forEach((link) => link.addEventListener('click', closeMenu));

document.addEventListener('keydown', (event) => {
  if (menu?.hidden) return;
  if (event.key === 'Escape') {
    event.preventDefault();
    closeMenu();
    return;
  }
  if (event.key !== 'Tab') return;
  const items = focusableInMenu();
  if (!items.length) return;
  const first = items[0];
  const last = items[items.length - 1];
  if (event.shiftKey && document.activeElement === first) {
    event.preventDefault();
    last.focus();
  } else if (!event.shiftKey && document.activeElement === last) {
    event.preventDefault();
    first.focus();
  }
});

window.addEventListener('pagehide', () => {
  // The demo blob is page-scoped; release it explicitly.
  const link = $('[data-demo-download]');
  link?.removeAttribute('href');
});
