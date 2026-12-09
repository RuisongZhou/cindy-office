'use strict';
// Office plugin settings: shows Microsoft Office, bundled OfficeCLI, and PDF engine status.

(() => {
  const TEXT = {
    en: {
      lead: 'Local engines',
      msDesc: 'Preferred on macOS and Windows for native rendering, conversion, and Excel recalculation.',
      msMissing: 'Not installed — using bundled OfficeCLI for modern .docx, .xlsx and .pptx.',
      msOtherOs: 'macOS and Windows only — using bundled OfficeCLI.',
      appMissing: 'Not installed',
      appBusy: (version, reason) => `${version} · unavailable: ${reason}`,
      ocDesc: 'Bundled engine for reading, editing, checking, templates, and fallback rendering.',
      ocBundled: 'Bundled with plugin',
      ocSystem: 'System binary',
      ocMissing: 'Bundled OfficeCLI binary is missing for this platform. Reinstall the Office plugin.',
      version: 'Version', source: 'Source',
      notInstalled: 'Not installed',
      unavailable: 'Unavailable',
      checkFailed: 'Check failed',
      installed: (v) => (v ? `Installed · ${v}` : 'Installed'),
      ready: (v) => (v ? `Ready · ${v}` : 'Ready'),
      refresh: 'Check again',
      project: 'OfficeCLI project',
      pdfDesc: 'Optional Poppler or macOS QuickLook for rasterizing PDF pages.',
      pdfReady: (name) => `Ready · ${name}`,
      popplerOk: (v) => `Installed · ${v || 'unknown'}`,
      popplerMissing: 'Not installed (optional)',
      failed: 'Operation failed.',
      unreachable: 'Office plugin unavailable.',
      loading: 'Checking…', connecting: 'Starting Office plugin…',
    },
    zh: {
      lead: '本地引擎',
      msDesc: '在 macOS 与 Windows 上优先用于原生渲染、格式转换与 Excel 公式重算。',
      msMissing: '未安装，现代 .docx/.xlsx/.pptx 将自动使用内置 OfficeCLI。',
      msOtherOs: '仅支持 macOS 与 Windows，当前使用内置 OfficeCLI。',
      appMissing: '未安装',
      appBusy: (version, reason) => `${version} · 暂不可用：${reason}`,
      ocDesc: '随插件内置，提供结构读写、精确编辑、文档检查、模板填充及无 Office 时的渲染与重算。',
      ocBundled: '随插件内置',
      ocSystem: '系统已安装',
      ocMissing: '当前平台缺少内置 OfficeCLI，请重新安装 Office 插件。',
      version: '版本', source: '来源',
      notInstalled: '未安装',
      unavailable: '不可用',
      checkFailed: '检测失败',
      installed: (v) => (v ? `已安装 · ${v}` : '已安装'),
      ready: (v) => (v ? `已就绪 · ${v}` : '已就绪'),
      refresh: '重新检测',
      project: 'OfficeCLI 项目主页',
      pdfDesc: '用于 PDF 页面渲染（优先 Poppler，macOS 自动回退 QuickLook）。',
      pdfReady: (name) => `已就绪 · ${name}`,
      popplerOk: (v) => `已安装 · ${v || '版本未知'}`,
      popplerMissing: '未安装（可选）',
      failed: '操作失败。',
      unreachable: 'Office 插件无响应。',
      loading: '检测中…', connecting: '正在启动 Office 插件…',
    },
  };

  const $ = (id) => document.getElementById(id);
  const channel = new BroadcastChannel('office-kit-settings');
  const pending = new Map();
  let t = TEXT.en;
  let lang = 'en';
  let engines = null;
  let fresh = false;
  let refreshing = false;
  let connecting = false;
  let loadFailed = false;
  let statusText = '';
  let statusTone = '';

  const CACHE_KEY = 'office-kit-settings-v4';
  function readCache() {
    try {
      const cached = JSON.parse(localStorage.getItem(CACHE_KEY) || 'null');
      if (cached && typeof cached === 'object') { engines = cached.engines || null; }
    } catch { /* no storage */ }
  }
  function writeCache() {
    try { localStorage.setItem(CACHE_KEY, JSON.stringify({ engines })); } catch { /* no storage */ }
  }

  channel.onmessage = (event) => {
    const m = event.data;
    if (!m || m.to !== 'page') return;
    if (m.type === 'locale') { loadLocale().then(() => { render(); loadEngines(false); }); return; }
    const entry = m.reqId && pending.get(m.reqId);
    if (!entry) return;
    if (m.type === 'ack') { entry.acked = true; return; }
    if (m.type === 'result') {
      pending.delete(m.reqId);
      clearInterval(entry.timer);
      if (m.ok) entry.resolve(m.data); else entry.reject(new Error(m.message || t.failed));
    }
  };

  function ask(op, fields) {
    const reqId = (crypto.randomUUID && crypto.randomUUID()) || `${Date.now()}-${Math.random().toString(36).slice(2)}`;
    const message = Object.assign({ to: 'brain', reqId, op }, fields || {});
    return new Promise((resolve, reject) => {
      const entry = { resolve, reject, acked: false, started: Date.now() };
      pending.set(reqId, entry);
      const post = () => { if (!entry.acked && pending.has(reqId)) channel.postMessage(message); };
      fetch('/wake').catch(() => null).then(post);
      entry.timer = setInterval(() => {
        const age = Date.now() - entry.started;
        if (!entry.acked && age > 20000) { clearInterval(entry.timer); pending.delete(reqId); reject(new Error(t.unreachable)); }
        else if (entry.acked && age > 120000) { clearInterval(entry.timer); pending.delete(reqId); reject(new Error(t.failed)); }
        else if (!entry.acked) fetch('/wake').catch(() => null).then(post);
      }, 1500);
    });
  }

  async function loadLocale() {
    try {
      const reply = await (await fetch('/app-context')).json();
      const locale = String((reply.context && (reply.context.uiLocale || reply.context.locale)) || 'en');
      lang = locale === 'zh-CN' ? 'zh' : 'en';
    } catch { lang = 'en'; }
    t = TEXT[lang];
    document.documentElement.lang = lang === 'zh' ? 'zh-CN' : 'en';
  }

  const setBadge = (el, text, tone) => { el.textContent = text; if (tone) el.dataset.tone = tone; else delete el.dataset.tone; };

  function renderOffice() {
    const office = engines && engines.office;
    const hint = $('ms-hint');
    if (!office) {
      if (loadFailed && !refreshing) setBadge($('ms-badge'), t.checkFailed, 'error');
      else setBadge($('ms-badge'), t.loading);
      $('ms-facts').hidden = true;
      hint.hidden = true;
      return;
    }
    const apps = office.apps || {};
    const installedApps = ['word', 'excel', 'powerpoint'].map((k) => apps[k]).filter((a) => a && a.installed);
    const featured = installedApps.find((a) => a.version) || installedApps[0] || null;
    setBadge($('ms-badge'), featured ? t.installed(featured.version || '') : t.notInstalled, featured ? 'success' : '');
    $('ms-facts').hidden = !featured;
    for (const key of ['word', 'excel', 'powerpoint']) {
      const app = apps[key] || {};
      $(`ms-${key}`).textContent = !app.installed ? t.appMissing : app.notResponding ? t.appBusy(app.version || '', app.notResponding) : (app.version || '—');
    }
    hint.hidden = Boolean(featured);
    const supportedOs = !engines.platform || engines.platform === 'darwin' || engines.platform === 'win32';
    hint.textContent = supportedOs ? t.msMissing : t.msOtherOs;
  }

  function render() {
    $('lead').textContent = t.lead;
    $('refresh').title = t.refresh;
    $('refresh').setAttribute('aria-label', t.refresh);
    $('ms-desc').textContent = t.msDesc;
    $('oc-desc').textContent = t.ocDesc;
    $('oc-label-version').textContent = t.version;
    $('oc-label-source').textContent = t.source;
    $('pdf-desc').textContent = t.pdfDesc;

    const foot = $('oc-foot');
    foot.replaceChildren();
    const link = document.createElement('a');
    link.href = 'https://github.com/iOfficeAI/OfficeCLI';
    link.textContent = `${t.project} ↗`;
    foot.append(link);

    const oc = engines && engines.officecli;
    const available = Boolean(oc && oc.available);
    if (!engines) {
      if (loadFailed && !refreshing) setBadge($('oc-badge'), t.checkFailed, 'error');
      else setBadge($('oc-badge'), t.loading);
    } else if (available) setBadge($('oc-badge'), t.ready(oc.version || ''), 'success');
    else setBadge($('oc-badge'), t.unavailable, 'error');
    $('oc-facts').hidden = !available;
    if (available) {
      $('oc-version').textContent = oc.version || '—';
      $('oc-source').textContent = oc.source === 'bundled' ? t.ocBundled : t.ocSystem;
    }
    $('oc-hint').hidden = !engines || available;
    $('oc-hint').textContent = t.ocMissing;

    $('refresh').disabled = refreshing;
    $('refresh').classList.toggle('spinning', refreshing);
    $('global-status').textContent = statusText || (connecting ? t.connecting : '');
    if (statusTone) $('global-status').dataset.tone = statusTone; else delete $('global-status').dataset.tone;

    renderOffice();
    if (!engines) {
      if (loadFailed && !refreshing) {
        setBadge($('pdf-badge'), t.checkFailed, 'error');
        $('pp-state').textContent = '—';
      } else {
        setBadge($('pdf-badge'), t.loading);
        $('pp-state').textContent = t.loading;
      }
      return;
    }
    const pp = engines.poppler || {};
    const ql = Boolean(engines.quicklook);
    if (pp.available) setBadge($('pdf-badge'), t.pdfReady('Poppler'), 'success');
    else if (ql) setBadge($('pdf-badge'), t.pdfReady('QuickLook'), 'success');
    else setBadge($('pdf-badge'), t.notInstalled);
    $('pp-state').textContent = pp.available ? t.popplerOk(pp.version) : t.popplerMissing;
  }

  const isTransientSwitch = (err) => /切换版本|switching version|WORKER_UNAVAILABLE/i.test(String(err && err.message || ''));
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  async function loadEngines(force) {
    if (refreshing) return;
    refreshing = true;
    loadFailed = false;
    $('refresh').disabled = true;
    $('refresh').classList.add('spinning');
    let lastError = null;
    for (let attempt = 0; attempt < 3; attempt += 1) {
      try {
        const status = await ask('engines', { refresh: force });
        engines = {
          platform: status.platform,
          office: status.microsoftOffice,
          officecli: status.officecli,
          poppler: status.poppler,
          quicklook: status.quicklook,
        };
        fresh = true;
        loadFailed = false;
        statusText = ''; statusTone = '';
        writeCache();
        lastError = null;
        break;
      } catch (error) {
        lastError = error;
        if (attempt < 2 && isTransientSwitch(error)) {
          await sleep(1500 * (attempt + 1));
          continue;
        }
        break;
      }
    }
    if (lastError) {
      loadFailed = true;
      statusText = lastError.message;
      statusTone = 'error';
    }
    refreshing = false;
    connecting = false;
    await localeLoaded;
    render();
  }

  $('refresh').onclick = () => {
    statusText = '';
    statusTone = '';
    loadEngines(true);
  };

  readCache();
  const localeLoaded = loadLocale().then(render);
  loadEngines(false);
  setTimeout(() => { if (!fresh) { connecting = true; render(); } }, 1200);
})();
