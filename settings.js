'use strict';
// Office plugin settings: shows which engines the plugin found on this computer.
// It never downloads or installs anything; for OfficeCLI it explains how to install it yourself.
// The page shows the last known state at once and asks the plugin for a fresh one.

(() => {
  const TEXT = {
    en: {
      lead: 'Engines used by the Office tools on this computer.',
      ocDesc: 'Lets the AI read document structure, edit by path, check for problems and fill templates — no Python needed. Open source by iOfficeAI (Apache-2.0). Optional: this plugin does not download or install it, so install it yourself.',
      version: 'Version', path: 'Location',
      notInstalled: 'Not installed', installed: (v) => `Installed · ${v}`,
      refresh: 'Check again',
      howtoLead: 'Not found on this computer. Install it with one of these commands, then press the refresh button above:',
      howtoCmds: 'macOS / Linux (Homebrew):  brew install officecli\nWindows (Scoop):  scoop install officecli\nAny system (npm):  npm install -g @officecli/officecli',
      guide: 'Full install guide',
      project: 'Project page',
      loDesc: 'Used when Microsoft Office is not installed, cannot open a file (OpenDocument, CSV…) or does not respond.',
      loMissing: 'Install LibreOffice to render, convert and preview: ',
      loMissingOptional: 'Not needed while Microsoft Office is installed, except for OpenDocument and CSV files: ',
      msDesc: 'Used first to render pages, preview, export PDF, convert doc/xls/ppt and recalculate formulas, so results look exactly as they do in Office.',
      msFoot: 'The first time each app is used, macOS asks whether Cindy may control it. The plugin works on copies in the background with macros disabled, and quits apps it opened after two idle minutes.',
      msMissing: 'Not installed — LibreOffice is used instead, and layout can differ from Office.',
      msOtherOs: 'Microsoft Office is used on macOS only for now; this computer uses LibreOffice.',
      appMissing: 'Not installed',
      appBusy: (version, reason) => `${version} · not usable just now: ${reason}`,
      loLink: 'download LibreOffice',
      popplerOk: (v) => `Installed · ${v || 'unknown version'} — sharper, faster PDF pages`,
      popplerMissing: 'Not installed (optional) — macOS: brew install poppler · Linux: poppler-utils',
      failed: 'The operation failed.',
      unreachable: 'The Office plugin is not responding. Make sure it is enabled.',
      loading: 'Loading…', connecting: 'Starting the Office plugin…',
    },
    zh: {
      lead: 'Office 工具在这台电脑上用到的引擎。',
      ocDesc: '让 AI 不依赖 Python 就能读取文档结构、按路径编辑、检查问题、填充模板。iOfficeAI 开源项目（Apache-2.0）。可选组件：本插件不会下载或安装它，请自行安装。',
      version: '版本', path: '位置',
      notInstalled: '未安装', installed: (v) => `已安装 · ${v}`,
      refresh: '重新检测',
      howtoLead: '这台电脑上没有找到。用下面任意一条命令安装，然后点上方的刷新按钮：',
      howtoCmds: 'macOS / Linux（Homebrew）：brew install officecli\nWindows（Scoop）：scoop install officecli\n任意系统（npm）：npm install -g @officecli/officecli',
      guide: '完整安装说明',
      project: '项目主页',
      loDesc: '没有 Microsoft Office、Office 打不开的格式（OpenDocument、CSV 等）或 Office 没有响应时使用。',
      loMissing: '装上 LibreOffice 才能渲染、转换和预览：',
      loMissingOptional: '已有 Microsoft Office，可以不装；只有 OpenDocument 和 CSV 文件需要它：',
      msDesc: '渲染页面、侧栏预览、导出 PDF、转换 doc/xls/ppt 和重算公式都优先用它，效果和在 Office 里打开一致。',
      msFoot: '每个应用第一次使用时，macOS 会询问是否允许 Cindy 控制它。插件只处理文件副本，在后台进行，宏一律禁用；插件打开的应用空闲两分钟后自动退出。',
      msMissing: '未安装——改用 LibreOffice，版式可能和 Office 有差别。',
      msOtherOs: '目前只在 macOS 上调用 Microsoft Office；这台电脑使用 LibreOffice。',
      appMissing: '未安装',
      appBusy: (version, reason) => `${version} · 暂时用不了：${reason}`,
      loLink: '下载 LibreOffice',
      popplerOk: (v) => `已安装 · ${v || '版本未知'}，PDF 页面更清晰更快`,
      popplerMissing: '未安装（可选）——macOS：brew install poppler · Linux：poppler-utils',
      failed: '操作失败。',
      unreachable: 'Office 插件没有响应，请确认它已启用。',
      loading: '读取中…', connecting: '正在启动 Office 插件…',
    },
  };

  const $ = (id) => document.getElementById(id);
  const channel = new BroadcastChannel('office-kit-settings');
  const pending = new Map();
  let t = TEXT.en;
  let lang = 'en';
  let engines = null;        // LibreOffice and Poppler
  let fresh = false;         // engines came from the plugin in this visit (not from the cache)
  let refreshing = false;
  let connecting = false;    // the plugin is slow to answer the first request
  let statusText = '';
  let statusTone = '';

  const GUIDE_EN = 'https://github.com/RuisongZhou/cindy-office/blob/main/docs/officecli-install.md';
  const GUIDE_ZH = 'https://github.com/RuisongZhou/cindy-office/blob/main/docs/officecli-install.zh-CN.md';
  const CACHE_KEY = 'office-kit-settings-v3';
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
      }, 800);
    });
  }

  async function loadLocale() {
    try {
      const reply = await (await fetch('/app-context')).json();
      const locale = String((reply.context && (reply.context.uiLocale || reply.context.locale)) || 'en');
      lang = locale === 'zh-CN' ? 'zh' : 'en'; // only Simplified Chinese is translated
    } catch { lang = 'en'; }
    t = TEXT[lang];
    document.documentElement.lang = lang === 'zh' ? 'zh-CN' : 'en';
  }

    const setBadge = (el, text, tone) => { el.textContent = text; if (tone) el.dataset.tone = tone; else delete el.dataset.tone; };

  function render() {
    $('lead').textContent = t.lead;
    $('refresh').title = t.refresh;
    $('refresh').setAttribute('aria-label', t.refresh);
    $('oc-desc').textContent = t.ocDesc;
    $('oc-label-version').textContent = t.version;
    $('oc-label-path').textContent = t.path;
    $('lo-label-version').textContent = t.version;
    $('lo-label-path').textContent = t.path;
    $('lo-desc').textContent = t.loDesc;
    $('ms-desc').textContent = t.msDesc;
    $('ms-foot').textContent = t.msFoot;
    const foot = $('oc-foot');
    foot.replaceChildren();
    for (const [label, href] of [[t.guide, lang === 'zh' ? GUIDE_ZH : GUIDE_EN], [t.project, 'https://github.com/iOfficeAI/OfficeCLI']]) {
      const link = document.createElement('a');
      link.href = href;
      link.textContent = `${label} ↗`;
      if (foot.childNodes.length) foot.append(document.createTextNode(' · '));
      foot.append(link);
    }

    const oc = engines && engines.officecli;
    const installed = Boolean(oc && oc.available);
    if (!engines) setBadge($('oc-badge'), t.loading);
    else if (installed) setBadge($('oc-badge'), t.installed(oc.version || ''), 'success');
    else setBadge($('oc-badge'), t.notInstalled);
    $('oc-facts').hidden = !installed;
    if (installed) {
      $('oc-version').textContent = oc.version || '—';
      $('oc-path').textContent = oc.path || '—';
    }
    $('oc-howto').hidden = !engines || installed;
    $('oc-howto-lead').textContent = t.howtoLead;
    $('oc-cmds').textContent = t.howtoCmds;
    $('refresh').disabled = refreshing;
    $('oc-status').textContent = statusText || (connecting ? t.connecting : '');
    if (statusTone) $('oc-status').dataset.tone = statusTone; else delete $('oc-status').dataset.tone;
    renderEngines();
  }

  function renderOffice() {
    const office = engines && engines.office;
    const hint = $('ms-hint');
    if (!office) { setBadge($('ms-badge'), t.loading); $('ms-facts').hidden = true; hint.hidden = true; return; }
    const apps = office.apps || {};
    const first = ['word', 'excel', 'powerpoint'].map((k) => apps[k]).find((a) => a && a.installed);
    setBadge($('ms-badge'), first ? t.installed(first.version || '') : t.notInstalled, first ? 'success' : '');
    $('ms-facts').hidden = !first;
    for (const key of ['word', 'excel', 'powerpoint']) {
      const app = apps[key] || {};
      $(`ms-${key}`).textContent = !app.installed ? t.appMissing : app.notResponding ? t.appBusy(app.version || '', app.notResponding) : (app.version || '—');
    }
    hint.hidden = Boolean(first);
    hint.textContent = engines.platform && engines.platform !== 'darwin' ? t.msOtherOs : t.msMissing;
  }

  function renderEngines() {
    renderOffice();
    if (!engines) { setBadge($('lo-badge'), t.loading); $('pp-state').textContent = t.loading; return; }
    const lo = engines.libreoffice || {};
    const officeReady = Boolean(engines.office && engines.office.available);
    setBadge($('lo-badge'), lo.available ? t.installed(lo.version || '') : t.notInstalled, lo.available ? 'success' : officeReady ? '' : 'error');
    $('lo-facts').hidden = !lo.available;
    if (lo.available) { $('lo-version').textContent = lo.version || '—'; $('lo-path').textContent = lo.path || '—'; }
    const hint = $('lo-hint');
    hint.hidden = Boolean(lo.available);
    if (!lo.available) {
      hint.replaceChildren(document.createTextNode(officeReady ? t.loMissingOptional : t.loMissing));
      const a = document.createElement('a');
      a.href = 'https://www.libreoffice.org/download/download-libreoffice/';
      a.textContent = `${t.loLink} ↗`;
      hint.append(a);
      if (lo.install) hint.append(document.createTextNode(` · ${lo.install}`));
    }
    const pp = engines.poppler || {};
    $('pp-state').textContent = pp.available ? t.popplerOk(pp.version) : t.popplerMissing;
  }

  async function loadEngines(force) {
    refreshing = true;
    try {
      const status = await ask('engines', { refresh: force });
      engines = { platform: status.platform, office: status.microsoftOffice, libreoffice: status.libreoffice, poppler: status.poppler, officecli: status.officecli };
      fresh = true;
      statusText = ''; statusTone = '';
      writeCache();
    } catch (error) {
      if (!fresh) { statusText = error.message; statusTone = 'error'; }
    }
    refreshing = false;
    connecting = false;
    await localeLoaded;
    render();
  }

  $('refresh').onclick = () => { statusText = ''; statusTone = ''; loadEngines(true); };

  // Show the last known state at once; the plugin may need a few seconds to start.
  readCache();
  const localeLoaded = loadLocale().then(render);
  loadEngines(false);
  setTimeout(() => { if (!fresh) { connecting = true; render(); } }, 1200);
})();
