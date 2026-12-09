'use strict';
// Office plugin settings: shows which engines the plugin found on this computer.
// The OfficeCLI setup action copies instructions for the user's Agent.
// The page shows the last known state at once and asks the plugin for a fresh one.

(() => {
  const TEXT = {
    en: {
      lead: 'Local engines',
      ocDesc: 'Structured reading, path-based editing, checks and template filling (Apache-2.0, install separately).',
      version: 'Version', path: 'Location',
      notInstalled: 'Not installed', installed: (v) => (v ? `Installed · ${v}` : 'Installed'),
      refresh: 'Check again',
      howtoLead: 'Paste the prompt into an Agent chat on the computer running the Office plugin. Check again after installation.',
      copyPrompt: 'Copy install prompt',
      copied: 'Prompt copied.',
      copyFailed: 'Select and copy the prompt below.',
      installPrompt: 'Please install OfficeCLI for the current user on the computer running my Cindy Office plugin. Read the official installation instructions at https://officecli.ai/SKILL.md (for example, curl -fsSL https://officecli.ai/SKILL.md), then follow the Install section for this OS. Use the default per-user location so Cindy can find it after installation (~/.local/bin on macOS or Linux, or %LOCALAPPDATA%\\OfficeCLI on Windows). Verify with officecli --version or by calling the executable at its full path, and tell me its version and location. I will then click Check again in the Office settings.',
      guide: 'Install guide',
      project: 'Project page',
      loDesc: 'Fallback renderer and converter for OpenDocument, CSV, or when Microsoft Office is unavailable.',
      loMissing: 'Install LibreOffice to render and convert: ',
      loMissingOptional: 'Optional with Microsoft Office (needed for OpenDocument / CSV): ',
      msDesc: 'Preferred for rendering, preview, PDF export, legacy conversion and formula recalculation.',
      msFoot: 'Runs in background on copies with macros disabled; quits after 2 idle minutes.',
      msMissing: 'Not installed — using LibreOffice instead.',
      msOtherOs: 'macOS only for now — using LibreOffice on this system.',
      appMissing: 'Not installed',
      appBusy: (version, reason) => `${version} · unavailable: ${reason}`,
      loLink: 'Download LibreOffice',
      popplerOk: (v) => `Installed · ${v || 'unknown'}`,
      popplerMissing: 'Not installed (optional) — brew install poppler',
      failed: 'Operation failed.',
      unreachable: 'Office plugin is not responding.',
      loading: 'Checking…', connecting: 'Starting Office plugin…',
    },
    zh: {
      lead: '本地引擎',
      ocDesc: '用于结构读取、精确编辑、文档检查和模板填充（开源项目，需自行安装）。',
      version: '版本', path: '路径',
      notInstalled: '未安装', installed: (v) => (v ? `已安装 · ${v}` : '已安装'),
      refresh: '重新检测',
      howtoLead: '把提示词粘贴到运行 Office 插件那台电脑上的 Agent 对话中，装好后点「重新检测」。',
      copyPrompt: '复制安装提示词',
      copied: '已复制提示词。',
      copyFailed: '请选中并复制下方提示词。',
      installPrompt: '请在运行我的 Cindy Office 插件的这台电脑上，为当前用户安装 OfficeCLI。先读取官方安装说明 https://officecli.ai/SKILL.md（例如执行 curl -fsSL https://officecli.ai/SKILL.md），再按 Install 小节中适用于当前系统的步骤安装。请使用官方默认的用户安装位置，方便 Cindy 检测（macOS 或 Linux 为 ~/.local/bin，Windows 为 %LOCALAPPDATA%\\OfficeCLI）。安装后运行 officecli --version，或通过可执行文件的完整路径验证，并告诉我版本和安装位置。完成后我会回 Office 设置页点「重新检测」。',
      guide: '安装说明',
      project: '项目主页',
      loDesc: '用于未装 Microsoft Office 时，或处理 OpenDocument、CSV 等格式。',
      loMissing: '安装 LibreOffice 以启用渲染与转换：',
      loMissingOptional: '已有 Microsoft Office，仅 OpenDocument / CSV 需要：',
      msDesc: '优先用于渲染、预览、导出 PDF、旧格式转换与公式重算。',
      msFoot: '仅在后台处理副本并禁用宏，空闲两分钟后自动退出。',
      msMissing: '未安装，将使用 LibreOffice。',
      msOtherOs: '目前仅 macOS 支持调用，当前系统使用 LibreOffice。',
      appMissing: '未安装',
      appBusy: (version, reason) => `${version} · 暂不可用：${reason}`,
      loLink: '下载 LibreOffice',
      popplerOk: (v) => `已安装 · ${v || '版本未知'}`,
      popplerMissing: '未安装（可选）· brew install poppler',
      failed: '操作失败。',
      unreachable: 'Office 插件无响应，请确认已启用。',
      loading: '检测中…', connecting: '正在启动 Office 插件…',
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
  let copyFeedback = '';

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

  function renderInstallPrompt() {
    $('oc-howto-lead').textContent = t.howtoLead;
    $('oc-copy').textContent = t.copyPrompt;
    $('oc-refresh').textContent = t.refresh;
    $('oc-refresh').disabled = refreshing;
    $('oc-copy-status').textContent = t[copyFeedback] || '';
    const prompt = $('oc-prompt');
    prompt.setAttribute('aria-label', t.copyPrompt);
    prompt.value = t.installPrompt;
    prompt.hidden = copyFeedback !== 'copyFailed';
  }

  async function copyInstallPrompt() {
    const prompt = $('oc-prompt');
    try {
      await navigator.clipboard.writeText(t.installPrompt);
      copyFeedback = 'copied';
    } catch {
      prompt.hidden = false;
      prompt.focus();
      prompt.select();
      let copied = false;
      try { copied = document.execCommand('copy'); } catch { /* offer the selected text */ }
      copyFeedback = copied ? 'copied' : 'copyFailed';
      if (copied) $('oc-copy').focus();
    }
    renderInstallPrompt();
  }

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
    renderInstallPrompt();
    $('refresh').disabled = refreshing;
    $('refresh').classList.toggle('spinning', refreshing);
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
    if (refreshing) return;
    refreshing = true;
    $('refresh').disabled = true;
    $('oc-refresh').disabled = true;
    $('refresh').classList.add('spinning');
    try {
      const status = await ask('engines', { refresh: force });
      engines = { platform: status.platform, office: status.microsoftOffice, libreoffice: status.libreoffice, poppler: status.poppler, officecli: status.officecli };
      fresh = true;
      statusText = ''; statusTone = '';
      writeCache();
    } catch (error) {
      statusText = error.message;
      statusTone = 'error';
    }
    refreshing = false;
    connecting = false;
    await localeLoaded;
    render();
  }

  $('refresh').onclick = $('oc-refresh').onclick = () => {
    statusText = '';
    statusTone = '';
    copyFeedback = '';
    loadEngines(true);
  };
  $('oc-copy').onclick = copyInstallPrompt;

  // Show the last known state at once; the plugin may need a few seconds to start.
  readCache();
  const localeLoaded = loadLocale().then(render);
  loadEngines(false);
  setTimeout(() => { if (!fresh) { connecting = true; render(); } }, 1200);
})();
