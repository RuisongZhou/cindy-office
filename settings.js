'use strict';
// Office plugin settings: shows Microsoft Office, OfficeCLI (bundled, or one the user installed and
// picks here after a check) and PDF engine status.

(() => {
  const TEXT = {
    en: {
      lead: 'Local engines',
      msDesc: 'Preferred on macOS and Windows for native rendering, conversion, and Excel recalculation.',
      msMissing: 'Not installed — using bundled OfficeCLI for modern .docx, .xlsx and .pptx.',
      msOtherOs: 'macOS and Windows only — using bundled OfficeCLI.',
      msOtherOsOwn: 'macOS and Windows only — files are handled by OfficeCLI (see below).',
      msMissingOwn: 'Not installed — modern .docx, .xlsx and .pptx are handled by OfficeCLI (see below).',
      appMissing: 'Not installed',
      appBusy: (version, reason) => `${version} · unavailable: ${reason}`,
      ocDesc: 'Reads, edits, checks and fills Word, Excel and PowerPoint files, and draws them when Microsoft Office is not installed.',
      ocBundled: 'Bundled with plugin',
      ocBundledEmulated: 'Bundled with plugin (x64 build, emulated)',
      ocSystem: 'Found on this computer',
      ocCustom: 'Chosen by you',
      ocMissing: 'The bundled OfficeCLI is missing. Reinstall the Office plugin, or choose an OfficeCLI you installed below.',
      ocOwnMissing: (os, asset) => `OfficeCLI is not bundled for ${os}. Download ${asset} from the OfficeCLI release page, then choose it below and click Check and use.`,
      ocProblem: (path, problem) => `The OfficeCLI you chose (${path}) cannot be used now: ${problem}`,
      ownTitle: 'Use an OfficeCLI you installed',
      ownDesc: (min) => `Optional. The plugin checks it first: OfficeCLI ${min} or later, able to create, edit, read and draw a test slide. Leave it on automatic to use the bundled one.`,
      ownPlaceholder: (asset) => `Full path, e.g. ${asset}`,
      ownFound: 'Found on this computer:',
      check: 'Check and use',
      checking: 'Checking…',
      reset: 'Back to automatic',
      chosenOk: (v) => `Checked: OfficeCLI ${v} is used from now on.`,
      resetDone: 'Back to automatic.',
      stepNames: { path: 'File can be run', version: 'Version', run: 'Creates, edits, reads and draws a test slide', 'run-create': 'Creates a test deck', 'run-edit': 'Adds a slide', 'run-read': 'Reads it back', 'run-draw': 'Draws the slide' },
      releases: 'OfficeCLI releases',
      version: 'Version', source: 'Source', path: 'Path',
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
      msOtherOsOwn: '仅支持 macOS 与 Windows，文件由 OfficeCLI 处理（见下方）。',
      msMissingOwn: '未安装，现代 .docx/.xlsx/.pptx 由 OfficeCLI 处理（见下方）。',
      appMissing: '未安装',
      appBusy: (version, reason) => `${version} · 暂不可用：${reason}`,
      ocDesc: '负责读取、修改、检查和填充 Word、Excel、PowerPoint 文件，没有 Microsoft Office 时也由它来画页面。',
      ocBundled: '随插件内置',
      ocBundledEmulated: '随插件内置（x64 版，模拟运行）',
      ocSystem: '本机已安装',
      ocCustom: '你选择的',
      ocMissing: '内置的 OfficeCLI 不见了。请重新安装 Office 插件，或在下方选择你自己安装的 OfficeCLI。',
      ocOwnMissing: (os, asset) => `插件没有为 ${os} 内置 OfficeCLI。请从 OfficeCLI 官方发布页下载 ${asset}，再在下方选择它并点「校验并使用」。`,
      ocProblem: (path, problem) => `你选择的 OfficeCLI（${path}）现在用不了：${problem}`,
      ownTitle: '使用自己安装的 OfficeCLI',
      ownDesc: (min) => `可选。插件会先校验：版本不低于 ${min}，并能新建、编辑、读取和画出一张测试幻灯片。保持自动即使用内置版本。`,
      ownPlaceholder: (asset) => `完整路径，例如 ${asset}`,
      ownFound: '在这台电脑上找到：',
      check: '校验并使用',
      checking: '校验中…',
      reset: '改回自动',
      chosenOk: (v) => `校验通过，之后使用 OfficeCLI ${v}。`,
      resetDone: '已改回自动。',
      stepNames: { path: '文件可以运行', version: '版本', run: '能新建、编辑、读取并画出测试幻灯片', 'run-create': '新建测试文档', 'run-edit': '添加幻灯片', 'run-read': '读取内容', 'run-draw': '画出幻灯片' },
      releases: 'OfficeCLI 官方发布页',
      version: '版本', source: '来源', path: '路径',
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
  let found = [];
  let checking = false;
  let lastCheck = null; // { check } from the latest check, shown until the next one
  let resultText = '';
  let resultTone = '';
  const OS_NAMES = { darwin: 'macOS', linux: 'Linux', win32: 'Windows' };

  const CACHE_KEY = 'office-kit-settings-v5';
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
    const ocPlatform = engines.officecli && engines.officecli.platform;
    const own = Boolean(ocPlatform && ocPlatform.bundled === false);
    hint.textContent = supportedOs ? (own ? t.msMissingOwn : t.msMissing) : (own ? t.msOtherOsOwn : t.msOtherOs);
  }

  function render() {
    $('lead').textContent = t.lead;
    $('refresh').title = t.refresh;
    $('refresh').setAttribute('aria-label', t.refresh);
    $('ms-desc').textContent = t.msDesc;
    $('oc-desc').textContent = t.ocDesc;
    $('pdf-desc').textContent = t.pdfDesc;

    const foot = $('oc-foot');
    foot.replaceChildren();
    const link = (href, text) => { const a = document.createElement('a'); a.href = href; a.target = '_blank'; a.rel = 'noopener'; a.textContent = `${text} ↗`; return a; };
    foot.append(link('https://github.com/iOfficeAI/OfficeCLI', t.project), document.createTextNode(' · '), link('https://github.com/iOfficeAI/OfficeCLI/releases', t.releases));

    const oc = engines && engines.officecli;
    const available = Boolean(oc && oc.available);
    if (!engines) {
      if (loadFailed && !refreshing) setBadge($('oc-badge'), t.checkFailed, 'error');
      else setBadge($('oc-badge'), t.loading);
    } else if (available) setBadge($('oc-badge'), t.ready(oc.version || ''), 'success');
    else setBadge($('oc-badge'), t.unavailable, 'error');
    $('oc-label-version').textContent = t.version;
    $('oc-label-source').textContent = t.source;
    $('oc-label-path').textContent = t.path;
    $('oc-facts').hidden = !available;
    const platform = (oc && oc.platform) || {};
    if (available) {
      $('oc-version').textContent = oc.version || '—';
      $('oc-source').textContent = oc.source === 'custom' ? t.ocCustom : oc.source === 'system' ? t.ocSystem
        : platform.emulated ? t.ocBundledEmulated : t.ocBundled;
      $('oc-path').textContent = oc.path || '—';
    }
    const asset = platform.asset || 'officecli';
    const ownNeeded = Boolean(oc && platform.bundled === false);
    $('oc-hint').hidden = !oc || (available && !ownNeeded) || (available && oc.source === 'custom');
    $('oc-hint').textContent = ownNeeded ? t.ocOwnMissing(`${OS_NAMES[platform.os] || platform.os} ${platform.arch || ''}`.trim(), asset) : t.ocMissing;
    const problem = oc && oc.chosen && oc.chosen.problem;
    $('oc-problem').hidden = !problem;
    if (problem) $('oc-problem').textContent = t.ocProblem(oc.chosen.display, problem);

    $('oc-own').hidden = !oc;
    $('oc-own-title').textContent = t.ownTitle;
    $('oc-own-desc').textContent = t.ownDesc((oc && oc.minVersion) || '1.0.164');
    const input = $('oc-input');
    input.placeholder = t.ownPlaceholder(platform.os === 'win32' ? `C:\\OfficeCLI\\${asset}` : `~/Downloads/${asset}`);
    input.disabled = checking;
    if (!input.value && oc && oc.chosen && document.activeElement !== input) input.value = oc.chosen.path;
    $('oc-check').textContent = checking ? t.checking : t.check;
    $('oc-check').disabled = checking || !input.value.trim();
    $('oc-reset').textContent = t.reset;
    $('oc-reset').hidden = !(oc && oc.chosen);
    $('oc-reset').disabled = checking;

    const foundBox = $('oc-found');
    const others = found.filter((f) => !(available && f.path === (oc.chosen && oc.chosen.path)));
    foundBox.hidden = !others.length;
    foundBox.replaceChildren();
    if (others.length) {
      const label = document.createElement('span');
      label.className = 'own-desc';
      label.textContent = t.ownFound;
      foundBox.append(label);
      for (const item of others) {
        const b = document.createElement('button');
        b.type = 'button';
        b.disabled = checking;
        b.textContent = item.display;
        if (item.version) { const v = document.createElement('span'); v.className = 'v'; v.textContent = item.version; b.append(v); }
        b.onclick = () => { input.value = item.path; render(); input.focus(); };
        foundBox.append(b);
      }
    }

    const steps = $('oc-steps');
    steps.replaceChildren();
    const list = lastCheck && lastCheck.steps ? lastCheck.steps : [];
    steps.hidden = !list.length;
    for (const step of list) {
      const li = document.createElement('li');
      if (!step.ok) li.className = 'bad';
      li.append(document.createTextNode(t.stepNames[step.step] || step.step));
      if (step.detail) { const d = document.createElement('span'); d.className = 'd'; d.textContent = step.detail; li.append(d); }
      steps.append(li);
    }
    $('oc-result').hidden = !resultText;
    $('oc-result').textContent = resultText;
    if (resultTone) $('oc-result').dataset.tone = resultTone; else delete $('oc-result').dataset.tone;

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

  async function loadFound() {
    try { found = (await ask('oc-candidates', {})).candidates || []; } catch { found = []; }
    render();
  }

  async function choose(pathValue) {
    checking = true;
    lastCheck = null;
    resultText = ''; resultTone = '';
    render();
    try {
      const reply = await ask('oc-choose', { path: pathValue });
      if (pathValue === null) {
        resultText = t.resetDone; resultTone = 'success';
        $('oc-input').value = '';
      } else {
        lastCheck = reply.check;
        if (reply.check && reply.check.ok) { resultText = t.chosenOk(reply.check.version); resultTone = 'success'; }
        else {
          // The failed step already shows why; a separate line only when no step does.
          const shown = reply.check && (reply.check.steps || []).some((step) => !step.ok && step.detail);
          resultText = shown ? '' : (reply.check && reply.check.detail) || t.failed;
          resultTone = 'error';
        }
      }
      if (reply.status) { engines = Object.assign({}, engines || {}, { officecli: reply.status }); writeCache(); }
    } catch (error) {
      resultText = error.message || t.failed; resultTone = 'error';
    }
    checking = false;
    render();
  }

  $('oc-input').addEventListener('input', () => { $('oc-check').disabled = checking || !$('oc-input').value.trim(); });
  $('oc-input').addEventListener('keydown', (e) => { if (e.key === 'Enter' && $('oc-input').value.trim() && !checking) choose($('oc-input').value.trim()); });
  $('oc-check').onclick = () => choose($('oc-input').value.trim());
  $('oc-reset').onclick = () => choose(null);

  $('refresh').onclick = () => {
    statusText = '';
    statusTone = '';
    loadEngines(true).then(loadFound);
  };

  readCache();
  const localeLoaded = loadLocale().then(render);
  loadEngines(false).then(loadFound);
  setTimeout(() => { if (!fresh) { connecting = true; render(); } }, 1200);
})();
