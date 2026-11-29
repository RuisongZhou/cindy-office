'use strict';
// Office plugin settings: shows the engines and installs / updates / removes OfficeCLI.
// The page only names an action; the Node worker decides what to download and verifies it.
// It shows the last known state at once, asks for what is on this computer first, and checks
// GitHub for a newer release in the background, so it never waits on the network to be usable.

(() => {
  const TEXT = {
    en: {
      lead: 'Engines used by the Office tools on this computer.',
      ocDesc: 'Lets the AI read document structure, edit by path, check for problems and fill templates — no Python needed. Open source by iOfficeAI (Apache-2.0).',
      version: 'Version', path: 'Location', source: 'Source',
      sourcePlugin: 'Installed by this plugin', sourceSystem: 'Already installed on this computer',
      notInstalled: 'Not installed', installed: (v) => `Installed · ${v}`, newer: (v) => `Update available · ${v}`, working: 'Working…', failedBadge: 'Failed', unsupported: 'Not available for this computer',
      install: 'Install OfficeCLI', update: (v) => `Update to ${v}`, checkUpdates: 'Check for updates', remove: 'Remove',
      upToDate: 'Up to date.', checking: 'Checking…', latestUnknown: 'Could not check for updates.',
      steps: { resolve: 'Finding the latest release', download: 'Downloading', verify: 'Checking the download', probe: 'Test run', activate: 'Finishing', remove: 'Removing' },
      stepOf: (i, n, label) => `Step ${i} of ${n} · ${label}`,
      done: { installed: (v) => `OfficeCLI ${v} is installed.`, updated: (v) => `Updated to ${v}.`, current: 'Already up to date.', removed: 'Removed.' },
      errors: { network: 'Could not reach GitHub or the OfficeCLI mirror. Check the network and try again.', integrity: 'The download did not match its published checksum, so it was discarded.',
        signature: 'The download is not signed by OfficeCLI\'s developer, so it was discarded.', source: 'The release information was not as expected.', busy: 'OfficeCLI is in use; try again shortly.',
        verify: 'The downloaded program did not run as expected.', unsupported: 'OfficeCLI has no build for this computer.', failed: 'The operation failed.' },
      log: (n) => `Install log (${n})`, elapsed: (s) => `${s}s`,
      ocFoot: 'Downloads the official release from GitHub (falling back to OfficeCLI\'s mirror d.officecli.ai) and checks its SHA-256 — on macOS also the developer signature of AionUi Inc. It goes into this plugin\'s own folder: your PATH, other AI tools and OfficeCLI\'s self-update stay untouched.',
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
      unreachable: 'The Office plugin is not responding. Make sure it is enabled.',
      loading: 'Loading…', connecting: 'Starting the Office plugin…',
    },
    zh: {
      lead: 'Office 工具在这台电脑上用到的引擎。',
      ocDesc: '让 AI 不依赖 Python 就能读取文档结构、按路径编辑、检查问题、填充模板。iOfficeAI 开源项目（Apache-2.0）。',
      version: '版本', path: '位置', source: '来源',
      sourcePlugin: '由本插件安装', sourceSystem: '这台电脑上已有',
      notInstalled: '未安装', installed: (v) => `已安装 · ${v}`, newer: (v) => `有新版本 · ${v}`, working: '处理中…', failedBadge: '失败', unsupported: '这台电脑不支持',
      install: '一键安装 OfficeCLI', update: (v) => `更新到 ${v}`, checkUpdates: '检查更新', remove: '移除',
      upToDate: '已是最新版本。', checking: '正在检查…', latestUnknown: '没能检查更新。',
      steps: { resolve: '获取最新版本', download: '下载', verify: '校验下载内容', probe: '试运行', activate: '完成安装', remove: '移除' },
      stepOf: (i, n, label) => `第 ${i}/${n} 步 · ${label}`,
      done: { installed: (v) => `OfficeCLI ${v} 已安装。`, updated: (v) => `已更新到 ${v}。`, current: '已是最新版本。', removed: '已移除。' },
      errors: { network: '连不上 GitHub 和 OfficeCLI 镜像，请检查网络后重试。', integrity: '下载内容和官方公布的校验值不一致，已丢弃。',
        signature: '下载的程序不是 OfficeCLI 开发者签名的，已丢弃。', source: '发布信息和预期不符。', busy: 'OfficeCLI 正在使用中，请稍后重试。',
        verify: '下载的程序没能正常运行。', unsupported: 'OfficeCLI 没有适用于这台电脑的版本。', failed: '操作失败。' },
      log: (n) => `安装日志（${n} 条）`, elapsed: (s) => `${s} 秒`,
      ocFoot: '从 GitHub 下载官方发布版（失败时改用 OfficeCLI 官方镜像 d.officecli.ai），核对 SHA-256；macOS 上还会核对 AionUi Inc. 的开发者签名。只装进本插件自己的文件夹，不改 PATH，不往其它 AI 工具里装技能，也不开启它的自动更新。',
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
      unreachable: 'Office 插件没有响应，请确认它已启用。',
      loading: '读取中…', connecting: '正在启动 Office 插件…',
    },
  };

  const $ = (id) => document.getElementById(id);
  const channel = new BroadcastChannel('office-kit-settings');
  const pending = new Map();
  let t = TEXT.en;
  let lang = 'en';
  let oc = null;             // OfficeCLI on this computer: { installed, managedPath, platformSupported }
  let engines = null;        // LibreOffice and Poppler
  let latest = null;         // newest release: { version } or { error }
  let fresh = false;         // oc came from the plugin in this visit (not from the cache)
  let connecting = false;    // the plugin is slow to answer the first request
  let job = null;
  let polling = 0;
  let statusText = '';
  let statusTone = '';
  let rate = { at: 0, loaded: 0, speed: 0 };

  const CACHE_KEY = 'office-kit-settings-v2';
  function readCache() {
    try {
      const cached = JSON.parse(localStorage.getItem(CACHE_KEY) || 'null');
      if (cached && typeof cached === 'object') { oc = cached.oc || null; engines = cached.engines || null; latest = cached.latest || null; }
    } catch { /* no storage */ }
  }
  function writeCache() {
    try { localStorage.setItem(CACHE_KEY, JSON.stringify({ oc, engines, latest })); } catch { /* no storage */ }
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
      if (m.ok) entry.resolve(m.data); else entry.reject(new Error(m.message || t.errors.failed));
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
        else if (entry.acked && age > 120000) { clearInterval(entry.timer); pending.delete(reqId); reject(new Error(t.errors.failed)); }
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

  const fmtMB = (bytes) => `${(bytes / 1048576).toFixed(1)} MB`;
  const setBadge = (el, text, tone) => { el.textContent = text; if (tone) el.dataset.tone = tone; else delete el.dataset.tone; };

  function render() {
    $('lead').textContent = t.lead;
    $('refresh').title = t.checkUpdates;
    $('refresh').setAttribute('aria-label', t.checkUpdates);
    $('oc-desc').textContent = t.ocDesc;
    $('oc-label-version').textContent = t.version;
    $('oc-label-path').textContent = t.path;
    $('oc-label-source').textContent = t.source;
    $('lo-label-version').textContent = t.version;
    $('lo-label-path').textContent = t.path;
    $('lo-desc').textContent = t.loDesc;
    $('ms-desc').textContent = t.msDesc;
    $('ms-foot').textContent = t.msFoot;
    const foot = $('oc-foot');
    foot.replaceChildren(document.createTextNode(`${t.ocFoot} `));
    const link = document.createElement('a');
    link.href = 'https://github.com/iOfficeAI/OfficeCLI';
    link.textContent = `${t.project} ↗`;
    foot.append(link);

    const active = Boolean(job && job.active);
    const installed = oc && oc.installed;
    const newest = latest && latest.version;
    const newer = installed && newest && compare(newest, installed.version) > 0;
    // badge
    if (!oc) setBadge($('oc-badge'), t.loading);
    else if (active) setBadge($('oc-badge'), t.working, 'warning');
    else if (oc && !oc.platformSupported && !installed) setBadge($('oc-badge'), t.unsupported, 'error');
    else if (!installed) setBadge($('oc-badge'), t.notInstalled, job && job.error ? 'error' : '');
    else if (newer) setBadge($('oc-badge'), t.newer(newest), 'warning');
    else setBadge($('oc-badge'), t.installed(installed.version), 'success');
    // facts
    $('oc-facts').hidden = !installed;
    if (installed) {
      $('oc-version').textContent = installed.version;
      $('oc-path').textContent = installed.path;
      $('oc-source').textContent = installed.source === 'plugin' ? t.sourcePlugin : t.sourceSystem;
    }
    // actions
    // Install when missing, update when a newer release exists (an older system copy is
    // superseded by the plugin's own copy, which is preferred when both exist).
    const main = $('oc-main');
    main.hidden = Boolean(installed && !newer);
    main.textContent = !installed ? t.install : t.update(newest);
    main.disabled = !oc || active || Boolean(oc && oc.platformSupported === false);
    $('oc-check').textContent = t.checkUpdates;
    $('oc-check').disabled = !oc || active;
    $('oc-check').hidden = !installed;
    $('oc-remove').textContent = t.remove;
    $('oc-remove').hidden = !(installed && installed.source === 'plugin');
    $('oc-remove').disabled = active;
    $('refresh').disabled = !oc || active;
    $('oc-status').textContent = statusText || (connecting ? t.connecting : '');
    if (statusTone) $('oc-status').dataset.tone = statusTone; else delete $('oc-status').dataset.tone;
    renderProgress();
    renderEngines();
  }

  function renderProgress() {
    const box = $('oc-progress');
    if (!job || !job.active) { box.hidden = true; }
    else {
      box.hidden = false;
      const label = t.steps[job.step] || job.step;
      $('oc-step').textContent = t.stepOf(job.index, job.count, label);
      const bar = $('oc-bar');
      if (job.step === 'download' && job.total > 0) {
        const pct = Math.min(100, Math.round((job.loaded / job.total) * 100));
        bar.hidden = false;
        $('oc-fill').style.width = `${pct}%`;
        bar.setAttribute('aria-valuenow', String(pct));
        $('oc-percent').textContent = `${pct}%`;
        $('oc-detail').textContent = `${fmtMB(job.loaded)} / ${fmtMB(job.total)}`;
        const now = Date.now();
        if (rate.at && now - rate.at >= 500 && job.loaded >= rate.loaded) {
          const current = ((job.loaded - rate.loaded) * 1000) / (now - rate.at);
          rate.speed = rate.speed ? rate.speed * 0.6 + current * 0.4 : current;
          rate = { at: now, loaded: job.loaded, speed: rate.speed };
        } else if (!rate.at) rate = { at: now, loaded: job.loaded, speed: 0 };
        $('oc-rate').textContent = rate.speed ? `${fmtMB(rate.speed)}/s` : '';
      } else {
        bar.hidden = true;
        $('oc-percent').textContent = '';
        $('oc-detail').textContent = '';
        $('oc-rate').textContent = t.elapsed(Math.round((Date.now() - job.startedAt) / 1000));
      }
    }
    const log = $('oc-log');
    const lines = (job && job.log) || [];
    log.hidden = !lines.length;
    $('oc-log-title').textContent = t.log(lines.length);
    $('oc-log-lines').textContent = lines.map((l) => `[${(l.at / 1000).toFixed(1)}s] ${l.text}`).join('\n');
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

  function compare(a, b) {
    const x = String(a).split('.').map(Number);
    const y = String(b).split('.').map(Number);
    for (let i = 0; i < 3; i++) if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) > (y[i] || 0) ? 1 : -1;
    return 0;
  }

  /** OfficeCLI on this computer, and a running install job; no network. */
  async function loadOfficeCli(force) {
    try {
      const state = await ask('officecli', { refresh: force });
      oc = { installed: state.installed, managedPath: state.managedPath, platformSupported: state.platformSupported };
      fresh = true;
      if (state.job) job = state.job;
      writeCache();
    } catch (error) {
      if (!fresh) { statusText = error.message; statusTone = 'error'; }
    }
    connecting = false;
    await localeLoaded;
    render();
    if (job && job.active) poll();
  }

  async function loadEngines(force) {
    try {
      const status = await ask('engines', { refresh: force });
      engines = { platform: status.platform, office: status.microsoftOffice, libreoffice: status.libreoffice, poppler: status.poppler };
      writeCache();
    } catch { /* keep the last known state; the OfficeCLI card reports an unreachable plugin */ }
    await localeLoaded;
    render();
  }

  /** The newest release on GitHub. `announce` reports "up to date" or a failed check in the status line. */
  async function checkLatest(force, announce) {
    try {
      const state = await ask('latest', { refresh: force });
      oc = { installed: state.installed, managedPath: state.managedPath, platformSupported: state.platformSupported };
      fresh = true;
      latest = state.latest;
      writeCache();
      if (announce) {
        if (!latest || latest.error) { statusText = t.latestUnknown; statusTone = ''; }
        else if (oc.installed && compare(latest.version, oc.installed.version) <= 0) { statusText = t.upToDate; statusTone = ''; }
        else statusText = '';
      }
    } catch (error) {
      if (announce) { statusText = t.latestUnknown; statusTone = ''; }
    }
    await localeLoaded;
    render();
  }

  function poll() {
    if (polling) return;
    polling = setInterval(async () => {
      try {
        const state = await ask('job');
        job = state.job;
        if (!job || !job.active) {
          clearInterval(polling); polling = 0;
          finish();
          await loadOfficeCli(true);
          return;
        }
      } catch { /* keep polling; the worker may be restarting */ }
      render();
    }, 700);
  }

  function finish() {
    if (!job) return;
    if (job.error) { statusText = t.errors[job.error.code] || job.error.message || t.errors.failed; statusTone = 'error'; }
    else if (job.result) { const f = t.done[job.result]; statusText = typeof f === 'function' ? f(job.version || '') : f || ''; statusTone = ''; }
  }

  async function startJob(action) {
    statusText = ''; statusTone = '';
    rate = { at: 0, loaded: 0, speed: 0 };
    try {
      const reply = await ask('start', { action });
      job = reply.job;
      render();
      poll();
    } catch (error) {
      statusText = error.message; statusTone = 'error';
      render();
    }
  }

  $('oc-main').onclick = () => startJob(oc && oc.installed ? 'update' : 'install');
  $('oc-remove').onclick = () => startJob('remove');
  $('oc-check').onclick = async () => { statusText = t.checking; statusTone = ''; render(); await checkLatest(true, true); };
  $('refresh').onclick = async () => {
    statusText = ''; statusTone = '';
    await Promise.all([loadOfficeCli(true), loadEngines(true), checkLatest(true, false)]);
  };

  // Show the last known state at once; the plugin may need a few seconds to start.
  readCache();
  const localeLoaded = loadLocale().then(render);
  loadOfficeCli(false);
  loadEngines(false);
  checkLatest(false, false);
  setTimeout(() => { if (!fresh) { connecting = true; render(); } }, 1200);
})();
