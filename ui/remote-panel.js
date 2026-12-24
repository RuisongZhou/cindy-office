'use strict';
// Transport of the global Office panel (right sidebar "+" menu). It belongs to no task: files the
// user opens from its file list are read and saved through the panel's own operations, and files
// other computers share travel over device sync.
// With ?session= the same page is the editor in that task's sidebar tab (ui/task.html switches to
// it): it shows the files the user opened there, and AI requests go to that task.
(() => {
  const embed = window.OfficeEmbed;
  const preview = window.OfficePreview;
  const lifetime = new AbortController();
  const task = new URLSearchParams(location.search).get('session');
  embed.task = task;
  embed.signal = lifetime.signal;
  window.addEventListener('pagehide', () => lifetime.abort(), { once: true });
  let locale = 'en';
  const expired = () => new Error(locale === 'zh' ? '暂时无法访问，请打开原对话。' : 'Open the original conversation to check this document.');
  const remote = window.createRemotePptTransport(
    (args, progress) => preview.channelRequest('remote', { args }, progress, args.op === 'state'
      ? { timeout: 20000, signal: lifetime.signal } : undefined), expired, () => preview.doc?.docId);
  const local = (op, fields, progress) => preview.channelRequest('local', { args: { ...fields, op, ...(task ? { task } : {}) } }, progress);
  embed.transport = {
    session: 'remote',
    embedded: true,
    lang: () => locale,
    async ask(op, fields = {}, onProgress) {
      if (task) {
        if (op === 'shared') return { docs: [] };
        const data = await local(op, fields, onProgress);
        if (op === 'state' && data.current) embed.transport.initial ||= { docId: data.current };
        return data;
      }
      if (op === 'peers') return preview.channelRequest('remote', { args: { op } });
      if (op === 'shared') return remote('state', {}, onProgress);
      if (remote.has(fields.docId)) return remote(op, fields, onProgress);
      if (op === 'state') {
        const own = await local('state', fields, onProgress);
        return { ...own, docs: [...own.docs, ...remote.openableFiles()] };
      }
      if (op === 'doc-ask' || op === 'deck-ask') {
        const partnerDevice = window.officeCollaboration?.partner(fields.docId);
        if (partnerDevice) fields = { ...fields, partnerDevice };
      }
      return local(op, fields, onProgress);
    },
  };
  if (task) {
    const shows = new BroadcastChannel('office-kit-preview');
    const follow = async (m) => {
      await preview.start();
      if (m.edit && preview.doc?.docId === m.docId) return window.OfficeFileBrowser.close();
      if (preview.hooks.leave && !await preview.hooks.leave()) return;
      if (!m.edit) return location.replace(`task.html?session=${encodeURIComponent(task)}`);
      window.OfficeFileBrowser.close();
      preview.setStatus(''); // it was about the previous file, and may offer to undo there
      await preview.openDoc(m.docId, undefined, true, m.slideId);
    };
    shows.onmessage = ({ data: m }) => { if (m?.to === 'page' && m.type === 'show' && m.session === task) follow(m); };
    lifetime.signal.addEventListener('abort', () => shows.close(), { once: true });
  }
  fetch('/app-context').then((response) => response.json()).then(({ context }) => {
    const language = context?.uiLocale || context?.locale || navigator.language;
    if (/^zh(?:-|$)/i.test(language)) locale = 'zh';
  }).catch(() => {}).finally(embed.resolve);
})();
