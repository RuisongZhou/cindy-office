'use strict';
// Transport of the global Office panel (right sidebar "+" menu). It belongs to no task: files the
// user opens from its file list are read and saved through the panel's own operations, and files
// other computers share travel over device sync.
(() => {
  const embed = window.OfficeEmbed;
  const preview = window.OfficePreview;
  const lifetime = new AbortController();
  embed.signal = lifetime.signal;
  window.addEventListener('pagehide', () => lifetime.abort(), { once: true });
  let locale = 'en';
  const expired = () => new Error(locale === 'zh' ? '共享已过期，请从源任务重新共享。' : 'Share expired. Share the file again from its source task.');
  const remote = window.createRemotePptTransport(
    (args, progress) => preview.channelRequest('remote', { args }, progress, args.op === 'state'
      ? { timeout: 20000, signal: lifetime.signal } : undefined), expired, () => preview.doc?.docId);
  const local = (op, fields, progress) => preview.channelRequest('local', { args: { ...fields, op } }, progress);
  embed.transport = {
    session: 'remote',
    embedded: true,
    lang: () => locale,
    async ask(op, fields = {}, onProgress) {
      if (op === 'shared') return remote('state', {}, onProgress);
      if (remote.has(fields.docId)) return remote(op, fields, onProgress);
      if (op === 'state') {
        const own = await local('state', fields, onProgress);
        return { ...own, docs: [...own.docs, ...remote.openableFiles()] };
      }
      return local(op, fields, onProgress);
    },
  };
  fetch('/app-context').then((response) => response.json()).then(({ context }) => {
    const language = context?.uiLocale || context?.locale || navigator.language;
    if (/^zh(?:-|$)/i.test(language)) locale = 'zh';
  }).catch(() => {}).finally(embed.resolve);
})();
