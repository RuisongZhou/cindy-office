'use strict';
// Transport of the global Office panel (right sidebar "+" menu). It belongs to no task: files the
// user opens from its file list are read and saved through the panel's own operations, and files
// other computers share travel over device sync.
(() => {
  const embed = window.OfficeEmbed;
  const preview = window.OfficePreview;
  let locale = 'en';
  const expired = () => new Error(locale === 'zh' ? '共享已过期，请从源任务重新共享。' : 'Share expired. Share the file again from its source task.');
  const remote = window.createRemotePptTransport(
    (args, progress) => preview.channelRequest('remote', { args }, progress), expired);
  const local = (op, fields, progress) => preview.channelRequest('local', { args: { ...fields, op } }, progress);
  let shared = [];
  const isShared = (docId) => typeof docId === 'string' && shared.some((d) => d.docId === docId);
  embed.transport = {
    session: 'remote',
    embedded: true,
    lang: () => locale,
    async ask(op, fields = {}, onProgress) {
      if (op === 'shared') {
        const data = await remote('state', {}, onProgress);
        shared = (data.docs || []).map((d) => ({ ...d, remote: true, shared: true }));
        return { docs: shared };
      }
      if (isShared(fields.docId)) return remote(op, fields, onProgress);
      if (op === 'state') {
        const own = await local('state', fields, onProgress);
        shared = shared.filter((d) => d.expiresAt > Date.now());
        return { ...own, docs: [...own.docs, ...shared] };
      }
      return local(op, fields, onProgress);
    },
  };
  fetch('/app-context').then((response) => response.json()).then(({ context }) => {
    const language = context?.uiLocale || context?.locale || navigator.language;
    if (/^zh(?:-|$)/i.test(language)) locale = 'zh';
  }).catch(() => {}).finally(embed.resolve);
})();
