'use strict';
(() => {
  const embed = window.OfficeEmbed;
  const preview = window.OfficePreview;
  let locale = 'en';
  const expired = () => new Error(locale === 'zh' ? '共享已过期，请从源任务重新共享。' : 'Share expired. Share the presentation again from its source task.');
  const request = (args, progress) => preview.channelRequest('remote', { args }, progress);
  embed.transport = {
    session: 'remote',
    embedded: true,
    lang: () => locale,
    ask: window.createRemotePptTransport(request, expired),
  };
  fetch('/app-context').then((response) => response.json()).then(({ context }) => {
    const language = context?.uiLocale || context?.locale || navigator.language;
    if (/^zh(?:-|$)/i.test(language)) locale = 'zh';
  }).catch(() => {}).finally(embed.resolve);
})();
