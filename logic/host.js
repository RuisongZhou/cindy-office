// Messages from Cindy: tool calls, worker progress, task events, device sync and language
// changes. Loaded last; part of main.js (see core.js).

cindy.onHostMessage(async (msg) => {
  if (msg.type === 'device-sync-request') {
    await replyToSyncPacket(msg).catch(() => {}); // The sender receives the host timeout if delivery was lost.
    return;
  }
  if (msg.type === 'event' && msg.name === 'open-file') { await onOpenFile(msg); return; }
  if (msg.type === 'event' && TASK_EVENTS.has(msg.name)) { onTaskEvent(msg); return; }
  if (msg.type === 'event' && msg.name === 'node-notification') {
    if (msg.method === 'progress' && msg.params) {
      const target = progressTokens.get(msg.params.token);
      const message = String(msg.params.message || '').slice(0, 200);
      if (target && target.callId) cindy.send({ type: 'tool-progress', callId: target.callId, message });
      if (target && target.reqId && target.reqId.startsWith('call:')) cindy.send({ type: 'tool-progress', callId: target.reqId.slice(5), message });
      else if (target && target.reqId) toPage({ type: 'progress', reqId: target.reqId, message });
    }
    return;
  }
  if (msg.type === 'ui-consumers') { onUiConsumers(msg.consumers); return; }
  if (msg.type === 'host-context-changed') {
    if (msg.context) lang = langOf(msg.context);
    republishEditorButtons();
    toPage({ type: 'locale' });
    settingsChannel.postMessage({ to: 'page', type: 'locale' });
    return;
  }
  if (msg.type !== 'tool-call') return;
  const ctx = sessionContext(msg.args);
  observeSyncContext(ctx);
  const args = withoutContext(msg.args);
  const handler = MODEL_TOOLS[msg.tool];
  if (!handler) {
    await localeReady;
    await send(msg, { ok: false, errorCode: 'UNKNOWN_TOOL', message: t('unknownTool', msg.tool) });
    return;
  }
  try {
    await localeReady;
    const out = await handler(msg, args, ctx);
    await send(msg, Object.assign({ ok: true, result: out.result }, out.images ? { images: out.images } : {}));
  } catch (error) {
    if (msg.tool === 'presentation_ui' || msg.tool === 'office_remote_ppt_ui') {
      // Pages read isError; the code lets the editor react (e.g. VERSION_CONFLICT).
      const code = error instanceof ToolError ? error.code : 'OFFICE_ERROR';
      const message = (error && error.message) || t('failed');
      await send(msg, { ok: true, result: { isError: true, content: [{ type: 'text', text: message }], structuredContent: { code, message } } });
      return;
    }
    await send(msg, {
      ok: false,
      errorCode: error instanceof ToolError ? error.code : 'OFFICE_ERROR',
      message: (error && error.message) || t('failed'),
    });
  }
});

// Recover the input boxes and reply footers already waiting for the "Edit" buttons (Cindy only
// tells a freshly started plugin about them through this handshake), then show known files.
if (typeof cindy.ping === 'function') {
  Promise.resolve(cindy.ping()).then((reply) => {
    // Replies already on screen are not new: none of them gets a button.
    rememberFooters(reply && reply.nativeUiConsumers, false);
    republishEditorButtons();
  }).catch(() => {});
}
