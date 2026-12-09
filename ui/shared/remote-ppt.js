'use strict';
window.createRemotePptTransport = (request, expired) => {
  const peers = new Map();
  let previews = Promise.resolve();
  return async (op, fields, onProgress, timeout) => {
    if (op === 'state') {
      const data = await request({ op }, onProgress, timeout);
      peers.clear();
      for (const doc of data.docs) peers.set(doc.docId, doc.peer);
      return data;
    }
    const { docId, remember, refresh, ...args } = fields;
    const sourceDeviceId = peers.get(docId);
    if (!sourceDeviceId) throw expired();
    const invoke = () => request({ ...args, op, ticket: docId, sourceDeviceId }, onProgress, timeout);
    if (op !== 'page') return invoke();
    const next = previews.then(() => {
      if (peers.get(docId) !== sourceDeviceId) throw expired();
      return invoke();
    });
    previews = next.catch(() => {});
    return next;
  };
};
