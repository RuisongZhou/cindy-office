'use strict';
window.describeOfficeShare = (share, now = Date.now()) => {
  const remaining = share.expiresAt - now;
  const expired = share.expired === true || remaining <= 0;
  return {
    visible: Number.isFinite(remaining) && remaining > -10 * 60 * 1000,
    expired,
    minutes: expired ? 0 : Math.ceil(remaining / 60000),
    mode: expired ? 'expired' : share.readOnly === false ? 'editable' : 'read-only',
  };
};

window.createRemotePptTransport = (request, expired, currentDocId = () => undefined) => {
  let listedShares = new Map();
  let openShare;
  const routeOf = (docId) => listedShares.get(docId) ??
    (openShare?.docId === docId && currentDocId() === docId ? openShare : undefined);
  let previews = Promise.resolve();
  const transport = async (op, fields, onProgress, timeout) => {
    if (op === 'state') {
      const data = await request({ op }, onProgress, timeout);
      const open = routeOf(currentDocId());
      const docs = (data.docs || []).map((doc) => ({ ...doc, remote: true, shared: true }));
      const nextShares = new Map(docs.map((doc) => [doc.docId, doc]));
      const failedPeers = new Set(data.failedPeers || []);
      // The logic page can restart while the panel still has the last good list.
      for (const share of listedShares.values()) {
        if (!failedPeers.has(share.peer) || nextShares.has(share.docId)) continue;
        const { visible, expired } = window.describeOfficeShare(share);
        if (!visible) continue;
        const stale = { ...share, stale: true, expired, readOnly: expired || share.readOnly, editable: !expired };
        docs.push(stale);
        nextShares.set(stale.docId, stale);
      }
      // An inbox change must not dispatch the open editor's next operation to a local file.
      openShare = open && !nextShares.has(open.docId) ? open : undefined;
      listedShares = nextShares;
      return { ...data, docs };
    }
    const { docId, remember, refresh, ...args } = fields;
    const invoke = () => {
      const share = routeOf(docId);
      if (!share?.peer || window.describeOfficeShare(share).expired) throw expired();
      return request({ ...args, op, ticket: docId, sourceDeviceId: share.peer }, onProgress, timeout);
    };
    if (op !== 'page') return invoke();
    const next = previews.then(invoke);
    previews = next.catch(() => {});
    return next;
  };
  transport.has = (docId) => Boolean(routeOf(docId));
  transport.openableFiles = () => {
    const active = currentDocId();
    const docs = [...listedShares.values()].filter((share) => share.docId === active || !window.describeOfficeShare(share).expired);
    if (openShare && openShare.docId === active) docs.push(openShare);
    return docs;
  };
  return transport;
};
