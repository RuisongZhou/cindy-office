'use strict';
// Two-process integration fixture. Each side runs the built plugin with its own temporary
// HOME. A test relay moves only the JSON messages between the private spool directories.
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const samples = ['sample-report.docx', 'budget.xlsx', 'deck.pptx'];
const hash = b => crypto.createHash('sha256').update(b).digest('hex');
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));
module.exports = async function pair(h) {
  const { source, receiver, call, card, panel, session, SOURCE, RECEIVER, deliverPacket } = h;
  const side = process.argv[3];
  assert(['author','reader'].includes(side));
  const root = fs.realpathSync(process.argv[4]);
  let counter = 0;
  const send = data => {
    const tmp = path.join(root,'sending');
    fs.writeFileSync(tmp,JSON.stringify(data));
    fs.renameSync(tmp,path.join(root,'out'));
  };
  async function read() {
    const file = path.join(root,'in');
    for (let i=0; i<1500; i++) {
      if (fs.existsSync(file)) {
        const data = JSON.parse(fs.readFileSync(file,'utf8'));
        fs.unlinkSync(file);
        return data;
      }
      await delay(40);
    }
    throw new Error('Relay timeout');
  }
  h.setCommit(false);
  h.intercept(async req => {
    assert.equal(req.peer, side === 'author' ? RECEIVER : SOURCE);
    counter++;
    send({ network: req.data });
    return read();
  });
  async function propose(request_id, ppt, reverse = false) {
    const params = { session_context: session, request_id };
    const readTool = ppt ? 'presentation_read_slide' : 'document_read_section';
    const reply = await call(source, 'read ' + request_id, readTool, params);
    const items = ppt ? reply.slide.shapes : reply.unit.items;
    if (reverse) {
      assert.equal(items.length, 1);
      assert(!JSON.stringify(reply).includes(h.sandbox));
    }
    const id = ppt ? reply.request.selection.shapeId : reply.request.targetId;
    const item = items.find(i => (ppt ? i.shape_id : i.id) === id);
    assert(item?.editable);
    const fields = ppt ? { changes: [{ shape_id: id, paragraphs: item.paragraphs.map(() => 'PairProposal') }] }
      : { edits: [{ id, value: '619' }] };
    await call(source, 'suggest ' + request_id, ppt ? 'presentation_propose_slide_edit' : 'document_propose_edit', { ...params, ...fields });
  }
  function verifyFiles(file, original) {
    const copy = file.replace(/(\.[^.]+)$/, '.edited$1');
    const edited = fs.readFileSync(copy);
    assert(fs.readFileSync(file).equals(original));
    assert(!edited.equals(original));
    console.log(path.basename(file), hash(original), path.basename(copy), hash(edited));
  }
  async function review(name, invoke, reverse) {
    const ppt = name.endsWith('.pptx');
    const state = await invoke('state');
    const where = ppt ? { slideId: state.slides[0].slideId } : { unitId: state.lastUnitId };
    const get = () => invoke(ppt ? 'slide' : 'unit', where);
    const unit = await get();
    const item = (unit.items || unit.shapes).find(i => i.editable);
    const ask = await invoke('ask', { ...where, baseVersion: unit.version, instruction: 'Revise this selection',
      ...(reverse ? { partnerDevice: SOURCE } : {}), ...(ppt ? { selection: { shapeId: item.id } } : { targetId: item.id }) });
    const requestId = ask.request.requestId;
    assert(ask.sent);
    if (reverse) {
      assert(ask.selected);
      send({ ready: true });
      for (;;) {
        const msg = await read();
        if (msg.proposed) { assert.equal(msg.proposed, requestId); break; }
        if (msg.network) send(await deliverPacket(SOURCE, RECEIVER, msg.network));
        else send(await call(receiver, 'selected', 'office_receive', { action: 'selected', offerId: msg.offerId }));
      }
    }
    assert((await invoke('state')).requests.some(r => r.requestId === requestId && r.status === 'proposed'));
    assert.equal((await get()).version, unit.version);
    if (reverse) {
      await invoke('resolve', { requestId, action: 'apply' });
    } else {
      const packets = counter;
      const start = Date.now();
      const saved = await invoke('resolve', { requestId, action: 'apply' });
      assert.equal(saved.status, 'applied');
      assert.equal(counter - packets, 1, 'no receipt polling while the source card is closed');
      console.log('Inactive card', name, Date.now() - start, 'ms, one request');
      assert.equal((await get()).version, saved.version);
    }
    const applied = await get();
    const value = u => ppt ? u.shapes.find(i => i.id === item.id).paragraphs[0].text : u.items.find(i => i.id === item.id).value;
    assert.equal(value(applied), ppt ? 'PairProposal' : '619');
    await invoke('undo', { undoId: (await invoke('state')).undo.id });
    const restored = await get();
    assert.equal(value(restored), value(unit));
    const change = ppt ? { changes: [{ shapeId: item.id, paragraphs: item.paragraphs.map(() => 'PairEdit') }] }
      : { edits: [{ id: item.id, value: 'PairEdit' }] };
    await invoke('save', { ...where, baseVersion: restored.version, ...change });
    assert.equal(value(await get()), 'PairEdit');
    console.log('Verified proposal, apply, undo and save', reverse ? 'reverse' : 'forward', name, requestId);
  }
  try {
    if (side === 'author') {
      for (const name of samples) {
        const original = fs.readFileSync(path.join(h.work,name));
        const ppt = name.endsWith('.pptx');
        const open = await call(source,'deliver '+name,ppt?'presentation_open':'document_open',{
          input:name, delivery_device:RECEIVER, session_context:session,
        });
        assert(open.offerId);
        const {docId} = (await card(undefined,'state')).docs.find(d=>d.name===name);
        send({ offerId:open.offerId, name });
        for (;;) {
          const msg = await read();
          if (msg.done) break;
          assert(msg.network);
          const result = await deliverPacket(RECEIVER,SOURCE,msg.network);
          if (msg.network.action.endsWith('-ask')) await propose(result.data.result.request.requestId, ppt);
          send(result);
        }
        assert((await card(docId,'delivery-sync')).published);
        verifyFiles(path.join(h.work, name), original);
      }
      for (const name of samples) {
        send({ reverse: name });
        assert((await read()).ready);
        const attach = (action, fields) => call(source, action, 'office_attach_selection', { action, ...fields, session_context: session });
        const { offerId } = await attach('prepare', { ownerDevice: RECEIVER });
        send({ offerId });
        const { selectionRef } = await read();
        const { request_id, ppt } = await attach('claim', { offerId, selectionRef });
        await propose(request_id, ppt, true);
        send({ proposed: request_id });
        assert((await read()).done);
      }
      send({ end:true });
    } else {
      for (;;) {
        const msg = await read();
        if (msg.end) break;
        if (msg.network) { send(await deliverPacket(SOURCE,RECEIVER,msg.network)); continue; }
        if (msg.reverse) {
          const name = msg.reverse;
          const file = path.join(h.sandbox, 'home', name);
          fs.copyFileSync(path.join(h.work, name), file);
          const original = fs.readFileSync(file);
          const { docId } = await h.localPanel('open-file', { path: file });
          const prefix = name.endsWith('.pptx') ? 'deck-' : 'doc-';
          await review(name, (op, fields) => h.localPanel(prefix + op, { ...fields, docId }), true);
          verifyFiles(file, original);
          send({ done: true });
          continue;
        }
        const result = await call(receiver,'claim','office_receive',{action:'claim',offerId:msg.offerId});
        const at = { ticket: result.deliveryId, sourceDeviceId: SOURCE };
        const docs = (await panel('inbox','state',{})).docs;
        assert(docs.some(d=>d.name===msg.name && d.docId===at.ticket));
        const ppt = msg.name.endsWith('.pptx');
        const invoke = (op,fields={},error=false)=>panel(msg.name+' '+op,(ppt?'deck-':'doc-')+op,{...at,...fields},error);
        await review(msg.name, invoke, false);
        send({ done: true });
      }
    }
    console.log('PASS',side,counter,'outbound messages');
  } catch (e) { send({failure:e.message}); throw e; }
};
