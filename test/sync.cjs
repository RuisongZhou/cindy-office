'use strict';
// Device sync test: two copies of the built main.js stand in for two computers. The source one
// shares Word, Excel and PowerPoint files from a task; the receiving one lists them and edits
// them the way the Office Editor sidebar does (office_remote_ppt_ui). Packets travel through a
// stand-in for cindy.deviceSync; the source's worker calls reach the real node/worker.cjs.
//   node scripts/build.cjs && node test/sync.cjs

const { spawn } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const readline = require('node:readline');
const vm = require('node:vm');

const ROOT = path.join(__dirname, '..');
const sandbox = fs.mkdtempSync(path.join(os.tmpdir(), 'office-kit-sync-'));
for (const dir of ['home', 'tmp', 'work']) fs.mkdirSync(path.join(sandbox, dir));
const work = fs.realpathSync(path.join(sandbox, 'work'));
for (const name of fs.readdirSync(path.join(__dirname, 'fixtures'))) fs.copyFileSync(path.join(__dirname, 'fixtures', name), path.join(work, name));

const child = spawn(process.execPath, [path.join(ROOT, 'node', 'worker.cjs')], {
  env: { ...process.env, OFFICE_KIT_NO_MSOFFICE: '1', HOME: path.join(sandbox, 'home'), TMPDIR: path.join(sandbox, 'tmp') }, stdio: ['pipe', 'pipe', 'inherit'],
});
const pending = new Map();
let rpcId = 0;
readline.createInterface({ input: child.stdout }).on('line', (line) => {
  const msg = JSON.parse(line);
  if (pending.has(msg.id)) { pending.get(msg.id)({ ok: true, result: msg.result }); pending.delete(msg.id); }
});
const nodeRequest = ({ method, params }) => new Promise((resolve) => {
  pending.set(++rpcId, resolve);
  child.stdin.write(JSON.stringify({ jsonrpc: '2.0', id: rpcId, method, params }) + '\n');
});

const SOURCE = 'a'.repeat(64);
const RECEIVER = 'b'.repeat(64);
const computers = {};
const replies = new Map();
let syncId = 0;
let timeOffset = 0;
const assert = require('node:assert/strict');
let available = true, targetId = 'companion';
const sent = [];
let uncertain = false;
const liveCards = new Map();
let autoCommit = true;
let inboxIntercept, workerIntercept;
let directoryCalls = 0, identityCalls = 0, maxBytes = 65536;

async function deliverPacket(from, to, data) {
  const requestId = `r${++syncId}`;
  const answer = new Promise((resolve) => replies.set(requestId, resolve));
  computers[to].onHostMessage({ type: 'device-sync-request', requestId, peer: from, data: JSON.parse(JSON.stringify(data)) });
  try { return await answer; } finally { replies.delete(requestId); }
}

function computer(deviceId, peerId) {
  const results = new Map();
  const store = new Map(); // An update can change the web origin. Only host KV survives.
  const kv = computers[deviceId]?.kv || { text: '{}' };
  const self = { results, kv, store, onHostMessage: null };
  const cindy = {
    host: { call: async () => (directoryCalls++, { content: [{type:'text',text:JSON.stringify({crossDeviceAvailable:true,devices:[{deviceId:peerId,available,online:true}]})}] }) },
    targets: {resolve: async () => ({kind:'bot',id:targetId,label:'Reviewer'}), send: async x => {sent.push(x); if (uncertain) throw Object.assign(new Error(), {code:"DELIVERY_UNCERTAIN"}); return {accepted:true,delivery:'queue'};}},
    request: async () => ({ ok: true, context: { uiLocale: 'en' } }),
    node: { request: req => {
      if (req.method === 'office/delivery-identity') identityCalls++;
      return workerIntercept?.(req) || nodeRequest(req);
    } },
    send: async (message) => results.get(message.callId)(message),
    onHostMessage: (fn) => { self.onHostMessage = fn; },
    taskView: async () => ({ ok: true }),
    deviceSync: async (req) => {
      if (req.op === 'status') return { ok: true, online: true, maxBytes,
        peers: [{ deviceId: peerId, deviceName: "Other" }] };
      if (req.op === 'reply') {
        const data = req.data;
        assert(Buffer.byteLength(JSON.stringify(data)) <= Math.min(maxBytes, 49152));
        replies.get(req.requestId)({ ok: true, data: JSON.parse(JSON.stringify(data)) });
        return { ok: true };
      }
      if (req.op === 'request') {
        // Packets cross the wire as JSON, like the real channel.
        const intercepted = inboxIntercept?.(req);
        if (intercepted) return intercepted;
        assert(Buffer.byteLength(JSON.stringify(req.data)) <= 49152);
        const answer = await deliverPacket(deviceId, req.peer, req.data);
        if (autoCommit && liveCards.has(req.data.ticket) && answer.data?.ok && /-(save|resolve|undo)$/.test(req.data.action)) {
          await card(liveCards.get(req.data.ticket), 'delivery-sync');
        }
        return answer;
      }
      return { ok: false, errorCode: 'UNKNOWN' };
    },
  };
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'main.js'), 'utf8'), vm.createContext({
    cindy, console, clearTimeout, TextEncoder, crypto: globalThis.crypto,
    setTimeout,
    Date: class extends Date { static now() { return Date.now() + timeOffset; } },
    BroadcastChannel: class {
      constructor(name) { if (name === 'office-kit-remote-ppt') self.channel = this; }
      postMessage(msg) { if (msg.type === 'result') self.panelReply?.(msg); }
    },
    fetch: async (url, options) => {
      assert.equal(url, '/kv');
      if (options?.method === 'PUT') {
        assert(Buffer.byteLength(options.body) <= 65536);
        kv.text = options.body;
      }
      return { ok:true, json: async () => JSON.parse(kv.text) };
    },
    localStorage: { getItem: (k) => store.get(k) ?? null, setItem: (k, v) => store.set(k, String(v)) },
  }), { filename: 'main.js' });
  computers[deviceId] = self;
  return self;
}

let source = computer(SOURCE, RECEIVER);
let receiver = computer(RECEIVER, SOURCE);
const session = { session_id: 'sync', workdir: work, workdir_is_local: true, workdir_is_read_only: false };
let callId = 0;

async function call(on, label, name, args, expectError = false) {
  const id = `c${++callId}`;
  const reply = await new Promise((resolve) => {
    on.results.set(id, resolve);
    on.onHostMessage({ type: 'tool-call', callId: id, tool: name, args });
  });
  const failed = !reply.ok || Boolean(reply.result && reply.result.isError);
  const ok = failed === expectError;
  if (!ok) throw new Error(label + ' ' + JSON.stringify(reply).slice(0,450));
  console.log(`${ok ? 'ok  ' : 'FAIL'} ${label}${ok ? '' : ` -> ${JSON.stringify(reply).slice(0, 400)}`}`);
  on.results.delete(id);
  const r = reply.result || {};
  return r.structuredContent || r;
}
const panel = (label, op, fields, error) => call(receiver,label,'office_remote_ppt_ui',{op,...fields},error);
const card = (docId,op,fields={},error=false,ctx=session) => call(source,'card '+op,'presentation_ui',{op,docId,...fields,session_context:ctx},error);
async function share(label,input) {
  const ppt = input.endsWith('.pptx');
  const opened = await call(source,label,ppt?'presentation_open':'document_open',{input,delivery_device:RECEIVER,session_context:session});
  assert.equal(opened.deliveryStatus,'offered');
  const {deliveryId} = await call(receiver,'claim on viewing computer','office_receive',{action:'claim',offerId:opened.offerId});
  assert(deliveryId);
  const docs = await card(undefined,'state');
  const docId = docs.docs.find(d=>d.name===input).docId;
  liveCards.set(deliveryId,docId);
  return {share_id:deliveryId,docId,offerId:opened.offerId};
}

async function collaboration(input) {
  const original = fs.readFileSync(path.join(work,input));
  const {share_id:ticket,docId,offerId} = await share('deliver '+input,input);
  const at = {ticket,sourceDeviceId:SOURCE};
  const ppt = input.endsWith('.pptx');
  const kind = ppt?'deck':'doc';
  const action = (op,fields={},error=false)=>panel(input+' '+op,kind+'-'+op,{...at,...fields},error);
  assert.equal((await call(receiver,'idempotent claim','office_receive',{action:'claim',offerId})).deliveryId,ticket);
  timeOffset += 3600000;
  const list = await panel('still available after one hour','state',{});
  assert(list.docs.some(d=>d.docId===ticket && d.target==='Reviewer'));
  const state = await action('state');
  assert(state.panelAi && !state.readOnly && state.shared);
  if (ppt) {
    const page = await panel('partner slide preview','page',{...at,page:1});
    assert.match(page.renderer, /^OfficeCLI/);
    assert(page.image && !page.path && page.docId === ticket);
    inboxIntercept = () => ({ok:false,errorCode:'SYNC_TIMEOUT'});
    const failure = await panel('preview timeout','page',{...at,page:1},true);
    inboxIntercept = null;
    assert.match(JSON.stringify(failure), /Preview unavailable/);
  }
  const where = ppt ? {slideId:state.slides[0].slideId} : {unitId:state.lastUnitId,...(state.kind==='excel'?{range:'A1:J20'}:{})};
  const read = ()=>action(ppt?'slide':'unit',where);
  const unit = await read();
  const item = (unit.items || unit.shapes).find(i=>i.editable);
  const change = v=>ppt?{changes:[{shapeId:item.id,paragraphs:item.paragraphs.map(()=>v)}]}:{edits:[{id:item.id,value:v}]};
  const ask = {...where,baseVersion:unit.version,instruction:'Update the text',...(ppt?{selection:{shapeId:item.id}}:{targetId:item.id})};
  const r = await action('ask',ask);
  assert(r.sent && sent.at(-1).target.id===targetId);
  const request_id = r.request.requestId;
  const changes = ppt?{changes:[{shape_id:item.id,paragraphs:item.paragraphs.map(()=>'Revised') }]}:change('421');
  const readTool = ppt?'presentation_read_slide':'document_read_section';
  const proposeTool = ppt?'presentation_propose_slide_edit':'document_propose_edit';
  const snapshot = await call(source,'read by request',readTool,{request_id,session_context:session});
  const other = (ppt ? snapshot.slide.shapes : snapshot.unit.items).find(i => i.editable && (i.shape_id || i.id) !== item.id);
  if (other) {
    const outside = ppt ? {changes:[{shape_id:other.shape_id,paragraphs:other.paragraphs.map(()=>'Wrong')}]} : {edits:[{id:other.id,value:'Wrong'}]};
    await call(source,'reject proposal outside selection',proposeTool,{request_id,...outside,session_context:session},true);
  }
  await call(source,'wrong session blocked',readTool,{request_id,session_context:{...session,session_id:'other'}},true);
  await call(source,'proposal',proposeTool,{request_id,...changes,session_context:session});
  assert((await action('state')).requests.some(r=>r.status==='proposed'));
  let packets = [];
  inboxIntercept = req => { packets.push(req.data); };
  autoCommit = false;
  const applied = await action('resolve',{requestId:request_id,action:'apply'});
  assert.equal(applied.status,'applied');
  assert.equal(packets.length, 1, 'inactive card saves directly without polling');
  const applyId = packets[0].opId;
  const sibling = path.join(work,input.replace(/(\.[^.]+)$/, '.edited$1'));
  assert(!fs.existsSync(sibling));
  const files = fs.readdirSync(path.join(sandbox,'home','.cindy-office-kit','documents'), {recursive:true});
  assert(files.some(f => path.basename(f) === path.basename(sibling)));
  source = computer(SOURCE, RECEIVER);
  receiver = computer(RECEIVER, SOURCE);
  assert.equal((await read()).version,applied.version);
  assert.notEqual(applied.version,unit.version);
  const locked = { ...session, workdir_is_read_only: true };
  assert((await card(docId,'delivery-sync',{},false,locked)).managed);
  await action('undo',{undoId:(await action('state')).undo.id},true);
  assert(!fs.existsSync(sibling));
  const summary = await call(source, 'inspect saved apply', 'office_delivery_status', {deliveryId:ticket,opId:applyId,session_context:session});
  assert(summary.published && summary.operation === 'saved');
  const first = fs.readFileSync(sibling);
  assert(!first.equals(original));
  const undone = await action('undo',{undoId:(await action('state')).undo.id});
  if (ppt) assert.equal(undone.slideNumber,state.slides[0].number);
  const baseline = (await read()).version;
  assert.equal(baseline,unit.version);
  const changeSet = {...where,baseVersion:baseline,...change('582')};
  const saved = await action('save',changeSet);
  assert.notEqual(saved.version,baseline);
  assert.equal((await read()).version,saved.version);
  await action('save',changeSet,true);
  assert(first.equals(fs.readFileSync(sibling)));
  assert((await card(docId,'delivery-sync')).published);
  assert(!(await card(docId,'delivery-sync')).published);
  assert(!first.equals(fs.readFileSync(sibling)));
  inboxIntercept = null;
  autoCommit = true;
  assert(original.equals(fs.readFileSync(path.join(work,input))));
  available=false; await action('state',{},true); available=true;
  targetId='different'; await action('ask',ask,true); targetId='companion';
  await call(source,'stop','office_delivery_stop',{deliveryId:ticket,session_context:session});
  await action('state',{},true);
}
async function recovery() {
  const name = 'recovery.docx';
  const file = path.join(work, name);
  fs.copyFileSync(path.join(work, 'sample-report.docx'), file);
  const {share_id: ticket, docId, offerId} = await share('recovery delivery', name);
  const at = { ticket, sourceDeviceId: SOURCE };
  const state = () => panel('recovery state', 'doc-state', at);
  timeOffset += 130000;
  await call(receiver, 'expired handoff rejected', 'office_receive', { action: 'claim', offerId }, true);
  const reload = () => { source = computer(SOURCE, RECEIVER); receiver = computer(RECEIVER, SOURCE); };
  reload();
  assert((await state()).readOnly);
  await card(docId, 'delivery-sync');
  const current = await state();
  assert(!current.readOnly);
  const unitId = current.lastUnitId;
  const unit = () => panel('recovery read', 'doc-unit', {...at, unitId});
  const before = await unit();
  const id = before.items.find(i=>i.editable).id;
  const fields = { unitId, baseVersion:before.version, targetId:id, instruction:'Test receipt' };
  const start = sent.length;
  uncertain = true;
  const r = await panel('uncertain target receipt', 'doc-ask', { ...at, ...fields });
  uncertain = false;
  assert(!r.sent && !r.fallback && r.request.delivery === 'uncertain');
  assert((await state()).requests.some(x => x.progress?.phase === 'uncertain'));
  assert.equal(sent.length, start + 1);
  await panel('withdraw request','doc-cancel',{...at,requestId:r.request.requestId});
  let packet;
  inboxIntercept = req => {
    if (req.data.action !== 'doc-save') return;
    packet = req.data;
    return (async () => {
      const result = await deliverPacket(RECEIVER, SOURCE, packet);
      assert(result.data.result.version);
      return {ok:false, errorCode:'SYNC_TIMEOUT'};
    })();
  };
  await panel('lost reply reconciled by operation id','doc-save', { ...at, unitId, baseVersion:before.version, edits:[{id,value:'Saved once'}] });
  inboxIntercept = null;
  reload();
  const replay = await deliverPacket(RECEIVER, SOURCE, packet);
  assert(replay.data.ok && replay.data.result.version);
  const mismatch = await deliverPacket(RECEIVER, SOURCE, {...packet,fields:{...packet.fields,edits:[{id,value:'Different'}]}});
  assert.equal(mismatch.data.code,'INVALID_SYNC_PACKET');
  assert.equal((await unit()).items.find(i=>i.id===id).value,'Saved once');
  await card(docId, 'delivery-sync');
  let uploads = 0, downloads = 0;
  inboxIntercept = req => {
    if (req.data.action === 'chunk') downloads++;
    if (req.data.action !== 'upload') return;
    uploads++;
    return (async () => {
      const answer = await deliverPacket(RECEIVER,SOURCE,req.data);
      return answer;
    })();
  };
  const value = '中'.repeat(16600);
  await panel('large multi-part save','doc-save',{ ...at, unitId, baseVersion:replay.data.result.version, edits:[{id,value}] });
  assert.equal((await unit()).items.find(i=>i.id===id).value,value);
  assert(uploads > 1 && downloads > 0);
  inboxIntercept = null;
  const online = await unit();
  available = false;
  await panel('save while disconnected', 'doc-save', { ...at, unitId, baseVersion:online.version, edits:[{id,value:'Offline draft'}] }, true);
  reload();
  available = true;
  await card(docId, 'delivery-sync');
  const local = (await state()).saveTo.draft;
  assert(local.retry && local.preview.includes('Offline draft'));
  const other = before.items.find(i=>i.editable && i.id!==id);
  const blocked = await panel('another edit cannot overwrite a recovered draft','doc-save', {
    ...at, unitId, baseVersion:online.version, edits:[{id:other.id,value:'Different'}]
  },true);
  assert.equal(blocked.code,'DRAFT_PENDING');
  receiver = computer(RECEIVER, SOURCE);
  assert.equal((await state()).saveTo.draft.opId,local.opId);
  assert.equal((await unit()).version, online.version);
  await panel('restore offline draft after restart','retry-draft',{...at,opId:local.opId});
  assert.equal((await unit()).items.find(i=>i.id===id).value,'Offline draft');
  assert(!(await state()).saveTo.draft);
  autoCommit = false;
  const live = await unit();
  await panel('new private revision', 'doc-save', { ...at, unitId, baseVersion:live.version, edits:[{id,value:'Keep both'}] });
  const sibling = path.join(work, 'recovery.edited.docx');
  const external = fs.readFileSync(file);
  fs.writeFileSync(sibling, external);
  const conflict = await card(docId,'delivery-sync', {}, true);
  assert.equal(conflict.code, 'VERSION_CONFLICT');
  assert(fs.readFileSync(sibling).equals(external));
  assert.equal((await unit()).items.find(i=>i.id===id).value,'Keep both');
  const swapped = file+'.new';
  fs.copyFileSync(file, swapped); fs.renameSync(swapped, file);
  await panel('replaced original rejected','doc-state',at,true);
  await call(source,'stop replaced file','office_delivery_stop',{deliveryId:ticket,session_context:session});
}
async function journalRecovery() {
  const store = crypto.randomUUID(), id = crypto.randomUUID();
  const request = async params => {
    const rpc = await nodeRequest({method:'office/collaboration-store',params:{store,...params}});
    assert(rpc.result.ok,JSON.stringify(rpc.result).slice(0,200));
    return rpc.result.result;
  };
  const put = async changes => {
    const text = JSON.stringify(changes);
    for (let offset=0;offset<text.length;offset+=100000) {
      await request({op:'write',offset,chunk:text.slice(offset,offset+100000),end:offset+100000>=text.length});
    }
  };
  const read = async () => {
    let text = '';
    for (;;) {
      const part = await request({op:'read',offset:text.length});
      text += part.chunk;
      if (part.end) return JSON.parse(text);
    }
  };
  const draft = 'test'.repeat(60000);
  await put([['inbox',id,{draft}]]);
  for (let n=1;n<=130;n++) await put([['receipts',id,{n}]]);
  const dir = path.join(sandbox,'home','.cindy-office-kit','collaboration',store);
  const files = fs.readdirSync(dir).filter(f=>f.endsWith('.delta'));
  assert(files.length<64 && files.every(f=>fs.statSync(path.join(dir,f)).size<200));
  await request({op:'write',offset:0,chunk:'[[',end:false});
  const restored = await read();
  assert.equal(restored.inbox[id].draft,draft);
  assert.equal(restored.receipts[id].n,130);
  await put([['inbox',id,null]]);
  assert(!(await read()).inbox[id]);
  console.log('ok   compacted journal, partial write, incremental updates and deletion');
}

async function retentionAndStop() {
  const input = 'retained.docx';
  fs.copyFileSync(path.join(work, 'sample-report.docx'), path.join(work, input));
  const { share_id: ticket, docId } = await share('retain delivery', input);
  const at = { ticket, sourceDeviceId:SOURCE, unitId:'w1' };
  const read = () => panel('retained document', 'doc-unit', at);
  const save = (baseVersion,value) => panel('edit retained document','doc-save',{
    ...at, baseVersion, edits:[{id:'p4',value}]
  });
  autoCommit = false;
  try {
    await save((await read()).version, 'Survives eviction');
    for (let n=0;n<13;n++) {
      const name = 'other-'+n+'.docx';
      fs.copyFileSync(path.join(work,input),path.join(work,name));
      await call(source,'fill preview cache','document_open',{input:name,session_context:session});
    }
    source = computer(SOURCE,RECEIVER);
    const unit = await read();
    assert.equal(unit.items.find(i=>i.id==='p4').value,'Survives eviction');
    const reopened = await share('reopen retained document',input);
    assert.equal(reopened.docId,docId);
    assert.equal(reopened.share_id,ticket);
    let release, signal;
    const started = new Promise(resolve=>{signal=resolve;});
    const gate = new Promise(resolve=>{release=resolve;});
    workerIntercept = req => {
      if (req.method === 'doc/save') { signal(); return gate.then(()=>nodeRequest(req)); }
    };
    const writing = save(unit.version,'Last accepted edit');
    await Promise.race([started,writing.then(()=>assert.fail('save bypassed worker'))]);
    let stopped = false;
    const stopping = call(source,'stop during save','office_delivery_stop',{deliveryId:ticket,session_context:session})
      .then(r=>{stopped=r.stopped;});
    await new Promise(resolve=>setImmediate(resolve));
    assert(!stopped);
    release();
    await Promise.all([writing,stopping]);
    assert(stopped);
    await panel('no more writes after stop','doc-save',{...at,baseVersion:unit.version,edits:[]},true);
    const latest = await call(source,'read stopped document','document_read_section',{input,session_context:session});
    assert.equal(latest.unit.items.find(i=>i.id==='p4').value,'Last accepted edit');
  } finally { autoCommit = true; workerIntercept = null; }
}

async function packetBudget() {
  const {share_id:ticket} = await share('large image delivery','deck.pptx');
  const at = {ticket,sourceDeviceId:SOURCE,chunk:'0'.repeat(32),offset:0};
  const data = Buffer.alloc(600 * 1024, 42).toString('base64');
  const chunks = [];
  workerIntercept = req => req.method === 'office/image-chunk' &&
    Promise.resolve({ok:true,result:{ok:true,result:{data,next:null,size:614400}}});
  let active = 0, peak = 0;
  inboxIntercept = req => {
    chunks.push(req.data);
    peak = Math.max(peak,++active);
    return deliverPacket(RECEIVER,SOURCE,req.data).finally(()=>{active--;});
  };
  try {
    directoryCalls = identityCalls = 0;
    assert.equal((await panel('600 KiB preview','image-chunk',at)).data,data);
    assert(chunks.length <= 18 && peak === 2);
    assert(directoryCalls < 10 && identityCalls < 10);
    console.log('preview requests / directory / identity',chunks.length,directoryCalls,identityCalls);
    chunks.length = 0;
    maxBytes = 16384;
    assert.equal((await panel('smaller host packet limit','image-chunk',at)).data,data);
    assert(chunks.length > 18);
  } finally { workerIntercept = inboxIntercept = null; maxBytes = 65536; }
  await call(source,'stop image delivery','office_delivery_stop',{deliveryId:ticket,session_context:session});
}

async function localPanel(op, args = {}) {
  const reqId='test-'+ ++callId;
  const msg=await new Promise(resolve=>{
    receiver.panelReply=resolve;
    receiver.channel.onmessage({data:{to:'brain',op:'local',reqId,args:{op,...args}}});
  });
  assert(msg.ok, msg.message);
  return msg.data;
}
async function reverseSelection(input) {
  const file = path.join(sandbox,'home',input);
  fs.copyFileSync(path.join(work,input),file);
  const original = fs.readFileSync(file);
  const {docId} = await localPanel('open-file',{path:file});
  const ppt = input.endsWith('pptx');
  const action = (op,fields={})=>localPanel((ppt?'deck-':'doc-')+op,{...fields,docId});
  const state=await action('state');
  const where=ppt?{slideId:state.slides[0].slideId}:{unitId:state.lastUnitId};
  const read=()=>action(ppt?'slide':'unit',where);
  const unit=await read();
  const item=(unit.items||unit.shapes).find(i=>i.editable);
  const r=await action('ask',{...where,partnerDevice:SOURCE,baseVersion:unit.version,instruction:'Revise',
    ...(ppt?{selection:{shapeId:item.id}}:{targetId:item.id})});
  assert(r.selected);
  const attach=(action,args={})=>call(source,'reverse '+action,'office_attach_selection',{session_context:session,action,...args});
  const {offerId}=await attach('prepare',{ownerDevice:RECEIVER});
  const {selectionRef}=await call(receiver,'selected reference','office_receive',{action:'selected',offerId});
  let accepted;
  inboxIntercept = req => {
    if (req.data.action !== 'attach') return;
    return deliverPacket(SOURCE,RECEIVER,req.data).then(reply => {
      accepted = reply.data.result.request_id;
      return { ok:false, errorCode:'SYNC_TIMEOUT' };
    });
  };
  await call(source,'lost selection receipt','office_attach_selection',{
    session_context:session,action:'claim',offerId,selectionRef
  },true);
  inboxIntercept = null;
  const {request_id}=await attach('claim',{offerId,selectionRef});
  assert.equal(request_id,accepted);
  assert.equal((await attach('claim',{offerId,selectionRef})).request_id,accepted);
  const query={request_id,session_context:session};
  const readTool=ppt?'presentation_read_slide':'document_read_section';
  const result=await call(source,'read selection',readTool,query);
  assert.equal((ppt?result.slide.shapes:result.unit.items).length,1);
  assert(!JSON.stringify(result).includes(sandbox));
  await call(source,'no other conversation',readTool,{...query,session_context:{...session,session_id:'wrong'}},true);
  const changes=ppt?{changes:[{shape_id:item.id,paragraphs:item.paragraphs.map(()=>'Partner')}]}:{edits:[{id:item.id,value:'619'}]};
  await call(source,'submit suggestion',ppt?'presentation_propose_slide_edit':'document_propose_edit',{...query,...changes});
  assert.equal((await read()).version,unit.version);
  await action('resolve',{requestId:request_id,action:'apply'});
  assert.notEqual((await read()).version,unit.version);
  assert(original.equals(fs.readFileSync(file)));
  console.log('ok   reverse review',input);
}
(async()=>{
  try {
    if (process.argv.includes('--pair')) return await require('./pair.cjs')({
      source, receiver, work, sandbox, call, card, panel, localPanel, session, SOURCE, RECEIVER, deliverPacket,
      intercept: fn => { inboxIntercept = fn; }, setCommit: enabled => { autoCommit = enabled; },
    });
    if (process.argv.includes('--handoff')) {
      autoCommit = false;
      return await require('./handoff.cjs')({ source, session, share, panel, SOURCE, advance: ms => { timeOffset += ms; } });
    }
    if (process.argv.includes('--cards')) return await require('./cards.cjs')({source,session,work});
    if (process.argv.includes('--browser')) return await require('./sidebar.cjs')({source,receiver,share,session,work,intercept: fn=>{inboxIntercept=fn;}, forward: req=>deliverPacket(RECEIVER,SOURCE,req.data)});
    for (const file of ['sample-report.docx','budget.xlsx','deck.pptx']) await reverseSelection(file);
    await call(source,'no foreground fallback','document_open',{input:'sample-report.docx'},true);
    for (const file of ['sample-report.docx','budget.xlsx','deck.pptx']) await collaboration(file);
    await recovery();
    await retentionAndStop();
    await packetBudget();
    await journalRecovery();
    console.log('all checks passed');
  } finally {
    const closed = new Promise(resolve=>child.once('close',resolve));
    child.stdin.end(); await closed;
    fs.rmSync(sandbox,{recursive:true,force:true});
  }
})();
