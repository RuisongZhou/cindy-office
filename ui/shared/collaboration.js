// Partner edits are saved by the source plugin. The source card mirrors them into the task.
(() => {
  const P = window.OfficePreview;
  const line = document.getElementById('saveTo');
  if (!P?.embed || !line) return;
  const bar = document.createElement('div');
  bar.className = 'office-collaboration';
  bar.hidden = true;
  line.after(bar);
  let current, timer, running, picker, shownDraft;
  const zh = () => P.lang === 'zh';
  const button = (text, run) => {
    const b = document.createElement('button');
    b.type = 'button'; b.textContent = text;
    b.onclick = async () => {
      b.disabled = true;
      try { await run(); } catch (e) { P.setStatus(e.message, true); }
      finally { b.disabled = false; }
    };
    return b;
  };
  function renderPanel(info) {
    const docId = info.docId;
    bar.hidden = false;
    bar.classList.remove('has-draft');
    if (info.saveTo.remote) {
      const draft = info.saveTo.draft;
      if (draft) {
        bar.classList.add('has-draft');
        const recover = async op => {
          if (current !== docId || shownDraft !== draft.opId) return;
          if (P.hooks.leave && !await P.hooks.leave()) return;
          await P.ask(op, { docId, opId: draft.opId });
          if (current === docId) await P.hooks.reload();
        };
        bar.append([zh() ? '未写回的本机草稿' : 'Unpublished local draft', draft.location, draft.preview].filter(Boolean).join(' · '));
        if (draft.retry) bar.append(button(zh() ? '按原版本重试' : 'Retry original save', () => recover('retry-draft')));
        bar.append(button(zh() ? '清除本机草稿' : 'Delete local draft', () => recover('discard-draft')));
      }
      const tag = document.createElement('span');
      tag.className = 'oc-tag';
      const dot = document.createElement('span');
      dot.className = 'oc-dot';
      dot.setAttribute('aria-hidden', 'true');
      tag.append(dot, zh() ? '伙伴自动保存' : 'Partner AutoSave');
      bar.append(tag,
        button(zh() ? '隐藏' : 'Hide', () => leave('hide')),
        button(zh() ? '停止协作' : 'Stop sharing', () => leave('stop')));
      async function leave(op) {
        if (P.hooks.leave && !await P.hooks.leave()) return;
        await P.ask(op, { docId });
        P.hooks.close?.(); P.clearDoc(); window.OfficeFileBrowser.open();
      }
      return;
    }
    const partnerBtn = button(zh() ? '交给伙伴修改' : 'Partner edit', async () => {
      const { devices } = await P.ask('peers');
      if (current !== docId) return;
      if (!devices.length) throw new Error(zh() ? '没有可用的同账号电脑。' : 'No available computers on this account.');
      picker?.remove();
      picker = document.createElement('select');
      picker.setAttribute('aria-label', zh() ? '改稿电脑' : 'Review computer');
      picker.add(new Option(zh() ? '本机任务' : 'Local task', ''));
      for (const d of devices) picker.add(new Option(d.deviceName + ' · ' + d.deviceId.slice(-6), d.deviceId));
      picker.onchange = () => P.setStatus(picker.value ? (zh() ? '选中内容，点击「AI 修改」并输入要求。' : 'Select content and click Ask AI.') : '');
      bar.append(picker);
      picker.focus();
    });
    partnerBtn.title = zh() ? '选择另一台同账号电脑协作修改此文件' : 'Choose a partner computer on this account to review edits';
    bar.append(partnerBtn);
  }
  async function poll() {
    clearTimeout(timer);
    const docId = current;
    if (!docId || P.embed.panel || running) return;
    running = true;
    try {
      if (document.hidden || P.embed.editing === false || document.body.classList.contains('browsing')) return;
      const { linked, published } = await P.ask('delivery-sync', { docId });
      if (current !== docId) return;
      if (!linked) current = null;
      if (published) P.setStatus(zh() ? '伙伴文档已同步到原件旁的编辑副本。' : 'Partner changes synced to the copy beside the original.');
    } catch (error) {
      if (current === docId) P.setStatus(error.message, true);
    } finally {
      running = false;
      if (current && !P.embed.panel) timer = setTimeout(poll, 2500);
    }
  }
  window.officeCollaboration = {
    partner: id => id === current ? picker?.value : undefined,
    show(info) {
      if (info?.docId === current && shownDraft === info?.saveTo?.draft?.opId) return;
      shownDraft = info?.saveTo?.draft?.opId;
      clearTimeout(timer); current = info?.docId; picker = null;
      bar.hidden = true; bar.classList.remove('has-draft'); bar.replaceChildren();
      if (!current || P.embed.task) return;
      if (P.embed.panel) renderPanel(info);
      else poll();
    },
  };
  window.addEventListener('pagehide', () => { clearTimeout(timer); current = null; });
})();
