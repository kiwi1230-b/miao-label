(() => {
  'use strict';
  const C = globalThis.MiaoCore, U = globalThis.MiaoUI, B = U.bench;
  const { esc } = U;
  const kindShort = { consistency:'一致性', quality:'质量', caption:'反推', ranking:'排序' };
  const sampleBase = 'samples/t2i_trial_20261128/';
  const same = (a, b) => a && b && C.keyOf(a) === C.keyOf(b);

  function openImage(root, workbook, initial, callbacks) {
    const controller = new AbortController();
    const on = (target, event, handler, options = {}) => target.addEventListener(event, handler, { signal:controller.signal, ...options });
    let project = initial, selected = null, saving = false, view = 0, compare = false, drawing = false, drag = null, selectedAt = 0;
    const edits = new Map(), originals = new Map(), urls = new Map(), blobs = [];
    const hist = B.history(() => historyButtons());
    B.shell(root, { project, kind:'image',
      tools:B.button('select', '➤', '选择', 'on') + B.button('box', '▭', '框选缺陷 (B)') + B.button('compare', '◫', '单图 / 对比 (C)'),
      stage:'<div class="prompt-card" id="prompt"></div><div class="viewer" id="viewer"></div>' +
        '<input type="file" id="folder" webkitdirectory multiple hidden><input type="file" id="files" accept="image/*" multiple hidden>',
      bottom:'<div class="strip" id="strip"></div>' });
    const get = (s) => U.$(s, root);
    const editor = get('#editor'), viewer = get('#viewer'), strip = get('#strip');
    const tasks = () => C.taskList(workbook, project);
    const status = () => C.progress(workbook, project);
    const read = (task, role) => C.readField(workbook, project, task, role);
    const key = () => C.keyOf(selected);
    const originalDraft = (task) => {
      if (!originals.has(C.keyOf(task))) originals.set(C.keyOf(task), C.draftForImage(workbook, project, task));
      return originals.get(C.keyOf(task));
    };
    const draft = () => {
      if (!edits.has(key())) edits.set(key(), structuredClone(originalDraft(selected)));
      return edits.get(key());
    };
    const canEdit = (role) => !saving && C.canWrite(workbook, project, selected, role);
    const images = () => C.imageList(workbook, project, selected);
    const groupImages = () => C.groupImages(workbook, project, selected);
    const letter = (ref) => C.letterOf(groupImages(), ref);

    // ---------------------------------------------------------------- 图片来源
    async function sourceOf(ref) {
      if (urls.has(ref)) return urls.get(ref);
      let url = '';
      if (/^(https?:|data:)/i.test(ref)) url = ref;
      else if (Object.hasOwn(workbook.parts, ref)) {
        url = URL.createObjectURL(new Blob([workbook.parts[ref]]));
        blobs.push(url);
      } else {
        const saved = await C.storage.getMedia(project.id, C.basename(ref)).catch(() => null);
        if (saved) { url = URL.createObjectURL(saved); blobs.push(url); }
        else if (project.demo) url = sampleBase + ref.replace(/^\.?\//, '');
      }
      urls.set(ref, url);
      return url;
    }
    async function bind(files) {
      let count = 0;
      for (const file of files) {
        if (!/^image\//.test(file.type) && !/\.(png|jpe?g|webp|gif|bmp)$/i.test(file.name)) continue;
        await C.storage.putMedia(project.id, file.name, file);
        count++;
      }
      urls.clear();
      U.toast(count ? '已绑定 ' + count + ' 张图片' : '没有找到图片', !count);
      drawViewer();
      drawStrip();
    }

    // ---------------------------------------------------------------- 编辑区
    function historyButtons() {
      if (!selected) return;
      get('[data-action=undo]').disabled = saving || !hist.can(key(), true);
      get('[data-action=redo]').disabled = saving || !hist.can(key(), false);
    }
    function snapshot() { hist.push(key(), draft()); }
    function set(field, value) {
      if (saving || draft()[field] === value) return;
      snapshot();
      draft()[field] = value;
      drawEditor();
      drawViewer();
    }
    const field = (role, label, value, rows = 3, extra = '') => '<div class="field"><label for="edit-' + role + '">' + esc(label) +
      extra + '</label><textarea id="edit-' + role + '" data-field="' + role + '" rows="' + rows + '" maxlength="32767"' +
      (canEdit(role) ? '' : ' disabled') + '>' + esc(value) + '</textarea></div>';
    function scores(role, label) {
      const value = String(draft()[role] || '');
      return '<div class="field"><div class="field-label">' + esc(label) + '</div><div class="scores">' + [1, 2, 3, 4, 5].map((n) =>
        '<button type="button" data-score="' + n + '" data-role="' + role + '" class="' + (value === String(n) ? 'on' : '') +
        '" aria-pressed="' + (value === String(n)) + '"' + (canEdit(role) ? '' : ' disabled') + '>' + n + '</button>').join('') + '</div></div>';
    }
    function tree() { return C.tagTree(workbook, project.config, project, C.mapFor(project, selected), selected.row); }
    function tagChips() {
      const d = draft(), nodes = tree().flat.filter((node) => node.selectable && !node.children.length).slice(0, 8);
      const known = new Set(nodes.map((node) => node.value));
      const chip = (value, label, title) => '<button type="button" class="chip' + (d.tags.includes(value) ? ' on' : '') +
        '" data-tag="' + esc(value) + '" title="' + esc(title || value) + '" aria-pressed="' + d.tags.includes(value) + '"' +
        (canEdit('tags') ? '' : ' disabled') + '>' + esc(label) + '</button>';
      return nodes.map((node) => chip(node.value, node.path.slice(-2).join(' / '), node.note || node.value)).join('') +
        d.tags.filter((value) => !known.has(value)).map((value) => chip(value, value)).join('') +
        '<button type="button" class="chip" data-action="tags" title="全部标签" aria-label="全部标签">⋯</button>';
    }
    function drawEditor() {
      const d = draft(), group = groupImages();
      let body = '';
      if (d.kind === 'consistency') {
        const parts = read(selected, 'prompt').split(/[，,。；;、\n]+/).map((part) => part.trim()).filter(Boolean);
        body = scores('consistency', '一致性') + (parts.length ? '<div class="field"><div class="field-label">提示词要素</div><div class="chips">' +
          parts.map((part) => '<button type="button" class="chip ghosted" data-missing="' + esc(part) + '" title="插入为缺失">' + esc(part) +
          '</button>').join('') + '</div></div>' : '') + field('mismatch', '缺失或错误', d.mismatch, 3);
      } else if (d.kind === 'quality') {
        const boxes = C.parseRegions(d.regions);
        body = scores('aesthetic', '画面质量') + '<div class="field"><div class="field-label"><span>缺陷框</span>' +
          '<button type="button" class="mini' + (drawing ? ' on' : '') + '" data-action="box">' + (drawing ? '框选中' : '框选') + '</button></div>' +
          '<div class="chips">' + (boxes.length ? boxes.map((_, i) => '<span class="chip box-chip">区域 ' + (i + 1) +
            '<button type="button" data-remove-box="' + i + '" aria-label="删除区域 ' + (i + 1) + '">×</button></span>').join('') :
            '<span class="muted-chip">无</span>') + '</div></div>' + field('defect', '缺陷说明', d.defect, 3);
      } else if (d.kind === 'caption') {
        const length = String(d.caption || '').replace(/\s/g, '').length;
        body = field('caption', '反推提示词', d.caption, 6, '<span class="count">' + length + ' 字</span>');
      } else {
        const order = C.rankingOrder(d.ranking), own = images().map((ref) => letter(ref));
        body = '<div class="field"><div class="field-label"><span>排序</span><button type="button" class="mini" data-action="clear-rank">重排</button></div>' +
          '<div class="rank-line">' + (order.length ? order.map((l, i) => '<span class="rank-pill' + (i === 0 ? ' best' : '') + '">' +
            esc(l) + '</span>').join('<i>›</i>') : '<span class="muted-chip">依次点图或按 ' + own.join(' / ') + '</span>') + '</div></div>' +
          (order[0] ? '<div class="field"><div class="field-label">最佳</div><div class="best-name">' +
            esc(C.basename(group[C.LETTERS.indexOf(order[0])] || '')) + '</div></div>' : '') + field('reason', '排序理由', d.reason, 3);
      }
      editor.innerHTML = '<h4>' + esc(C.imageKinds[d.kind]) + '</h4>' + body +
        '<div class="field"><div class="field-label">标签</div><div class="chips">' + tagChips() + '</div></div>';
      historyButtons();
    }

    // ---------------------------------------------------------------- 看图区
    async function drawViewer() {
      if (!selected) return;
      const d = draft(), list = images(), token = key();
      const showAll = compare || (d.kind === 'ranking' && list.length > 1);
      const shown = showAll ? list : [list[Math.min(view, list.length - 1)]].filter(Boolean);
      const order = C.rankingOrder(d.ranking);
      if (!list.length) { viewer.innerHTML = '<div class="media-empty"><span>本条没有图片</span></div>'; return; }
      const sources = await Promise.all(shown.map(sourceOf));
      if (token !== key() || controller.signal.aborted) return;
      const missing = sources.some((src) => !src);
      const boxes = d.kind === 'quality' && !showAll ? C.parseRegions(d.regions) : [];
      viewer.className = 'viewer' + (showAll ? ' compare n' + Math.min(shown.length, 4) : '') + (drawing && !showAll ? ' drawing' : '');
      viewer.innerHTML = shown.map((ref, i) => {
        const l = letter(ref), rank = order.indexOf(l);
        return '<figure class="shot' + (d.kind === 'ranking' ? ' rankable' : '') + '" data-ref="' + esc(ref) + '" data-letter="' + esc(l) + '">' +
          '<div class="frame">' + (sources[i] ? '<img src="' + esc(sources[i]) + '" alt="' + esc(C.basename(ref)) + '" draggable="false">' :
            '<div class="img-missing">' + esc(C.basename(ref)) + '</div>') +
          boxes.map((box, n) => '<div class="defect-box" style="left:' + box[0] + '%;top:' + box[1] + '%;width:' + box[2] + '%;height:' + box[3] +
            '%"><span>' + (n + 1) + '</span></div>').join('') + '<div class="draw-layer"></div></div>' +
          '<figcaption><b>' + esc(l) + '</b>' + esc(C.basename(ref)) + (rank >= 0 ? '<em class="rank-badge' + (rank === 0 ? ' best' : '') + '">' +
            (rank + 1) + '</em>' : '') + '</figcaption></figure>';
      }).join('') + (missing ? '<div class="bind-bar"><button class="ghost" data-action="folder">绑定图片文件夹</button>' +
        '<button class="plain" data-action="files">选择图片</button></div>' : '');
      get('[data-action=box]').classList.toggle('on', drawing);
      get('[data-action=box]').disabled = d.kind !== 'quality' || showAll || !canEdit('regions');
      get('[data-action=compare]').classList.toggle('on', showAll);
    }
    async function drawStrip() {
      const group = groupImages(), rows = C.groupOf(workbook, project, selected);
      const sources = await Promise.all(group.map(sourceOf));
      if (controller.signal.aborted) return;
      const current = images();
      const done = (task) => C.isComplete(workbook, project, task);
      strip.innerHTML = '<div class="thumbs">' + group.map((ref, i) => '<button type="button" class="strip-thumb' +
        (current[view] === ref && !compare ? ' on' : '') + (current.includes(ref) ? '' : ' dim') + '" data-thumb="' + esc(ref) + '" title="' +
        esc(C.basename(ref)) + '">' + (sources[i] ? '<img src="' + esc(sources[i]) + '" alt="">' : '<span class="img-missing"></span>') +
        '<b>' + C.LETTERS[i] + '</b></button>').join('') + '</div><div class="group-tasks">' + rows.map((task) =>
        '<button type="button" class="gtask' + (same(task, selected) ? ' on' : '') + (done(task) ? ' done' : '') + '" data-task="' +
        esc(C.keyOf(task)) + '"><i></i>' + esc(kindShort[C.imageKind(read(task, 'type'))] || '标注') + ' · ' +
        esc(C.imageList(workbook, project, task).map((ref) => C.letterOf(group, ref)).join('')) + '</button>').join('') + '</div>';
    }
    function drawPrompt() {
      const prompt = read(selected, 'prompt'), negative = read(selected, 'negative'), model = read(selected, 'model');
      get('#prompt').innerHTML = '<span class="badge-prompt">提示词</span><p>' + esc(prompt || '—') + '</p>' +
        (negative ? '<span class="neg" title="负向提示词：' + esc(negative) + '">负向</span>' : '') +
        (model ? '<span class="neg" title="' + esc(model) + '">模型</span>' : '');
    }
    function drawProgress() {
      const list = tasks(), { done, total } = status();
      const index = list.findIndex((task) => same(task, selected));
      B.progressBar(root, read(selected, 'id'), done, total, index, list.length);
      get('[data-action=prev]').disabled = index <= 0 || saving;
      get('[data-action=next]').disabled = index >= list.length - 1 || saving;
      get('[data-action=save]').disabled = saving;
    }
    function choose(task, force = false) {
      if (!task || saving) return;
      if (!same(task, selected) || force) {
        selected = task;
        view = 0;
        drawing = false;
        compare = false;
        selectedAt = performance.now();
      }
      drawProgress();
      drawPrompt();
      drawEditor();
      drawViewer();
      drawStrip();
    }
    function step(delta) {
      const list = tasks(), index = list.findIndex((task) => same(task, selected));
      choose(list[index + delta]);
    }

    // ---------------------------------------------------------------- 操作
    function toggleTag(value) {
      if (!canEdit('tags')) return;
      snapshot();
      const tags = draft().tags;
      draft().tags = tags.includes(value) ? tags.filter((tag) => tag !== value) : [...tags, value];
      drawEditor();
    }
    function rank(letterValue) {
      const d = draft();
      if (d.kind !== 'ranking' || !canEdit('ranking')) return;
      const own = images().map((ref) => letter(ref));
      if (!own.includes(letterValue)) return;
      const order = C.rankingOrder(d.ranking);
      set('ranking', (order.includes(letterValue) ? order.filter((l) => l !== letterValue) : [...order, letterValue]).join('>'));
    }
    function score(value) {
      const d = draft();
      const role = d.kind === 'consistency' ? 'consistency' : d.kind === 'quality' ? 'aesthetic' : '';
      if (role && canEdit(role)) set(role, String(value));
    }
    function startBox(event) {
      if (!drawing || event.button !== 0) return;
      const frame = event.target.closest('.frame');
      if (!frame) return;
      const bounds = frame.querySelector('img')?.getBoundingClientRect() || frame.getBoundingClientRect();
      const x = (event.clientX - bounds.left) / bounds.width * 100, y = (event.clientY - bounds.top) / bounds.height * 100;
      if (x < 0 || y < 0 || x > 100 || y > 100) return;
      event.preventDefault();
      const ghost = document.createElement('div');
      ghost.className = 'defect-box ghost';
      frame.append(ghost);
      drag = { id:event.pointerId, bounds, x, y, ghost, frame };
      viewer.setPointerCapture(event.pointerId);
    }
    function moveBox(event) {
      if (event.pointerId !== drag?.id) return;
      const { bounds, x, y, ghost } = drag;
      const cx = Math.max(0, Math.min(100, (event.clientX - bounds.left) / bounds.width * 100));
      const cy = Math.max(0, Math.min(100, (event.clientY - bounds.top) / bounds.height * 100));
      Object.assign(drag, { cx, cy });
      Object.assign(ghost.style, { left:Math.min(x, cx) + '%', top:Math.min(y, cy) + '%', width:Math.abs(cx - x) + '%', height:Math.abs(cy - y) + '%' });
    }
    function endBox(event) {
      if (event.pointerId !== drag?.id) return;
      const { x, y, cx = x, cy = y } = drag;
      drag.ghost.remove();
      drag = null;
      const box = [Math.min(x, cx), Math.min(y, cy), Math.abs(cx - x), Math.abs(cy - y)];
      if (box[2] < 1 || box[3] < 1) return;
      set('regions', C.formatRegions([...C.parseRegions(draft().regions), box]));
      U.toast('已框选区域 ' + C.parseRegions(draft().regions).length);
    }

    async function save() {
      if (saving) return;
      const current = selected, currentKey = key();
      const ordered = tasks(), at = ordered.findIndex((task) => same(task, current));
      try {
        const result = C.saveImage(workbook, project, current, draft(), { seconds:(performance.now() - selectedAt) / 1000 });
        if (result.errors.length) {
          const first = result.errors[0];
          const target = get('#edit-' + first.role);
          if (target && !target.disabled) { target.setAttribute('aria-invalid', 'true'); target.focus(); }
          U.toast(first.message, true);
          return;
        }
        saving = true;
        drawProgress();
        project = await C.storage.save(result.project);
        if (controller.signal.aborted) return;
        edits.delete(currentKey); originals.delete(currentKey); hist.clear(currentKey);
        saving = false;
        U.toast('已保存 · 第 ' + (at + 1) + ' 条');
        const pending = new Set(status().remaining.map(C.keyOf));
        if (!pending.size) { choose(current, true); exportBook(); return; }
        const after = tasks().findIndex((task) => same(task, current));
        const list = tasks();
        choose([...list.slice(after + 1), ...list.slice(0, after)].find((task) => pending.has(C.keyOf(task))) || current, true);
        get('[data-action=select]').focus({ preventScroll:true });
      } catch (error) {
        if (!controller.signal.aborted) U.toast(error.message, true);
      } finally {
        saving = false;
        if (!controller.signal.aborted) drawProgress();
      }
    }
    function exportBook() {
      B.exportDialog(workbook, project, { labels:C.labels.image,
        describe:(task) => (read(task, 'id') || '第 ' + task.row + ' 行') + ' · ' + (kindShort[C.imageKind(read(task, 'type'))] || '标注'),
        locate:(task) => choose(task) });
    }
    function showTags() {
      B.tagLibrary({ tree:tree(), selected:draft().tags, editable:canEdit('tags'), toggle:toggleTag, add:() => B.newTag({ tree:tree(),
        submit:async (tag) => {
          project = await C.storage.save({ ...project, customTags:[...project.customTags, tag], updatedAt:Date.now() });
          toggleTag(tag.value);
        } }) });
    }
    const help = () => B.shortcutHelp([['1–5', '打分'], ['A / B / C', '依次排序'], ['C', '单图 / 对比'], ['B', '框选缺陷'],
      ['[ / ]', '上一张 / 下一张图'], ['Enter', '保存并下一条'], ['Ctrl + Enter', '在输入框内保存'], ['← / →', '上一条 / 下一条'],
      ['?', '快捷键'], ['Esc', '关闭浮层']]);

    on(editor, 'focusin', () => {});
    on(editor, 'input', (event) => {
      const { field: role } = event.target.dataset;
      if (!role || saving) return;
      if (event.target.dataset.recorded !== '1') { snapshot(); event.target.dataset.recorded = '1'; }
      draft()[role] = event.target.value;
      event.target.removeAttribute('aria-invalid');
      if (role === 'caption') {
        const count = editor.querySelector('.count');
        if (count) count.textContent = event.target.value.replace(/\s/g, '').length + ' 字';
      }
    });
    on(viewer, 'pointerdown', startBox);
    on(viewer, 'pointermove', moveBox);
    on(viewer, 'pointerup', endBox);
    on(viewer, 'pointercancel', endBox);
    on(get('#folder'), 'change', (event) => { bind([...event.target.files]); event.target.value = ''; });
    on(get('#files'), 'change', (event) => { bind([...event.target.files]); event.target.value = ''; });
    on(root, 'click', (event) => {
      const target = event.target.closest('button, figure');
      if (!target || saving) return;
      if (target.matches('figure.rankable') && !drawing) { rank(target.dataset.letter); return; }
      if (target.dataset.score) { score(Number(target.dataset.score)); return; }
      if (target.hasAttribute('data-tag')) { toggleTag(target.dataset.tag); return; }
      if (target.dataset.missing) {
        const d = draft(), line = '缺失：' + target.dataset.missing;
        if (!String(d.mismatch).includes(line)) set('mismatch', (d.mismatch ? d.mismatch.replace(/；?$/, '；') : '') + line);
        return;
      }
      if (target.dataset.removeBox) {
        const boxes = C.parseRegions(draft().regions);
        boxes.splice(Number(target.dataset.removeBox), 1);
        set('regions', C.formatRegions(boxes));
        return;
      }
      if (target.dataset.thumb) {
        const index = images().indexOf(target.dataset.thumb);
        if (index >= 0) { view = index; compare = false; drawViewer(); drawStrip(); }
        else {
          const task = C.groupOf(workbook, project, selected).find((item) => C.imageList(workbook, project, item).includes(target.dataset.thumb));
          if (task) choose(task);
        }
        return;
      }
      if (target.dataset.task) { choose(tasks().find((task) => C.keyOf(task) === target.dataset.task)); return; }
      switch (target.dataset.action) {
        case 'prev': step(-1); break;
        case 'next': step(1); break;
        case 'select': drawing = false; drawViewer(); drawEditor(); break;
        case 'box': if (draft().kind === 'quality') { drawing = !drawing; compare = false; drawViewer(); drawEditor(); } break;
        case 'compare': compare = !compare; drawing = false; drawViewer(); drawStrip(); break;
        case 'clear-rank': set('ranking', ''); break;
        case 'folder': get('#folder').click(); break;
        case 'files': get('#files').click(); break;
        case 'rules': B.rules(workbook, project, read(selected, 'rule')); break;
        case 'tags': showTags(); break;
        case 'undo': case 'redo': {
          const value = hist.move(key(), draft(), target.dataset.action === 'undo');
          if (value) { edits.set(key(), value); drawEditor(); drawViewer(); }
          break;
        }
        case 'help': help(); break;
        case 'export': exportBook(); break;
        case 'qc': callbacks.qc(project); break;
        case 'mapping': callbacks.mapping(project, selected.path); break;
        case 'save': save(); break;
      }
    });
    on(document, 'keydown', (event) => {
      if (U.overlay.open || event.isComposing || event.altKey || event.metaKey || saving) return;
      const typing = B.typing(event);
      if (event.key === 'Enter' && ((typing && event.ctrlKey) || (!typing && !event.target.matches?.('button:not([data-action=select]),a')))) {
        event.preventDefault();
        save();
        return;
      }
      if (typing || event.ctrlKey) return;
      const value = event.key.toLowerCase();
      const own = images().map((ref) => letter(ref).toLowerCase());
      if (/^[1-5]$/.test(value)) { event.preventDefault(); score(Number(value)); }
      else if (draft().kind === 'ranking' && own.includes(value)) { event.preventDefault(); rank(value.toUpperCase()); }
      else if (value === 'c') { event.preventDefault(); compare = !compare; drawing = false; drawViewer(); drawStrip(); }
      else if (value === 'b' && draft().kind === 'quality') { event.preventDefault(); drawing = !drawing; compare = false; drawViewer(); drawEditor(); }
      else if (value === '[' || value === ']') {
        event.preventDefault();
        const count = images().length;
        if (count) { view = (view + (value === ']' ? 1 : count - 1)) % count; compare = false; drawViewer(); drawStrip(); }
      }
      else if (value === 'arrowleft' || value === 'arrowright') { event.preventDefault(); step(value === 'arrowleft' ? -1 : 1); }
      else if (value === '?' || (event.code === 'Slash' && event.shiftKey)) { event.preventDefault(); help(); }
      else if (value === 'escape' && drawing) { drawing = false; drawViewer(); drawEditor(); }
    });

    choose(status().remaining[0] || tasks()[0], true);
    return {
      update(updated) {
        const current = selected;
        project = updated;
        edits.clear(); originals.clear(); hist.clear(); urls.clear();
        choose(tasks().find((task) => same(task, current)) || status().remaining[0] || tasks()[0], true);
      },
      destroy() { controller.abort(); blobs.forEach((url) => URL.revokeObjectURL(url)); }
    };
  }
  U.openImage = openImage;
})();
