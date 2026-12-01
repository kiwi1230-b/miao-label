(() => {
  'use strict';
  const C = globalThis.MiaoCore, U = globalThis.MiaoUI, B = U.bench;
  const { esc } = U;
  const same = (a, b) => a && b && C.keyOf(a) === C.keyOf(b);
  const verdictClass = { pass:'pass', rewrite:'rewrite', discard:'discard' };

  function openText(root, workbook, initial, callbacks) {
    const controller = new AbortController();
    const on = (target, event, handler) => target.addEventListener(event, handler, { signal:controller.signal });
    let project = initial, selected = null, turn = 1, saving = false, showRef = false, selectedAt = 0, fontSize = 15;
    const edits = new Map();
    const hist = B.history(() => historyButtons());
    B.shell(root, { project, kind:'text',
      tools:B.button('select', '➤', '选择', 'on') + B.button('quote', '❝', '引用选中文字到备注') +
        B.button('font-up', 'A+', '放大字号') + B.button('font-down', 'A−', '缩小字号'),
      stage:'<div class="chat" id="chat"></div>', bottom:'<div class="turns" id="turns"></div>' });
    const get = (s) => U.$(s, root);
    const editor = get('#editor'), chat = get('#chat'), turnBar = get('#turns');
    const tasks = () => C.taskList(workbook, project);
    const status = () => C.progress(workbook, project);
    const read = (task, role, t) => C.readField(workbook, project, task, role, t);
    const turns = () => C.turnsOf(workbook, project, selected);
    const draftKey = (t = turn) => C.keyOf(selected) + '#' + t;
    const draftOf = (t = turn) => {
      if (!edits.has(draftKey(t))) edits.set(draftKey(t), C.draftForTurn(workbook, project, selected, t));
      return edits.get(draftKey(t));
    };
    const canEdit = (role) => !saving && !!C.columnFor(project, selected, role, turn) && C.canWrite(workbook, project, selected, role, turn);
    const sheetName = () => C.sheetFor(workbook, selected).name;
    function verdictOptions() {
      return C.optionsForField(workbook, project, selected, 'verdict', ['通过', '不通过-改写', '舍弃'], turn);
    }
    function turnState(t) {
      const d = edits.get(C.keyOf(selected) + '#' + t) || C.draftForTurn(workbook, project, selected, t);
      return C.verdictOf(d.verdict);
    }

    function historyButtons() {
      if (!selected) return;
      get('[data-action=undo]').disabled = saving || !hist.can(draftKey(), true);
      get('[data-action=redo]').disabled = saving || !hist.can(draftKey(), false);
    }
    function snapshot() { hist.push(draftKey(), draftOf()); }
    function set(field, value) {
      if (saving || draftOf()[field] === value) return;
      snapshot();
      draftOf()[field] = value;
      drawEditor();
      drawChat();
      drawTurns();
    }

    // ---------------------------------------------------------------- 对话区
    const paragraphs = (text) => esc(text).replace(/\n/g, '<br>');
    function diffMarkup(before, after) {
      return C.diffText(before, after).map((part) => part.type === 'same' ? esc(part.text) :
        '<' + (part.type === 'add' ? 'ins' : 'del') + '>' + esc(part.text) + '</' + (part.type === 'add' ? 'ins' : 'del') + '>').join('').replace(/\n/g, '<br>');
    }
    function drawChat() {
      const list = turns();
      chat.style.setProperty('--chat-size', fontSize + 'px');
      chat.innerHTML = list.map((t) => {
        const d = edits.get(C.keyOf(selected) + '#' + t) || C.draftForTurn(workbook, project, selected, t);
        const verdict = C.verdictOf(d.verdict), current = t === turn;
        const reference = read(selected, 'reference', t);
        const rewrite = verdict === 'rewrite' && String(d.rewrite || '').trim();
        return '<article class="round' + (current ? ' on' : '') + '" data-turn="' + t + '">' +
          (list.length > 1 ? '<div class="round-no">' + t + '</div>' : '') +
          '<div class="ask"><p>' + paragraphs(d.prompt) + '</p></div>' +
          '<div class="answer' + (verdict ? ' ' + verdictClass[verdict] : '') + '"><div class="answer-head"><b>回答</b>' +
          (verdict ? '<span class="verdict-tag ' + verdictClass[verdict] + '">' + esc(d.verdict) + '</span>' : '') + '</div>' +
          '<p class="answer-text">' + (rewrite ? diffMarkup(d.response, d.rewrite) : paragraphs(d.response)) + '</p>' +
          (reference && current ? '<button type="button" class="ref-toggle" data-action="ref">' + (showRef ? '收起参考' : '参考回答') + '</button>' +
            (showRef ? '<p class="reference">' + paragraphs(reference) + '</p>' : '') : '') + '</div></article>';
      }).join('');
      chat.querySelector('.round.on')?.scrollIntoView({ block:'nearest' });
    }
    function drawTurns() {
      const list = turns();
      turnBar.innerHTML = '<span class="turns-label">' + esc(sheetName()) + '</span>' + list.map((t) =>
        '<button type="button" class="turn-chip ' + (verdictClass[turnState(t)] || '') + (t === turn ? ' on' : '') + '" data-turn-pick="' + t +
        '">第 ' + t + ' 轮</button>').join('');
    }

    // ---------------------------------------------------------------- 编辑区
    function tree() { return C.tagTree(workbook, project.config, project, C.mapFor(project, selected), selected.row, turn); }
    function tagGroups() {
      const d = draftOf(), nodes = tree().flat.filter((node) => node.selectable);
      const groups = new Map();
      for (const node of nodes) {
        const group = node.path.length > 1 ? node.path[0] : '其他';
        if (!groups.has(group)) groups.set(group, []);
        groups.get(group).push(node);
      }
      const known = new Set(nodes.map((node) => node.value));
      return [...groups].map(([name, items]) => '<div class="tag-group"><span>' + esc(name) + '</span><div class="chips">' +
        items.map((node) => '<button type="button" class="chip' + (d.tags.includes(node.value) ? ' on' : '') + '" data-tag="' + esc(node.value) +
          '" aria-pressed="' + d.tags.includes(node.value) + '" title="' + esc(node.note || node.value) + '"' + (canEdit('tags') ? '' : ' disabled') + '>' +
          esc(node.path.length > 1 ? node.path.slice(1).join(' / ') : node.name) + '</button>').join('') + '</div></div>').join('') +
        (d.tags.some((tag) => !known.has(tag)) ? '<div class="chips">' + d.tags.filter((tag) => !known.has(tag)).map((tag) =>
          '<button type="button" class="chip on" data-tag="' + esc(tag) + '">' + esc(tag) + '</button>').join('') + '</div>' : '');
    }
    const area = (role, label, rows, extra = '') => C.columnFor(project, selected, role, turn) ? '<div class="field"><div class="field-label"><label for="edit-' +
      role + '">' + esc(label) + '</label>' + extra + '</div><textarea id="edit-' + role + '" data-field="' + role + '" rows="' + rows + '" maxlength="32767"' +
      (canEdit(role) ? '' : ' disabled') + '>' + esc(draftOf()[role]) + '</textarea></div>' : '';
    function drawEditor() {
      const d = draftOf(), verdict = C.verdictOf(d.verdict), list = turns();
      const options = verdictOptions();
      editor.innerHTML = '<h4>' + (list.length > 1 ? '第 ' + turn + ' 轮 · 共 ' + list.length + ' 轮' : '审核') + '</h4>' +
        '<div class="verdicts">' + options.map((option, i) => {
          const type = verdictClass[C.verdictOf(option)] || '';
          return '<button type="button" class="verdict ' + type + (d.verdict === option ? ' on' : '') + '" data-verdict="' + esc(option) +
            '" aria-pressed="' + (d.verdict === option) + '"' + (canEdit('verdict') ? '' : ' disabled') + '><kbd>' + (i + 1) + '</kbd>' + esc(option) + '</button>';
        }).join('') + '</div>' +
        (C.columnFor(project, selected, 'tags', turn) ? '<div class="field"><div class="field-label"><span>错误类型</span>' +
          '<button type="button" class="mini" data-action="tags">全部</button></div>' + tagGroups() + '</div>' : '') +
        (verdict === 'rewrite' ? area('rewrite', '改写回答', 6, '<span class="mini-group"><button type="button" class="mini" data-base="response">用原回答</button>' +
          (read(selected, 'reference', turn) ? '<button type="button" class="mini" data-base="reference">用参考</button>' : '') + '</span>') : '') +
        (verdict === 'discard' ? area('discard', '舍弃原因', 2) : '') +
        area('note', '问题备注', 3) + area('source', '优质源', 2);
      get('[data-action=save]').innerHTML = (turn < list.at(-1) ? '保存并下一轮' : '保存并下一条') + ' <kbd>Enter</kbd>';
      historyButtons();
    }
    function drawProgress() {
      const list = tasks(), { done, total } = status();
      const index = list.findIndex((task) => same(task, selected));
      B.progressBar(root, read(selected, 'id'), done, total, index, list.length);
      get('[data-action=prev]').disabled = index <= 0 || saving;
      get('[data-action=next]').disabled = index >= list.length - 1 || saving;
      get('[data-action=save]').disabled = saving;
    }
    function firstOpenTurn(task) {
      const list = C.turnsOf(workbook, project, task);
      return list.find((t) => C.validateTurn(workbook, project, task, t, C.draftForTurn(workbook, project, task, t)).length) || list[0] || 1;
    }
    function choose(task, pickTurn, force = false) {
      if (!task || saving) return;
      if (!same(task, selected) || force) {
        selected = task;
        selectedAt = performance.now();
        showRef = false;
      }
      turn = pickTurn || firstOpenTurn(task);
      drawProgress();
      drawEditor();
      drawChat();
      drawTurns();
    }
    function step(delta) {
      const list = tasks(), index = list.findIndex((task) => same(task, selected));
      choose(list[index + delta]);
    }
    function pickTurn(t) { if (turns().includes(t)) { turn = t; showRef = false; drawEditor(); drawChat(); drawTurns(); } }

    // ---------------------------------------------------------------- 操作
    function toggleTag(value) {
      if (!canEdit('tags')) return;
      snapshot();
      const tags = draftOf().tags;
      draftOf().tags = tags.includes(value) ? tags.filter((tag) => tag !== value) : [...tags, value];
      drawEditor();
    }
    function pickVerdict(index) {
      const option = verdictOptions()[index];
      if (option && canEdit('verdict')) {
        set('verdict', option);
        const focus = C.verdictOf(option) === 'rewrite' ? '#edit-rewrite' : C.verdictOf(option) === 'discard' ? '#edit-discard' : null;
        if (focus) get(focus)?.focus();
      }
    }
    function quote() {
      const text = String(getSelection() || '').trim();
      if (!text || !chat.contains(getSelection().anchorNode)) { U.toast('先在对话里选中一段文字', true); return; }
      if (!canEdit('note')) return;
      const d = draftOf();
      set('note', (d.note ? d.note.replace(/\s*$/, '\n') : '') + '「' + text + '」');
      get('#edit-note')?.focus();
    }
    async function save() {
      if (saving) return;
      const current = selected, list = turns();
      const issues = C.validateTurn(workbook, project, current, turn, draftOf());
      if (issues.length) {
        const first = issues[0];
        const target = get('#edit-' + first.role);
        if (target && !target.disabled) { target.setAttribute('aria-invalid', 'true'); target.focus(); }
        U.toast(first.message, true);
        return;
      }
      const drafts = {};
      for (const t of list) if (edits.has(C.keyOf(current) + '#' + t)) drafts[t] = edits.get(C.keyOf(current) + '#' + t);
      try {
        saving = true;
        drawProgress();
        const result = C.saveText(workbook, project, current, drafts, { seconds:(performance.now() - selectedAt) / 1000 });
        project = await C.storage.save(result.project);
        if (controller.signal.aborted) return;
        for (const t of Object.keys(drafts)) {
          if (!result.errors.some((error) => error.turn === Number(t))) { edits.delete(C.keyOf(current) + '#' + t); hist.clear(C.keyOf(current) + '#' + t); }
        }
        saving = false;
        const open = list.find((t) => t > turn && turnState(t) === '') || list.find((t) => turnState(t) === '');
        if (!result.complete && open) {
          U.toast('已保存第 ' + turn + ' 轮');
          pickTurn(open);
          return;
        }
        U.toast('已保存 · ' + (read(current, 'id') || '本条'));
        const pending = new Set(status().remaining.map(C.keyOf));
        if (!pending.size) { choose(current, turn, true); exportBook(); return; }
        const all = tasks(), after = all.findIndex((task) => same(task, current));
        choose([...all.slice(after + 1), ...all.slice(0, after)].find((task) => pending.has(C.keyOf(task))) || current, undefined, true);
        get('[data-action=select]').focus({ preventScroll:true });
      } catch (error) {
        if (!controller.signal.aborted) U.toast(error.message, true);
      } finally {
        saving = false;
        if (!controller.signal.aborted) drawProgress();
      }
    }
    function exportBook() {
      B.exportDialog(workbook, project, { labels:C.labels.text,
        describe:(task) => (read(task, 'id') || '第 ' + task.row + ' 行') + ' · ' + C.sheetFor(workbook, task).name,
        locate:(task) => choose(task) });
    }
    function showTags() {
      B.tagLibrary({ tree:tree(), selected:draftOf().tags, editable:canEdit('tags'), toggle:toggleTag, add:() => B.newTag({ tree:tree(),
        submit:async (tag) => {
          project = await C.storage.save({ ...project, customTags:[...project.customTags, tag], updatedAt:Date.now() });
          toggleTag(tag.value);
        } }) });
    }
    const help = () => B.shortcutHelp([['1 / 2 / 3', '通过 / 不通过-改写 / 舍弃'], ['Enter', '保存并下一轮（最后一轮进入下一条）'],
      ['Ctrl + Enter', '在输入框内保存'], ['[ / ]', '上一轮 / 下一轮'], ['← / →', '上一条 / 下一条'], ['Q', '引用选中文字到备注'],
      ['?', '快捷键'], ['Esc', '关闭浮层']]);

    on(editor, 'input', (event) => {
      const { field } = event.target.dataset;
      if (!field || saving) return;
      if (event.target.dataset.recorded !== '1') { snapshot(); event.target.dataset.recorded = '1'; }
      draftOf()[field] = event.target.value;
      event.target.removeAttribute('aria-invalid');
      if (field === 'rewrite') drawChat();
    });
    on(root, 'click', (event) => {
      const target = event.target.closest('button, article.round');
      if (!target || saving) return;
      if (target.matches('article.round')) { if (!getSelection().toString()) pickTurn(Number(target.dataset.turn)); return; }
      if (target.dataset.verdict) { set('verdict', target.dataset.verdict); return; }
      if (target.hasAttribute('data-tag')) { toggleTag(target.dataset.tag); return; }
      if (target.dataset.turnPick) { pickTurn(Number(target.dataset.turnPick)); return; }
      if (target.dataset.base) { set('rewrite', read(selected, target.dataset.base, turn)); get('#edit-rewrite')?.focus(); return; }
      switch (target.dataset.action) {
        case 'prev': step(-1); break;
        case 'next': step(1); break;
        case 'ref': showRef = !showRef; drawChat(); break;
        case 'quote': quote(); break;
        case 'font-up': fontSize = Math.min(22, fontSize + 1); drawChat(); break;
        case 'font-down': fontSize = Math.max(12, fontSize - 1); drawChat(); break;
        case 'rules': B.rules(workbook, project, read(selected, 'rule')); break;
        case 'tags': showTags(); break;
        case 'undo': case 'redo': {
          const value = hist.move(draftKey(), draftOf(), target.dataset.action === 'undo');
          if (value) { edits.set(draftKey(), value); drawEditor(); drawChat(); drawTurns(); }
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
      if (/^[1-9]$/.test(value)) { event.preventDefault(); pickVerdict(Number(value) - 1); }
      else if (value === '[' || value === ']') {
        event.preventDefault();
        const list = turns(), i = list.indexOf(turn);
        pickTurn(list[Math.max(0, Math.min(list.length - 1, i + (value === ']' ? 1 : -1)))]);
      }
      else if (value === 'q') { event.preventDefault(); quote(); }
      else if (value === 'arrowleft' || value === 'arrowright') { event.preventDefault(); step(value === 'arrowleft' ? -1 : 1); }
      else if (value === '?' || (event.code === 'Slash' && event.shiftKey)) { event.preventDefault(); help(); }
    });

    choose(status().remaining[0] || tasks()[0], undefined, true);
    return {
      update(updated) {
        const current = selected;
        project = updated;
        edits.clear(); hist.clear();
        choose(tasks().find((task) => same(task, current)) || status().remaining[0] || tasks()[0], undefined, true);
      },
      destroy() { controller.abort(); }
    };
  }
  U.openText = openText;
})();
