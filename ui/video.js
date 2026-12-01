(() => {
  'use strict';
  const C = globalThis.MiaoCore, U = globalThis.MiaoUI;
  const { esc } = U;
  const kinds = { description:'描述', qa:'问答', event:'事件' };
  const speeds = [1, 1.25, 1.5, 2, 0.5, 0.75];
  const sampleBase = 'samples/trial_20261126/media/';
  const sampleFiles = new Set(['morning_study_20s.mp4']);
  const button = (action, text, label, cls = '') => '<button type="button" class="' + cls + '" data-action="' +
    action + '" aria-label="' + esc(label) + '" title="' + esc(label) + '">' + text + '</button>';
  const safeTime = (time) => Number.isFinite(time) ? time : 0;
  const same = (left, right) => left && right && C.keyOf(left) === C.keyOf(right);
  function openVideo(root, workbook, initial, callbacks) {
    const controller = new AbortController();
    const on = (target, event, handler) => target.addEventListener(event, handler, { signal:controller.signal });
    let project = initial, selected, added = null, mediaKey = null, mediaLoad = 0, blobUrl = '';
    let pendingSeek = null, selectedAt = 0, saving = false, drag = null, speedIndex = 0, focusGroup = null;
    const edits = new Map(), originals = new Map(), undo = new Map(), redo = new Map();
    const mediaSources = new Map();
    for (const { cells } of C.auxiliaryRows(workbook, project.config.auxiliary.media)) {
      const first = cells.find((cell) => cell.column === 'A')?.value;
      const second = cells.find((cell) => cell.column === 'B')?.value;
      if (first && second) mediaSources.set(first, second);
    }
    root.innerHTML = '<div class="ws"><header class="top">' +
      '<a class="brand-home" href="#/" aria-label="返回大厅">' + U.logo(true) + '</a>' +
      '<div class="crumb"><a href="#/">我的项目</a> / <b title="' + esc(project.name) + '">' + esc(project.name) + '</b></div>' +
      '<div class="pager">' + button('prev', '‹', '上一条') + '<span id="pager-label"></span>' + button('next', '›', '下一条') +
      '</div><div class="prog" id="workspace-progress"></div><button class="ghost" data-action="mapping">字段</button>' +
      '<button class="ghost qc-link" data-action="qc">质检视图</button><button class="pill" data-action="export">导出 Excel</button></header>' +
      '<aside class="tools" aria-label="标注工具">' + button('select', '➤', '选择', 'on') + button('append', '⟷', '新增片段') +
      '<button type="button" disabled title="框选 · 即将推出" aria-label="框选">▭</button><hr>' + button('rules', '▤', '规则') +
      button('tags', '◇', '标签库') + '<button type="button" disabled title="词条 · 即将推出" aria-label="词条">≡</button><hr>' +
      button('undo', '↶', '撤销') + button('redo', '↷', '重做') + '<span class="tool-spacer"></span>' +
      button('help', '?', '快捷键') + '</aside>' +
      '<section class="stage" aria-label="视频"><div class="video-frame"><video id="media" preload="metadata" playsinline></video>' +
      '<div id="media-empty" class="media-empty"><span></span><button class="ghost" data-action="attach">选择视频</button></div>' +
      '<input type="file" id="media-file" accept="video/*,.mp4,.webm,.mov,.ogv" hidden>' +
      '<div class="ctrl">' + button('play', '▶', '播放', 'play') + '<span id="playhead-time">00:00.00</span>' +
      '<input type="range" id="scrub" min="0" max="1" step="0.01" value="0" aria-label="播放进度"><span id="media-duration">00:00.00</span>' +
      button('speed', '1×', '播放速度', 'speed') + '</div></div></section>' +
      '<aside class="side" aria-label="标注属性"><div class="side-content" id="editor"></div>' +
      '<button class="save" data-action="save">保存并下一条 <kbd>Enter</kbd></button></aside>' +
      '<section class="tl" id="timeline" aria-label="片段时间轴"></section></div>';
    const get = (s) => U.$(s, root);
    const video = get('#media'), editor = get('#editor'), timeline = get('#timeline');
    const read = (task, role) => C.readField(workbook, activeProject(), task, role);
    const key = () => C.keyOf(selected);
    const status = () => C.progress(workbook, project);
    const activeProject = () => added ? { ...project, addedRows:[...project.addedRows, added] } : project;
    const tasks = () => C.taskList(workbook, activeProject());
    function originalDraft(task) {
      const name = C.keyOf(task);
      if (!originals.has(name)) originals.set(name, C.draftForVideo(workbook, activeProject(), task));
      return originals.get(name);
    }
    const draftOf = (task) => edits.get(C.keyOf(task)) || originalDraft(task);
    const draft = () => {
      if (!edits.has(key())) edits.set(key(), structuredClone(originalDraft(selected)));
      return edits.get(key());
    };
    const canEdit = (role) => !saving && C.canWrite(workbook, activeProject(), selected, role);
    const referenceOf = (task) => C.mediaReference(workbook, activeProject(), task);
    const mediaIdentity = (task) => referenceOf(task) || read(task, 'id') || C.keyOf(task);
    const knownMediaDuration = () => Number.isFinite(video.duration) && video.duration > 0 ? video.duration : undefined;
    function matchingTasks() {
      const reference = mediaIdentity(selected);
      return tasks().filter((task) => mediaIdentity(task) === reference);
    }
    function duration() {
      const known = knownMediaDuration();
      if (known) return known;
      const candidates = matchingTasks().map((task) => safeTime(C.secondsOf(draftOf(task).end)));
      return Math.max(1, ...candidates, mediaKey?.includes('morning_study_20s') ? 20 : 10);
    }

    function snapshot() {
      const name = key();
      const stack = undo.get(name) || [];
      stack.push(structuredClone(draft()));
      if (stack.length > 50) stack.shift();
      undo.set(name, stack);
      redo.delete(name);
      historyButtons();
    }
    function historyButtons() {
      get('[data-action=undo]').disabled = !undo.get(key())?.length || saving;
      get('[data-action=redo]').disabled = !redo.get(key())?.length || saving;
    }
    function moveHistory(from, to) {
      const name = key(), stack = from.get(name);
      if (!stack?.length || saving) return;
      const other = to.get(name) || [];
      other.push(structuredClone(draft()));
      to.set(name, other);
      edits.set(name, stack.pop());
      drawEditor();
      drawTimeline();
    }
    function edit(field, value) {
      if (saving || draft()[field] === value) return;
      snapshot();
      draft()[field] = value;
      drawEditor();
      drawTimeline();
    }

    function choices(options, value) {
      return (value && !options.includes(value) ? [value, ...options] : options).map((text) =>
        '<option value="' + esc(text) + '"' + (text === value ? ' selected' : '') + '>' + esc(text) + '</option>').join('');
    }
    function input(role, label, value, options = {}) {
      const disabled = canEdit(role) ? '' : ' disabled';
      const attr = ' id="edit-' + role + '" data-field="' + role + '" aria-label="' + esc(label) + '"' + disabled;
      const control = options.choices ?
        '<select' + attr + '><option value="">选择</option>' + choices(options.choices, value) + '</select>' :
        options.rows ? '<textarea' + attr + ' rows="' + options.rows + '" maxlength="32767">' + esc(value) + '</textarea>' :
          '<input' + attr + ' maxlength="32767" type="text" value="' + esc(value) + '">';
      return '<div class="field"><label for="edit-' + role + '">' + esc(label) + '</label>' + control + '</div>';
    }
    function timeField(role, label, value, whole) {
      const parsed = C.secondsOf(value);
      const formatted = Number.isFinite(parsed) ? C.formatTime(parsed) : value;
      return '<input id="edit-' + role + '" data-field="' + role + '" aria-label="' + label +
        '" title="' + label + '（秒或 分:秒）" placeholder="00:00.00" value="' + esc(formatted) + '"' +
        (!canEdit(role) || whole ? ' disabled' : '') + '>';
    }
    function tree() {
      return C.tagTree(workbook, project.config, project, C.mapFor(project, selected), selected.row);
    }
    function visibleTags() {
      const all = tree().flat.filter((node) => node.selectable);
      const ordered = [...all.filter((node) => !node.children.length), ...all.filter((node) => node.children.length)];
      return ordered.slice(0, 9);
    }
    function tagTitle(tag) {
      return tag.path.length === 3 ? tag.path[0] + ' / ' + tag.path[2] : tag.path.join(' / ');
    }
    function tagMarkup() {
      const d = draft();
      const pins = visibleTags();
      const values = new Set(pins.map(({ value }) => value));
      const make = ({ value, label, index, title }) => '<button type="button" class="chip' +
        (d.tags.includes(value) ? ' on' : '') + '" data-tag="' + esc(value) + '" title="' + esc(title || value) +
        '" aria-pressed="' + d.tags.includes(value) + '"' + (canEdit('tags') ? '' : ' disabled') + '>' +
        (index ? '<em>' + index + '</em>' : '') + esc(label) + '</button>';
      return pins.map((node, i) => make({ value:node.value, label:tagTitle(node), index:i + 1, title:node.note || node.value })).join('') +
        d.tags.filter((value) => !values.has(value)).map((value) => make({ value, label:value })).join('') +
        '<button type="button" class="chip" data-action="tags" title="全部标签" aria-label="全部标签">⋯</button>' +
        '<button type="button" class="chip" data-action="new-tag" title="新增标签" aria-label="新增标签"' +
        (canEdit('tags') ? '' : ' disabled') + '>＋</button>';
    }
    function sourceMarkup() {
      const current = draft().source;
      const options = C.optionsForField(workbook, activeProject(), selected, 'source', ['视觉', '声音', '视听共同']);
      if (current && !options.includes(current)) options.unshift(current);
      return options.map((value) => '<button type="button" class="chip' + (value === current ? ' on' : '') +
        '" data-source="' + esc(value) + '" aria-pressed="' + (value === current) + '"' +
        (canEdit('source') ? '' : ' disabled') + '>' + esc(value === '视听共同' ? '视听' : value) + '</button>').join('');
    }
    function drawEditor() {
      const d = draft();
      const whole = d.kind === 'description' && d.scope === '整段';
      const options = C.optionsForField(workbook, activeProject(), selected, 'category');
      const typeButtons = Object.entries(kinds).map(([id, label]) => '<button type="button" data-kind="' + id + '" class="' +
        (d.kind === id ? 'on' : '') + '" aria-pressed="' + (d.kind === id) + '"' + (saving ? ' disabled' : '') + '>' + label + '</button>').join('');
      const scope = d.kind === 'description' ? '<label class="sr-only" for="edit-scope">描述范围</label>' +
        '<select id="edit-scope" data-field="scope"' + (saving ? ' disabled' : '') + '>' +
        choices(['整段', '分段'], d.scope) + '</select>' : '';
      const details = d.kind === 'description' ? input('description', '描述', d.description, { rows:4 }) : d.kind === 'qa' ?
        input('question', '问题', d.question, { rows:2 }) + input('answerability', '可回答性', d.answerability,
          { choices:C.optionsForField(workbook, activeProject(), selected, 'answerability', C.answerOptions) }) +
          input('answer', '答案', d.answer, { rows:3 }) :
        input('eventName', '事件名称', d.eventName) + input('eventDescription', '事件描述', d.eventDescription, { rows:3 }) +
          input('category', '分类', d.category, options.length ? { choices:options } : {});
      editor.innerHTML = '<h4>标注类型</h4><div class="types">' + typeButtons + '</div>' +
        '<div class="field"><div class="field-label"><span>起止时间</span>' + scope + '</div><div class="times">' +
        timeField('start', '开始时间', d.start, whole) + timeField('end', '结束时间', d.end, whole) + '</div></div>' +
        details + '<div class="field"><div class="field-label">标签</div><div class="chips">' + tagMarkup() +
        '</div></div><div class="field"><div class="field-label">信息来源</div><div class="chips">' + sourceMarkup() + '</div></div>' +
        (added && same(added, selected) ? '<div class="field"><button class="plain" data-action="discard">取消新增</button></div>' : '');
      historyButtons();
    }
    function drawProgress() {
      const list = tasks(), { done, total } = status();
      const index = list.findIndex((task) => same(task, selected));
      const id = read(selected, 'id');
      get('#pager-label').innerHTML = (id ? esc(id) + ' · ' : '') + '第 <b>' + (index + 1) + '</b> / ' + list.length + ' 条';
      const progress = get('#workspace-progress');
      progress.innerHTML = U.progressBar(done, total) + '<span>' + done + ' / ' + total + '</span>';
      progress.setAttribute('aria-label', '已完成 ' + done + ' 条，共 ' + total + ' 条');
      get('[data-action=prev]').disabled = index <= 0 || saving;
      get('[data-action=next]').disabled = index >= list.length - 1 || saving;
      get('[data-action=save]').disabled = saving;
      editor.inert = saving;
    }

    function clock() {
      const now = safeTime(video.currentTime);
      const max = duration();
      const scrub = get('#scrub');
      scrub.max = max;
      scrub.value = Math.min(now, max);
      scrub.style.setProperty('--played', (100 * now / max) + '%');
      get('#playhead-time').textContent = C.formatTime(now);
      get('#media-duration').textContent = C.formatTime(max);
      const head = timeline.querySelector('.playhead');
      if (head) head.style.left = (100 * Math.min(now, max) / max) + '%';
      const play = get('[data-action=play]');
      play.textContent = video.paused ? '▶' : 'Ⅱ';
      play.setAttribute('aria-label', video.paused ? '播放' : '暂停');
      play.title = video.paused ? '播放' : '暂停';
    }
    function seek(time) {
      const input = Math.max(0, safeTime(time));
      if (knownMediaDuration()) video.currentTime = Math.min(input, video.duration);
      else pendingSeek = input;
      clock();
    }
    function mediaMessage(message, visible = true) {
      const empty = get('#media-empty');
      empty.hidden = !visible;
      empty.querySelector('span').textContent = message;
      empty.querySelector('button').hidden = !message || message === '载入视频…';
    }
    function bundledPath(task) {
      const ref = referenceOf(task);
      const given = (mediaSources.get(read(task, 'id')) || '').replaceAll('\\', '/').split('/').at(-1);
      const exact = /(?:^|\/)(morning_study_20s\.mp4)(?:[?#].*)?$/i.exec(ref?.replaceAll('\\', '/'))?.[1];
      if (exact && sampleFiles.has(exact)) return sampleBase + exact;
      if (given && sampleFiles.has(given) && (project.demo || /morning_study_20s\.mp4/.test(ref))) return sampleBase + given;
      return '';
    }
    async function loadMedia(task, force = false) {
      const identity = mediaIdentity(task);
      if (mediaKey === identity && !force) return;
      mediaKey = identity;
      const revision = ++mediaLoad;
      video.pause();
      video.removeAttribute('src');
      video.removeAttribute('poster');
      video.load();
      if (blobUrl) URL.revokeObjectURL(blobUrl);
      blobUrl = '';
      mediaMessage('载入视频…');
      drawTimeline();
      try {
        const previous = await C.storage.getMedia(project.id, identity);
        if (revision !== mediaLoad || controller.signal.aborted) return;
        const ref = referenceOf(task).trim();
        const embedded = Object.keys(workbook.parts).find((path) => path === ref && /\.(mp4|webm|mov|ogv)$/i.test(path));
        let source = bundledPath(task);
        if (previous || embedded) {
          const type = /\.webm$/i.test(embedded || '') ? 'video/webm' : 'video/mp4';
          blobUrl = URL.createObjectURL(previous || new Blob([workbook.parts[embedded]], { type }));
          source = blobUrl;
        } else if (!source && /^https?:\/\//i.test(ref)) {
          source = ref;
        }
        if (source.startsWith(sampleBase)) video.poster = sampleBase + 'poster.jpg';
        if (source) video.src = source;
        else mediaMessage('待绑定视频');
      } catch {
        if (revision === mediaLoad && !controller.signal.aborted) mediaMessage('待绑定视频');
      }
    }

    function choose(task, at, force = false) {
      if (!task || saving) return;
      const changed = !same(selected, task);
      selected = task;
      focusGroup = null;
      if (changed || force) selectedAt = performance.now();
      if (changed || force) {
        video.pause();
        drawProgress();
        drawEditor();
        drawTimeline();
        loadMedia(task);
      }
      const time = at ?? C.secondsOf(draft().start) ?? 0;
      seek(time);
      // A load clears metadata synchronously, then the pending seek is applied by loadedmetadata.
    }
    function step(delta) {
      const list = tasks(), index = list.findIndex((task) => same(task, selected));
      choose(list[index + delta]);
    }
    function setKind(kind) {
      const d = draft();
      if (saving || d.kind === kind) return;
      snapshot();
      d.kind = kind;
      if (kind === 'description') d.scope = d.start && d.end ? '分段' : '整段';
      drawEditor();
      drawTimeline();
    }
    function setScope(scope) {
      const d = draft();
      if (saving || d.scope === scope) return;
      snapshot();
      d.scope = scope;
      if (scope === '分段' && !d.start && !d.end) {
        const max = duration(), start = Math.max(0, Math.min(safeTime(video.currentTime), max - 0.1));
        d.start = String(start);
        d.end = String(Math.min(max, start + 2));
      }
      drawEditor();
      drawTimeline();
    }

    function interval(task, max) {
      const d = draftOf(task);
      if (d.kind === 'description' && d.scope === '整段') return { start:0, end:max, whole:true };
      const start = C.secondsOf(d.start), end = C.secondsOf(d.end);
      if (!Number.isFinite(start) || !Number.isFinite(end) || end <= start || start >= max) return null;
      return { start:Math.min(start, max), end:Math.min(end, max), whole:false };
    }
    function drawTimeline() {
      if (!selected) return;
      const max = duration(), group = matchingTasks();
      const scale = [1, 2, 5, 10, 15, 30, 60, 120, 300, 600, 1800, 3600, 7200, 36000]
        .find((value) => max / value <= 7) || Math.ceil(max / 6);
      const ticks = [];
      for (let time = 0; time < max - scale * 0.4; time += scale) {
        ticks.push('<span style="left:' + (100 * time / max) + '%">' + time + 's</span>');
      }
      ticks.push('<span class="tick-last" style="left:100%">' + Number(max.toFixed(1)) + 's</span>');
      const rows = Object.entries(kinds).map(([kind, label]) => {
        let count = 0;
        const ends = [];
        const segments = group.map((task, i) => ({ task, i, form:draftOf(task), range:interval(task, max) }))
          .filter((entry) => entry.form.kind === kind && entry.range)
          .sort((a, b) => a.range.start - b.range.start || a.i - b.i);
        const markup = segments.map(({ task, form, range, i }) => {
          count++;
          let level = ends.findIndex((end) => end <= range.start);
          if (level < 0) level = ends.length;
          ends[level] = range.end;
          const name = kind === 'qa' ? 'Q' + count : kind === 'event' ? form.eventName || '事件 ' + count : range.whole ? '整段描述' : '分段描述';
          const selectedSegment = same(task, selected);
          const handle = (side, title) => '<span class="handle ' + side + '" data-edge="' + side + '" title="' + title + '"></span>';
          const draggable = !range.whole && C.canWrite(workbook, activeProject(), task, 'start') &&
            C.canWrite(workbook, activeProject(), task, 'end');
          return '<button type="button" class="seg ' + kind + (selectedSegment ? ' on' : '') +
            (kind === 'event' && i % 2 ? ' alt' : '') + '" data-seg="' + esc(C.keyOf(task)) + '" title="' +
            esc(name + ' · ' + C.formatTime(range.start) + '–' + C.formatTime(range.end)) + '" style="left:' +
            (100 * range.start / max) + '%;width:' + (100 * (range.end - range.start) / max) + '%;--lane-level:' +
            Math.min(level, 1) + '">' + esc(name) +
            (draggable ? handle('start', '拖动开始时间') + handle('end', '拖动结束时间') : '') + '</button>';
        }).join('');
        return '<div class="tlrow"><span>' + label + '</span><div class="lane' + (ends.length > 1 ? ' stacked' : '') +
          '" data-lane="' + kind + '">' + markup + '</div></div>';
      }).join('');
      timeline.innerHTML = '<div class="ruler">' + ticks.join('') + '</div><div class="timeline-rows">' +
        rows + '<div class="playhead-track"><i class="playhead"></i></div></div>';
      clock();
    }
    function timelineClick(event) {
      const segment = event.target.closest('[data-seg]');
      if (segment) {
        if (event.target.closest('[data-edge]')) return;
        const task = tasks().find((item) => C.keyOf(item) === segment.dataset.seg);
        if (task) choose(task, interval(task, duration())?.start);
      } else {
        const lane = event.target.closest('.lane');
        if (!lane) return;
        const bounds = lane.getBoundingClientRect();
        seek((event.clientX - bounds.left) / bounds.width * duration());
      }
    }
    function startDrag(event) {
      const edge = event.target.closest('[data-edge]');
      if (!edge || event.button !== 0 || saving) return;
      const segment = edge.closest('[data-seg]');
      const task = tasks().find((item) => C.keyOf(item) === segment.dataset.seg);
      const max = duration(), range = task && interval(task, max);
      if (!range) return;
      const bounds = segment.closest('.lane').getBoundingClientRect();
      event.preventDefault();
      choose(task, range.start);
      snapshot();
      drag = { id:event.pointerId, bounds, edge:edge.dataset.edge, range, max };
      timeline.setPointerCapture(event.pointerId);
    }
    function moveDrag(event) {
      if (event.pointerId !== drag?.id) return;
      const time = Math.max(0, Math.min(drag.max, (event.clientX - drag.bounds.left) / drag.bounds.width * drag.max));
      const rounded = Math.round(time * 100) / 100;
      const value = drag.edge === 'start' ? Math.min(drag.range.end - 0.1, rounded) : Math.max(drag.range.start + 0.1, rounded);
      draft()[drag.edge] = String(Number(Math.max(0, Math.min(drag.max, value)).toFixed(4)));
      const field = get('#edit-' + drag.edge);
      if (field) field.value = C.formatTime(Number(draft()[drag.edge]));
      drawTimeline();
    }
    function endDrag(event) {
      if (event.pointerId !== drag?.id) return;
      const value = C.secondsOf(draft()[drag.edge]);
      drag = null;
      seek(value);
    }

    function showRules() {
      const perRow = read(selected, 'rule');
      const rows = C.auxiliaryRows(workbook, project.config.auxiliary.rules).slice(1);
      U.show('标注规则', (perRow ? '<div class="rule-current">' + esc(perRow) + '</div>' : '') +
        (rows.length ? '<ul class="plain-list">' + rows.map(({ cells }) => '<li>' +
          cells.map(({ value }, i) => i <= 1 ? '<b>' + esc(value) + '</b>' : '<span>' + esc(value) + '</span>').join(' ') + '</li>').join('') +
          '</ul>' : perRow ? '' : '<div class="empty-note">暂无规则</div>'), { drawer:true });
    }
    function toggleTag(value, redraw = true) {
      if (!canEdit('tags')) return;
      const current = draft().tags;
      const next = current.includes(value) ? current.filter((tag) => tag !== value) : [...current, value];
      snapshot();
      draft().tags = next;
      if (redraw) {
        const old = editor.querySelector('[data-tag="' + CSS.escape(value) + '"]');
        if (old) {
          old.classList.toggle('on', next.includes(value));
          old.setAttribute('aria-pressed', next.includes(value));
        } else drawEditor();
      } else drawEditor();
    }
    function showTags() {
      const data = tree();
      const tagList = (branch) => '<ul class="tag-tree">' + branch.map((node) => '<li><label title="' +
        esc(node.note || node.value) + '">' + (node.selectable ? '<input type="checkbox" data-tree-tag="' +
        esc(node.value) + '"' + (draft().tags.includes(node.value) ? ' checked' : '') + (canEdit('tags') ? '' : ' disabled') + '>' :
          '<span aria-hidden="true">◇</span>') + '<span>' + esc(node.name) + '</span></label>' +
        (node.children.length ? tagList(node.children) : '') + '</li>').join('') + '</ul>';
      const dialog = U.show('标签库', (data.roots.length ? tagList(data.roots) : '<div class="empty-note">暂无标签</div>') +
        '<footer class="dialog-actions"><button class="pill" id="tag-add"' + (canEdit('tags') ? '' : ' disabled') +
        '>新增标签</button></footer>', { drawer:true });
      dialog.querySelectorAll('[data-tree-tag]').forEach((input) =>
        input.addEventListener('change', () => toggleTag(input.dataset.treeTag, false)));
      dialog.querySelector('#tag-add').addEventListener('click', showNewTag);
    }
    function showNewTag() {
      if (!canEdit('tags')) return;
      const options = tree().flat.filter((node) => node.depth < 3).map((node) => '<option value="' +
        esc(JSON.stringify(node.path)) + '">' + esc(node.path.join(' / ')) + '</option>').join('');
      const form = U.show('新增标签', '<form id="new-tag-form"><label>上级标签<select name="parent"><option value="[]">一级标签</option>' +
        options + '</select></label><label>名称<input name="name" maxlength="80" required autofocus></label><div class="form-error" role="alert"></div>' +
        '<footer class="dialog-actions"><button type="button" class="plain" data-close>取消</button><button class="pill" type="submit">新增</button></footer></form>')
        .querySelector('form');
      form.addEventListener('submit', async (event) => {
        event.preventDefault();
        if (saving) return;
        const task = selected;
        try {
          const data = new FormData(form);
          const tag = C.newTag(tree(), JSON.parse(data.get('parent')), data.get('name'));
          saving = true;
          form.querySelector('[type=submit]').disabled = true;
          project = await C.storage.save({ ...project, customTags:[...project.customTags, tag], updatedAt:Date.now() });
          if (controller.signal.aborted) return;
          saving = false;
          if (same(task, selected)) toggleTag(tag.value);
          if (form.isConnected) U.close();
          U.toast('已新增标签');
        } catch (error) {
          form.querySelector('.form-error').textContent = error.message;
        } finally {
          saving = false;
          form.querySelector('[type=submit]').disabled = false;
        }
      });
    }
    function showAppend() {
      if (added) { choose(added); return; }
      const task = selected;
      U.show('新增标注', '<div class="append-options">' + Object.entries(kinds).map(([kind, text]) =>
        '<button class="ghost" data-append-kind="' + kind + '">' + text + '</button>').join('') + '</div>').querySelectorAll('[data-append-kind]')
        .forEach((target) => target.addEventListener('click', () => {
          const kind = target.dataset.appendKind;
          try {
            added = C.nextAnnotation(workbook, project, task, kind);
            const d = C.draftForVideo(workbook, activeProject(), added);
            d.kind = kind;
            if (kind !== 'description') {
              const max = duration(), time = Math.max(0, Math.min(video.currentTime, max - 0.1));
              d.start = String(time); d.end = String(Math.min(max, time + 2));
            }
            edits.set(C.keyOf(added), d);
            U.close();
            choose(added);
          } catch (error) { U.toast(error.message, true); }
        }));
    }
    function discard() {
      if (!added || !same(added, selected)) return;
      edits.delete(key()); originals.delete(key()); undo.delete(key()); redo.delete(key());
      const target = { path:added.path, row:added.styleRow };
      added = null;
      choose(target);
    }

    function showExport() {
      const { remaining, total, done } = status();
      const { changes, addedRows, addedTags, removedTags, newTags } = C.changeSummary(project);
      const entries = changes.map((patch) => {
        const sheet = workbook.sheets.find((item) => item.path === patch.path);
        return '<tr><td>' + esc(sheet.name) + ' · ' + esc(patch.address) + '</td><td>' +
          esc(C.labels.video[patch.role] || patch.role) + '</td><td>' + esc(patch.original || '—') + '</td><td>' +
          esc(patch.value === '' ? '—' : patch.value) + '</td></tr>';
      }).join('');
      const more = addedRows.map((item) =>
        '<li><b>' + esc(C.sheetFor(workbook, item).name) + ' · 第 ' + item.row + ' 行</b><span>' +
        esc(read(item, 'id')) + ' · ' + esc(read(item, 'type') || kinds[draftOf(item).kind]) + '</span></li>').join('');
      const unresolved = remaining.map((item) => '<li><span>' + esc(read(item, 'id') || '第 ' + item.row + ' 行') +
        ' · ' + esc(kinds[draftOf(item).kind]) + '</span><button class="ghost" data-locate="' +
        esc(C.keyOf(item)) + '">定位</button></li>').join('');
      const dialog = U.show('导出 Excel', '<div class="export-stats"><div><b>' + changes.length + '</b><span>修改单元格</span></div>' +
        '<div><b>' + addedRows.length + '</b><span>新增行</span></div><div><b>+' + addedTags + ' / −' + removedTags +
        '</b><span>标签增删</span></div></div>' +
        (newTags ? '<p class="export-inline">本机新增标签 ' + newTags + ' 个</p>' : '') +
        '<h3>改动清单</h3>' + (entries ? '<div class="export-table"><table><thead><tr><th>位置</th><th>字段</th><th>原值</th><th>新值</th></tr></thead><tbody>' +
          entries + '</tbody></table></div>' : more ? '' : '<div class="empty-note">暂无改动</div>') +
        (more ? '<ul class="plain-list">' + more + '</ul>' : '') + '<h3>未完成 · ' + remaining.length + '</h3>' +
        (unresolved ? '<ul class="locate-list">' + unresolved + '</ul>' : '<div class="empty-note">✓ 全部完成</div>') +
        '<footer class="dialog-actions"><span class="export-count">' + done + ' / ' + total + '</span>' +
        '<button class="pill" id="download-book">导出 Excel</button></footer>', { wide:true });
      dialog.querySelectorAll('[data-locate]').forEach((target) => target.addEventListener('click', () => {
        U.close();
        choose(remaining.find((item) => C.keyOf(item) === target.dataset.locate));
      }));
      dialog.querySelector('#download-book').addEventListener('click', () => {
        try {
          const bytes = C.exportWorkbook(workbook, project.patches, project.addedRows);
          const url = URL.createObjectURL(new Blob([bytes], { type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
          const link = document.createElement('a');
          link.href = url;
          link.download = workbook.name.replace(/\.xlsx$/i, '') + '_标注.xlsx';
          link.click();
          setTimeout(() => URL.revokeObjectURL(url), 30000);
          U.close();
          U.toast('已导出 Excel');
        } catch (error) { U.toast(error.message, true); }
      });
    }

    async function save() {
      if (saving) return;
      const current = selected, currentKey = key();
      const before = tasks(), at = before.findIndex((task) => same(task, current));
      const appending = same(added, current);
      try {
        const result = C.saveVideo(workbook, project, current, draft(), {
          added:appending ? added : undefined, duration:knownMediaDuration(), seconds:(performance.now() - selectedAt) / 1000
        });
        if (result.errors.length) {
          const first = result.errors[0];
          const target = get('#edit-' + first.role);
          if (target && !target.disabled) {
            target.setAttribute('aria-invalid', 'true');
            target.focus();
          }
          U.toast(first.message, true);
          return;
        }
        saving = true;
        drawProgress();
        project = await C.storage.save(result.project);
        if (controller.signal.aborted) return;
        if (appending) added = null;
        edits.delete(currentKey);
        originals.delete(currentKey);
        undo.delete(currentKey);
        redo.delete(currentKey);
        saving = false;
        U.toast('已保存 · 第 ' + (at + 1) + ' 条');
        const ordered = tasks();
        const remaining = status().remaining;
        if (!remaining.length && !added) {
          choose(current, video.currentTime, true);
          showExport();
        } else {
          const pending = new Set(remaining.map(C.keyOf));
          if (added) pending.add(C.keyOf(added));
          const after = ordered.findIndex((task) => same(task, current));
          const next = [...ordered.slice(after + 1), ...ordered.slice(0, after)].find((task) => pending.has(C.keyOf(task)));
          choose(next || current, undefined, true);
          get('[data-action=select]').focus({ preventScroll:true });
        }
      } catch (error) {
        if (!controller.signal.aborted) U.toast(error.message, true);
      } finally {
        saving = false;
        if (!controller.signal.aborted) drawProgress();
      }
    }

    function togglePlay() {
      if (!video.getAttribute('src')) { U.toast('请先选择视频', true); return; }
      if (!video.paused) video.pause();
      else video.play().catch(() => U.toast('视频无法播放', true));
    }
    on(video, 'loadedmetadata', () => {
      mediaMessage('', false);
      // 视频框按视频本身的宽高比显示，竖屏视频不会被压成窄条
      if (video.videoWidth && video.videoHeight) get('.video-frame').style.setProperty('--ratio', video.videoWidth / video.videoHeight);
      video.playbackRate = speeds[speedIndex];
      if (pendingSeek !== null && pendingSeek !== video.currentTime) seek(pendingSeek);
      pendingSeek = null;
      drawTimeline();
    });
    on(video, 'error', () => { if (video.getAttribute('src')) mediaMessage('视频无法加载'); });
    for (const name of ['timeupdate', 'pause', 'play', 'durationchange']) on(video, name, clock);
    on(get('#scrub'), 'input', (event) => seek(Number(event.target.value)));
    on(get('#media-file'), 'change', async (event) => {
      const file = event.target.files[0];
      event.target.value = '';
      if (!file) return;
      const task = selected, identity = mediaIdentity(task);
      try {
        await C.storage.putMedia(project.id, identity, file);
        if (!controller.signal.aborted && mediaIdentity(selected) === identity) {
          pendingSeek = C.secondsOf(draft().start) ?? 0;
          await loadMedia(task, true);
        }
      } catch (error) { U.toast(error.message, true); }
    });
    on(editor, 'focusin', (event) => { focusGroup = event.target.dataset.field ? { role:event.target.dataset.field, recorded:false } : null; });
    on(editor, 'input', (event) => {
      const { field } = event.target.dataset;
      if (!field || saving || event.target.tagName === 'SELECT') return;
      if (!focusGroup?.recorded || focusGroup.role !== field) {
        snapshot();
        focusGroup = { role:field, recorded:true };
      }
      draft()[field] = event.target.value;
      event.target.removeAttribute('aria-invalid');
      if (field === 'start' || field === 'end' || field === 'eventName') drawTimeline();
    });
    on(editor, 'change', (event) => {
      const { field } = event.target.dataset;
      if (!field || event.target.tagName !== 'SELECT') return;
      if (field === 'scope') setScope(event.target.value);
      else edit(field, event.target.value);
      get('#edit-' + field)?.focus();
    });
    on(timeline, 'click', timelineClick);
    on(timeline, 'pointerdown', startDrag);
    on(timeline, 'pointermove', moveDrag);
    on(timeline, 'pointerup', endDrag);
    on(timeline, 'pointercancel', endDrag);

    on(root, 'click', (event) => {
      const target = event.target.closest('button');
      if (!target || saving) return;
      if (target.hasAttribute('data-tag')) { toggleTag(target.dataset.tag); return; }
      if (target.dataset.source) { edit('source', target.dataset.source); return; }
      if (target.dataset.kind) { setKind(target.dataset.kind); return; }
      switch (target.dataset.action) {
        case 'prev': step(-1); break;
        case 'next': step(1); break;
        case 'select': seek(C.secondsOf(draft().start) ?? 0); break;
        case 'append': showAppend(); break;
        case 'discard': discard(); break;
        case 'rules': showRules(); break;
        case 'tags': showTags(); break;
        case 'new-tag': showNewTag(); break;
        case 'undo': moveHistory(undo, redo); break;
        case 'redo': moveHistory(redo, undo); break;
        case 'help': U.help(); break;
        case 'export': showExport(); break;
        case 'qc': callbacks.qc(project); break;
        case 'mapping': callbacks.mapping(project, selected.path); break;
        case 'play': togglePlay(); break;
        case 'attach': get('#media-file').click(); break;
        case 'speed':
          speedIndex = (speedIndex + 1) % speeds.length;
          video.playbackRate = speeds[speedIndex];
          target.textContent = speeds[speedIndex] + '×';
          break;
        case 'save': save(); break;
      }
    });
    on(document, 'keydown', (event) => {
      if (U.overlay.open || event.isComposing || event.altKey || event.metaKey || saving) return;
      const typing = event.target.matches?.('input,textarea,select,[contenteditable]');
      if (event.key === 'Enter' && ((typing && event.ctrlKey) || (!typing && !event.target.matches?.('button,a')))) {
        event.preventDefault();
        save();
        return;
      }
      if (typing || event.ctrlKey) return;
      const value = event.key.toLowerCase();
      if (event.key === 'Enter' && event.target.dataset?.action === 'select') {
        event.preventDefault();
        save();
      } else if (value === ' ') { event.preventDefault(); togglePlay(); }
      else if (value === 'j' || value === 'l') { event.preventDefault(); seek(video.currentTime + (value === 'j' ? -1 : 1)); }
      else if (value === 'k') { event.preventDefault(); video.pause(); }
      else if (value === 'arrowleft' || value === 'arrowright') { event.preventDefault(); step(value === 'arrowleft' ? -1 : 1); }
      else if (value === '?' || (event.code === 'Slash' && event.shiftKey)) { event.preventDefault(); U.help(); }
      else if (/^[1-9]$/.test(value)) {
        const node = visibleTags()[Number(value) - 1];
        if (node) { event.preventDefault(); toggleTag(node.value); }
      }
    });

    choose(status().remaining[0] || tasks()[0]);
    return {
      update(updated) {
        const current = selected;
        project = updated;
        edits.clear(); originals.clear(); undo.clear(); redo.clear();
        added = null;
        choose(tasks().find((task) => same(task, current)) || status().remaining[0] || tasks()[0], undefined, true);
      },
      destroy() {
        controller.abort();
        video.pause();
        video.removeAttribute('src');
        video.load();
        if (blobUrl) URL.revokeObjectURL(blobUrl);
      }
    };
  }
  U.openVideo = openVideo;
})();
