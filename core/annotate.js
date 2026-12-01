(() => {
  'use strict';
  // 文生图与文本对话的草稿、校验和保存。规则与旧版平台一致，只是不依赖界面。
  const C = globalThis.MiaoCore;
  const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
  const MIN_CAPTION = 15;
  const imageKinds = { consistency:'图文一致性评分', quality:'画面质量评估', caption:'图像反推提示词', ranking:'多图对比排序' };
  const basename = (ref) => String(ref).replaceAll('\\', '/').split('/').at(-1).split(/[?#]/)[0];

  function imageKind(value) {
    const text = String(value || '');
    if (/一致/.test(text)) return 'consistency';
    if (/质量|美观|缺陷/.test(text)) return 'quality';
    if (/反推|描述/.test(text)) return 'caption';
    if (/排序|对比/.test(text)) return 'ranking';
    return '';
  }
  function imageList(workbook, project, task) {
    const column = C.columnFor(project, task, 'image');
    if (!column) return [];
    const cell = C.sheetFor(workbook, task)?.cells.get(column + task.row);
    const raw = C.readField(workbook, project, task, 'image');
    const list = raw.split(/[;；|\n]+/).map((item) => item.trim()).filter(Boolean);
    return cell?.link && list.length <= 1 ? [cell.link] : list;
  }
  // 同一提示词（同编号）的所有行组成一组，图片按文件名自然顺序编为 A、B、C。
  function groupOf(workbook, project, task) {
    const id = C.readField(workbook, project, task, 'id');
    const prompt = C.readField(workbook, project, task, 'prompt');
    return C.taskList(workbook, project).filter((item) => item.path === task.path && (id ?
      C.readField(workbook, project, item, 'id') === id : C.readField(workbook, project, item, 'prompt') === prompt));
  }
  function groupImages(workbook, project, task) {
    const images = [];
    for (const item of groupOf(workbook, project, task)) {
      for (const ref of imageList(workbook, project, item)) if (!images.includes(ref)) images.push(ref);
    }
    return images.sort((a, b) => basename(a).localeCompare(basename(b), 'zh-CN', { numeric:true }) || a.localeCompare(b));
  }
  const letterOf = (images, ref) => { const i = images.indexOf(ref); return i < 0 ? '?' : LETTERS[i] || '#' + (i + 1); };
  const rankingOrder = (value) => String(value || '').toUpperCase().split(/[>＞,，\s]+/).map((item) => item.trim()).filter(Boolean);
  function parseRegions(value) {
    return String(value || '').split(/[;；\n]+/).map((part) => part.match(/-?\d+(?:\.\d+)?/g))
      .filter((match) => match && match.length >= 4).map((match) => match.slice(0, 4).map(Number));
  }
  const round1 = (value) => Math.round(value * 10) / 10;
  const formatRegions = (boxes) => boxes.map((box) => box.map(round1).join(',')).join('; ');

  function draftForImage(workbook, project, task) {
    const roles = ['type', 'consistency', 'mismatch', 'aesthetic', 'regions', 'defect', 'caption', 'ranking', 'best', 'reason', 'tags'];
    const draft = Object.fromEntries(roles.map((role) => [role, C.readField(workbook, project, task, role)]));
    draft.kind = imageKind(draft.type) || (C.columnFor(project, task, 'consistency') ? 'consistency' :
      C.columnFor(project, task, 'aesthetic') ? 'quality' : C.columnFor(project, task, 'caption') ? 'caption' : 'ranking');
    const tree = C.tagTree(workbook, project.config, project, C.mapFor(project, task), task.row);
    draft.tags = C.splitTags(draft.tags);
    draft.tagDelimiter = tree.delimiter;
    return draft;
  }
  function validateImage(workbook, project, task, draft) {
    const errors = [];
    const label = (role) => C.labels.image[role] || role;
    const filled = (role) => String(draft[role] ?? '').trim() !== '';
    const need = (role, message) => {
      if (!C.columnFor(project, task, role)) errors.push({ role, message:'请对应' + label(role) + '列' });
      else if (!filled(role)) errors.push({ role, message:message || '请填写' + label(role) });
    };
    const score = (role) => {
      need(role, '请打' + label(role));
      const value = Number(draft[role]);
      if (filled(role) && !(Number.isInteger(value) && value >= 1 && value <= 5)) errors.push({ role, message:label(role) + '应为 1 至 5' });
      return value;
    };
    const images = imageList(workbook, project, task);
    if (!images.length) errors.push({ role:'image', message:'本条没有图片' });
    if (draft.kind === 'consistency') {
      const value = score('consistency');
      if (value >= 1 && value < 5) need('mismatch', '低于 5 分请写明缺失或错误的元素');
    } else if (draft.kind === 'quality') {
      const value = score('aesthetic');
      const text = String(draft.regions || '').trim();
      const boxes = parseRegions(text);
      if (text && boxes.length !== text.split(/[;；\n]+/).filter((part) => part.trim()).length) {
        errors.push({ role:'regions', message:'缺陷区域格式应为 x,y,宽,高' });
      }
      if (boxes.some((box) => box.some((n) => n < 0 || n > 100) || box[2] <= 0 || box[3] <= 0)) {
        errors.push({ role:'regions', message:'缺陷区域应在图片范围内' });
      }
      if ((value >= 1 && value <= 3) || boxes.length) need('defect', boxes.length ? '请说明框选的缺陷' : '3 分及以下请写缺陷说明');
    } else if (draft.kind === 'caption') {
      need('caption');
      const length = String(draft.caption || '').replace(/\s/g, '').length;
      if (length && length < MIN_CAPTION) errors.push({ role:'caption', message:'反推提示词不少于 ' + MIN_CAPTION + ' 字' });
    } else if (draft.kind === 'ranking') {
      const all = groupImages(workbook, project, task);
      const expected = images.map((ref) => letterOf(all, ref));
      const order = rankingOrder(draft.ranking);
      if (images.length < 2) errors.push({ role:'image', message:'对比排序至少需要 2 张图' });
      need('ranking', '请依次点图完成排序');
      if (order.length && (order.length !== expected.length || new Set(order).size !== order.length ||
          !expected.every((letter) => order.includes(letter)))) {
        errors.push({ role:'ranking', message:'排序须包含全部图片（' + expected.join('、') + '）' });
      }
      need('reason');
    }
    return errors;
  }

  // 只写入当前任务类型需要的列，其余列保持原值。
  function writeValues(workbook, next, task, values, labels) {
    for (const [role, value] of Object.entries(values)) {
      if (!C.columnFor(next, task, role)) continue;
      const previous = C.readField(workbook, next, task, role);
      if (String(value) === previous || (typeof value === 'number' && Number(previous) === value && previous.trim())) continue;
      if (!C.canWrite(workbook, next, task, role)) return [{ role, message:(labels[role] || role) + '列只读' }];
      C.patchField(workbook, next, task, role, value);
    }
    return [];
  }
  function finish(workbook, project, next, task, seconds) {
    const key = C.keyOf(task);
    if (!C.isComplete(workbook, project, task) || project.progress[key]) {
      next.progress[key] ||= { at:Date.now(), seconds:Math.max(0, seconds || 0) };
    }
    return C.summarize(workbook, next);
  }
  const copyProject = (project) => ({ ...project, patches:{ ...project.patches }, addedRows:[...project.addedRows],
    progress:{ ...project.progress }, customTags:[...project.customTags] });

  function saveImage(workbook, project, task, draft, settings = {}) {
    const next = copyProject(project);
    const errors = validateImage(workbook, next, task, draft);
    if (errors.length) return { errors };
    const roles = { consistency:['consistency', 'mismatch'], quality:['aesthetic', 'regions', 'defect'],
      caption:['caption'], ranking:['ranking', 'best', 'reason'] }[draft.kind];
    const values = {};
    for (const role of roles) {
      const raw = String(draft[role] ?? '').trim();
      values[role] = ['consistency', 'aesthetic'].includes(role) && raw ? Number(raw) : raw;
    }
    if (draft.kind === 'ranking') {
      const all = groupImages(workbook, next, task);
      const first = all[LETTERS.indexOf(rankingOrder(draft.ranking)[0])];
      values.ranking = rankingOrder(draft.ranking).join('>');
      if (first) values.best = basename(first);
    }
    if (draft.kind === 'quality') values.regions = formatRegions(parseRegions(draft.regions));
    values.tags = draft.tags.join(draft.tagDelimiter);
    values.status = C.isComplete(workbook, next, task) ? C.readField(workbook, next, task, 'status') || '已标注' : '已标注';
    const failed = writeValues(workbook, next, task, values, C.labels.image);
    if (failed.length) return { errors:failed };
    return { project:finish(workbook, project, next, task, settings.seconds), errors:[] };
  }

  // ---------------------------------------------------------------- 文本对话
  const verdictOf = (value) => /改写|不通过/.test(value) ? 'rewrite' : /舍弃|弃/.test(value) ? 'discard' : /通过/.test(value) ? 'pass' : '';
  function turnsOf(workbook, project, task) {
    const mapping = C.mapFor(project, task);
    return Object.keys(mapping?.turnFields || {}).map(Number).sort((a, b) => a - b).filter((turn) =>
      C.readField(workbook, project, task, 'prompt', turn).trim() || C.readField(workbook, project, task, 'response', turn).trim());
  }
  function draftForTurn(workbook, project, task, turn) {
    const roles = ['prompt', 'response', 'reference', 'verdict', 'tags', 'note', 'discard', 'source', 'rewrite'];
    const draft = Object.fromEntries(roles.map((role) => [role, C.readField(workbook, project, task, role, turn)]));
    const tree = C.tagTree(workbook, project.config, project, C.mapFor(project, task), task.row, turn);
    draft.tags = C.splitTags(draft.tags);
    draft.tagDelimiter = tree.delimiter;
    return draft;
  }
  function validateTurn(workbook, project, task, turn, draft) {
    const errors = [];
    const has = (role) => !!C.columnFor(project, task, role, turn);
    const need = (role, message) => {
      if (!has(role)) errors.push({ role, turn, message:'请对应' + (C.labels.text[role] || role) + '列' });
      else if (!String(draft[role] ?? '').trim()) errors.push({ role, turn, message });
    };
    need('verdict', '请选择审核结果');
    const verdict = verdictOf(draft.verdict);
    if (verdict === 'rewrite') {
      if (has('tags') && !draft.tags.length) errors.push({ role:'tags', turn, message:'不通过请选择错误类型' });
      need('rewrite', '请填写改写回答');
      if (String(draft.rewrite).trim() && String(draft.rewrite).trim() === String(draft.response).trim()) {
        errors.push({ role:'rewrite', turn, message:'改写不能与原回答相同' });
      }
    }
    if (verdict === 'discard') {
      if (has('discard')) need('discard', '请写舍弃原因');
      else if (has('note')) need('note', '请写舍弃原因');
    }
    return errors;
  }
  // drafts 以轮次为键。全部轮次通过校验时，这一条对话记为完成。
  function saveText(workbook, project, task, drafts, settings = {}) {
    const next = copyProject(project);
    const errors = [];
    for (const [turn, draft] of Object.entries(drafts)) {
      const issues = validateTurn(workbook, next, task, Number(turn), draft);
      if (issues.length) { errors.push(...issues); continue; }
      const verdict = verdictOf(draft.verdict);
      const values = { verdict:draft.verdict, tags:draft.tags.join(draft.tagDelimiter), note:String(draft.note || '').trim(),
        source:String(draft.source || '').trim(),
        rewrite:verdict === 'rewrite' ? String(draft.rewrite || '').trim() : C.readField(workbook, next, task, 'rewrite', Number(turn)),
        discard:verdict === 'discard' ? String(draft.discard || '').trim() : C.readField(workbook, next, task, 'discard', Number(turn)) };
      for (const [role, value] of Object.entries(values)) {
        if (!C.columnFor(next, task, role, Number(turn))) continue;
        if (String(value) === C.readField(workbook, next, task, role, Number(turn))) continue;
        if (!C.canWrite(workbook, next, task, role, Number(turn))) return { errors:[{ role, turn:Number(turn), message:C.labels.text[role] + '列只读' }] };
        C.patchField(workbook, next, task, role, value, Number(turn));
      }
    }
    if (errors.length && settings.strict) return { errors };
    const turns = turnsOf(workbook, next, task);
    const allDone = turns.length && turns.every((turn) => !validateTurn(workbook, next, task, turn, draftForTurn(workbook, next, task, turn)).length);
    if (allDone) {
      if (settings.annotator && C.columnFor(next, task, 'annotator') && C.canWrite(workbook, next, task, 'annotator') &&
          !C.readField(workbook, next, task, 'annotator').trim()) C.patchField(workbook, next, task, 'annotator', settings.annotator);
      if (C.columnFor(next, task, 'status') && C.canWrite(workbook, next, task, 'status') && !C.isComplete(workbook, next, task)) {
        C.patchField(workbook, next, task, 'status', '已标注');
      }
      return { project:finish(workbook, project, next, task, settings.seconds), errors, complete:true };
    }
    return { project:C.summarize(workbook, next), errors, complete:false };
  }

  // 逐字比较，用于改写回答与原回答的红绿对比。
  function diffText(before, after) {
    const a = [...String(before || '')], b = [...String(after || '')];
    if (a.length * b.length > 4e6) return [{ type:'del', text:a.join('') }, { type:'add', text:b.join('') }];
    const dp = Array.from({ length:a.length + 1 }, () => new Uint32Array(b.length + 1));
    for (let i = a.length - 1; i >= 0; i--) for (let j = b.length - 1; j >= 0; j--) {
      dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    }
    const out = [];
    const push = (type, text) => { if (out.at(-1)?.type === type) out.at(-1).text += text; else out.push({ type, text }); };
    let i = 0, j = 0;
    while (i < a.length && j < b.length) {
      if (a[i] === b[j]) { push('same', a[i]); i++; j++; }
      else if (dp[i + 1][j] >= dp[i][j + 1]) push('del', a[i++]);
      else push('add', b[j++]);
    }
    while (i < a.length) push('del', a[i++]);
    while (j < b.length) push('add', b[j++]);
    return out;
  }

  Object.assign(C, { LETTERS, imageKinds, imageKind, imageList, groupOf, groupImages, letterOf, rankingOrder, parseRegions,
    formatRegions, basename, draftForImage, validateImage, saveImage, verdictOf, turnsOf, draftForTurn, validateTurn, saveText, diffText });
})();
