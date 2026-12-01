(() => {
  'use strict';
  const C = globalThis.MiaoCore;
  const videoFields = ['type', 'scope', 'description', 'question', 'answer', 'answerability',
    'eventName', 'eventDescription', 'category', 'start', 'end', 'tags', 'source', 'status'];
  const imageFields = ['type', 'consistency', 'mismatch', 'aesthetic', 'regions', 'defect', 'caption',
    'ranking', 'best', 'reason', 'tags', 'status'];
  const textFields = ['verdict', 'tags', 'note', 'discard', 'source', 'rewrite', 'remark', 'annotator', 'status'];
  const keyOf = ({ path, row }) => path + '!' + row;
  const sheetFor = (workbook, task) => workbook.sheets.find((sheet) => sheet.path === task.path);
  const mapFor = (project, task) => project.config.mappings.find((mapping) => mapping.path === task.path);
  const recordFor = (project, task) => project.addedRows.find((record) => record.path === task.path && record.row === task.row);
  function columnFor(project, task, role, turn = 1) {
    const mapping = mapFor(project, task);
    return mapping?.fields[role] || mapping?.turnFields[turn]?.[role];
  }
  function taskList(workbook, project) {
    return project.config.mappings.flatMap((mapping) => [
      ...C.sourceRows(workbook, mapping).map((row) => ({ path:mapping.path, row })),
      ...project.addedRows.filter((item) => item.path === mapping.path).map(({ path, row }) => ({ path, row }))
    ]);
  }
  function readField(workbook, project, task, role, turn = 1) {
    const column = columnFor(project, task, role, turn);
    if (!column) return '';
    const address = column + task.row;
    return String(project.patches[task.path + '!' + address]?.value ??
      recordFor(project, task)?.cells[column] ?? sheetFor(workbook, task)?.cells.get(address)?.value ?? '');
  }
  function mediaReference(workbook, project, task) {
    const column = columnFor(project, task, 'video');
    return sheetFor(workbook, task)?.cells.get(column + task.row)?.link || readField(workbook, project, task, 'video');
  }
  function canWrite(workbook, project, task, role, turn = 1) {
    const sheet = sheetFor(workbook, task);
    const column = columnFor(project, task, role, turn);
    if (!column || !sheet || sheet.protected) return false;
    const target = C.addressOf(column + task.row);
    if (!target || sheet.cells.get(column + task.row)?.formula) return false;
    return !C.xml.elements(C.xml.child(sheet.root, 'mergeCells'), 'mergeCell').some(({ attrs }) => {
      const [first, last] = attrs.ref.split(':').map(C.addressOf);
      return first && last && (first.row !== target.row || first.index !== target.index) &&
        target.row >= first.row && target.row <= last.row && target.index >= first.index && target.index <= last.index;
    });
  }

  function newProject(id, name, config, demo = false) {
    const now = Date.now();
    return { id, name, type:config.type, config, demo, createdAt:now, updatedAt:now,
      patches:{}, addedRows:[], customTags:[], progress:{}, total:0, done:0, revision:0 };
  }
  function isComplete(workbook, project, task) {
    if (project.progress[keyOf(task)] || /^(?:已标注|已完成|完成|已通过|已质检|已交付)$/.test(readField(workbook, project, task, 'status').trim())) return true;
    // 文本表常常没有状态列：每一轮都已有合格的审核结果，就算标完。
    if (project.type === 'text' && !columnFor(project, task, 'status') && C.turnsOf) {
      const turns = C.turnsOf(workbook, project, task);
      return turns.length > 0 && turns.every((turn) => !C.validateTurn(workbook, project, task, turn, C.draftForTurn(workbook, project, task, turn)).length);
    }
    return false;
  }
  function progress(workbook, project) {
    const tasks = taskList(workbook, project);
    const remaining = tasks.filter((task) => !isComplete(workbook, project, task));
    return { tasks, remaining, total:tasks.length, done:tasks.length - remaining.length };
  }
  function summarize(workbook, project) {
    const { total, done } = progress(workbook, project);
    return { ...project, total, done, updatedAt:Date.now() };
  }
  function patchField(workbook, project, task, role, proposed, turn = 1) {
    const available = { video:videoFields, image:imageFields, text:textFields }[project.type];
    if (!available?.includes(role) && !['qcResult', 'qcNote', 'qcBy'].includes(role)) throw new Error('字段不可写入');
    const column = columnFor(project, task, role, turn);
    const sheet = sheetFor(workbook, task);
    if (!sheet?.rows.has(task.row) && !recordFor(project, task)) throw new Error('原表中没有该条目');
    if (!column || !canWrite(workbook, project, task, role, turn)) throw new Error('无法写入' + C.labels[project.type][role]);
    const address = column + task.row;
    const key = task.path + '!' + address;
    if (typeof proposed !== 'string' && !Number.isFinite(proposed)) throw new Error('标注值无效');
    if (typeof proposed === 'string' && proposed.length > 32767) throw new Error('单元格最多输入 32767 字符');
    const added = recordFor(project, task);
    const original = added?.cells[column] ?? sheet.cells.get(address)?.value ?? '';
    if (String(original) === String(proposed) || (typeof proposed === 'number' && String(original).trim() && Number(original) === proposed)) {
      delete project.patches[key];
    } else {
      project.patches[key] = { path:task.path, address, role, turn, original, value:proposed };
    }
  }

  function secondsOf(value) {
    const raw = String(value ?? '').trim();
    if (!raw) return null;
    if (/^\d+(?:\.\d+)?$/.test(raw)) return Number(raw);
    if (!/^\d+(?::[0-5]?\d){1,2}(?:\.\d+)?$/.test(raw)) return NaN;
    return raw.split(':').reduce((seconds, part) => seconds * 60 + Number(part), 0);
  }
  function formatTime(seconds) {
    if (!Number.isFinite(seconds)) return '';
    const centis = Math.round(Math.max(0, seconds) * 100);
    return String(Math.floor(centis / 6000)).padStart(2, '0') + ':' + (centis % 6000 / 100).toFixed(2).padStart(5, '0');
  }
  function draftForVideo(workbook, project, task) {
    const draft = Object.fromEntries(videoFields.filter((role) => role !== 'status')
      .map((role) => [role, readField(workbook, project, task, role)]));
    draft.kind = C.videoType(draft.type) || (draft.eventName || (columnFor(project, task, 'eventName') && !columnFor(project, task, 'description') && !columnFor(project, task, 'question')) ?
      'event' : draft.question || (!columnFor(project, task, 'description') && columnFor(project, task, 'question')) ? 'qa' : 'description');
    draft.scope ||= draft.start === '' && draft.end === '' ? '整段' : '分段';
    const tree = C.tagTree(workbook, project.config, project, mapFor(project, task), task.row);
    draft.tags = C.splitTags(draft.tags);
    draft.tagDelimiter = tree.delimiter;
    return draft;
  }

  function validateVideo(workbook, project, task, draft, duration) {
    const errors = [];
    const need = (role) => {
      const label = C.labels.video[role];
      if (!columnFor(project, task, role)) errors.push({ role, message:'请对应' + label + '列' });
      else if (!String(draft[role] ?? '').trim()) errors.push({ role, message:'请填写' + label });
    };
    const original = draftForVideo(workbook, project, task);
    if (!Object.hasOwn(C.typeNames, draft.kind)) errors.push({ role:'type', message:'请选择标注类型' });
    else if (!columnFor(project, task, 'type') && draft.kind !== original.kind) need('type');
    if (draft.kind === 'description') need('description');
    if (draft.kind === 'qa') {
      need('question');
      if (columnFor(project, task, 'answerability')) need('answerability');
      const options = optionsForField(workbook, project, task, 'answerability', C.answerOptions);
      if (draft.answerability && !options.includes(draft.answerability) && draft.answerability !== original.answerability) {
        errors.push({ role:'answerability', message:'请选择可回答性' });
      }
      if (!/未提供|无法|不可|前提错误|含糊|无依据|不支持/.test(draft.answerability)) need('answer');
    }
    if (draft.kind === 'event') ['eventName', 'eventDescription', 'category'].forEach(need);
    const whole = draft.kind === 'description' && draft.scope === '整段';
    const start = secondsOf(draft.start), end = secondsOf(draft.end);
    if (!whole && (draft.kind !== 'qa' || start !== null || end !== null)) {
      need('start');
      need('end');
      if (start !== null && end !== null) {
        if (!Number.isFinite(start) || !Number.isFinite(end) || start < 0 || end - start < 0.1 - 1e-8) {
          errors.push({ role:'end', message:'起止时间无效，至少相隔 0.1 秒' });
        } else if (Number.isFinite(duration) && end > duration + 0.005) {
          errors.push({ role:'end', message:'结束时间超出视频时长' });
        }
      }
    }
    return errors;
  }

  function optionsForField(workbook, project, task, role, fallback = [], turn = 1) {
    const sheet = sheetFor(workbook, task);
    const column = columnFor(project, task, role, turn);
    const mapping = mapFor(project, task);
    return (C.dropdown(workbook, sheet, column, task.row) ||
      (task.row > sheet?.lastRow && C.dropdown(workbook, sheet, column, mapping.header + 1, false)))?.options || fallback;
  }
  function nextAnnotation(workbook, project, source, kind) {
    const sheet = sheetFor(workbook, source);
    if (sheet.protected) throw new Error('受保护的工作表不能追加标注');
    if (!columnFor(project, source, 'type') && kind !== draftForVideo(workbook, project, source).kind) throw new Error('请先对应任务类型列');
    const row = Math.max(sheet.lastRow, ...project.addedRows.filter((item) => item.path === source.path).map((item) => item.row)) + 1;
    if (row > 1048576) throw new Error('已达到 Excel 行数上限');
    const cells = {};
    for (const role of ['id', 'video', 'type', 'source', 'scope']) {
      const column = columnFor(project, source, role);
      const value = role === 'type' ? C.typeNames[kind] : role === 'scope' ? (kind === 'description' ? '整段' : '') :
        role === 'video' ? readField(workbook, project, source, role) || mediaReference(workbook, project, source) :
          readField(workbook, project, source, role);
      if (column && value) cells[column] = value;
    }
    // 当原始视频用超链接且显示文字不是路径时，新增行仍保留可读取的视频地址。
    const link = mediaReference(workbook, project, source);
    if (link) cells[columnFor(project, source, 'video')] = link;
    return { path:source.path, row, cells, styleRow:recordFor(project, source)?.styleRow || source.row };
  }

  function saveVideo(workbook, project, task, draft, settings = {}) {
    let next = { ...project, patches:{ ...project.patches }, addedRows:[...project.addedRows], progress:{ ...project.progress },
      customTags:[...(settings.customTags ?? project.customTags)] };
    if (settings.added) {
      if (settings.added.path !== task.path || settings.added.row !== task.row || sheetFor(workbook, task).lastRow >= task.row ||
          recordFor(project, task)) throw new Error('追加行坐标无效');
      next.addedRows.push({ ...settings.added, cells:{ ...settings.added.cells } });
    }
    const errors = validateVideo(workbook, next, task, draft, settings.duration);
    if (errors.length) return { errors };
    const original = draftForVideo(workbook, next, task);
    const roles = draft.kind === 'description' ? ['description', 'scope'] : draft.kind === 'qa' ?
      ['question', 'answer', 'answerability'] : ['eventName', 'eventDescription', 'category'];
    const whole = draft.kind === 'description' && draft.scope === '整段';
    const values = {
      ...Object.fromEntries(roles.map((role) => [role, String(draft[role] ?? '').trim()])),
      type:draft.kind === original.kind && draft.type ? draft.type : C.typeNames[draft.kind],
      start:whole || secondsOf(draft.start) === null ? '' : secondsOf(draft.start),
      end:whole || secondsOf(draft.end) === null ? '' : secondsOf(draft.end),
      tags:draft.tags.join(draft.tagDelimiter), source:draft.source,
      status:isComplete(workbook, next, task) ? readField(workbook, next, task, 'status') || '已标注' : '已标注'
    };
    for (const [role, value] of Object.entries(values)) {
      if (!columnFor(next, task, role)) continue;
      const previous = readField(workbook, next, task, role);
      if (String(value) === previous || (typeof value === 'number' && secondsOf(previous) === value) ||
          (role === 'tags' && C.splitTags(previous).join('\n') === draft.tags.join('\n'))) continue;
      if (!canWrite(workbook, next, task, role)) return { errors:[{ role, message:C.labels.video[role] + '列只读' }] };
      patchField(workbook, next, task, role, value);
    }
    const key = keyOf(task);
    if (!isComplete(workbook, project, task) || project.progress[key]) {
      next.progress[key] ||= { at:Date.now(), seconds:Math.max(0, settings.seconds || 0) };
    }
    next = summarize(workbook, next);
    return { project:next, errors:[] };
  }

  function changeSummary(project) {
    const appended = new Set(project.addedRows.map(keyOf));
    const changes = Object.values(project.patches).filter((patch) => !appended.has(patch.path + '!' + C.addressOf(patch.address).row));
    let addedTags = 0, removedTags = 0;
    for (const patch of Object.values(project.patches)) {
      if (patch.role !== 'tags') continue;
      const before = new Set(C.splitTags(patch.original)), after = new Set(C.splitTags(patch.value));
      addedTags += [...after].filter((tag) => !before.has(tag)).length;
      removedTags += [...before].filter((tag) => !after.has(tag)).length;
    }
    return { changes, addedRows:project.addedRows, addedTags, removedTags, newTags:project.customTags.length };
  }
  Object.assign(C, { keyOf, sheetFor, mapFor, columnFor, taskList, readField, mediaReference, canWrite,
    newProject, isComplete, progress, summarize, patchField, secondsOf, formatTime, draftForVideo,
    validateVideo, optionsForField, nextAnnotation, saveVideo, changeSummary });
})();
