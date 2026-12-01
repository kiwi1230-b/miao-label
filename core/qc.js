(() => {
  'use strict';
  // 质检：抽样、判定、报告、导出（原表写回 + 追加“质检记录”“质检汇总”两张表）。
  const C = globalThis.MiaoCore;
  const verdicts = { pass:{ label:'通过', icon:'✓' }, fixed:{ label:'修改后通过', icon:'✎' }, reject:{ label:'驳回', icon:'✕' } };
  const issueTypes = {
    video:['描述不准确或有遗漏', '时间段不准确', '答案错误', '可回答性判断错误', '事件名称或分类错误', '标签错误或遗漏', '信息来源选择错误', '不符合标注规则', '错别字或格式问题'],
    image:['评分偏差', '缺失或错误元素遗漏', '缺陷未框选或框选不准', '缺陷说明不准确', '反推提示词不准确', '排序不合理', '标签错误或遗漏', '不符合标注规则', '错别字或格式问题'],
    text:['审核结果判断错误', '错误类型遗漏或错选', '问题备注不清楚', '改写仍有错误', '改写未保留原意或格式', '舍弃理由不充分', '优质源缺失或不可靠', '不符合标注规则', '错别字或格式问题']
  };
  // 质检员可以修改的标注字段（按类型）。
  const editableRoles = {
    video:['description', 'question', 'answerability', 'answer', 'eventName', 'eventDescription', 'category', 'start', 'end', 'tags', 'source'],
    image:['consistency', 'mismatch', 'aesthetic', 'regions', 'defect', 'caption', 'ranking', 'best', 'reason', 'tags'],
    text:['verdict', 'tags', 'note', 'discard', 'rewrite', 'source']
  };

  function typeOf(workbook, project, task) {
    if (project.type === 'video') return C.typeNames[C.draftForVideo(workbook, project, task).kind] || '视频标注';
    if (project.type === 'image') return C.imageKinds[C.draftForImage(workbook, project, task).kind] || '文生图标注';
    return C.sheetFor(workbook, task).name;
  }
  function mulberry(seed) {
    let a = seed >>> 0;
    return () => {
      a = a + 0x6d2b79f5 >>> 0;
      let t = a;
      t = Math.imul(t ^ t >>> 15, t | 1);
      t ^= t + Math.imul(t ^ t >>> 7, t | 61);
      return ((t ^ t >>> 14) >>> 0) / 4294967296;
    };
  }
  function shuffle(list, random) {
    const copy = [...list];
    for (let i = copy.length - 1; i > 0; i--) {
      const j = Math.floor(random() * (i + 1));
      [copy[i], copy[j]] = [copy[j], copy[i]];
    }
    return copy;
  }
  function pool(workbook, project, settings) {
    return C.taskList(workbook, project).filter((task) => !settings.onlyDone || C.isComplete(workbook, project, task));
  }
  // 返回抽中的条目键，按原表顺序排列。
  function sample(workbook, project, settings) {
    const candidates = pool(workbook, project, settings);
    const random = mulberry(Number(settings.seed) || 1);
    const order = new Map(C.taskList(workbook, project).map((task, i) => [C.keyOf(task), i]));
    const groups = new Map();
    for (const task of candidates) {
      const group = settings.stratify ? typeOf(workbook, project, task) : '全部';
      if (!groups.has(group)) groups.set(group, []);
      groups.get(group).push(task);
    }
    let chosen = [];
    if (settings.mode === 'all') chosen = candidates;
    else if (settings.mode === 'ratio') {
      const ratio = Math.max(0, Math.min(100, Number(settings.value) || 0)) / 100;
      for (const tasks of groups.values()) chosen.push(...shuffle(tasks, random).slice(0, Math.max(1, Math.ceil(tasks.length * ratio))));
    } else {
      const total = Math.max(0, Math.min(candidates.length, Math.floor(Number(settings.value) || 0)));
      const quotas = [...groups].map(([name, tasks]) => ({ name, tasks, exact:total * tasks.length / candidates.length }));
      quotas.forEach((quota) => { quota.count = Math.floor(quota.exact); });
      let left = total - quotas.reduce((sum, quota) => sum + quota.count, 0);
      for (const quota of [...quotas].sort((a, b) => (b.exact - b.count) - (a.exact - a.count))) {
        if (left <= 0) break;
        if (quota.count < quota.tasks.length) { quota.count++; left--; }
      }
      for (const quota of quotas) chosen.push(...shuffle(quota.tasks, random).slice(0, quota.count));
    }
    return chosen.map(C.keyOf).sort((a, b) => order.get(a) - order.get(b));
  }
  function startBatch(workbook, project, settings) {
    const keys = sample(workbook, project, settings);
    if (!keys.length) throw new Error(settings.onlyDone ? '还没有标完的条目' : '没有可抽检的条目');
    return { ...project, qc:{ ...(project.qc || {}), batch:{ ...settings, keys, createdAt:Date.now() }, keys, verdicts:{}, edits:{} } };
  }
  const taskOf = (workbook, project, key) => C.taskList(workbook, project).find((task) => C.keyOf(task) === key);

  // 质检员修改字段：写进补丁，同时记录修改前的值，便于报告和撤销。
  function qcEdit(workbook, project, task, role, value, turn = 1) {
    const next = { ...project, patches:{ ...project.patches }, qc:{ ...project.qc, edits:{ ...project.qc.edits } } };
    const key = C.keyOf(task), field = role + (turn > 1 ? '#' + turn : '');
    const record = { ...(next.qc.edits[key] || {}) };
    if (!(field in record)) record[field] = { before:C.readField(workbook, project, task, role, turn), role, turn };
    C.patchField(workbook, next, task, role, value, turn);
    const after = C.readField(workbook, next, task, role, turn);
    if (after === record[field].before) delete record[field];
    else record[field] = { ...record[field], after };
    next.qc.edits[key] = record;
    if (!Object.keys(record).length) delete next.qc.edits[key];
    // 判定后再改内容，判定失效需重新提交。
    if (next.qc.verdicts?.[key]) {
      next.qc.verdicts = { ...next.qc.verdicts };
      delete next.qc.verdicts[key];
    }
    return next;
  }
  function judge(project, task, { verdict, issues = [], note = '', by = '' }) {
    const key = C.keyOf(task);
    const changed = Object.keys(project.qc.edits?.[key] || {}).length > 0;
    let result = verdict;
    if (verdict === 'pass' && changed) result = 'fixed';
    if (result === 'fixed' && !changed) return { error:'修改后通过需要先修改标注内容' };
    if (result === 'reject' && !issues.length) return { error:'驳回请选择问题类型' };
    if (result === 'reject' && !String(note).trim()) return { error:'驳回请写质检意见' };
    if (!verdicts[result]) return { error:'请选择判定' };
    return { project:{ ...project, qc:{ ...project.qc, verdicts:{ ...project.qc.verdicts,
      [key]:{ verdict:result, issues:[...issues], note:String(note).trim(), by, at:Date.now() } } } }, verdict:result };
  }

  function report(workbook, project) {
    const keys = project.qc?.keys || [], all = project.qc?.verdicts || {};
    const counts = { pass:0, fixed:0, reject:0 };
    const issues = new Map(), byType = new Map();
    for (const key of keys) {
      const task = taskOf(workbook, project, key);
      const type = task ? typeOf(workbook, project, task) : '—';
      if (!byType.has(type)) byType.set(type, { type, total:0, pass:0, fixed:0, reject:0 });
      const row = byType.get(type);
      row.total++;
      const entry = all[key];
      if (!entry) continue;
      counts[entry.verdict]++;
      row[entry.verdict]++;
      for (const issue of entry.issues) issues.set(issue, (issues.get(issue) || 0) + 1);
    }
    const judged = counts.pass + counts.fixed + counts.reject;
    const rate = (a, b) => b ? Math.round(1000 * a / b) / 10 : null;
    return { total:keys.length, judged, pending:keys.length - judged, ...counts, passRate:rate(counts.pass + counts.fixed, judged),
      fixRate:rate(counts.fixed, judged), issues:[...issues].sort((a, b) => b[1] - a[1]), byType:[...byType.values()] };
  }

  // ---------------------------------------------------------------- 追加工作表
  const cellRef = (col, row) => { let name = ''; for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name; return name + row; };
  function sheetXml(rows) {
    const body = rows.map((cells, r) => '<row r="' + (r + 1) + '">' + cells.map((value, c) => {
      const ref = cellRef(c + 1, r + 1);
      if (typeof value === 'number' && Number.isFinite(value)) return '<c r="' + ref + '"><v>' + value + '</v></c>';
      if (value === '' || value === null || value === undefined) return '';
      return '<c r="' + ref + '" t="inlineStr"' + (r === 0 ? ' s="0"' : '') + '><is><t xml:space="preserve">' + C.xml.escape(String(value)) + '</t></is></c>';
    }).join('') + '</row>').join('');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      '<sheetData>' + body + '</sheetData></worksheet>';
  }
  const text = (bytes) => new TextDecoder().decode(bytes);
  const encode = (value) => new Uint8Array(new TextEncoder().encode(value));
  function appendSheets(bytes, sheets) {
    const parts = fflate.unzipSync(bytes);
    let book = text(parts['xl/workbook.xml']), rels = text(parts['xl/_rels/workbook.xml.rels']), types = text(parts['[Content_Types].xml']);
    const names = new Set([...book.matchAll(/<(?:\w+:)?sheet\b[^>]*\bname="([^"]*)"/g)].map((m) => m[1]));
    let sheetId = Math.max(0, ...[...book.matchAll(/\bsheetId="(\d+)"/g)].map((m) => Number(m[1])));
    let fileNo = Math.max(0, ...Object.keys(parts).map((p) => Number(/^xl\/worksheets\/sheet(\d+)\.xml$/.exec(p)?.[1] || 0)));
    const relIds = new Set([...rels.matchAll(/\bId="([^"]+)"/g)].map((m) => m[1]));
    const prefix = /<(\w+:)?sheets\b/.exec(book)?.[1] || '';
    for (const { name, rows } of sheets) {
      let finalName = name, n = 2;
      while (names.has(finalName)) finalName = name + n++;
      names.add(finalName);
      const file = 'sheet' + ++fileNo + '.xml';
      let rid = 'rIdQc' + fileNo;
      while (relIds.has(rid)) rid += 'x';
      relIds.add(rid);
      parts['xl/worksheets/' + file] = encode(sheetXml(rows));
      rels = rels.replace(/<\/Relationships>\s*$/, '<Relationship Id="' + rid +
        '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/' + file + '"/></Relationships>');
      types = types.replace(/<\/Types>\s*$/, '<Override PartName="/xl/worksheets/' + file +
        '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
      book = book.replace(new RegExp('</' + prefix + 'sheets>'), '<' + prefix + 'sheet name="' + C.xml.escape(finalName) + '" sheetId="' + ++sheetId +
        '" r:id="' + rid + '"/></' + prefix + 'sheets>');
    }
    if (!/xmlns:r=/.test(book)) book = book.replace(/<(\w+:)?workbook\b/, (m) => m + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
    parts['xl/workbook.xml'] = encode(book);
    parts['xl/_rels/workbook.xml.rels'] = encode(rels);
    parts['[Content_Types].xml'] = encode(types);
    return fflate.zipSync(parts, { level:6 });
  }

  function exportQc(workbook, project, { markReject = false } = {}) {
    const next = { ...project, patches:{ ...project.patches } };
    const keys = project.qc?.keys || [], all = project.qc?.verdicts || {};
    const tasks = new Map(C.taskList(workbook, project).map((task) => [C.keyOf(task), task]));
    for (const key of keys) {
      const entry = all[key], task = tasks.get(key);
      if (!entry || !task) continue;
      const write = (role, value) => { if (C.columnFor(next, task, role) && C.canWrite(workbook, next, task, role)) C.patchField(workbook, next, task, role, value); };
      write('qcResult', verdicts[entry.verdict].label);
      write('qcNote', [entry.issues.join('、'), entry.note].filter(Boolean).join('：'));
      write('qcBy', entry.by);
      if (markReject && entry.verdict === 'reject' && C.columnFor(next, task, 'status')) write('status', '质检驳回');
    }
    const base = C.exportWorkbook(workbook, next.patches, next.addedRows);
    const labels = C.labels[project.type];
    const records = [['序号', '工作表', '原表行', '编号', '任务类型', '判定', '问题类型', '质检意见', '修改字段', '修改前', '修改后', '质检员', '时间']];
    keys.forEach((key, i) => {
      const task = tasks.get(key), entry = all[key];
      if (!task) return;
      const edits = Object.values(project.qc.edits?.[key] || {});
      const label = (edit) => (edit.turn > 1 ? '第' + edit.turn + '轮 ' : '') + (labels[edit.role] || edit.role);
      records.push([i + 1, C.sheetFor(workbook, task).name, task.row, C.readField(workbook, project, task, 'id'), typeOf(workbook, project, task),
        entry ? verdicts[entry.verdict].label : '未判定', entry?.issues.join('、') || '', entry?.note || '',
        edits.map(label).join('；'), edits.map((edit) => edit.before).join('；'), edits.map((edit) => edit.after).join('；'),
        entry?.by || '', entry ? new Date(entry.at).toLocaleString('zh-CN') : '']);
    });
    const r = report(workbook, project), batch = project.qc.batch;
    const summary = [['项目', '数值'], ['抽样方式', { ratio:'按比例 ' + batch.value + '%', count:'固定 ' + batch.value + ' 条', all:'全检' }[batch.mode]],
      ['抽样编号', batch.seed], ['只抽已标注', batch.onlyDone ? '是' : '否'], ['按类型分层', batch.stratify ? '是' : '否'],
      ['抽检条数', r.total], ['已判定', r.judged], ['通过', r.pass], ['修改后通过', r.fixed], ['驳回', r.reject],
      ['合格率', r.passRate === null ? '—' : r.passRate + '%'], ['修改率', r.fixRate === null ? '—' : r.fixRate + '%'], [],
      ['任务类型', '抽检', '通过', '修改后通过', '驳回', '合格率'],
      ...r.byType.map((row) => [row.type, row.total, row.pass, row.fixed, row.reject,
        row.pass + row.fixed + row.reject ? Math.round(1000 * (row.pass + row.fixed) / (row.pass + row.fixed + row.reject)) / 10 + '%' : '—'])];
    if (r.issues.length) summary.push([], ['问题类型', '次数'], ...r.issues);
    return appendSheets(base, [{ name:'质检记录', rows:records }, { name:'质检汇总', rows:summary }]);
  }

  C.qc = { verdicts, issueTypes, editableRoles, typeOf, sample, startBatch, taskOf, qcEdit, judge, report, exportQc, appendSheets };
})();
