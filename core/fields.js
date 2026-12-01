(() => {
  'use strict';
  const C = globalThis.MiaoCore;
  const types = {
    video:{ label:'视频', icon:'▶' },
    image:{ label:'文生图', icon:'▧' },
    text:{ label:'文本对话', icon:'✎' }
  };
  const shared = {
    id:['编号', '任务编号', '素材编号', '提示词编号', '对话编号', '题号', '序号', 'id'],
    type:['任务类型', '标注类型', '类型', 'task_type'],
    status:['标注状态', '完成状态', '状态'],
    rule:['规则说明', '标注规则'],
    qcResult:['质检结果', '质检结论', '质检判定'],
    qcNote:['质检意见', '质检备注', '质检问题'],
    qcBy:['质检员', '质检人']
  };
  const schemas = {
    video:{
      ...shared,
      video:['视频', '视频链接', '视频路径', '视频地址', 'video', 'video_url', 'video_path'],
      description:['描述', '视频描述', '标准描述', 'caption', 'description'],
      scope:['描述范围', '范围'],
      question:['问题', '提问', 'question'],
      answer:['标准答案', '答案', '标准回答', 'answer'],
      answerability:['可回答性', '是否可回答'],
      eventName:['事件名称', '事件名', 'event_name'],
      eventDescription:['事件描述', '事件说明'],
      category:['分类', '事件分类', '事件类别'],
      start:['开始时间(秒)', '开始时间', '起始时间(秒)', '起始时间', '起点', 'start', 'start_time'],
      end:['结束时间(秒)', '结束时间', '终点', 'end', 'end_time'],
      tags:['标签', '分类标签', 'tags'],
      source:['信息来源', '判断依据', 'source']
    },
    image:{
      ...shared,
      image:['图片', '图片路径', '图片链接', '生成图片', 'image', 'image_url', 'image_path'],
      prompt:['提示词', '正向提示词', '文本提示', 'prompt'],
      negative:['负向提示词', '反向提示词', 'negative_prompt'],
      model:['生成模型', '模型', 'model'],
      consistency:['一致性评分', '图文一致性', '一致性'],
      mismatch:['缺失或错误元素', '不一致元素'],
      aesthetic:['美观度评分', '美观度', '画面质量评分', '质量评分'],
      regions:['缺陷区域', '缺陷框'],
      defect:['缺陷说明', '缺陷描述'],
      caption:['反推提示词', '图片描述', '反推描述'],
      ranking:['排序结果', '排序'],
      best:['最佳图片', '首选图片'],
      reason:['排序理由', '排序原因'],
      tags:['标签', '分类标签', '缺陷标签']
    },
    text:{
      ...shared,
      annotator:['标注人', '标注员'], remark:['备注'],
      prompt:['用户提问', '提问', '问题', 'prompt'], response:['模型回答', '原回答', '回答', 'response'],
      reference:['参考回答', '参考response'], verdict:['审核结果', '审核结论'],
      tags:['错误类型', '问题类型', '标签'], note:['问题备注', '问题说明', '不通过详细原因'],
      discard:['舍弃原因'], source:['优质源', '来源链接'], rewrite:['改写回答', '正确改写', '交付response']
    }
  };
  const turnRoles = ['prompt', 'response', 'reference', 'verdict', 'tags', 'note', 'discard', 'source', 'rewrite'];
  const labels = Object.fromEntries(Object.entries(schemas).map(([type, schema]) =>
    [type, Object.fromEntries(Object.entries(schema).map(([role, [label]]) => [role, label]))]));
  const normalize = (label) => String(label).normalize('NFKC').toLowerCase().replace(/[\s_-]+/g, '');
  const lookups = Object.fromEntries(Object.entries(schemas).map(([type, schema]) =>
    [type, new Map(Object.entries(schema).flatMap(([role, names]) => names.map((value) => [normalize(value), role])))]));
  const textPatterns = [
    ['discard', /^(?:舍弃|弃用)/], ['note', /^(?:问题备注|问题说明|不通过.*原因|详细原因)/],
    ['reference', /^(?:参考|plus)/], ['rewrite', /^(?:改写|正确改写|交付)/], ['source', /^(?:优质源|来源链接|核验)/],
    ['verdict', /^(?:审核结果|审核结论|是否通过)/], ['tags', /^(?:错误类型|问题类型|标签)/],
    ['prompt', /^(?:prompt|提问|问题|用户提问|用户问题|query|用户指令)\d*(?:\(|$)/],
    ['response', /^(?:原?response|模型回答|回答|回复|答案|模型输出|原回答)\d*(?:\(|$)/]
  ];
  const auxPatterns = {
    rules:/规则|规范|rubric/i, tags:/标签体系|标签库|标签选项|分类体系|tag.?system/i,
    media:/素材来源|素材清单|媒体来源/i, index:/词条|词库/i, notes:/试标说明|使用说明|导入说明/i
  };
  const typeNames = { description:'视频描述', qa:'视频问答', event:'事件时间段' };
  const answerOptions = ['有充分依据', '只能部分回答', '视频未提供相关信息', '问题含糊或前提错误'];
  function videoType(value) {
    const text = normalize(value);
    if (/问答|qa|question/.test(text)) return 'qa';
    if (/事件|event/.test(text)) return 'event';
    if (/描述|description|caption/.test(text)) return 'description';
    return '';
  }

  function mapColumns(sheet, header, type) {
    const fields = {}, turnFields = {};
    let turn = 0;
    for (const { column, label } of C.headerColumns(sheet, header)) {
      const key = normalize(label);
      const role = lookups[type].get(key) || (type === 'text' && textPatterns.find(([, pattern]) => pattern.test(key))?.[0]);
      if (!role) continue;
      if (type !== 'text' || !turnRoles.includes(role)) {
        fields[role] ||= column;
        continue;
      }
      const numbered = /^(?:prompt|提问|用户提问|问题|query|原?response|模型回答|回答|回复)(\d+)/.exec(key);
      if (numbered) turn = Number(numbered[1]);
      else if (!turn || turnFields[turn]?.[role] || (role === 'prompt' && turnFields[turn]?.response)) turn++;
      if (turn < 1 || turn > 256) continue;
      turnFields[turn] ||= {};
      turnFields[turn][role] ||= column;
    }
    return { path:sheet.path, header, fields, turnFields };
  }

  function scoreMapping(mapping, type) {
    const fields = mapping.fields;
    const count = Object.keys(fields).filter((key) => !Object.hasOwn(shared, key)).length;
    if (type === 'video') return (fields.video ? 18 : 0) + (fields.eventName ? 4 : 0) + (fields.answerability ? 4 : 0) + count;
    if (type === 'image') return (fields.image ? 15 : 0) + (fields.prompt ? 4 : 0) +
      (fields.consistency ? 6 : 0) + (fields.aesthetic ? 6 : 0) + count;
    const turns = Object.values(mapping.turnFields);
    const first = turns[0];
    return (first?.prompt ? 5 : 0) + (first?.response ? 5 : 0) + (first?.verdict ? 8 : 0) +
      (first?.rewrite ? 5 : 0) + (first?.prompt && first?.response ? 6 : 0) + count + Math.min(turns.length, 4) + (first?.tags ? 2 : 0);
  }
  function candidates(sheet, type) {
    return [...sheet.rows.values()].filter((row) => [...row.cells.values()].some((cell) => cell.value.trim())).slice(0, 40)
      .map(({ row }) => {
        const mapping = mapColumns(sheet, row, type);
        return { mapping, type, score:scoreMapping(mapping, type) };
      });
  }
  function detectWorkbook(workbook, forceType) {
    const auxiliary = {};
    for (const [role, pattern] of Object.entries(auxPatterns)) {
      auxiliary[role] = workbook.sheets.find((sheet) => pattern.test(sheet.name))?.path || '';
    }
    const excluded = new Set(Object.values(auxiliary));
    const visible = workbook.sheets.filter((sheet) => !excluded.has(sheet.path) && sheet.state === 'visible');
    const sheets = visible.length ? visible : workbook.sheets.filter((sheet) => !excluded.has(sheet.path));
    if (!sheets.length) sheets.push(workbook.sheets[0]);
    const bestBySheet = new Map(sheets.map((sheet) => [sheet.path, (forceType ? [forceType] : Object.keys(types)).map((type) =>
      candidates(sheet, type).sort((a, b) => b.score - a.score)[0] ||
      { score:0, type, mapping:mapColumns(sheet, 1, type) })]));
    const all = [...bestBySheet.values()].flat().sort((a, b) => b.score - a.score);
    const best = all[0];
    const detected = best.score >= 4 ? best : all.find((candidate) => candidate.type === (forceType || 'video'));
    const matches = [...bestBySheet.values()].map((values) => values.find(({ type }) => type === detected.type))
      .filter((entry) => entry === detected || (entry.score >= 8 && (
        detected.type === 'text' ? Object.values(entry.mapping.turnFields).some((turn) => turn.prompt && turn.response) :
          entry.mapping.fields[detected.type === 'image' ? 'image' : 'video']
      )));
    const mappings = [detected, ...matches.filter((entry) => entry !== detected)].map(({ mapping }) => mapping);
    return { type:detected.type, confident:!!forceType || detected.score >= 8, mappings, auxiliary };
  }

  function sourceRows(workbook, mapping) {
    const sheet = workbook.sheets.find(({ path }) => path === mapping.path);
    if (!sheet) return [];
    const keyColumns = new Set([mapping.fields.id, mapping.fields.video, mapping.fields.image,
      ...Object.values(mapping.turnFields).flatMap((turn) => [turn.prompt, turn.response])].filter(Boolean));
    return [...sheet.rows.values()].filter((row) => row.row > mapping.header).filter((row) => {
      const entries = keyColumns.size ? [...keyColumns].map((col) => row.cells.get(col)) : [...row.cells.values()];
      return entries.some((cell) => cell && (cell.value.trim() || cell.link));
    }).map(({ row }) => row).sort((a, b) => a - b);
  }

  function missingFields(workbook, config, mapping) {
    const sheet = workbook.sheets.find(({ path }) => path === mapping.path);
    const required = new Map();
    const add = (roles, turn = 0) => {
      for (const role of roles) {
        const field = turn ? mapping.turnFields[turn]?.[role] : mapping.fields[role];
        if (!field) required.set(turn + ':' + role, { role, turn, label:labels[config.type][role] });
      }
    };
    const rows = sourceRows(workbook, mapping);
    const values = (role) => rows.map((row) => sheet.cells.get(mapping.fields[role] + row)?.value || '');
    if (config.type === 'video') {
      add(['video']);
      const kinds = new Set(values('type').map(videoType).filter(Boolean));
      if (!kinds.size) {
        if (mapping.fields.question && !mapping.fields.description) kinds.add('qa');
        else if (mapping.fields.eventName && !mapping.fields.description) kinds.add('event');
        else kinds.add('description');
      }
      if (kinds.has('description')) add(['description']);
      if (kinds.has('qa')) add(['question', 'answer', 'answerability']);
      if (kinds.has('event')) add(['eventName', 'eventDescription', 'category', 'start', 'end']);
      if (values('scope').includes('分段') || values('start').some(Boolean) || values('end').some(Boolean)) add(['start', 'end']);
    } else if (config.type === 'image') {
      add(['image']);
      const kinds = values('type').join(' ');
      if (/一致/.test(kinds)) add(['prompt', 'consistency', 'mismatch']);
      if (/质量|美观/.test(kinds)) add(['aesthetic', 'regions', 'defect']);
      if (/反推/.test(kinds)) add(['caption']);
      if (/排序/.test(kinds)) add(['ranking', 'best', 'reason']);
      if (!kinds.trim() && !['consistency', 'aesthetic', 'caption', 'ranking'].some((role) => mapping.fields[role])) add(['consistency']);
    } else {
      for (const turn of Object.keys(mapping.turnFields).map(Number).sort((a, b) => a - b).concat(mapping.turnFields[1] ? [] : [1])) {
        add(['prompt', 'response', 'verdict', 'rewrite'], turn);
      }
    }
    return [...required.values()];
  }

  Object.assign(C, { types, labels, turnRoles, typeNames, answerOptions, videoType, mapColumns, detectWorkbook, missingFields, sourceRows });
})();
