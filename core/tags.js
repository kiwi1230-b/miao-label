(() => {
  'use strict';
  const C = globalThis.MiaoCore;
  const separator = /\s*\/\s*/;
  const splitTags = (value) => String(value ?? '').split(/[,，、;；]/).map((tag) => tag.trim()).filter(Boolean);
  function optionPath(value) {
    const text = String(value).trim();
    const match = /^【([^】]+)】(.*)$/.exec(text);
    return (match ? [match[1], ...match[2].split(separator)] : text.split(separator))
      .map((part) => part.trim()).filter(Boolean).slice(0, 3);
  }
  const valueOfPath = (path, style) => style === 'bracket' && path.length > 1 ?
    '【' + path[0] + '】' + path.slice(1).join(' / ') : path.join(' / ');

  function auxiliaryRows(workbook, path) {
    const sheet = workbook.sheets.find((item) => item.path === path);
    if (!sheet) return [];
    return [...sheet.rows.values()].sort((a, b) => a.row - b.row).map(({ row, cells }) =>
      ({ row, cells:[...cells.values()].filter((cell) => cell.value.trim()).sort((a, b) => a.index - b.index)
        .map(({ column, value }) => ({ column, value })) })).filter((item) => item.cells.length);
  }

  function readTagSheet(workbook, path) {
    const rows = auxiliaryRows(workbook, path);
    const found = rows.findIndex(({ cells }) => cells.some(({ value }) => /^(?:一级标签|完整路径|标签层级|标签)$/.test(value.trim())));
    const header = rows[Math.max(0, found)]?.cells || [];
    const column = (label) => header.find((cell) => cell.value.trim() === label)?.column;
    const read = ({ cells }, col) => cells.find((cell) => cell.column === col)?.value || '';
    const levels = ['一级标签', '二级标签', '三级标签'].map(column).filter(Boolean);
    let lineage = [];
    const entries = [];
    for (const row of rows.slice(Math.max(0, found) + 1)) {
      let path = [];
      if (column('完整路径')) {
        path = optionPath(read(row, column('完整路径')));
      } else if (levels.length) {
        const values = levels.map((col) => read(row, col).trim());
        const deepest = values.findLastIndex(Boolean);
        path = values.slice(0, deepest + 1).map((value, i) => value || lineage[i] || '');
        if (path.some((value) => !value)) continue;
      } else {
        const name = read(row, column('标签层级') || column('标签') || header[0]?.column);
        if (!name.trim()) continue;
        const indent = name.match(/^\s*(—*)/)[1].length;
        path = indent ? [...lineage.slice(0, Math.min(2, Math.floor(indent / 2))), name.replace(/^[\s—]+/, '').trim()] : optionPath(name);
      }
      if (!path.length) continue;
      lineage = path;
      entries.push({ path, note:read(row, column('说明')) });
    }
    return entries;
  }

  function tagTree(workbook, config, project = {}, mapping = config.mappings[0], row = mapping.header + 1, turn = 1) {
    const sheet = workbook.sheets.find((item) => item.path === mapping.path);
    const column = config.type === 'text' ? mapping.turnFields[turn]?.tags : mapping.fields.tags;
    const dropdown = C.dropdown(workbook, sheet, column, row) || C.dropdown(workbook, sheet, column, mapping.header + 1, false);
    const options = dropdown?.options || [];
    const style = options.some((value) => /^【[^】]+】/.test(value)) ? 'bracket' : 'slash';
    const base = readTagSheet(workbook, config.auxiliary.tags);
    const notes = new Map(base.map((entry) => [valueOfPath(entry.path, style), entry.note]));
    const roots = [];
    const flat = [];
    const nodes = new Map();
    const entries = options.length ? options.map((value) => ({ value, path:optionPath(value), note:notes.get(value) })) : base;
    const col = sheet && column ? [...sheet.cells.values()].filter((cell) => cell.column === column && cell.row > mapping.header) : [];
    const existing = col.flatMap((cell) => splitTags(cell.value));
    const knownPaths = new Set(entries.map(({ path }) => JSON.stringify(path)));
    for (const value of new Set(existing)) {
      const path = optionPath(value);
      if (path.length && !knownPaths.has(JSON.stringify(path))) entries.push({ value, path });
    }
    function insert(entry, custom) {
      let branch = roots;
      for (const [index, name] of entry.path.entries()) {
        const path = entry.path.slice(0, index + 1);
        const key = JSON.stringify(path);
        let node = nodes.get(key);
        if (!node) {
          node = { name, path, depth:path.length, value:valueOfPath(path, style), children:[], note:'', custom, selectable:true };
          nodes.set(key, node);
          branch.push(node);
        }
        if (index === entry.path.length - 1) {
          node.value = entry.value || node.value;
          node.note = entry.note || node.note;
          node.explicit = true;
        }
        branch = node.children;
      }
    }
    for (const entry of entries) insert(entry, false);
    for (const tag of project.customTags || []) insert(tag, true);
    function walk(branch) {
      for (const node of branch) {
        node.selectable = node.explicit || !node.children.length || (!options.length && style === 'slash');
        flat.push(node);
        walk(node.children);
      }
    }
    walk(roots);
    const delimiter = col.map((cell) => cell.value.match(/[,，、;；]/)?.[0]).find(Boolean) || (dropdown ? ',' : '、');
    return { roots, flat, style, delimiter };
  }
  function newTag(tree, parent, input) {
    const name = String(input).trim();
    if (!name || /[,，、;；"'【】/\r\n]/.test(name)) throw new Error('标签名称无效');
    if (!Array.isArray(parent) || parent.length >= 3 || (parent.length && !tree.flat.some((node) =>
      JSON.stringify(node.path) === JSON.stringify(parent)))) throw new Error('请选择一级或二级上级');
    const path = [...parent, name];
    if (tree.flat.some((node) => JSON.stringify(node.path) === JSON.stringify(path))) throw new Error('标签已存在');
    return { path, value:valueOfPath(path, tree.style) };
  }
  Object.assign(C, { auxiliaryRows, readTagSheet, tagTree, splitTags, optionPath, newTag });
})();
