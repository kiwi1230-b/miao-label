(() => {
  'use strict';
  const C = globalThis.MiaoCore;
  const X = C.xml;
  const columnIndex = (column) => [...column].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  function columnName(index) {
    let value = '';
    for (; index > 0; index = Math.floor((index - 1) / 26)) value = String.fromCharCode(65 + (index - 1) % 26) + value;
    return value;
  }
  function addressOf(ref) {
    const match = /^([A-Z]{1,3})([1-9]\d*)$/.exec(ref || '');
    if (!match) return null;
    const column = match[1], row = Number(match[2]), index = columnIndex(column);
    return row <= 1048576 && index <= 16384 ? { column, row, index } : null;
  }
  function rangeOf(ref) {
    const parts = ref.replaceAll('$', '').toUpperCase().split(':');
    const start = addressOf(parts[0]), end = addressOf(parts.at(-1));
    if (!start || !end || parts.length > 2) return null;
    return {
      r1:Math.min(start.row, end.row), r2:Math.max(start.row, end.row),
      c1:Math.min(start.index, end.index), c2:Math.max(start.index, end.index)
    };
  }
  const relsPath = (path) => path.replace(/([^/]+)$/, '_rels/$1.rels');
  const resolvePath = (base, relative) => decodeURIComponent(new URL(relative, 'https://xlsx.local/' + base).pathname.slice(1));
  const unescapeExcel = (value) => value.replace(/_x([\da-f]{4})_/gi, (_, code) => String.fromCharCode(parseInt(code, 16)));
  const escapeExcel = (value) => X.escape(String(value).replace(/_x[\da-f]{4}_|[\u0000-\u0008\u000b\u000c\u000d\u000e-\u001f\ufffe\uffff]/gi,
    (match) => match.length === 1 ? '_x' + match.charCodeAt(0).toString(16).padStart(4, '0') + '_' : '_x005f_' + match.slice(1)));
  function fromPart(workbook, path) {
    if (!Object.hasOwn(workbook.parts, path)) throw new Error('工作簿缺少部件 ' + path);
    const bytes = workbook.parts[path];
    if (bytes[0] === 255 && bytes[1] === 254) return new TextDecoder('utf-16le', { ignoreBOM:true }).decode(bytes);
    if (bytes[0] === 254 && bytes[1] === 255) return new TextDecoder('utf-16be', { ignoreBOM:true }).decode(bytes);
    if (bytes[0] === 239 && bytes[1] === 187 && bytes[2] === 191) return new TextDecoder('utf-8', { ignoreBOM:true }).decode(bytes);
    return fflate.strFromU8(bytes);
  }
  // fflate 0.8.2 自带的备用编码器会把表情等四字节字符编错，这里优先用标准 TextEncoder。
  function utf8(text) {
    if (typeof TextEncoder !== 'undefined') return new Uint8Array(new TextEncoder().encode(text));
    const out = [];
    for (const char of text) {
      const code = char.codePointAt(0);
      if (code < 0x80) out.push(code);
      else if (code < 0x800) out.push(0xc0 | code >> 6, 0x80 | code & 63);
      else if (code < 0x10000) out.push(0xe0 | code >> 12, 0x80 | code >> 6 & 63, 0x80 | code & 63);
      else out.push(0xf0 | code >> 18, 0x80 | code >> 12 & 63, 0x80 | code >> 6 & 63, 0x80 | code & 63);
    }
    return new Uint8Array(out);
  }
  function worksheetBytes(original, xml) {
    const le = original[0] === 255 && original[1] === 254;
    const be = original[0] === 254 && original[1] === 255;
    if (!le && !be) return utf8(xml);
    const bytes = new Uint8Array(xml.length * 2);
    const view = new DataView(bytes.buffer);
    for (let i = 0; i < xml.length; i++) view.setUint16(i * 2, xml.charCodeAt(i), le);
    return bytes;
  }
  function relationships(workbook, path) {
    if (!Object.hasOwn(workbook.parts, path)) return new Map();
    return new Map(X.elements(X.parse(fromPart(workbook, path)), 'Relationship').map(({ attrs }) => [attrs.Id, attrs]));
  }
  function relationshipId(node) {
    return Object.entries(node.attrs).find(([key]) => key.endsWith(':id'))?.[1];
  }
  function richText(node) {
    return unescapeExcel(X.elements(node).filter((part) => part.local === 't' || part.local === 'r')
      .map((part) => X.content(part.local === 't' ? part : X.child(part, 't'))).join(''));
  }
  function parseSheet(workbook, info, strings) {
    const xml = fromPart(workbook, info.path);
    const root = X.parse(xml);
    const data = X.child(root, 'sheetData');
    if (!data) throw new Error('数据表缺少行区');
    const links = relationships(workbook, relsPath(info.path));
    const hyperlinks = new Map(X.elements(X.child(root, 'hyperlinks'), 'hyperlink')
      .map((node) => [node.attrs.ref, links.get(relationshipId(node))?.Target]));
    const cells = new Map(), rows = new Map();
    let row = 0;
    for (const rowNode of X.elements(data, 'row')) {
      row = Number(rowNode.attrs.r || row + 1);
      const values = new Map();
      let index = 0;
      for (const node of X.elements(rowNode, 'c')) {
        const ref = node.attrs.r || columnName(index + 1) + row;
        const address = addressOf(ref);
        if (!address) continue;
        index = address.index;
        const raw = X.content(X.child(node, 'v'));
        const type = node.attrs.t || 'n';
        const value = type === 's' ? strings[Number(raw)] ?? '' : type === 'inlineStr' ? richText(X.child(node, 'is')) : raw;
        const cell = { ref, ...address, value, type, formula:!!X.child(node, 'f'), link:hyperlinks.get(ref), node };
        cells.set(ref, cell);
        values.set(address.column, cell);
      }
      rows.set(row, { row, cells:values, node:rowNode });
    }
    const validations = [...X.walk(root, 'dataValidation')].filter((node) => node.attrs.type === 'list').map((node) => {
      const formulaNode = X.child(node, 'formula1');
      return {
        ranges:(node.attrs.sqref || X.content(X.child(node, 'sqref'))).trim().split(/\s+/).map(rangeOf).filter(Boolean),
        formula:X.content(formulaNode).trim(), showErrorMessage:!['0', 'false'].includes(node.attrs.showErrorMessage)
      };
    });
    let lastRow = 0;
    for (const number of rows.keys()) lastRow = Math.max(lastRow, number);
    return { ...info, xml, root, data, cells, rows, lastRow, validations, protected:!!X.child(root, 'sheetProtection') };
  }
  function readWorkbook(input, name = '工作簿.xlsx') {
    const bytes = new Uint8Array(input);
    let parts;
    try { parts = fflate.unzipSync(bytes); }
    catch { throw new Error('无法读取 .xlsx 文件'); }
    const workbook = { name, bytes, parts, sheets:[], names:[] };
    const top = [...relationships(workbook, '_rels/.rels').values()].find((rel) => rel.Type?.endsWith('/officeDocument'));
    const path = top ? resolvePath('', top.Target) : 'xl/workbook.xml';
    const root = X.parse(fromPart(workbook, path));
    const rels = relationships(workbook, relsPath(path));
    const stringsRel = [...rels.values()].find((rel) => rel.Type?.endsWith('/sharedStrings'));
    const stringsPath = stringsRel ? resolvePath(path, stringsRel.Target) : 'xl/sharedStrings.xml';
    const strings = Object.hasOwn(parts, stringsPath) ? X.elements(X.parse(fromPart(workbook, stringsPath)), 'si').map(richText) : [];
    for (const [index, node] of X.elements(X.child(root, 'sheets'), 'sheet').entries()) {
      const rel = rels.get(relationshipId(node));
      if (!rel?.Type?.endsWith('/worksheet')) continue;
      workbook.sheets.push(parseSheet(workbook, { name:node.attrs.name, state:node.attrs.state || 'visible', path:resolvePath(path, rel.Target), index }, strings));
    }
    workbook.names = X.elements(X.child(root, 'definedNames'), 'definedName').map((node) =>
      ({ name:node.attrs.name, sheetIndex:node.attrs.localSheetId, formula:X.content(node) }));
    if (!workbook.sheets.length) throw new Error('没有可读取的工作表');
    return workbook;
  }

  function headerColumns(sheet, row) {
    return [...sheet.rows.get(Number(row))?.cells.values() || []].filter((cell) => cell.value.trim())
      .sort((a, b) => a.index - b.index).map(({ column, value }) => ({ column, label:value.trim() }));
  }

  function optionsFor(workbook, sheet, formula, depth = 0) {
    const text = formula.trim().replace(/^=/, '');
    if (!text || depth >= 8) return [];
    if (text.startsWith('"') && text.endsWith('"')) return text.slice(1, -1).replaceAll('""', '"').split(',').map((value) => value.trim()).filter(Boolean);
    const ref = /^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(text);
    if (ref) {
      const from = ref[1] || ref[2] ? workbook.sheets.find((item) => item.name.toLowerCase() === (ref[1]?.replaceAll("''", "'") || ref[2]).toLowerCase()) : sheet;
      const range = rangeOf(ref[3]);
      if (!from || !range) return [];
      return [...from.cells.values()].filter((cell) => cell.row >= range.r1 && cell.row <= range.r2 &&
        cell.index >= range.c1 && cell.index <= range.c2 && cell.value.trim())
        .sort((a, b) => a.row - b.row || a.index - b.index).map((cell) => cell.value.trim());
    }
    const names = workbook.names.filter((item) => item.name.toLowerCase() === text.toLowerCase());
    const named = names.find((item) => Number(item.sheetIndex) === sheet.index) || names.find((item) => item.sheetIndex === undefined);
    return named ? optionsFor(workbook, sheet, named.formula, depth + 1) : [];
  }
  function dropdown(workbook, sheet, column, row, exact = true) {
    if (!sheet || !column) return null;
    const index = columnIndex(column);
    const found = [];
    for (const validation of sheet.validations) {
      const range = validation.ranges.find((item) => item.c1 <= index && item.c2 >= index &&
        item.r2 >= row && (!exact || item.r1 <= row));
      if (!range) continue;
      const options = [...new Set(optionsFor(workbook, sheet, validation.formula))];
      if (options.length) found.push({ range, options, formula:validation.formula, showErrorMessage:validation.showErrorMessage });
    }
    return found[0] || null;
  }

  function cellXml(name, ref, value, opening, previous) {
    const prefix = name.includes(':') ? name.split(':')[0] + ':' : '';
    let head = opening ? opening.replace(/\/?>$/, '').replace(/\s+t\s*=\s*(?:"[^"]*"|'[^']*')/, '') : '<' + name + ' r="' + ref + '"';
    if (typeof value === 'number') return head + '><' + prefix + 'v>' + value + '</' + prefix + 'v>' + previous + '</' + name + '>';
    if (value === '') return previous ? head + '>' + previous + '</' + name + '>' : head + '/>';
    return head + ' t="inlineStr"><' + prefix + 'is><' + prefix + 't xml:space="preserve">' + escapeExcel(value) +
      '</' + prefix + 't></' + prefix + 'is>' + previous + '</' + name + '>';
  }
  function rewriteRow(sheet, row, writes, styleRow) {
    const current = sheet.rows.get(row);
    const node = current?.node;
    const prefix = node?.prefix ?? sheet.data.prefix;
    const template = sheet.rows.get(styleRow);
    const edits = [];
    const insertions = new Map();
    let newCells = '';
    for (const [ref, value] of writes) {
      const { column, index } = addressOf(ref);
      const cell = current?.cells.get(column);
      if (cell?.formula) throw new Error('公式单元格不能写入 ' + ref);
      if (cell) {
        const preserved = X.elements(cell.node).filter((part) => !['is', 'v'].includes(part.local))
          .map((part) => sheet.xml.slice(part.start, part.end)).join('');
        const replacement = cellXml(cell.node.name, ref, value, sheet.xml.slice(cell.node.start, cell.node.openEnd), preserved);
        edits.push({ start:cell.node.start, end:cell.node.end, value:replacement });
        continue;
      }
      if (value === '') continue;
      const name = prefix + 'c';
      const style = template?.cells.get(column)?.node.attrs.s;
      const replacement = cellXml(name, ref, value, style === undefined ? null : '<' + name + ' r="' + ref + '" s="' + X.escape(style) + '">', '');
      if (!node || node.empty) {
        newCells += replacement;
      } else {
        const next = [...current.cells.values()].find((item) => item.index > index);
        const ext = X.child(node, 'extLst');
        const offset = next?.node.start ?? ext?.start ?? node.close;
        insertions.set(offset, (insertions.get(offset) || '') + replacement);
      }
    }
    if (!node) {
      const format = ['s', 'customFormat', 'ht', 'customHeight'].filter((key) => template?.node.attrs[key] !== undefined)
        .map((key) => ' ' + key + '="' + X.escape(template.node.attrs[key]) + '"').join('');
      return '<' + prefix + 'row r="' + row + '"' + format + '>' + newCells + '</' + prefix + 'row>';
    }
    if (node.empty && newCells) return sheet.xml.slice(node.start, node.openEnd - 2) + '>' + newCells + '</' + node.name + '>';
    for (const [pos, value] of insertions) edits.push({ start:pos, end:pos, value });
    return X.apply(sheet.xml.slice(node.start, node.end), edits.map((edit) =>
      ({ ...edit, start:edit.start - node.start, end:edit.end - node.start })));
  }

  function exportWorkbook(workbook, patches = {}, addedRows = []) {
    const changes = new Map();
    function forSheet(path) {
      if (!changes.has(path)) changes.set(path, new Map());
      return changes.get(path);
    }
    for (const record of addedRows) {
      const sheet = workbook.sheets.find((item) => item.path === record.path);
      const rows = forSheet(record.path);
      if (!sheet || !Number.isInteger(record.row) || record.row <= sheet.lastRow || record.row > 1048576 || rows.has(record.row)) {
        throw new Error('追加行坐标无效');
      }
      rows.set(record.row, { append:true, styleRow:record.styleRow, writes:new Map(Object.entries(record.cells).map(([col, value]) => [col + record.row, value])) });
    }
    for (const { path, address, value } of Object.values(patches)) {
      const point = addressOf(address);
      if (!point) throw new Error('单元格地址无效');
      const rows = forSheet(path);
      if (!rows.has(point.row)) rows.set(point.row, { append:false, writes:new Map() });
      rows.get(point.row).writes.set(address, value);
    }
    if (!changes.size) return workbook.bytes.slice();
    const parts = { ...workbook.parts };
    for (const [path, rows] of changes) {
      const sheet = workbook.sheets.find((item) => item.path === path);
      if (!sheet || sheet.protected) throw new Error('工作表不可写入');
      const edits = [];
      let appended = '';
      for (const [row, change] of [...rows].sort(([a], [b]) => a - b)) {
        const node = sheet.rows.get(row)?.node;
        if (!node && !change.append) throw new Error('原表中没有第 ' + row + ' 行');
        const writes = [...change.writes].sort(([a], [b]) => (addressOf(a)?.index || 0) - (addressOf(b)?.index || 0));
        for (const [ref, value] of writes) {
          if (!addressOf(ref) || (typeof value !== 'string' && !Number.isFinite(value))) throw new Error('单元格内容无效 ' + ref);
        }
        const value = rewriteRow(sheet, row, writes, change.styleRow);
        if (node) edits.push({ start:node.start, end:node.end, value });
        else appended += value;
      }
      if (appended) {
        const { data } = sheet;
        if (data.empty) edits.push({ start:data.openEnd - 2, end:data.openEnd, value:'>' + appended + '</' + data.name + '>' });
        else edits.push({ start:data.close, end:data.close, value:appended });
      }
      // 工作表声明了使用范围时，只拓展其边界，保留原验证规则和工作表其他属性。
      const dimension = X.child(sheet.root, 'dimension');
      const original = dimension?.attrs.ref && rangeOf(dimension.attrs.ref);
      if (original) {
        const bounds = { ...original };
        for (const record of rows.values()) for (const [ref, value] of record.writes) {
          if (value === '') continue;
          const { row, index } = addressOf(ref);
          bounds.r1 = Math.min(bounds.r1, row); bounds.c1 = Math.min(bounds.c1, index);
          bounds.r2 = Math.max(bounds.r2, row); bounds.c2 = Math.max(bounds.c2, index);
        }
        if (Object.keys(bounds).some((key) => bounds[key] !== original[key])) {
          const ref = columnName(bounds.c1) + bounds.r1 + ':' + columnName(bounds.c2) + bounds.r2;
          const value = sheet.xml.slice(dimension.start, dimension.end).replace(/(\bref\s*=\s*)(["']).*?\2/,
            (_, open, quote) => open + quote + ref + quote);
          edits.push({ start:dimension.start, end:dimension.end, value });
        }
      }
      const xml = X.apply(sheet.xml, edits);
      X.parse(xml);
      parts[path] = worksheetBytes(parts[path], xml);
    }
    return fflate.zipSync(parts, { level:6 });
  }

  Object.assign(C, { readWorkbook, headerColumns, dropdown, addressOf, columnName, columnIndex, exportWorkbook });
})();
