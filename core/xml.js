(() => {
  'use strict';
  const C = globalThis.MiaoCore ||= {};
  const entities = { amp:'&', lt:'<', gt:'>', quot:'"', apos:"'" };
  const escaped = { '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&apos;' };
  const decode = (text) => text.replace(/&(amp|lt|gt|quot|apos|#\d+|#x[\da-fA-F]+);/g, (_, key) =>
    key[0] === '#' ? String.fromCodePoint(key[1] === 'x' ? parseInt(key.slice(2), 16) : Number(key.slice(1))) : entities[key]);
  const escape = (text) => String(text).replace(/[&<>"']/g, (char) => escaped[char]);
  const attributes = (text) => Object.fromEntries([...text.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)]
    .map(([, key, a, b]) => [key, decode(a ?? b)]));
  const content = (node) => !node ? '' : node.children.map((part) => typeof part === 'string' ? part : content(part)).join('');
  const elements = (node, name) => (node?.children || []).filter((part) => typeof part !== 'string' && (!name || part.local === name));
  const child = (node, name) => elements(node, name)[0];
  const walk = function* (node, name) {
    for (const part of elements(node)) {
      if (part.local === name) yield part;
      yield* walk(part, name);
    }
  };

  // 记录元素在原文中的位置，导出时只替换写入范围。
  function parse(xml) {
    const doc = { children:[] };
    const stack = [doc];
    const tokens = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<\/?[^\s<>/][^\s<>/=]*(?:[^<>"']|"[^"]*"|'[^']*')*>|[^<]+/g;
    let offset = 0;
    for (const token of xml.matchAll(tokens)) {
      const [raw] = token;
      const start = token.index;
      if (start !== offset) throw new Error('工作簿 XML 无法解析');
      offset = start + raw.length;
      const parent = stack.at(-1);
      if (raw.startsWith('<?') || raw.startsWith('<!--')) continue;
      if (raw.startsWith('<![CDATA[')) {
        parent.children.push(raw.slice(9, -3));
      } else if (raw.startsWith('</')) {
        if (parent.name !== raw.slice(2, -1).trim()) throw new Error('工作簿 XML 标签未闭合');
        parent.close = start;
        parent.end = offset;
        stack.pop();
      } else if (raw.startsWith('<')) {
        const name = raw.match(/^<([:\w.-]+)/)?.[1];
        if (!name || raw.startsWith('<!')) throw new Error('工作簿 XML 包含不支持的声明');
        const empty = raw.endsWith('/>');
        const node = {
          name, local:name.split(':').at(-1), prefix:name.includes(':') ? name.split(':')[0] + ':' : '',
          attrs:attributes(raw.slice(name.length + 1, empty ? -2 : -1)), children:[],
          start, openEnd:offset, close:offset, end:offset, empty
        };
        parent.children.push(node);
        if (!empty) stack.push(node);
      } else {
        parent.children.push(decode(raw));
      }
    }
    if (offset !== xml.length || stack.length !== 1 || elements(doc).length !== 1 || doc.children.some((part) => typeof part === 'string' && part.trim())) {
      throw new Error('工作簿 XML 无法解析');
    }
    return child(doc);
  }

  function apply(xml, edits) {
    let output = '';
    let offset = 0;
    for (const { start, end, value } of edits.sort((a, b) => a.start - b.start || a.end - b.end)) {
      if (start < offset) throw new Error('工作簿修改范围重叠');
      output += xml.slice(offset, start) + value;
      offset = end;
    }
    return output + xml.slice(offset);
  }
  C.xml = { parse, content, elements, child, walk, escape, apply };
})();
