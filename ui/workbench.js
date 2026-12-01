(() => {
  'use strict';
  // 文生图、文本、质检共用的标注台外壳：顶栏、工具栏、导出、标签库、规则、快捷键。
  const C = globalThis.MiaoCore, U = globalThis.MiaoUI;
  const { esc } = U;
  const button = (action, text, label, cls = '', extra = '') => '<button type="button" class="' + cls + '" data-action="' +
    action + '" aria-label="' + esc(label) + '" title="' + esc(label) + '"' + extra + '>' + text + '</button>';

  function shell(root, { project, kind, tools = '', stage = '', bottom = '', actions = '' }) {
    root.innerHTML = '<div class="ws ws-' + kind + (bottom ? '' : ' no-bottom') + '"><header class="top">' +
      '<a class="brand-home" href="#/" aria-label="返回大厅">' + U.logo(true) + '</a>' +
      '<div class="crumb"><a href="#/">我的项目</a> / <b title="' + esc(project.name) + '">' + esc(project.name) + '</b></div>' +
      '<div class="pager">' + button('prev', '‹', '上一条') + '<span id="pager-label"></span>' + button('next', '›', '下一条') +
      '</div><div class="prog" id="workspace-progress"></div>' + (actions ||
        '<button class="ghost" data-action="mapping">字段</button><button class="ghost qc-link" data-action="qc">质检视图</button>' +
        '<button class="pill" data-action="export">导出 Excel</button>') + '</header>' +
      '<aside class="tools" aria-label="标注工具">' + (tools || button('select', '➤', '选择', 'on')) + '<hr>' +
      button('rules', '▤', '规则') + button('tags', '◇', '标签库') + '<hr>' + button('undo', '↶', '撤销') + button('redo', '↷', '重做') +
      '<span class="tool-spacer"></span>' + button('help', '?', '快捷键') + '</aside>' +
      '<section class="stage" aria-label="素材">' + stage + '</section>' +
      '<aside class="side" aria-label="标注属性"><div class="side-content" id="editor"></div>' +
      '<button class="save" data-action="save">保存并下一条 <kbd>Enter</kbd></button></aside>' +
      (bottom ? '<section class="tl" id="bottom">' + bottom + '</section>' : '') + '</div>';
  }

  function progressBar(root, label, done, total, index, count) {
    U.$('#pager-label', root).innerHTML = (label ? esc(label) + ' · ' : '') + '第 <b>' + (index + 1) + '</b> / ' + count + ' 条';
    const box = U.$('#workspace-progress', root);
    box.innerHTML = U.progressBar(done, total) + '<span>' + done + ' / ' + total + '</span>';
    box.setAttribute('aria-label', '已完成 ' + done + ' 条，共 ' + total + ' 条');
  }

  function rules(workbook, project, current) {
    const rows = C.auxiliaryRows(workbook, project.config.auxiliary.rules).slice(1);
    U.show('标注规则', (current ? '<div class="rule-current">' + esc(current) + '</div>' : '') +
      (rows.length ? '<ul class="plain-list">' + rows.map(({ cells }) => '<li>' + cells.map(({ value }, i) =>
        i <= 1 ? '<b>' + esc(value) + '</b>' : '<span>' + esc(value) + '</span>').join(' ') + '</li>').join('') + '</ul>' :
        current ? '' : '<div class="empty-note">暂无规则</div>'), { drawer:true });
  }

  // 标签库：勾选即切换，底部可新增标签（写入 project.customTags，导出时随标注单元格写回）。
  function tagLibrary({ tree, selected, editable, toggle, add }) {
    const list = (branch) => '<ul class="tag-tree">' + branch.map((node) => '<li><label title="' + esc(node.note || node.value) + '">' +
      (node.selectable ? '<input type="checkbox" data-tree-tag="' + esc(node.value) + '"' + (selected.includes(node.value) ? ' checked' : '') +
        (editable ? '' : ' disabled') + '>' : '<span aria-hidden="true">◇</span>') + '<span>' + esc(node.name) + '</span></label>' +
      (node.children.length ? list(node.children) : '') + '</li>').join('') + '</ul>';
    const dialog = U.show('标签库', (tree.roots.length ? list(tree.roots) : '<div class="empty-note">暂无标签</div>') +
      '<footer class="dialog-actions"><button class="pill" id="tag-add"' + (editable ? '' : ' disabled') + '>新增标签</button></footer>', { drawer:true });
    dialog.querySelectorAll('[data-tree-tag]').forEach((input) => input.addEventListener('change', () => toggle(input.dataset.treeTag)));
    dialog.querySelector('#tag-add').addEventListener('click', add);
  }
  function newTag({ tree, submit }) {
    const options = tree.flat.filter((node) => node.depth < 3).map((node) => '<option value="' + esc(JSON.stringify(node.path)) + '">' +
      esc(node.path.join(' / ')) + '</option>').join('');
    const form = U.show('新增标签', '<form id="new-tag-form"><label>上级标签<select name="parent"><option value="[]">一级标签</option>' + options +
      '</select></label><label>名称<input name="name" maxlength="80" required autofocus></label><div class="form-error" role="alert"></div>' +
      '<footer class="dialog-actions"><button type="button" class="plain" data-close>取消</button><button class="pill" type="submit">新增</button></footer></form>')
      .querySelector('form');
    form.addEventListener('submit', async (event) => {
      event.preventDefault();
      const button = form.querySelector('[type=submit]');
      button.disabled = true;
      try {
        const data = new FormData(form);
        await submit(C.newTag(tree, JSON.parse(data.get('parent')), data.get('name')));
        if (form.isConnected) U.close();
        U.toast('已新增标签');
      } catch (error) {
        form.querySelector('.form-error').textContent = error.message;
      } finally { button.disabled = false; }
    });
  }

  function download(bytes, name) {
    const url = URL.createObjectURL(new Blob([bytes], { type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }
  function exportDialog(workbook, project, { labels, describe, locate }) {
    const { remaining, total, done } = C.progress(workbook, project);
    const { changes, addedRows, addedTags, removedTags, newTags } = C.changeSummary(project);
    const entries = changes.map((patch) => '<tr><td>' + esc(C.sheetFor(workbook, patch).name) + ' · ' + esc(patch.address) + '</td><td>' +
      esc((patch.turn > 1 ? '第' + patch.turn + '轮 ' : '') + (labels[patch.role] || patch.role)) + '</td><td>' +
      esc(String(patch.original || '—').slice(0, 60)) + '</td><td>' + esc(patch.value === '' ? '—' : String(patch.value).slice(0, 80)) + '</td></tr>').join('');
    const unresolved = remaining.map((item) => '<li><span>' + esc(describe(item)) + '</span><button class="ghost" data-locate="' +
      esc(C.keyOf(item)) + '">定位</button></li>').join('');
    const dialog = U.show('导出 Excel', '<div class="export-stats"><div><b>' + changes.length + '</b><span>修改单元格</span></div>' +
      '<div><b>' + addedRows.length + '</b><span>新增行</span></div><div><b>+' + addedTags + ' / −' + removedTags + '</b><span>标签增删</span></div></div>' +
      (newTags ? '<p class="export-inline">本机新增标签 ' + newTags + ' 个</p>' : '') + '<h3>改动清单</h3>' +
      (entries ? '<div class="export-table"><table><thead><tr><th>位置</th><th>字段</th><th>原值</th><th>新值</th></tr></thead><tbody>' +
        entries + '</tbody></table></div>' : '<div class="empty-note">暂无改动</div>') +
      '<h3>未完成 · ' + remaining.length + '</h3>' + (unresolved ? '<ul class="locate-list">' + unresolved + '</ul>' :
        '<div class="empty-note">✓ 全部完成</div>') + '<footer class="dialog-actions"><span class="export-count">' + done + ' / ' + total +
      '</span><button class="pill" id="download-book">导出 Excel</button></footer>', { wide:true });
    dialog.querySelectorAll('[data-locate]').forEach((target) => target.addEventListener('click', () => {
      U.close();
      locate(remaining.find((item) => C.keyOf(item) === target.dataset.locate));
    }));
    dialog.querySelector('#download-book').addEventListener('click', () => {
      try {
        download(C.exportWorkbook(workbook, project.patches, project.addedRows), workbook.name.replace(/\.xlsx$/i, '') + '_标注.xlsx');
        U.close();
        U.toast('已导出 Excel');
      } catch (error) { U.toast(error.message, true); }
    });
  }

  // 撤销 / 重做：按条目分别保存草稿快照。
  function history(onChange) {
    const undo = new Map(), redo = new Map();
    return {
      push(key, snapshot) {
        const stack = undo.get(key) || [];
        stack.push(structuredClone(snapshot));
        if (stack.length > 50) stack.shift();
        undo.set(key, stack);
        redo.delete(key);
        onChange();
      },
      move(key, current, backwards) {
        const from = backwards ? undo : redo, to = backwards ? redo : undo;
        const stack = from.get(key);
        if (!stack?.length) return null;
        const other = to.get(key) || [];
        other.push(structuredClone(current));
        to.set(key, other);
        const value = stack.pop();
        onChange();
        return value;
      },
      can:(key, backwards) => !!(backwards ? undo : redo).get(key)?.length,
      clear(key) { if (key) { undo.delete(key); redo.delete(key); } else { undo.clear(); redo.clear(); } }
    };
  }

  function shortcutHelp(list) {
    U.show('快捷键', '<dl class="shortcut-list">' + list.map(([key, description]) =>
      '<div><dt><kbd>' + esc(key) + '</kbd></dt><dd>' + esc(description) + '</dd></div>').join('') + '</dl>');
  }
  const typing = (event) => event.target.matches?.('input,textarea,select,[contenteditable]');

  U.bench = { button, shell, progressBar, rules, tagLibrary, newTag, exportDialog, download, history, shortcutHelp, typing };
})();
