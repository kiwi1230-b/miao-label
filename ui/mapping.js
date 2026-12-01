(() => {
  'use strict';
  const C = globalThis.MiaoCore, U = globalThis.MiaoUI;
  const { esc } = U;
  const option = (value, label, selected) => '<option value="' + esc(value) + '"' +
    (value === selected ? ' selected' : '') + '>' + esc(label) + '</option>';

  function openMapping(workbook, original, { edit = false, path, confirm }) {
    let config = structuredClone(original);
    let mapping = config.mappings.find((item) => item.path === path) || config.mappings[0];
    let showAll = false;
    let saving = false;
    function replaceMapping(sheetPath, header) {
      const sheet = workbook.sheets.find((item) => item.path === sheetPath);
      if (!sheet || !Number.isInteger(header) || header < 1 || header > 1048576) return;
      const previous = config.mappings.indexOf(mapping);
      const existing = config.mappings.findIndex((item) => item.path === sheetPath && item !== mapping);
      if (existing >= 0) {
        mapping = config.mappings[existing];
        if (header !== mapping.header) replaceMapping(sheetPath, header);
        return;
      }
      mapping = C.mapColumns(sheet, header, config.type);
      config.mappings[previous] = mapping;
    }
    function render() {
      const sheet = workbook.sheets.find((item) => item.path === mapping.path);
      const missing = C.missingFields(workbook, config, mapping);
      const columns = C.headerColumns(sheet, mapping.header);
      const usedBy = Object.entries(mapping.fields).map(([role, column]) => ({ role, column, turn:0 }));
      for (const [turn, fields] of Object.entries(mapping.turnFields)) {
        usedBy.push(...Object.entries(fields).map(([role, column]) => ({ role, column, turn:Number(turn) })));
      }
      const fields = showAll ? Object.entries(C.labels[config.type]).flatMap(([role, label]) => {
        if (config.type !== 'text' || !C.turnRoles.includes(role)) return [{ role, label, turn:0 }];
        return [...new Set([1, ...Object.keys(mapping.turnFields).map(Number)])].map((turn) => ({ role, label, turn }));
      }) : missing;
      const mappingRows = fields.map(({ role, label, turn }) => {
        const value = (turn ? mapping.turnFields[turn]?.[role] : mapping.fields[role]) || '';
        return '<label class="mapping-field"><span>' + (turn > 1 ? '第 ' + turn + ' 轮 · ' : '') + esc(label) +
          '</span><select data-role="' + role + '" data-turn="' + turn + '">' + option('', '选择列', value) +
          columns.map(({ column, label }) => {
            const busy = usedBy.some((used) => used.column === column && (used.role !== role || used.turn !== turn));
            return option(column, column + ' · ' + label, value).replace('<option ', busy ? '<option disabled ' : '<option ');
          }).join('') + '</select></label>';
      }).join('');
      const canChooseType = !edit;
      const markup = '<form id="mapping-form"><div class="mapping-settings">' +
        (canChooseType ? '<label>项目类型<select name="type">' + Object.entries(C.types).map(([id, type]) =>
          option(id, type.label, config.type)).join('') + '</select></label>' : '') +
        '<label>工作表<select name="sheet">' + workbook.sheets.map((item) => option(item.path, item.name, mapping.path)).join('') +
        '</select></label><label>表头行<input type="number" name="header" min="1" max="1048576" value="' + mapping.header +
        '"></label></div>' + (mappingRows || '<div class="mapping-ready">✓ 字段已对应</div>') +
        (edit ? '<button type="button" class="plain" data-all>' + (showAll ? '查看缺项' : '调整字段') + '</button>' : '') +
        '<div class="form-error" role="alert"></div><footer class="dialog-actions"><button type="button" class="plain" data-close>取消</button>' +
        '<button class="pill" type="submit">确认</button></footer></form>';
      const dialog = U.show('字段对应', markup, { drawer:true });
      const form = dialog.querySelector('#mapping-form');
      form.addEventListener('change', (event) => {
        if (saving) return;
        const target = event.target;
        if (target.name === 'type') {
          config = C.detectWorkbook(workbook, target.value);
          mapping = config.mappings[0];
        } else if (target.name === 'sheet') {
          const picked = config.mappings.find((item) => item.path === target.value);
          if (picked) mapping = picked;
          else {
            const candidate = C.detectWorkbook({ ...workbook, sheets:[workbook.sheets.find((item) => item.path === target.value)] }, config.type);
            replaceMapping(target.value, candidate.mappings[0].header);
          }
        } else if (target.name === 'header') {
          replaceMapping(mapping.path, Number(target.value));
        } else if (target.dataset.role) {
          const turn = Number(target.dataset.turn);
          const fields = turn ? (mapping.turnFields[turn] ||= {}) : mapping.fields;
          if (target.value) fields[target.dataset.role] = target.value;
          else delete fields[target.dataset.role];
          if (turn && !Object.keys(fields).length) delete mapping.turnFields[turn];
        }
        const field = target.dataset.role;
        render();
        if (field) U.overlay.querySelector('[data-role="' + field + '"][data-turn="' + target.dataset.turn + '"]')?.focus();
        else if (target.name) U.overlay.querySelector('[name="' + target.name + '"]')?.focus();
      });
      form.querySelector('[data-all]')?.addEventListener('click', () => { showAll = !showAll; render(); U.overlay.querySelector('[data-all]')?.focus(); });
      form.addEventListener('submit', async (event) => {
        event.preventDefault();
        if (saving) return;
        const errorBox = form.querySelector('.form-error');
        const unmapped = config.mappings.find((item) => C.missingFields(workbook, config, item).length);
        if (unmapped) {
          mapping = unmapped;
          showAll = false;
          render();
          const focus = U.overlay.querySelector('[data-role]');
          U.overlay.querySelector('.form-error').textContent = '请选择缺少的字段';
          focus?.focus();
          return;
        }
        if (!config.mappings.some((item) => C.sourceRows(workbook, item).length)) {
          errorBox.textContent = '表头下没有可标注条目';
          return;
        }
        const submit = form.querySelector('[type=submit]');
        submit.disabled = true;
        saving = true;
        try {
          await confirm(structuredClone(config));
          if (form.isConnected) U.close();
        } catch (error) {
          errorBox.textContent = error.message;
        } finally {
          submit.disabled = false;
          saving = false;
        }
      });
    }
    render();
  }
  U.openMapping = openMapping;
})();
