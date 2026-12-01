(() => {
  'use strict';
  const C = globalThis.MiaoCore, U = globalThis.MiaoUI, B = U.bench, Q = C.qc;
  const { esc } = U;
  const same = (a, b) => a && b && C.keyOf(a) === C.keyOf(b);
  const store = { get:(k) => { try { return localStorage.getItem(k) || ''; } catch { return ''; } }, set:(k, v) => { try { localStorage.setItem(k, v); } catch {} } };
  const today = () => { const d = new Date(); return Number('' + d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0')); };
  const verdictKeys = ['pass', 'fixed', 'reject'];

  // ---------------------------------------------------------------- 质检中心（深色，与大厅同一套外观）
  function drawQcCenter(root, projects, { importFile }) {
    const relevant = projects.filter((project) => project.qcOnly || (project.total && project.done === project.total) || project.qc?.keys);
    const judged = relevant.reduce((sum, p) => sum + Object.keys(p.qc?.verdicts || {}).length, 0);
    const passed = relevant.reduce((sum, p) => sum + Object.values(p.qc?.verdicts || {}).filter((v) => v.verdict !== 'reject').length, 0);
    const rejected = judged - passed;
    const pending = relevant.reduce((sum, p) => sum + (p.qc?.keys?.length || 0) - Object.keys(p.qc?.verdicts || {}).length, 0);
    const cards = relevant.map((project) => {
      const type = C.types[project.type], keys = project.qc?.keys?.length || 0, done = Object.keys(project.qc?.verdicts || {}).length;
      return '<a class="card project-card" href="#/qc/' + encodeURIComponent(project.id) + '"><div class="thumb ' + project.type + '"><span aria-hidden="true">' +
        type.icon + '</span><span class="badge">' + esc(type.label) + ' · ' + (keys ? (done === keys ? '已判定' : '抽检中') : '待抽样') + '</span></div>' +
        '<div class="card-body"><h3 title="' + esc(project.name) + '">' + esc(project.name) + '</h3>' + U.progressBar(done, keys) +
        '<div class="card-row"><span>' + (keys ? done + ' / ' + keys : project.total + ' 条') + '</span><span>' + (keys ? '继续 →' : '抽样 →') + '</span></div></div></a>';
    }).join('');
    root.innerHTML = '<header class="nav"><a href="#/" class="brand-home">' + U.logo() + '</a><div class="nav-links"><a href="#/">我的项目</a>' +
      '<a href="#/qc" aria-current="page">质检中心</a><button data-qc="password">改密码</button></div><span class="sp"></span><button class="ghost" data-qc="demo">体验质检</button>' +
      '<button class="pill" data-qc="import">导入标注结果</button><div class="avatar" title="大脸喵">喵</div></header>' +
      '<div class="hero"><h1>质检中心<br><span>' + pending + ' 条</span>等待判定</h1><div class="stats">' +
      '<div class="stat hl"><b>' + judged + '</b><span>已判定</span></div><div class="stat"><b>' +
      (judged ? Math.round(1000 * passed / judged) / 10 + '%' : '—') + '</b><span>合格率</span></div><div class="stat"><b>' + rejected +
      '</b><span>驳回</span></div></div></div><div class="grid">' + cards + '<button class="card new" data-qc="import"><span><b>＋</b>导入标注结果</span></button></div>';
    root.querySelectorAll('[data-qc]').forEach((control) => control.addEventListener('click', () => {
      if (control.dataset.qc === 'import') U.pickQcFile();
      else if (control.dataset.qc === 'password') drawQcGate(root, () => drawQcCenter(root, projects, { importFile }), true);
      else {
        const dialog = U.show('体验质检', '<div class="demo-pick">' + Object.keys(C.types).map((type) => '<button class="demo-card" data-demo="' + type +
          '"><span class="thumb ' + type + '">' + C.types[type].icon + '</span><b>' + esc(C.types[type].label) + '</b><span>已标完的示例</span></button>').join('') + '</div>');
        dialog.querySelectorAll('[data-demo]').forEach((card) => card.addEventListener('click', () => { U.close(); importFile(null, card.dataset.demo); }));
      }
    }));
  }

  // ---------------------------------------------------------------- 质检密码
  // 第一步输入密码；如果用的是初始密码（默认 111），第二步必须设置新密码才能进入。
  function drawQcGate(root, done, startWithChange = false) {
    const shell = (inner) => '<div class="qc-setup qc-gate"><a class="brand-home" href="#/" aria-label="返回大厅">' + U.logo(true) + '</a>' + inner + '</div>';
    const fail = (form, error, message, input) => {
      error.textContent = message;
      input.value = '';
      input.focus();
      form.classList.remove('shake'); void form.offsetWidth; form.classList.add('shake');
    };
    function askPassword() {
      root.innerHTML = shell('<form class="setup-card gate-card" id="qc-gate" autocomplete="off"><div class="gate-icon" aria-hidden="true">🔒</div><h1>质检入口</h1>' +
        '<label class="setup-field"><span>质检密码</span><input id="qc-password" type="password" required></label>' +
        '<div class="gate-error" id="gate-error" role="alert"></div>' +
        '<div class="setup-actions"><a class="plain" href="#/">返回</a><button class="pill" type="submit">进入质检 <kbd>Enter</kbd></button></div></form>');
      const form = root.querySelector('#qc-gate'), input = root.querySelector('#qc-password'), error = root.querySelector('#gate-error');
      input.focus();
      form.addEventListener('submit', (event) => {
        event.preventDefault();
        const result = C.qcLock.check(input.value);
        if (result === 'ok') done();
        else if (result === 'change') askNewPassword(true);
        else fail(form, error, '密码不对', input);
      });
    }
    function askNewPassword(first) {
      root.innerHTML = shell('<form class="setup-card gate-card" id="qc-change" autocomplete="off"><div class="gate-icon" aria-hidden="true">🔑</div>' +
        '<h1>' + (first ? '设置质检密码' : '修改质检密码') + '</h1>' +
        '<label class="setup-field"><span>新密码</span><input id="new-password" type="password" required minlength="4"></label>' +
        '<label class="setup-field"><span>再输一次</span><input id="new-password-2" type="password" required></label>' +
        '<div class="gate-error" id="gate-error" role="alert"></div>' +
        '<div class="setup-actions"><a class="plain" href="#/">返回</a><button class="pill" type="submit">保存并进入 <kbd>Enter</kbd></button></div></form>');
      const form = root.querySelector('#qc-change'), first1 = root.querySelector('#new-password'), second = root.querySelector('#new-password-2');
      const error = root.querySelector('#gate-error');
      first1.focus();
      form.addEventListener('submit', (event) => {
        event.preventDefault();
        if (first1.value !== second.value) { fail(form, error, '两次输入不一致', second); return; }
        try {
          C.qcLock.setPassword(first1.value);
          U.toast('质检密码已设置');
          done();
        } catch (err) { first1.value = ''; fail(form, error, err.message, second); first1.focus(); }
      });
    }
    if (startWithChange) askNewPassword(false); else askPassword();
  }

  // ---------------------------------------------------------------- 抽检设置
  function drawSetup(root, workbook, project, start, on) {
    const settings = { mode:'ratio', value:30, seed:today(), onlyDone:true, stratify:true, ...(project.qc?.batch || {}) };
    let name = store.get('miao-qc-name');
    root.innerHTML = '<div class="qc-setup"><a class="brand-home" href="#/qc" aria-label="返回质检中心">' + U.logo(true) + '</a>' +
      '<div class="setup-card"><h1>' + esc(project.name) + '</h1><div class="setup-grid">' +
      '<div class="setup-field"><span>方式</span><div class="seg-mode" id="mode">' + [['ratio', '比例'], ['count', '条数'], ['all', '全检']].map(([v, t]) =>
        '<button type="button" data-mode="' + v + '">' + t + '</button>').join('') + '</div></div>' +
      '<label class="setup-field" id="value-field"><span id="value-label">比例 %</span><input id="value" type="number" min="1" max="100"></label>' +
      '<label class="setup-field"><span>抽样编号</span><input id="seed" type="number" title="同一编号抽出同一批"></label>' +
      '<label class="setup-field"><span>质检员</span><input id="qc-name" maxlength="40" placeholder="姓名"></label>' +
      '<label class="toggle"><input type="checkbox" id="only-done"><span>只抽已标注</span></label>' +
      '<label class="toggle"><input type="checkbox" id="stratify"><span>按类型分层</span></label></div>' +
      '<div class="preview" id="preview"></div><div class="setup-actions"><a class="plain" href="#/qc">返回</a>' +
      '<button class="pill" id="start">开始质检 <kbd>Enter</kbd></button></div></div></div>';
    const get = (s) => U.$(s, root);
    get('#value').value = settings.value; get('#seed').value = settings.seed; get('#qc-name').value = name;
    get('#only-done').checked = settings.onlyDone; get('#stratify').checked = settings.stratify;
    function preview() {
      root.querySelectorAll('[data-mode]').forEach((b) => b.classList.toggle('on', b.dataset.mode === settings.mode));
      get('#value-field').hidden = settings.mode === 'all';
      get('#value-label').textContent = settings.mode === 'ratio' ? '比例 %' : '条数';
      let keys = [];
      try { keys = Q.sample(workbook, project, settings); } catch {}
      const groups = new Map();
      for (const key of keys) {
        const type = Q.typeOf(workbook, project, Q.taskOf(workbook, project, key));
        groups.set(type, (groups.get(type) || 0) + 1);
      }
      get('#preview').innerHTML = '<b>' + keys.length + '</b><span>条</span>' + [...groups].map(([type, count]) =>
        '<em>' + esc(type) + ' ' + count + '</em>').join('');
      get('#start').disabled = !keys.length;
    }
    on(root, 'click', (event) => {
      const mode = event.target.closest('[data-mode]');
      if (mode) { settings.mode = mode.dataset.mode; preview(); }
    });
    on(root, 'input', () => {
      settings.value = Number(get('#value').value); settings.seed = Number(get('#seed').value) || 1;
      settings.onlyDone = get('#only-done').checked; settings.stratify = get('#stratify').checked;
      name = get('#qc-name').value.trim();
      preview();
    });
    const go = () => {
      if (get('#start').disabled) return;
      if (!name) { get('#qc-name').focus(); U.toast('请填写质检员姓名', true); return; }
      store.set('miao-qc-name', name);
      start(settings, name);
    };
    get('#start').addEventListener('click', go);
    on(root, 'keydown', (event) => { if (event.key === 'Enter' && !U.overlay.open) { event.preventDefault(); go(); } });
    preview();
    get('#qc-name').focus();
  }

  // ---------------------------------------------------------------- 判定台
  function openQc(root, workbook, initial) {
    const controller = new AbortController();
    const on = (target, event, handler) => target.addEventListener(event, handler, { signal:controller.signal });
    let project = initial, selected = null, saving = false, form = null, blobs = [];
    const inspector = store.get('miao-qc-name') || '质检员';

    async function persist(next) {
      project = await C.storage.save(C.summarize(workbook, next));
      return project;
    }
    const setupControl = new AbortController();
    const onSetup = (target, event, handler) => target.addEventListener(event, handler, { signal:setupControl.signal });
    if (!project.qc?.keys?.length) {
      drawSetup(root, workbook, project, async (settings, name) => {
        try {
          const batch = Q.startBatch(workbook, project, settings);
          await persist({ ...batch, qc:{ ...batch.qc, by:name } });
          setupControl.abort();
          openBench();
        } catch (error) { U.toast(error.message, true); }
      }, onSetup);
    } else openBench();

    function openBench() {
      B.shell(root, { project, kind:'qc',
        actions:'<a class="ghost" href="#/p/' + encodeURIComponent(project.id) + '">标注台</a><button class="ghost" data-action="resample">重新抽样</button>' +
          '<button class="pill" data-action="report">质检报告</button>',
        stage:'<div class="qc-preview" id="preview"></div>', bottom:'<div class="sample-strip" id="strip"></div>' });
      root.querySelector('.ws').classList.add('ws-qc-mode');
      const get = (s) => U.$(s, root);
      const editor = get('#editor'), preview = get('#preview'), strip = get('#strip');
      const keys = () => project.qc.keys;
      const taskOf = (key) => Q.taskOf(workbook, project, key);
      const read = (task, role, turn) => C.readField(workbook, project, task, role, turn);
      const entry = () => project.qc.verdicts[C.keyOf(selected)];
      get('[data-action=save]').innerHTML = '提交判定并下一条 <kbd>Enter</kbd>';

      function resetForm() {
        const current = entry();
        form = { verdict:current?.verdict || '', issues:[...(current?.issues || [])], note:current?.note || '' };
      }
      function drawStrip() {
        strip.innerHTML = keys().map((key, i) => {
          const v = project.qc.verdicts[key]?.verdict || '';
          return '<button type="button" class="sample ' + v + (key === C.keyOf(selected) ? ' on' : '') + '" data-key="' + esc(key) + '" title="' +
            esc(read(taskOf(key), 'id') || '') + '"><i></i>' + (i + 1) + '</button>';
        }).join('');
        strip.querySelector('.sample.on')?.scrollIntoView({ block:'nearest', inline:'nearest' });
      }
      function drawProgress() {
        const done = Object.keys(project.qc.verdicts).length, index = keys().indexOf(C.keyOf(selected));
        B.progressBar(root, read(selected, 'id'), done, keys().length, index, keys().length);
        get('[data-action=prev]').disabled = index <= 0 || saving;
        get('[data-action=next]').disabled = index >= keys().length - 1 || saving;
      }

      // 素材预览（只读）
      async function mediaUrl(task) {
        const ref = C.mediaReference(workbook, project, task).trim();
        const saved = await C.storage.getMedia(project.id, ref).catch(() => null);
        if (saved) { const url = URL.createObjectURL(saved); blobs.push(url); return url; }
        if (/morning_study_20s\.mp4/i.test(ref) && project.demo) return 'samples/trial_20261126/media/morning_study_20s.mp4';
        return /^https?:/i.test(ref) ? ref : '';
      }
      async function imageUrl(ref) {
        if (/^(https?:|data:)/i.test(ref)) return ref;
        const saved = await C.storage.getMedia(project.id, C.basename(ref)).catch(() => null);
        if (saved) { const url = URL.createObjectURL(saved); blobs.push(url); return url; }
        return project.demo ? 'samples/t2i_trial_20261128/' + ref : '';
      }
      async function drawPreview() {
        const task = selected, key = C.keyOf(task);
        const type = Q.typeOf(workbook, project, task);
        let body = '';
        if (project.type === 'video') {
          const d = C.draftForVideo(workbook, project, task);
          const url = await mediaUrl(task);
          if (key !== C.keyOf(selected)) return;
          const range = d.start !== '' && d.end !== '' ? C.formatTime(C.secondsOf(d.start)) + ' – ' + C.formatTime(C.secondsOf(d.end)) : '整段';
          body = '<div class="qc-media">' + (url ? '<video src="' + esc(url) + '#t=' + (C.secondsOf(d.start) || 0) + '" controls preload="metadata"></video>' :
            '<div class="media-empty static"><span>待绑定视频</span><button class="ghost" data-action="attach">选择视频</button></div>') + '</div>' +
            '<div class="qc-meta"><span class="kind">' + esc(type) + '</span><span class="mono">' + esc(range) + '</span></div>';
        } else if (project.type === 'image') {
          const refs = C.imageList(workbook, project, task), group = C.groupImages(workbook, project, task);
          const urls = await Promise.all(refs.map(imageUrl));
          if (key !== C.keyOf(selected)) return;
          const boxes = C.parseRegions(read(task, 'regions'));
          body = '<div class="prompt-card"><span class="badge-prompt">提示词</span><p>' + esc(read(task, 'prompt')) + '</p></div><div class="qc-images n' +
            Math.min(refs.length, 3) + '">' + refs.map((ref, i) => '<figure class="shot"><div class="frame">' + (urls[i] ? '<img src="' + esc(urls[i]) + '" alt="">' :
              '<div class="img-missing">' + esc(C.basename(ref)) + '</div>') + (refs.length === 1 ? boxes.map((box, n) => '<div class="defect-box" style="left:' + box[0] +
              '%;top:' + box[1] + '%;width:' + box[2] + '%;height:' + box[3] + '%"><span>' + (n + 1) + '</span></div>').join('') : '') +
              '</div><figcaption><b>' + esc(C.letterOf(group, ref)) + '</b>' + esc(C.basename(ref)) + '</figcaption></figure>').join('') + '</div>' +
            '<div class="qc-meta"><span class="kind">' + esc(type) + '</span></div>';
        } else {
          body = '<div class="chat compact">' + C.turnsOf(workbook, project, task).map((turn) => {
            const verdict = C.verdictOf(read(task, 'verdict', turn)), rewrite = read(task, 'rewrite', turn);
            return '<article class="round"><div class="ask"><p>' + esc(read(task, 'prompt', turn)).replace(/\n/g, '<br>') + '</p></div>' +
              '<div class="answer ' + ({ pass:'pass', rewrite:'rewrite', discard:'discard' }[verdict] || '') + '"><div class="answer-head"><b>回答</b>' +
              (verdict ? '<span class="verdict-tag ' + verdict + '">' + esc(read(task, 'verdict', turn)) + '</span>' : '') + '</div><p class="answer-text">' +
              (verdict === 'rewrite' && rewrite ? C.diffText(read(task, 'response', turn), rewrite).map((part) => part.type === 'same' ? esc(part.text) :
                '<' + (part.type === 'add' ? 'ins' : 'del') + '>' + esc(part.text) + '</' + (part.type === 'add' ? 'ins' : 'del') + '>').join('').replace(/\n/g, '<br>') :
                esc(read(task, 'response', turn)).replace(/\n/g, '<br>')) + '</p></div></article>';
          }).join('') + '</div>';
        }
        preview.innerHTML = body;
      }

      // 判定与可改字段
      function fieldsFor(task) {
        const roles = Q.editableRoles[project.type];
        if (project.type !== 'text') return roles.filter((role) => C.columnFor(project, task, role) && (read(task, role) || !['best', 'regions'].includes(role)))
          .filter((role) => read(task, role) !== '' || relevant(task, role)).map((role) => ({ role, turn:1 }));
        return C.turnsOf(workbook, project, task).flatMap((turn) => roles.filter((role) => C.columnFor(project, task, role, turn) &&
          (read(task, role, turn) || ['verdict', 'tags', 'note'].includes(role))).map((role) => ({ role, turn })));
      }
      function relevant(task, role) {
        if (project.type === 'video') {
          const kind = C.draftForVideo(workbook, project, task).kind;
          return { description:['description'], qa:['question', 'answerability', 'answer'], event:['eventName', 'eventDescription', 'category'] }[kind]?.includes(role) || role === 'tags';
        }
        const kind = C.draftForImage(workbook, project, task).kind;
        return { consistency:['consistency', 'mismatch'], quality:['aesthetic', 'defect'], caption:['caption'], ranking:['ranking', 'reason'] }[kind]?.includes(role) || role === 'tags';
      }
      function drawEditor() {
        const edits = project.qc.edits?.[C.keyOf(selected)] || {};
        const labels = C.labels[project.type];
        const issues = Q.issueTypes[project.type];
        const fields = fieldsFor(selected).map(({ role, turn }) => {
          const id = role + (turn > 1 ? '#' + turn : ''), changed = edits[id];
          const value = read(selected, role, turn);
          const label = (fieldsFor(selected).some((f) => f.turn > 1) ? '第' + turn + '轮 ' : '') + (labels[role] || role);
          return '<div class="field' + (changed ? ' changed' : '') + '"><div class="field-label"><label for="qc-' + esc(id) + '">' + esc(label) + '</label>' +
            (changed ? '<button type="button" class="mini" data-revert="' + esc(id) + '" title="原值：' + esc(changed.before) + '">撤销</button>' : '') + '</div>' +
            '<textarea id="qc-' + esc(id) + '" data-role="' + role + '" data-turn="' + turn + '" rows="' + (value.length > 40 ? 3 : 1) + '"' +
            (C.canWrite(workbook, project, selected, role, turn) ? '' : ' disabled') + '>' + esc(value) + '</textarea></div>';
        }).join('');
        editor.innerHTML = '<h4>判定</h4><div class="verdicts">' + verdictKeys.map((v, i) => '<button type="button" class="verdict qc-' + v +
          (form.verdict === v ? ' on' : '') + '" data-verdict="' + v + '"><kbd>' + (i + 1) + '</kbd>' + Q.verdicts[v].icon + ' ' + Q.verdicts[v].label + '</button>').join('') +
          '</div><div class="field"><div class="field-label">问题类型</div><div class="chips">' + issues.map((issue) => '<button type="button" class="chip' +
          (form.issues.includes(issue) ? ' on' : '') + '" data-issue="' + esc(issue) + '">' + esc(issue) + '</button>').join('') + '</div></div>' +
          '<div class="field"><label for="qc-note">质检意见</label><textarea id="qc-note" rows="2" maxlength="2000">' + esc(form.note) + '</textarea></div>' +
          '<h4 class="sub">标注内容</h4>' + (fields || '<div class="empty-note">没有可改字段</div>');
      }
      function choose(task) {
        if (!task || saving) return;
        selected = task;
        resetForm();
        drawProgress();
        drawEditor();
        drawPreview();
        drawStrip();
      }
      function step(delta) { choose(taskOf(keys()[keys().indexOf(C.keyOf(selected)) + delta])); }
      async function editField(role, turn, value) {
        try {
          const next = Q.qcEdit(workbook, project, selected, role, value, turn);
          await persist(next);
          const changed = Object.keys(project.qc.edits?.[C.keyOf(selected)] || {}).length;
          if (form.verdict === 'pass' && changed) form.verdict = 'fixed';
          drawEditor(); drawPreview(); drawStrip(); drawProgress();
        } catch (error) { U.toast(error.message, true); }
      }
      async function submit() {
        if (saving) return;
        if (!form.verdict) { U.toast('请选择判定', true); return; }
        const result = Q.judge(project, selected, { ...form, note:get('#qc-note').value, by:project.qc.by || inspector });
        if (result.error) { U.toast(result.error, true); if (/意见/.test(result.error)) get('#qc-note').focus(); return; }
        saving = true;
        try {
          await persist(result.project);
          U.toast(Q.verdicts[result.verdict].label + ' · ' + (read(selected, 'id') || ''));
          const list = keys(), at = list.indexOf(C.keyOf(selected));
          const next = [...list.slice(at + 1), ...list.slice(0, at)].find((key) => !project.qc.verdicts[key]);
          saving = false;
          if (next) choose(taskOf(next));
          else { choose(selected); showReport(); }
        } catch (error) { U.toast(error.message, true); }
        finally { saving = false; drawProgress(); }
      }
      function showReport() {
        const r = Q.report(workbook, project);
        const bars = r.issues.length ? r.issues.map(([name, count]) => '<li><span>' + esc(name) + '</span><i style="--w:' +
          (100 * count / r.issues[0][1]) + '%"></i><b>' + count + '</b></li>').join('') : '';
        const dialog = U.show('质检报告', '<div class="export-stats qc-stats"><div><b>' + r.judged + ' / ' + r.total + '</b><span>已判定</span></div>' +
          '<div><b>' + (r.passRate === null ? '—' : r.passRate + '%') + '</b><span>合格率</span></div><div><b>' + (r.fixRate === null ? '—' : r.fixRate + '%') +
          '</b><span>修改率</span></div><div class="bad"><b>' + r.reject + '</b><span>驳回</span></div></div>' +
          '<div class="export-table"><table><thead><tr><th>任务类型</th><th>抽检</th><th>通过</th><th>修改后通过</th><th>驳回</th></tr></thead><tbody>' +
          r.byType.map((row) => '<tr><td>' + esc(row.type) + '</td><td>' + row.total + '</td><td>' + row.pass + '</td><td>' + row.fixed + '</td><td>' + row.reject +
          '</td></tr>').join('') + '</tbody></table></div>' + (bars ? '<h3>问题分布</h3><ul class="issue-bars">' + bars + '</ul>' : '') +
          '<footer class="dialog-actions"><label class="toggle light"><input type="checkbox" id="mark-reject"' +
          (C.columnFor(project, selected, 'status') ? '' : ' disabled') + '><span>驳回条目标为“质检驳回”</span></label>' +
          (r.pending ? '<span class="export-count">还有 ' + r.pending + ' 条未判定</span>' : '') +
          '<button class="pill" id="download-qc">导出质检结果</button></footer>', { wide:true });
        dialog.querySelector('#download-qc').addEventListener('click', () => {
          try {
            B.download(Q.exportQc(workbook, project, { markReject:dialog.querySelector('#mark-reject').checked }),
              workbook.name.replace(/\.xlsx$/i, '') + '_质检结果.xlsx');
            U.close();
            U.toast('已导出质检结果');
          } catch (error) { U.toast(error.message, true); }
        });
      }

      on(editor, 'change', (event) => {
        const target = event.target.closest('textarea[data-role]');
        if (target) editField(target.dataset.role, Number(target.dataset.turn), target.value);
      });
      on(editor, 'input', (event) => { if (event.target.id === 'qc-note') form.note = event.target.value; });
      on(root, 'click', async (event) => {
        const target = event.target.closest('button');
        if (!target || saving) return;
        if (target.dataset.verdict) { form.verdict = target.dataset.verdict; drawEditor(); if (form.verdict === 'reject') get('#qc-note')?.focus(); return; }
        if (target.dataset.issue) {
          form.issues = form.issues.includes(target.dataset.issue) ? form.issues.filter((i) => i !== target.dataset.issue) : [...form.issues, target.dataset.issue];
          form.note = get('#qc-note').value;
          drawEditor();
          return;
        }
        if (target.dataset.key) { choose(taskOf(target.dataset.key)); return; }
        if (target.dataset.revert) {
          const edit = project.qc.edits[C.keyOf(selected)][target.dataset.revert];
          editField(edit.role, edit.turn, edit.before);
          return;
        }
        switch (target.dataset.action) {
          case 'prev': step(-1); break;
          case 'next': step(1); break;
          case 'save': submit(); break;
          case 'report': showReport(); break;
          case 'rules': B.rules(workbook, project, read(selected, 'rule')); break;
          case 'tags': U.toast('质检时直接在右侧修改标签文字'); break;
          case 'help': B.shortcutHelp([['1 / 2 / 3', '通过 / 修改后通过 / 驳回'], ['Enter', '提交判定并下一条'], ['← / →', '上一条 / 下一条'], ['?', '快捷键']]); break;
          case 'resample': {
            const dialog = U.show('重新抽样', '<p>已有的判定会清空，质检中修改的内容保留。</p><footer class="dialog-actions"><button class="plain" data-close>取消</button>' +
              '<button class="pill" id="confirm-resample">重新抽样</button></footer>');
            dialog.querySelector('#confirm-resample').addEventListener('click', async () => {
              U.close();
              await persist({ ...project, qc:{ ...project.qc, keys:[], verdicts:{} } });
              openQc(root, workbook, project);
            });
            break;
          }
          case 'attach': {
            const input = document.createElement('input');
            input.type = 'file'; input.accept = 'video/*';
            input.addEventListener('change', async () => {
              if (!input.files[0]) return;
              await C.storage.putMedia(project.id, C.mediaReference(workbook, project, selected).trim(), input.files[0]);
              drawPreview();
            });
            input.click();
            break;
          }
        }
      });
      on(document, 'keydown', (event) => {
        if (U.overlay.open || event.isComposing || event.altKey || event.metaKey || saving) return;
        const typing = B.typing(event);
        if (event.key === 'Enter' && ((typing && event.ctrlKey) || (!typing && !event.target.matches?.('button:not([data-action=select]),a')))) {
          event.preventDefault(); submit(); return;
        }
        if (typing || event.ctrlKey) return;
        const value = event.key.toLowerCase();
        if (/^[1-3]$/.test(value)) { event.preventDefault(); form.verdict = verdictKeys[Number(value) - 1]; drawEditor(); if (form.verdict === 'reject') get('#qc-note')?.focus(); }
        else if (value === 'arrowleft' || value === 'arrowright') { event.preventDefault(); step(value === 'arrowleft' ? -1 : 1); }
        else if (value === '?' || (event.code === 'Slash' && event.shiftKey)) { event.preventDefault(); get('[data-action=help]').click(); }
      });
      const first = keys().find((key) => !project.qc.verdicts[key]) || keys()[0];
      choose(taskOf(first));
    }
    return { update() {}, destroy() { controller.abort(); setupControl.abort(); blobs.forEach((url) => URL.revokeObjectURL(url)); } };
  }
  Object.assign(U, { openQc, drawQcCenter, drawQcGate });
})();
