(() => {
  'use strict';
  const C = globalThis.MiaoCore, U = globalThis.MiaoUI;
  const { esc } = U;
  const root = U.$('#app'), fileInput = U.$('#workbook-file');
  const demos = {
    video:{ id:'video-demo-v3', file:'01_试标任务_请导入.xlsx', name:'晨光书桌 · 描述与问答', data:() => globalThis.MiaoVideoDemo },
    image:{ id:'image-demo-v4', file:'01_文生图试标任务_请导入.xlsx', name:'漫画、写实与建筑 · 文生图', data:() => globalThis.MiaoImageDemo },
    text:{ id:'text-demo-v2', file:'01_文本标注任务_请导入.xlsx', name:'对话审核 · 单轮与多轮（新版）', data:() => globalThis.MiaoTextDemo }
  };
  let filter = 'all', routeToken = 0, workspace = null, importing = false, importRequest = 0;

  function go(path) {
    if (location.hash === path) route();
    else location.hash = path;
  }
  const routeProject = (id) => '#/p/' + encodeURIComponent(id);
  const titleOf = (name) => name.replace(/\.xlsx$/i, '').replace(/^\d+[_ -]+/, '').replace(/[_ -]+请导入$/, '').replaceAll('_', ' ') || '标注项目';
  const idOf = () => globalThis.crypto?.randomUUID?.() || 'project-' + Date.now().toString(36) + '-' +
    Array.from(crypto.getRandomValues(new Uint32Array(2)), (part) => part.toString(36)).join('');
  const chooseFile = () => fileInput.click();
  const waitingForQc = (project) => project.total > 0 && project.total === project.done;

  function lobbyStats(projects) {
    const date = new Date().toDateString();
    const records = projects.flatMap((project) => Object.values(project.progress)).filter((item) => new Date(item.at).toDateString() === date);
    const seconds = records.reduce((sum, item) => sum + item.seconds, 0);
    return {
      left:projects.reduce((sum, item) => sum + item.total - item.done, 0),
      done:records.length,
      qcRate:(() => { const all = projects.flatMap((p) => Object.values(p.qc?.verdicts || {})); return all.length ? Math.round(1000 * all.filter((v) => v.verdict !== 'reject').length / all.length) / 10 + '%' : '—'; })(),
      rate:seconds >= 60 ? Math.round(records.length * 3600 / seconds) + ' 条/时' : '—'
    };
  }
  function drawLobby(projects) {
    const stats = lobbyStats(projects);
    const hour = new Date().getHours();
    const greeting = hour < 11 ? '早上好' : hour < 14 ? '中午好' : hour < 19 ? '下午好' : '晚上好';
    const tabs = [['all', '全部 ' + projects.length], ['video', '视频'], ['image', '文生图'], ['text', '文本对话'], ['qc', '待质检']];
    const listing = projects.filter((project) => filter === 'all' || (filter === 'qc' ? waitingForQc(project) : project.type === filter));
    const cards = listing.map((project) => {
      const type = C.types[project.type], qc = waitingForQc(project);
      const href = project.qcOnly || qc ? '#/qc/' + encodeURIComponent(project.id) : routeProject(project.id);
      const state = project.qcOnly ? '质检中' : qc ? '待质检' : '进行中';
      const qcDone = project.qc?.verdicts ? Object.keys(project.qc.verdicts).length : 0, qcTotal = project.qc?.keys?.length || 0;
      return '<div class="card-wrap"><a class="card project-card" href="' + href + '"><div class="thumb ' + project.type +
        '"><span aria-hidden="true">' + type.icon + '</span><span class="badge">' + esc(type.label) +
        ' · ' + state + '</span></div><div class="card-body"><h3 title="' +
        esc(project.name) + '">' + esc(project.name) + '</h3>' +
        (project.qcOnly ? U.progressBar(qcDone, qcTotal) + '<div class="card-row"><span>抽检 ' + qcDone + ' / ' + qcTotal +
          '</span><span>质检 →</span></div>' : U.progressBar(project.done, project.total) +
          '<div class="card-row"><span>' + project.done + ' / ' + project.total + '</span><span>' + (qc ? '质检 →' : '继续 →') + '</span></div>') +
        '</div></a><div class="card-more"><button type="button" class="more-btn" data-more="' + esc(project.id) +
        '" aria-label="更多" aria-haspopup="menu">⋯</button><div class="more-menu" role="menu" hidden><button type="button" role="menuitem" class="danger" data-delete="' +
        esc(project.id) + '" data-name="' + esc(project.name) + '">删除</button></div></div></div>';
    }).join('');
    root.innerHTML = '<header class="nav"><a href="#/home" class="brand-home">' + U.logo() +
      '</a><div class="nav-links"><a href="#/" aria-current="page">我的项目</a><a href="#/qc">质检中心</a>' +
      '<button data-lobby="library">标签库</button><button data-lobby="help">使用文档</button></div><span class="sp"></span>' +
      '<button class="ghost" data-lobby="demo">体验示例</button><button class="pill" data-lobby="import">导入 Excel</button>' +
      '<div class="avatar" title="大脸喵">喵</div></header>' +
      '<div class="hero"><h1>' + greeting + '，大脸喵<br>今天还有 <span>' + stats.left +
      ' 条</span>等你标注</h1><div class="stats"><div class="stat hl"><b>' + stats.done +
      '</b><span>今日已完成</span></div><div class="stat"><b>' + esc(stats.rate) +
      '</b><span>平均速度</span></div><div class="stat"><b>' + stats.qcRate + '</b><span>质检合格率</span></div></div></div>' +
      '<nav class="tabs" aria-label="项目分类">' + tabs.map(([value, name]) =>
        '<button type="button" class="' + (filter === value ? 'on' : '') + '" data-filter="' + value + '" aria-pressed="' +
        (filter === value) + '">' + name + '</button>').join('') + '</nav><div class="grid">' + cards +
      (filter !== 'qc' ? '<button class="card new" data-lobby="import"><span><b>＋</b>拖入 Excel</span></button>' : '') +
      (!cards && filter === 'qc' ? '<div class="empty-note">暂无待质检项目</div>' : '') + '</div>';
    const closeMenus = () => root.querySelectorAll('.more-menu').forEach((menu) => { menu.hidden = true; });
    root.querySelectorAll('[data-more]').forEach((button) => button.addEventListener('click', (event) => {
      event.stopPropagation();
      const menu = button.nextElementSibling, open = menu.hidden;
      closeMenus();
      menu.hidden = !open;
    }));
    root.addEventListener('click', closeMenus, { once:true });
    root.querySelectorAll('[data-delete]').forEach((button) => button.addEventListener('click', (event) => {
      event.stopPropagation();
      closeMenus();
      const id = button.dataset.delete;
      U.show('删除项目', '<p>确定删除「' + esc(button.dataset.name) + '」？标注进度和导入的表格会一起从本机清除，无法恢复。需要的话请先导出 Excel。</p>' +
        '<footer class="dialog-actions"><button type="button" class="ghost" data-cancel>取消</button><button type="button" class="pill danger-fill" id="confirm-delete">删除</button></footer>');
      document.querySelector('[data-cancel]')?.addEventListener('click', () => U.close());
      document.getElementById('confirm-delete')?.addEventListener('click', async () => {
        try {
          await C.storage.remove(id);
          U.close();
          U.toast('已删除');
          drawLobby((await C.storage.list()).sort((a, b) => b.updatedAt - a.updatedAt));
        } catch (error) { U.toast(error.message, true); }
      });
    }));
    root.querySelectorAll('[data-filter]').forEach((tab) => tab.addEventListener('click', () => {
      filter = tab.dataset.filter;
      drawLobby(projects);
      root.querySelector('[data-filter="' + filter + '"]')?.focus();
    }));
    root.querySelectorAll('[data-lobby]').forEach((control) => control.addEventListener('click', () => {
      switch (control.dataset.lobby) {
        case 'import': chooseFile(); break;
        case 'demo': chooseDemo(); break;
        case 'help': U.help(); break;
        case 'library': showLibrary(projects); break;
      }
    }));
  }

  function drawHome() {
    document.body.classList.remove('work-mode');
    const tile = (type, line) => '<button class="home-tile ' + type + '" data-home-demo="' + type + '"><i aria-hidden="true">' +
      C.types[type].icon + '</i><b>' + esc(C.types[type].label) + '</b><span>' + line + '</span></button>';
    root.innerHTML = '<section class="home"><header class="home-nav"><a href="#/home" class="brand-home">' + U.logo() +
      '</a><span class="sp"></span><a href="#/qc">质检中心</a><a class="pill" href="#/">进入平台</a></header>' +
      '<div class="home-main"><h1>标得快，<span>交得准</span></h1><p class="home-sub">视频、文生图、文本对话，一张 Excel 进，一张 Excel 出。</p>' +
      '<div class="home-cta"><a class="pill big" href="#/">进入平台</a><button class="ghost big" data-home="import">导入 Excel</button></div>' +
      '<div class="home-tiles">' + tile('video', '打点 · 描述 · 问答') + tile('image', '评分 · 排序 · 框选') + tile('text', '审核 · 改写 · 多轮') + '</div></div></section>';
    root.querySelector('[data-home="import"]').addEventListener('click', () => { go('#/'); setTimeout(chooseFile, 50); });
    root.querySelectorAll('[data-home-demo]').forEach((tile) => tile.addEventListener('click', () => importDemo(tile.dataset.homeDemo)));
  }

  async function showLibrary(projects) {
    const token = routeToken;
    U.show('标签库', '<div class="empty-note">正在读取…</div>', { drawer:true });
    try {
      const entries = await Promise.all(projects.map(async (project) => {
        const { bytes } = await C.storage.load(project.id);
        const workbook = C.readWorkbook(await bytes.arrayBuffer());
        const tags = [...new Set(project.config.mappings.flatMap((mapping) => {
          const turns = project.type === 'text' ? Object.keys(mapping.turnFields).map(Number) : [1];
          return turns.flatMap((turn) => C.tagTree(workbook, project.config, project, mapping, mapping.header + 1, turn).flat
            .filter((node) => node.selectable).map((node) => node.value));
        }))];
        return tags.length ? '<details class="library-entry"><summary>' + esc(project.name) +
          '</summary><div class="chips">' + tags.map((tag) => '<span class="chip">' + esc(tag) + '</span>').join('') + '</div></details>' : '';
      }));
      if (token !== routeToken || !U.overlay.open || U.$('#overlay-title').textContent !== '标签库') return;
      U.show('标签库', entries.join('') || '<div class="empty-note">暂无标签</div>', { drawer:true });
    } catch (error) {
      if (token === routeToken) U.toast(error.message, true);
    }
  }

  function placeholder(title, detail = '') {
    root.innerHTML = '<header class="nav"><a class="brand-home" href="#/" aria-label="返回大厅">' + U.logo() +
      '</a><a href="#/">返回大厅</a></header><section class="placeholder"><h1>' + esc(title) + '</h1>' +
      (detail ? '<p>' + esc(detail) + '</p>' : '') + '</section>';
  }
  // 一次性清理旧版示例遗留的数据（兔子预告片、狐狸与咖啡、旧版文生图示例），换了新示例素材后不再需要。
  async function cleanOldDemos() {
    const FLAG = 'miao-old-demos-cleaned-1';
    try { if (localStorage.getItem(FLAG)) return; } catch {}
    try {
      for (const project of await C.storage.list()) {
        if (/兔子预告片|狐狸与咖啡/.test(project.name || '') || /^image-demo-v[123]/.test(project.id) || /^(video|image|text)-trial-/.test(project.id)) await C.storage.remove(project.id);
      }
      try { localStorage.setItem(FLAG, '1'); } catch {}
    } catch {}
  }
  async function route() {
    const token = ++routeToken;
    importRequest++;
    workspace?.destroy();
    workspace = null;
    U.close();
    root.classList.remove('dragging');
    const hash = location.hash || '#/home';
    const match = /^#\/(p|qc)\/([^/]+)$/.exec(hash);
    if (!match && hash !== '#/' && hash !== '#/qc' && hash !== '#/home') { go('#/home'); return; }
    root.innerHTML = '<div class="loading" role="status">正在读取…</div>';
    document.body.classList.remove('work-mode');
    // 质检中心和所有质检页面都要先输入密码（同一浏览器窗口内只需一次）
    if ((hash === '#/qc' || match?.[1] === 'qc') && !C.qcLock.unlocked()) {
      U.drawQcGate(root, () => { if (token === routeToken) route(); });
      return;
    }
    try {
      if (hash === '#/home') { drawHome(); return; }
      if (hash === '#/') {
        await cleanOldDemos();
        const projects = await C.storage.list();
        if (token === routeToken) drawLobby(projects.sort((a, b) => b.updatedAt - a.updatedAt));
        return;
      }
      if (!match) {
        const projects = await C.storage.list();
        if (token === routeToken) U.drawQcCenter(root, projects.sort((a, b) => b.updatedAt - a.updatedAt), { importFile:importForQc });
        return;
      }
      const [, kind, rawId] = match, id = decodeURIComponent(rawId);
      const { project, bytes } = await C.storage.load(id);
      if (token !== routeToken) return;
      if (!project || !bytes) { placeholder('项目不存在'); return; }
      const buffer = await bytes.arrayBuffer();
      if (token !== routeToken) return;
      const workbook = C.readWorkbook(buffer, project.fileName);
      if (kind === 'qc') {
        document.body.classList.add('work-mode');
        workspace = U.openQc(root, workbook, project, { mapping:() => {} });
        return;
      }
      if (!C.taskList(workbook, project).length) { placeholder('暂无标注条目'); return; }
      document.body.classList.add('work-mode');
      const open = { video:U.openVideo, image:U.openImage, text:U.openText }[project.type];
      workspace = open(root, workbook, project, {
        qc:() => go('#/qc/' + encodeURIComponent(project.id)),
        mapping:(current, path) => U.openMapping(workbook, current.config, {
          edit:true, path, confirm:async (config) => {
            const updated = await C.storage.save(C.summarize(workbook, { ...current, config }));
            if (token === routeToken) workspace?.update(updated);
          }
        })
      });
    } catch (error) {
      if (token !== routeToken) return;
      if (hash === '#/') drawLobby([]);
      else placeholder('项目无法读取');
      U.toast(error.message, true);
    }
  }

  // demo 为示例类型（video / image / text）；forQc 表示导入别人标好的结果直接进入质检。
  async function startImport(bytes, fileName, demo, request, forQc = false) {
    if (request !== importRequest) return;
    if (!/\.xlsx$/i.test(fileName)) throw new Error('请选择 .xlsx 文件');
    const workbook = C.readWorkbook(bytes, fileName);
    const config = C.detectWorkbook(workbook);
    async function commit(mapped) {
      if (request !== importRequest) return;
      const id = demo ? demos[demo].id + (forQc ? '-qc' : '') : idOf();
      const p = C.newProject(id, (demo ? demos[demo].name : titleOf(fileName)) + (forQc ? ' · 质检' : ''), mapped, !!demo);
      const project = C.summarize(workbook, { ...p, fileName, qcOnly:forQc });
      if (!project.total) throw new Error('表头下没有可标注条目');
      await C.storage.create(project, workbook.bytes);
      if (request === importRequest) go((forQc ? '#/qc/' + encodeURIComponent(id) : routeProject(id)));
    }
    const missing = config.mappings.find((item) => C.missingFields(workbook, config, item).length);
    if (!config.confident || missing || !config.mappings.some((item) => C.sourceRows(workbook, item).length)) {
      U.openMapping(workbook, config, { path:missing?.path, confirm:commit });
    } else await commit(config);
  }

  async function importFile(file) {
    if (!file || importing) return;
    const request = ++importRequest;
    importing = true;
    try { await startImport(await file.arrayBuffer(), file.name, false, request); }
    catch (error) { if (request === importRequest) U.toast(error.message, true); }
    finally { importing = false; }
  }
  async function importDemo(type, forQc = false) {
    if (importing) return;
    const request = ++importRequest;
    importing = true;
    try {
      const demo = demos[type], id = demo.id + (forQc ? '-qc' : '');
      const saved = await C.storage.load(id);
      if (request !== importRequest) return;
      if (saved.project) { go((forQc ? '#/qc/' : '#/p/') + encodeURIComponent(id)); return; }
      const bytes = Uint8Array.from(atob(forQc ? globalThis.MiaoQcDemos[type] : demo.data()), (char) => char.charCodeAt(0));
      await startImport(bytes, demo.file, type, request, forQc);
    } catch (error) {
      if (request === importRequest) U.toast(error.message, true);
    } finally { importing = false; }
  }
  function chooseDemo() {
    const dialog = U.show('体验示例', '<div class="demo-pick">' + Object.entries(demos).map(([type, demo]) =>
      '<button class="demo-card" data-demo="' + type + '"><span class="thumb ' + type + '">' + C.types[type].icon + '</span><b>' +
      esc(C.types[type].label) + '</b><span>' + esc(demo.name) + '</span></button>').join('') + '</div>');
    dialog.querySelectorAll('[data-demo]').forEach((card) => card.addEventListener('click', () => { U.close(); importDemo(card.dataset.demo); }));
  }
  let qcPicking = false;
  async function importForQc(file, demoType) {
    if (demoType) { importDemo(demoType, true); return; }
    if (!file || importing) return;
    const request = ++importRequest;
    importing = true;
    try { await startImport(await file.arrayBuffer(), file.name, null, request, true); }
    catch (error) { if (request === importRequest) U.toast(error.message, true); }
    finally { importing = false; }
  }
  fileInput.addEventListener('change', () => {
    const file = fileInput.files[0];
    fileInput.value = '';
    if (qcPicking) { qcPicking = false; importForQc(file); }
    else importFile(file);
  });
  U.pickQcFile = () => { qcPicking = true; fileInput.click(); };
  const inLobby = () => !location.hash || location.hash === '#/';
  window.addEventListener('dragover', (event) => {
    if (!event.dataTransfer.types.includes('Files')) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = inLobby() && !U.overlay.open ? 'copy' : 'none';
    if (inLobby() && !U.overlay.open) root.classList.add('dragging');
  });
  window.addEventListener('dragleave', (event) => {
    if (!event.relatedTarget) root.classList.remove('dragging');
  });
  window.addEventListener('drop', (event) => {
    if (!event.dataTransfer.types.includes('Files')) return;
    event.preventDefault();
    root.classList.remove('dragging');
    if (inLobby() && !U.overlay.open) importFile(event.dataTransfer.files[0]);
  });
  window.addEventListener('miao-temporary-storage', () => {
    if (document.getElementById('temp-banner')) return;
    const banner = document.createElement('div');
    banner.id = 'temp-banner';
    banner.setAttribute('role', 'status');
    banner.innerHTML = '<b>临时模式</b><span>关闭网页后进度不保留，请及时导出 Excel</span>' +
      '<span class="hint" title="双击 app 文件夹里的“启动大脸喵.cmd”，或放到网站上打开，即可保存进度">如何保存进度？</span>' +
      '<button type="button" aria-label="关闭提示">×</button>';
    banner.querySelector('button').addEventListener('click', () => banner.remove());
    document.body.append(banner);
  });
  window.addEventListener('hashchange', route);
  route();
})();
