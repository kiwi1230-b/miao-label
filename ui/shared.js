(() => {
  'use strict';
  const U = globalThis.MiaoUI ||= {};
  const $ = (selector, root = document) => root.querySelector(selector);
  const esc = (text) => String(text ?? '').replace(/[&<>"']/g, (char) =>
    ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' })[char]);
  const progressBar = (done, total) => '<div class="bar" aria-hidden="true"><i style="width:' +
    (total ? Math.min(100, 100 * done / total) : 0) + '%"></i></div>';
  const overlay = $('#overlay');
  let toastTimer;
  function toast(message, error = false) {
    const box = $('#notifications');
    box.replaceChildren();
    const card = document.createElement('div');
    card.className = 'toast' + (error ? ' error' : '');
    const dot = document.createElement('span');
    dot.textContent = '●';
    dot.setAttribute('aria-hidden', 'true');
    const label = document.createElement('b');
    label.textContent = message;
    card.append(dot, label);
    box.append(card);
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => card.remove(), 2700);
  }
  function show(title, content, options = {}) {
    const body = '<div class="dialog-frame"><header class="dialog-top"><h2 id="overlay-title">' + esc(title) +
      '</h2><button class="icon-close" data-close aria-label="关闭" title="关闭">×</button></header>' +
      '<div class="dialog-body">' + content + '</div></div>';
    overlay.className = options.drawer ? 'drawer' : options.wide ? 'wide' : '';
    overlay.innerHTML = body;
    if (!overlay.open) overlay.showModal();
    else {
      (overlay.querySelector('[autofocus]') || overlay.querySelector('[data-close]')).focus();
    }
    return overlay;
  }
  function close() { if (overlay.open) overlay.close(); }
  overlay.addEventListener('click', (event) => {
    if (event.target.closest('[data-close]') || event.target === overlay) close();
  });
  const shortcuts = [
    ['空格', '播放 / 暂停'], ['J / L', '后退 / 前进 1 秒'], ['K', '暂停'],
    ['Enter', '保存并下一条'], ['Ctrl + Enter', '在输入框内保存并下一条'],
    ['← / →', '上一条 / 下一条'], ['1–9', '切换标签'], ['?', '快捷键'], ['Esc', '关闭浮层']
  ];
  function help() {
    show('快捷键', '<dl class="shortcut-list">' + shortcuts.map(([key, description]) =>
      '<div><dt><kbd>' + esc(key) + '</kbd></dt><dd>' + esc(description) + '</dd></div>').join('') + '</dl>');
  }
  const logo = (small = false) => '<span class="logo"><i>喵</i>' + (small ? '' : '大脸喵 <b>Label</b>') + '</span>';
  Object.assign(U, { $, esc, logo, progressBar, overlay, show, close, toast, help });
})();
