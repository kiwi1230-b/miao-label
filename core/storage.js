(() => {
  'use strict';
  const C = globalThis.MiaoCore;
  let database;

  function open() {
    if (!globalThis.indexedDB) return Promise.reject(new Error('当前浏览器无法读取本机项目'));
    if (!database) {
      database = new Promise((resolve, reject) => {
        const request = indexedDB.open('miao-label', 1);
        request.onupgradeneeded = () => {
          request.result.createObjectStore('projects', { keyPath:'id' });
          request.result.createObjectStore('workbooks');
          request.result.createObjectStore('media');
        };
        request.onsuccess = () => {
          const db = request.result;
          db.onversionchange = () => { db.close(); database = null; };
          resolve(db);
        };
        request.onerror = () => reject(new Error('无法打开本机项目库'));
      }).catch((error) => { database = null; throw error; });
    }
    return database;
  }
  async function transaction(stores, mode, run) {
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(stores, mode);
      let result, failure;
      tx.oncomplete = () => resolve(result);
      tx.onabort = () => reject(failure || tx.error || new Error('本机项目写入失败'));
      try {
        run(tx, (value) => { result = value; }, (error) => { failure = error; tx.abort(); });
      } catch (error) {
        failure = error;
        tx.abort();
      }
    });
  }
  const listen = (request, set) => { request.onsuccess = () => set(request.result); };
  const list = () => transaction('projects', 'readonly', (tx, set) => listen(tx.objectStore('projects').getAll(), set));
  function load(id) {
    return transaction(['projects', 'workbooks'], 'readonly', (tx, set) => {
      const result = {};
      set(result);
      listen(tx.objectStore('projects').get(id), (project) => { result.project = project; });
      listen(tx.objectStore('workbooks').get(id), (bytes) => { result.bytes = bytes; });
    });
  }
  function create(project, bytes) {
    return transaction(['projects', 'workbooks'], 'readwrite', (tx, set) => {
      tx.objectStore('projects').add(project);
      tx.objectStore('workbooks').add(new Blob([bytes]), project.id);
      set(project);
    });
  }
  function save(project) {
    return transaction('projects', 'readwrite', (tx, set, fail) => {
      const store = tx.objectStore('projects');
      listen(store.get(project.id), (current) => {
        if (!current || current.revision !== project.revision) {
          fail(new Error('项目已在另一窗口更新，请刷新后再试'));
          return;
        }
        const updated = { ...project, revision:project.revision + 1 };
        store.put(updated);
        set(updated);
      });
    });
  }
  function getMedia(id, reference) {
    return transaction('media', 'readonly', (tx, set) => listen(tx.objectStore('media').get([id, reference]), set));
  }
  function putMedia(id, reference, file) {
    return transaction('media', 'readwrite', (tx) => tx.objectStore('media').put(file, [id, reference]));
  }
  // 有些打开方式（直接双击文件、内嵌预览窗口）不允许使用本机数据库。
  // 这时改用临时存储：页面照常可用，但关闭网页后进度不保留。
  const memory = { projects:new Map(), workbooks:new Map(), media:new Map() };
  const copy = (value) => value && structuredClone(value);
  const temporary = {
    list:async () => [...memory.projects.values()].map(copy),
    load:async (id) => ({ project:copy(memory.projects.get(id)), bytes:memory.workbooks.get(id) }),
    async create(project, bytes) {
      if (memory.projects.has(project.id)) throw new Error('项目已存在');
      memory.projects.set(project.id, copy(project));
      memory.workbooks.set(project.id, new Blob([bytes]));
      return project;
    },
    async save(project) {
      const current = memory.projects.get(project.id);
      if (!current || current.revision !== project.revision) throw new Error('项目已在另一窗口更新，请刷新后再试');
      const updated = { ...project, revision:project.revision + 1 };
      memory.projects.set(project.id, copy(updated));
      return updated;
    },
    getMedia:async (id, reference) => memory.media.get(id + '\n' + reference),
    async putMedia(id, reference, file) { memory.media.set(id + '\n' + reference, file); }
  };
  function remove(id) {
    return transaction(['projects', 'workbooks', 'media'], 'readwrite', (tx, set) => {
      tx.objectStore('projects').delete(id);
      tx.objectStore('workbooks').delete(id);
      tx.objectStore('media').delete(IDBKeyRange.bound([id, ''], [id, '￿']));
      set(true);
    });
  }
  const persistent = { list, load, create, save, getMedia, putMedia, remove };
  let backend = null;
  async function pick() {
    if (backend) return backend;
    try {
      await open();
      backend = persistent;
    } catch {
      backend = temporary;
      C.storage.temporary = true;
      globalThis.dispatchEvent?.(new Event('miao-temporary-storage'));
    }
    return backend;
  }
  const route = (name) => async (...args) => (await pick())[name](...args);
  C.storage = { temporary:false, list:route('list'), load:route('load'), create:route('create'), save:route('save'),
    remove:route('remove'), getMedia:route('getMedia'), putMedia:route('putMedia') };
})();
