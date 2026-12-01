(() => {
  'use strict';
  // 质检密码：页面只保存密码的 SHA-256 摘要（在 qc-config.js），不保存明文。
  // 这是网页端的门槛，能挡住误入；静态网站无法做到真正的权限控制，正式使用需要后端账号。
  const C = globalThis.MiaoCore;
  const K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01,
    0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174, 0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f,
    0x4a7484aa, 0x5cb0a9dc, 0x76f988da, 0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70,
    0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070, 0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a,
    0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
  // 纯 JS 的 SHA-256，双击 file:// 打开时也能用（不依赖 crypto.subtle）。
  function sha256(text) {
    const bytes = [...new TextEncoder().encode(text)];
    const bitLength = bytes.length * 8;
    bytes.push(0x80);
    while (bytes.length % 64 !== 56) bytes.push(0);
    for (let i = 7; i >= 0; i--) bytes.push(i > 3 ? 0 : (bitLength >>> (i * 8)) & 255);
    const h = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    const w = new Array(64);
    const rot = (x, n) => (x >>> n) | (x << (32 - n));
    for (let i = 0; i < bytes.length; i += 64) {
      for (let t = 0; t < 16; t++) w[t] = (bytes[i + t * 4] << 24) | (bytes[i + t * 4 + 1] << 16) | (bytes[i + t * 4 + 2] << 8) | bytes[i + t * 4 + 3];
      for (let t = 16; t < 64; t++) {
        const s0 = rot(w[t - 15], 7) ^ rot(w[t - 15], 18) ^ (w[t - 15] >>> 3);
        const s1 = rot(w[t - 2], 17) ^ rot(w[t - 2], 19) ^ (w[t - 2] >>> 10);
        w[t] = (w[t - 16] + s0 + w[t - 7] + s1) | 0;
      }
      let [a, b, c, d, e, f, g, k] = h;
      for (let t = 0; t < 64; t++) {
        const t1 = (k + (rot(e, 6) ^ rot(e, 11) ^ rot(e, 25)) + ((e & f) ^ (~e & g)) + K[t] + w[t]) | 0;
        const t2 = ((rot(a, 2) ^ rot(a, 13) ^ rot(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
        k = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      [a, b, c, d, e, f, g, k].forEach((value, n) => { h[n] = (h[n] + value) | 0; });
    }
    return h.map((value) => (value >>> 0).toString(16).padStart(8, '0')).join('');
  }
  // 初始密码在 qc-config.js（默认 111）。第一次用初始密码进入时必须改成自己的密码，
  // 新密码的摘要存在本机浏览器里（静态网站没有服务器，换浏览器或电脑需要重新设置）。
  const SESSION = 'miao-qc-unlocked', CUSTOM = 'miao-qc-password';
  const memory = { session:'', custom:'' };
  const store = (area, key, slot) => ({
    get:() => { try { return globalThis[area].getItem(key) || ''; } catch { return memory[slot]; } },
    set:(v) => { memory[slot] = v; try { if (v) globalThis[area].setItem(key, v); else globalThis[area].removeItem(key); } catch {} }
  });
  const session = store('sessionStorage', SESSION, 'session'), custom = store('localStorage', CUSTOM, 'custom');
  const initial = () => String(globalThis.MiaoQcConfig?.passwordHash || '').trim().toLowerCase();
  const valid = (hash) => /^[0-9a-f]{64}$/.test(hash);
  const expected = () => valid(custom.get()) ? custom.get() : initial();
  const enabled = () => valid(expected());
  const usingInitial = () => !valid(custom.get());
  const unlocked = () => !enabled() || session.get() === expected();
  // 返回 'ok'（进入）、'change'（初始密码，需先改密码）或 false（密码不对）
  function check(password) {
    if (!enabled()) return 'ok';
    if (sha256(String(password)) !== expected()) return false;
    if (usingInitial()) return 'change';
    session.set(expected());
    return 'ok';
  }
  function setPassword(password) {
    const text = String(password);
    if (text.length < 4) throw new Error('新密码至少 4 位');
    const hash = sha256(text);
    if (hash === initial()) throw new Error('不能和初始密码相同');
    custom.set(hash);
    session.set(hash);
  }
  function lock() { session.set(''); }
  C.qcLock = { sha256, enabled, unlocked, check, setPassword, usingInitial, lock };
})();
