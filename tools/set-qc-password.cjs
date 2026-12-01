// 设置质检密码：node tools/set-qc-password.cjs 新密码
// 只把密码的 SHA-256 摘要写进 core/qc-config.js，不保存明文。传入空字符串 "" 表示关闭密码。
const fs = require('node:fs'), path = require('node:path'), crypto = require('node:crypto');
const password = process.argv[2];
if (password === undefined) { console.log('用法：node tools/set-qc-password.cjs 新密码'); process.exit(1); }
const hash = password === '' ? '' : crypto.createHash('sha256').update(password, 'utf8').digest('hex');
const file = path.resolve(__dirname, '../core/qc-config.js');
fs.writeFileSync(file, '// 质检入口密码（SHA-256 摘要，不是明文）。这是“初始密码”，第一次进入质检时会要求改成自己的密码。修改初始密码：node tools/set-qc-password.cjs 新密码\n' +
  '// 留空表示不需要密码。\nglobalThis.MiaoQcConfig = { passwordHash:' + JSON.stringify(hash) + ' };\n');
console.log(password === '' ? '已关闭质检密码。' : '已更新质检密码。');
