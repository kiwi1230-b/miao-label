const assert = require('node:assert/strict');
const fs = require('node:fs'), path = require('node:path'), vm = require('node:vm');
const app = path.resolve(__dirname, '..');
const ctx = vm.createContext({ TextDecoder, TextEncoder, URL });
for (const s of ['vendor/fflate-0.8.2.js', 'core/xml.js', 'core/workbook.js', 'core/fields.js', 'core/tags.js', 'core/project.js', 'core/annotate.js', 'core/qc.js'])
  vm.runInContext(fs.readFileSync(path.join(app, s), 'utf8'), ctx, { filename:s });
const C = ctx.MiaoCore, Q = C.qc;
for (const [type, file] of [['video', 'trial_20261126/02_平台实测导出_参考完成版.xlsx'], ['image', 't2i_trial_20261128/02_平台实测导出_参考完成版.xlsx'], ['text', 'text_trial_20261130/02_参考完成版.xlsx']]) {
  const wb = C.readWorkbook(fs.readFileSync(path.join(app, 'samples', file)), path.basename(file));
  const config = C.detectWorkbook(wb);
  assert.equal(config.type, type);
  let project = C.summarize(wb, C.newProject('q', 'x', config));
  const settings = { mode:'ratio', value:50, seed:20261129, onlyDone:true, stratify:true };
  const a = Q.sample(wb, project, settings), b = Q.sample(wb, project, settings);
  assert.deepEqual([...a], [...b]);                                    // 同一抽样编号结果相同
  project = Q.startBatch(wb, project, settings);
  const keys = project.qc.keys;
  const [k1, k2, k3] = keys;
  const t1 = Q.taskOf(wb, project, k1), t2 = Q.taskOf(wb, project, k2), t3 = Q.taskOf(wb, project, k3);
  let r = Q.judge(project, t1, { verdict:'pass', by:'小柯' }); project = r.project;
  assert.equal(Q.judge(project, t2, { verdict:'reject', note:'x' }).error, '驳回请选择问题类型');
  r = Q.judge(project, t2, { verdict:'reject', issues:[Q.issueTypes[type][0]], note:'请重标🐇', by:'小柯' }); project = r.project;
  const role = type === 'text' ? 'note' : type === 'image' ? 'tags' : 'tags';
  assert.equal(Q.judge(project, t3, { verdict:'fixed' }).error, '修改后通过需要先修改标注内容');
  project = Q.qcEdit(wb, project, t3, role, '质检改过🐇');
  r = Q.judge(project, t3, { verdict:'pass', by:'小柯' });             // 改过内容点通过 → 修改后通过
  assert.equal(r.verdict, 'fixed'); project = r.project;
  const rep = Q.report(wb, project);
  assert.equal(rep.judged, 3); assert.equal(rep.pass, 1); assert.equal(rep.fixed, 1); assert.equal(rep.reject, 1);
  const out = Q.exportQc(wb, project, { markReject:true });
  const back = C.readWorkbook(out, 'o.xlsx');
  const names = back.sheets.map((s) => s.name);
  assert.ok(names.includes('质检记录') && names.includes('质检汇总'), names.join(','));
  assert.equal(back.sheets.length, wb.sheets.length + 2);
  const rec = back.sheets.find((s) => s.name === '质检记录');
  assert.equal(rec.cells.get('F1').value, '判定');
  assert.equal(rec.cells.get('F3').value, '驳回');
  assert.equal(rec.cells.get('H3').value, '请重标🐇');
  assert.equal(rec.cells.get('K4').value, '质检改过🐇');
  const sheet = C.sheetFor(back, t3), col = C.columnFor(project, t3, role);
  assert.equal(sheet.cells.get(col + t3.row).value, '质检改过🐇');
  console.log('通过：' + C.types[type].label + ' 抽检 ' + keys.length + ' 条，判定规则、质检修改写回、质检记录与汇总表。');
}
