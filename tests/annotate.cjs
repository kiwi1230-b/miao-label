const assert = require('node:assert/strict');
const fs = require('node:fs'), path = require('node:path'), vm = require('node:vm');
const app = path.resolve(__dirname, '..');
const ctx = vm.createContext({ TextDecoder, URL });
for (const s of ['vendor/fflate-0.8.2.js', 'core/xml.js', 'core/workbook.js', 'core/fields.js', 'core/tags.js', 'core/project.js', 'core/annotate.js'])
  vm.runInContext(fs.readFileSync(path.join(app, s), 'utf8'), ctx, { filename:s });
const C = ctx.MiaoCore;
const open = (rel) => { const wb = C.readWorkbook(fs.readFileSync(path.join(app, 'samples', rel)), path.basename(rel));
  return { wb, project:C.summarize(wb, C.newProject('t', 'x', C.detectWorkbook(wb))) }; };
const cell = (bytes, sheetName, addr) => { const wb = C.readWorkbook(bytes, 'o.xlsx'); return wb.sheets.find((s) => s.name === sheetName).cells.get(addr)?.value; };

// 文生图
{
  let { wb, project } = open('t2i_trial_20261128/01_文生图试标任务_请导入.xlsx');
  const tasks = C.taskList(wb, project);
  const t = (row) => tasks.find((x) => x.row === row);
  const save = (row, edit) => { const d = C.draftForImage(wb, project, t(row)); Object.assign(d, edit); const r = C.saveImage(wb, project, t(row), d); if (r.errors.length) return r.errors; project = r.project; return []; };
  assert.equal(save(3, { consistency:'3' })[0].role, 'mismatch');              // 低于5分必须写缺失
  assert.equal(save(3, { consistency:'3', mismatch:'缺失：满月🐇' }).length, 0);
  assert.equal(save(4, { aesthetic:'2', regions:'54.8,41.5,31.3,19.7' })[0].role, 'defect');
  assert.equal(save(4, { aesthetic:'2', regions:'54.8,41.5,31.3,19.7', defect:'两条尾巴' }).length, 0);
  assert.equal(save(6, { ranking:'A', reason:'x' })[0].role, 'ranking');       // 漏图
  assert.equal(save(6, { ranking:'b>a>c', reason:'B构图更好' }).length, 0);
  assert.equal(save(7, { caption:'太短' })[0].role, 'caption');
  assert.deepEqual([...C.groupImages(wb, project, t(6)).map(C.basename)], ['claude_anime_1125_00001_.jpg', 'claude_anime_8848_00001_.jpg', 'claude_anime_31415_00001_.jpg']);
  const out = C.exportWorkbook(wb, project.patches, project.addedRows);
  assert.equal(cell(out, '标注数据', 'G3'), '3');
  assert.equal(cell(out, '标注数据', 'H3'), '缺失：满月🐇');
  assert.equal(cell(out, '标注数据', 'M6'), 'B>A>C');
  assert.equal(cell(out, '标注数据', 'N6'), 'claude_anime_8848_00001_.jpg');
  assert.equal(cell(out, '标注数据', 'Q4'), '已标注');
  assert.equal(project.done, 3);
  console.log('通过：文生图 评分/缺陷/排序 校验与写回，最佳图片自动取排序第一。');
}
// 文本
{
  let { wb, project } = open('text_trial_20261130/01_文本标注任务_请导入.xlsx');
  const tasks = C.taskList(wb, project);
  const single = tasks.find((x) => C.sheetFor(wb, x).name === '单轮对话');
  const multi = tasks.find((x) => C.sheetFor(wb, x).name === '多轮对话');
  let d = C.draftForTurn(wb, project, single, 1);
  let r = C.saveText(wb, project, single, { 1:{ ...d, verdict:'不通过-改写' } });
  assert.equal(r.complete, false);
  assert.ok(r.errors.some((e) => e.role === 'tags'));
  r = C.saveText(wb, project, single, { 1:{ ...d, verdict:'不通过-改写', tags:['【准确性】事实性回答错误'], rewrite:d.response } });
  assert.ok(r.errors.some((e) => e.message.includes('相同')));
  r = C.saveText(wb, project, single, { 1:{ ...d, verdict:'不通过-改写', tags:['【准确性】事实性回答错误', '【表达】冗余或不通顺'], rewrite:'改好了' } });
  assert.equal(r.complete, true); project = r.project;
  assert.equal(C.turnsOf(wb, project, multi).length, 3);
  r = C.saveText(wb, project, multi, { 1:{ ...C.draftForTurn(wb, project, multi, 1), verdict:'通过' } });
  assert.equal(r.complete, false); project = r.project;                         // 还剩两轮
  r = C.saveText(wb, project, multi, { 2:{ ...C.draftForTurn(wb, project, multi, 2), verdict:'通过' }, 3:{ ...C.draftForTurn(wb, project, multi, 3), verdict:'舍弃', note:'重复' } });
  assert.equal(r.complete, true); project = r.project;
  const out = C.exportWorkbook(wb, project.patches, project.addedRows);
  assert.equal(cell(out, '单轮对话', 'E2'), '不通过-改写');
  assert.equal(cell(out, '单轮对话', 'J2'), '改好了');
  assert.match(cell(out, '单轮对话', 'F2'), /事实性回答错误.+冗余或不通顺/);
  assert.equal(cell(out, '多轮对话', 'P2'), '舍弃');
  assert.equal(project.done, 2);
  const diff = C.diffText('床前明月光', '床前明亮光');
  assert.deepEqual([...diff.map((p) => p.type)], ['same', 'del', 'add', 'same']);
  console.log('通过：文本 单轮改写校验、多轮逐轮保存、舍弃原因、改写对比。');
}
