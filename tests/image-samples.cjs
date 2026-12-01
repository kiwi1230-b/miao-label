// 核对图片分类、离线示例与参考完成版是否一致。
const assert = require('node:assert/strict');
const fs = require('node:fs'), path = require('node:path'), vm = require('node:vm');
const app = path.resolve(__dirname, '..');
const context = vm.createContext({ TextDecoder, TextEncoder, URL });
for (const script of ['vendor/fflate-0.8.2.js', 'core/xml.js', 'core/workbook.js', 'core/fields.js',
  'core/tags.js', 'core/project.js', 'core/annotate.js', 'samples/image-demo.js', 'samples/qc-demo.js']) {
  vm.runInContext(fs.readFileSync(path.join(app, script), 'utf8'), context);
}
const C = context.MiaoCore;
const base = path.join(app, 'samples/t2i_trial_20261128');
for (const [file, embedded, completed] of [
  ['01_文生图试标任务_请导入.xlsx', context.MiaoImageDemo, false],
  ['02_平台实测导出_参考完成版.xlsx', context.MiaoQcDemos.image, true]
]) {
  const bytes = fs.readFileSync(path.join(base, file));
  assert.deepEqual(bytes, Buffer.from(embedded, 'base64'));
  const wb = C.readWorkbook(bytes, file);
  const project = C.summarize(wb, C.newProject('test', file, C.detectWorkbook(wb), true));
  assert.equal(project.total, 18);
  assert.equal(project.done, completed ? 18 : 0);
  const grouped = new Map(), refs = new Set();
  for (const task of C.taskList(wb, project)) {
    const category = C.readField(wb, project, task, 'id');
    grouped.set(category, (grouped.get(category) || 0) + 1);
    const images = C.groupImages(wb, project, task);
    assert.equal(images.length, 3);
    const folders = new Set(images.map((ref) => path.dirname(ref)));
    assert.equal(folders.size, 1, '对比图片不得混合类别');
    for (const ref of images) {
      assert.match(ref, /^images\/(comic|realistic|architecture)\/[^/]+\.jpg$/);
      assert.ok(fs.existsSync(path.join(base, ref)), ref);
      refs.add(ref);
    }
    if (completed) {
      assert.equal(C.validateImage(wb, project, task, C.draftForImage(wb, project, task)).length, 0);
    }
  }
  assert.deepEqual([...grouped], [['漫画', 6], ['写实', 6], ['建筑', 6]]);
  assert.equal(refs.size, 9);
}
console.log('通过：9张图片均存在，三类各3张且不混组，18条任务与离线示例一致，参考完成版通过保存校验。');
