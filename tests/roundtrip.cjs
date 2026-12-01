const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { spawnSync } = require('node:child_process');

const app = path.resolve(__dirname, '..');
const sandbox = vm.createContext({ TextDecoder, URL });
const scripts = ['vendor/fflate-0.8.2.js', 'core/xml.js', 'core/workbook.js', 'core/fields.js',
  'core/tags.js', 'core/project.js', 'core/storage.js'];
for (const script of scripts) vm.runInContext(fs.readFileSync(path.join(app, script), 'utf8'), sandbox, { filename:script });
const { MiaoCore:C, fflate:zip } = sandbox;
const plain = (value) => JSON.parse(JSON.stringify(value));
function load(folder, file) {
  return C.readWorkbook(fs.readFileSync(path.join(app, 'samples', folder, file)), file);
}
function configure(workbook, expectedType, expectedRows, sheets) {
  const config = C.detectWorkbook(workbook);
  assert.equal(config.type, expectedType);
  assert.equal(config.confident, true);
  assert.equal(config.mappings.length, sheets);
  for (const mapping of config.mappings) {
    assert.equal(mapping.header, 1);
    assert.deepEqual(plain(C.missingFields(workbook, config, mapping)), []);
  }
  const project = C.summarize(workbook, C.newProject(expectedType, workbook.name, config));
  assert.equal(project.total, expectedRows);
  return project;
}
function verifyXml(parts) {
  const xml = Object.entries(parts).filter(([name]) => /\.(xml|rels)$/.test(name));
  if (process.platform === 'win32') {
    const command = [
      '$docs = [Console]::In.ReadToEnd() | ConvertFrom-Json',
      'foreach ($entry in $docs) {',
      '  $stream = [IO.MemoryStream]::new([Convert]::FromBase64String($entry.data))',
      '  try { $doc = [Xml.XmlDocument]::new(); $doc.XmlResolver = $null; $doc.Load($stream) }',
      '  catch { throw ($entry.name + ": " + $_.Exception.Message) }',
      '  finally { $stream.Dispose() }',
      '}',
      '[Console]::WriteLine($docs.Count)'
    ].join('\n');
    const result = spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', command], {
      input:JSON.stringify(xml.map(([name, data]) => ({ name, data:Buffer.from(data).toString('base64') }))), encoding:'utf8'
    });
    if (result.error) throw result.error;
    assert.equal(result.status, 0, result.stderr);
    assert.equal(Number(result.stdout.trim()), xml.length, result.stderr);
  } else {
    for (const [name, data] of xml) {
      const result = spawnSync('xmllint', ['--nonet', '--noout', '-'], { input:Buffer.from(data), encoding:'utf8' });
      if (result.error) throw new Error('此系统需安装 xmllint 以独立验证 XML', { cause:result.error });
      assert.equal(result.status, 0, name + '\n' + result.stderr);
    }
  }
  return xml.length;
}

const video = load('trial_20261126', '01_试标任务_请导入.xlsx');
let project = configure(video, 'video', 10, 1);
assert.deepEqual(plain(video.sheets.map((sheet) => sheet.name)),
  ['标注数据', '标注规则', '标签体系', '词条索引', '素材来源', '试标说明']);
const sheet = video.sheets[0], mapping = project.config.mappings[0], dataPath = sheet.path;
assert.equal(mapping.fields.answer, 'F');
assert.equal(mapping.fields.eventDescription, 'H');
assert.equal(mapping.fields.status, 'O');
assert.ok(C.auxiliaryRows(video, project.config.auxiliary.rules).length > 1);
assert.ok(C.tagTree(video, project.config).flat.some((node) => node.value === '主体 / 建筑 / 木屋' && node.depth === 3));
assert.deepEqual(plain(C.dropdown(video, sheet, 'M', 2).options), ['视觉', '声音', '视听共同']);
assert.deepEqual(plain(C.dropdown(video, sheet, 'N', 4).options), plain(C.answerOptions));
assert.deepEqual(Buffer.from(C.exportWorkbook(video)), Buffer.from(video.bytes));

const image = load('t2i_trial_20261128', '01_文生图试标任务_请导入.xlsx');
const imageProject = configure(image, 'image', 18, 1);
assert.equal(imageProject.config.mappings[0].fields.consistency, 'G');
assert.equal(imageProject.config.mappings[0].fields.regions, 'J');
assert.equal(imageProject.config.mappings[0].fields.ranking, 'M');

const text = load('text_trial_20261130', '01_文本标注任务_请导入.xlsx');
const textProject = configure(text, 'text', 10, 2);
const single = textProject.config.mappings.find((item) => item.path === text.sheets[0].path);
const multi = textProject.config.mappings.find((item) => item.path === text.sheets[1].path);
assert.equal(single.turnFields[1].response, 'C');
assert.equal(single.turnFields[1].discard, 'H');
assert.equal(single.turnFields[1].rewrite, 'J');
assert.equal(multi.turnFields[4].verdict, 'V');
assert.equal(multi.turnFields[4].rewrite, 'Y');
assert.deepEqual(plain(C.dropdown(text, text.sheets[1], 'V', 2).options), ['通过', '不通过-改写', '舍弃']);
console.log('通过：视频 10 条、文生图 18 条、文本 10 条（单轮 6 条和多轮 4 条）自动识别，无需手动对应。');

const task = (row) => ({ path:dataPath, row });
const invalidDraft = C.draftForVideo(video, project, task(2));
assert.ok(C.saveVideo(video, project, task(2), invalidDraft).errors.some(({ role }) => role === 'description'));
assert.throws(() => C.patchField(video, project, task(2), 'video', '别的路径'), /字段不可写入/);
assert.throws(() => C.patchField(video, { ...project, config:{ ...project.config, mappings:[{
  ...mapping, fields:{ ...mapping.fields, description:'T' }
}] } }, task(2), 'description', '改写公式'), /无法写入/);
function save(row, values, options = {}) {
  const current = task(row);
  const loaded = options.added ? { ...project, addedRows:[...project.addedRows, options.added] } : project;
  const draft = { ...C.draftForVideo(video, loaded, current), ...values };
  const result = C.saveVideo(video, project, current, draft, { duration:33.03, ...options });
  assert.equal(result.errors.length, 0, JSON.stringify(result.errors));
  project = result.project;
}
const rabbit = '主体 / 建筑 / 木屋';
const grass = '主体 / 水果 / 蓝莓';
// 从旧版试标参考完成版逐格核对的相同内容。
const summary = '动画预告片依次展示林地、草地上的兔子、其他小动物与蝴蝶，并穿插英文标题和片名。';
const description = '一只灰色兔子站在草地上，长耳竖起，背景可见树木、远山和天空。';
const eventName = '兔子站在草地上';
const eventDescription = '兔子直立在草地中，身体和长耳清晰可见。';
const answer = '兔子站在绿色草地上。';
save(2, { description:summary, tags:[rabbit] });
save(3, { description, tags:[rabbit] });
save(4, { answer, answerability:'有充分依据', tags:[grass] });
save(6, { answerability:'视频未提供相关信息', tags:['问答 / 可回答性 / 无相关信息'] });
save(8, { eventName, eventDescription, category:'主体状态', tags:[rabbit] });
assert.equal(C.progress(video, project).remaining[0].row, 5);
const tree = C.tagTree(video, project.config, project);
const custom = C.newTag(tree, ['画面', '特效'], '光影');
assert.deepEqual(plain(custom.path), ['画面', '特效', '光影']);
assert.throws(() => C.newTag(tree, ['主体', '建筑', '木屋'], '四级'), /请选择/);
const appended = C.nextAnnotation(video, project, task(3), 'description');
assert.equal(appended.row, 12);
const special = '树木根部有一个洞口。<草地> & “兔子”\n原样 _x0041_ 与表情 🐇';
save(12, { description:special, scope:'分段', start:'00:03.00', end:'00:06.00', tags:[grass, custom.value] },
  { added:appended, customTags:[custom] });
assert.equal(project.done, 6);
assert.equal(project.total, 11);
const changes = C.changeSummary(project);
assert.equal(changes.addedRows.length, 1);
assert.equal(changes.addedTags, 7);
assert.equal(changes.newTags, 1);

const exported = C.exportWorkbook(video, project.patches, project.addedRows);
const entries = zip.unzipSync(exported);
const verified = verifyXml(entries);
assert.deepEqual(Object.keys(entries).sort(), Object.keys(video.parts).sort());
for (const [name, bytes] of Object.entries(video.parts)) {
  if (name !== dataPath) assert.deepEqual(Buffer.from(entries[name]), Buffer.from(bytes), name + ' 字节发生变化');
}
const reopened = C.readWorkbook(exported, '导出.xlsx');
const outputSheet = reopened.sheets[0];
function rawCell(tab, ref) {
  const node = tab.cells.get(ref)?.node;
  return node ? tab.xml.slice(node.start, node.end) : null;
}
const expected = {
  D2:summary, L2:rabbit, O2:'已标注',
  D3:description, L3:rabbit, O3:'已标注',
  F4:answer, L4:grass, N4:'有充分依据', O4:'已标注',
  N6:'视频未提供相关信息', L6:'问答 / 可回答性 / 无相关信息', O6:'已标注',
  G8:eventName, H8:eventDescription, I8:'主体状态', L8:rabbit, O8:'已标注',
  A12:'V001', C12:'视频描述', D12:special, J12:'3', K12:'6', L12:grass + '、' + custom.value, M12:'视觉',
  O12:'已标注', Q12:'分段'
};
for (const [cell, want] of Object.entries(expected)) assert.equal(outputSheet.cells.get(cell)?.value, want, cell);
assert.equal(outputSheet.cells.get('F6').value, '');
assert.equal(outputSheet.cells.get('T2').formula, true);
assert.equal(outputSheet.cells.get('T2').value, '9');
assert.equal(outputSheet.cells.get('J12').type, 'n');
assert.equal(outputSheet.cells.get('K12').type, 'n');
assert.equal(outputSheet.cells.get('B12').value, outputSheet.cells.get('B3').value);
assert.deepEqual(plain(outputSheet.validations), plain(sheet.validations));
const edited = new Set(changes.changes.map(({ address }) => address));
for (const [ref] of sheet.cells) {
  if (!edited.has(ref)) assert.equal(rawCell(outputSheet, ref), rawCell(sheet, ref), ref + ' 原始 XML 变化');
}
const prefixAndSuffix = (tab) => tab.xml.slice(0, tab.data.openEnd) + tab.xml.slice(tab.data.close);
assert.equal(prefixAndSuffix(outputSheet), prefixAndSuffix(sheet), '原工作表行区之外发生变化');
const reopenedConfig = C.detectWorkbook(reopened);
const reimported = C.summarize(reopened, C.newProject('read-back', '导出', reopenedConfig));
assert.equal(reimported.total, 11);
assert.equal(reimported.done, 6);
assert.equal(C.progress(reopened, reimported).remaining[0].row, 5);
console.log('通过：导出 5 条原行标注和 1 条追加标注，' + changes.changes.length +
  ' 个原单元格修改，' + verified + ' 个 XML 部件通过独立解析，其他 ' + (Object.keys(entries).length - 1) +
  ' 个部件逐字节相同。导出文件可再次导入。');

// 偏移表头、带名称的跨表下拉、x14 下拉以及追加后的工作表范围。
const rootRel = '<Relationships><Relationship Id="wb" Type="x/officeDocument" Target="xl/workbook.xml"/></Relationships>';
const bookXml = '<workbook xmlns:r="rel"><sheets><sheet name="任务" r:id="main"/><sheet name="选项" r:id="options" state="hidden"/></sheets>' +
  '<definedNames><definedName name="选项表">\'选项\'!$A$1:$A$2</definedName></definedNames></workbook>';
const relsXml = '<Relationships><Relationship Id="main" Type="x/worksheet" Target="worksheets/tasks.xml"/>' +
  '<Relationship Id="options" Type="x/worksheet" Target="worksheets/options.xml"/></Relationships>';
const cell = (ref, value) => '<c r="' + ref + '" t="inlineStr"><is><t>' + value + '</t></is></c>';
const row = (n, ...cells) => '<row r="' + n + '">' + cells.join('') + '</row>';
const sheetXml = '\ufeff<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns:x14="x14" xmlns:xm="xm"><dimension ref="A1:E5"/><sheetData>' +
  row(1, cell('A1', '工作说明')) + row(4, cell('A4', '编号'), cell('B4', '视频路径'), cell('C4', '描述'), cell('D4', '来源'), cell('E4', '标注状态')) +
  row(5, cell('A5', 'V001'), cell('B5', 'demo.mp4'), cell('C5', ''), cell('D5', '视觉'), cell('E5', '待处理')) +
  '</sheetData><extLst><ext><x14:dataValidations><x14:dataValidation type="list"><x14:formula1><xm:f>选项表</xm:f></x14:formula1>' +
  '<xm:sqref>D5:D6</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>';
const optionsXml = '<worksheet><sheetData>' + row(1, cell('A1', '视觉')) + row(2, cell('A2', '声音')) + '</sheetData></worksheet>';
const properties = Object.fromEntries(Object.entries({
  '_rels/.rels':rootRel, 'xl/workbook.xml':bookXml, 'xl/_rels/workbook.xml.rels':relsXml,
  'xl/worksheets/tasks.xml':sheetXml, 'xl/worksheets/options.xml':optionsXml
}).map(([name, xml]) => [name, zip.strToU8(xml)]));
const customBook = C.readWorkbook(zip.zipSync(properties));
const config = C.detectWorkbook(customBook);
assert.equal(config.mappings[0].header, 4);
assert.deepEqual(plain(C.dropdown(customBook, customBook.sheets[0], 'D', 5).options), ['视觉', '声音']);
const customProject = C.summarize(customBook, C.newProject('offset', '偏移表头', config));
const originalTask = C.taskList(customBook, customProject)[0];
const addition = C.nextAnnotation(customBook, customProject, originalTask, 'description');
const offsetResult = C.saveVideo(customBook, customProject, addition, {
  ...C.draftForVideo(customBook, { ...customProject, addedRows:[addition] }, addition), description:'已追加。'
}, { added:addition });
assert.equal(offsetResult.errors.length, 0);
const customOutput = C.exportWorkbook(customBook, offsetResult.project.patches, offsetResult.project.addedRows);
verifyXml(zip.unzipSync(customOutput));
const check = C.readWorkbook(customOutput);
assert.equal(check.sheets[0].root.children.find((element) => element.local === 'dimension').attrs.ref, 'A1:E6');
assert.equal(check.sheets[0].cells.get('C6').value, '已追加。');
assert.equal(check.parts[check.sheets[0].path][0], 239);
console.log('通过：偏移表头、命名跨表 x14 下拉、UTF-8 BOM、追加范围和公式保护。');
