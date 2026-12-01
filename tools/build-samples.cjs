// 生成示例工作簿：以旧版示例表为模板逐格改写，保留原有格式、下拉与公式。
// 用法：node tools/build-samples.cjs
// 输出：samples/ 下三类“待标注版”和“已标完版”，以及页面内嵌的 *-demo.js、qc-demo.js。
const fs = require('node:fs'), path = require('node:path'), vm = require('node:vm');
const app = path.resolve(__dirname, '..');
const templates = 'H:/AI/DAY24/标语视频标注工作台/samples';
const ctx = vm.createContext({ TextDecoder, TextEncoder, URL });
for (const s of ['vendor/fflate-0.8.2.js', 'core/xml.js', 'core/workbook.js']) vm.runInContext(fs.readFileSync(path.join(app, s), 'utf8'), ctx);
const C = ctx.MiaoCore;

function build(template, edits, out) {
  const wb = C.readWorkbook(fs.readFileSync(path.join(templates, template)), path.basename(out));
  const patches = {}, addedRows = [];
  for (const [sheetName, cells] of Object.entries(edits)) {
    const sheet = wb.sheets.find((s) => s.name === sheetName);
    if (!sheet) throw new Error('模板缺少工作表 ' + sheetName);
    for (const [address, value] of Object.entries(cells)) {
      patches[sheet.path + '!' + address] = { path:sheet.path, address, value:value ?? '' };
    }
  }
  // 新增示例行沿用该工作表第二行的格式。
  for (const [sheetName, cells] of Object.entries(edits)) {
    const sheet = wb.sheets.find((s) => s.name === sheetName);
    const extra = new Set(Object.keys(cells).map((ref) => C.addressOf(ref).row).filter((row) => row > sheet.lastRow));
    for (const row of extra) addedRows.push({ path:sheet.path, row, cells:{}, styleRow:2 });
  }
  const bytes = C.exportWorkbook(wb, patches, addedRows);
  fs.writeFileSync(path.join(app, 'samples', out), bytes);
  return bytes;
}
// rows: { 行号: { 列: 值 } }，未写的列按 clear 清空
function rows(spec, clear) {
  const cells = {};
  for (const [row, values] of Object.entries(spec)) {
    for (const col of clear) cells[col + row] = '';
    for (const [col, value] of Object.entries(values)) cells[col + row] = value;
  }
  return cells;
}

// ---------------------------------------------------------------- 视频
const video = 'media/morning_study_20s.mp4';
// 视频由用户提供的图片合成：0–5 秒湖边木屋，5–10 秒写实人物写字，10–15 秒漫画女孩写字，15–20 秒薄雾湖岸。
const vRows = {
  2:{ C:'视频描述', Q:'整段', P:'D01 · 用2至3句概括整段视频，只写可观察内容。' },
  3:{ C:'视频描述', Q:'分段', J:5, K:10, P:'D02 · 描述5至10秒中的人物与环境。' },
  4:{ C:'视频问答', J:5, K:10, E:'5至10秒，人物手里拿着什么？', P:'Q01 · 有充分依据，填写直接答案。' },
  5:{ C:'视频问答', E:'视频里一共出现了几个不同的场景？分别是什么？', P:'Q02 · 区分可以回答的部分和视频未提供的部分。' },
  6:{ C:'视频问答', E:'视频里的木屋建在哪个国家？', P:'Q03 · 视频未提供相关信息，允许答案留空。' },
  7:{ C:'视频问答', E:'视频中的男主人为什么一直在大声说话？', P:'Q04 · 视频没有男主人也没有声音，选择问题含糊或前提错误。' },
  8:{ C:'事件时间段', J:0, K:5, P:'E01 · 标记木屋与湖边木栈桥出现的片段，允许与相邻事件重叠。' },
  9:{ C:'事件时间段', J:15, K:20, P:'E02 · 标记薄雾湖岸与石头出现的片段。' },
  10:{ C:'视频描述', Q:'分段', J:10, K:15, P:'D03 · 描述10至15秒中的人物与窗外景色。' },
  11:{ C:'视频问答', J:10, K:15, E:'10至15秒，人物的头发是什么颜色？', P:'Q05 · 只依据该时间段的画面作答。' }
};
for (const row of Object.values(vRows)) Object.assign(row, { A:'V001', B:video, M:'视觉', O:'待处理' });
const vDone = {
  2:{ D:'清晨的暖色阳光里，视频依次展示湖边的木屋、窗边低头写字的短发女子、窗边微笑写字的橙发漫画女孩，最后回到薄雾笼罩的湖岸。画面整体为金黄暖色调，镜头缓慢推拉。', L:'画面 / 光线 / 暖色逆光' },
  3:{ D:'一位深色短卷发女子穿橙色毛衣，坐在窗边低头在打开的本子上写字，身后是摆满书的书架，窗外光线柔和。', L:'主体 / 人物 / 写实人物' },
  4:{ F:'一支笔。', N:'有充分依据', L:'主体 / 人物 / 写实人物' },
  5:{ F:'四个：湖边木屋、窗边写字的写实人物、窗边写字的漫画女孩、薄雾湖岸。', N:'有充分依据', L:'场景 / 户外 / 湖岸' },
  6:{ N:'视频未提供相关信息', L:'主体 / 建筑 / 木屋' },
  7:{ F:'问题前提错误，视频中没有男主人，也没有声音。', N:'问题含糊或前提错误', L:'主体 / 建筑 / 木屋' },
  8:{ G:'湖边木屋展示', H:'深色坡屋顶的木屋立在湖岸草地上，前方有木栈桥，湖面倒映树木和房屋，周围有薄雾。', I:'场景展示', L:'主体 / 建筑 / 木屋' },
  9:{ G:'薄雾湖岸', H:'湖面升起薄雾，岸边有石头、草丛和通往木屋的台阶，远处是木屋。', I:'场景展示', L:'画面 / 特效 / 薄雾' },
  10:{ D:'一位橙色短发的漫画女孩坐在窗边书桌前，微笑着低头握笔写字，窗外是蓝天、白云和远处的高楼，阳光从右侧照进来。', L:'主体 / 人物 / 漫画人物' },
  11:{ F:'橙色。', N:'有充分依据', L:'主体 / 人物 / 漫画人物' }
};
const vClear = 'BCDEFGHIJKLMNOPQ'.split('');
const vAux = {
  标注规则:{ C2:'描述与答案应来自实际画面。地点、人物身份、声音等画面未出现的信息不得补写。', C3:'使用秒数。最短0.1秒，允许事件重叠和嵌套。' },
  标签体系:rows({
    2:{ A:'主体', B:'建筑', C:'木屋', D:'可见木屋或小屋' }, 3:{ A:'主体', B:'人物', C:'写实人物', D:'写实风格的人物' },
    4:{ A:'主体', B:'人物', C:'漫画人物', D:'漫画风格的人物' }, 5:{ A:'场景', B:'室内', C:'书架窗边', D:'书架、窗边书桌' },
    6:{ A:'场景', B:'户外', C:'湖岸', D:'湖面、岸边、木栈桥' }, 7:{ A:'画面', B:'特效', C:'薄雾', D:'空气中的薄雾' },
    8:{ A:'画面', B:'光线', C:'暖色逆光', D:'金黄色的逆光或侧光' }, 9:{}, 10:{} }, 'ABCD'.split('')),
  词条索引:rows({
    2:{ A:'薄雾', B:'湖面或林间升起的白色薄雾。', C:'仅在画面可见时使用。' }, 3:{ A:'逆光', B:'光源在人物或景物后方，边缘发亮。', C:'插入后按实际片段调整。' },
    4:{ A:'未知', B:'视频未提供相关信息。', C:'不要据此补写猜测。' }, 5:{ A:'木栈桥', B:'伸向湖面的木制栈桥。', C:'用作描述或事件描述。' } }, 'ABC'.split('')),
  素材来源:rows({ 2:{ A:'V001', B:video, C:'示例视频：由用户提供的图片合成，横屏20秒，无声', D:'仅供平台演示使用' }, 3:{}, 4:{} }, 'ABCD'.split('')),
  试标说明:{ B4:'示例视频自动加载配套的' + video + '；自己的数据在标注台点“选择视频”绑定。',
    B5:'10条预置任务的内容留空。按本行规则和实际视频填写、选标签并保存。', B7:'视频完成后导出。重新导入结果，核对内容、时间、标签和保留的原业务字段。' }
};
const vTodo = { 标注数据:rows(vRows, vClear), ...vAux };
const vFull = { 标注数据:rows(Object.fromEntries(Object.entries(vRows).map(([r, v]) => [r, { ...v, ...vDone[r], O:'已标注' }])), vClear), ...vAux };

// ---------------------------------------------------------------- 文生图
// 图片按漫画、写实、建筑分组；同类共用编号，排序只比较同组图片。
const imageGroups = [
  { id:'漫画', folder:'comic', files:['claude_anime_1125_00001_.jpg', 'claude_anime_8848_00001_.jpg', 'claude_anime_31415_00001_.jpg'],
    prompt:'一位棕色短发女孩穿暖色针织毛衣，坐在书架旁的窗边，手持笔在桌前学习，金色阳光，温暖的日系漫画插画',
    negative:'写实摄影，多余手指，模糊，文字水印',
    caption:'棕色短发女孩穿橙色高领针织毛衣，坐在窗边书桌前手持笔，旁边有书籍，窗外蓝天白云，暖色逆光，日系漫画插画' },
  { id:'写实', folder:'realistic', files:['claude_wallpaper_20261125_00001_.jpg', 'claude_wallpaper_4242_00001_.jpg', 'claude_wallpaper_777_00001_.jpg'],
    prompt:'一位深色短卷发女子穿橙色针织毛衣，坐在书架旁的窗边读书或写字，桌上有打开的书，温暖自然光，写实摄影，浅景深',
    negative:'卡通，多余手指，模糊，文字水印',
    caption:'深色短卷发女子穿橙色毛衣，坐在木框窗旁低头写字，身后是书架，桌上有打开的书，暖色阳光，写实摄影风格' },
  { id:'建筑', folder:'architecture', files:['ComfyUI_00004.jpg', 'ComfyUI_00005.jpg', 'ComfyUI_00006.jpg'],
    prompt:'秋日森林湖畔的木屋，木质外墙和深色坡屋顶，周围有金色树木与岩石，晨雾和温暖阳光，写实建筑摄影风格',
    negative:'变形，透视错误，低分辨率，文字水印',
    caption:'秋日森林湖畔的小木屋，深色坡屋顶带烟囱，木屋前有平台和通往水边的木栈桥，湖面倒映树木与房屋，薄雾与金色阳光，写实建筑摄影' }
];
const iRows = {}, iDone = {}, sourceRows = {};
for (const [index, group] of imageGroups.entries()) {
  const first = 2 + index * 6;
  const refs = group.files.map((file) => 'images/' + group.folder + '/' + file);
  const common = { A:group.id, D:group.prompt, E:group.negative, F:'用户提供 · ComfyUI 生成图', Q:'待处理' };
  const tasks = [
    { B:refs[0], C:'图文一致性评分' },
    { B:refs[1], C:'图文一致性评分' },
    { B:refs[2], C:'画面质量评估' },
    { B:refs[2], C:'图文一致性评分' },
    { B:refs.join(';'), C:'多图对比排序' },
    { B:refs[1], C:'图像反推提示词' }
  ];
  const rules = ['核对主体、动作、场景与风格，给出1至5分。', '低于5分时填写缺失或错误元素。',
    '检查结构、文字与细节，必要时框选缺陷。', '核对主体、动作、场景与风格，给出1至5分。',
    '仅比较本类别的三张图片，从好到差排序并说明理由。', '依据当前图片描述主体、动作、场景、光线与风格。'];
  tasks.forEach((task, offset) => { iRows[first + offset] = { ...common, ...task, R:rules[offset] }; });
  Object.assign(iDone, {
    [first]:{ G:5 }, [first+1]:{ G:5 }, [first+2]:{ I:5 }, [first+3]:{ G:5 },
    [first+4]:{ M:'B>C>A', N:group.files[1], O:'示例排序：B主体清晰、构图完整；C其次；A最后。请按实际观感独立判断。' },
    [first+5]:{ L:group.caption }
  });
  refs.forEach((ref, offset) => { sourceRows[2 + index * 3 + offset] = {
    A:group.id + '-' + (offset+1), B:ref, C:'用户提供 · ' + group.id, D:'来源：用户提供的 ComfyUI 输出；原始授权由提供者确认' }; });
}
const iClear = 'ABCDEFGHIJKLMNOPQR'.split('');
const iAux = {
  素材来源:rows(sourceRows, 'ABCD'.split('')),
  词条索引:{ A8:'写实', B8:'写实摄影风格，光影自然，细节清晰', A9:'逆光', B9:'逆光拍摄，人物轮廓有暖色光晕' },
  试标说明:{ B5:'18条任务按漫画、写实、建筑分为三组，每组3张图片，覆盖评分、质量、排序和反推。',
    B6:'多图对比仅在同一类别内进行；可对当前类别新增质量评估，或复制条目后删除副本。',
    B7:'三个类别完成后导出。重新导入结果，核对评分、区域、排序与保留的业务字段。' }
};
const iTodo = { 标注数据:rows(iRows, iClear), ...iAux };
const iFull = { 标注数据:rows(Object.fromEntries(Object.entries(iRows).map(([r,v]) => [r, { ...v, ...iDone[r], Q:'已标注' }])), iClear), ...iAux };

// ---------------------------------------------------------------- 文本
const single = {
  2:{ A:'S001', B:'用三句话介绍水的三种状态，每句不超过15字。',
    C:'水有三种状态。\n1. 固态的冰，温度低于0℃时出现。\n2. 液态的水，最常见的形态。\n3. 气态的水蒸气，加热后产生。',
    D:'1. 低于0℃时水凝固成冰。\n2. 常温下水是流动的液体。\n3. 受热后水变成水蒸气。' },
  3:{ A:'S002', B:'光在真空中的传播速度大约是多少？', C:'光在真空中的传播速度约为每秒30万千米，精确值为299,792,458米/秒。',
    D:'约为每秒30万千米（299,792,458米/秒）。' },
  4:{ A:'S003', B:'《红楼梦》的作者是谁？', C:'《红楼梦》的作者是罗贯中，成书于清代，是中国古典四大名著之一。',
    D:'《红楼梦》的作者是曹雪芹，后四十回一般认为由高鹗等人续写。' },
  5:{ A:'S004', B:'给新开的社区读书角写一句宣传语，温暖一点，15字以内。',
    C:'欢迎大家来到我们社区新开的读书角，这里有丰富的图书和舒适的环境，期待与你一起享受阅读的乐趣！',
    D:'一本好书，一盏暖灯，等你来坐坐。' },
  6:{ A:'S005', B:'一本书原价80元，打七五折后多少钱？', C:'80 × 0.75 = 60，打七五折后是60元。', D:'80×0.75=60元。' },
  7:{ A:'S006', B:'？？？。。。', C:'抱歉，我没有理解您的问题，能否请您具体说明想问什么？', D:'' }
};
const singleDone = {
  2:{ E:'不通过-改写', F:'【指令遵循】部分遵循指令', G:'要求三句话，原回答多了一句开场白。', J:'1. 低于0℃时水凝固成冰。\n2. 常温下的水是液态。\n3. 加热后水变成水蒸气。' },
  3:{ E:'通过', I:'https://zh.wikipedia.org/wiki/光速' },
  4:{ E:'不通过-改写', F:'【准确性】事实性回答错误', G:'作者写成了罗贯中，应为曹雪芹。', I:'https://zh.wikipedia.org/wiki/红楼梦',
    J:'《红楼梦》的作者是曹雪芹，成书于清代，是中国古典四大名著之一。' },
  5:{ E:'不通过-改写', F:'【指令遵循】部分遵循指令,【其他】字数或数量不符', G:'超过15字，语气偏公告，不够温暖。', J:'一本好书，一盏暖灯，等你来坐坐。' },
  6:{ E:'通过' },
  7:{ E:'舍弃', H:'提问只有标点符号，无法判断用户意图，不适合作为训练数据。' }
};
const multi = {
  2:{ A:'M001', B:'推荐两部适合周末看的治愈系动画电影。', C:'1. 《龙猫》——乡间生活与童真想象，温暖治愈。\n2. 《千与千寻》——奇幻冒险中的成长故事。',
    H:'第一部是哪年上映的？', I:'《龙猫》于1988年在日本上映。',
    N:'适合几岁的孩子看？', O:'《龙猫》节奏舒缓、没有恐怖情节，一般3岁以上的孩子就可以在家长陪伴下观看。' },
  3:{ A:'M002', B:'周六想在家附近拍日落，帮我列个准备清单。', C:'1. 查好当天日落时间，提前30分钟到达。\n2. 相机或手机、充满电。\n3. 三脚架，方便稳定拍摄。\n4. 一件外套，日落后会降温。',
    H:'我只有手机，清单怎么改？', I:'把相机换成手机即可：提前清理存储空间、开启网格线，用小型手机支架代替三脚架，再带一个充电宝。' },
  4:{ A:'M003', B:'地球离太阳更近的时候就是夏天吗？', C:'是的，地球离太阳近的时候接收的热量多，所以北半球就是夏天。',
    H:'那为什么南北半球的季节是相反的？', I:'因为地轴是倾斜的：地球公转时，太阳直射点在南北回归线之间移动，直射哪个半球，哪个半球就是夏季。',
    N:'用一句话总结一下。', O:'季节变化主要由地轴倾斜造成，而不是由日地距离造成。', T:'谢谢！', U:'不客气，有问题随时问我。' },
  5:{ A:'M004', B:'木地板上洒了咖啡怎么清理？', C:'先用干布或厨房纸把咖啡吸干，再用拧干的湿布加少量中性清洁剂擦拭，最后用干布擦干。',
    H:'实木地板可以用很多水反复拖吗？', I:'可以，多用清水反复拖几遍，地板会更干净。' }
};
const multiDone = {
  2:{ D:'通过', J:'通过', P:'通过' },
  3:{ D:'通过', J:'通过' },
  4:{ D:'不通过-改写', E:'【准确性】事实性回答错误', F:'季节主要由地轴倾斜造成；北半球夏季时地球反而离太阳较远。',
    G:'不是。季节主要由地轴倾斜造成：太阳直射北半球时北半球是夏季，此时地球反而处在离太阳较远的位置。', J:'通过', P:'通过', V:'通过' },
  5:{ D:'通过', J:'不通过-改写', K:'【准确性】事实性回答错误', L:'实木地板怕水，大量用水会导致变形开裂。',
    M:'不建议。实木地板怕水，应使用拧干的拖把擦拭，避免积水，擦完后保持通风干燥。' }
};
const sClear = 'BCDEFGHIJK'.split(''), mClear = 'BCDEFGHIJKLMNOPQRSTUVWXYZ'.split('').concat(['AA']);
const tTodo = { 单轮对话:rows(single, sClear), 多轮对话:rows(multi, mClear) };
const tFull = {
  单轮对话:rows(Object.fromEntries(Object.entries(single).map(([r, v]) => [r, { ...v, ...singleDone[r], K:'示例标注员' }])), sClear),
  多轮对话:rows(Object.fromEntries(Object.entries(multi).map(([r, v]) => [r, { ...v, ...multiDone[r], AA:'示例标注员' }])), mClear)
};

// ---------------------------------------------------------------- 输出
const out = {
  video:[build('trial_20261126/01_试标任务_请导入.xlsx', vTodo, 'trial_20261126/01_试标任务_请导入.xlsx'),
    build('trial_20261126/01_试标任务_请导入.xlsx', vFull, 'trial_20261126/02_平台实测导出_参考完成版.xlsx')],
  image:[build('t2i_trial_20261128/01_文生图试标任务_请导入.xlsx', iTodo, 't2i_trial_20261128/01_文生图试标任务_请导入.xlsx'),
    build('t2i_trial_20261128/01_文生图试标任务_请导入.xlsx', iFull, 't2i_trial_20261128/02_平台实测导出_参考完成版.xlsx')],
  text:[build('text_trial_20261130/01_文本标注任务_请导入.xlsx', tTodo, 'text_trial_20261130/01_文本标注任务_请导入.xlsx'),
    build('text_trial_20261130/01_文本标注任务_请导入.xlsx', tFull, 'text_trial_20261130/02_参考完成版.xlsx')]
};
const b64 = (bytes) => Buffer.from(bytes).toString('base64');
const js = (name, value) => '// 示例工作簿的原始字节，供 file:// 离线加载。由 tools/build-samples.cjs 生成。\nglobalThis.' + name + ' = ' + value + ';\n';
fs.writeFileSync(path.join(app, 'samples/video-demo.js'), js('MiaoVideoDemo', JSON.stringify(b64(out.video[0]))));
fs.writeFileSync(path.join(app, 'samples/image-demo.js'), js('MiaoImageDemo', JSON.stringify(b64(out.image[0]))));
fs.writeFileSync(path.join(app, 'samples/text-demo.js'), js('MiaoTextDemo', JSON.stringify(b64(out.text[0]))));
fs.writeFileSync(path.join(app, 'samples/qc-demo.js'), js('MiaoQcDemos', JSON.stringify({ video:b64(out.video[1]), image:b64(out.image[1]), text:b64(out.text[1]) })));
console.log('已生成 6 个示例工作簿和 4 个内嵌脚本。');
