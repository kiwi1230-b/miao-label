# 大脸喵数据引擎

页面使用 classic script，按入口的顺序加载 fflate、xml.js、workbook.js、fields.js、tags.js、project.js、storage.js。数据接口挂在全局 MiaoCore 上。除存储接口外，其余函数可在 Node 的 vm 中调用，测试入口为 app/tests/roundtrip.cjs。

## 工作簿和字段

| 函数 | 用途 |
| --- | --- |
| readWorkbook(bytes, name) | 读取 .xlsx，接受 ArrayBuffer 或 Uint8Array。返回 Workbook。 |
| headerColumns(sheet, row) | 读取指定行的非空表头，返回列字母和显示名。 |
| detectWorkbook(workbook, forceType?) | 自动判断项目类型、数据表、表头和字段。可显式指定 video、image 或 text。 |
| mapColumns(sheet, header, type) | 针对指定表头重算字段。 |
| missingFields(workbook, config, mapping) | 返回当前任务缺少的必要字段。元素含 role、turn、label。 |
| sourceRows(workbook, mapping) | 返回原表中的任务行号。 |
| dropdown(workbook, sheet, column, row, exact?) | 读取原表序列下拉。支持直接列表、区域、命名区域和 x14。exact 默认为 true，指定 false 可查起始行之后的规则。 |
| auxiliaryRows(workbook, path) | 按行读取规则表、素材表等辅助表，返回 row 和 cells。 |
| exportWorkbook(workbook, patches, addedRows) | 生成导出字节。按坐标替换单元格、追加新行，必要时扩大修改工作表的使用范围。 |

Workbook 包含 name、原始 bytes、ZIP 的 parts、sheets 和 names。每张 Sheet 有 name、path、state、rows、cells 和 validations。rows 是以行号索引的 Map，cells 是以 A1 地址索引的 Map。单元格包含 value、type、formula、link，value 为原表读取的字符串。行号和列号从 1 起算。

Config 包含 type、confident、mappings 和 auxiliary。每个 Mapping 包含工作表 path、表头行 header、fields 和 turnFields。fields 把语义名映射到列字母，例如 video → B。文本项目用 turnFields[轮次] 映射每轮的 prompt、response、verdict、rewrite 等字段。auxiliary 保存 rules、tags、media、index、notes 对应的工作表路径。

## 项目和标注

| 函数 | 用途 |
| --- | --- |
| newProject(id, name, config, demo?) | 创建本机项目记录。导入器额外记录 fileName。 |
| taskList(workbook, project) | 以 { path, row } 返回原条目和已追加条目。 |
| mapFor(project, task)、columnFor(project, task, role, turn?) | 获取该条目的映射或字段列。 |
| readField(workbook, project, task, role, turn?) | 依次读补丁、追加记录、原表。 |
| canWrite(workbook, project, task, role, turn?) | 检查字段映射、公式、受保护工作表和合并单元格。 |
| patchField(workbook, project, task, role, value, turn?) | 将改动写进调用者传入的 project.patches。恢复原值时移除对应补丁。 |
| draftForVideo(workbook, project, task) | 获取视频表单对象，含 kind、scope、起止时间、标签数组等。 |
| validateVideo(workbook, project, task, draft, duration?) | 返回校验问题，每项含 role 和 message。时长单位为秒。 |
| nextAnnotation(workbook, project, source, kind) | 为当前视频生成待追加记录。kind 使用 description、qa 或 event。 |
| saveVideo(workbook, project, task, draft, settings?) | 返回 { project, errors }。可传 duration、seconds、added、customTags。成功时返回新项目，原项目可继续使用。 |
| progress(workbook, project)、summarize(workbook, project) | 读取条目、未完成项、总数和完成数，或更新项目统计。 |
| changeSummary(project) | 读取原单元格改动、追加行、标签增删数和自定义标签数。 |

补丁以“工作表路径!单元格地址”为键，每项含 path、address、role、turn、original、value。数值字段可直接传数字。追加记录为 { path, row, cells, styleRow }，cells 以列字母为键。进度以“工作表路径!行号”为键，值为 { at, seconds }。已导入工作簿的“已标注”等状态也计入完成进度。

## 标签和存储

- tagTree(workbook, config, project?, mapping?, row?, turn?) 返回 roots、flat、style 和 delimiter。节点含 name、path、depth、value、children、note、custom 和 selectable。
- newTag(tree, parentPath, name) 校验并生成待保存的 { path, value }。调用者将该记录加入 project.customTags。新标签的勾选结果随标注单元格写回，标签体系表和原有数据验证部件按原工作簿保留。
- MiaoCore.storage.list()、load(id) 列举项目或读取 { project, bytes }，其中 bytes 为 Blob。
- storage.create(project, bytes) 原子写入项目和原始工作簿。storage.save(project) 检查 revision 并提交项目更新。工作簿原字节单独存放。
- storage.getMedia(id, reference)、putMedia(id, reference, file) 读取或保存用户为本项目选定的本地视频。

工作簿内的公式、原有验证区域和其他 ZIP 部件按原内容保留。追加行在底部普通数据区，已有验证规则、筛选范围和 Excel 表格结构保留原坐标。动态公式生成的下拉需要 Excel 求值，当前可解析的下拉来源包括字面列表、区域和命名区域。

## 文生图与文本（core/annotate.js）

| 函数 | 用途 |
| --- | --- |
| imageList、groupOf、groupImages | 本条图片、同提示词的所有条目、同组图片（按文件名排序编为 A、B、C）。 |
| draftForImage、validateImage、saveImage | 文生图草稿、校验（低于 5 分须写缺失；3 分及以下或有框须写缺陷说明；反推不少于 15 字；排序须含全部图片）、保存。保存排序时最佳图片自动取第一名。 |
| parseRegions、formatRegions | 缺陷区域与 “x,y,宽,高; …” 文本互转（百分比）。 |
| turnsOf、draftForTurn、validateTurn、saveText | 文本对话的轮次、每轮草稿、校验（不通过须选错误类型并改写且不同于原回答；舍弃须写原因）、保存。全部轮次合格时该对话记为完成。 |
| diffText | 逐字比较，返回 same / add / del 片段，用于改写对比。 |

文本表没有“标注状态”列时，每一轮都有合格审核结果即视为完成。

## 质检（core/qc.js，挂在 MiaoCore.qc）

| 函数 | 用途 |
| --- | --- |
| sample(workbook, project, settings) | 抽样。settings：mode（ratio / count / all）、value、seed、onlyDone、stratify。同一 seed 结果相同。 |
| startBatch | 生成 project.qc = { batch, keys, verdicts, edits }。 |
| qcEdit | 质检员修改字段，写入补丁并记录修改前后；已判定的条目判定失效。 |
| judge | 判定：pass / fixed / reject。改过内容的通过自动记为 fixed；驳回须有问题类型和意见。 |
| report | 合格率、修改率、按类型统计、问题分布。 |
| exportQc(workbook, project, { markReject }) | 原表写回质检修改与质检列，追加“质检记录”“质检汇总”两张表。 |
