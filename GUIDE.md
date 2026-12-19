# 操作手册

## 环境与复现

作者提供的四个脚本均为 Python 源文件，无需网络服务、个人配置或私有素材。建议 Python 3.10–3.12。测试环境为 Python 3.12、python-pptx 1.0.2、Pillow、lxml 与 XlsxWriter。安装时使用可写虚拟环境。已有兼容环境可直接运行。PDF 提取优先使用可选的 PyMuPDF，再尝试 Poppler 的 pdftotext 或 pypdf。自动导出需要 LibreOffice 的 libreoffice 或 soffice，生成预览需要 pdftoppm 或 PyMuPDF。也可用 PowerPoint 手动导出 PDF 后检查。Office 应用和第三方依赖未随作品分发。

```sh
python -m pip install python-pptx==1.0.2 'pypdf>=4'
python scripts/demo.py practice
cd practice
python ../scripts/deck.py scan target.pptx inventory.json
python ../scripts/deck.py build create.json replay.pptx
python ../scripts/review.py export replay.pptx render
python ../scripts/review.py check create.json replay.pptx audit.json render/replay.pdf
python ../scripts/records.py write create.json audit.json replay.pptx records
```

practice 必须是新目录。demo 只用程序生成合成材料，包含新建、局部编辑、转版、故障注入与断言。它还写入专门做负例的 tampered.pptx。勿把练习结果交作实际案例。操作前读清单并保持所有输入只读。所有命令以当前工作目录解析相对路径。脚本返回非零时先看 traceback 或 audit.json，不要跳过失败。

## 最小输入与示意输出

以下是教学示例。假设当前目录有 target.pptx，已查到第 0 套母版的版式 1 有标题 0、正文 1。先读原材料，保留实际的来源定位。将下面内容保存为 plan.json：

```json
{
  "mode": "create", "template": "target.pptx", "count": 1, "seconds": 20, "exact_time": true,
  "slides": [{
    "page": 1, "layout": [0,1], "seconds": 20, "role": "result",
    "claim": "甲组观察到的返回率为 17%", "uncertainty": "无样本量，不能估计精度",
    "sources": [{"locator": "示例记录第 1 行", "quote": "甲组返回率 17%", "exact": ["17%"]}],
    "must_show": ["17%"], "notes": "请注意这是描述性结果。由于分母未知，我们无法判断估计精度。下一步需调取原始人数。",
    "items": [{"slot": 0, "text": "甲组观察到的返回率为 17%"},
              {"slot": 1, "text": "样本量未报告，结果仅作描述。\n来源　示例记录第 1 行"}]
  }]
}
```

运行 `python scripts/deck.py build plan.json demo.pptx` 及 `python scripts/review.py check plan.json demo.pptx audit.json`。预期得到一页带备注的可编辑 PPTX 和记录 20 秒的 JSON。未附原文提取文件和 PDF 时报告会要求人工核对引文及补做导出。最短可直接运行的完整示例见上述 demo。

## 参数速查

- mode 取 create、edit、adapt。template 和 starting 为实际 PPTX 路径。create 需要前者，adapt 需要两者，edit 以 starting 为底，可给 template 作比较。编辑模式保留页数和顺序。不要将非指定样稿当作模板。模板含自定义放映、节或指向被删样页的跳转时，另行修复并验证相应关系。
- count 为工单总页数。没有内置固定页数。seconds 为秒数上限，要求刚好时加 exact_time。slides 必须按 1 起始连续页号。每页写 page、role、claim、seconds、sources、must_show、notes，特殊情况如锁定页保留已有备注。可加 reason、transition、uncertainty、checks。sources 每项至少有 locator，可加 quote、excerpt_file、exact、支持范围和推导式。excerpt_file 指向从该页真实提取的 UTF-8 文本，不能自己编写一份重复引文。exact 是逐字锚点数组，must_show 是应在幻灯片和导出件中可见的文字数组。图表缓存数值和百分比格式可能不同，人工对照显示值和数据。
- layout 为从 0 开始的 [母版序号,版式序号]。items 每项指定 slot 或 box 之一。slot 是真实 idx，非形状 ID。box 是从左上开始的 [x,y,宽,高]，单位 pt，1 英寸等于 72 pt。文字槽保留占位符，非文本对象按槽位矩形新建，若要求保留图片专用占位符关系需另用 insert_picture 并核对裁切。非模板文本可给 pt。正文允许字符串或段落数组，例如 `[{"text":"结果","bold":true},{"text":"条件","level":1}]`。
- 每个对象仅选一种内容。表格为 `"table":[["列名","数值"],["A","17%"]]`。图片为 `"image":"fig2.png"`，等比内接。图表为 `"chart":{"kind":"column","categories":["甲","乙"],"series":[["返回率",[0.17,0.23]]],"format":"0%","min":0,"labels":true}`。支持 column、bar、line、pie。只用可核实的真实数据。可选 name 为新建对象命名。
- 迁移单个对象用 `{"copy":[2,4],"box":[40,120,550,280]}`，即原第 2 页的对象 ID 4。copy 适用于普通文字、位图、简单表格与单坐标系基础类别图。按目标版式重排，不自动保留局部字体、裁切、链接、注释或动画。图表用 chart_options 明确 format、min/max、labels 等，核对单位和数据表。复杂对象应单独编写工作脚本。合并多项内容时在页上用 `"refs":[[2,4],[3,5]]` 标明来源。verbatim 为 true 会抽查对应页文本、图片哈希、数据是否仍在，语义和原备注另查。
- 局部修改用 `"edits":[{"id":4,"before":"旧词","after":"新词"},{"id":6,"cell":[1,0],"before":"甲","after":"甲组"}]`。cell 为零起始行、列。每个匹配必须在一个段落内唯一。对不用修改的页写 locked 为 true 且省略 notes、items 和 edits。额外允许改变的对象 ID 列在 allow_ids，仍需逐项解释。未写 notes 表示 edit 沿用原备注。不要让脚本重建含关键复杂对象的受保护页面。
- `review.py preview path.pdf fresh-dir` 逐页栅格化。相同工具及参数渲染后执行 `review.py diff before-dir after-dir visual.json`，逐页给出 changed_pixels 和像素变化包围盒。重排或页数改变时需先按映射对齐。抗锯齿与字体替换也会产生差异，不能据此自动断言误改。
- `review.py check PLAN PPTX REPORT [PDF]` 写出页数、时间、源定位反向索引、原始对象映射、部件哈希差异、对象前后值、错误和复核项。只检查直接的包内关系、可读对象与文字。不会证明引文语义、图表轴范围、嵌入工作簿正确或页面无重叠。对照实际预览和原数据复核。
- `records.py write PLAN REPORT PPTX DIR` 依实际备注和对象生成内容、时间、版本变化和检查记录。必须复用同一版 PLAN 和 PPTX。修改后重跑。输出不是平台最终结果，需依原契约填入 result.json。`records.py verify CASE RESULT [字段名...]` 检查标识、指定根键及简单文件路径，复杂契约必须另查。不要照搬示例字段覆盖真实要求。
