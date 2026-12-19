---
name: weekly-skill
description: 从实际论文和演示工单生成、局部修订或迁移可编辑学术 PPTX。适用于有固定受众、页数、时长、真实模板、逐页证据与 PDF 交付要求的科研汇报。Use for native academic slides, in-place edits, template adaptation and slide-level evidence checks.
---

# Academic Slide Ledger · 3.0

直接完成当前工单，交付真实文件。语言、命名、格式和限制以本次原始输入为准。不要用示例替代正式材料。优先复用下列命令，把注意力留给科学内容、布局和复核。脚本路径以安装处为准，参数见 [操作手册](GUIDE.md)。

**推荐最短路径**　先读 [GUIDE.md 的快速工作流](GUIDE.md#快速工作流)。扫描输入后只编写一份 spec.json。沿用下文的 plan 结构，按需启用事实引用、版面分配与讲述权重。下面命令每次在新目录生成一版，替代后文分步构建和导出命令。先检查草稿，核对实际版式与引文，再运行完整导出。

```sh
cd /app/work
S=/skills/weekly-skill/scripts
python "$S/run.py" spec.json v1 --draft
python "$S/run.py" spec.json v2
# 定制后的真实稿件和配套导出已有时，替代上一条
# python "$S/run.py" spec.json v2 --deck revised.pptx --pdf revised.pdf
```

读取 v2/records/checks.json 中的 errors、review 与 v2/overview-*.png。逐页检查 page-*.png。将核实过的版本按工单整理到 /app/output，含 presentation.pptx、presentation.pdf、plan.json、适用的 records、必要的预览和日志。再按下文最后一节写 result.json。若工具不支持特定模板，保留已有检查点并用当前环境的可用方法完成，不要卡在依赖安装或检查循环。

## 第一轮先定边界

1. 列出 /input 下所有文件，读 case.json、task.md、material.json、artifacts/slide-workorder.json、环境资源表及实际源文件。明确 case_id、输出契约的所有根字段和类型、交付路径、语言、受众决策、时长单位、含封面在内的总页数、模式、锁定范围、必保留项及不确定性要求。若多处说明冲突，优先执行最具体的显式工单，记录取舍。不得凭领域标签补全科学事实。
2. 在 /app/work 操作，保留只读输入。建立 /app/output。预算 64 次请求、900 秒，争取前 1/3 完成取证和版式规划，约一半时保存能重新打开的稿件，最后 1/3 留给导出与修复。尽早写真实 partial 结果，有新增证据再更新。记录实际命令、失败和版本。正式执行无需运行 demo。
3. 先确认运行环境。用 scan 取得尺寸、实际母版和版式编号、占位符 idx、对象 ID、文字、表格、图表、图像签名、备注。只打印需要的片段。渲染模板样页和原稿作参照，核对可用区域、页码、字体、页脚、禁区、角标。若存在多母版，按实际主题匹配。

```sh
mkdir -p /app/work /app/output
cd /app/work
S=/skills/weekly-skill/scripts
python -c 'import collections.abc, pptx, lxml, PIL; print(pptx.__version__)'
python "$S/deck.py" scan /input/artifacts/target-template.pptx template.json
# 仅在提供原稿时执行
python "$S/deck.py" scan /input/artifacts/starting-deck.pptx original.json
```

## 先对齐材料，再写 plan.json

**先设计内在对照**　把工单的必留清单编号，先独立摘录来源事实，再开始压缩。每一项记录“谁、什么条件、相对谁、何种指标、何时、多少、误差、原始定位、不可推断之处”。在纸面上把任意两组的值互换一次，若检查仍会放行，把组名与数值绑定到同一个表格行或独立文本框。对于同段出现多个数值的情况，使用完整短语而非两个独立数字。将 ID 写入 required_evidence，页内 bindings 标出原生对象，claims 给出 statement、locators 和 boundary。图像、公式和未知量通过可见图注或标签引导复核，不给不存在的证据造 ID。

**页序验收**　单看所有标题应能复述研究问题、比较、核心结果、适用边界和下一步。对同一问题，先交代比较基准，再给主效应，随后才放敏感性分析或次要结果。允许重排时让相同条件共享尺度。删掉重复材料前先查全量保留规则。每个有实质结论的页面应能回答“正文哪一处支持、视觉证据在哪、听众不能由此推断什么”。用 uncertainty_visible 指定必须留在页面上的限制原句。讲稿补解释，明确口头转场，不把讲稿全文塞回页面。

- 通读全文、图片、图注、表注、附录和已有备注。PDF 两栏、负号、上标、显著性、图例和脚注要回看原页。将每个必保留事实、图、表、限制与原页对象赋予稳定来源标识。每条主张都写出原始文件、页码/节/图号/面板/行列、原文、该证据支持的断言和不能推出的结论。引用编号沿用原文。材料与原稿不一致时列出双方定位，按工单处理，禁止静默篡改。
- 先用一句话说明听众要判断什么。大纲顺序服务于这个判断，按工单给定的页序分配角色。贯穿研究问题、对照与方法、结果、局限、结论。标题尽量是带条件的结论。实验给出样本、条件、时间窗、效应方向、单位和误差定义。综述把共识和冲突分开。理论写清假设、适用区间和失效条件。相关性不升级为因果。没有误差线不等于误差为零。
- 用一份 plan.json 驱动页面、证据、时长和差异记录。每页一条主张，先放证据再加不超过页面容量的解释。页内用简短定位靠近图或数字，备注写口语讲述、读图指引、限制及过渡。不可用重复标题充当讲稿。按证据复杂度分配秒数，先扣除开场与转场，核对总时长并按实际语言试读。全量保留时先做源→页的覆盖检查，再做页→源的可追溯检查。必须可见的信息不得只藏进备注。
- 逐一复核数字的比较对象、正负号、分母、小数精度、单位、置信区间与 p 值。区分百分比与百分点，重算派生量并给出公式、输入定位和舍入。exact 只填逐字可核对的锚点，派生量另列。缺图不虚构，无法读取的数据不估算。无来源的素材只可标为缺失或未核实。
- 跨页保留标题层级、颜色语义、对齐轴和引用位置。使用真实占位符以继承模板。尽量让主图占据最大连续区域，解释面向需要决策的听众。换行按语义分组。先精简连接语或改用允许的版式，再考虑缩字。检查图例、下标、脚注的可读性。尊重模板的最小字号和页脚禁区。

## 按工单选择构建方式

- create 从目标模板副本建页，替换示例页，保留原版式关系。若工单要求保留示例内容，改用保留页面的工作脚本。
- edit 以原稿为底，先锁定未授权页。按页、对象 ID、唯一原文和单元格定位，只改目标。不要为补齐默认检查擅自改锁定页。跨 run 替换继承起始样式。避免给原格式整体赋值。复杂字段、动画、重排或严格字节保护需求应在副本上精确改 OOXML，保留关系和未改部件。
- adapt 从真实目标模板建页。按叙事角色重新分配原对象到目标槽位或以 pt 指定的安全区域。copy 用于基础对象，refs 记录拆分、重写或合并的来源。手动迁移原备注、链接、公式、图注与来源，核对原始顺序和逐项对应。不要跨包粘贴未重绑定的 rId。模板本身就是交付约束，不能拿近似配色代替母版。
- 可核实数据优先用原生图表及内嵌工作簿，核对系列、类别顺序、轴起点、单位、图例、标签、误差和置信区间。仅位图的图保留原图及标签、比例尺，等比嵌入并说明可编辑范围。不要把整页截图当作 PPTX。特殊图表、合并单元格、公式或混排请用工作目录下的定制代码，仍运行下方审计。

```sh
python "$S/deck.py" build plan.json draft.pptx
python "$S/review.py" check plan.json draft.pptx preflight.json
```

## 真实导出并修复

保留每版文件和修改原因，以工单规定的文件名交付。每轮使用全新导出目录，若缺 LibreOffice，使用环境中其他真实渲染器。打开每一页 PNG，检查标题遮挡、图表裁切、低对比度、替代字体、溢出、单位、页脚和空白。用可用的 pdffonts 核对字体。对 edit 用相同导出器和尺寸比较原稿，定位每一处修改与锁定页变化。修复后重新导出、重新检查，不复用旧 PDF。

```sh
O=/app/output
cp draft.pptx "$O/presentation.pptx"
python "$S/review.py" export "$O/presentation.pptx" render-v1
cp render-v1/presentation.pdf "$O/presentation.pdf"
python "$S/review.py" check plan.json "$O/presentation.pptx" audit.json "$O/presentation.pdf"
# 有原稿且同页对应时执行
# python "$S/review.py" diff original-render render-v1 visual-diff.json
python "$S/records.py" write plan.json audit.json "$O/presentation.pptx" records
```

逐项读 errors 和 review。记录核对结论，处理所有未映射源对象、缺失引文、未授权差异与时间偏差。逐字检查与像素差异只提示位置，不能证明推理正确。修复的是文件本身，切勿只改检查值。对照实际输出再次读取 PPTX、PDF 和备注。

视图核对优先级从高到低为文字被截断或覆盖、数值和单位错误、图例与轴、缺失限定语、模板与层级、细部留白。检查 workbook_cells 是否与源数据及图表缓存三方一致。遇到重叠按对象 ID 修复，先保留字号与模板安全区，改分栏比例或纵向堆叠。锁定区域或有意叠放应记录原因，不要盲目重排。无法复核时说明具体页与对象，避免未经验证的全局成功声明。

## 交付前闭环

把 plan、页级内容与来源、时间、修改与回滚、渲染检查、版本哈希、必要预览和真实运行日志按原契约整理入 /app/output，按要求内嵌或引用 records 中的数据。合并手动核验的证据和例外，避免引用仅在工作目录存在的文件。若限制文件数，整合为要求的字段。写 result.json，保留准确的 case_id 和原 output_contract **全部**根字段及类型。常见字段包括 status、editable_source、export_artifact、content_map、compliance_checks、exceptions。以正式输入为准，不要仅复刻公开样例。区分材料缺失、无法判断和执行失败。未满足项按契约明确 partial 与受影响页，禁止把空白、损坏或未渲染文件写成成功。

```sh
python "$S/records.py" verify /input/case.json /app/output/result.json case_id status editable_source export_artifact content_map compliance_checks exceptions
```

按真实字段调整命令。最后重新解析 JSON，对照契约检查每层类型、枚举、路径、附件及页数总时长。只报告有证据的完成情况。
