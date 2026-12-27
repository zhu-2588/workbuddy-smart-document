# 智能分页、复杂表格与视觉质检 · 1.2.3

## 选择流程

1. 排已有 DOCX 时先用 check 核对结构，用 format 处理副本。表格含布局用途、修订或不规则网格时先确认范围。默认保留原表。需要统一表格时使用 tables，明确表头行数时传 header_rows。
2. 需要全表居中时，逐表查看 table_centering。table_centered 应为 true，horizontal 和 vertical 都应等于 text_cells。它只统计直接写入居中属性的非空文本单元格，合并区域只计一次。样式继承、特殊内容和缩进仍需看实际页面。再查看 pagination、table_layouts 和 warnings。它们说明写入的规则和识别到的风险，页数以实际渲染为准。
3. 用 visual 独立检查交付文件。若纵向分组跨页，单份 create、format 可选 balance_groups，输出到新路径并再验收。对客户指定软件导出的 PDF 只做核对，不能据此直接修改原件。
4. 不同引擎可能有分页差异。需要对应 Word 或 WPS 版本的打印效果时，用该软件导出的最新 PDF 再检。人工复核表头、分页、内容可见性和签章。

## 调用示例

下面三条独立请求使用 JSON 入口。MCP 工具名称为 document_create、document_format、document_visual，只传 arguments 中的字段。表头第二行位于 Markdown 分隔线后。若正文包含标记原文，不启用 merge_cells。

```jsonl
{"action":"create","arguments":{"content":"# 月度汇总\n| 书区 | 册数 | [[left]] |\n| --- | --- | --- |\n| [[up]] | 应有 | 在架 |\n| 文学 | 42 | 37 |","output":"jobs/01/初稿.docx","merge_cells":true,"header_rows":2}}
{"action":"format","arguments":{"source":"jobs/01/初稿.docx","output":"jobs/01/成稿.docx","tables":true,"balance_groups":true}}
{"action":"visual","arguments":{"source":"jobs/01/成稿.docx"}}
```

命令行示例使用已配置的独立 Python 环境，路径相对于当前目录。

```sh
python scripts/document.py create 报告.md 生成.docx --profile business --header-rows 2 --merge-cells --balance-groups
python scripts/document.py format 输入.docx 输出.docx --tables --report 结构.json
python scripts/document.py visual 输出.docx --report 检查.json
python scripts/document.py visual 输出.docx --pdf 目标软件导出.pdf --previews 新预览目录 --report 打印检查.json
```

## 分页与表格规则

- 默认使用原生段落约束，处理标题与下文、简短引导段、署名与日期、相邻图题及表题。保留原有分节和显式分页。basic_flow 为 true 时关闭增强段落处理，仍保留基本样式。Word、WPS 与 LibreOffice 对约束的实现可能不同。
- 表头行数 header_rows 范围 0 至 8，0 表示无表头。它会开启表格处理，适用于当前文件或批次中的所有主表。未指定时沿用已有连续表头或首行，并尝试延伸至纵向合并结束。不同表格的表头不同时，优先使用各表已有的重复表头设置。
- 新稿中 [[left]] 与左侧单元格合并，[[up]] 与上方单元格合并，标记必须单独占一格。合并区域必须是矩形，不能穿过表头与数据区的分界。仅 create 支持 merge_cells。已有表格直接读取横向跨度和纵向延续关系。
- 表格在所在节的单栏版心内居中，必要时按比例缩窄。各级表头、文字、数字及合并单元格默认水平和垂直居中。普通办公、商务和学术预设左右页边距均为 26 毫米。公文、指定样稿或保留页面设置时按实际版心居中。新表单元格左右各留 6 磅。自定义样式中的 roles.cell.align 可覆盖数据区的水平对齐。numeric_columns 只记录数字列位置。
- 对一般文字行，把固定高度转为最小高度。估算文字高度超过版心高度的 62% 时允许跨页。短纵向行组尝试保持同页。kept_groups 代表设置了约束的组数。含图片、极窄列、分栏或不规则网格时可能保留原宽度。嵌套、浮动及部分特殊表格跳过并报告。
- balance_groups 需要配置本地 LibreOffice 和视觉依赖。优先使用普通分页。当检测到纵向合并行组被截断且前方有至少五行可定位数据时，各表最多试调一个位置，对前方行的段落合计增加不超过 6 磅间距，再渲染一次。只在原文核对通过、问题集合严格缩小、页数未增加且文字与行定位覆盖未退化时采用副本。其余情况保留初排结果，查看 balance.applied、state 和 reason。批量任务逐份筛选后再对有需要的单稿调用。

## 视觉模块的安装与边界

核心命令支持 Python 3.10+。本版视觉依赖使用 Python 3.11+，在执行脚本的同一环境运行 `python -m pip install -r requirements-visual.txt`。MCP 另装 requirements-mcp.txt。渲染使用宿主提供的 [LibreOffice 命令行](https://help.libreoffice.org/latest/en-US/text/shared/guide/start_parameters.html)，将 SMART_DOCUMENT_SOFFICE 设为受信任的绝对路径，例如 Windows 的 program/soffice.com，或在宿主 PATH 中提供 soffice。MCP 需由客户端传递该环境变量。也可传入 pdf 使用目标软件的导出文件，无需 LibreOffice。

每次渲染使用独立临时目录及用户配置。宏、数字签名、部分外部引用和嵌入对象会阻止自动处理。对来自外部的文件，应在宿主侧设置无网、低权限、分客户的隔离环境，控制 CPU、内存和磁盘，并限制并发。不要将未审查的渲染器放在工作目录或 PATH。PDFium 在单独进程中运行，单次最多 100 页、64 MiB PDF。单轮转换超时 95 秒，分析超时 120 秒。宿主另设总超时和清理策略。

- status 为 ok 后仍需查看 visual.state。clear 表示自动规则未命中，review 表示有候选问题，unavailable 表示未能完成检查。后者对应 status=error。NO_RENDERER、MISSING_VISUAL_DEPS、RENDER_FAILED、EXTERNAL_CONTENT、PDF_MISMATCH、PDF_LIMIT、PAGE_LIMIT 和 TIMEOUT 需按原因处理，不得降级成检查通过。
- issues 记录页码和问题码。检查正文空白、稀疏页、纸边墨迹、疑似替代字符、文字覆盖、标题落单、落款分离、跨页行组和表头文字。抽样检查最多 80 段或行标识，配套 PDF 匹配率低于 60% 或没有可核对样本时拒绝配对。文字匹配不能证明版本相同。扫描件、复杂图形、重复行名以及字体替换可能误判或漏检。行标识最多分析 1000 行，表头按文字是否出现判断。请结合 located_rows、header_pages 与实际页面复核。没有可靠标识时不能断言行组完整。
- 默认只返回指标，previews 可选，须为不存在的项目子目录。逐页 PNG 会显示完整内容，只在有权保存预览时启用。临时工作目录在正常返回后清理。
