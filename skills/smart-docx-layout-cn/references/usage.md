# 运行说明

## 脚本入口

Python 3.10+，python-docx 1.2 和 lxml。使用已安装依赖的 Python。下例适用于 PowerShell，假设当前目录包含解压后的 smart-docx-layout-cn 子目录。受信任的本地命令行具有当前账户文件权限，外部智能体使用 [受限接口](integration.md)。

```powershell
$py = "python"
$skill = (Resolve-Path ./smart-docx-layout-cn).Path
$cli = "$skill/scripts/document.py"
& $py -B $cli create 稿件.md 报告.docx --profile business
& $py -B $cli check 原文.docx --outline
& $py -B $cli format 原文.docx 排版稿.docx --template 样稿.docx --tables --report 检查.json
& $py -B $cli check 排版稿.docx --against 原文.docx
& $py -B $cli learn 样稿.docx "profiles/单位会议-v1.json"
& $py -B $cli batch 待排版 成稿 --profile "profiles/单位会议-v1.json" --report 清单.json
```

输出路径须空闲。退出码 0 表示成功，1 表示批次内有失败，2 表示本次操作出错。batch 只遍历输入目录本层 DOCX，跳过 Word 锁定文件，不覆盖已有输出。--outline 会显示段首文字，含敏感信息时勿公开报告。

## 创建文档

每个非空行对应一个段落。TXT 保留行内空格。Markdown 只支持下列轻量语法，复杂格式用 python-docx 补充。

```markdown
# 工作安排
## 一、重点任务
### （一）资料归档
请在**本周内**核实清单。

| 项目 | 负责人 |
| --- | --- |
| 档案核查 | 待确认 |

- 检查附件
- 核对签收记录

[署名] 综合办公室
[日期] 2026年5月6日
```

- 单个 # 是文档标题，## 至 ###### 是一至五级标题。段首 [正文] 可显式指定普通段落。单独一行 [PAGE] 分页，[TOC] 插入可更新的目录域。域未刷新前仅显示提示文字。
- --title 添加独立标题，稿件中已有主标题时省略。--no-title 关闭短首段标题推断。--no-pages 取消新增页码。
- --images 允许将稿件目录内的本地 PNG 或 JPEG 以 `![图1 场地示意](示意.png)` 的独立行嵌入，等比缩小到版心内。先确认文件属于本次材料。
- 表格要求标准竖线和至少三个连字符的分隔行，不支持嵌套或单元格内竖线。默认居中全部表格文字和数字。合并标记、多行表头和实际渲染检查见 [分页与视觉质检](quality.md)。

## 现有 DOCX

- format 默认只重排主文档的普通非空段落和单节页面。不添加或删除页码。保留空段、编号列表、图片段、域标记段和特殊字符样式。文本框、页眉页脚、控件内部、脚注和嵌套表格不做统一排版。多节文件保留各节页面。--keep-page 保留原始单节页面，横版或自定义纸张时优先使用。
- --tables 按原有连续表头或默认首行推断，保留常规横纵合并，必要时缩窄。无表头可指定 --header-rows 0。用于页面布局的表格建议不启用表格处理。
- check --outline 使用从 1 起的正文段号，空段也占序号。format --roles 读取 UTF-8 JSON，例如 `{"1":"body","3":"h1","6":"skip","10":"sign"}`。可用 title、body、h1 至 h5、caption、sign、date、skip。跳过的段落仍会随页面尺寸变化重新分页。
- 核对保留正文内的文字、空白、段落顺序、表格内容、域指令、超链接、图片引用等，忽略支持的排版属性。主 XML 之外的包部件按解压后字节比较。校验不证明所有内容均可见，不代替逐页检查。
- 格式副本保留原有批注、修订及元数据，不用于脱敏。含宏、数字签名、限制编辑或加密的源文件需使用获准编辑的普通副本。

## 配置

office 为中文办公，business 为蓝绿色商务，academic 为论文基础版，official 为公文基础版。--profile 也可传入 JSON 路径。learn 使用首节纸张和页边距，以每段较长文本片段及可解析的继承样式为样本，取各角色常见属性。首张表格首行按表头抽样。查看 samples 核实样本量。主题字体、字符缩进、颜色变体、页面网格和复杂浮动布局可能需手动调整。用 --profile 选择未采样角色的回退样式。

可编辑局部配置，page 的尺寸和边距用毫米，pt、indent、before、after 和固定行距用磅。multiple 为 true 时 line 为倍数。颜色使用六位 RGB。双色表头需同时调整 head.color 和 header_fill。

```json
{"version":1,"base":"office","page":{"left":28,"right":26},"roles":{"body":{"font":"仿宋","pt":16,"line":29,"indent":32,"multiple":false}}}
```

公文基础版参考[国家标准信息](https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=F3CC9BEF482524C895FDA7A08BB4A70E)和[公开排版说明](https://www.yueyang.gov.cn/web/xxgkml/2574/2617/4211/4212/content_292482.html)。采用 A4、上 37 下 35 左 28 右 26 毫米、仿宋 16 磅、固定 29 磅行距。标题默认宋体加粗，页码默认居中。正式发文按实际字体和单位模板核对小标宋、行字数、版头、版记、用印位置及奇偶页码。

## 原生格式与预览

跨平台分发包不提供评估版渲染器。可使用宿主已授权的本地软件进行预览和最终分页核对。

DOCX 为默认交付格式。用户指定 DOC、WPS 或 PDF 时，检查本机是否可使用相应软件。可用时用目标软件的另存为或导出功能在独立路径转换，保留原文件，关闭宏与外部链接更新，核对转换后页数和版式。没有目标软件时明确限制。不能仅改扩展名，也不要声称生成了未创建的格式。可用本地文档渲染器时将预览临时存放，逐页检查，记下渲染引擎和未验证项。
