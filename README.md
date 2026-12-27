# Word 与 WPS 智能排版 · WorkBuddy 版

适用于中文办公文档的本地技能。可以从会议记录生成可编辑 DOCX，按单位样稿排版，批量整理文件，检查标题分页和多行表头。新建或启用表格排版时，默认将表头、正文文字及数字水平和垂直居中。**个人和组织均可免费使用**。可用于日常商业办公。改编、再分发和转售未获额外许可，详见 [免费使用许可](LICENSE.md)。

当前版本为 **1.2.3**，技能标识为 `smart-docx-layout-cn`。本项目独立维护，与 WorkBuddy、Word 和 WPS 的开发商无隶属关系。

**[免费下载 WorkBuddy 安装包 v1.2.3](https://github.com/zhu-2588/workbuddy-smart-document/raw/refs/heads/main/packages/smart-docx-layout-cn-1.2.3.zip)** · [SHA-256 校验值](packages/smart-docx-layout-cn-1.2.3.zip.sha256)

## 在 WorkBuddy 中使用

1. 下载上方安装包，在 WorkBuddy 的技能管理中本地导入。若客户端只接受目录，先解压，选择内含 SKILL.md 的文件夹。使用仓库源码时，请只导入 [技能目录](skills/smart-docx-layout-cn)。
2. 在有权运行本地脚本的环境中准备 Python，建议 3.12。以下示例在技能目录中运行，使用当前已激活的独立环境。让 WorkBuddy 使用同一解释器。
3. 自检返回 `core: true` 后，打开项目目录并发出下方任一指令。可选项目为 false 时仍可使用基础排版。

```sh
python -m pip install -r requirements.txt
python -B scripts/workbuddy.py --doctor
```

> 把会议纪要整理成 Word 周报，按进展、风险和下周安排分节，缺少的数据标成待确认。

> 只改排版，保留盘点表原文。把表格和两层表头居中，检查“已借”和“跟进事项”有没有挤在一起，另存一份。

> 参照单位样稿，先试排一份，核对通过后再批量处理。分别列出成功和失败的文件。

## 能做哪些检查

| 需求 | 运行条件 | 交付信息 |
| --- | --- | --- |
| 生成、排版、样式学习、批量处理 | 核心依赖 | 新文件路径、结构报告、复核提示 |
| 排版前后核对 | 同源原件和排版副本 | 受保护内容和结构的核对结果 |
| 逐页检查 | 另装 requirements-visual.txt，提供配套 PDF 或本机 LibreOffice | 页数、候选问题、可选预览 |
| 多智能体接入 | JSON 入口，或另装 requirements-mcp.txt | 六个工具、请求编号、可区分的错误状态 |

使用 LibreOffice 时将 `SMART_DOCUMENT_SOFFICE` 指向可信的程序绝对路径。若需要特定 Word 或 WPS 版本的打印效果，请用该版本导出 PDF 后配对检查。不同软件和字体可能改变分页。自动检查无法替代人工审阅。

脚本在本地运行，无需模型密钥。宿主智能体如何处理上传的材料取决于其设置。每个客户使用单独的受控目录，避免把真实文件、预览、令牌或日志提交到仓库或公开问题区。

详见 [智能体接入](skills/smart-docx-layout-cn/references/integration.md)、[分页与视觉检查](skills/smart-docx-layout-cn/references/quality.md)、[文档语法与预设](skills/smart-docx-layout-cn/references/usage.md)。

## 维护与验证

以下命令在仓库根目录运行。测试覆盖中文路径、原文保护、并发输出、跨页合并和 MCP 调用。配置了本地渲染器时还会运行实际渲染检查。

```sh
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
python tools/package.py
skillhub publish dist/smart-docx-layout-cn-1.2.3.zip --host https://api.skillhub.cn --dry-run
```

打包工具校验两套元数据、版本和许可，只从指定清单生成 ZIP 和 SHA-256 文件。发布时只上传 ZIP。预检不会提交审核。维护者可参考 [SkillHub 发布说明](https://skillhub.cn/ai/release.md) 与 [WorkBuddy 技能结构](https://open.workbuddy.cn/docs/skill)。
