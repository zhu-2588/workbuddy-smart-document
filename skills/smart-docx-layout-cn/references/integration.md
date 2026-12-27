# 智能体接入指南 · 1.2.3

同一套文档引擎提供三种接入方式。宿主负责理解需求、组织文字和提供授权的文件。文档引擎不调用模型，不需要模型密钥。工具只处理本机可访问的文件。

| 平台具备的能力 | 推荐方式 |
| --- | --- |
| 能读取 [Agent Skills](https://agentskills.io/specification) 并执行脚本 | 将整个 smart-docx-layout-cn 目录放到宿主技能目录，按 SKILL.md 调用 |
| 能启动本地 MCP stdio 子进程 | 注册 scripts/mcp_server.py，由客户端发现六个工具 |
| 能调用命令行或运行 Python 工作流 | 在标准输入传 JSON 给 scripts/agent.py |
| 只接受 HTTP 或只提供聊天窗口 | 需要另行提供已鉴权的服务或平台适配器，本包没有公网服务 |

## 安装与自检

使用独立 Python 3.10+ 环境。以下在解压后的 smart-docx-layout-cn 目录运行。激活环境后用 python 指代该环境的解释器。依赖安装需要软件源或本地依赖仓库，文档处理可离线运行。

```sh
python -m venv .venv
```

PowerShell 用 `./.venv/Scripts/Activate.ps1`，macOS 或 Linux 用 `. .venv/bin/activate`。安装 MCP 版会同时安装核心依赖。只使用 JSON 或 CLI 时将 requirements-mcp.txt 换为 requirements.txt。

```sh
python -m pip install -r requirements-mcp.txt
python -m pip check
python -B scripts/agent.py --schema
```

## 注册本地 MCP 服务

可选视觉模块需要 Python 3.11+ 和额外依赖，安装及状态处理见 [分页与视觉质检](quality.md)。服务进程使用同一环境。原五个工具维持 API 版本 1。单独调用视觉工具时，宿主应允许渲染及 PDF 检查所需的时间。分组复排可能运行两轮。多客户分开部署。

在客户端添加 stdio 服务，使用绝对路径，不依赖客户端当前目录。以下为支持 mcpServers 形式的客户端配置示意，三个路径都要替换。项目工作区需提前创建。不同客户端的配置位置和外层字段以各自实现为准。

```json
{
  "mcpServers": {
    "smart-docx-layout-cn": {
      "command": "D:/tools/smart-docx-layout-cn/.venv/Scripts/python.exe",
      "args": ["-B","D:/tools/smart-docx-layout-cn/scripts/mcp_server.py","--root","D:/jobs/customer-a"]
    }
  }
}
```

连接后执行工具发现。MCP 调用只传 arguments 内部字段。接口同时返回文本形式的 JSON 和 structuredContent。error 或 partial 对应 isError 为 true，批次中已成功的文件仍保留。

| MCP 名称 | JSON action | 使用场景 |
| --- | --- | --- |
| document_create | create | 传 content 或 source 之一及 output，生成可编辑文档 |
| document_format | format | 从 source 排版到 output，自动核对原件 |
| document_learn | learn | 从 source 学习版式，output 为 JSON |
| document_batch | batch | 从 source 目录批量排版至独立的 output 目录 |
| document_check | check | 结构检查，可传 against 指定原件 |
| document_visual | visual | 逐页检查 source 指定的 DOCX，可传配套 pdf 或预览目录 previews |

## JSON 调用及协作示例

宿主启动 `python -B scripts/agent.py --root 工作目录`，通过标准输入发送一份 UTF-8 JSON，关闭输入后从标准输出读取结果。每次启动只收一条请求。参数定义通过 --schema 获取。传递参数时将固定命令与 JSON 分开，避免把正文拼入 shell 命令。

以下四条分别交给撰稿、模板、排版和核对智能体。假设工作区已有 references/单位样稿.docx。前两条可以并行，第三条要等两份输入都完成。最后一条核对的是排版前后的同源文件。

```jsonl
{"action":"create","arguments":{"content":"# 季度工作计划\n## 一、资料整理\n周五前完成归档。","output":"jobs/001/原稿.docx"}}
{"action":"learn","arguments":{"source":"references/单位样稿.docx","output":"profiles/单位-v1.json"}}
{"action":"format","arguments":{"source":"jobs/001/原稿.docx","profile":"profiles/单位-v1.json","output":"jobs/001/成稿.docx","tables":true}}
{"action":"check","arguments":{"source":"jobs/001/成稿.docx","against":"jobs/001/原稿.docx"}}
```

快速验证可只发送第一条。正常结果包含 status、action、request_id、api_version、version。成功生成后从 output 取得相对路径，检查 warnings 列表。content_verified 为 true 表示同源文件的受保护结构一致，不能用于证明排版与目标软件渲染效果相同。outline 默认关闭，启用后会返回部分原文。图片嵌入仅通过受信任的本地 CLI 使用。

- ok 对应退出码 0。partial 对应 1，查看 items，单独重试失败文件。error 对应 2，检查 code 和 message。
- INVALID_REQUEST、INVALID_INPUT、INVALID_PATH 表示参数问题。NOT_FOUND、ACCESS_DENIED 指示输入或权限问题。CONFLICT 表示输出重名。LIMIT 表示输入超限。PROCESSING_FAILED 或单项 FILE_FAILED 需检查文档有效性和比对结果。
- 传输中断后先确认预期文件是否已生成，重试不会覆盖已有成稿。request_id 用于关联返回记录，不提供持久队列或自动去重。
- 路径使用项目内相对路径，拒绝上级跳转、绝对路径和链接。不要使用磁盘根目录、用户主目录或共享的客户资料总目录。批次最多 100 份，DOCX 最大 64 MiB，解压最大 256 MiB、5000 个部件，文本和 JSON 文件最大 4 MiB。内联正文最多 100 万字符，JSON 命令行请求最大 4 MiB。
- 一个 MCP 进程同时处理最多两次工具调用。并行任务使用不同任务目录。要求输出所在的本地文件系统支持 Windows 同卷重命名或 POSIX 硬链接。只在完成保存和检查后发布文档。
- 工作区由可信宿主管理，禁止不可信进程在执行期间改动输入或目录链接。外部租户需在宿主侧分进程、分账户或容器隔离，限制内存、磁盘、运行时间和网络，并管理日志与清理。路径检查不能代替操作系统隔离。
