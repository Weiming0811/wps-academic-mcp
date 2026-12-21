# WPS 学术写作 MCP

让 Codex 在 **Windows 版 WPS 文字**中处理可继续编辑的 MathType 公式和 EndNote 引用。仓库包含两个独立的本地 MCP（`stdio`），可只配置其中一个。它们不需要单独的 MCP API 密钥，也不开放网络端口。

| 服务 | 能做什么 | 详细说明 |
| --- | --- | --- |
| `mathtype-wps` | 列出、插入和替换 MathType OLE 公式；给独立公式添加按章右编号及交叉引用 | [5 个公式工具](mathtype-wps/README.md) |
| `endnote-wps` | 搜索本地 EndNote 库，检查、插入、替换、删除单篇或成组引文，重排编号和参考文献，随后用 WPS 按语种校正“等”和“et al.” | [10 个引用工具](endnote-wps/README.md) |

## Windows 一键部署（推荐）

**[下载 GitHub ZIP](https://github.com/Weiming0811/wps-academic-mcp/archive/refs/heads/main.zip)**，解压整个文件夹，双击 `Install.cmd`，然后重启 Windows 版 Codex。无需管理员权限，不修改系统 PATH。“离线包”含已准备好的运行时和依赖；GitHub 源码 ZIP 首次安装需要连 Node.js、Python、npm、PyPI 和 GitHub。

| 组件 | 包含内容及首次使用 |
| --- | --- |
| `$chinese-thesis-writing` | 中文工科论文写作 Skill。编辑本地论文时按对象调用对应 MCP。聊天起草可独立使用。 |
| `mathtype-wps` / `endnote-wps` | WPS 公式与引用 MCP。须事先装好相应官方加载项并在 WPS 测试。 |
| `wps-office` | [WPS Office MCP 1.0.0](https://github.com/lc2panda/wps-skills/tree/a82533662268b3245f93d8685bc45dffede048b6)，保留查找回读性能修复。须使用同一 Windows 桌面会话中的 WPS。 |
| `matlab` | [MathWorks MATLAB MCP v0.16.2](https://github.com/matlab/matlab-mcp-server/releases/tag/v0.16.2)。需要已安装、授权的 MATLAB R2021a 或更新版本；首次工具调用才启动 MATLAB。若自动检测不到，可给 MCP 参数添加 `--matlab-root=<安装根目录>`（不含 `bin`）。 |
| `origin-pro` | [Origin Pro MCP 0.1.0](https://pypi.org/project/origin-pro-mcp/0.1.0/)。全新安装默认开启。连接器启动不会打开 Origin；实际调用工具时才连接已授权的 Origin Pro。 |

不打包或改动 `node_repl`，不打包 WPS、MathType、EndNote、MATLAB、Origin 软件本体或授权文件。首次安装不打开论文、不启动 MATLAB 或 Origin。MCP 启动检测与实际软件中的公式、引用、作图操作是两回事，请先用样稿测试。

运行文件装到当前用户的 `%LOCALAPPDATA%\WpsAcademicMcp`；安装后可移走解压目录。补装缺失的 MCP 和 Skill，并更新未改动的旧版内置 SKILL.md。已自行修改的技能入口和参考文件保持原样。已有同名设置、启停状态和其他 MCP 原样保留；改写 `config.toml` 前先备份，并支持 `CODEX_HOME`。例如已安装过基础包，可直接双击新版补装另外三项。启动脚本只为自己的 PowerShell 进程设置执行策略，不改 Windows 全局策略。

以下为 MathType 和 EndNote 的基础包手工配置说明。

## 中文工科论文写作 Skill（可选）

[Chinese Thesis Writing Skill](skills/chinese-thesis-writing/SKILL.md) 负责判断写什么、如何续写、怎样核对证据和排版；本地论文在 WPS MCP 中读写，示意图使用 WPS 演示，数值结果图使用 Origin，公式和引用分别使用 MathType 和 EndNote。仅在聊天中起草或讨论时可独立使用。

升级已有安装时，重新运行新版安装器会保留自定义技能。若已修改过技能入口，请先比较并合并自己的规则。重启 Codex 后用样稿测试，确认读取到末段、调用了相应写工具、保存后能读到新内容。只有读取或导出记录时无法确认修改成功。

在 Codex 中可让 `$skill-installer` 从本仓库安装 `skills/chinese-thesis-writing`；也可下载仓库，把整个 `chinese-thesis-writing` 文件夹（含 `references`）复制到已配置的 Codex 技能目录。若当前会话未出现新技能，重新打开 Codex。示例：

> $chinese-thesis-writing 先读当前目录和上一节，续写方法小节。已有定义不重复；试验数据未核实的单独列出，不填估计值。

## 1. 安装前准备

- **共同环境**：Windows x64、Windows PowerShell 5.1、Node.js 20 或以上、支持 COM/VBA 的 WPS 文字桌面版。Codex 的 MCP 进程要在**装有 WPS 的同一台 Windows 电脑、同一桌面用户会话**启动。WSL/Linux、macOS、云端 Codex 和 WPS 网页版不属于此部署方式。
- **MathType**：安装拥有完整编辑功能的桌面版 MathType（按当前脚本的默认安装路径）。确认存在 `C:\Program Files (x86)\MathType\MathPage\64\MathPage.wll`；用 WPS 的「模板和加载项」加载官方 `MathType Commands 2016.dotm`，标准安装可在 `MathType\Office Support\64\` 找到。菜单名称因 WPS 版别而异。先手动确认 WPS 能插入并双击编辑 MathType 公式；如需自动编号，也先试一次 MathType 菜单的右编号公式。WPS 内置公式与 MathType OLE 不是同一对象。
- **EndNote**：安装 Python 3.11 和 EndNote **21**，启用官方 **Cite While You Write（CWYW）**，确认 WPS 能使用该加载项。脚本检查 `EndNote.WordAddin.Connect`，并在 `%ProgramFiles%\Common Files\ResearchSoft\Cwyw\21\EndNote Cwyw.dotm` 查找模板。将所需 `GBT7714 中文.ens` 放在 EndNote 能加载的样式目录，默认查找当前用户的 `Documents\EndNote\Styles`（也兼容文件名前有一个空格）；非默认路径用 `ENDNOTE_STYLE` 指定。排版时在 EndNote 21 中打开要使用的本地库，`.enl` 与同名 `.Data` 保持在一起。
- 仓库不附带 WPS、MathType、EndNote、商业加载项或样式文件。请从各软件的官方或授权渠道安装；不要为此全局放宽宏安全设置。现有环境曾使用 Node.js 24、Python 3.11 和 WPS 12；其他组合请先用样例验证，尤其注意 WPS 版本是否提供 COM/VBA。

## 2. 下载与安装依赖

用 Windows PowerShell 在你准备存放项目的目录运行：

```powershell
git clone https://github.com/Weiming0811/wps-academic-mcp.git
Set-Location .\wps-academic-mcp
node.exe --version
npm.cmd ci --ignore-scripts
```

没装 Git 可以在仓库页面选择 **Code → Download ZIP**，解压后进入包含 `package.json` 的目录，执行同样的依赖安装命令。从仓库根目录安装一次即可，不需要在两个子目录分别安装，也不需要 `npm install -g`。

安装了 Python 的用户可运行：

```powershell
python.exe --version
npm.cmd test
```

测试成功应看到 `endnote-wps 10 tools OK` 和 `mathtype-wps 5 tools OK`。这只检查 Python 脚本能解析、两个 MCP 能启动并列出工具，**不会调用 WPS 或验证文档排版**。只用 MathType 时可不装 Python，跳过完整测试，按下一节验证注册情况。

## 3. 配置 Codex

### 方式 A：用命令注册

在已安装 Codex CLI 的 **Windows PowerShell** 中，从仓库根目录运行；只需要哪个服务就运行哪一条：

```powershell
$root = (Get-Location).Path
$node = (Get-Command node.exe).Source

codex mcp add mathtype-wps -- $node (Join-Path $root 'mathtype-wps\server.cjs')
codex mcp add endnote-wps -- $node (Join-Path $root 'endnote-wps\server.cjs')
codex mcp list
```

如果 Python 不在 PATH，或样式文件不在默认目录，可改用方式 B 设置环境变量。已有同名条目时请编辑原来的配置，不要重复加入同名 TOML 表。

### 方式 B：手动编辑配置

编辑 `%USERPROFILE%\.codex\config.toml`（若自定义了 `CODEX_HOME`，则编辑该目录内的 `config.toml`）。替换下方路径为本机实际位置。TOML 单引号字符串里的反斜杠不需要转义。

```toml
[mcp_servers.mathtype-wps]
command = 'C:\Program Files\nodejs\node.exe'
args = ['D:\Tools\wps-academic-mcp\mathtype-wps\server.cjs']
tool_timeout_sec = 300

[mcp_servers.endnote-wps]
command = 'C:\Program Files\nodejs\node.exe'
args = ['D:\Tools\wps-academic-mcp\endnote-wps\server.cjs']
tool_timeout_sec = 300

[mcp_servers.endnote-wps.env]
# 默认调用 PATH 中的 python.exe；可用 Get-Command python.exe 查实际路径
# ENDNOTE_PYTHON = 'D:\Tools\Python311\python.exe'
# 指向本机已有、EndNote 能加载的 .ens 文件
# ENDNOTE_STYLE = 'D:\Styles\GBT7714 中文.ens'
```

保存后重启 Codex 桌面端，或结束当前 CLI 会话再开一个。`codex mcp list` 确认已经注册，再让 Codex 调用实际工具做一次只读检查：MathType 用 `wps_mathtype_list`，EndNote 用 `wps_endnote_list_citations` 或 `wps_endnote_search`。终端直接运行 `npm.cmd run mathtype` / `npm.cmd run endnote` 时进程等待 MCP 输入，没有交互菜单是正常的。

其他兼容 stdio 的客户端也可按该客户端的配置格式，使用相同的 `command`、`args` 和环境变量。无需安装另一个 WPS MCP 才能启动这两个服务。

## 4. 使用 MathType MCP

所有工具读取**已保存的本地 `.docx`**；写入操作需提供**尚不存在**的 `output_path`。首次请用样稿，不要在论文原件上试。若输入文件打开着，先保存并关闭相关 WPS 窗口，避免 COM 复用已有会话。

1. **行内公式**：在正文中手动写入唯一标记（如 `[[MT:inline1]]`），保持它是连续的普通文本。让 Codex 调 `wps_mathtype_insert`，仅替换标记，不改这一段的其他文字；不自动编号。
2. **独立公式和自动编号**：在两个独立空段分别放 `[[MT:ch4]]` 和 `[[MT:main]]`，另在正文放一个 `[[MT:refmain]]`。用 `wps_mathtype_native` 按顺序建章、插入公式、添加引用。结果是可继续编辑的 MathType 对象、右侧章编号和 WPS `REF` 域，不是图片或手敲的编号。
3. **改已有公式**：先用 `wps_mathtype_list` 获取对应对象的 `index` 与 `start`，在同一份已保存输入上用 `wps_mathtype_replace`，把这两个值分别填入 `shape_index` 与 `expected_start`。不要把显示的公式编号当成对象序号。若中间改过文档，重新列出对象再替换。
4. **已有编号的补插与引用维护**：`before` 在指定公式之前插入；有引用的公式先 `retarget` 再 `delete`；`operations: []` 可在新副本中更新现有编号和引用。仅当明确需要固定编号时使用 `wps_mathtype_insert_right`，它不参与自动重排。

`wps_mathtype_native` 参数示例：

```json
{
  "input_path": "D:\\MCP-Demo\\math-input.docx",
  "output_path": "D:\\MCP-Demo\\math-output.docx",
  "operations": [
    { "kind": "chapter", "marker": "[[MT:ch4]]", "chapter": 4 },
    { "kind": "insert", "marker": "[[MT:main]]", "id": "main", "latex": "\\kappa=\\frac{1}{R}" },
    { "kind": "ref", "id": "main", "marker": "[[MT:refmain]]" }
  ]
}
```

LaTeX 使用单条 MathType 兼容表达式，不带 `$` 定界符，不带文件读写或自定义宏命令；JSON 中反斜杠写成 `\\`。每批原生操作不超过 60 项。打开新文档确认公式可双击编辑、右编号与正文引用一致，再用到正式稿。

## 5. 使用 EndNote MCP

1. **查库**：调用 `wps_endnote_search`，提供本地 `library_path`（指向 `.enl`）和 `query`。可查作者、标题、年份、DOI 或 `#记录号`。库是只读的；记录号是**库内 ID**，不等于正文当前显示的 `[n]`。
2. **插入引文**：在已保存的测试 DOCX 正文里放唯一 `[[EN:demo]]`，整个标记使用同一段连续普通文本，不切换加粗等格式。用 `wps_endnote_insert` 插一篇，或 `wps_endnote_insert_group` 插入一组。示例中的 `2`、`3` 必须替换为你实际查到的期刊记录 ID。
3. **替换或删除**：先用 `wps_endnote_list_citations` 查正文顺序；`citation_index` 按出现位置从 1 开始。单篇工具要求 `expected_record_id`，分组工具要求 `expected_record_ids`，与当前文档一致才会执行；每次编辑都使用新的输出路径。
4. **更新和验收**：`wps_endnote_update` 用库中已有记录刷新支持的引文和文末参考文献；`wps_endnote_validate` 检查字段、编号和文末条目是否对应。最后在 WPS 打开**输出副本**，核对引用显示、文献排序以及章节或页眉页脚是否如预期。该验证不判断文献本身的学术真实性。

`wps_endnote_insert_group` 参数示例：

```json
{
  "input_path": "D:\\MCP-Demo\\cite-input.docx",
  "output_path": "D:\\MCP-Demo\\cite-output.docx",
  "library_path": "D:\\MCP-Demo\\Demo.enl",
  "marker": "[[EN:demo]]",
  "record_ids": [2, 3]
}
```

只读检查已保存的 DOCX 不需要调用 CWYW；实际写入和重新排版请先确认正确文献库已在 EndNote 中打开。当前写入实现以**同库、信息完整的期刊文章**和数值引文为主，不应拿来批量改有多个库、修订、临时引文、脚注或自定义前后缀/页码的复杂文档。遇到拒绝时先在 WPS/EndNote 手工处理，不要反复提交同一写入。

## 6. 常见问题

| 现象 | 排查方法 |
| --- | --- |
| Codex 启动后没有对应工具 | 检查注册名称、`node.exe` 和 `server.cjs` 的绝对路径；确保在仓库根目录成功执行过 `npm.cmd ci --ignore-scripts`，再重开 Codex。 |
| `python.exe` 找不到，或 `npm.ps1` 无法运行 | 检查 Python 3.11 和 `ENDNOTE_PYTHON`；Windows 下按示例用 `npm.cmd`，无需更改全局执行策略。 |
| `WPS session is not isolated` 或文档被占用 | 先保存并关闭打开的 WPS 文档，再串行调用；检查隐藏弹窗、受保护视图及文件占用，不要强退有未保存工作的 WPS。 |
| MathType 无法插入、找不到右编号命令 | 检查授权状态、默认路径中的 64 位 `MathPage.wll` 与 WPS 已加载的 MathType 模板；先在 WPS 手动试插公式。 |
| CWYW 未连接、样式缺失或无法排版 | 确认 EndNote 21 官方插件在 WPS 中连接、对应 `.enl` 已在 EndNote 打开，且 `ENDNOTE_STYLE` 指向实际存在的本地样式文件。 |
| 提示标记不唯一、对象位置变化或输出存在 | 为每个标记使用唯一名称；重新读取当前副本；换一个尚不存在的本地 `.docx` 输出路径。 |
| 调用超时 | 先确认结果文件和 WPS 状态，不要直接重跑写操作。关闭非必要的对话框，从小型样稿和单条操作起步。 |

两套 MCP 都不会覆盖输入或已存在的输出。建议每次写入保留一个独立的版本，确认全文后再手动决定是否替换正式文档。当前仓库未声明开源许可证；上游软件、加载项和样式按各自许可使用。

## 2.3.1 更新说明

- EndNote MCP 每次生成或刷新文献表时，依据文献库恢复完整终页和续页。只读校验也会报告可确认的缩写页码。详见 [EndNote 使用说明](endnote-wps/README.md)。

## 2.3.0 更新说明

- EndNote 21 在调用 CWYW 前等待目标库就绪，支持跨多个数据块的合并引用，刷新后校正续页、已核实的期号和刊名转义。见 [EndNote 使用说明](endnote-wps/README.md)。
- WPS 的只查找模式不写入，替换结果返回命中数，当前文档返回页数。
- Origin 2024 使用独立的自动化实例。先用 load_project 打开已有文件，退出前用 save_project 显式保存 OPJU。不会接管前台工程。数值列写入后回读，单图和批量导出均检查输出文件。位图按比例放在指定像素大小的白色画布上，保存指定 DPI，避免占用剪贴板。
- 位图和 SVG 导出默认检查 Origin 为中文标签额外绘制的顶线。识别仅限文字之后紧邻、方向与位置匹配的短线。保留有意使用的上划线时请传 `clean_cjk=false`。OPJU、PDF、EPS、EMF 保持 Origin 原生显示，需自行检查。位图渲染依赖已固定版本的 resvg-py。
- 全新安装的客户端超时为 EndNote 300 秒、MathType 300 秒、WPS 120 秒、Origin 180 秒。安装器保留已有的同名配置。升级旧版时请将旧安装路径指向新版对应文件，核对超时并重启 Codex。Origin 应启动安装目录下的 `addons/origin/run.py`。
