# WPS Academic MCP

两个在 Windows 本地运行的 stdio MCP 服务，分别管理 WPS 文字中的参考文献与数学公式。

| 服务 | 用途 | 说明 |
| --- | --- | --- |
| endnote-wps | 检索本地文献库，插入、替换、删除单篇和合并引用，调用 EndNote 21 更新编号与文献列表 | [10 个工具](endnote-wps/README.md) |
| mathtype-wps | 正文符号内联，独立公式按章右编号，使用书签和 REF 域维护交叉引用 | [5 个工具](mathtype-wps/README.md) |

## 环境

使用 Windows x64、Windows PowerShell 5.1、Node.js 20 或以上版本，以及支持 COM 和 VBA 的 WPS 文字桌面版。开发环境使用 Node.js 24、Python 3.11 和 WPS 12。软件、插件、授权与样式文件均需自行准备。

- EndNote 需要 Python 3.11、EndNote 21、原生 Cite While You Write 插件及 GBT7714 中文样式。先在 EndNote 中打开要使用的库。Python 仅使用标准库。
- MathType 需要安装在默认位置的 MathType 桌面版、64 位 MathPage.wll 和已加载的 MathType Commands 2016.dotm。先在 WPS 中验证插件可用。

## 安装与测试

解压或克隆后，在含 package.json 的目录运行以下命令。

```powershell
npm ci --ignore-scripts
npm test
```

测试检查 Python 语法、MCP 握手和工具发现，需要 Python，不启动 WPS。使用单个服务时只需注册相应入口。

## Codex 配置

将所需条目合并到 config.toml 中。若已有同名服务，请更新原条目。路径替换为本机实际安装目录。重新连接后生效。

```toml
[mcp_servers.endnote-wps]
command = 'C:\Program Files\nodejs\node.exe'
args = ['D:\Tools\wps-academic-mcp\endnote-wps\server.cjs']

[mcp_servers.endnote-wps.env]
# 默认使用 PATH 中的 python.exe
# ENDNOTE_PYTHON = 'D:\Tools\Python311\python.exe'
# ENDNOTE_STYLE = 'D:\Styles\GBT7714 中文.ens'

[mcp_servers.mathtype-wps]
command = 'C:\Program Files\nodejs\node.exe'
args = ['D:\Tools\wps-academic-mcp\mathtype-wps\server.cjs']
```

## 使用边界

只处理可信的本地 DOCX。需要写入的工具要求新的输出路径，不覆盖原文件。先在测试文档验证，再检查公式、引用、域和分页。端到端操作需要交互式 Windows 桌面及已启用的对应插件。不要并发调用需要 WPS 的工具。

编号操作示例见各服务说明。MathType 的动态编号使用 `wps_mathtype_native`，手动修改后可以传空操作列表刷新。EndNote 的自动刷新针对同库、数字顺序制的期刊文献。
