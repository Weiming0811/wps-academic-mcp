# mathtype-wps 2.1

## 论文默认排版

- 独立公式使用 wps_mathtype_native，调用插件原生右编号，公式居中，编号靠右并按章递增。正文引用用动态交叉引用，增删后更新。
- 正文和“式中”说明里的变量、上下标和短表达式使用 wps_mathtype_insert，标记放在句内，内联排版，不换行、不编号。
- 只有明确要求固定编号时才使用 wps_mathtype_insert_right。

## 操作说明
使用 wps_mathtype_native 调用 WPS 加载的 MathType Commands 模板。固定标签接口 wps_mathtype_insert_right 仅供兼容。
输入 input_path 和新的 output_path（本地绝对 DOCX 路径），operations 按顺序执行，最后自动执行 MathType 更新命令和 WPS REF 更新。示例
```json
[
  {
    "kind": "chapter",
    "marker": "[[MT:c2]]",
    "chapter": 2
  },
  {
    "kind": "insert",
    "marker": "[[MT:a]]",
    "id": "a",
    "latex": "x^2+y^2=r^2"
  },
  {
    "kind": "insert",
    "id": "n",
    "marker": "[[MT:new]]",
    "latex": "a^2+b^2=c^2"
  },
  {
    "kind": "insert",
    "marker": "[[MT:b]]",
    "id": "b",
    "latex": "\\kappa=\\frac{1}{R}"
  },
  {
    "kind": "chapter",
    "marker": "[[MT:c3]]",
    "chapter": 3
  },
  {
    "kind": "insert",
    "marker": "[[MT:c]]",
    "id": "c",
    "latex": "E=mc^2"
  },
  {
    "kind": "ref",
    "id": "b",
    "marker": "[[MT:rb]]"
  },
  {
    "kind": "ref",
    "id": "c",
    "marker": "[[MT:rc]]"
  },
  {
    "kind": "ref",
    "id": "b",
    "marker": "[[MT:rb2]]"
  }
]
```
chapter 在独占一段的标记处建立 MathType 章分隔符，指定本章起始章号。每章一次。编号用 MTChap、MTEqn 域，格式 (章-序号)。
insert 在独占一段的标记处插入原生右编号公式。用 id 指定唯一标识。ref 用于正文中的唯一标记，创建到 MTX_ 加 id 书签的 REF 引用，可跨章。先建公式再插入引用。
before 在已有 id 对应的公式之前插入，不需要标记。示例 [{"kind":"before","id":"temp","before_id":"b","latex":"a+b=c"}]
delete 删除独立公式段。不能直接移除仍被引用的目标。retarget 可先把正文中该目标的所有引用改指其他公式。示例 [{"kind":"retarget","from":"b","id":"a"},{"kind":"delete","id":"b"}]
空数组执行刷新。通过 MCP 操作即刷新，手工改动可再调用空数组。只针对正文，建议使用单栏、非表格、无修订的文档。已有手打编号不会自动转换。一次最多 60 个操作。所有操作在新文件上执行。

## 2.1 兼容性与批量操作

同一个文档可以在 `wps_mathtype_native` 的 operations 中混排独立公式和内联符号。内联标记只能出现一次，写入后保留同段文字。以下数组以已有章节标记的文档为例。

```json
[
  {"kind":"insert","id":"distance","marker":"[[MT:formula]]","latex":"d_i=x_i-y_i"},
  {"kind":"inline","marker":"[[MT:term]]","latex":"d_i"},
  {"kind":"inline","marker":"[[MT:index]]","latex":"i"},
  {"kind":"ref","marker":"[[MT:ref]]","id":"distance"}
]
```

- 对于没有 MTX 书签的旧式 MathType 右编号公式，先在同一份文件上运行 `wps_mathtype_list`。把返回的 index、start 填入 `{"kind":"bind","id":"legacy","shape_index":4,"expected_start":1234}`。示例数字需要替换。所有 bind 必须在其他操作之前，后续可按 id 引用、前插或删除。仅支持独立的原生编号段，已有书签、表格内或含修订的段落会被拒绝。
- 当 WPS 将隐藏章节域复制到目录时，原生刷新会跳过目录副本，为其后第一个自动递增的正文章节指定起始编号，保留后续递增规则。已有显式起始章号继续生效。
- 公式插入后按嵌入对象顺序定位。替换时直接编辑目标对象，保留已有书签和域。短变量如 `k`、`d_i`、`G_{j}` 可直接输入。
- 首次调用需要等待 WPS 加载模板。建议小批量写入，尤其是大型文档。若客户端超时，先检查输出文档是否已生成及 WPS 是否已释放，再决定是否重试。
- 从旧安装手动升级时，将本目录中的 server.cjs、bridge.ps1、native.ps1、equations.ps1 一起更新，重连 MCP 客户端。不要只复制单个文件。

## 集成验证

在已安装 WPS、MathType 的 Windows 桌面运行 `python -B mathtype-wps/tests/integration.py`。需要 Node.js、Python 3.11 和当前项目依赖。脚本新建独立临时目录，启动真实 stdio 服务，用 WPS 生成合成测试文档，检查公式对象、编号、引用、目录及错误处理。测试保留输出以便复核，不需要提供个人文档。
