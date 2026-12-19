# mathtype-wps 2.0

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
