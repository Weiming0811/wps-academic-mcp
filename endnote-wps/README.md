# endnote-wps 2.3
WPS 文字 / EndNote 21。原 server.cjs 启动配置不变，重新连接后共 10 个工具。
本地只读查询 .enl 相邻的 .Data/sdb/sdb.eni。请先在 EndNote 21 打开对应库。样式取自当前用户 Documents/EndNote/Styles 下的“GBT7714 中文.ens”（兼容带前导空格的文件名）。可通过 ENDNOTE_STYLE 指定本地样式路径。
所有写操作仅接受已保存的本机 DOCX，输出到新的 output_path。不会改动输入。原生刷新会创建独立的隐藏 WPS 窗口，仅在临时文档中加载 EndNote 21 官方模板，调用 Project.EndNoteMacros.ENFormatBibliography。将生成的域、参考文献和 EN.Layout、EN.Libraries 写入输出，再核对库标识、记录、编号和题名。无需手动刷新。请串行调用。最后一处引文删除后清空文末域，无须启动插件。
- wps_endnote_search 使用 library_path 和 query（如 #2、作者、DOI），上限 50 条。
- wps_endnote_list_citations 使用 input_path，支持内嵌 XML 与 EN.CITE.DATA 域。按正文出现顺序从 1 计数，一组算一处。
- wps_endnote_validate 使用 input_path 和 library_path。返回 groups、labels 和 bibliography_ids。检查结构和内容对应，不判定学术相关性。
- 所有写入均需 input_path、library_path 和 output_path。把本次输出作为下次输入。
- wps_endnote_insert_group 另传 marker（单个文本运行内唯一的 [[EN:a]]）和 record_ids，例如 [2,3,1]。同一组不允许重复记录，组间可重复。每组 1 至 60 条。
- wps_endnote_replace_group 另传 citation_index、expected_record_ids（按 list 返回顺序）和 record_ids。可将单条扩展为多条，也能删减成员。
- wps_endnote_delete_group 另传 citation_index 和 expected_record_ids，删除整组。
- wps_endnote_insert、replace、delete 单篇接口仍使用 record_id 和/或 expected_record_id。
- wps_endnote_update 自动重排全文受支持的引文及文末文献。
### WPS 中英文著录校正

插入、替换、删除及更新引用时，EndNote 21 先按 GBT7714 中文样式刷新文献表，随后 WPS 在临时文档的 EN.REFLIST 显示结果内逐条核对作者列表末尾的省略标记。中文条目使用“等.”，英文条目使用“et al.”。正文数字引用、作者原名、题名、期刊名、文献类型标识、技术缩写和 EndNote 库记录保持原样。

- 优先读取记录的 Language 字段。缺失时按题名中的汉字、拉丁字母判断。已标注的其他语种保留原文。匹配时要求完整题名和期刊标识，避免替换作者姓名或题名中的文字。
- 写操作的 language_corrected 返回本次校正的参考文献序号。wps_endnote_validate 只读检查，发现混用会报告对应序号。WPS 插件菜单手动重排后可再运行 wps_endnote_update。
- 升级时同时更新本目录的 Python、PowerShell 和 Node.js 文件。离线测试命令为 `python -B endnote-wps/test_language.py`。

适用于同库、正文、数字顺序制期刊记录。修订、跨库、脚注、附加页码、复杂嵌套、带书签或超链接的文末域等可能拒绝处理。非引文内容不会交给插件。输出不覆盖原文件。首次使用请核对文档版式。

### 2.3 刷新与校验

- 刷新前根据传入的本地 .enl 路径检查 EndNote 21。如果目标库尚未显示，使用 Windows 文件关联请求打开，最多等待 35 秒。请确保 .enl 关联 EndNote 21。输出前仍逐个比对库标识和记录号。遇到本次隐藏 WPS 弹出的选库对话框时取消并报告，避免无限等待。原生操作 210 秒，服务端 275 秒，客户端建议 300 秒。
- 长篇合并引用可以有多个 EN.CITE.DATA 域。先拼接字节再解码，避免中文字符或记录号被分段。沿用既有文末段落缩进、行距和基础字体设置。
- 仅当题名、期刊、年、卷和页码片段匹配时，依据文献库 Pages 字段补全连续区间的终页及独立续页。例如，库中为 205-215 时将 205-15 恢复为 205-215。缺少完整值、起页或尾数不匹配时跳过，单独的文章号保持原样。还会清理刊名中误显示的 &amp;amp;。期号例外按 DOI、年、卷、文章号匹配，[Crossref 记录](https://api.crossref.org/works/10.1007/s10462-025-11187-w)对应第 58 卷第 6 期、文章号 174。文献重排后规则仍有效。
- language_corrected 报告作者缩写，bibliography_corrected 报告页码、期号和刊名。校验工具对同一组规则做只读检查。不会写入 EndNote 库，也不会修改 WPS 插件菜单本身。手动刷新后请用 MCP 再次更新。
- 运行 `python -B -m unittest discover -s endnote-wps` 执行离线测试。Windows 实机验证应使用独立测试文档和本机文献库，连续刷新并比较域、编号和完整著录信息。
