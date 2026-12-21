# endnote-wps 2.2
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
