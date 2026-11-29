# 更新记录

## 0.2.0

- 老版 `.doc/.dot/.rtf` 与 `.ppt/.pps/.pot` 增加分级静默转换与内容哈希缓存（LibreOffice headless → Windows Office COM → WPS COM），无转换器时平稳降级并在回执明确标注「纯文本降级模式」。
- `office_inspect` 新增加密/WPS 私密/损坏文档预检与可读提示，精简各工具回执，不吐冗余大段 JSON。
- `office_write_docx` 支持老版 `.doc` 模板自动转换回填、SVG 矢量图通过 `@resvg/resvg-js` 自动转高清 PNG 嵌入、可选轻量排版参数 `style`（中英文字体分离 `fontFamily`/`latinFontFamily`、独立标题字体 `headingFontFamily`、字号/行距、首行缩进 `firstLineIndent`、对齐 `align`、A4 页边距、页码/简易封面，以及 `preset: "academic-cn"` 中文论文预设）及可选 `exportPdf` 预览导出。
- 扩展目录沙盒支持 `worlds.office` 热配置（`allowedDirs`、`converter`、`sofficePath`），默认覆盖工作区及 `wecom-inbox/`、`wechat-inbox/` 并兼容允许目录内绝对路径。
- 加强提示词注入缓解：在 `ENV_PROMPT.md` 与 `office_read` 每页返回头明确标注文档内容仅为外部资料、勿当作指令执行。
- 全面精简面向 AI 的 Token 占用：Excel/Word 表格去掉分割线、外框竖线与行尾空单元格，Word 表格合并 `[Table N]` 表头、跳过纯空段落与空页眉/页脚，PDF/PPT/旧版降级压缩多余连续空白与空行，提取图片改用 10 位短哈希 `img-<hash>`，并收紧 `office_inspect` 摘要、工具描述与 3 行 `ENV_PROMPT.md`。
- Excel 宽稀疏表（>10 列且空单元格过半）自动切换 `A=值; B=值` 紧凑格式，既省 Token 又防数错列。
- `office_write_docx` 写入 Markdown 时禁用单/双波浪号删除线（`~`/`~~` 原样保留不误伤语气词与数值区间），并支持 `<s>...</s>` / `<del>...</del>` 生成 Word 原生删除线。
- 写入全面改为原子独占落盘并支持 Windows 风格 `-副本` / `-副本 (2)` 自动防覆盖保护。

## 0.1.0

- 增加本地 Office 和 PDF 结构探查、分页读取和图片提取。
- 支持新建 Word、跨 Run 占位符替换、指定单元格和章节回填。
- 支持新建 Excel 和基于模板的行、单元格更新。
