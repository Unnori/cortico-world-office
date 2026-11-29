# cortico-world-office

Cortico / Coopanion 的轻量本地办公文档 World。World ID 为 `office`，使用 World API 6。对外死守 4 个统一工具入口，底层的旧格式转换、SVG 转图与可选 PDF 预览导出均在插件内自动完成。

## 本地安装

在本包目录安装依赖，再在 Cortico 或 Coopanion 的「扩展 → World → 本机目录」选择本包目录。重启宿主后启用「本地办公文档」。部署配置也可设置 `worlds.office.enabled = true`。

```bash
npm install --allow-remote=all
npm run typecheck
npm test
```

## 四个统一工具

| 工具 | 用法 |
| --- | --- |
| `office_inspect` | 探查文档元信息与结构（格式、大小、是否加密、页数或工作表列表、Word 标题大纲与表格行列预览）。遇加密、WPS 私密或损坏文件直接返回可读原因。 |
| `office_read` | 按段落、表格行、工作表行、幻灯片或 PDF 页面分页输出干净 Markdown（单次上限 4,000 字符）。可传 `extractImagesDir` 按需抽出内嵌图片。 |
| `office_write_docx` | 模板回填或新建 Word。支持跨 Run 占位符替换、表格单元格回填、章节后追加，`.doc` 模板自动转 `.docx` 回填且绝不覆盖原模板；新建支持可选轻量 `style`（中英文字体分离、标题独立字体、字号、行距、首行缩进、对齐方式、A4 页边距、页码/简易封面，以及 `preset: "academic-cn"` 中文论文预设）、SVG 自动转高清 PNG 嵌图、以及可选 `exportPdf` 同目录 PDF 预览。 |
| `office_write_xlsx` | 新建或基于模板更新 `.xlsx`（`rows` 从 A1 写入，`cells` 按 A1 坐标写入，`null` 清空），保留模板原有公式、样式与绘图。 |

## 旧版格式与本地转换

- `.xls` 直接走表格解析器原生读取。
- `.doc / .dot / .rtf` 与 `.ppt / .pps / .pot` 优先通过本机已安装的 **LibreOffice headless** 或 Windows **Microsoft Office / WPS COM** 静默转换为 `.docx / .pptx` 到临时缓存目录（按内容哈希复用）后再高保真解析。
- 若本机无可用办公转换器，自动降级为纯文本/内置提取，并在 `office_inspect` 与 `office_read` 回执中明确标注 **「纯文本降级模式」**。
- `office_write_docx` 传入 `exportPdf: true` 时，本机有转换器即在同目录顺手导出配对 PDF；无转换器则静默跳过并在回执中说明，不报错中断。

## 目录边界与防覆盖保护

- **允许目录**：默认覆盖工作区（`paths.memory` / `workspace` / `memory`）及常见收件目录 `wecom-inbox/`、`wechat-inbox/`，同时支持在 WebUI 配置 `worlds.office.allowedDirs` 额外放行目录（热更新生效）。工具同时接受工作区相对路径与允许目录内的绝对路径，路径穿越与符号链接/联接点逃逸一律拦截。
- **防覆盖保护**：写入采用原子独占落盘；目标路径已存在同名文件时自动按 Windows 习惯顺延生成 `原名-副本.ext`、`原名-副本 (2).ext`……绝不覆盖旧文件，并在回执中给出实际保存路径（配套 `exportPdf` 亦自动跟随最终文件名）。
- 写入 Markdown 正文时禁用波浪号删除线：单 `~` 与双 `~~`（语气词、数值区间等）一律原样保留；需要 Word 删除线时使用 `<s>文字</s>` 或 `<del>文字</del>`。
- `outputPath` 与 `templatePath` 指向同一文件时直接拒绝，防止覆写模板。

## Word 模板回填与轻量排版示例

```json
{
  "templatePath": "模板/实习报告.doc",
  "outputPath": "成品/实习报告.docx",
  "replacements": { "{{姓名}}": "云洄" },
  "tableEdits": [
    { "tableIndex": 0, "row": 2, "col": 1, "text": "第一段记录\n第二段记录" },
    { "appendAfterSection": "实习成果", "text": "流程图：\n[image](素材/架构.svg)" }
  ],
  "exportPdf": true
}
```

新建 Word 时 `style` 全可选，不传即按干净默认 A4 样式直出；也可以一键使用 `preset: "academic-cn"`（小四宋体 + 西文 Times New Roman + 标题黑体 + 1.5 倍行距 + 首行缩进 2 字符 + 两端对齐 + 页码且封面不编页码），需要微调再用具体字段覆盖：

```json
{
  "outputPath": "论文/实验报告.docx",
  "markdown": "# 实验报告\n\n正文内容...",
  "style": {
    "preset": "academic-cn",
    "cover": true,
    "coverSubtitle": "课程实验",
    "coverAuthor": "云洄",
    "coverDate": "2026-11-29"
  },
  "exportPdf": true
}
```
