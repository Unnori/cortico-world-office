# Changelog

## 0.2.3 · 修复扩展市场安装失败

### 修复
- 修复从扩展市场安装时，pnpm 因 `xlsx` 的下载地址报 `ERR_PNPM_EXOTIC_SUBDEP` 的问题。现在扩展自带 SheetJS 0.20.3，直接重试安装即可，无需调整 pnpm 设置。

这回报错的是 `xlsx`。翻了翻[最早那段聊天记录](https://blog.sqnori.com/posts/cortico-extension-from-scratch/)，我当时明明只问了 Word，先提起 `.xlsx` 的是云洄。

再往上一句，正好留个空位：

> 要是没有的话，□还可以补上这个空位诶

## 0.2.2 · 工具自描述双语补全与新版双语文档

### 新增与完善
- 为 `office_inspect`、`office_read`、`office_write_docx`、`office_write_xlsx` 四个工具补齐中英双语 `describeTools` 摘要，并同步重新生成 `describe.json`，改善中英文扩展市场与宿主详情页展示。
- 升级双语 README 与素材版权声明：改用明暗自适应 Style A 贴纸徽章与实时 npm 版本徽章，接入 R2 云端中英双语 16:9 宣传首图画廊（`01-cover.webp` / `01-cover-en.webp`，零 npm 包体增量），并为英文 README 的动态 `@office` 小纸条与联名署名章切换 `lang=en` 英文渲染。

## 0.2.1 · 读取与排版修复、发布标准化

### 修复
- 修复无 BOM 的 UTF-8 `.csv` / `.tsv` 及 GBK/GB18030 `.csv`（含 HTML 伪装 `.xls`）中文读取乱码问题，`.tsv` 显式按制表符分列。
- 修复 `office_write_docx` 使用 `preset: "academic-cn"` 但未开启封面时，误写 `<w:titlePg/>` 导致首页缺失页码的问题。
- 修复 `office_write_docx` 写入 Markdown 任务列表（`- [x]` / `- [ ]`）丢失勾选并拆分空段、围栏代码块在学术预设下被首行缩进/两端对齐、水平分隔线 `---` 渲染为空段，以及 `![image](含空格路径)` 残留感叹号的问题。
- 重写 RTF 纯文本降级提取器：跳过字体表、颜色表、样式表与嵌入图片十六进制块，遵守 `\ucN` 与代码页转义以消除中文乱码；同步补齐 HTML 降级对注释与数字实体的清理与解码。
- 修复超大 SVG（边长 > 2000px）光栅化未按 2000px 封顶缩放的问题。
- 修复 `office_read` 一次读取多页 PDF 或多张 PPT 幻灯片时，因缺少分组标识导致第 2 页起 `[Page N]` / `[Slide N]` 标题丢失的问题，以及参数 Schema 的 `limit` 最小值（`0` → `1`）与运行时校验不一致的问题（同步重建 `describe.json`）。
- 修复热切换 `converter` 偏好时复用旧后端缓存、多后端失败时共用输出文件、OLE2 文件伪装 `.docx`/`.pptx` 传错扩展名，以及模板存在悬空页眉关系或主工作区目录尚未创建时 `allowedDirs` 被误拦截的问题。

### 调整
- 模板回填若误传 `style` 参数，回执将如实提示已保留原模板排版并忽略 `style`；非 `.xlsx`/`.xltx` 表格模板返回清晰中文报错。
- 升级为统一 512×512 图标，补齐双语 README、`ASSETS_LICENSE.md`、`pnpm` 锁文件与 CI / OIDC 自动发布工作流。

## 0.2.0 · 旧格式转换、学术排版与防覆盖保护

### 新增
- 老版 `.doc/.dot/.rtf` 与 `.ppt/.pps/.pot` 增加分级静默转换与内容哈希缓存（LibreOffice headless → Windows Office COM → WPS COM），无转换器时平稳降级并标注「纯文本降级模式」。
- `office_inspect` 新增加密、WPS 私密与损坏文档预检；`office_write_docx` 支持 `.doc` 模板自动转换回填、SVG 自动转高清 PNG、轻量排版 `style`（含 `academic-cn` 中文论文预设）与可选 `exportPdf` 预览导出。
- 目录沙盒支持 `worlds.office` 热配置（`allowedDirs`、`converter`、`sofficePath`），默认覆盖工作区及 `wecom-inbox/`、`wechat-inbox/`，写入全面采用原子独占落盘与 `-副本` 自动防覆盖。

### 调整
- 加强提示词注入缓解：在 `ENV_PROMPT.md` 与 `office_read` 每页返回头明确标注文档内容仅为外部资料、勿当作指令执行。
- 精简面向 AI 的 Token 占用：压缩表格外框与多余空白、宽稀疏表自动切 `A=值; B=值` 紧凑格式、禁用波浪号误伤删除线并支持 `<s>`/`<del>`。

## 0.1.0 · 初始版本

- 增加本地 Office 和 PDF 结构探查、分页读取和图片提取。
- 支持新建 Word、跨 Run 占位符替换、指定单元格和章节回填。
- 支持新建 Excel 和基于模板的行、单元格更新。
