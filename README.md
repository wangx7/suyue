# 素阅

安静地阅读 Word、Excel、PPT、PDF、EPUB 电子书、CSV 和 Markdown。文件在浏览器里解析，不会上传；浅色、深色都是原生配色。
同一份代码既能当网页用，也能打包成 Chrome / Edge 扩展和 VS Code 插件。

在线使用：https://wangx7.github.io/suyue/

界面只有三样东西：左侧目录、正文、右上角几个按钮。向下阅读时按钮自动淡出，向上滚动或把鼠标移到顶部时出现。

| 格式 | 实现 | 目录 | 深色 |
|---|---|---|---|
| docx | docx-preview，默认阅读视图，可切换页面视图 | 标题样式（标题 1–9） | 文字、底纹、边框颜色重映射，图片保持原色 |
| doc（97-2003） | 自己解析 piece table，只取正文 | 按“第一章 / 一、/ 1.1”这类编号推测 | 纯文字 |
| xlsx / xls / ods / numbers / csv | SheetJS 在 Web Worker 里解析，Canvas 虚拟网格；支持拖选区域复制（制表符分隔，可直接粘贴进 Excel）、按列值筛选，以及 Apple Numbers（含加密文件的本地输入密码解锁） | 工作表列表 | 网格按主题绘制 |
| md / markdown | markdown-it（GFM 表格、任务列表、自动链接），内嵌 HTML 经 DOMPurify 过滤，highlight.js 着色 | `#` 标题 | 主题变量 |
| pptx | 自己解析：母版、版式、占位符继承，主题色，形状、图片、组合、表格、SmartArt（用 PowerPoint 存好的排版），备注显示在每页下方 | 每页标题 | 幻灯片保持原色，只有背景跟随主题 |
| pdf | pdf.js 在 Worker 里解析，每页一个 Canvas 加透明文字层（可选中复制），只绘制可见页附近；自带搜索和页码跳转；中文预定义 CMap 随包带上 | 书签；没有书签时列出页码 | 页面保持原色，只有背景跟随主题 |
| epub | 按 spine 把各章接成一篇，不用书自带的 CSS，排版同 Markdown；内容经 DOMPurify 过滤 | 书自带的目录（nav 或 toc.ncx） | 主题变量 |

## 操作

| 操作 | 作用 |
|---|---|
| 拖入文件 / ⌘/Ctrl + O | 打开文件 |
| 右上角主页按钮 | 回到首页，查看最近打开的文件 |
| ⌘/Ctrl + \ | 显示 / 隐藏目录 |
| 双指捏合 / Ctrl + 滚轮 | 缩放，指针下的内容不动；点右上角的百分比恢复 100% |
| ⌘/Ctrl + F | 表格、PDF 里搜索；其他格式用浏览器自带的查找 |
| 表格：拖动 / Shift + 点击 / Shift + 方向键 | 选择区域；点行号、列头选整行、整列；⌘/Ctrl + A 全选 |
| 表格：⌘/Ctrl + C | 复制选区（单格复制原文，多格按制表符和换行分隔，筛选隐藏的行不复制） |
| 表格：⌘/Ctrl + Shift + L | 开启 / 关闭筛选，以当前选中的行为表头；点列头右侧的漏斗图标按值筛选，多列条件同时生效 |

每个文件自动记住阅读位置、缩放、视图和选中格。Word 阅读视图把正文放大到约 16px（最多 1.2 倍）；文档里的 Windows 字体（宋体、仿宋、微软雅黑、Calibri 等）在没有安装的系统上换成字形相近的本机字体。

## 开发

```bash
npm install
npm run dev      # 浏览器打开提示的地址，把文件拖进页面
npm run build    # 输出到 dist/
```

`?url=` 参数可以直接打开远程文件，例如 `http://localhost:5173/?url=https://example.com/a.docx`（对方服务器需允许跨域）。

`patches/` 是对 docx-preview 的修补，`npm install` 时由 patch-package 自动打上：
- 表格 `tblLayout` 读错属性；缺省的 `lineRule` 被当成固定值（规范默认是 auto）。
- 支持“字符”单位的缩进和“行”单位的段前段后间距。
- 读出文档网格（`docGrid`）、“对齐到网格”、“相同样式段落间不加空格”和行距规则，交给 `docx-layout.ts` 按实际字号计算行高。
- 元素的 `--docx-*` 自定义属性改用 `setProperty` 设置。

升级 docx-preview 前先确认这些是否已修复或改动。本地存储的键名仍以 `anyue` 开头（项目旧名），改了会丢失用户的设置和最近打开。

## 安装为浏览器扩展

1. 运行 `npm run build`。
2. 打开 `chrome://extensions`（Edge 是 `edge://extensions`），开启“开发者模式”。
3. 点“加载已解压的扩展程序”，选择 `dist/` 目录。

之后点工具栏图标打开，或在网页上右键 .docx / .xlsx / .md 等链接选“用素阅打开”。把本地的 Word、Excel 等文件拖到任意标签页时，扩展会拦下 Chrome 的下载，改用素阅打开。右键本地 `file://` 链接和拖入本地文件，都需要在扩展详情页开启“允许访问文件网址”。

## VS Code 插件

代码在 `vscode/`：`vscode/src/extension.ts` 负责读文件、存阅读位置、打开链接；`vscode/webview/main.ts` 是 webview 入口，渲染部分和网页版共用 `src/`。

```bash
npm run build:vscode     # 构建到 vscode/dist/
npm run package:vscode   # 打包成 vscode/suyue-<版本>.vsix
```

调试：用 VS Code 打开本仓库，运行 `code --extensionDevelopmentPath=$PWD/vscode`。Word、表格、PPT、EPUB、flac 默认用素阅打开；Markdown、CSV、mp3/wav/ogg 默认还是 VS Code 自己的编辑器，右键选“用素阅打开”。VS Code 内置的解码器没有 AAC 和 opus，所以 m4a、aac、opus 插件也放不了，不接管。

发布：在 https://marketplace.visualstudio.com/manage 创建发布者 `wangx7`（和 `vscode/package.json` 的 `publisher` 一致），然后 `npx vsce login wangx7`、`cd vscode && npx vsce publish --no-dependencies --skip-license`。

## 已知限制

- .doc 只显示文字，没有排版和图片。
- docx 页面视图只在明确的分页符或分节处分页；文本框、域代码等复杂排版还原有限。
- 表格不显示单元格填充色和字体样式（SheetJS 社区版不读取）。
- Markdown 不渲染数学公式、Mermaid 和脚注；本地打开时读不到同目录的图片。
- pptx 不显示图表和动画，不支持旧版 .ppt；电子书不支持 DRM 加密的书。
- PDF、图片、音视频、网页、JSON 等浏览器自己能显示的文件，会直接在新标签页里交给浏览器打开；本地网页在沙箱里运行，读不到同目录的图片和脚本。
