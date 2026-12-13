# 会议转写说话人匹配工具 / Meeting Transcript Speaker Matching

把录音转写稿里的「说话人1 / 说话人2 / Speaker 1」逐一对应到真实参会人姓名，生成可直接使用的整理稿。全程在浏览器本地运行：无后端、无需登录、数据不上传。

Match anonymous labels such as "说话人1" / "Speaker 1" in a meeting transcript to real attendee names, one by one, and produce a cleaned-up transcript. Everything runs locally in your browser: no backend, no login, nothing is uploaded.

<!-- 截图占位：发布后可在此处添加界面截图，例如 ![界面截图](docs/screenshot.png) -->
<!-- Screenshot placeholder: add a UI screenshot here after publishing, e.g. ![Screenshot](docs/screenshot.png) -->

## 中文说明

### 它解决什么问题

录音转写工具给出的稿子通常只有「说话人1、说话人2……」这样的匿名标签，整理会议纪要时要逐段认人。本工具把这件事变成一条流水线：导入转写稿 → 自动提取说话人 → 从参会人候选池里为每位说话人选定姓名（一对一，重复分配会先确认）→ 生成整理文本 → 导出。

### 功能

- **导入**：拖拽或点击导入 `.docx` / `.txt`，也可以直接粘贴转写文本；内置示例可先试一遍。
- **宽容识别说话人**：支持「说话人N：」「发言人 / 演讲者 / Speaker N」（自动归一）、「姓名：」、「[姓名]」、「旁白 / 画外音 / 背景音」、行首时间戳（如 `[00:01:23]`）；无标签的续行自动并入上一段；「主持人：张三」「会议主题：……」等文头单独成段，不会误认成说话人。
- **参会人姓名候选池**：粘贴姓名批量导入（空格 / 换行 / 顿号 / 逗号分隔），也可逐个新增；可勾选「本次会议人员」限定映射与推荐范围。
- **智能推荐**：发言里出现「我是某某」「我是某部的某某」时，自动从候选池推荐姓名并标注置信度与线索；可一键确认全部高置信推荐。
- **一对一映射**：每位说话人对应一位参会人，重复分配时会弹窗确认，改派后原说话人回到未匹配状态。
- **二次确认选用**：勾选参与整理有效说话人、填写角色标注，未选用的说话人保留原标注。
- **原文联动预览**：映射总览、会议文本匹配流与说话人详情三栏联动；点击说话人自动定位到离当前阅读位置最近的发言片段；支持搜索、排序、仅看未匹配 / 当前说话人、含上下文等过滤。
- **批量文本替换规则**：在姓名替换之后执行，适合校正同音词与专有名词；规则可排序、分组、预览替换处数，并可导出 / 导入 JSON。
- **导出**：整理结果可直接微调，导出 TXT（带 UTF-8 BOM）、DOCX（说话人名加粗）或匹配报告（概要、每人明细、未匹配清单、规则清单），也可一键复制。
- **本地缓存**：转写稿、映射、候选池、规则与字号等偏好自动保存在浏览器 `localStorage`，刷新不丢；撤销 / 重做可回退误操作。
- **快捷键**：`Ctrl/Cmd + Enter` 提取说话人，`Ctrl/Cmd + Shift + Enter` 生成整理文本，`[` / `]` 跳转上一 / 下一未匹配说话人。
- 附带完整使用手册页面 `manual.html`（工具右下角「使用手册」或帮助弹窗内可打开）。

### 技术栈

纯静态站点，零依赖、零构建：原生 HTML + CSS + JavaScript。`.docx` 的读取（ZIP 中央目录解析 + `DecompressionStream` 解压 `word/document.xml`）与写出（手写 stored-ZIP + Word XML）都在浏览器内完成，不引用任何第三方库或 CDN。

### 如何运行

任选一种方式：

1. 直接用浏览器打开 `index.html`。
2. 在项目目录起一个静态服务器后访问：

   ```bash
   python3 -m http.server 8000
   # 打开 http://localhost:8000/
   ```

无需安装、无需登录、无需联网（DOCX 导入依赖浏览器内置的 `DecompressionStream`，主流现代浏览器均支持）。

### 隐私

所有数据只保存在本机浏览器的 `localStorage` 中，不发送到任何服务器。换电脑时数据不会跟随，批量规则可通过导出 / 导入 JSON 带走。

### 目录结构

```
index.html      主页面
manual.html     使用手册
css/style.css   样式
js/parse.js     说话人提取与推荐线索解析
js/logic.js     映射、规则、生成、报告等业务逻辑
js/docx.js      DOCX 读写（无外部依赖）
js/app.js       状态、持久化、渲染与交互
```

### 许可证

MIT，见 [LICENSE](LICENSE)。

---

## English

### What it does

Speech-to-text tools usually label turns anonymously ("Speaker 1", "Speaker 2", …), so writing up meeting minutes means figuring out who said what, segment by segment. This tool turns that into a pipeline: import the transcript → extract speakers automatically → assign each speaker a name from the attendee candidate pool (one-to-one; duplicate assignments ask for confirmation) → generate the cleaned text → export.

### Features

- **Import**: drag-and-drop or browse for `.docx` / `.txt`, or paste transcript text directly; a built-in sample lets you try it first.
- **Tolerant speaker detection**: recognizes `说话人N：`, `发言人 / 演讲者 / Speaker N` (normalized), `Name：`, `[Name]`, narration labels (`旁白 / 画外音 / 背景音`), and leading timestamps such as `[00:01:23]`. Unlabeled continuation lines merge into the previous turn; header lines such as "主持人：张三" or "会议主题：…" stay separate instead of being mistaken for speakers.
- **Attendee candidate pool**: paste names in bulk (space / newline / 、 / comma separated) or add them one by one; optionally tick "本次会议人员" (this meeting's attendees) to scope mapping and recommendations.
- **Smart recommendations**: when a turn contains a self-introduction like "我是某某" ("I am …") or "我是某部的某某" ("I am … from … department"), the tool recommends a name from the pool with a confidence level and the clue it used; all high-confidence recommendations can be confirmed in one click.
- **One-to-one mapping**: each speaker maps to one attendee; assigning an already-used name asks for confirmation, and reassigning returns the previous speaker to unmatched.
- **Second confirmation pass**: choose which speakers take part in the cleanup and add role labels; unselected speakers keep their original labels.
- **Linked original-text preview**: mapping overview, transcript flow, and speaker details side by side; clicking a speaker jumps to the segment nearest your current reading position. Search, sorting, unmatched-only / current-speaker-only, and context filters are included.
- **Batch replacement rules**: applied after name mapping — handy for homophone and terminology fixes. Rules can be reordered, grouped, previewed with replacement counts, and exported / imported as JSON.
- **Export**: fine-tune the result inline, then export TXT (with UTF-8 BOM), DOCX (speaker names in bold), or a matching report (summary, per-speaker details, unmatched list, rule list); one-click copy is also available.
- **Local cache**: transcript, mappings, candidate pool, rules, and preferences such as font size are auto-saved to browser `localStorage` and survive reloads; undo / redo covers mistakes.
- **Shortcuts**: `Ctrl/Cmd + Enter` extracts speakers, `Ctrl/Cmd + Shift + Enter` generates the cleaned text, `[` / `]` jump to the previous / next unmatched speaker.
- A full user manual ships as `manual.html` (open it from the "使用手册" link or the help dialog).

### Tech stack

A pure static site with zero dependencies and no build step: vanilla HTML, CSS, and JavaScript. DOCX reading (ZIP central-directory parsing plus `DecompressionStream` over `word/document.xml`) and writing (hand-rolled stored-ZIP plus Word XML) happen entirely in the browser — no third-party libraries, no CDN.

### How to run

Either way works:

1. Open `index.html` directly in a browser.
2. Serve the folder statically:

   ```bash
   python3 -m http.server 8000
   # then open http://localhost:8000/
   ```

No installation, no login, no network needed. (DOCX import relies on the browser's built-in `DecompressionStream`, supported by all mainstream modern browsers.)

### Privacy

All data lives only in your browser's `localStorage` and is never sent anywhere. It does not follow you to another computer; batch rules can be carried over via JSON export / import.

### Project layout

```
index.html      Main page
manual.html     User manual
css/style.css   Styles
js/parse.js     Speaker extraction and recommendation clues
js/logic.js     Mapping, rules, generation, report logic
js/docx.js      DOCX read/write (no external dependencies)
js/app.js       State, persistence, rendering, interaction
```

### License

MIT — see [LICENSE](LICENSE).
