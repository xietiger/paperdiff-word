# PaperDiff：代理修改论文的可视化审阅器

> **PaperDiff Word 说明**：本项目的实际实现只处理 `.docx`。本文中关于 TeX、LaTeX、BibTeX 或编译 PDF 的段落仅保留为 PaperDiff 完整版的早期设计背景，不属于本工具当前功能。

## 0. 已确认的工作流

论文原件可能是 `.docx`，也可能是包含 `main.tex`、图片和 `.bib` 的 LaTeX 工程。两种格式都按同一流程处理：

```text
原始 DOCX / TeX 工程
        |
    首次导入
        |
        v
本地可编辑工作 HTML（含源映射）
        |
   Agent 多轮修改
        |
        v
HTML 版本链 + 每版双栏差异
        |
   用户确认最终版
        |
    差异翻译与校验
        |
        v
回写原 DOCX / TeX 工程
```

关键约束：

1. 首次渲染成功后立即把工作 HTML、资源、源映射和原文件快照全部存到本地；
2. 代理修改的是 `work/current.html`，不直接修改原 DOCX 或 `.tex`；
3. 每个审阅版本都保存完整工作 HTML，而不是只保存视觉截图；
4. 每个版本仍保存其父版本，浏览器默认显示“父版本 / 当前版本”双栏；
5. 用户确认前，原文件保持只读；用户确认后才进入最终回写流程；
6. 回写通过“语义补丁”完成，不把 HTML 重新导出成一份新 DOCX 或新 TeX 工程，否则会丢失样式、宏、域代码、交叉引用和目录；
7. 内容版本与模板版本分开保存，用户可在定稿时重新选择模板；
8. 最终选择写回 `.tex` 时跳过 DOCX 模板导出，只应用内容级源码修改。

## 1. 结论

截至 2026-11-20 的调研，没有找到一个现成工具能够同时满足以下全部需求：

1. 跟随 Codex / Claude Code / DeepSeek Harness 的本地文件修改自动保存批次；
2. 渲染整篇论文，包括图、表、公式、脚注和交叉引用；
3. 每次显示“当前版本相对父版本”的可视化差异；
4. 左右双栏阅读；
5. 本地保留可置顶、可自由打开的版本链；
6. 支持高亮、划线和变更说明；
7. 同时支持 DOCX 与 TeX，并允许在 HTML 工作副本上多轮修改后回写原件；
8. 用户可直接替换图片、调整表格和公式；
9. 初始化时选模板，定稿后可更换模板并在本地导出 DOCX。

最接近的四类工具分别解决了其中一部分：

| 工具 | 已解决的问题 | 仍缺少的关键能力 |
|---|---|---|
| [latexdiff](https://github.com/ftilmann/latexdiff) | LaTeX 论文级差异，支持公式和图片的差异标记 | 不是常驻 Web 审阅界面，没有代理事件、双栏版本浏览和本地版本链 |
| [git-latexdiff-web](https://github.com/am009/git-latexdiff-web) | 上传两个 Overleaf 工程，生成带修订标记的 PDF；可本地 Docker 运行 | 只有一次性的前后工程输入，差异合在一个 PDF 里，没有持续版本链和双栏阅读 |
| [docx-diff-viewer](https://github.com/TreyWB/docx-diff-viewer) | 两个 DOCX 的纯浏览器双栏文本比较 | 主要基于 Mammoth 转 HTML 和通用文本 diff，排版、公式及完整论文语义不够可靠 |
| [Overleaf History / Track Changes](https://docs.overleaf.com/writing-and-editing/history-and-versioning) | 云端版本历史、版本标签、修订模式和评论 | 云端产品；修订体验以 LaTeX 编辑区为核心，不是面向本地编码代理的双栏渲染审阅 |

因此，推荐新建 **PaperDiff**：一个本地优先的论文审阅工具，配一个很薄的 Codex 插件。

## 2. 产品形态

### 2.1 不做成单纯的 Codex 插件

Codex 插件很适合承载 Skill、Hook 和 MCP 工具，但截图渲染、长任务、文档编译、版本存储和本地浏览器页面不适合全部塞在插件生命周期里。插件应是入口，不是产品主体。

推荐组合：

```text
Codex 插件 / Claude Hook / DeepSeek 适配器
                         |
                   事件与命令
                         v
              PaperDiff 本地守护进程
       +---------+---------+----------+----------+
       |         |         |          |          |
   工作副本   版本存储   语义差异   文档渲染   最终回写
       |         |         |          |          |
       +---------+---------+----------+----------+
                         |
                   SSE / WebSocket
                         v
              本地浏览器审阅界面
```

好处：

- 一个核心服务同时支持多种代理；
- 浏览器只是展示层，关闭后版本仍持续记录；
- 可以直接读取本地工程、调用 TeX 编译器和处理 DOCX；
- 默认离线，论文内容不需要上传到云端；
- 后续可以替换解析器或差异算法，不影响代理接入。

### 2.2 面向 Codex 的标准接入

Codex 插件包含：

- `skills/paper-review/SKILL.md`：告诉 Codex 当前论文工程的结构、检查点规则和手动兜底命令；
- `hooks/hooks.json`：监听文件修改与轮次结束事件；
- `.mcp.json`：提供项目定位、差异摘要、手动检查点和审阅 URL 等工具；
- 一个 `paperdiff event` 转发脚本：把 Hook 输入交给本地守护进程。

Codex 官方文档确认插件可同时打包 Skill、MCP 和生命周期 Hook；桌面端支持 `PostToolUse` 与 `Stop` 等事件。Hook 可执行本地命令，但存在以下限制：

- 非托管 Hook 必须由用户审查并信任后才会运行；
- 带生命周期 Hook 的插件当前只支持手动安装的 Codex Desktop 插件，不适合作为公共插件商店版本；
- Hook 没有直接的“打开浏览器”输出协议，因此自动跳转由 Hook 调用本地 CLI 完成，而不是依赖 Hook 的 stdout。

参考：

- [Package your plugin](https://developers.openai.com/plugins/build/plugins)
- [Hooks](https://learn.chatgpt.com/docs/hooks)

因此第一版按“本地安装的个人/团队插件”设计。MCP 工具可以独立调用，Hook 则负责在 Codex 的编辑和轮次结束事件上形成自动闭环。

## 3. 目标用户流程

### 3.1 首次初始化

```bash
paperdiff init
paperdiff doctor
paperdiff serve
```

用户在论文目录执行 `init`，选择：

- 主文档：`paper.docx`，或带 `main.tex`、图片、`.bib` 的完整 LaTeX 工程；
- 模板 / 排版规则；
- 图片和参考文献目录；
- 自动跳转策略；
- 忽略目录，例如 `.git`、`build`、中间 LaTeX 文件。

首次导入会：

1. 把原始文件和资源保存为只读快照；
2. 解析 DOCX OOXML 或 TeX 工程，建立 DocumentTree；
3. 生成 `work/baseline.html` 和 `work/current.html`；
4. 生成 HTML 节点、DocumentTree 节点与原文件 source span 的映射；
5. 完成首次渲染和自检；
6. 原子提交初始版本 `v1`，然后打开本地审阅页。

生成项目配置 `.paperdiff/config.toml` 和本地数据目录 `.paperdiff/data/`。

### 3.2 日常修改

1. 用户让 Codex 修改论文工作副本；
2. `PostToolUse` 发现 `work/current.html` 或受管资源被修改，将当前轮次标记为 dirty；
3. 同一轮结束触发 `Stop`；
4. 守护进程等待文件稳定，校验 HTML 工作副本契约和内容哈希；
5. 如果内容有变化，把当前 HTML 保存成不可变新版本；
6. 与本轮父版本做语义差异；
7. 刷新页面渲染并校验可回写性；
8. 自动打开或聚焦本地审阅页；
9. 页面显示版本 `v12` 相对 `v11` 的双栏差异。

自动跳转不应在每次 `apply_patch` 后触发，否则一轮修改中出现大量中间半成品。默认策略是“一轮代理对话产生一个版本”，并允许配置为更细粒度。

代理在审阅期间只应修改：

- `work/current.html`；
- 受管图片资源目录中由用户主动替换的文件；
- 经 PaperDiff 显式开放的资源清单。

DOCX 和 `.tex` 原件在审阅期写入锁定清单。Codex 的 `PreToolUse` 可拦截对原件的直接修改，并提示改用工作 HTML。最终回写由 PaperDiff CLI 内部完成，不经过代理的普通写文件权限。

这里的“锁”是工作流约束，不是安全沙箱：它能拦截常规 `apply_patch` 和明显的 shell 重定向，但无法把同一操作系统用户下的恶意进程彻底隔离。需要强度更高的保证时，可把原文件快照放进权限更严格的本地目录。

### 3.3 阅读与定位

- 左栏固定显示父版本，右栏显示当前版本；
- 点击右侧变更列表，两栏同步滚动到对应块；
- 用户可点选图片、表格或公式进入对应的对象编辑入口；
- 版本可置顶，置顶只改变显示位置，不改变版本父子关系。

### 3.4 确认与回写

用户点击“落实到原文件”后：

1. 检查原件哈希是否仍与首次导入快照一致；
2. 比较 `baseline.html` 与最新 `current.html`，生成语义补丁；
3. 检查每个变更是否受 DOCX / TeX 回写器支持；
4. 在临时副本上执行 dry-run，生成实际文件 diff；
5. 对 DOCX 检查 OOXML 结构、关系和图片；对 TeX 检查引用、资源并尝试编译；
6. 用户确认 dry-run 结果；
7. 把目标文件写到同目录临时文件，`fsync` 后原子替换；
8. 把原件旧版本和回写报告存入本地对象库；
9. 把本轮审阅标记为 `applied`，记录目标文件哈希。

如果原件在导入后被其他软件修改，不自动覆盖，而是停在冲突检查页。若 HTML 中有无法安全翻译的改动，也只生成报告，不执行部分回写。

点击确认前必须先选择终态：

- “写回我的 `.tex`”：只应用内容级修改，不执行 DOCX 模板导出；
- “导出 DOCX”：允许在此时更换模板，并使用最终模板在本地排版。

详细流程见第 17 节。

## 4. 文档模型与差异策略

### 4.1 不做整页像素 diff

PDF 整页截图 diff 无法可靠回答“哪个词语被改了”“哪个表格单元变了”“公式为什么变化”，也难以稳定定位到可编辑的语义块。

PaperDiff 先解析成统一语义树，再做结构性 diff，最后把差异映射回 HTML：

```text
DOCX / Markdown / LaTeX
          |
        Parser
          v
DocumentTree
  ├── section
  ├── heading
  ├── paragraph(runs)
  ├── list
  ├── equation(mathml, latex)
  ├── figure(image hash, caption)
  ├── table(rows, cells, merged ranges)
  ├── footnote
  └── citation / reference
          |
       Diff Engine
          v
ChangeMap + RenderTree
```

源映射至少包含：

```ts
interface SourceAnchor {
  format: "docx" | "tex";
  file: string;               // word/document.xml 或 sections/method.tex
  part?: string;              // DOCX part 名
  paragraphId?: string;
  runId?: string;
  tableId?: string;
  cellId?: string;
  start?: number;             // TeX 原始字符范围
  end?: number;
  assetRef?: string;
}
```

HTML 上的每个可编辑语义节点使用稳定属性保存映射：

```html
<p
  data-pd-id="pd:para:4f31"
  data-pd-kind="paragraph"
  data-pd-source="word/document.xml:p12">
  ...
</p>

<math
  data-pd-id="pd:eq:0a27"
  data-pd-source="sections/method.tex:122:5-124:18"
  data-pd-latex="\frac{a}{b}">
  ...
</math>
```

浏览器渲染这个 HTML；代理也编辑这个 HTML。它是“可审阅工作副本”，不是一份脱离源文件的独立网页。

### 4.2 统一文档树的建议形状

```ts
type NodeId = string;

type PaperNode =
  | { id: NodeId; kind: "heading"; level: number; text: string }
  | { id: NodeId; kind: "paragraph"; runs: Run[] }
  | { id: NodeId; kind: "equation"; latex?: string; mathml?: string; display: boolean }
  | { id: NodeId; kind: "figure"; assetHash: string; captionIds: NodeId[] }
  | { id: NodeId; kind: "table"; rows: TableRow[]; styleFingerprint: string }
  | { id: NodeId; kind: "list"; ordered: boolean; items: Paragraph[] };

interface Paragraph {
  id: NodeId;
  runs: Run[];
  semanticRole?: "abstract" | "body" | "caption" | "reference" | "tableText";
  styleFingerprint?: string;
  source: SourceAnchor;
}
```

结构 id 只用于当前版本内部。跨版本匹配必须依赖语义锚点，不能直接复用解析时的序号，否则在段落插入后几乎所有 id 都会错位。

### 4.3 跨版本匹配

差异分三层：

1. **块级对齐**：标题层级 + 文本相似度 + 图片哈希 + 表格标题 + 相邻块上下文。
2. **内容差异**：中英文分词后的词级 diff；表格按单元 diff；公式按规范化 LaTeX / MathML diff。
3. **渲染标记**：把 before/after 字符范围绑定到对应的 HTML DOM 节点。

块级对齐建议：

- 完全相同的规范化哈希直接配对；
- 标题使用“标题路径 + 标题文本 + 层级”；
- 表格先用表题、列数和列标题识别，再逐单元比较；
- 图片用 SHA-256 判同一资源，再用感知哈希识别压缩或格式转换造成的视觉近似；
- 段落用 simhash / Jaccard + 编辑距离二次确认；
- 高相似但位置变化标为“移动”；
- 低相似块标为删除 + 新增，不强行配对。

### 4.4 各类内容如何显示

| 内容 | 主显示 | 辅助说明 |
|---|---|---|
| 普通文字 | 新增绿色底 / 下划线，删除红色删除线，替换黄色 | 悬停显示旧文、新文和词级差异 |
| 标题 | 标题文字 diff | 同时显示层级变化，例如 H2 → H3 |
| 表格 | 双栏保留完整表格，变动单元高亮 | 支持新增 / 删除行列和合并单元变化摘要 |
| 图片 | 双栏在相同位置显示旧图与新图 | 图片边框变色；可打开叠图滑块比较 |
| 公式 | 同行显示新旧公式；整式变化先标整式 | 详情面板显示规范化 LaTeX 的词元 diff |
| 图注 / 表注 | 按普通文字 diff | 与对应图表建立跳转关系 |
| 脚注 | 正文标记 + 脚注内容双 diff | 点击标记跳到脚注 |
| 参考文献 | 条目级匹配，再做字段 / 文字 diff | 引用编号、交叉引用单独提示 |
| 样式变化 | 页面元素轮廓提示 | 显示“字号：五号 → 小四”“行距：1.5 → 2.0”等 |

MVP 中公式不必一开始做到数学符号级可点击 diff。可靠的折中是“整式标出 + LaTeX 词元明细”，避免 MathML 重建后 DOM 映射不稳定。

### 4.5 HTML 工作副本契约

工作 HTML 必须满足以下规则：

- 页面结构、CSS 和资源由 PaperDiff 管理；
- 代理通过 `data-pd-*` 定位节点，不依赖容易变化的 CSS 选择器；
- 普通文本只能改文字，不删除承载映射的容器；
- 公式同时保留渲染结果和原始 LaTeX；
- 图片以资源哈希引用，不在 HTML 中内嵌 base64；
- 表格完整保留行列与合并信息；
- 不允许运行内联脚本；
- 代理新增内容时必须给出合法节点类型和父节点；
- 每次保存后执行 HTML 结构校验，发现映射丢失立即标红该版本。

工作 HTML 不是任意网页。PaperDiff 提供稳定模板和 `paperdiff inspect` 命令，让代理能看见合法节点、当前源文件和可编辑范围。

## 5. 渲染方案

### 5.1 优先复用 `toword3`

`toword3` 已有较完整的论文 DOCX 前端模型和纸页预览：

- `packages/layout/src/index.ts` 的 `analyze()` 输出段落、行内 run、表格、图片、MathML 公式和语义角色；
- `packages/layout/src/parse.ts` 处理 OOXML、图片关系、表格、编号、脚注和公式；
- `web/fmt/src/core/preview.ts` 已能把块模型画成 A4 页面，处理图表公式、分页、页码和表格样式。

PaperDiff 第一阶段直接提取这两个模块为独立渲染包，避免重复开发 DOCX 解析器。

注意不要把服务端的 DOCX 改写 / 导出能力意外打进公开前端包。当前 `toword3` 已有 leak check，新工具应保留同等级隔离。

### 5.2 格式优先级

| 阶段 | 格式 | 理由 |
|---|---|---|
| MVP | `.docx` | 直接复用 toword 的成熟解析与纸页预览，覆盖图和公式 |
| MVP | `.tex` + assets + `.bib` | 建立源映射 HTML；复杂版面可同时保留真实编译 PDF 参考视图 |
| 1.1 | `.md` | 作为同一工作 HTML 模型的补充输入 |
| 后续 | `.typ` / Quarto | 使用各自 AST 或编译映射接入统一模型 |

不建议第一版同时把所有格式做到生产级。优先支持一条完整链路，先把版本、差异和代理自动跳转闭环跑通。

### 5.3 LaTeX 渲染与源映射

LaTeX 论文有两条可选渲染路线：

- **完整编译 PDF**：版面最真实，适合最终稿；通过 PDF.js 文本层和 SyncTeX 把差异块定位到页面。
- **源映射 HTML**：交互差异和代理修改都更容易；复杂宏包、浮动体和期刊模板的版面不保证与编译 PDF 完全一致。

`.tex` 不再被推迟到“后续才支持”。首次导入时即生成源映射 HTML，并把项目中的 `\input` / `\include`、图片、`.bib` 和主文件纳入工作区。建议同时保留两种视图：

- “Paper”视图：真实 PDF 页面；
- “Review”视图：结构化 HTML，便于精确高亮和对象编辑。

“Paper”视图用于核对最终排版；“Review”视图才是代理编辑和版本系统的主工作副本。

## 6. 版本存储

### 6.1 存储原则

- 内容寻址：相同文件只存一次；
- 版本不可变：已保存版本永远不被覆盖；
- 元数据与内容分离：SQLite 存版本关系，对象目录存原始文件和渲染缓存；
- 默认可恢复：删除、清空缓存不能误删正在被版本引用的对象；
- 不需要强迫用户把论文仓库改成 Git，但可以记录当前 Git commit 作为附加上下文。

### 6.2 目录建议

```text
.paperdiff/
  config.toml
  work/
    baseline.html          首次导入后的规范渲染
    current.html           代理持续修改的唯一 HTML
    source-map.json        HTML → DocumentTree → 原文件映射
    project.json           主文件、格式、资源清单和版本信息
    template.json          当前正文预览与默认导出模板
    style-checkpoints/     不可变模板快照
  data/
    index.sqlite
    originals/             首次导入时的 DOCX / TeX 工程只读快照
    objects/
      sha256/
        ab/
          abcdef...
    versions/
      <version-id>/
        work.html          该版本的不可变 HTML
        template.json      该版本使用的模板快照
        manifest.json
        changes.json
    renders/
      <version-id>/
        document.json
        page-1.html
        assets/
    logs/
  state/
    daemon.json
```

### 6.3 版本记录

每个版本至少保存：

```ts
interface Version {
  id: string;                 // v000012 或 ULID
  projectId: string;
  parentId: string | null;
  turnId: string | null;
  sessionId: string | null;
  agent: "codex" | "claude-code" | "deepseek" | "manual" | "unknown";
  title: string;              // 代理最后一条回复摘要，可在 UI 编辑
  createdAt: string;
  workHtmlHash: string;
  sourceSnapshotHash: string;
  baselineHtmlHash: string;
  templateHash: string;
  styleCheckpointId: string;
  rendererVersion: string;
  pinned: boolean;
  status: "ready" | "rendering" | "invalid" | "applied" | "failed";
}
```

每轮代理修改只产生一个版本。相同 `workHtmlHash` 不重复创建版本。一个版本可以包含 HTML 和受管资源变化，但 UI 的“相对上一个版本”默认沿 `parentId` 比较。

### 6.4 为什么不用裸 Git 作为唯一存储

Git 很适合版本内容，但不直接提供：

- 置顶顺序；
- 每轮会话 / turn 与版本的关系；
- 渲染缓存失效；
- 大图片和 DOCX 的本地并发写入；
- UI 所需的快速列表与全文检索。

可采用 Git 作为可选镜像，但 PaperDiff 自己的 SQLite + 内容寻址对象库仍是主存储。

### 6.5 原件锁与回写事务

审阅期间：

- 原始 DOCX / TeX 文件保存到对象库；
- `project.json` 记录原件 SHA-256 和只读锁；
- Codex Hook 拒绝代理直接修改原件；
- 所有人工和代理修改都落到 `work/current.html`。

回写期间：

- 重新读取原件并比较哈希；
- 从 HTML 语义树生成针对原件的结构化补丁，不整体重新序列化论文；
- 先在临时目录生成候选结果；
- 校验通过后原子替换；
- 原版本永久保留，可一键恢复；
- 失败时不留下“写了一半”的 DOCX 或 TeX 文件。

DOCX 回写优先修改 OOXML 的段落、run、表格单元和关系部件；TeX 回写优先修改主文件和 `\input` / `\include` 指向的文件。图片、公式、交叉引用和参考文献均需单独校验。

## 7. 浏览器界面

### 7.1 布局

```text
+------+---------------------+---------------------+-------------------+
| PD   | 抽屉（可收起）      | 论文名 · v12 · 变化统计                   |
| [▣]  | 当前论文 / 版本链   +---------------------+-------------------+
| 首页 | 比较 / 模板 / 修稿  | 旧版本 v11          | 新版本 v12        |
| 版本 | 对象操作 / 定稿     |                     |                   |
| 比较 | 显示与适配          | A4 第 1 页          | A4 第 1 页        |
| 修稿 |                     | 标题 / 摘要 / 图    | 标题 / 摘要 / 图  |
| 导出 |                     |                     |                   |
+------+---------------------+---------------------+-------------------+
```

左侧图标栏常驻，所有按钮与设置集中在可收起的抽屉中。抽屉默认收起，点击面板按钮或按 `⌘B` / `Ctrl+B` 展开；收起后双栏论文占满整个窗口。

### 7.2 交互

- 双栏使用“块锚点 + 页锚点”同步滚动，而不是按滚动百分比同步；插入大段内容后仍然能对齐。
- 悬停一个变化时，两侧对应元素和连接线一起强调。
- 右上角显示变化统计：新增、删除、替换、移动、图表、公式。
- 变更列表支持按类型、章节、代理版本筛选。
- 支持“只看变化”和“看完整论文”切换。
- 图表与公式始终渲染真实内容，不降级成纯文本。
- “下一条 / 上一条变化”键盘操作为 `n` / `p`。

### 7.3 变更定位

定位信息不能只存屏幕坐标或 HTML 选择范围，应保存稳定的内容块和页面锚点：

```json
{
  "versionId": "v12",
  "side": "new",
  "blockId": "b_128",
  "quote": "模型在低资源条件下...",
  "start": 7,
  "end": 24,
  "textHash": "..."
}
```

新版本中优先按 `blockId` 找，找不到再按 quote 和文本哈希恢复显示位置。该定位仅用于版本比较和对象选择，不生成额外的审阅对象。

## 8. Codex 事件适配

### 8.1 推荐 Hook 配置

```json
{
  "hooks": {
    "PreToolUse": [
      {
        "matcher": "Bash|Edit|Write|apply_patch",
        "hooks": [
          {
            "type": "command",
            "command": "paperdiff event --agent codex --event guard-sources",
            "timeout": 10
          }
        ]
      }
    ],
    "PostToolUse": [
      {
        "matcher": "Bash|Edit|Write|apply_patch",
        "hooks": [
          {
            "type": "command",
            "command": "paperdiff event --agent codex --event dirty",
            "async": true,
            "timeout": 10
          }
        ]
      }
    ],
    "Stop": [
      {
        "hooks": [
          {
            "type": "command",
            "command": "paperdiff event --agent codex --event stop",
            "timeout": 30
          }
        ]
      }
    ],
    "SessionEnd": [
      {
        "hooks": [
          {
            "type": "command",
            "command": "paperdiff event --agent codex --event session-end",
            "timeout": 3
          }
        ]
      }
    ]
  }
}
```

`guard-sources` 检查 `tool_input` 中的文件路径或 shell 命令。若目标属于锁定的 DOCX / TeX 原件，就返回拒绝：

```json
{
  "hookSpecificOutput": {
    "hookEventName": "PreToolUse",
    "permissionDecision": "deny",
    "permissionDecisionReason": "PaperDiff is in review mode. Edit .paperdiff/work/current.html instead. Apply the verified result to the original only through `paperdiff apply`."
  }
}
```

真实实现需按 Codex 当前 Hook schema 校验。`PreToolUse` 用于阻止代理直接写原件；`PostToolUse` 只用于标记工作 HTML 或受管资源的 dirty 状态；真正快照放在 `Stop`。`SessionEnd` 只补偿最后一次未落盘状态，不能依赖它作为主触发。

### 8.2 自动跳转

`Stop` Hook 调用：

```bash
paperdiff event --agent codex --event stop
```

守护进程完成快照后：

1. 若审阅页已打开，通过 SSE 推送 `version.created`，页面原地切到 `v12`；
2. 若没有打开的审阅页，按配置调用平台打开命令：
   - macOS：`open <url>`；
   - Windows：`start <url>`；
   - Linux：`xdg-open <url>`；
3. 若平台打开失败，则只在 Codex 中输出本次版本 URL 和错误，不阻塞代理；
4. URL 使用 `/p/<project>/v/<version>?compare=<parent>`，保证重新打开时落在同一组比较。

默认只在“内容确实变化且新版本渲染成功”时跳转。版本生成失败时显示错误页或保持当前页，不让用户看到旧内容冒充新版本。

### 8.3 Skill 的职责

Skill 不负责计算 diff，只提供稳定约定：

- 修改前若项目尚未初始化，执行 `paperdiff init`；
- 只修改 `work/current.html`，不修改原 DOCX 或 `.tex`；
- 使用 `paperdiff inspect` 查看合法节点与原文件映射；
- 修改后优先让 Hook 自动记录；
- 若当前代理不支持 Hook，运行 `paperdiff checkpoint -m "本轮修改说明"`；
- 不手改 `.paperdiff/` 下生成的文件；
- 用户要求在网页审阅时提供 `paperdiff open --compare-parent`。

### 8.4 MCP 工具

MCP 由插件内置的本地 stdio 服务提供：

| 工具 | 用途 |
|---|---|
| `paperdiff_projects` | 列出本机导入的项目 |
| `paperdiff_locate` | 解析项目并返回可编辑工作 HTML 路径 |
| `paperdiff_checkpoint` | 手动创建版本 |
| `paperdiff_diff_summary` | 给代理返回本轮结构化差异摘要 |
| `paperdiff_review_url` | 返回指定版本的本地审阅 URL |

## 9. 其他代理

核心接口不依赖 Codex 专有对象：

```bash
paperdiff event --agent codex --event stop --stdin
paperdiff event --agent claude-code --event stop --stdin
paperdiff event --agent deepseek --event stop --stdin
paperdiff checkpoint -m "人工检查点"
```

事件输入可接收：

```json
{
  "cwd": "/path/to/paper",
  "session_id": "session-123",
  "turn_id": "turn-456",
  "last_message": "本轮修改说明"
}
```

- Claude Code：使用其 Stop / PostToolUse Hook 映射到相同 CLI；
- DeepSeek Harness：优先用其命令 Hook；没有 Hook 时由 Skill / 外层 wrapper 在命令结束时调用；
- 无 Hook 的代理：可由 `paperdiff watch` 监听文件，或包装启动命令，在进程退出时检查点。

这样不会把产品锁死在 Codex 的事件格式上。

## 10. 安全与隐私

论文默认属于敏感数据，所有联网能力必须显式打开。

- 守护进程只绑定 `127.0.0.1`；
- UI 和 API 同源；
- 所有写操作带 CSRF token；
- Cookie 使用 `HttpOnly`、`SameSite=Strict`；
- 不加载远程字体、脚本和公式渲染器；
- 图片、DOCX 和 PDF 不经过第三方服务；
- 日志默认不含论文全文；
- 项目目录可在 UI 中一键清除渲染缓存；
- 任何未来云端同步功能默认关闭，并单独说明上传内容。

## 11. MVP 范围

### 必须完成

- 本地 CLI、守护进程和 Web UI；
- `.docx` 与 `.tex` 主文档，首次导入后立即保存本地工作 HTML；
- Codex 本地插件（Skill + MCP + Hook）；
- 一轮修改一个版本；
- 代理只修改 `work/current.html`，原件在审阅期间锁定；
- 初始化时选择模板，定稿时可重新选择模板；
- 版本时间线与置顶；
- 左旧右新的完整论文渲染；
- 段落、标题、表格单元、图片和公式对象级差异；
- 图片替换，以及表格边框、列宽、宽度、字号和单元内容的可视化调整；
- 公式 MathLive / LaTeX 编辑和编号调整；
- 文字高亮、删除线和变更说明；
- 自动刷新，必要时自动打开；
- TeX 终态：把内容修改写回原 `.tex` 和关联文件；
- DOCX 终态：使用最终选择的模板在本地导出 DOCX；
- 用户确认后执行 dry-run、原子写入并保留回写报告；
- 内容哈希去重、失败恢复和离线运行。

### 暂不放进 MVP

- 多人实时协作；
- 云端账户与同步；
- 所有复杂 LaTeX 宏包的语义 HTML 渲染；
- HTML 中任意结构都能无损回写；
- 公共插件市场发行；
- PDF 像素级 diff。

## 12. 里程碑

### M1：双格式导入与工作 HTML

- 从 `toword3` 抽出 DOCX → DocumentTree → 纸页 HTML；
- 建立 TeX 工程解析、资源展开和源映射 HTML；
- 首次导入后本地保存 `baseline.html`、`current.html` 和 `source-map.json`；
- 接入内置模板、DOCX 模板提取和初始模板选择；
- 做版本时间线假数据和双栏 UI；
- 文字 / 表格 / 图片 / 公式变化标记；
- 完成 100 页论文的滚动和缩放测试。

验收：同一篇论文的 DOCX 与 TeX 两种导入结果都能在浏览器中完整显示；工作 HTML 改字后能重新渲染，并能从变更列表跳到具体图表或公式。

### M2：真实版本链

- 内容寻址对象库、SQLite 元数据；
- CLI `init`、`checkpoint`、`list`、`open`；
- 一轮修改一版本；
- 代理只写工作 HTML，原件由 Hook 锁定；
- 置顶、比较任意版本、缓存失效。

验收：连续 20 轮代理修改 HTML 后，每个版本都能离线打开，父版本正确，原 DOCX / TeX 哈希保持不变。

### M3：Codex 自动闭环

- 本地插件与 Hook；
- dirty 标记、Stop 快照、去抖和去重；
- SSE 原地刷新、自动跳转；
- 手工检查点兜底。

验收：Codex 只用 `apply_patch` 修改 `work/current.html`，每轮结束自动出现一个新版本；直接修改原件的尝试被拒绝；没有实际变化时不创建空版本，也不重复跳转。

### M4：对象编辑

- 图片本地替换、尺寸和裁切；
- 表格边框、列宽、宽度、字号和内容编辑；
- 公式 MathLive / LaTeX 编辑与编号；

验收：用户可在网页替换图片、调整表格和编辑公式，修改进入下一轮版本并安全写回。

### M5：最终回写

- DOCX OOXML 原子回写与图片关系更新；
- TeX 主文件及 `\input` / `\include` 文件补丁；
- HTML → 原件的 dry-run、冲突检查和恢复点；
- 定稿模板切换与本地 DOCX 排版；
- TeX 终态跳过 DOCX 模板导出；
- Paper / Review 两种视图；
- 回写报告与 `applied` 状态。

验收：用户在未经任何中间人工修改的副本中分别完成 10 轮 DOCX 和 10 轮 TeX 修改，确认后回写成功；样式、公式、图、表和引用保持原结构，失败时原件不变。用户更换模板后能在本地导出风格不同的 DOCX。

### M6：其他代理、Markdown 与本地化收口

- DeepSeek 与 Claude Code 适配器；
- Markdown 原生语义树；
- 备份、迁移和项目诊断。
- 断网、无 CDN、无云端渲染服务条件下完成全流程。

## 13. 关键验收用例

1. 修改一个中文段落中的两个词，左右两侧对应块精确高亮；
2. 在段首插入一整段，旧页面不因为序号偏移而全部标红；
3. 修改表格一个单元、插入一行、修改表题，三类变化能区分；
4. 替换图片但保留图号，显示旧图和新图；
5. 修改公式中的一个下标，至少标出整式和 LaTeX 变化；
6. 同一轮修改多个文件，只生成一个版本；
7. Stop 与 SessionEnd 都触发时，不生成重复版本；
8. 20 个版本、200 张图片、100 页论文时仍能快速打开最近两组；
9. 浏览器关闭后代理继续工作，重新打开仍能看到版本；
10. 无网络、无远程字体和无 CDN 时完整可用；
11. 代理尝试写 DOCX 或 `.tex` 原件时被拦截；
12. HTML 中只修改一个段落，最终只补丁到原文件对应段落；
13. 用户在回写前修改原件，系统报告哈希冲突且不覆盖；
14. 回写中途失败时，原 DOCX / TeX 文件保持不变；
15. 替换一张图片后，DOCX 关系或 TeX 图片路径正确更新；
16. 调整表格格线、列宽和字号后，最终 DOCX 与 HTML 预览一致；
17. 在公式编辑器中修改下标，最终分别写回 OMML 或 TeX 数学环境；
18. 定稿时从内置模板切到导入模板，旧内容版本不丢失；
19. 最终选择写回 `.tex` 时不进入 DOCX 模板导出；
20. 断网环境仍能导入、预览、修改、编译和导出。

## 14. 建议的代码结构

```text
paperdiff/
  apps/
    daemon/               本地 HTTP、SSE、项目生命周期
    web/                  版本时间线、双栏审阅、对象编辑
  packages/
    core/                 DocumentTree、Version、ChangeMap 类型
    snapshot/             哈希、对象库、SQLite
    diff/                 块对齐、文字 / 表格 / 图片 / 公式差异
    render-docx/          从 toword3 抽出的 DOCX 解析与纸页渲染
    render-markdown/       Markdown → DocumentTree
    render-latex/          TeX 工程解析、资源展开、HTML 和 PDF 参考渲染
    templates/             内置模板、DOCX 模板提取、样式方案和模板快照
    editors/               图片、表格、公式的结构化编辑操作
    export-docx/           最终模板排版与本地 DOCX 导出
    workhtml/              HTML 工作副本契约、校验与节点 API
    writeback/             HTML 语义补丁 → DOCX / TeX，dry-run 与原子写入
    cli/                   init / serve / checkpoint / open / doctor
  plugins/
    codex/
      plugin.json
      hooks/hooks.json
      skills/paper-review/SKILL.md
      scripts/event.mjs
      mcp.json
  vendor/
    toword3/             内置布局、解析、引用处理及生产依赖
  docs/
```

## 15. 第一项工程决策

MVP 直接内置以下运行时代码，而不是在安装时引用外部 `toword3`：

- `toword3/packages/layout/src/index.ts`
- `toword3/packages/layout/src/parse.ts`
- `toword3/packages/layout/src/template.ts`
- `toword3/web/fmt/src/core/preview.ts`
- `toword3/web/fmt/src/ui/table.ts`
- `toword3/web/fmt/src/ui/formula.ts`

内置后首先做五件事：

1. 把 `LayoutBlock[]` 固化为稳定的 `DocumentTree`；
2. 为每个可比较节点加稳定的内容指纹和原文件 source anchor；
3. 让渲染函数输出可编辑 HTML 工作副本，并接受差异覆盖层（`ChangeMap`）输出双栏审阅 HTML。
4. 把模板从浏览器草稿升级为项目级不可变样式快照。
5. 把表格和公式编辑结果从“导出请求参数”升级为可版本化、可回写的结构化文档操作。

这是整个项目里复用价值最高、风险最低的起点。

## 16. HTML 工作副本如何最终落到原文件

最终回写不能使用“HTML 另存为 DOCX/TeX”的整份转换。正确做法是三方比较：

```text
baseline.html ──────── 用户/Agent 修改 ────────> current.html
      |                                             |
      |          同一 DocumentTree 模型             |
      v                                             v
 original DocumentTree                      final DocumentTree
      \                                             /
       \------------ semantic patch ---------------/
                            |
                  DOCX Writer / TeX Writer
```

语义补丁只包含：

- 文本替换；
- 段落插入 / 删除 / 移动；
- 标题级别变化；
- 表格单元、行列和合并关系变化；
- 图片替换及资源引用变化；
- 公式 LaTeX / OMML 内容变化；
- 图注、脚注和参考文献变化。

每条补丁都必须带源锚点。最终写回器只接受能定位到原文件结构的补丁。

### DOCX

- 解析原始 `.docx` 的 OOXML 部件，不重建整包；
- 文本修改落回对应 `w:p` / `w:r` / `w:t`；
- 样式、编号、域代码、书签和关系尽可能保持不变；
- 新图片写入 `word/media/`，同步更新 `.rels` 和内容类型；
- OMML 公式保持原生公式结构；
- 先在临时 `.docx` 上操作，并执行 zip 完整性、XML 和关系校验；
- 通过后再原子替换用户原文件。

### TeX

- 建立 `DocumentTree` 时保留每个节点来自哪个文件、哪一行、哪个字符范围；
- 回写时分别修改 `main.tex` 和 `\input` / `\include` 对应文件；
- 保持用户宏、注释、标签和引用键不变；
- 图片和 `.bib` 作为工程资源写入相同项目位置；
- 对涉及 Crossref、标签和引用的改动做一致性检查；
- 在临时工程中运行项目原来的编译命令；
- 编译通过后才原子替换目标文件；失败则展示日志且不覆盖原件。

### 不可无损表达的修改

如果用户或代理在工作 HTML 中做了回写器暂时不能安全表达的改动，例如复杂文本框、嵌入式 Visio、任意 VBA、宏包自定义布局命令，系统应：

1. 在最终检查页标出该改动；
2. 提供保留在 HTML、导出说明或人工处理三种选项；
3. 禁止“静默丢弃”；
4. 未解决前不执行原件写入。

这能保证 PaperDiff 是一个可信的审阅工作台，而不是一个会破坏论文原格式的 HTML 转文档工具。

## 17. 模板、图片、表格、公式与最终导出

### 17.1 内容、样式、终态三个概念必须分开

```text
内容版本：work.html v1 → v2 → v3 → final
样式模板：initial.template.json / final.template.json / template overrides
终态路径：apply source（DOCX 或 TeX） 或 export DOCX
```

- 内容版本决定文字、图片、表格内容和公式。
- 模板决定标题、正文、图题、表题、参考文献、表格样式、纸张、页眉、页码和目录。
- 最终路径决定结果写入用户原来的 `.tex`，还是使用某个模板另外导出 `.docx`。

模板切换不改变内容版本，也不应该让文字差异重新计算。每次版本仍保存一份当时使用的模板快照，以保证旧版本可以按原样重新打开。

### 17.2 首次选择模板

项目初始化时增加模板步骤：

1. 使用内置模板；
2. 导入学校 / 期刊 `.docx` 模板并提取排版参数；
3. 导入已有的 `.paperdiff-template.json`；
4. 从“我的模板”中选择；
5. 复制原文格式作为起点。

模板选择结果保存为：

```text
.paperdiff/work/template.json
.paperdiff/work/template.lock.json
```

其中 `template.json` 是当前模板，`template.lock.json` 记录模板来源、版本、参数哈希和内置预设修订号。

内置模板可直接复用 `toword3` 的 `LAYOUT_PRESETS`，包括中文论文、APA、学位论文、IEEE、Elsevier、MDPI、Wiley、ACS 等现有预设。自定义模板复用 `packages/layout/src/template.ts` 的 `extractProfile()`，但改为完全在本地调用。

模板参数包括：

- 纸张、页边距和分栏；
- 标题、作者、摘要、各级标题、正文、图题、表题和参考文献的文字样式；
- 段落缩进、行距、段前段后；
- 纸张方向、页眉页脚、页码和行号；
- 自动目录与图表索引；
- 公式对齐和编号；
- 三线表 / 全框线、表格线宽、文字字号和宽度策略。

### 17.3 模板切换

用户可以在初始化时选模板，也可以在审阅过程中和最终定稿时切换：

- 默认把同一个模板同时应用到左右两个版本，保证差异只体现内容变化；
- 可选“比较模板变化”，分别用父版本模板和当前模板渲染；
- 切换模板会触发本地整篇重新分页，但不会修改 `current.html` 的文字内容；
- 切换成功后自动生成一次静默的 `style checkpoint`，防止刷新或关闭页面后丢失选择；
- 内置模板升级不直接覆盖项目模板；由用户决定是否迁移。

### 17.4 图片更换与调整

用户可在任一栏的图片上打开本地图片编辑器：

- 选择本机图片替换；
- 保持图片槽位、图号和图题；
- 调整显示宽度、对齐和裁切；
- 对比旧图和新图；
- 查看替换前后资源哈希与尺寸。

本地流程：

```text
用户选择本地图片
      ↓
计算哈希并复制到 .paperdiff/assets/cas
      ↓
更新 HTML 的 data-pd-asset / data-pd-crop / data-pd-size
      ↓
生成一个 manual 内容版本
      ↓
重绘双栏并显示图片变化
```

最终落地时：

- 目标是 DOCX：把图片加入 `word/media/`，更新关系、尺寸、裁切和可用替代文本；
- 目标是 TeX：把图片复制到当前工程的受管图片目录，保留原文件名或生成稳定文件名，更新 `\includegraphics` 路径和尺寸参数；
- 找不到原图片关系或格式无法转换时，停止写入并给出明确错误。

图片不得以 base64 长期内嵌在工作 HTML 中，否则版本体积和回写映射都会失控。

### 17.5 表格调整

MVP 首先复用一键排版工具已经验证过的能力：

- 三线表、全框线、无框线；
- 单条格线增删和线宽；
- 列宽拖动；
- 整表宽度、铺满版心、指定厘米宽度；
- 单表字号；
- 恢复原表格式或按模板格式。

PaperDiff 在此基础上增加内容编辑：

- 单元格文字、段落和强调；
- 表题、表注；
- 增加 / 删除行列；
- 合并 / 拆分单元格；
- 单元格对齐和跨页相关显示。

这些结构操作不能直接靠修改任意 `<table>` DOM 完成。编辑器必须产生结构化 `TableOperation`：

```ts
type TableOperation =
  | { op: "setText"; cellId: string; runs: Run[] }
  | { op: "insertRow"; at: number; cells: Cell[] }
  | { op: "deleteRow"; at: number }
  | { op: "mergeCells"; cells: string[] }
  | { op: "splitCell"; cellId: string }
  | { op: "setRules"; rules: TableRules }
  | { op: "setCols"; cols: number[] }
  | { op: "setSize"; pt: number | null };
```

表格操作先应用到 DocumentTree，再由 DocumentTree 重新生成工作 HTML。这样最终回写时仍能翻译成 OOXML 表格或 TeX `tabular` / 用户使用表格宏的对应结构。

### 17.6 公式调整

直接复用一键排版工具的公式编辑体验，并扩展到 PaperDiff：

- MathLive 可视化编辑；
- 与原文相近的线性写法；
- LaTeX 精确编辑；
- 编号和居中 / 左对齐；
- “保持原文”“恢复自动结果”；
- 同一条公式左右版本差异。

公式编辑器读写 HTML 中的 `data-pd-latex`：

```html
<math
  data-pd-id="pd:eq:37"
  data-pd-kind="equation"
  data-pd-latex="E = mc^2"
  data-pd-number="Equation (2)">
  ...
</math>
```

最终落地：

- DOCX：LaTeX → MathML → OMML，写入原生 Word 公式；原本就是 OMML 的公式保留 OMML；
- TeX：写回原始 `$...$`、`\(...\)` 或 `equation` 环境，保留用户已有的编号方式；
- 如果原公式来自 MathType 或其他无法安全转换的对象，公式编辑器默认只读，并在最终检查页提示人工处理。

### 17.7 最终导出路径

定稿页只提供两种明确终态。

#### A. 应用回原始 `.tex`

适用：输入是 TeX 工程，且用户要保留 Overleaf / 本地 TeX 工作流。

执行：

- 应用文字、图、表、公式等内容补丁；
- 更新图片资源和 `\includegraphics`；
- 更新表格与公式源码；
- 在本地编译一次用于校验；
- 成功后原子替换相关 `.tex` 和资源文件。

此路径不执行 DOCX 模板排版，不生成模板 DOCX。用户可以完全不管理模板。

#### B. 使用模板导出 `.docx`

适用：用户需要 Word 交付、期刊投稿或学校提交。

执行：

1. 选择内置模板、自定义模板或重新导入 DOCX 模板；
2. 用最终内容生成本地预览并确认分页；
3. 从原始 DOCX 快照应用内容补丁，或从 TeX DocumentTree 生成基础 DOCX；
4. 使用本地 `@toword/layout` 套用最终模板；
5. 写入自动目录、页眉页脚、页码、图表格式和公式；
6. 生成新的 `论文名_定稿_<模板名>.docx`；
7. 默认不覆盖原件；用户明确选择时才原子替换原 DOCX，并保留旧版。

输入是 `.tex` 时，如果用户仍选择导出 DOCX，则进入本地 TeX → DocumentTree → OOXML 路径。输入是 `.docx` 时，则优先在原 OOXML 上应用内容补丁，再进行模板重排。

### 17.8 最终流水线顺序

```text
最新的内容 HTML
        ↓ 语义补丁
带有论文内容的 DocumentTree / OOXML
        ↓ 最终模板
本地排版器
        ↓
最终 DOCX
        ↓ 本地校验
XML / 关系 / 图片 / 目录 / 公式 / 可打开性
```

对于 TeX 终态：

```text
最新的内容 HTML
        ↓ 语义补丁
原始 TeX 工程副本
        ↓ 本地编译
PDF / 编译日志
        ↓ 校验通过
原子替换原 TeX 文件
```

### 17.9 所有渲染引擎本地化

最终版本不依赖 `toword.cn` API、AnyOverleaf 云端编译服务或其他在线渲染服务。

| 能力 | 本地实现 |
|---|---|
| DOCX 解析 | `@toword/layout` 的本地 OOXML 解析器 |
| 论文 HTML 预览 | `web/fmt/src/core/preview.ts` 抽取后的本地渲染器 |
| 公式预览 | 本地 Temml / MathML；字体随应用打包 |
| 公式编辑 | 本地 MathLive；字体随应用打包 |
| LaTeX 公式转 Word | 本地 `temml` + `mathml2omml` |
| DOCX 模板提取 | 本地 `extractProfile()` |
| DOCX 排版导出 | 本地 `@toword/layout` / OOXML 写入器 |
| TeX 编译 | 本机 TeX Live、latexmk 或随应用管理的 Tectonic |
| PDF 预览 | 本地 PDF.js / 浏览器 PDF 引擎 |
| 图片转换 | 本地图片处理库 |
| 数据库与对象存储 | 本地 SQLite + 文件系统 |

运行要求：

- 默认关闭外网访问；
- 所有 JS、CSS、字体、公式编辑器和图标随本地应用打包；
- 不请求 CDN；
- TeX 编译只读取用户选择的本地工程；
- 模板库和“我的模板”默认只在本机保存；
- 用户主动导入/导出模板文件除外。

### 17.10 数据模型补充

```ts
interface StyleCheckpoint {
  id: string;
  templateId: string;
  templateHash: string;
  source: "builtin" | "docx-import" | "json-import" | "copy-original";
  profile: LayoutProfile;
  createdAt: string;
}

interface FinalExport {
  id: string;
  contentVersionId: string;
  styleCheckpointId: string | "source-unchanged";
  target: "docx" | "tex";
  targetPath: string;
  newFileHash: string;
  validation: "passed" | "failed";
  createdAt: string;
}
```

每个内容版本记录其使用的 `templateHash`。最终导出另存一条不可变 `FinalExport`，避免后续换模板覆盖上一次导出记录。
