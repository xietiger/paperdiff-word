# PaperDiff Word

面向 Codex 等编码代理的本地 Word 论文修改审阅器。这个版本只接受 `.docx`，不导入、不写回、不编译 TeX 工程。

首次导入时，PaperDiff Word 把 Word 文档渲染成带源映射的可编辑 HTML。代理修改工作稿后，每轮保存一个版本；浏览器并排显示前后版本，并高亮文字、表格、图片和公式变化。定稿时选择模板并导出新的 DOCX。

网页默认使用英文，右上角设置区可在 English 和中文之间切换。语言选择会保存在本机浏览器中。

## 运行

需要：

- Node.js 22+
- Pandoc

`toword3` 的布局、解析代码和运行依赖已经内置于 `vendor/toword3/`，不需要外部 `toword3` 工程、TeX Live、MacTeX 或 Poppler。

```bash
npm start
```

打开 <http://127.0.0.1:43118>，输入本地 `.docx` 文件路径。也可以使用 CLI：

```bash
npm run paperdiff-word -- doctor
npm run paperdiff-word -- import /absolute/path/to/paper.docx
npm run paperdiff-word -- locate
npm run paperdiff-word -- open
```

执行 `npm link` 后可使用全局 `paperdiff-word` 命令。

## Codex 插件

插件位于 `plugins/paperdiff-word/`，插件名为 `paperdiff-word`，MCP 工具统一使用 `paperdiff_word_` 前缀：

- `paperdiff_word_projects`
- `paperdiff_word_locate`
- `paperdiff_word_checkpoint`
- `paperdiff_word_diff_summary`
- `paperdiff_word_review_url`

安装：

```bash
codex plugin marketplace add /Users/xietengyue/my_program/paperdiff-word
codex plugin add paperdiff-word@paperdiff-word-local
```

插件同时提供标准的 `.agents/plugins/marketplace.json` 和兼容旧客户端的 `.claude-plugin/marketplace.json`。安装后重启 Codex Desktop。

主插件只包含 Skill 和 MCP，可独立使用。需要每轮自动保存版本和原件写保护时，可在本地开发环境中启用 `plugins/paperdiff-word/optional-hooks/hooks.json`：

1. 在 `.codex-plugin/plugin.json` 中临时增加 `"hooks": "./optional-hooks/hooks.json"`；
2. 重新安装插件；
3. 在 Codex 的 Hook 审查界面信任 `guard` 和 `stop`。

生命周期 Hook 属于本地/团队增强，不作为公共插件版本的必需依赖。

生成可独立分发的插件包：

```bash
npm run package:plugin
```

输出位于 `dist/paperdiff-word/`。其中的插件目录包含网页、服务端和内置 `toword3` 运行时，不再依赖开发仓库的其他目录。

提交公共插件市场前，仍需为插件清单补充真实可访问的 `websiteURL`、`privacyPolicyURL` 和 `termsOfServiceURL`。这三项属于发布方信息，不能由代码生成。

## 工作方式

- 原始 `.docx` 在审阅期间保持只读。
- 代理只编辑 `.paperdiff/projects/<project>/work/current.html`。
- 核心插件通过 MCP 手动或由 Skill 调用保存检查点。
- 启用可选 Hook 后，Stop 事件自动保存一个版本并打开本地审阅页。
- 可选 Hook 采用失败即拒绝策略，无法确认写入安全时会阻止操作。
- 最终导出始终生成新的 DOCX，不会覆盖原始 Word 文件。
- 数据、模板和版本只保存在本机。
