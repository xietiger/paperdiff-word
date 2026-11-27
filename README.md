# PaperDiff Word

面向 Codex、DeepSeek Harness 等编码代理的本地 Word 论文修改审阅器。这个版本只接受 `.docx`，不导入、不写回、不编译 TeX 工程。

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

## DeepSeek Harness 插件

插件位于 `plugins/paperdiff-word-dsh/`，是一个 DSH bundle：一个宿主插件同时提供工具、技能，以及回合结束时的自动存档。

- 工具：`paperdiff_word_projects`、`paperdiff_word_locate`、`paperdiff_word_checkpoint`、`paperdiff_word_diff_summary`、`paperdiff_word_review_url`
- 技能：`paperdiff-word-review`
- 回合结束（`agent/turn-stopping`）：工作稿有变化时保存一个版本并打开审阅页；内容没变就跳过

打包与安装：

```bash
npm run package:dsh
```

输出位于 `dist/paperdiff-word-dsh/`（约 18 MB，含内置运行时）。在 DSH 的 Plugins 页面用 Add plugin 安装该目录，或让代理执行 `plugin_manager install_bundle`。

配置写在 profile 的 `cordis.patch.yml`：

```yaml
- id: paperdiff-word
  config:
    autoCheckpoint: false
    autoOpen: false
    port: 43118
    dataDir: /Users/me/.paperdiff-word
```

- 数据目录默认 `~/.paperdiff-word`；要复用已有的 `.paperdiff`，把 `dataDir` 指过去即可。
- 端口上已经有 PaperDiff 服务时插件直接复用，不会另起一个。
- 需要 Node.js 22+ 和 Pandoc。插件优先用 Desktop 自带的 Node，找不到再退回 `PATH` 上的 `node`。
- 与 Codex 插件共用同一份 `src/`、`web/` 和 `vendor/`，但各自的服务进程和 `PAPERDIFF_HOME` 决定数据目录，所以两边数据默认不共享。

### 发布到 DSH 插件市场

DSH 的市场不是中央商店，而是「用户自己添加的索引 URL」（格式 1 的 JSON）。索引里的每个版本只有两种来源：**npm 包**或 **git 仓库的固定 commit**。

#### 路线 A：npm

```bash
npm run package:dsh
cd dist/paperdiff-word-dsh && npm publish --registry=https://registry.npmjs.org
npm run market:index
```

#### 路线 B：git（不需要 npm 账号）

```bash
npm run package:dsh -- --stage     # 生成 market/paperdiff-word-dsh（会进 git）
git add market/paperdiff-word-dsh
git commit -m "Add DSH bundle 0.2.0"
git push

npm run market:index -- \
  --source git \
  --url https://github.com/<owner>/<repo> \
  --commit "$(git rev-parse HEAD)" \
  --path market/paperdiff-word-dsh \
  --out docs/market/index.json
```

每次发版都要重新 `--stage`、提交、再用新 commit 重新生成索引。

#### 托管索引

把生成的 `index.json` 放到任意 https 地址（GitHub Pages 下即 `docs/market/index.json` → `https://xietiger.github.io/paperdiff-word/market/index.json`）。用户在 DSH 里启用「自定义插件索引」实验性 bundle，然后 Discover → 添加这个 URL。

发布时注意：

- `market/` 是生成目录，不要手改。`package:dsh` 会把 `vendor/toword3/packages/*/src/*.ts` 里的运行时保持原样，只把 `node_modules/@toword/*` 换成纯 JS 转发桩——npm 打包会丢弃符号链接，而 Node 不允许在 `node_modules` 下剥离 TS 类型。
- 插件首次启动时把 `app/` 复制到 `<dataDir>/runtime/<version>/` 再运行，所以装在 `node_modules` 里也能工作。
- `engines.dsh` 决定市场里的兼容性判断，升级 DSH 后要同步更新。
- `vendor/toword3` 的第三方许可需要先确认允许再分发。

## 工作方式

- 原始 `.docx` 在审阅期间保持只读。
- 代理只编辑 `.paperdiff/projects/<project>/work/current.html`。
- 核心插件通过 MCP 手动或由 Skill 调用保存检查点。
- 启用可选 Hook 后，Stop 事件自动保存一个版本并打开本地审阅页。
- 可选 Hook 采用失败即拒绝策略，无法确认写入安全时会阻止操作。
- 最终导出始终生成新的 DOCX，不会覆盖原始 Word 文件。
- 数据、模板和版本只保存在本机。
