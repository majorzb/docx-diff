# docx-diff

在本地比较两份 Word 文档，生成可离线查看的 HTML 对照报告和供脚本读取的 JSON。无需安装 Word，也不会改写原稿或改稿。

[下载预发布版](https://github.com/uahqmbbbu/docx-diff/releases) · [下载开发版](https://github.com/uahqmbbbu/docx-diff/actions/workflows/build.yml?query=branch%3Amain) · [Agent 使用说明](docs/AGENT.md) · [JSON 与比较范围](docs/REPORT.md) · [设计与进展](docs/ROADMAP.md) · [构建和测试](docs/DEVELOPMENT.md)

登录 GitHub，点击“下载开发版”，打开 `main` 最近一次成功构建，在 **Artifacts** 下载所需的包。开发包保留 14 天。

- [Windows 独立版](docs/WORD.md) · 解压 `docx-diff-review-win-x64.zip`，双击 `docx-diff-review.exe`，点“打开示例”体验[三稿复核](docs/ROADMAP.md#windows-阅读界面)。无需安装 Word。
- [Word 插件](docs/ADDIN.md) · 解压 `docx-diff-addin-win-x64.zip`，按包内说明启用。在 64 位桌面 Word 中，从“文稿审阅”打开侧栏，定位正文，在工作副本上逐条处理原生修订。

两种入口均支持版本时间线和结构化 AI 建议。开发包尚未签名。

## 快速开始

从 Releases 的 **Assets** 或开发版的 **Artifacts** 下载对应平台的命令行包。两个平台都自带 .NET 10 运行时。解压后在程序所在目录打开终端，按**原稿在前、改稿在后**的顺序传入文件路径。

**Windows x64** · `docx-diff-win-x64.zip`

```powershell
.\docx-diff.exe "原稿.docx" "改稿.docx" --out "第一轮"
```

**Linux x64 / WSL** · `docx-diff-linux-x64.tar.gz`

```bash
./docx-diff "原稿.docx" "改稿.docx" --out "第一轮"
```

用浏览器打开 `第一轮/index.html`，同目录的 `diff.json` 保存结构化结果。省略 `--out` 时默认写入 `report/`，再次运行会覆盖同名报告。

> **隐私提示**　报告可能包含删除的文字、批注、图片和完整表格。即使筛选了部分改动，分享前也请检查报告内容。

## 读取 Word 修订

以下命令需要开发版，已发布的 Beta.5 尚不支持。

查看一份文档中尚未处理的修订，比较模拟全部拒绝和全部接受后的内容。

```bash
./docx-diff revisions "老师返回稿.docx" --out "修订对照"
```

核对发出稿与返回稿中未被修订记录覆盖的变化。

```bash
./docx-diff "发出稿.docx" "老师返回稿.docx" --after-view original --out "回查"
```

`--view` 同时指定两稿的读取方式，`--before-view` 和 `--after-view` 分别覆盖单侧。可选 `markup`（默认，保留修订信息）、`original`（模拟拒绝）、`final`（模拟接受）。

所有视图只读。Word 可能没有记录部分格式变化，保存时也可能重排表格、页眉页脚或批注。回查结果是需要核对的差异，不能直接认定为老师在关闭修订时做的修改。

## 预览结构化 AI 建议

开发版可以从已确认的基准稿导出普通正文，接收外部生成的 JSON 建议，按选定编号另存为新 DOCX。分享前请先核对导出内容。程序不会联网发送文稿。

```bash
./docx-diff suggest prepare "基准稿.docx" --out "上下文.json"
./docx-diff suggest preview "基准稿.docx" "建议.json" --protect "保护清单.json"
```

只有明确选定的建议能写入新副本。输入格式、保护范围和另存方法见[结构化建议](docs/AGENT.md#结构化建议)。如果收到的是 DOCX，可以直接做两稿比较或三稿复核。

## 先核查敏感改动

开发版可以筛出需要核实的数值、上下标、局部斜体、公式、引用和表格等变化。两稿比较和修订对照都支持此参数。

```bash
./docx-diff "原稿.docx" "建议稿.docx" --risks --out "建议核查"
./docx-diff revisions "修订稿.docx" --risks --out "修订核查"
```

把 `--risks` 换成 `--include-risks` 可保留全部改动并附上提示。风险提示只用于安排审阅顺序。无提示时仍需核对复杂样式、公式和版面。

## 三稿复核

在开发版中，按基准稿、建议稿、结果稿的顺序复核一次审阅。Beta.5 尚未包含此命令。

```bash
./docx-diff verify "交给 AI 的版本.docx" "AI 建议稿.docx" "人工确认稿.docx" --out "复核"
```

打开 `复核/index.html`，查看每处文字、格式和结构的结果。报告区分已采纳、未采纳、部分采纳、另有改写、无法确定和额外修改。勾选“仅风险”可查看结果稿相对基准稿的敏感变化。按 `J` / `K` 导航，按 `/` 搜索。JSON 见 `复核/verify.json`。

默认读取三份文件的全部接受视图。用 `--base-view`、`--suggestion-view` 或 `--result-view` 单独选择 `original` 或 `final`。结果稿有待处理修订时，另列两种视图的净差异。判定描述文件中的结果，不能推断实际操作。详见[三稿判定范围](docs/REPORT.md#三稿复核)。

## 审阅改动

- **文字与格式**　切换左右对照或统一差异。窄屏默认使用统一差异，`−` 表示原稿，`+` 表示改稿。重复格式变化可展开查看。
- **表格**　展开“整表对照”，查看对齐的行列。新增或删除的整列在另一侧留空，表头改名只高亮变化的文字。点击着色单元格可跳到对应卡片，一次标记整行或整列为“已看”。表格布局变化单独折叠。
- **图片**　对成对插图调节叠加透明度，或高亮变化的像素。
- **连续审阅**　按 `J` / `K` 前后跳转，`X` 切换已看状态，`Shift+X` 标为已看并前进。已看状态仅在本次打开期间有效。

规则表格支持整表对齐。复杂合并单元格、嵌套表格、公式和修订历史建议回到 Word 核对。HTML 会合并同一处的多条记录，因此卡片数可能与 JSON 记录数不同。

## 命令行

将以下参数加在两份文档路径之后。标准输出模式下，加 `--out 目录` 可同时保存 HTML 和 JSON。

| 任务 | 参数 | 说明 |
| --- | --- | --- |
| 输出差异 | `--json`、`--unified`、`--markdown` | 三选一，分别输出 JSON、带位置的增删行或 Markdown |
| 快速检查 | `--stat`、`--check` | 查看分类计数和提取警告，可合用并加 `--json` |
| 筛选类别 | `--only content,structure,media` | 还可选 `format`、`layout`、`visual`。移动并改写属于 `structure` |
| 排除类别 | `--ignore-format --ignore-layout` | 排除格式和布局，保留其余记录的 ID |
| 定位章节 | `--section "Methods" --context 2` | 按任一稿的大纲标题筛选，含子节，前后各显示两段。上下文范围为 0–100 |
| 核对数值和书签 | `--numbers`、`--bookmarks` | 合用时取并集。年份和引文编号也可能入选 |
| 联查补充材料 | `--si 补充材料.docx` | 核查改稿与补充材料中的引用，疑点见 `referenceIssues` |

只核查一份正文中的图表、公式引用和书签时，可以单独运行以下命令。没有补充材料时省略 `--si` 和它的文件路径。

```bash
./docx-diff "正文.docx" --references --si "补充材料.docx" --json
```

### 退出码

| 退出码 | 两稿比较 | 单独核查引用 |
| --- | --- | --- |
| `0` | 选定范围内未发现差异 | 未检出疑点 |
| `1` | 发现差异 | 发现疑点 |
| `2` | 参数或处理出错，包括未匹配到指定章节 | 参数或处理出错 |

两稿比较时，引用疑点不影响退出码。运行 `--help` 查看用法，`--version` 查看发行标签和 JSON 版本。
