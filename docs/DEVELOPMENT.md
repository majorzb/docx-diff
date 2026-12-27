# 构建、测试与发布

[设计与进展](ROADMAP.md) · [项目首页](../README.md)

## 本地构建

使用 .NET 10 SDK、`zip` 和 `tar`。构建脚本优先使用仓库内的 `.tools/sdk/dotnet`，也可以使用 PATH 中的 SDK。公开测试还需要 `jq` 和 `unzip`。

```bash
./build.sh
./test.sh
```

构建产物位于 `dist/`。用仓库中的合成样稿生成示例报告，发现差异时退出码为 1。

```bash
./dist/linux-x64/docx-diff examples/before.docx examples/after.docx --out examples/review
```

运行 `./tests/example.sh` 在 `examples/verify/` 生成三份合成稿、复核报告、结构化建议和作者保护清单。脚本核对 6 个审阅项和 2 个风险提示，另核对 4 条结构化建议中仅有两条可以改写。再次运行会覆盖同名示例。

## Windows 审阅预览与侧栏

先完成上面的 CLI 构建。使用 Windows 本地目录中的项目副本和 PowerShell 7，保留 `dist/win-x64/`、`word/`、`docs/`、`examples/before.docx` 和生成的 `examples/verify/`。构建脚本调用 .NET Framework 4.8 自带的 C# 编译器，无需启动 Word。

```powershell
.\word\build.ps1 -Test -WithExample -Package
.\word\build.ps1 -Addin -Package
.\word\build.ps1 -WithVsto -Test
```

- 不带参数时构建独立窗口 `word/bin/preview/docx-diff-review.exe`。`-Package` 生成 `dist/docx-diff-review-win-x64.zip`。`-WithExample` 加入上一节的 7 个示例文件，打包前请重新运行示例脚本，避免包含改过的稿件。
- `-Test` 使用合成稿和实际 Windows CLI，离线测试三种模式、并发进度、取消、换窗、未保存、文件锁和定位失败等情形。配合 `-WithExample` 还会检查宽窗口、320 像素窄窗口、目录、两稿和风险页面，截图放在 `word/bin/`。测试使用模拟的 Word 窗口，不注册或加载插件。
- `-WithVsto` 另需 Office 和 Word 互操作程序集及 VSTO 运行库，输出 `word/bin/DocxDiff.WordReview.dll`。这是宿主可引用的组件，独立预览包不带该 DLL。接入和限制见 [Windows 审阅预览](WORD.md)。
- `-Addin` 需要 Office 和 Word 互操作程序集以及 Extensibility。配合 `-Package` 生成 `dist/docx-diff-addin-win-x64.zip`，包含 [Word 插件和按用户启用的安装程序](ADDIN.md)。编译与打包不会注册插件。
- `-WordTest` 启动独立的 Word 实例。测试在临时目录新建合成稿，检查存盘、修订、双窗口隔离和拒绝错误定位，再触发两稿和三稿的侧栏按钮并回读真实 Word 选区。工作副本测试通过控件事件和模拟确认选择验证取消、接受、拒绝、存盘和回读。截图 `preview-native.png` 使用示例作者。完成后关闭测试文档、退出该实例并清理临时文件。该开关不注册插件。
- `-AddinTest` 要求没有运行中的 Word 和已有的同名注册项。它临时注册当前用户插件与窗格控件，启动 Word，核对功能区加载回调，并通过测试用的 Office 功能区控件调用实际按钮回调，检查隐藏后能否恢复同一个窗格。测试在退出时撤销注册。若进程被强制终止，从本次构建的 `word/bin/addin/` 运行安装程序确认卸载。测试可执行文件不打包。

独立窗口和侧栏共用 WPF 阅读界面。布局来自嵌入程序的 `word/Review.xaml`，原文只作为文字显示。Word 组件通过 `ElementHost` 将同一界面放入任务窗格的 Windows Forms 控件中。

设计文档的截图使用合成示例。更新界面后，核对 `word/bin/` 下的首页、桌面、窄栏、时间线和建议预览截图，再将对应文件复制到 `docs/images/`。版本库测试使用临时目录，覆盖内容去重、前后版本关联、恢复副本以及损坏记录与快照。建议测试还会用 Word 保存基准稿并重开输出，核对改写、斜体、温度、原件摘要和修订数量。

## 回归测试

`./test.sh` 运行以下十一组公开测试。单独运行一组时使用 `./test.sh tables` 等命令。

| 测试组 | 覆盖范围 |
| --- | --- |
| `basic` |  Linux 发行版和命令行退出码 |
| `complex` | 拆段、合段、移动改写和易误配用例 |
| `word` | 格式、公式、引用域、图片、表格和协作记录 |
| `tables` | 行列对应、增删移动、表头改名和合并单元格 |
| `styles` | 中英文字体别名、样式继承和重复格式汇总 |
| `objects` | 引用、链接、编号、图表、合并单元格、输出格式和筛选 |
| `numbering` | 多级列表、样式继承、重启和 SEQ 题注 |
| `research` | 数值、书签、整表对照和正文与 SI 的引用核查 |
| `revisions` | 原始与最终视图、段落标记、样式修订、公式和行列取舍 |
| `verify` | 三稿采纳判定、混合取舍、补改、重复内容、未决修订、表格组合、继承格式、数值、公式与引用风险 |
| `suggest` | 基准稿和建议的摘要、原文与 UTF-16 边界、独立保护清单、重叠冲突、格式与其他部件保留、禁止覆盖 |

`./test.sh history` 另需 Node.js 和本地私有样稿 `tests/history/local/paper-history`，生成 `tests/history/local/report/index.html`。公开仓库和发行包不包含私有样稿。

旧工作区升级时，将 `testdata/paper-history/` 移至 `tests/history/local/paper-history/`。旧的 `report/history/` 可保留作对照。普通命令行比较的默认输出仍为 `report/`。

另可用 Word 已保存的对照稿核验视图。每个样例子目录放 `compare.docx`，以及 Word 实际全部接受的 `accepted.docx` 或全部拒绝的 `rejected.docx`，也可同时放两份。

```bash
dotnet run --project tests/revision-views -c Release -- /path/to/pairs > verify.tsv
```

逐段核对正文和表格内的归一化文字、位置及公式线性表示，另核对书签名、位置、范围摘要、未闭合书签警告和完整报告。退出码 1 表示这些项目不符或存在布局以外的差异，2 表示缺少参数或没有配对样本。布局差异单独列在 TSV 中，须核查表格网格、列宽和跨列关系，见[对照结果](ROADMAP.md)。该测试不启动 Word，私有样稿和结果应保存在仓库外。

用 `tests/revision-views/verify-results.sh /path/to/pairs` 对同一批文件做三稿端点检查。基准和建议分别取比较稿的拒绝与接受视图，结果使用 Word 实际保存的文件。两稿对照零差异时，检查每个复核项是否与对应端点一致。端点本身有差异的用例保留统计，另行检查。混合采纳由公开合成样稿验证。

## 代码目录

- [docs](.) 保存产品设计、使用指南、报告说明和开发文档。
- [examples](../examples) 保存公开的合成样稿。
- [tests](../tests) 保存公开测试、历史回归脚本和修订视图验证器。历史回归的私有输入与输出集中在 `tests/history/local/`，由 Git 忽略。
- [src/Cli](../src/Cli) 处理命令行参数和文本输出。
- [src/Analysis](../src/Analysis) 处理数值、表格和引用核查。
- [src/Verification](../src/Verification) 处理三稿对应、逐词与格式复核及未决修订。
- [src/Report](../src/Report) 包含离线 HTML 模板和报告生成代码。
- [word](../word) 包含 Windows 独立窗口、Word 加载项、VSTO 适配器、构建脚本和测试。
- [vendor/DocRefract.Core](../vendor/DocRefract.Core) 是基于 [DocRefract v0.2.4](https://github.com/jinyounghub/docrefract/tree/v0.2.4) 修改的 DOCX 比较核心。许可见 [licenses](../licenses)。

## 自动构建

推送到 `main` 或向它提交、更新 PR 时，[Build and test](https://github.com/uahqmbbbu/docx-diff/actions/workflows/build.yml) 自动运行。也可在 Actions 中点 **Run workflow**。开发版使用 `v0.0.0-ci.<构建编号>.g<提交号前十位>`，不创建标签或 Release。

Ubuntu 构建 Linux 和 Windows 命令行包，运行全部公开测试并生成合成示例。Windows 使用同一份命令行包和示例，编译独立版与 Word 插件，运行离线界面测试。插件编译可使用 Visual Studio 的 Office 开发工具提供的引用程序集。真实 Word 的加载、定位和修订操作仍需本机验证。

登录 GitHub，在成功构建的 **Artifacts** 中下载四个程序包或单独的合成示例 `docx-diff-example`。构建产物保留 14 天。

## 发布

发布 GitHub Release 后，[工作流](../.github/workflows/release.yml) 按标签构建、运行公开测试并上传两个平台的压缩包。版本标签使用 `v1.0.0` 或 `v1.0.0-beta.5` 这样的格式。

本地构建依次采用 `RELEASE_TAG`、GitHub 标签和最近可达的版本标签，无标签时使用 `v0.0.0-dev`。

如需替换已发布的预发行版附件，以下命令使用所选分支的源码重建，原标签保持不变。执行前核对分支和目标版本。

```bash
gh workflow run release.yml --ref main -f release_tag=v1.0.0-beta.5
```
