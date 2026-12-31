# 贡献 / 开发约定

本项目由少量维护者直接向 `main` 提交，**不接收 Pull Request**、不开分支保护；外部贡献请先开 Issue 讨论，由维护者确认后直接提交。下面这些约定由 CI、本地钩子和维护者检查。

## 提交

- **默认只在本地 commit，不自动 push**；只有用户/维护者明确要求“推送”或“发版”时，才执行 `git push` / 推送 tag
- 提交信息格式：

  ```
  type: 中文摘要
  ```

  `type` 取 `feat` / `fix` / `docs` / `chore` / `refactor` / `test` / `release`；可加 scope，如 `fix(update): 修复更新器参数转义`
- 一条 commit 只做一件事
- 破坏性改动在 type 后加 `!`，并在正文写 `BREAKING CHANGE:`
- 分支用 `feat/xxx` / `fix/xxx` 可选（本地/临时），最终都直接进 `main`
- 改完先跑统一检查，通过后再提交/推送：

  ```powershell
  pwsh -NoProfile -File tools\check.ps1
  ```

## 工具链与统一检查

- `tools\check.ps1` 是本地、钩子、CI 与发版共用的唯一检查入口，依次执行：**还原测试依赖（锁定模式 `--locked-mode`）→ 构建 `src\DocxPrint.csproj`（Release，`-warnaserror`）→ 运行测试（Release）→ 格式校验（`dotnet format --verify-no-changes`，含换行）**。任一步失败即中止，不要绕过或拆成另一套步骤。
- 工具链固定：`global.json` 固定 SDK **9.0.321**（`rollForward: latestFeature`；测试/发布目标仍为 `net8.0-windows`，发布物为框架依赖单文件，需要 .NET 8 桌面运行时）；不要依赖机器上未受控的其他 SDK 或改回浮动版本。
- 测试项目 NuGet 依赖由 `tests/DocxPrint.Tests/packages.lock.json` 锁定（仅测试项目提交锁文件，`src/` 不提交空锁文件）；升级/新增测试依赖时必须同步提交该锁文件，不要跳过 `--locked-mode`。测试项目是唯一允许引入第三方 NuGet 包的地方。
- `src/DocxPrint.csproj` 与测试项目的 `LangVersion` 均固定为 **13.0**，不要改回 `latest`。
- 符号：`src` 与测试项目的 **Debug 保留 PDB** 供本地排错，**Release 均不产出 PDB**（`DebugType` 按配置区分），不要改回全部无符号或 Release 带 PDB。
- 换行与格式：`.gitattributes` 规定仓库文本统一以 **LF** 存储和检出，仅 Windows 的 `.cmd` / `.bat` 例外保留 **CRLF**；`.editorconfig` 同步（`end_of_line = lf`，`*.{cmd,bat}` 为 `crlf`）。`*.png/*.ico/*.docx/*.xls/*.xlsx/*.pdf` 为二进制不做换行转换。不要提交 CRLF 混用或其他不符合 `.editorconfig` 的改动。

### 本地单文件打包

- 开发者本地要一个包含当前源码（含未发版改动）的单文件 exe：`pwsh -NoProfile -File tools\build-single.ps1`。脚本默认先运行 `tools\check.ps1`，再以和 release workflow 相同的参数（`-c Release -r win-x64 --self-contained false -p:PublishSingleFile=true`）发布到 `out\single\DocxPrint.exe`，同时生成版本化副本（`DocxPrint-v<版本>-<短commit>[-dirty]-win-x64.exe`）、`SHA256SUMS.txt`、`build-info.json`（版本、commit、dirty、SDK、大小、SHA256、是否单文件等），并更新 `out\DocxPrint-current-single-win-x64.exe`。发布先写到 `out\.single-staging-*` 临时目录，完成后再复制，避免混杂 dll/json。
- 这是**本地开发用**框架依赖单文件（只需一个 exe，目标机仍需 .NET 8 Desktop Runtime），不是正式 Release 资产；正式发版仍由 `tools\release.ps1` 触发 CI 构建并出 GitHub/Gitee 资产。版本默认取 `src\DocxPrint.csproj` 的 `<Version>`，可用 `-Version <版本>` 覆盖；`-OutputDir <目录>` 可改输出目录（默认 `out\single`）。
- 正在运行旧 exe 锁住构建产物时统一检查会失败，脚本会提示；可先关闭程序，或加 `-SkipCheck` 仅打包当前源码（仍会构建 Release）。脚本按与 `check.ps1` 相同的顺序探测 `global.json` 所需 SDK。

### 本地 pre-push 钩子

- `.githooks/pre-push`：推送到 `main` 前自动运行 `tools\check.ps1`（非 `main` 分支与纯 tag 推送不重复运行）；找不到 `pwsh` 或检查失败会拒绝推送。
- 新克隆需先启用钩子：`git config core.hooksPath .githooks`。未启用/临时绕过钩子不能代替手工检查，CI 仍会运行同一脚本。

### CI 工作流

- `.github/workflows/build.yml`：在 **push `main`、手动 `workflow_dispatch`、`pull_request`（目标 `main`）** 时运行 `./tools/check.ps1`；失败时上传 `src/obj/**/*.log` 供排查。`pull_request` 触发只用于检查外部/临时分支，不改变“不接收 PR、直接向 `main` 提交”的政策。
- `.github/workflows/release.yml`：由推送 `v*` tag 或手动输入 tag 触发。流程先**校验 tag 格式且与 `src/DocxPrint.csproj` 的 `<Version>` 完全一致**，再运行同一 `./tools/check.ps1`，通过后才发布框架依赖单文件与 `SHA256SUMS.txt` 并创建 Release。不要跳过/弱化这两道门，不要再加回 `selfcontained` / 带运行时资产（1.4.0 起不提供，1.3.1 为最后一个）。
- **所有第三方 Actions 固定完整 commit SHA**（如 `uses: actions/checkout@<40 位 SHA> # v4`），不要改回 `@v4` 之类浮动标签；涉及 `actions/checkout`、`actions/setup-dotnet`、`actions/upload-artifact`、`softprops/action-gh-release` 等全部适用。新增 Action 也必须按同一规则锁定并审阅。

## 版本号与两套发版流程

- **发布必须得到用户/维护者明确确认**；未确认时只本地 commit，不 `git tag`、不 push、不创建 Release。
- **确认后统一用 `tools\release.ps1` 发版**，不再手工写 release notes，也不再每版手改 AGENTS / DEVELOPMENT / 截图。实际发版（非 `-PrepareOnly`）会在改动任何文件前先调用 `tools\check.ps1`，失败即中止。
- 版本号：常规遵循 SemVer `vX.Y.Z`，tag 只从 `main` 打。仅微小 bug 修复可用第四位 `vX.Y.Z.N`（如 `v1.4.4.4`）：不改功能、不改配置/数据格式，通常只修一个点。`vX.Y.Z` 按 `X.Y.Z.0` 参与更新比较（`1.4.4.1` 高于 `1.4.4`，`1.4.5` 高于 `1.4.4.1`），不要为同一内容同时打三位和四位 tag。
- **发版前唯一要手写的用户文档**：`CHANGELOG.md` 的 `[Unreleased]` 段（面向用户的 `### 修复 / 新增 / 变更`）。轻量修复也可以不写文件，直接用 `-Note "一句话说明"` 让脚本生成 `[Unreleased]` 修复条目。

### 轻量流程（`-Mode light`，日常微小修复）

适用：只修一个点、第四位版本、不改功能/界面/数据格式。

```powershell
pwsh tools\release.ps1 -Mode light -Bump revision -Note "修复了……" -TokenFile <本机 Gitee 凭据文件> -Yes
```

脚本自动完成：`tools\check.ps1`（锁定还原 + Release 构建 `-warnaserror` + Release 测试 + 格式校验）→ 升第四位版本 → `CHANGELOG.md` 收口为 `[新版本] - 日期` → 从 CHANGELOG 自动生成 `docs/release-notes/vX.Y.Z.N.md` → 提交 `release: 文印助手 X.Y.Z.N` → 打 tag、推送 main 与 tag → 等 GitHub Actions release（workflow 自身也会先校验 tag/版本并再跑 check）→ 读资产大小/SHA256 → 镜像 Gitee（下载、上传、回读校验）→ 写 GitHub Release 标题/说明并设 Latest。**不跑旧版实际升级验证，不改 README/AGENTS/DEVELOPMENT/截图**。

### 完整流程（`-Mode full`，新功能 / 界面 / 行为变化 / 需要发布验证的修复）

1. 先把代码与需要手写的文档一起提交：README（用法/限制变化）、截图、AGENTS（只有硬约束变化才改）、DEVELOPMENT（实现与无法自动化的手工验证）；用户可见变化写进 `CHANGELOG.md [Unreleased]`。
2. 运行：

   ```powershell
   pwsh tools\release.ps1 -Mode full -Bump minor -TokenFile <本机 Gitee 凭据文件> -Yes
   ```

3. 除轻量步骤外，脚本还会调用 `tools\verify-upgrade.ps1`：自动下载上一正式版安装包 → 等它通过内置更新升级到新 tag → 弹窗截图 → 确认安装（点之前仍须是旧版）→ 校验新 exe 大小/SHA256、关于页版本 → 最小化/最大化/缩放/拖动日志分隔条/关闭保存 `LogHeight` 的压力测试。成功后自动把一条验证记录追加到 `docs/DEVELOPMENT.md` 的“自动发布验证记录”区、更新 `docs/screenshot-update.png`，提交 `docs: 记录 vX 发布验证` 并推送。
4. 无法自动化的特性验证（真实打印、WPS、打印机状态等）仍需按 `docs/DEVELOPMENT.md` 手工做并写清结论；脚本只自动覆盖升级与分栏通用检查。
5. 完整模式要求上一版在 Gitee 镜像可下载；若没有（很老的版本或应急）可传 `-NoVerify` 跳过自动升级验证，由维护者手工补。

### 通用参数与保护

| 参数 | 作用 |
|---|---|
| `-Yes` | 真正执行；**不传只预览**（不改文件、不提交/推送） |
| `-PrepareOnly` | 只生成 `csproj` 版本、`CHANGELOG.md` 收口、`docs/release-notes/vX.md` 供检查；不跑检查、不 commit/push（检查后自行还原） |
| `-Bump revision\|patch\|minor\|major` | 版本递增；light 默认/仅允许 `revision`，full 默认 `patch` |
| `-Version X.Y.Z[.N]` | 显式指定版本 |
| `-Note "..."` | 没有 `[Unreleased]` 时生成一条 `-Section`（默认“修复”）变更；已有 `[Unreleased]` 时不要再用 |
| `-Title "..."` | Release 标题摘要；默认取第一条用户变化的纯文本 |
| `-TokenFile <path>` / `GITEE_TOKEN` | Gitee 凭据来源；**不写入仓库、不写日志、不打印** |
| `-NoVerify` | 完整模式跳过实际升级验证（应急） |

- 脚本前置检查：当前在 `main`、工作区干净（`-Yes` 时）、版本高于当前、有可发布变更、`gh` 已登录、token 可用；完整模式还会检查上一版在 Gitee 可下载；统一检查 `tools\check.ps1` 在改任何文件前执行，失败即中止。`-PrepareOnly` 不运行检查，仅供生成待检查内容。
- tag 触发 `.github/workflows/release.yml`，只产出框架依赖单文件 exe 和 `SHA256SUMS.txt`；不要新增自带运行时资产（1.4.0 起不发布 `selfcontained`，1.3.1 为最后一个）。
- **Gitee 下载镜像**：公开仓库 `kjhg345tr/docx-batch-print`，是 1.4.4.1 起的默认更新下载源（失败回退 GitHub；更新检查仍只走 GitHub API）。发布时 `tools\mirror-gitee.ps1` 把 GitHub 资产与 `SHA256SUMS.txt` 原样镜像并回读校验；token 不入库/不打印。
- CHANGELOG 与 release notes 只写用户可见变化，不写测试数、验证过程/截图更新/“文档同步”；release notes 由脚本从 CHANGELOG 生成，除修文案外不要手改已生成文件。
- 历史 `docs/release-notes/` 保留；新版本不再手写。

## 代码约定

- 代码风格遵循 `.editorconfig`（现有代码大量使用单行 `if/for`，`csharp_prefer_braces` 保持 `suggestion`，不要改回 `warning` 迫使一次性重排）；需要自动修复时先本地 `dotnet format`，最终以 `tools\check.ps1` 的 `--verify-no-changes` 通过为准
- 不引入第三方 NuGet 包（测试项目除外）；不提交密钥/凭据
- WPS 的 COM 调用统一在 `PrintEngine` 的 STA 线程内完成；UI 线程不碰 COM、不做阻塞操作
- 打印相关改动附上 `--selftest` 运行结果
- 用户可见的行为变化要同步 CHANGELOG；使用方式变化要同步 README
- CHANGELOG / 更新记录只写用户可见变化：不写未发版前的内部 bug/打磨、测试数、验证过程或截图更新；未发版的中间迭代合并后发版前统一整理
- **不写死测试数量**：面向当前使用/开发的说明（README、CONTRIBUTING、AGENTS 等）不写死测试数量，以 `tools\check.ps1` / `dotnet test` / CI 的实际输出为准。`docs/DEVELOPMENT.md` 历史验收记录中的固定数字是当时的验证证据，保留且不要回改；新增记录同样不要靠改旧数字来“对齐”。

## 文档分工与自动化（只维护一处）

- **手动只维护**：代码 + `CHANGELOG.md [Unreleased]`（用户可见变化）；只在确实变化时更新 `README.md`（用法/限制）、`AGENTS.md`（只留硬约束与入口索引）、`docs/DEVELOPMENT.md`（实现/手工验证）与截图。**不为每版写 releases notes，也不为每版改 AGENTS/DEVELOPMENT**。
- **脚本自动生成/追加**：
  - `tools\check.ps1`：统一检查（锁定还原、Release 构建 `-warnaserror`、Release 测试、格式校验），由本地/钩子/CI/release 共用。
  - `tools\build-single.ps1`：本地单文件打包（默认先跑 `tools\check.ps1` → 框架依赖单文件发布 → 校验/版本/提交信息、SHA256，产物在 `out\single`；不改版本号、不推送/不发布）。
  - `tools\release.ps1`：版本号（csproj）、CHANGELOG 收口、`docs/release-notes/vX.md` 生成、提交/tag/推送、CI 等待、Gitee 镜像、GitHub Release 说明；完整模式再追加 `docs/DEVELOPMENT.md` 自动验证记录并更新 `docs/screenshot-update.png`。
  - `tools\mirror-gitee.ps1`：Gitee 镜像与回读校验。
  - `tools\verify-upgrade.ps1`：上一版→新版本的实际升级验证（可单独重跑）。
- `README.md`：面向使用者；不放内部/流程内容。
- `AGENTS.md`：交接硬约束与“别踩的坑”，附关键入口与已知未验证；流程看本文，逐方法名/历史修复流水/实测细节看 DEVELOPMENT。
- `docs/DEVELOPMENT.md`：实现、验收记录；末尾“自动发布验证记录”由脚本追加，不要手改标记区。
- `docs/TECH-DEBT.md`：架构债与改动前检查单（分层/编排/更新/DPI/状态规则等的历史绕路、何时值得动、护栏）；**改架构、拆主窗体、动打印编排/更新流程/DPI 前先看**，债务还清或新增时更新，不随每版例行重写。
- `CHANGELOG.md`：按版本的用户可见变化总账；release notes 从它生成，二者都不放验证日志、测试数和内部打磨。
- `docs/design/`：历史设计记录（顶部标注；规则仍有效，当前 UI 以 README/AGENTS/代码为准）。

## 目录约定

- `src/` 代码；`docs/` 文档（开发说明、每版 release notes、历史设计记录、截图）；`.github/` 工作流与 Issue 模板（不设 PR 模板）
- `tools/` 仅放项目自身需要的脚本：`build-single.ps1`、`check.ps1`、`make-icon.ps1`、`mirror-gitee.ps1`、`release.ps1`、`verify-upgrade.ps1`
- `.githooks/pre-push`：本地推送前检查钩子（需 `git config core.hooksPath .githooks`）
- 根目录工具链/格式/忽略文件：`global.json`、`.gitattributes`、`.editorconfig`、`.gitignore`、测试项目的 `tests/DocxPrint.Tests/packages.lock.json`；本地原型、设计稿等可能含内网环境信息，按 `.gitignore` 不入库
