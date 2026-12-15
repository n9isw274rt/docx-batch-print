# 贡献 / 开发约定

本项目由少量维护者直接向 `main` 提交，**不接收 Pull Request**、不开分支保护；外部贡献请先开 Issue 讨论，由维护者确认后直接提交。下面这些约定由 CI 和维护者检查。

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
- 改完先构建，确保 `dotnet build src/DocxPrint.csproj -c Release` 零警告（CI 用 `-warnaserror`），并跑 `dotnet test tests/DocxPrint.Tests/DocxPrint.Tests.csproj -c Release`

## 版本与发布

- **发布必须得到用户/维护者明确确认**；未确认时只本地 commit，不 `git tag`、不 push、不创建 Release
- 版本号：常规遵循 SemVer `vX.Y.Z`，tag 只从 `main` 打。仅微小 bug 修复可用第四位 `vX.Y.Z.N`（如 `v1.4.4.1`）：不改功能、不改配置/数据格式，通常只修一个点；仍走同一套发版三件套和 tag。`vX.Y.Z` 按 `X.Y.Z.0` 参与更新比较（`1.4.4.1` 高于 `1.4.4`，`1.4.5` 高于 `1.4.4.1`），不要为同一内容同时打三位和四位 tag
- 发版三件套缺一不可：`<Version>`（csproj）、`CHANGELOG.md` 条目、`docs/release-notes/vX.Y.Z.md`（四位版本对应 `vX.Y.Z.N.md`）
- 发版步骤：改 `<Version>` → 写 CHANGELOG + release notes → 提交 `release: 文印助手 X.Y.Z` → 打 tag `vX.Y.Z` → 推送 `main` 与 tag → CI 出资产 → 用 `gh release edit` 写入正式说明：

  ```powershell
  git commit -am "release: 文印助手 X.Y.Z"
  git tag vX.Y.Z
  git push origin main --tags        # 仅在明确确认发版后
  gh release edit vX.Y.Z --repo n9isw274rt/docx-batch-print `
    --notes-file docs/release-notes/vX.Y.Z.md --title "vX.Y.Z — 摘要" --latest
  ```

- tag 触发 `.github/workflows/release.yml`，只产出框架依赖单文件 exe 和 `SHA256SUMS.txt`；发布后用 `gh release edit` 写正式说明，不要依赖自动生成的 Full Changelog
- **Gitee 下载镜像（默认更新下载源，1.4.4.1 起）**：发布后用 `pwsh tools\mirror-gitee.ps1 -Tag vX.Y.Z -TokenFile <本机凭据文件>`（或设置 `GITEE_TOKEN`）把 GitHub 的资产与 `SHA256SUMS.txt` 原样镜像到公开仓库 `kjhg345tr/docx-batch-print` 的 Release；脚本会回读并校验 SHA256。客户端默认从 Gitee 下载更新包、失败才回退 GitHub（更新检查仍走 GitHub API），所以**发布后必须先完成镜像再验证升级**；资产文件名必须与 GitHub 一致，Gitee token 不写入仓库，也不要打印到日志/提交说明。
- 从 1.4.0 起不再发布自带运行时的 `selfcontained` 版本（1.3.1 为最后一个）；发布时不要新增带运行时资产
- CHANGELOG 与 release notes 面向用户：不写内部 bug/打磨、测试数、验证过程、截图更新或“文档同步”；验证过程与验收记录集中放 `docs/DEVELOPMENT.md`

## 代码约定

- 代码风格遵循 `.editorconfig`；可运行 `dotnet format src/DocxPrint.csproj`
- 不引入第三方 NuGet 包（测试项目除外）；不提交密钥/凭据
- WPS 的 COM 调用统一在 `PrintEngine` 的 STA 线程内完成；UI 线程不碰 COM、不做阻塞操作
- 打印相关改动附上 `--selftest` 运行结果
- 用户可见的行为变化要同步 CHANGELOG；使用方式变化要同步 README
- CHANGELOG / 更新记录只写用户可见变化：不写未发版前的内部 bug/打磨、测试数、验证过程或截图更新；未发版的中间迭代合并后发版前统一整理。内部验证放 `docs/DEVELOPMENT.md` / 提交说明
- 文档里不写死测试数量（以 `dotnet test` / CI 输出为准）；原型阶段不逐轮同步截图和文档

## 文档分工（避免重复维护）

- `README.md`：面向使用者的功能、操作、兼容与限制
- `CONTRIBUTING.md`：**流程唯一来源**——提交、分支、发布、资产、代码与文档约定；其他文档引用它，不重复整套流程
- `AGENTS.md`：交接用的硬性约束、已验证/未验证结论、已知缺口；流程规则链接到本文，详细实现/验收记录链接到 DEVELOPMENT
- `docs/DEVELOPMENT.md`：实现细节、线程/完成判定、**验证记录与验收清单**
- `CHANGELOG.md`：按版本的用户可见变化总账；release notes 是面向用户的单版说明，二者都不放验证日志、测试数和内部打磨
- `docs/design/`：历史设计记录（顶部标注；规则仍有效，当前 UI 以 README/AGENTS/代码为准）

## 目录约定

- `src/` 代码；`docs/` 文档（开发说明、每版 release notes、历史设计记录、截图）；`.github/` 工作流与 Issue 模板（不设 PR 模板）；`tools/` 仅放项目自身需要的脚本（`make-icon.ps1`、`mirror-gitee.ps1`）
