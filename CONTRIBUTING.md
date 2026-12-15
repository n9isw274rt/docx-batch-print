# 贡献 / 开发约定

本项目由少量维护者直接向 `main` 提交，**不接收 Pull Request**、不开分支保护；外部贡献请先开 Issue 讨论，由维护者确认后直接提交。下面这些约定由 CI 和维护者检查。

## 提交

- 直接提交到 `main`，不接收 PR、不开分支保护；外部贡献走 Issue，不通过 PR
- **默认只在本地 commit，不自动 push**；只有用户/维护者明确要求“推送”或“发版”时，才执行 `git push` / 推送 tag
- 提交信息格式：

  ```
  type: 中文摘要
  ```

  `type` 取 `feat` / `fix` / `docs` / `chore` / `refactor` / `test` / `release`；可加 scope，如 `fix(update): 修复更新器参数转义`
- 一条 commit 只做一件事
- 破坏性改动在 type 后加 `!`，并在正文写 `BREAKING CHANGE:`
- 改完先构建，确保 `dotnet build src/DocxPrint.csproj -c Release` 零警告（CI 用 `-warnaserror`）

## 版本与发布

- **发布必须得到用户/维护者明确确认**；未确认时只本地 commit，不 `git tag`、不 push、不创建 Release
- SemVer：`vX.Y.Z`，tag 只从 `main` 打
- 发布前必须同步：`<Version>`（csproj）、`CHANGELOG.md`、`docs/release-notes/vX.Y.Z.md`
- tag 触发 `.github/workflows/release.yml`，产出框架依赖单文件 exe 和 `SHA256SUMS.txt`
- 从 1.4.0 起不再发布自带运行时的 `selfcontained` 版本（1.3.1 为最后一个）；发布时不要新增带运行时资产
- 发布后用 `gh release edit` 写入正式说明，不要依赖自动生成的 Full Changelog

## 代码约定

- 代码风格遵循 `.editorconfig`；可运行 `dotnet format src/DocxPrint.csproj`
- 不引入第三方 NuGet 包（测试项目除外）
- WPS 的 COM 调用统一在 `PrintEngine` 的 STA 线程内完成；UI 线程不碰 COM、不做阻塞操作
- 打印相关改动附上 `--selftest` 运行结果
- 用户可见的行为变化要同步 CHANGELOG；使用方式变化要同步 README
- CHANGELOG / 更新记录只写用户可见变化：不写未发版前的内部 bug/打磨、测试数、验证过程或截图更新；未发版的中间迭代合并后发版前统一整理。内部验证放 `docs/DEVELOPMENT.md` / 提交说明
- 文档里不写死测试数量（以 `dotnet test` / CI 输出为准）；原型阶段不逐轮同步截图和文档

## 目录约定

- `src/` 代码；`docs/` 文档（开发说明、每版 release notes、历史设计记录、截图）；`.github/` 工作流与 Issue 模板（不设 PR 模板）；`tools/` 仅放项目自身需要的脚本（当前只有 `make-icon.ps1`）
