# 文印助手 — 开发交接说明

本文件写给**接手这个仓库的人或下一个会话**。目标是让你在不开历史对话的情况下，十分钟内知道怎么改、怎么测、怎么发版。

## 项目一句话

Windows 桌面小工具（WinForms / .NET 8），把一批 `.docx` 串行送进指定打印机。通过 WPS 的 COM 接口送印（`KWPS.Application`），**不依赖 Word**。

- 仓库：https://github.com/n9isw274rt/docx-batch-print
- 当前版本：见 `src/DocxPrint.csproj` 的 `<Version>` 与最新 tag

## 常用命令

```powershell
# 构建（必须零警告）
dotnet build src/DocxPrint.csproj -c Release

# 发布单文件（约 260 KB，框架依赖）
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false `
  -p:PublishSingleFile=true -o out

# 自检：无界面跑完整打印链路（先装 WPS，拿虚拟打印机试）
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1

# 提交（本仓库直接推 main，不开 PR）
git add -A; git commit -m "fix: ..."; git push

# 发版：改版本号 + 写 CHANGELOG + 写 release notes → 提交 → 打 tag
git commit -am "release: 文印助手 1.1.2"
git tag v1.1.2
git push origin main --tags
gh release edit v1.1.2 --repo n9isw274rt/docx-batch-print `
  --notes-file docs/release-notes/v1.1.2.md --title "v1.1.2 — 摘要" --latest
```

## 目录与职责

```
src/                  全部代码（无第三方依赖）
  Program.cs          入口：--selftest、--apply-update、单实例互斥、DPI
  MainForm.cs         主界面 + 更新流程 + 设置/关于对话框调用
  PrintEngine.cs      STA 打印引擎、卡死看门狗
  Spooler.cs          winspool P/Invoke（枚举打印机、读队列、清空队列）
  UpdateService.cs    版本检查、下载、SHA256 校验
  UpdateInstaller.cs  就地更新（Prepare/Apply/临时目录清理）
  SettingsForm.cs / UpdateForm.cs / AboutForm.cs
  AppInfo.cs          名称、版本、仓库地址（改名只改这里）
  AppSettings.cs      配置读写（%LOCALAPPDATA%\DocxPrint\settings.json）
docs/                 DEVELOPMENT（开发）、release-notes/（每版说明）、screenshot.png
.github/              issue 模板、PR 模板、workflows
tools/make-icon.ps1   生成 src/app.ico
```

配置与日志：`%LOCALAPPDATA%\DocxPrint\settings.json` 和 `logs\yyyyMMdd.log`，不写注册表。

## 改动前必须知道的约束

1. **WPS COM 只能在 STA 线程**。引擎自己建 STA 线程，UI 线程不碰 COM；进度靠 `IProgress<T>` 回传。
2. **完成判定**：`PrintOut` 返回 ≠ 打完。用 `EnumJobs` 轮询队列排空，超时 `TimeoutSec` 兜底。
3. **串行**是正确性要求，不是性能问题：并发会让打印机作业顺序错乱。
4. **看门狗**只杀本轮新建的 `wps.exe` PID；连的是用户已有实例时只标记不杀。`WaitDrain` 期间要 `Beat()`，否则会被误判卡死。
5. **更新资产是单文件 `.exe`**，`UpdateService` 按评分选资产（exe 优先、跳过 selfcontained 和预发布 tag）；`UpdateInstaller.Prepare` 同时兼容 exe/zip。下载后必须过 `SHA256SUMS.txt` 校验。
6. **更新器必须从临时副本启动**，用 `ProcessStartInfo.ArgumentList` 传参（手工拼引号会被目录末尾反斜杠转义）。
7. **从临时目录运行（如压缩包里直接双击）时禁用自动更新**，`IsRunningFromTemp` 判定。
8. `JOB_CONTROL_DELETE = 5`；`PRINTER_CONTROL_PURGE` 需要 `PRINTER_ALL_ACCESS` 权限句柄，失败才回退逐条删除。
9. **不要假设 exe 文件名叫 `DocxPrint.exe`**。用户直接运行下载的 `DocxPrint-vX.Y.Z-win-x64.exe` 很常见，更新器必须用当前进程的实际文件名（`Environment.ProcessPath`），否则会报「临时副本创建失败」。

## 仓库约定

- **直接提交到 `main`**，不过 PR、不开分支保护。分支用 `feat/xxx` / `fix/xxx` 可选。
- **commit 格式**：`type: 中文摘要`，type ∈ `feat` `fix` `docs` `chore` `refactor` `test` `release`。一条 commit 一件事。
- **版本**：SemVer `vX.Y.Z`，tag 只在 main 上打；`<Version>` 与 tag 一致（CI 也会用 tag 注入）。
- **发版三件套**：tag + `docs/release-notes/vX.Y.Z.md` + CHANGELOG 条目，缺一不可。
- **资产**：`DocxPrint-vX.Y.Z-win-x64.exe` + `SHA256SUMS.txt`；自包含包只在 `x.0.0` 附带。
- **CHANGELOG**：Keep a Changelog 结构，分类「新增 / 变更 / 修复 / 移除 / 安全」，写用户可见的变化。
- **不引入第三方 NuGet 包**（测试项目除外）；不提交密钥。
- README 面向使用者，技术细节放 `docs/DEVELOPMENT.md`。

## 改 UI 时注意

布局/按钮/文案的改动**要实际打开对应窗口截图确认**，不要只看代码——曾出现过设置对话框说明文字撑宽窗口、底部按钮被裁切而静态审计没发现的情况。三个对话框（设置、关于、发现新版本）都要看。

主界面的几条约定（改之前先看，别改回去）：

- 第一排（打印机/刷新/份数/操作按钮）和底排控件都放在 `TableLayoutPanel` 里，靠 `Anchor`（只锚左右、不锚上下）由布局自动垂直居中；不要用 `Margin.Top` 硬凑，换字体/DPI 后中线会歪。
- 列表表头常驻：空列表提示 `_lblEmpty` 只铺在表头下方，位置由 `PositionEmptyHint()` 按 `ListHeaderHeight` 计算；不要改回 `Dock = Fill`，否则表头会被盖住。
- 运行日志区与文件列表同一套观感：1px 单线边框 + 白底 + 同高标题行（`ListHeaderHeight`），左留白与列表文字对齐；不要改回 `GroupBox`。


## 已知未做的事（接手可从这里挑）

- 只重打失败项 / 单行重打
- 按修改时间等其他列排序（目前只支持点「文件名」列排序）
- 页数预统计、总行独立份数
- 自动更新下载+校验的完整链路在真实网络下未验证（这台机器访问 `release-assets.githubusercontent.com` 超时）
- 代码签名（当前未签名，SmartScreen 会拦）
- 单元测试（尚未建立测试项目）
- 少数低优先级问题：`Visible=false` 可能隐藏用户自己的 WPS 窗口；未处理异常弹框后继续运行；多屏恢复未 clamp 到工作区


