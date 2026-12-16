# 开发说明

面向需要修改代码的开发者。使用者请参阅 [README](../README.md)。

## 目录结构

```
src/
├─ Program.cs      入口：单实例互斥、DPI 设置、全局异常处理、--selftest 与更新器模式
├─ MainForm.cs     界面（纯代码构建，无 designer 文件）
├─ PrintPlan.cs    打印规则/分段计划：日常整份、封面/内容分打、封皮按页分打（纯逻辑，可单测）
├─ PrintEngine.cs  打印引擎：STA 线程、WPS COM 调用、分段送印、卡死看门狗
├─ Spooler.cs      winspool 互操作：枚举打印机、读取队列、清空队列；后台状态位映射
├─ PrinterStatus.cs 打印机状态探测：PJL INFO STATUS/PAGECOUNT、面板文字映射、端口解析、串行编排 IPP/SNMP/PJL
├─ PrinterNetStatus.cs IPP / SNMP Printer MIB 只读探测、状态合成（可打印/不可打印、耗材、纸盒、告警）
├─ UpdateService.cs  版本检查与更新包下载
├─ UpdateInstaller.cs  就地更新（解压、覆盖、重启）
├─ SettingsForm.cs   设置对话框：打印与队列 / 日志与配置 / 更新，恢复默认与目录入口
├─ UpdateForm.cs     更新确认/下载/安装弹窗（唯一安装入口）
├─ ReleaseNotesFormatter.cs  更新说明 Markdown → RichTextBox 轻量排版
├─ AboutForm.cs      关于对话框：版本、运行环境、目录、诊断复制、链接、检查更新入口
├─ AppDiagnostics.cs 运行环境/诊断文本（系统、.NET、WPS 注册表、目录；不建 COM）
├─ AppInfo.cs      名称、版本与仓库地址
└─ AppSettings.cs  配置读写（%LOCALAPPDATA%\DocxPrint\settings.json）
```

## 线程模型

```
UI 线程 ──创建──▶ STA 线程（PrintEngine.RunCore）
   │                    │
   │◀── IProgress ──────┘  进度回调，Progress<T> 自动切回 UI 线程
   │
   └─ BeginInvoke ──▶ 后台探测打印机状态后的界面刷新
```

三条约定，违反会直接导致故障：

1. WPS 的 COM 对象只能在 STA 线程上使用。`Task.Run` 使用 MTA 线程池，
   在其中创建 COM 实例会抛出异常，因此引擎显式创建 STA 线程。
2. UI 线程不执行阻塞操作：不调用 COM、不查询打印机状态、不读写大文件。
   打印机状态探测放在 `Task.Run` 中，完成后经 `PostToUi()` 回到 UI 线程。
3. 取消操作表示“不再提交新任务”，当前文档仍会送出，以免在打印机中留下半份作业。

## 完成判定

`PrintOut` 仅表示作业已交给打印后台，并不代表打印完成。
实测 WPS 约 500 ms 即返回，`BackgroundPrintingStatus` 随即归零。

实际判定依赖轮询 `EnumJobs`：

```
送出 → 队列中出现作业 → 队列排空 → 该份完成
```

作业刚送出时队列可能尚未反映，因此设置 2.5 秒宽限期；
`TimeoutSec`（默认 180 秒）用于应对离线打印机。

## 卡死看门狗

WPS 遇到加密文档、损坏文件、字体缺失、宏警告时会弹出模态窗口，
此时 `Documents.Open` / `PrintOut` 不会返回，也无法安全中断。

`HangWatchdog` 的处理方式：超过 `HangSeconds`（默认 120 秒）无心跳，即结束
**本程序启动的** `wps.exe` 进程，使 COM 调用抛出异常，随后重建实例并重试该文档。

仅在实例由本程序创建时执行（启动时依据 `Documents.Count == 0` 判断）。
若连接的是用户正在使用的 WPS 实例，看门狗不会终止进程，只记录日志。

## 清空队列的权限

`PRINTER_CONTROL_PURGE` 属于打印机级操作，需要管理员权限（实测普通权限一律返回 5）。
实现策略为：先尝试 PURGE，失败后逐条调用 `SetJob(JOB_CONTROL_CANCEL)`，
可取消当前用户提交的作业，其余作业失败并如实报告。

## 封面/内容分打（皮内打印）

队列级打印模式：日常整份 / 封面内容分打 / 封皮按页分打（默认日常）。历史设计记录见 `docs/design/cover-content-print.md`（UI 描述为当时设计，规则仍有效；当前 UI 见上节），要点：

- UI：顶部「打印设置」组里「打印方式」单选三选一（日常 / 封面内容分打 / 封皮按页分打），参数和提示固定在同一行/下一行；共享同一队列；`AppSettings` 保存 `CoverCopies` / `ContentCopies` 及 `PrintMode`。
- **模式记忆**：`AppSettings.PrintMode`（默认 0 日常）在启动时恢复（`Math.Clamp(0,2)`）；切换模式时立即保存（异常退出不丢），`SaveSettings` 也保存；启动日志记录当前模式；旧配置无字段时回落日常。`AppSettingsTests` 覆盖默认值/JSON 往返/旧配置回落。
- 规则：`PrintPlanBuilder`（`src/PrintPlan.cs`，纯逻辑）把 `PrintRule.Cover(P,N)` 编译成 `PrintSegment[]`：
  `P > N` → `[第1页 × (P-N), 全部 × N]`；`P == N` → `[全部 × N]`；`P < N`、1 页文档 `P > N` 报错。
- 引擎：每个任务先打开文档取页数 → 解析计划 → 两段连续 `PrintOut` → 最后等一次队列；停止只在文件边界生效；部分送出标失败、不自动重打整行；`--selftest` 的页码范围也走同一 `PageRange`。
- **WPS 坑**：`PrintOut` 第 9 参 `Pages` 不生效；必须 `Range=3` + `From`/`To` 才能只打某几页（`MapPageRange`）。
- 封面模式日志/tooltip：`封皮 P + 内容 N×(L-1) = 实际页数`；列表页数列仍是逻辑页数。
- 测试：`tests/DocxPrint.Tests/PrintPlanTests.cs`；Phase 0 实测记录见设计文档 6.4；真实打印机单面物理顺序仍需真机验证（Xerox 离线时不得拿 priPrinter/PDF 冒充）。

## 封皮按页分打（多页封皮）

「打印设置」里的第三种打印方式，与旧封面模式并存；独立参数、独立持久化（`PageCoverPages=3`、`PageCoverCopies=4`、`PageContentCopies=1`）。历史设计记录见 `docs/design/page-grouped-cover.md`（UI 描述为当时设计，规则仍有效；当前 UI 见上节）。

- 规则：前 K 页封皮，每页各打 P 份并按页分组；第 K+1～L 页内容整份打 N 份；不要求 `P >= N`，要求 `1 <= K < L`；单面。
- 计划：`PrintSegment` 带 `Collate`，新模式固定两段：
  `Exact(1,K) × P, Collate=false` + `Exact(K+1,L) × N, Collate=true`；
  物理页数 `P*K + N*(L-K)`。
- **WPS 第 12 参 Collate**：`Range=1..3, Copies=4` 默认按套 `123 123 123 123`，传 `Collate=false` 才是 `1111 2222 3333`（Phase 0 用 Microsoft Print to PDF 验证）。引擎 `PrintOut` 必须传第 12 参；不要改回只传 11 参。
- 队列实测：封皮作业 TotalPages=K、内容作业 TotalPages=L-K，顺序正确；真机物理顺序待验证（Xerox 离线）。
- 部分失败：封皮已送出/内容未送出时提示“封皮已送出，内容未送出”。
- 测试：`PrintPlanTests` 覆盖新模式的订单/页数/边界/`Collate`/P<N 用例。

## 共享打印机与打印队列

当前实现把每个文件作为一个 WPS `PrintOut` 作业送进本机 spooler，`WaitDrain` 只轮询本机队列是否为空：

- **“完成”的边界**：`PrintOut` 返回 + 本机队列空（或超时警告）；直连 TCP/IP 网络打印机时，本机队列清空通常只代表作业已交给打印机，不代表纸张已经打完。
- **本机 vs 他机**：本机其他程序/用户的作业会进入同一本地队列，`WaitDrain` 会等整个队列；其他电脑直接发给同一台网络打印机的作业本机看不到，可能在打印机内部插到我们的作业/两段之间。
- **不做的改进**（用户已确认，见 README/AGENTS）：开始前队列提示、job 级追踪、批量连续提交、独占/暂停打印机、单作业合并、修改“完成”/“清空打印队列”文案或加确认。
- **封面/内容分打**：两段连续提交、最后只等一次队列；仍不保证外部作业不插入；严格连续需专用打印机/错峰。
- `停止` 只停止后续提交，已进入队列的作业仍会打印；`清空打印队列` 只清本机队列，管理员权限下可能清掉本机其他人的作业。

## 自动更新

更新包永远只有**一个主程序 exe**。更新过程不复制、不备份、不删除安装目录里的其他文件：

```
%TEMP%\DocxPrint-update-<时间>-<pid>-<随机>\     （只保留一天）
├─ update.bin       下载的原始文件（可能随后被 Prepare 复制成 new\DocxPrint.exe）
├─ new\DocxPrint.exe  校验后的新版主程序
├─ updater\<当前 exe 文件名>   当前版本的最小副本，作为更新器进程
└─ backup\<当前 exe 文件名>    旧版主程序（唯一的备份）
```

流程：

1. 主程序下载并用 `SHA256SUMS.txt` 校验更新包，`Prepare` 只取出其中一个 exe（zip 也只提取 exe；拒绝非 PE 文件）。
2. 把当前 exe 复制到 `updater\`（单文件发布只复制 exe；开发构建才附带 dll / deps / runtimeconfig），以 `--apply-update` 启动更新器，然后退出。
3. 更新器等父进程退出（最多 30 秒）后，只替换安装目录里的**主程序 exe**：
   先清除目标 exe 的只读属性（微信接收文件常带只读；不清会报 `Access to the path is denied.`），
   新 exe 先复制到目标目录旁的 `.tmp` 并核对哈希 → 备份旧 exe 到 `backup\` → 同目录改名覆盖。
   覆盖不了就重试；仍失败则旧 exe 原样保留。替换后启动新 exe 失败会用备份还原，还原同样清只读。
4. 新程序启动后，后台清理 `%TEMP%\DocxPrint-update-*`：旧版（1.2.2 及更早）遗留的 `app/` 整目录副本立即删除；新版临时目录保留一天。

更新资产选择（`UpdateService.ScoreUpdateAsset`，兼容 1.3.1 及更早的历史带运行时版）：

- 运行中的 exe ≥16MB 判定为带运行时版（`IsRunningSelfContained`），优先选 `*selfcontained*.exe`；
- 框架依赖版优先选普通 `.exe`；类型不匹配 +4 分只作兜底；预发布 tag 不参与；
- **从 1.4.0 起不再发布 `selfcontained` 资产**（用户明确），选择逻辑保留仅为了兼容历史版本；不要重新加入带运行时构建/上传；
- 1.3.1 带运行时版升级到 1.4.0 时没有匹配资产，会兜底选到框架依赖版（需要 .NET 8 运行时）；README/release notes 已提示。

### 更新交互（2026-12-15 改版，详见 `docs/design/update-ux.md`）

- **检查**：启动后后台查一次，运行期间每 30 分钟复查；**已去掉 24 小时节流**（用户明确要求；不要再加 `LastUpdateCheckUtc`）。自动检查失败安静；手动检查（状态入口/右键）失败才显示重试。手动检查发现新版本会直接打开更新弹窗；自动检查发现新版本则按设置决定是否后台自动下载。
- **状态**：底部入口显示 `检查更新` / `已是最新版本 X` / `发现新版本 vX，点此查看` / `正在下载 vX… N%` / `新版本 vX 已就绪，点此查看` / `vX 下载失败/校验失败，点此重试` / `已跳过 vX`。入口位于底部右侧，固定宽度 `Sc(220)`、右对齐、`AutoEllipsis` + ToolTip 全文；按钮已移到右侧操作栏，状态文字变化不再推动任何按钮（固定宽度仍保留，避免状态自身抖动）。右键跳过菜单保留。
- **安装确认**：`UpdateForm` 是唯一安装入口；自动下载只准备包，不自动安装。已自动下载时弹窗显示“已下载并校验”，直接准备/重启；未下载时在弹窗内下载并显示进度。`MainForm` 不再有直通 `ApplyDownloadedUpdate`。
- **弹窗内容**：抬头（新版本、当前→新版本、包大小）、`ReleaseNotesFormatter` 排版的说明、状态/进度、`立即更新并重启` / `稍后` / `跳过此版本` + `打开发布页`。打印中可打开查看，但安装按钮禁用。失败保留弹窗，可重试/手动下载；关闭取消下载并清理临时目录。
- **跳过**：只抑制自动提醒；手动检查忽略 `SkippedVersion`，看到后清除跳过记录。`UpdateService.CheckAsync(CancellationToken)` 不再接收 skipped 参数，由 `MainForm` 判断；自动检查遇到跳过版本只显示“已跳过 X”，点击仍可打开弹窗更新。
- **并发/清理**：`_updateChecking` / `_updateDownloading` / `_updateDialogOpen` 防重复检查、并发下载和弹窗期间自动检查；下载途中被跳过后，完成时不能把状态改回“已就绪”；跳过/稍后/失败以 `_pendingZip` 文件和临时目录为准同步。
- **Gitee 下载源（1.4.4 起备用；1.4.4.1 起默认）**：`UpdateService.DownloadUpdateAsync` 默认先试 Gitee（小包 40 秒、大包 2 分钟）；失败/超时/内容不完整且未取消时，回退 GitHub `info.AssetUrl`（沿用调用方总超时）。`UsedGitee=true` 时校验改用 `GiteeMirrorUrl(info.Tag, "SHA256SUMS.txt")`，回退 GitHub 时用 `info.SumsUrl`，不混用；自动下载回退 GitHub 时日志写“Gitee 镜像下载失败，已改用 GitHub 下载”。`CheckAsync` 仍只走 GitHub API。`GiteeMirrorUrl` 有单测；镜像发布用 `tools/mirror-gitee.ps1`（从 GitHub Release 取资产 → 按 `SHA256SUMS.txt` 核对 → 创建/更新 Gitee Release → 上传 → 回读并核对 SHA256）。Gitee 公开仓库 `kjhg345tr/docx-batch-print`；token 只从环境/本机文件读取，不入库。v1.4.3、v1.4.4、v1.4.4.1 均已镜像；1.4.4 客户端仍是先 GitHub 后 Gitee，1.4.4.1 起默认 Gitee。
- **验收记录**：真实升级链路已实测——1.4.0（含新更新机制构建）→1.4.1、v1.4.1 正式包→v1.4.2（后台下载/校验 → 已就绪 → 弹窗 → 立即更新并重启 → 版本号与“已是最新版本”）；弹窗正常/打印中/下载失败重试、手动/自动检查、Markdown 排版已验证；跳过/稍后的鼠标点击未单独自动化（逻辑走查）；1.4.0 及更早升级到 1.4.1+ 仍走旧更新器，无法用旧版验证新弹窗。Gitee 备用源的真实回退与 1.4.4 升级验证见下方「Gitee 备用下载验证」。
- `ReleaseNotesFormatterTests` 覆盖标题/列表/引用/代码块/粗体/行内代码/链接渲染；`AppDiagnosticsTests` 覆盖诊断文本与环境描述；`PrinterStatusTests` 覆盖 PJL 解析/面板映射/后台状态位/虚拟端口；`AppSettingsTests` 覆盖模式记忆。

### Gitee 备用下载验证（2026-12-15）

- 背景：GitHub API（检查更新）在本机正常，但 Release 资产 CDN 下载超时；Gitee 发布页下载约 1 秒。
- 镜像：公开仓库 `kjhg345tr/docx-batch-print`；v1.4.3、v1.4.4 的 exe 与 `SHA256SUMS.txt` 均与 GitHub 同名同哈希（v1.4.4：338,547 bytes，SHA256 `7D5385F56232F92021D73F032A64A60E91B1A0C38C9AD08C333628D7FB6866F1`）。`tools/mirror-gitee.ps1` 已实测 1.4.3 幂等更新与 1.4.4 首次创建/上传/回读校验（Gitee 单个 Release 查询接口返回 500，脚本改用列表接口）。
- 自动后台下载：用 1.4.4 代码临时构建并标记为 1.4.3（模拟旧版）→ 检查到 v1.4.4 → GitHub 下载约 40 秒超时 → 日志 `v1.4.4：GitHub 下载失败，已改用 Gitee 镜像下载` → 校验 → 底部“新版本 v1.4.4 已就绪，点此查看”；弹窗显示 1.4.3 → 1.4.4、约 330 KB、已下载并校验。
- 手动下载：关闭自动下载时状态为“发现新版本 v1.4.4”；点开弹窗后点击「立即更新并重启」才开始下载，约 45 秒（含 GitHub 超时回退）后校验并重启成功。
- 两条路径都验证了“安装要确认”：点击更新入口后、点「立即更新并重启」前 exe 仍为 `1.4.3.0`；安装后 `FileVersion 1.4.4.0`、大小 338,547、SHA256 与 GitHub v1.4.4 发布包一致，新窗口标题 `文印助手 1.4.4`。
- **1.4.4.1（Gitee 默认）验证**：用 1.4.4.1 代码临时构建并标记为 1.4.4 → 检查到 v1.4.4.1 → 默认走 Gitee：开始下载到“已就绪”约 2 秒（无 GitHub 回退日志）→ 弹窗 1.4.4 → 1.4.4.1（约 330 KB，已下载并校验）→ 点安装前 exe 仍为 1.4.4.0 → 安装后 `FileVersion 1.4.4.1`、338,551 bytes、SHA256 `4878E7AF359DD350D12218214A3FE965DA5432D89FD90906B352D6CF8C706F02`（与 GitHub CI 资产一致）；标题/关于/“已是最新版本”均显示 1.4.4.1。`tools/mirror-gitee.ps1` 对四位 tag `v1.4.4.1` 首次创建/上传/回读校验成功。
- **实际 v1.4.4 → v1.4.4.1**：从 Gitee 取 v1.4.4 正式包（SHA256 `7D5385…`）运行，约 41 秒后已就绪（本次 GitHub CDN 可直连但约 25 秒，未出现回退日志），确认后安装为 1.4.4.1（同哈希 `4878E7…`）。上一正式版可正常收到四位版本更新。
- **1.4.4.2（修复分栏崩溃 + Gitee 默认）**：v1.4.4.1 正式包（从 Gitee 取得，338,551 bytes，SHA256 `4878E7…`）→ 检查到 v1.4.4.2 → 默认 Gitee 下载（无 GitHub 回退日志；开始下载到已就绪约 5.8 秒）→ 弹窗 1.4.4.1 → 1.4.4.2（约 331 KB，已下载并校验）→ 点安装前 exe 仍为 1.4.4.1 → 安装后 `FileVersion 1.4.4.2`、339,063 bytes、SHA256 `30A940776E1951451D0DE711CD48DAFEF4C610E1A0095819002C5099D5AC1499`（与 GitHub CI 资产一致）；标题/关于/“已是最新版本”均显示 1.4.4.2。`tools/mirror-gitee.ps1` 对 `v1.4.4.2` 首次创建/上传/回读校验成功。**但对方 Win11 确认 1.4.4.2 仍会出现 SplitterDistance 报错**（见下节，改为移除 SplitContainer）。
- **1.4.4.3（自绘分栏 + Gitee 默认）**：v1.4.4.2 正式包（339,063 bytes，SHA256 `30A94077…`）→ 检查到 v1.4.4.3 → 默认 Gitee 下载（无 GitHub 回退日志；开始下载到已就绪约 5.1 秒）→ 弹窗 1.4.4.2 → 1.4.4.3（约 332 KB，已下载并校验）→ 点安装前 exe 仍为 1.4.4.2 → 安装后 `FileVersion 1.4.4.3`、340,087 bytes、SHA256 `90522A6633C044BF595F70A48FA41EF4C8FEF0436B1D934D287988DF499DB0B4`（与 GitHub CI 资产一致）；关于/“已是最新版本”显示 1.4.4.3。对已安装的 1.4.4.3 发布包做最小化/还原、最大化/还原、880×520/1000×700/1200×900/700×400/200×100、拖动日志分隔条 +30px（150→180）、正常关闭：无错误框，保存的 `LogHeight` 合法（180）。`tools/mirror-gitee.ps1` 对 `v1.4.4.3` 首次创建/上传/回读校验成功。
- 未验证：1.4.4.1 默认 Gitee 失败后回退 GitHub 的成功路径（本机 Gitee 一直可用）；真正 1.4.3 客户端（不含备用源）在 GitHub 下载不通时的自动升级——需手动从 Gitee 下载新版；Gitee 镜像同时不可用时的回退失败提示。

### 四位版本号（微小修复，2026-12-15）

- `.NET` 的 `-p:Version=1.4.4.1` 构建/发布 0 警告，`AssemblyVersion`/`FileVersion` 均为 1.4.4.1；CI 同样以 `-p:Version=<去掉 v 的 tag>` 传入，`v*` 触发规则不受影响。
- `AppInfo.FormatVersion`：`Revision > 0` 显示四位（1.4.4.1），否则显示三位（1.4.4）；不要改回 `ToString(3)`（会把 1.4.4.1 显示成 1.4.4）。实测 1.4.4.1 构建：窗口标题 `文印助手 1.4.4.1`、底部 `已是最新版本 1.4.4.1`、关于 `版本 1.4.4.1`、`FileVersion 1.4.4.1`。
- `UpdateService.ParseVersion` 支持四位 tag，并按 `Version` 四段比较；单测覆盖 `1.4.4.0 → 1.4.4.1`、`1.4.4.1 → 1.4.4.2 / 1.4.4.10`、`1.4.4.1 → 1.4.5`，以及旧包/当前包不降级。`GiteeMirrorUrl` 四位 tag 用例通过。
- 1.4.4.1 已作为首个四位版本真实发布：CI 产出 `DocxPrint-v1.4.4.1-win-x64.exe`（338,551 bytes；SHA256 `4878E7AF…706F02`），Gitee 四位 tag Release 与 1.4.4 → 1.4.4.1 自动升级均实测通过（见上「Gitee 备用下载验证」）。

### 窗口分栏崩溃修复（2026-12-16）

- 现象：错误框“程序遇到未处理的错误：SplitterDistance 必须在 Panel1MinSize 和 Width - Panel2MinSize 之间。”
- 第一次修复（1.4.4.2）：`SafeSplitContainer : SplitContainer` 包 `OnLayout`/`OnKeyUp` 并跳过 `extent < Panel2MinSize + SplitterWidth`，期望兜住 WinForms 内部 `ResizeSplitContainer → ApplySplitterDistance → SplitterDistance` 的 `InvalidOperationException`。**对方 Win11 确认 1.4.4.2 仍复现**；本机 Win10 100% 缩放、最小化/最大化/缩放/拖分隔条均未复现，日志也无对应 `[崩溃]` 堆栈。说明继续在 `SplitContainer` 上包 `OnLayout` 仍有未覆盖的 WinForms 内部布局/DPI 路径。
- 最终方案（**1.4.4.3 已发布**）：**移除 WinForms `SplitContainer`**，不再使用 `SplitterDistance`，从根上消除该异常源。
  - `_splitGrid`：`TableLayoutPanel` 3 行（列表 `Percent 100`、分隔条 `Absolute Sc(6)`、日志 `Absolute` 高度），`Dock=Fill`，保留原来的 3px 外边距与 `#E1E5EA` 分隔条颜色。
  - `_splitBar`：普通 `Panel` 分隔条，`Cursor=SizeNS`、`AccessibleName=日志分隔条`；`MouseDown` 记 `Cursor.Position.Y` 与起始 `_logHeight`，`MouseMove` 用屏幕坐标差值改高度（`Capture`），`MouseUp`/`MouseCaptureChanged` 结束拖动。
  - `_logHeight`：当前日志区高度（像素），只由 `SplitLayoutMath.TryClampLogHeight(available, wanted, LogMinHeight=Sc(86), ListMinHeight=Sc(60), out height)` 产生；`available = _splitGrid.Height - SplitterBarHeight(Sc(6))`。空间不足以同时放下最小列表+最小日志时返回 false、保持原布局；`wanted <= 0` 默认一半。`ApplySavedLogHeight`（Shown 后恢复 `_cfg.LogHeight`）、`NormalizeLogHeight`（`_splitGrid.SizeChanged`）、`ApplyLogHeight`（拖动）都走它。
  - `SaveSettings` 只写 `TryClampLogHeight(...)` 夹取后的 `_logHeight`（当前尺寸放不下时保留上一次合法值），不可能再写出负数。
  - 已删除 `src/SafeSplitContainer.cs`、`SafeSplitContainerTests.cs`；`SplitLayoutMathTests` 覆盖夹取边界（含 `available=145/146` 最小边界、150% 缩放数值）与负值/超范围遍历。`InternalsVisibleTo DocxPrint.Tests` 仅用于 `SplitLayoutMath`。
- 验证（本机 Win10 100%）：`dotnet build -warnaserror` 0 警告；`dotnet test` 123 项全部通过；实际启动 1000×700 截图，列表/日志/分隔条位置与原布局一致；UIA 定位「日志分隔条」向上拖 50px，关闭后 `LogHeight` 由 150 → 200 并持久化；再启动做最小化/还原、最大化/还原、880×520/1000×700/1200×900/700×400/200×100，再正常关闭后 `LogHeight` 仍为合法 200（不再是负数）、无错误框。1.4.4.3 发布包实测见上「Gitee 备用下载验证」。**未验证：对方 Win11 机器上的真实环境（需对方升级 1.4.4.3 后复测）。**

### 打印机状态显示（2026-12-15）

- 顶部设备行「刷新」左侧 `设备：xxx` 固定宽度 90、右对齐、AutoEllipsis + ToolTip；点击重探。打印机下拉吃掉剩余宽度；已验证 880 下 `设备：就绪` 完整显示且按钮不移动。
- **2026-12-15 紧凑布局重做 → 去掉列表工具条 → 右侧操作栏**：顶部设备行（仅打印机/状态/刷新）→ 固定高度「打印设置」（模式单选 + 参数同行、提示下一行，切换不改变高度）→ 主体两列：左侧文件列表/日志，右侧操作栏 → 底部（进度/当前文件 + 更新状态）。右栏列宽 `Sc(128)`、按钮宽 120：`开始打印`（加粗 120×48）/`停止`（120×48，同尺寸）→ `添加文件…`/`清空列表`（Win32 标准高约 27）→ 弹性空白 → 分隔线 → `关于`/`设置`/`日志目录`/`清空打印队列`（标准高约 27）；**「更多」菜单已取消**。`MinimumSize` 为 880×520；`开始打印` Margin top `Sc(2)` 使顶边与列表顶边对齐（实测 155=155）。参数数字框与标签/单位同一中线（行标签 Margin top 4、数字框 Margin top 3；UIA 实测中心一致）。`_btnAdd`/`_btnClear`/`_btnPurge` 打印中禁用；`_btnClear` 空列表禁用；添加文件仍支持整窗拖放 / `Ctrl+O` / 双击空列表 / 右键；清空列表保留右键。模式单选 `_rbModeDaily/_rbModeCover/_rbModePage`，`SelectedModeIndex`/`ModeName`，`ApplyModeUi` 只切参数面板和提示；已删 `_cboMode/_coverRow/_pageCoverRow/_copiesSpacer`。打印中 `_lblProgress` 显示 `i/N · 正在打印：短文件名`（`ShortName` 12 字）。
- **整窗文件拖放**：`EnableWholeWindowDrop(this)` 递归给 Form 及全部子控件挂 `OnDragEnter/DragLeave/DragDrop`；`DragAcceptFiles(Handle,true)` + `WM_DROPFILES` 兜底内嵌子窗口；行拖拽排序只允许 `sender == _list`，且 `DragEnter`/`DragDrop` 校验；`AddPaths` 去重。空状态提示改为“拖到窗口任意位置”。外部拖放源实测：日志区、参数数字框、设置按钮均可添加；拖到已有文件/下拉去重。
- 验证：1000×700、880×565、880×520（最小尺寸）布局截图；模式切换后列表顶部位置不变；杀进程重启模式/参数恢复；右栏按钮（添加文件…/清空列表/关于/设置）可点、日志目录/清空打印队列拆开显示、开始打印/停止 120×48 同尺寸；清空后开始/清空禁用、添加仍可用；参数数字框与标签中心一致；priPrinter 5 页文档封皮按页分打完成 14 页；空列表/列表右键菜单；`AppSettingsTests` 模式记忆。
- `PrinterEntry.SpoolerStatusText` 映射 `PRINTER_INFO_2.Status`；`PrinterStatusProbe.ProbeAsync` 刷新后台状态 + 仅对当前选中、在线、TCP/IP 打印机做 PJL 只读探测（9100，`@PJL INFO STATUS` + `PAGECOUNT`；连接 1.2s / 读 0.7s）；`TryResolvePjlHost` 从标准 TCP/IP 端口注册表取 HostName（如 `192.168.1.27_1` → `192.168.1.27`）；虚拟（priPrinter/PORTPROMPT）和离线不探测。
- 短状态优先级：离线/后台异常位 > PJL 面板映射 > 后台打印中/处理中 > 未知；虚拟→`虚拟`。Tooltip 含后台状态、设备/面板原文、在线、累计页数、探测方式/时间与“看不到其他电脑作业”的提示。
- 刷新：启动/选中/刷新/点击标签触发（显示“检测中…”）+ 10 秒定时器（`showProgress:false` 静默刷新，避免每 10 秒闪一下）；本机打印期间 `_running` 跳过探测并显示 `设备：打印中`，finally 里静默重新探测；`_statusSeq`/`_statusCts` 丢弃过期结果。旧结果/旧选择不能覆盖新状态。
- 顺带修复：打印 finally 曾把 `_updateTimer` Stop/Dispose，导致自动更新复查永久停止；已移除，更新定时器只在 Dispose 释放。
- 验证：HP 在线 → `设备：就绪`（tooltip 累计页数 53514、面板“就绪”）；离线 Xerox → `设备：离线`；priPrinter → `设备：虚拟`；880/1000 截图。`PrinterStatusTests` 覆盖映射与解析；`正在打印` 未在真实他人打印时验证（映射有单测）。

### 打印机状态增强：资料室 Xerox 实测（2026-12-16）

**实测对象**：`Xerox GPD PCL6 V5.1009.1.0 资料室`，端口 `192.168.2.200`（Windows 标准 TCP/IP 端口，LPR 515，WMI `PrinterStatus=3/Normal`、`DetectedErrorState=0`、`WorkOffline=False`）。设备实际是 **Xerox VersaLink B7035**（序列号 `5DA491989`，PJL ID 与 IPP model 一致）。

- **Windows 后台**：只给 Normal/就绪，不提供耗材、纸盒、卡纸等细项；旧版 `SpoolerStatusText` 对它就绪，但 PJL 读超时 0.7s 导致最终显示“未知”。
- **PJL（9100，只读）**：`@PJL INFO STATUS` 返回 `CODE=10023 / DISPLAY="" / ONLINE=TRUE`；`PAGECOUNT=521536`；`ID="Xerox VersaLink B7035"`；`MEMORY` 可查。响应需 **2.6–8s**（含连接，常分段到达），且 `@PJL INFO CONFIG/USTATUS` 无响应。`CODE=10023` 按 PJL 标准是 Busy/Processing，但 Xerox 在 IPP 明确空闲、队列 0 时也报它（同型号/同厂机型普遍），**不能单凭 CODE 判忙**；主状态以 IPP + SNMP 为准，PJL 只作在线/面板/页数/型号补充。
- **IPP（`POST http://192.168.2.200/ipp`，端口 80/631 都可，2.0 Get-Printer-Attributes）**：`printer-state=3`（空闲），`printer-state-reasons=media-empty-report`，`printer-alert=subunitEmpty`，`printer-alert-description="074-451 Tray 4 is out of paper. Add paper to Tray 4. Printing is degraded; All other Apps are unaffected."`，`printer-is-accepting-jobs=true`，`queued-job-count=0`，model `Xerox VersaLink B7035`。`printer-supply` / `printer-state-message` 不支持；耗材需走 SNMP。
- **SNMP v2c（UDP 161，community `public`，Printer MIB）**：
  - 耗材 `43.11.1.1`：`Toner Cartridge`（type 3 toner，unit 7 impressions）`17100/30000=57%`（SN805FD51D3B070000）；`Drum Cartridge`（type 9 opc）`62898/95300=66%`（SN802456873B070000）。
  - 纸盒 `43.8.2.1`（5 个，type 3 可拔纸盘 / 5 手送）：Tray 1 A4 `375/500=75%`；Tray 2 A3 `375/500=75%`；Tray 3 A4 `430/860=50%`；**Tray 4 A4 `0/860=0%`（status 17 = 不可用+严重告警）**；Bypass A3 `0/90=0%`。纸张 `Plain/Plain Reloaded`，纸盒状态、介质字段与 43.8.2.1 列定义对应。
  - 告警 `43.18.1.1`（当前 1 条）：index 178，severity `5=warningBinaryChangeEvent`，group `8=input`，groupIndex `4`，code `13=subunitEmpty`，time `7459000` ticks，description 同上（`074-451 Tray 4 is out of paper…Printing is degraded; All other Apps are unaffected.`）。另有 `hrDeviceStatus=3(running)`；`prtMarkerLifeCount=521536` 与 PJL 页数一致。
  - 实测并行陷阱：同时发 IPP+SNMP 会让 Xerox 网络栈都拖到超时（2.8s 两者 null）；串行先 IPP（~0.2s）再 SNMP（~0.35s）稳定。程序因此串行探测，PJL 只在剩余 ≤1s 时尽力而为（PJL 缺失时 SNMP 已能提供型号/序列号/页数）。

**实现**：

- `PrinterNetStatus.cs`：`IppResponseParser`（属性长度/文本标签/多值原因/alerts）、`IppStatusProbe`（仅 `http://host/ipp`，失败再 `/ipp/print`，总 1.8s）、`SnmpStatusProbe`（最小 BER GET/GETNEXT，snmp 总 3.6s，先 sysDescr 判可达，按列遍历耗材/纸盒/告警并用 suffix 取字段，walk 失败保留部分数据）、`PrinterStatusComposer` 纯函数合成。
- `PrinterStatus.cs`：`ProbeAsync` 串行 IPP → SNMP → PJL（IPP 为空走 PJL→SNMP；虚拟/离线不探测）；`PrinterStatusSnapshot` 新增 `ReadinessText/Tip/Level` 与 `Supplies/Trays/Alerts` 的文本、Tooltip、颜色等级。
- **可打印/不可打印**：`● 可打印`（绿，1）需后台就绪/打印中且 IPP state 3/4（或无 IPP 时 PJL 面板就绪/在线）且无阻断；单盒空/低、耗材低≤15%只作为 warning，不降级为主状态。`● 不可打印`（红，2）：离线、暂停、后台异常、SNMP severity=3、IPP state=5/不接受作业、无 IPP 的 PJL 面板非就绪、所有主纸盒都空、耗材 0%。`● 未知`（灰，0）：只有后台“就绪”而无 IPP/PJL 可确认；虚拟显示 `● 虚拟`。所有主纸盒空/耗材 0% 由 `BuildAlerts` 补合成严重告警，避免告警表只报单盒空时漏判。
- **UI**：状态位全部放在设备行右侧、刷新按钮左侧（两行小字，宽 `Sc(404)`、行高 `Sc(17)`×2）：行1 `● 可打印`/`● 不可打印`/`● 未知`（粗体）+ `设备：…` + `告警：…`；行2 `耗材：…` + `纸盒：…`；每个状态位可点击重探、AutoEllipsis+Tooltip。去掉了中间版本的独立状态行，`MinimumSize` 保持 **880×520**，880 下下拉框仍完整显示默认长打印机名；`设备：缺纸`不再被 SNMP 单盒 warning 覆盖（当前为 `● 可打印` + `设备：就绪` + `告警：纸盒4 缺纸` + 黄色纸盒/告警位）。
- 测试：`tests/DocxPrint.Tests/PrinterNetStatusTests.cs`（当前实测数据、无 PJL、空闲无告警、卡纸严重告警、IPP 处理中/停止/暂停、仅 IPP、仅 PJL HP、虚拟/离线/后台异常、低耗材/低纸量、所有主盒空、PJL 面板卡纸、仅 SNMP 未知、IPP 解析成功/错误状态/垃圾）；`dotnet build -warnaserror` 0 警告，`dotnet test` 全部通过（数量以实际输出为准）。

**验证**：临时控制台直连 `IppStatusProbe`/`SnmpStatusProbe` 实测串行 IPP ~0.24s、SNMP ~0.54s、完整 `ProbeAsync` ≈1.5s（偶发打印机网络栈刚被并行压过时 ~5s，仍能出结果）；实际启动新界面（Win10 100%）在 **880×520** 与 1000×700 下，显示 `● 可打印`、`设备：就绪`、`告警：纸盒4 缺纸`、`耗材：碳粉 57% · 感光鼓 66%`、`纸盒：1 75% · 2 75% · 3 50% · 4 空 · 旁路 空`，右栏底部按钮完整可见、默认打印机名完整；未打印任何作业（只读探测）。**未实机触发卡纸/门开/停止/缺粉等故障状态**：其映射与阻断结论由单测覆盖，灯/门等物理状态无法在不干扰打印机的情况下制造；`正在打印` 仍只表示设备忙，不区分来源。

### 设置（2026-12-15 重做）

- 分组与文案见 README「设置」；数值范围/步长不变（超时 10–3600/10s，卡死 10–3600/10s，日志 0–3650/5 天），滚轮一格一步不变。
- 关闭自动检查 → 自动下载 checkbox 置灰（`AutoInstallUpdate` 保留勾选值；主窗口日志用 `AutoCheckUpdate && AutoInstallUpdate` 记录实际生效值）。
- 「恢复默认」只重置字段并写状态行，不保存；确定才应用。默认值来自 `new AppSettings()`。
- 紧凑布局：去掉旧版空余高度；`ClientSize=560x560`，约 576x599；验证了恢复默认、自动下载联动、取消关闭、文案不裁切。截图 `docs/screenshot-settings.png`。
- 按钮顺序：左下「打开配置与日志目录」「恢复默认」，右下「确定」「取消」（确定在左、取消在右，经典 Win32 顺序；`FlowDirection.LeftToRight`，`AcceptButton`/`CancelButton` 保持）。

### 关于与诊断（2026-12-15）

- `AboutForm`：图标/名称/版本、说明与免责声明、运行环境（系统 / .NET / WPS / 程序目录 / 数据目录）、链接行、状态行、复制诊断/检查更新/关闭。`检查更新…` 通过 `CheckUpdateRequested` 关闭后调主窗口 `OpenUpdateDialog()`，不复用/复制更新逻辑。
- `AppDiagnostics`：只读 `KWPS.Application` 注册与 `HKCU/HKLM\Software\Kingsoft\Office\6.0\Common` 版本的 `WPS` 状态；不创建 WPS COM、不枚举打印机；诊断文本不含文档内容/文件名/打印机列表。
- 产品名统一 `AppInfo.DisplayName`（文印助手）；单实例提示已从旧名改为 `AppInfo.DisplayName`。
- 验证：真实窗口截图、复制诊断（剪贴板内容）、检查更新关闭 About 后底部显示“已是最新版本”；`docs/screenshot-about.png`。

设计约束：

- **不要**整目录复制 `AppContext.BaseDirectory`，也不要整目录备份安装目录。安装目录可能是“下载”“桌面”甚至盘根，里面任何文件都不该进入临时目录或被动过。
- 更新器必须是**当前版本**的副本：`--apply-update` 的参数格式由启动它的旧版本自己决定，新版本只作为被动安装的文件，不承担更新逻辑。
- 临时文件必须与目标 exe 同目录（同卷）才能原子改名；`.tmp` 用当前 exe 名作前缀，启动时清理一天前的残留。
- 更新只认当前 exe 的文件名（`Environment.ProcessPath`），安装后仍以同名重启；不要写死 `DocxPrint.exe`。
- `--apply-update` 只接受临时目录内的新 exe、纯文件名，且目标 exe 必须存在；不要把参数校验去掉。
- **不要移除 `ClearReadOnly`**：微信接收的 exe 常带只读，只读目标会让 `File.Move/File.Copy` 覆盖报 `Access to the path is denied.`（1.3.1 修复）。
- **资产选择兼容历史部署方式**：代码按 exe 体积区分，保留以兼容 1.3.1 及更早带运行时版；但 **1.4.0 起不再发布带运行时资产**，当前 Release 只有精简 exe。不要把“发布 selfcontained”加回来。

2026-12 的 1.2.2 及更早版本仍会把整个安装目录复制到 `app/` 并整目录备份；从 1.2.3 起按上述设计执行。

## 构建

```powershell
dotnet build   src/DocxPrint.csproj -c Release -warnaserror
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false `
  -p:PublishSingleFile=true -o publish
```

产出约 300 KB 的框架依赖单文件，需目标机器安装 .NET 8 桌面运行时。

**从 1.4.0 起不再构建/发布带运行时（`selfcontained`）版本**（用户明确；1.3.1 是最后一个）。
不要再把 `--self-contained true` 的发布步骤或 `*-selfcontained.exe` 资产加回 workflow / Release。

推送 `v*` 标签会触发 `.github/workflows/release.yml`：构建框架依赖单文件、生成 `SHA256SUMS.txt` 并创建 Release；
`workflow_dispatch` 只需输入 tag，同样只构建这一个资产。

## 测试

```powershell
dotnet test tests/DocxPrint.Tests/DocxPrint.Tests.csproj -c Release
```

目前覆盖 `UpdateService` 的版本解析（含四位版本及与程序集版本比较）、历史资产选择（按部署方式匹配）、自包含体积判断与 Gitee 镜像 URL 生成，`AppInfo.FormatVersion` 的三位/四位显示，`SplitLayoutMath` 的日志区高度夹取，`UpdateInstaller` 的更新包准备/替换/还原/校验（含只读目标、只读新文件），`PrintPlanBuilder` 的日常/旧封面/新按页分打分段、页数公式、`Collate`、页码范围解析与校验，`PrinterStatus` 的 PJL 解析/状态位/端口解析，`PrinterNetStatus` 的 IPP 解析与状态合成（可打印/不可打印、耗材/纸盒/告警），`ReleaseNotesFormatter` 排版，`AppDiagnostics` 诊断文本，`AppSettings` 模式记忆。测试数量以实际输出为准，不在文档里写死。纯逻辑改动应补用例；测试项目是唯一允许引用第三方 NuGet 包的地方。

## 发布自动化

> 流程（含轻量/完整两套、参数、版本号与文档分工）唯一来源是 [CONTRIBUTING.md](../CONTRIBUTING.md)。默认只本地 commit；发版必须得到用户明确确认后再加 `-Yes`。

- `tools/release.ps1`：**light**（微小修复，第四位）自动完成 build/test → 版本/CHANGELOG 收口 → 从 CHANGELOG 生成 `docs/release-notes/vX.md` → commit/tag/push → 等 CI → 读资产哈希 → `mirror-gitee.ps1` 镜像 → `gh release edit --latest`。**full** 额外调用 `tools/verify-upgrade.ps1` 做上一正式版→新版本的实际升级（Gitee 默认下载、弹窗截图、确认后安装、SHA256/关于版本、最小化/最大化/缩放/拖动分隔条、`LogHeight` 合法），成功后自动把验证记录追加到本文末尾“自动发布验证记录”标记区、替换 `docs/screenshot-update.png` 并提交推送。
- 手动只需：代码 + `CHANGELOG.md [Unreleased]`（或轻量用 `-Note`）；确有变化才改 README/AGENTS/本文的手工验证。**不再手写 release notes，也不逐版手改验证记录/截图**。`-PrepareOnly` 只生成文件供检查，不提交；不带 `-Yes` 只预览。
- 完整模式的可自动化范围：升级链路 + 分栏通用压力；真实打印/WPS/打印机相关的特性验证仍需按上文手工做并写进本文（脚本不会替你做）。
- 应急手工兜底：按 `tools/release.ps1` 内相同顺序（build/test → 版本+CHANGELOG → 生成 notes → commit/tag/push → CI → mirror-gitee → gh release edit）；原则不变：先 CI 资产，再 Gitee 镜像，再验升级。

从 1.4.0 起每次发布只提供框架依赖单文件；不再附带带运行时版本（1.3.1 为最后一个）。接手说明见根目录 `AGENTS.md`。

## 自检模式

```powershell
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1
```

无界面执行完整链路，退出码 0 表示全部成功。修改打印相关代码后建议先运行自检。

## 设计取舍

- 不使用 `System.Printing`：.NET 5+ 已移除该类库，改为直接调用 winspool，也不引入 WMI
- 不引入第三方 NuGet 包：保持零依赖，构建快、供应链简单
- 不做静默自动安装：自动下载可选（默认开），但替换/重启必须由用户在更新弹窗点「立即更新并重启」；先下载到临时目录、由独立进程完成覆盖
- 不实现打印预览：WPS 自带预览，工具无需重复实现
- 串行为硬性约束：并发提交会打乱打印机作业顺序，属于正确性问题而非性能问题
