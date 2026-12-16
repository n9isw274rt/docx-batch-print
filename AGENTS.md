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

# 发布单文件（约 300 KB，框架依赖）
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false `
  -p:PublishSingleFile=true -o out

# 自检：无界面跑完整打印链路（先装 WPS，拿虚拟打印机试）
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1

# 提交：默认只在本地 commit，不要自动 push
git add -A; git commit -m "fix: ..."

# 只有用户明确要求“推送/发版”时才 push / 打 tag / 发 Release
# 发版流程、资产与命令的唯一来源：CONTRIBUTING.md「版本与发布」
```

## 目录与职责

```
src/                  全部代码（无第三方依赖）
  Program.cs          入口：--selftest、--apply-update、单实例互斥、DPI
  MainForm.cs         主界面 + 更新流程 + 设置/关于对话框调用
  PrintPlan.cs        打印规则与分段计划（日常整份 / 封面内容分打 / 封皮按页分打）
  PrintEngine.cs      STA 打印引擎、分段送印、卡死看门狗
  Spooler.cs          winspool P/Invoke（枚举打印机、读队列、清空队列、后台状态位）
  PrinterStatus.cs    打印机状态探测（PJL INFO STATUS/PAGECOUNT、面板文字映射、端口解析）
  UpdateService.cs    版本检查、下载、SHA256 校验
  UpdateInstaller.cs  就地更新（Prepare/Apply/临时目录清理）
  ReleaseNotesFormatter.cs  更新说明 Markdown → RichTextBox 轻量排版
  SettingsForm.cs / UpdateForm.cs / AboutForm.cs
  AppDiagnostics.cs   关于/诊断信息：系统、.NET、WPS（只读注册表）、目录、复制文本
  AppInfo.cs          名称、版本、仓库地址（改名只改这里）
  AppSettings.cs      配置读写（%LOCALAPPDATA%\DocxPrint\settings.json）
docs/                 DEVELOPMENT（开发）、design/（功能设计记录）、release-notes/（每版说明）、screenshot*.png
.github/              issue 模板、workflows（不接收 PR）
tools/make-icon.ps1   生成 src/app.ico
```

配置与日志：`%LOCALAPPDATA%\DocxPrint\settings.json` 和 `logs\yyyyMMdd.log`，不写注册表。

## 改动前必须知道的约束

1. **WPS COM 只能在 STA 线程**。引擎自己建 STA 线程，UI 线程不碰 COM；进度靠 `IProgress<T>` 回传。
2. **完成判定**：`PrintOut` 返回 ≠ 打完。用 `EnumJobs` 轮询队列排空，超时 `TimeoutSec` 兜底。
3. **串行**是正确性要求，不是性能问题：并发会让打印机作业顺序错乱。
4. **看门狗**只杀本轮新建的 `wps.exe` PID；连的是用户已有实例时只标记不杀。`WaitDrain` 期间要 `Beat()`，否则会被误判卡死。
5. **更新资产是单个可执行程序**。`UpdateService` 按评分选资产：与当前部署方式匹配优先（框架依赖版选精简 exe，带运行时版选 `selfcontained` exe；`IsRunningSelfContained` 按当前 exe >16MB 粗判），类型不匹配仅作兜底；预发布 tag 不作为升级目标；`UpdateInstaller.Prepare` 只接受单个 exe，zip 也只提取其中唯一的 exe，包内其他文件一律不铺进安装目录；下载后过 `SHA256SUMS.txt`（失败降级为 PE 头校验）。**不要**把资产选择改成“永远优先精简版”（历史带运行时版需要匹配）；但 1.4.0 起不再发布带运行时资产，当前 Release 只有精简版，旧带运行时版会作为兜底选到精简版。
6. **更新只替换主程序 exe，绝不整目录复制/备份**。更新器是当前 exe 的最小临时副本（单文件发布只复制 exe；开发构建才带 `DocxPrint.dll` / deps / runtimeconfig）；临时目录只有 `updater`、`new`、`backup` 三样。备份只存旧 exe（`backup\<当前 exe 名>`）；新 exe 先复制到目标目录旁的 `.tmp` 并核对哈希，再同卷改名覆盖；启动失败用备份还原。**替换/还原前必须清目标 exe 的只读属性**（`ClearReadOnly`）——微信接收的 exe 常带只读，只读目标是 `Access to the path is denied.` 的根因；不要移除。**不要**把 `CopyDirectory(AppContext.BaseDirectory, …)` 或整目录备份加回来——1.2.2 及更早的自动更新会因此把所在目录的全部文件（下载、桌面、甚至盘根目录）复制进 `%TEMP%`。
7. **更新器必须从临时副本启动**，用 `ProcessStartInfo.ArgumentList` 传参（手工拼引号会被目录末尾反斜杠转义）。`--apply-update` 参数为：`<newExe> <targetDir> <parentPid> <tempRoot> <exeName>`；`newExe` 必须在 `tempRoot` 内、`exeName` 必须是纯文件名。
8. **从临时目录运行（如压缩包里直接双击）时禁用自动更新**，`IsRunningFromTemp` 判定。
9. `JOB_CONTROL_DELETE = 5`；`PRINTER_CONTROL_PURGE` 需要 `PRINTER_ALL_ACCESS` 权限句柄，失败才回退逐条删除。
10. **不要假设 exe 文件名叫 `DocxPrint.exe`**。用户直接运行下载的 `DocxPrint-vX.Y.Z-win-x64.exe` 很常见，更新器必须用当前进程的实际文件名（`Environment.ProcessPath`），安装后仍以同名文件重启。
11. 启动时在后台清理 `%TEMP%\DocxPrint-update-*`：带 `app/` 的旧版整目录副本立即清掉；新版临时目录保留一天。清理必须跳过当前程序所在目录，且不能在 `--apply-update` 模式里执行（会删掉更新器自己）。

## 打印机状态显示约定（2026-12-15，用户确认只做显示）

- **范围**：只做状态显示，不做开始前等待/拦截、不做批中暂停、不做互斥锁/独占、不合单作业、不改共享队列；不要宣称“能防止别人打印”。其他电脑直连打印机的作业本机看不到；`设备：正在打印` 不区分来源。
- **位置**：`设备：xxx` 在顶部设备行、「刷新」左边，固定宽度 `Sc(90)`、右对齐、`AutoEllipsis` + ToolTip 全文；点击可重新探测。打印机下拉吃掉设备行剩余宽度，状态文字变化不能推动「刷新」；**880 最小宽度下必须完整显示 `设备：就绪` 且不挤掉控件**（2026-12-15 紧凑布局后重新验证）。
- **状态来源**：`PrinterEntry.SpoolerStatusText` 完整映射 `PRINTER_INFO_2.Status`（离线/卡纸/缺纸/门开/纸路异常/错误/暂停/输出箱满/需人工/缺粉/打印中/处理中/就绪）；`PrinterStatus.cs` 的 PJL 只读探测（`@PJL INFO STATUS` + `PAGECOUNT`，TCP 9100，连接 1.2s / 读 0.7s 超时）。只探测**当前选中**的 TCP/IP 打印机；虚拟/离线不探测；失败回退“未知”，不能谎报“就绪”。
- **解析与映射**：`PjlStatusParser` 纯逻辑可单测；面板文字按中英文关键词映射为 `卡纸/缺纸/门开/纸路异常/缺粉/错误/正在打印/预热/处理中/离线/就绪`，不认识但较短的原文保留，过长显示“未知”；tooltip 保留面板原文、ONLINE、累计页数、探测时间。
- **刷新策略**：启动/选中/「刷新」（F5）/点击标签触发（显示“检测中…”）；定时器 10 秒**静默**刷新（`showProgress:false`，不闪“检测中…”）；本机 `_running` 期间取消探测、显示 `设备：打印中`，不往 9100 发查询；打印结束 finally 里静默重新探测。`_statusSeq` + `_statusCts` 防旧结果覆盖新选择；不要去查全部打印机。
- **偶发修复**：打印 finally 里原来会 `_updateTimer.Stop()/Dispose()`，导致自动更新复查永久停掉；已移除（更新定时器只在 `Dispose` 释放，Tick 本身用 `_running` 守卫）。
- **额外信息**：不支持 SNMP/WMI（本机 HP SNMP 161 无响应；WMI 只到粗粒度）。PJL 查询走 9100 打印通道，本机实测只读 INFO 不增加页数，但别人打印时轮询的影响未逐一验证；间隔 10 秒、只在空闲时查询。`正在打印` 状态未在真实他人打印时实测（映射有单测）。
- **验收记录**：HP 在线/离线 Xerox/priPrinter、880/1000 截图与 `PrinterStatusTests` 覆盖见 `docs/DEVELOPMENT.md`「打印机状态显示」。

## 关于/诊断/命名约定（2026-12-15）

- 对外产品名统一用 `AppInfo.DisplayName`（**文印助手**）；窗口标题、单实例提示、关于页都用它。`docx 批量打印工具` 只作副标题/描述，不要再把旧名 `docx 批量打印` 当产品名（`Program` 单实例提示已改）。
- `AboutForm` 展示：图标、名称、版本、运行环境（系统 / .NET / WPS）、程序目录、数据目录与「打开」链接；链接行（发布页 / 问题反馈 / 开源许可 MIT / 打开日志目录）；「复制诊断信息」「检查更新…」「关闭」。
  - 「检查更新…」只设置 `CheckUpdateRequested` 并关闭 About；由 `MainForm` 调 `OpenUpdateDialog()` 走统一更新流程，**不要**在 About 里复制一套检查/下载/安装逻辑。
  - 「复制诊断信息」/打开目录/打开链接失败时在 About 的状态行提示，不弹 MessageBox。
- `AppDiagnostics` 只读注册表和运行时，**不创建 WPS COM 实例、不枚举打印机**（避免拖慢/触发弹窗）；WPS 可用性看 `KWPS.Application` 注册，版本读 `HKCU/HKLM\Software\Kingsoft\Office\6.0\Common` 的 `Version`。诊断文本包含版本/构建/系统/运行时/WPS/程序/数据/日志目录，不包含文档内容、文件名或打印机列表。
- **验收记录**：真实窗口、复制诊断剪贴板、检查更新关闭 About 后回主窗口等实测见 `docs/DEVELOPMENT.md`「关于与诊断」。
- **主界面底部与右栏**：底部只留进度/当前文件（左）和更新状态（右，固定宽度 `Sc(220)`、右对齐、`AutoEllipsis` + ToolTip 全文，`_updateTip` 在 Dispose 释放）；更新状态不再与操作按钮同排，因此不需要防推动「关于」。「关于 / 设置 / 日志目录 / 清空打印队列」全部在右侧操作栏底部，原「更多」菜单已取消；「清空打印队列」打印中禁用，「日志目录」始终可用。`_lblUpdateStatus` 的右键跳过菜单保留。

## 设置约定（2026-12-15 重做）

- `SettingsForm` 分组：**打印与队列**（队列等待超时、WPS 卡死判定）、**日志与配置**（日志保留天数、配置/日志目录提示）、**更新**（启动后检查更新、自动下载）。文案要解释“默认值/生效时机”，别只写字段名。
- **自动下载依赖自动检查**：关闭「启动后检查更新」时「发现新版本后自动下载」置灰；但 `AutoInstallUpdate` 属性保留用户的勾选值（重新开启自动检查后恢复），不要把它强制写成 false。`MainForm.OpenSettings` 记录日志时用 `AutoCheckUpdate && AutoInstallUpdate` 表示实际生效值。
- 「恢复默认」只重置本页字段并显示状态“已恢复默认值；点「确定」保存后生效”，**不自动保存、不弹确认框**；`取消`/`Esc` 丢弃。默认值来自 `new AppSettings()`：180 秒 / 120 秒 / 30 天 / 自动检查开 / 自动下载开。
- 数字框保持滚轮一格一步；`AccessibleName` 要设置（队列等待超时、WPS 卡死判定、日志保留天数）；不要加开始前确认、清空队列确认等与既有约束冲突的东西。
- 目录提示直接展示 `AppSettings.DataDir`；左下「打开配置与日志目录」+「恢复默认」，右下「确定」「取消」——**确定在左、取消在右**（经典 Win32 顺序，`FlowDirection.LeftToRight`；不要改回 RightToLeft 的「取消」「确定」）；`AcceptButton`/`CancelButton` 保留。
- **验收记录**：初始值、自动下载联动、恢复默认、取消不保存、Dialog 尺寸/文案（576x599）见 `docs/DEVELOPMENT.md`「设置」；设置改动无对应单测，靠 UI 实测。

## 更新交互约定（2026-12-15 改版）

- **用户明确：去掉 24 小时节流**。不要再加回 `LastUpdateCheckUtc`/节流逻辑；启动后后台检查一次，运行期间每 30 分钟复查，手动检查随时可用（手动检查失败才显示“检查更新失败，点此重试”；自动检查失败安静，不打扰）。
- **安装永远要用户确认**：所有更新入口统一经过 `UpdateForm`；`MainForm` 不得再出现“点一下就替换重启”的直通路径（原 `ApplyDownloadedUpdate` 已删除）。自动下载（`AutoInstallUpdate`，默认开）只负责准备安装包，绝不自动安装；安装仍由用户点「立即更新并重启」。
- 底部入口是状态 + 弹窗入口：`检查更新` / `已是最新版本 X` / `发现新版本 vX，点此查看` / `正在下载 vX… N%` / `新版本 vX 已就绪，点此查看` / `vX 下载失败，点此重试` / `vX 校验失败，点此重试`。自动下载进度要显示百分比；已就绪时点击必须打开弹窗，不能直接安装。
- **跳过语义**：`跳过此版本` 只抑制自动提醒；用户主动点「检查更新」（状态入口/右键）时忽略 `SkippedVersion`，仍可看到该版本（手动看到后清除跳过记录，避免“稍后”后自动检查又把它当跳过）。跳过/稍后/安装结果要同步清理 `_pendingZip`、`_pendingUpdate`、底部状态和临时目录；下载途中跳过时要保证下载完成不会把状态改回“已就绪”。
- `UpdateService.CheckAsync(CancellationToken)` 不做跳过过滤，`SkippedVersion` 由 `MainForm` 判断；不要改回“手动检查也永远看不到已跳过版本”。
- **窗口分栏验证**：`SplitLayoutMathTests`；开发构建启动 1000×700 布局，UIA 找 `日志分隔条` 拖动向上 50px，关闭后 `LogHeight` 150→200；最小化/还原、最大化/还原、880×520/1000×700/1200×900/700×400/200×100、关闭保存后 `LogHeight` 合法、无错误框（本机 Win10 100%）。1.4.4.3 发布包也做了同样压力测试 + 拖动分隔条 150→180 持久化，无错误。**未验证：对方 Win11 实测（需对方升级 1.4.4.3 后确认）。**

- **版本号显示与比较**：`AppInfo.VersionText` 走 `AppInfo.FormatVersion`：第四位（Revision）> 0 时显示四位（如 `1.4.4.1`），否则显示三位（`1.4.4`）；**不要改回 `Version.ToString(3)`**，否则四位修复版在标题栏/关于/更新弹窗里会丢掉第四位。`UpdateService.ParseVersion` 已支持四位 tag（`v1.4.4.1`），比较时 `1.4.4` 视作 `1.4.4.0`；四位版本仅用于微小 bug 修复，规则见 CONTRIBUTING。用 `-p:Version=1.4.4.1` 构建已验证 0 警告、`FileVersion 1.4.4.1`；CI 的 `-p:Version=$version` 同样适用。
- **更新弹窗（`UpdateForm`）**：抬头显示新版本、当前版本→新版本、更新包大小；更新说明用 `ReleaseNotesFormatter` 排版（标题/列表/引用/代码块/粗体/行内代码/链接，不引第三方 Markdown 库）；按钮 `立即更新并重启` / `稍后` / `跳过此版本` + `打开发布页`。
  - 已自动下载（传入 `preDownloadedPath` 且文件存在）：状态“已下载并校验”，点击直接准备并重启，不再下载；
  - 未下载：点击后显示下载/校验进度再准备重启；关闭窗口/取消会清理临时目录；
  - 失败：弹窗保留，显示中文原因 + 「重试」+「打开发布页」手动下载，不退出程序；
  - **打印中**：允许打开弹窗查看说明，但安装按钮禁用并提示本批结束后再更新；
  - 失败/关闭后以 `_pendingZip` 文件是否还存在为准同步底部状态；跳过/清理要删临时目录。
- 更新检查/下载的并发保护：`_updateChecking`、`_updateDownloading`、`_updateDialogOpen` 不要拆掉；自动检查在更新弹窗打开、已下载就绪、打印中不重复触发（定时器原就不在打印中检查）；自动下载期间用户不能直接再开弹窗/再下载。
- **Gitee 下载源（1.4.4 起备用；1.4.4.1 起默认）**：`UpdateService.GiteeMirrorUrl(tag, fileName)` → `https://gitee.com/kjhg345tr/docx-batch-print/releases/download/{tag}/{fileName}`。`DownloadUpdateAsync` **默认先试 Gitee**（小包 40 秒/大包 2 分钟），失败、超时或内容不完整且用户未取消时才回退 GitHub；**校验清单必须跟下载源走**（`UsedGitee=true` 用 Gitee 的 `SHA256SUMS.txt`，否则用 GitHub 的 `info.SumsUrl`；不要混用）。自动下载回退 GitHub 时日志写“Gitee 镜像下载失败，已改用 GitHub 下载”。不要改成用 Gitee 检查版本：`CheckAsync` 仍只走 GitHub API。发布时用 `tools/mirror-gitee.ps1 -Tag vX.Y.Z[.N] -TokenFile ...` 把 GitHub 资产与 `SHA256SUMS.txt` 原样镜像到公开仓库 `kjhg345tr/docx-batch-print` 的 Release（Gitee 是默认下载源，必须先镜像再验升级）；Gitee token 不提交、不打印。1.4.4 仍是先 GitHub 后 Gitee；1.4.3 及更早不含备用源，GitHub 下载不通时需手动从 Gitee 镜像下载新版。
- **验收记录**：真实升级链路、弹窗状态、`ReleaseNotesFormatterTests` 与跳过/稍后鼠标点击未自动化等，见 `docs/DEVELOPMENT.md`「更新交互」；设计文档 `docs/design/update-ux.md`。Gitee 备用源的真实回退与升级验证见同节。

## 封面/内容分打与封皮按页分打约定

- 这是**队列级打印模式**，不是每行方案：顶部「打印设置」组里「打印方式」三选一单选——`日常打印`（默认）/ `封面/内容分打`（旧，1 页封皮，皮内穿插）/ `封皮按页分打`（新，多页封皮）；右侧同一行显示当前模式参数，下面一行固定提示；列表不加列、不加右键菜单、不加对话框，不做快捷预设按钮；日常模式用「份数」。
- 两种封面模式各有参数行、各自记住参数（旧模式封皮/内容默认 4/3；新模式封皮页数/封皮每页/内容默认 3/4/1）；模式共享队列，切换不清空、不改顺序/状态；打印中禁用模式/参数。
- **模式记忆（2026-12-15 用户要求）**：`AppSettings.PrintMode`（0 日常 / 1 封面内容 / 2 封皮按页，默认 0）；启动时恢复为对应单选按钮的 `Checked`（在 `CheckedChanged` 绑定前设置，避免启动写日志/保存）；切换时 `OnModeRadioChanged` 忽略未选中的 radio，再 `ApplyModeUi(log:true)` 并立即 `_cfg.PrintMode = SelectedModeIndex; _cfg.Save()`（被杀/异常退出也不丢）；`SaveSettings` 同时保存 PrintMode；启动日志记录 `打印模式：xxx。`。首次运行或无字段的旧配置回落到日常；不要改回“启动永远日常”。模式参数（份数/K/P/N）仍在关闭时保存；`PrintMode` 与参数是分开的字段。测试与实测见 `docs/DEVELOPMENT.md`「封面/内容分打」。
- **旧模式**规则保持不变：第 1 页封皮、`P >= N >= 1`、单面；`P > N` 先加印第 1 页 `P-N` 份、再整份 `N` 份；`P == N` 等价整份；1 页文档失败；不做开始前整批预检；不支持同批混用模式/不同参数。
- **新模式**规则：前 K 页封皮，**每页各打 P 份并按页分组**（`1×P、2×P、…、K×P`），然后第 K+1～L 页内容整份打 N 份；不要求 `P >= N`，但必须 `1 <= K < L`；`K > L` / `K == L` 该行失败；单面。5 页文档 `K=3,P=4,N=1` → `1111 2222 3333 45`（14 页）。
- **WPS 实测坑 1**：`PrintOut` 第 9 个参数 `Pages` 不生效；指定页码范围用 `Range=3`（wdPrintFromTo）+ `From`/`To`，整份用 `Range=0`。
- **WPS 实测坑 2**：`PrintOut` 第 12 个参数 `Collate`（默认 true）决定多份顺序。`Range=1..K, Copies=P` 默认输出按套 `123 123...`；传 `Collate=false` 才输出按页分组 `1111 2222 3333`。新模式的封皮分段必须 `Collate=false`，内容分段 `Collate=true`；旧模式全为 true。不要丢掉第 12 个参数。
- 领域模型在 `src/PrintPlan.cs`：`PrintRule(Mode,CoverPages,CoverCopies,ContentCopies)` / `PrintPlanBuilder` / `PrintPlan` / `PrintSegment(Pages,Copies,Collate)`；引擎只认 `PrintPlan`，不知道“四皮三内/4皮1内”；不引入通用规则引擎。新模式固定两段（封皮范围 + 内容范围），部分失败提示为“封皮已送出，内容未送出”。
- 所有分段**连续提交、最后只等一次队列**；段间不等、不检查取消；部分送出标 `Failed`、写明已送出段数、**不自动重打整行**；停止在文件边界生效。
- 完成日志/tooltip 实际页数：旧 `封皮 P + 内容 N×(L-1)`；新 `封皮 P×K + 内容 N×(L-K)`；「页数」列仍是文档逻辑页数。
- 历史设计记录（UI 描述为当时设计，规则仍有效；当前 UI 以本文件和 README 为准）：旧模式 `docs/design/cover-content-print.md`；新模式 `docs/design/page-grouped-cover.md`（含 Phase 0 结论与真机待验项）。
- 当前状态：新模式已在本机用 WPS→PDF、离线 Xerox 队列、priPrinter UI 验证；**真机 `Collate=false` 物理顺序尚未验证**（Xerox 离线）。

## 共享打印机与队列约定（用户已确认，不要擅自“改进”）

- 每个文件通过 WPS `PrintOut` 生成一个 Windows 打印作业；`WaitDrain` 等的是**本机整台打印机队列清空**，不是追踪我们自己的 job；`完成` = `PrintOut` 返回 + 本机队列空（或超时警告），**不等于物理出纸完成**。
- 本机两台网络打印机是标准 TCP/IP 直连、非共享：本机队列只看得到本机提交的作业；其他电脑直接发给同一台打印机的作业**不可见、不可等待、不可控制**。不要宣称能独占打印机或保证整批连续输出。
- **不做**（用户明确确认）：开始前检查本机队列并提示/确认；job 级追踪/检测作业被删；批量连续提交模式；独占/暂停打印机；把整份图案合并成单 job；改“完成”/“清空打印队列”文案或加确认；加“四皮三内/六皮三内”快捷预设按钮。
- “停止”只停后续提交，不取消已排队作业；“清空打印队列”只清本机队列，管理员权限下可能清掉本机他人的作业。这些行为与文案保持不变。
- 封面/内容分打的两段**连续提交、最后只等一次队列**（不段间等待）；外部作业仍可能插入，README 已说明严格连续需专用打印机/错峰。
- 共享打印机的限制必须保留在 README「共享打印机与打印队列」一节；不要删掉以显得“功能更强”。

## 仓库约定

- **流程唯一来源：[CONTRIBUTING.md](CONTRIBUTING.md)**：直接提交 `main`、不接收 PR、默认只本地 commit 不 push、发版需明确确认、commit 格式、版本与发版三件套、资产只发框架依赖单文件、CHANGELOG/文档规则等都在那里。需要改流程改 CONTRIBUTING，不要在这里另抄一份。
- **底线（任何 agent 必须遵守）**：默认只在本地 commit；不 `git push`、不打 tag、不创建 Release，除非用户明确要求；发版前按 CONTRIBUTING 的步骤与资产限制执行。
- **分工**：README 面向使用者；CONTRIBUTING 管流程；本文件管交接约束、已验证/未验证结论与已知缺口；实现细节与验证记录在 `docs/DEVELOPMENT.md`，不要三处重复同一段。
- **不再发布带运行时版本**（用户明确；1.4.0 起只发框架依赖单文件；1.3.1 是最后一个带运行时版本，历史资产保留在旧 Release）；`UpdateService` 的兼容选择代码保留，但不要在 workflow/人工发布加回 selfcontained。细节见 CONTRIBUTING。

## 改 UI 时注意

布局/按钮/文案的改动**要实际打开对应窗口截图确认**，不要只看代码——曾出现过设置对话框说明文字撑宽窗口、底部按钮被裁切而静态审计没发现的情况。三个对话框（设置、关于、发现新版本）都要看。

主界面的几条约定（改之前先看，别改回去）：

- 设备行、「打印设置」组内控件和底排控件都放在 `TableLayoutPanel` 里，靠 `Anchor`（只锚左右、不锚上下）自动垂直居中；不要用 `Margin.Top` 硬凑，换字体/DPI 后中线会歪。份数/封皮参数在「打印设置」组内。
- **主界面布局（2026-12-15 右侧操作栏版）**：顶部设备行（仅打印机 + 设备状态 + 刷新）→ 固定高度「打印设置」组（第 1 行：打印方式单选 + 参数；第 2 行：提示；行高固定，切换模式顶部高度不变）→ 主体两列：左侧文件列表 / 日志（`SplitContainer`），右侧操作栏（列宽 `Sc(128)`，按钮宽 120）→ 底部（进度/当前文件 + 更新状态）。右栏从上到下：`开始打印`（加粗，120×48，Margin top `Sc(2)` 使顶边与文件列表顶边对齐）→ `停止`（120×48，与开始同尺寸）→ `添加文件…` / `清空列表`（Win32 标准高约 27）→ 弹性空白 → 分隔线 → `关于` / `设置` / `日志目录` / `清空打印队列`（标准高约 27）；**原「更多」菜单已取消**。添加文件仍支持整窗拖放 / `Ctrl+O` / 双击空列表 / 右键；清空列表也保留右键（`_list` 与 `_lblEmpty` 共用 `ContextMenuStrip`）。`_btnAdd` / `_btnClear` / `_btnPurge` 打印中禁用，`_btnClear` 空列表禁用。`MinimumSize` 880×520（右栏按钮所需高度）；1000×700、880×565、880×520 实测。**参数数字框与标签/单位同一中线**：行标签 `Margin top 4`、数字框 `Margin top 3`（UIA 实测数字框中心 = 标签中心）；不要再把数字框调回 0/2 或给标签加 5。不要把按钮放回顶部/底部，也不要再合并成「更多」。
- **列表/日志分栏不要再用 WinForms `SplitContainer`（2026-12-16 二次修复，1.4.4.3 已发布）**：1.4.4.2 给原生 `SplitContainer` 包了 `SafeSplitContainer` 子类仍被对方 Win11 确认复现 `SplitterDistance 必须在 Panel1MinSize 和 Width - Panel2MinSize 之间`（本机 Win10 100% 缩放/日志无堆栈，未复现）。现改为纯自绘布局：`_splitGrid`（`TableLayoutPanel` 3 行：列表 `Percent 100`、分隔条 `Absolute Sc(6)`、日志 `Absolute` 高度）+ `_splitBar`（`Panel` 分隔条，`Cursor.SizeNS`，鼠标拖动改日志高度）+ `_logHeight`。高度统一由 `SplitLayoutMath.TryClampLogHeight` 夹取：可用高度 `< minLog + minList`（当前 `Sc(86)+Sc(60)`）时返回 false、保持原布局；`wanted<=0` 默认一半。入口：`ApplySavedLogHeight`（Shown 后恢复 `_cfg.LogHeight`）、`NormalizeLogHeight`（`_splitGrid.SizeChanged`）、`ApplyLogHeight`（拖动时 `_logHeight = startLog - ΔCursorY`，`Cursor.Position.Y` 屏幕坐标 + `Capture`）。`SaveSettings` 只写夹取后的 `_logHeight`（空间不足保留上一次合法值），不会再写负数。`SplitLayoutMathTests` 覆盖夹取边界与负值遍历。**不要再引入 `SplitContainer` 或任何 `SplitterDistance` 属性**；`SafeSplitContainer` 文件/测试已删除。旧数据目录备份在 `%LOCALAPPDATA%\DocxPrint.bak-*`，不改防护逻辑。
- **整窗拖放**：`EnableWholeWindowDrop(this)` 递归给 Form 及所有子控件挂 `OnDragEnter/DragLeave/DragDrop`；原生 `DragAcceptFiles` + `WM_DROPFILES` 作为内嵌子窗口的兜底。行拖拽排序只在 `sender == _list` 时允许/处理；文件拖放任意控件都调用 `AddPaths`（`_map` 去重）。空状态提示为“拖到窗口任意位置”。不要只给列表/空状态挂拖放。
- **验收记录**：模式切换/记忆、14 页按页分打、1000/880×565/880×520 布局、右栏按钮（添加/清空/关于/设置/日志目录/清空打印队列）、整窗拖放、参数中线、右键清空见 `docs/DEVELOPMENT.md`（打印中底部显示 `i/N · 正在打印：短文件名`）。
- 列表表头常驻：空列表提示 `_lblEmpty` 只铺在表头下方，位置由 `PositionEmptyHint()` 按 `GetListHeaderHeight()` 实测高度计算；不要改回 `Dock = Fill`，否则表头会被盖住。
- 运行日志区与文件列表同一套观感：1px 单线边框 + 白底 + 同高标题行（高度在 `Load` 时同步原生表头），左留白与列表文字对齐；不要改回 `GroupBox`。


## 已知未做的事（接手可从这里挑）

- 封面/内容分打：真实打印机单面物理顺序与并发作业插入表现尚未实测（当前 Xerox 离线；priPrinter/PDF 已验证分段与页数）；`Copies` 逐份真机行为待验
- 带运行时版：1.3.1 是最后一个，1.4.0 起不再发布（用户已明确）；仅在本机（Win10/11）验证过 `--selftest`，Win7 真机运行与真实微信目录 E2E 未验证。1.3.1 带运行时版升级到 1.4.0 会选到框架依赖版，需要 .NET 8 运行时；已在 release notes/README 提示
- 封皮按页分打（新模式）：WPS→PDF、离线 Xerox 队列、priPrinter UI 已验证；**真机 `Collate=false` 的物理输出顺序未验证**（Xerox 离线）。若真机忽略 Collate，会退化为按套输出，需要改逐页作业方案
- 更新交互：跳过/稍后的鼠标点击未单独自动化（逻辑走查）；1.4.0 及更早升级到 1.4.1+ 仍走旧更新器，无法用旧版验证新弹窗。Gitee 备用源的真实回退（自动后台 + 手动弹窗）与 1.4.3→1.4.4 升级已用 1.4.4 代码临时标记为 1.4.3 的构建验证；1.4.4.1 已验证默认走 Gitee（约 2 秒就绪）及实际 v1.4.4→v1.4.4.1 升级；1.4.4.2 已验证实际 v1.4.4.1→v1.4.4.2（默认 Gitee，无回退日志，安装后哈希与 CI 一致）；1.4.4.3 已验证实际 v1.4.4.2→v1.4.4.3（默认 Gitee，约 5.1 秒就绪，安装后 340,087 bytes、SHA256 `90522A66…` 与 CI 一致，且对发布包重做分栏压力测试），见 `docs/DEVELOPMENT.md`「Gitee 备用下载验证」。未验证：1.4.4.1 默认 Gitee 失败后回退 GitHub 的成功路径；真正 1.4.3 旧客户端无备用源，GitHub 下载不通时需手动从 Gitee 下载新版；对方 Win11 对 1.4.4.3 的复测
- 1.3.0 带运行时版自动更新会选到框架依赖版（旧版选择逻辑），1.3.0 只读文件也无法自动更新；已在 README/release notes 引导手动升级
- 只重打失败项 / 单行重打（注意：封面模式“部分送出”的行不能整行重打，会重复已送出的封面）
- 按修改时间等其他列排序（目前只支持点「文件名」列排序）
- 页数预统计、总行独立份数
- 代码签名（当前未签名，SmartScreen 会拦）
- 少数低优先级问题：`Visible=false` 可能隐藏用户自己的 WPS 窗口；未处理异常弹框后继续运行；多屏恢复未 clamp 到工作区


