# 文印助手 — 开发交接说明

写给接手的下一个人/下一个会话。这里**只放硬约束、踩过的坑、已验证/未验证边界**：

- 流程（提交/发版/文档规则）→ [CONTRIBUTING.md](CONTRIBUTING.md)（唯一来源，本文件不重复）
- 实现与验收记录 → [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md)
- 用户用法/限制 → [README.md](README.md)

## 项目与常用命令

Windows WinForms / .NET 8 小工具：日常打印把 `.docx` / `.doc`（WPS 文字 `KWPS.Application` 直接打印）、`.xlsx` / `.xls`（WPS 表格 `KET.Application` 直接 `Worksheet.PrintOut`）、`.pdf`（默认 PDF-XChange Editor 命令行）串行送进指定打印机；封面/内容分打、封皮按页分打仍只支持 `.docx` / `.doc`。不依赖 Microsoft Word。仓库：https://github.com/n9isw274rt/docx-batch-print

```powershell
dotnet build src\DocxPrint.csproj -c Release -warnaserror     # 必须零警告
dotnet test tests\DocxPrint.Tests\DocxPrint.Tests.csproj -c Release
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1           # 无界面打印链路自检
```

当前版本：`src\DocxPrint.csproj` 的 `<Version>` / 最新 tag。配置与日志：`%LOCALAPPDATA%\DocxPrint\{settings.json,logs\}`，不写注册表。

**允许多开（用户明确要求）**：不要重新引入进程级 `Mutex`、单实例检查或“已经在运行”提示；`Program.Main` 直接创建主窗口。`--selftest` / `--apply-update` 分支保持先于界面启动执行。

**发版（用户明确确认后）**：统一 `tools\release.ps1`，两套流程见 CONTRIBUTING：

```powershell
pwsh tools\release.ps1 -Mode light -Bump revision -Note "修复……" -TokenFile <凭据> -Yes   # 轻量：微小修复
pwsh tools\release.ps1 -Mode full  -Bump minor -TokenFile <凭据> -Yes                     # 完整：功能/界面/需实升验证
```

`-Yes` 之前只预览；`-PrepareOnly` 只生成本地文件。脚本负责版本/CHANGELOG 收口/release notes/commit/tag/push/CI/Gitee 镜像/GitHub Release；完整模式还会跑 `tools\verify-upgrade.ps1` 并自动追加验证记录/截图。**不要手写 release notes，不要每版改 AGENTS/DEVELOPMENT/截图**；手工只需 `CHANGELOG.md [Unreleased]`（可用 `-Note`）和在确有变化时更新 README/AGENTS/DEVELOPMENT。

## 打印与队列（不要擅自“改进”）

- **WPS COM 只在 STA 线程**；`PrintEngine` 自建 STA，UI 线程不碰 COM；进度用 `IProgress<T>`。看门狗只杀本轮新建的 `wps.exe`（Word）或 `et.exe`（表格直接打印）；连用户已有实例时只标记不杀；`WaitDrain` / `SleepInterval` 期间要 `Beat()`。混合批次只有遇到 Word 才创建 WPS 文字；进入表格/PDF 任务前暂停 Word 主看门狗，结束后恢复。
- **完成判定**：`PrintOut` 返回 ≠ 打完；用 `EnumJobs` 等本机**整台打印机队列**清空（超时 `TimeoutSec` 兜底）。`完成` = 已交给本机队列，不等于物理出纸；其他电脑直连打印机的作业本机不可见、不可等、不可控。不要宣称能独占/保证整批连续。
- **串行是正确性要求**：并发会打乱顺序。**停止**只停止后续提交，不取消已排队作业；日常设了间隔时在间隔处中断尚未送出的份数/文件（当前已送出的作业仍打印，部分送出行标 Failed 并说明已送出多少份），封面模式仍在文件边界生效；**清空打印队列**只清本机队列（管理员权限可能清掉他人作业）；这两处行为/文案不加确认、不改。不要加开始前队列确认、job 级追踪、独占/暂停、合并 job。
- 三种打印方式（`PrintPlan.cs`）：`日常打印`（份数 + 可选的间隔秒数与页范围）、`封面/内容分打`（旧：第 1 页封皮、`P>=N`、先补 `P-N` 张再整份 N 份；1 页失败；参数行「来源」`CoverInputSource`/`AppSettings.CoverSource` 默认 `同一文档`，可选 `两个文件`）、`封皮按页分打`（新：前 K 页封皮，每页 P 份按页分组 `1×P…K×P`，再 K+1..L 内容整份 N 份；不要求 `P>=N`，必须 `1<=K<L`）。**两个文件**：一批恰好 1 个封皮文件 + 1 个内容文件（均 Word）；`CoverFilePairer` 文件名带「封皮」「报验」「报审」「封面」/`cover` 认封皮，带「内容」「正文」「内文」/`content`/`body` 反推，否则第 1 个封皮；行前 `封皮｜`/`内容｜` 徽标，参数行「互换」只改当前批（`_dualSwap`）；`CoverPairPlanBuilder.Build(P,N)` 保留为默认规则：要求 P>=N、先补 P−N 份封皮再 N 次 `封皮×1,内容×1`，合并相邻同角色份数（6皮3内 → `封皮×4,内容×1,封皮×1,内容×1,封皮×1,内容×1`），两文件各自整份 `Collate=true`、可多页；`PrintEngine.RunAsync(..., CoverPairJob?)` 专用分支打开两个文档、按步骤送印；**每步送印后默认先 WaitDrain 等本机队列清空，再用 `SleepMilliseconds(opt.CoverPairStepIntervalMs)` 等步间隔（默认 1000ms）才送下一步**，最后再等一次队列；`CoverPairWaitDrainEachStep=false` 仅供调试。**顺序模板（2026-12-24，禁止再为单个顺序写死分支）**：`AppSettings.CoverSequenceTemplates`（默认预置 `{Id="builtin-6c3n-321", Name="6皮3内（3-2-1）", Pattern="皮皮皮内皮皮内皮内"}`）和 `CoverSequenceTemplateId`（空=默认规则，否则选中 Id）持久化；`CoverSequenceParser.Parse(pattern,out error)` 把任意顺序编译成 `CoverPairPlan`（`ExtraCoverCopies=0`）：`皮`/`封`/`C` = 1 份封皮，`内`/`N` = 1 份内容，注意每个角色字符各算 1 份（不要宣称“封皮”是单份别名，会与逐字解析混淆）；支持 `皮3`/`皮×3`、`(…)×3` 分组重复、全角括号/数字/`＊`、空格与逗号/顿号/分号忽略；份数由模板统计（各 1–999；自定义模板不要求 P≥N），展开总单位 ≤1998，非法字符/空模板/括号错误/次数 0 或 >999/展开过长均返回中文错误且开始打印前拒绝、不送半截作业；相邻同角色合并为一步。`DescribeSteps` 输出如 `皮×3 → 内×1 → 皮×2 → 内×1 → 皮×1 → 内×1`。选中模板时主界面隐藏 P/N 输入框（默认规则仍显示并沿用 P/N 与 P≥N）；`StartPrintingAsync` 重新 Parse 模板：来源「两个文件」生成 `CoverPairJob`（皮/内=整份文件×Copies）；来源「同一文档」生成 `CoverPairPlan? coverPageSequencePlan` 传给 `PrintEngine.RunAsync(..., coverPair, coverPageSequence)` / `RunCore`，`rule=null`、`_runCoverPageSequence` 记录计划，**皮=第1页（Range=3 1..1）、内=第2页到末页（Range=3 2..pages）逐段 PrintOut**，相邻同角色合并仍由模板 Steps 决定；文档 <2 页直接 Failed；每步默认 WaitDrain + `SleepMilliseconds(CoverPairStepIntervalMs)`，中间/最终等待遇取消同样 Failed 不自动清空（`seqDrained` 检查 ct）；同文档顺序模板可批多个文件（每文件独立完成/失败）。`_runCoverPageSequence` 记录计划；模板自身完成日志 `CoverTemplatePlanNote` = `封皮 {P}×1 + 内容 {N}×{L−1} = {P+N×(L−1)} 页`；`OnJobUpdate` 的 planNote 优先 `DualCoverPlanNote` → `CoverTemplatePlanNote` → `CoverPlanNote`。`CoverSequenceManagerForm` 管理预设（新建/删除/名称唯一/实时预览，确定时统一校验）；`SettingsForm` 仅存模板工作副本，主界面 `OpenSettings` 成功后 `CoverSequenceTemplates=dlg.CoverSequenceTemplates` + `NormalizeCoverSequenceState()` 回退失效选中。`_lnkCoverSequence` 在 `封面/内容分打` 任一来源显示，P/N 六控件仅模板选中时隐藏；同文档无模板时 P/N 仍显示并走旧规则。完成日志 `DualCoverPlanNote`：`封皮 6 份 × 1 页 = 6 页`/`内容 3 份 × 4 页 = 12 页`。都是队列级模式，不是每行方案；切换不清列表/顺序/状态；参数各自记忆、`PrintMode`/`CoverSource` 切换即存。间隔与页范围只属于日常，不显示在封面参数里，也不对封面模式生效。
- **日常间隔/页范围**：`AppSettings.DailyIntervalSec`（默认 0，0–600，界面 `_numInterval`）与 `DailyPages`（默认空，界面 `_txtPages`）；`PrintOptions.IntervalSec` 由 `MainForm` 仅在日常传入，`Pages` 仅日常传入。`PrintPlanBuilder.ParsePageRanges` 支持 `3` / `2-5` / `1,3,5-7`（兼容全角标点/波浪线，排序去重、合并相邻，留空=`All`，校验 1 起、to≥from、≤总数）；格式错误在开始前弹框，越界在打开/读取后按文件失败。`IntervalSec>0` 时每份/作业单独送印：送印后 `WaitDrain`，再 `SleepInterval`（每 100ms 查 ct，可取消）。Word 间隔 0 时保持一个连续范围 Copies=N 的一次送印；Excel 始终按“每份 × 所选工作表”逐张 `Worksheet.PrintOut`（Copies 固定 1）；PDF 见下。**Word/PDF 的「页范围」是打印页；Excel 的「页范围」是工作表序号并整表打印**（`WpsSpreadsheetPrint.BuildWorksheetJobs` 展开：`3`=第 3 个工作表，`2-5`=第 2..5 个工作表，留空=全部；多份按每份内工作表升序完整重复）。表格不按物理打印页计数，`RunSpreadsheetTask` 的 `pages`/`JobUpdate.PageCount` 是工作表数，列表显示 `N 表`，日志写 `完成（N 个工作表）`；语法/越界错误用 `ParsePageRanges(..., unit:"工作表")` 的工作表措辞。不要把表格改回按打印页/全局 `wb.PrintOut` 页号。
- **WPS 坑**：`PrintOut` 第 9 个参数 `Pages` 不生效，页码范围用 `Range=3 + From/To`；第 12 个参数 `Collate`：按套 `123 123` 用 true、按页分组 `1111 2222 3333` 必须 false（新模式的封皮段 `Collate=false`、内容段 true，旧模式全 true），不要丢。双文件分套两文件都整份、`Collate=true`；按步骤连续 `PrintOut`，不要加间隔/队列等待在段间（只最后等一次），否则打乱 6皮3内的实物顺序。
- 分段提交规则：封面类/未设间隔的 Word 日常分段**连续提交、最后只等一次队列**，段间不等、不查取消；只有设了间隔（`PrintPlan.PaceBetweenSegments=true`）才每段后等队列并 `SleepInterval`。部分送出标 `Failed` 写明已送出份数/段数，**不自动重打整行**。完成日志/tooltip 实际页数：旧 `P + N×(L-1)`、新 `P×K + N×(L-K)`；双文件按行 `封皮 P×封皮页数`、`内容 N×内容页数`；列表“页数/表数”列是逻辑页数/工作表数。双文件引擎打开/重启时同时保留封皮、内容两个文档（`WordDocSlot`）；**双文件每步默认 `WaitDrain` 后再等 `CoverPairStepIntervalMs`（默认 1000ms；设置页 0–60000、步进 100；`CoverPairWaitDrainEachStep` 默认 true）**。`WaitDrain` 遇取消返回 true，所以双文件分支在中间步/间隔/最终等待后必须检查 `ct.IsCancellationRequested`：在等队列或步间隔时停止 → 两行 Failed、写明已送封皮/内容份数、不自动清空；最终队列等待取消 → 也标 Failed「全部步骤已送出但未确认队列清空」；不得标 Done/成功。`SleepMilliseconds` 每 ≤50ms 检查取消并 `watchdog.Beat()`。失败/取消两行都标 Failed/Skipped，不会只标一行；成功两行都 Done，summary ok=2 才自动清空。
- **表格（xlsx/xls）直接打印**：`RunNonWordTask` 对 Spreadsheet 走 `RunSpreadsheetTask`（不走 PDFXChange）：`KET.Application` 只读 `Workbooks.Open(path,0,true)`，`Visible=false`、`DisplayAlerts=false`、`ScreenUpdating=false`、`AutomationSecurity=3`；仅本轮新建空 ET 才 `Quit`；独立 `HangWatchdog(opt.HangSeconds)` Arm 本轮新增 `et.exe` PID，`WaitDrain`/`SleepInterval` 都 Beat 它，不杀用户已有 ET。**打印机别名**：`WpsSpreadsheetPrint.TryGetActivePrinter` 从 HKCU/HKLM `…\Windows NT\CurrentVersion\Devices` 的值（如 `winspool,Ne01:`）解析 `NeXX:`，得到 `"<打印机名> 在 NeXX:"`；ET `ActivePrinter` 只接受这种格式（裸名/`printer 在 printer:` 会 E_FAIL），找不到别名明确失败。设 `et.ActivePrinter=activePrinter`，逐张调用 `ws.PrintOut(1, Math.Max(1, 该表 PageSetup.Pages.Count), 1, false, activePrinter, false, true)`。只读打开后取 `wb.Worksheets.Count` 作为工作表数，`WpsSpreadsheetPrint.BuildWorksheetJobs` 按 `opt.Pages`（工作表序号）展开每份×每表；用 `wb.Worksheets.Item(index).PrintOut` 整表打印，**不要再用 `wb.PrintOut(From,To,...)` 的物理页号、`ExportAsFixedFormat` 临时 PDF 或 `PdfPageCounter` 做表格**；xlsx/xls 不能用于封面模式（UI 开始前会拦）。**ET Copies 坑**：`wb.PrintOut(..., 2, Collate=true)` 在 priPrinter 实测只出 1 份（3 页而非 6 页），所以始终 Copies=1、每份单独调用；快速连续调用已验证可排队并按序输出。每张表内部仍读该表 `PageSetup.Pages.Count` 仅用于整表 PrintOut 的 From/To，不对外显示/校验。
- **全部完成自动清空 + 完成日志**：`StartPrintingAsync` 在 `summary.Ok == tasks.Count && Failed==0 && Skipped==0` 后 `BeginInvoke(AutoClearAfterFullSuccess(printedPaths))`，延后到 `Progress<T>` 回调处理完。该方法仅当 `!_running && !_runHadWarnings && _runDone==_runTotal`、`_list.Items` 的 Tag 集合与 `printedPaths` 完全一致（整份列表都参与、期间未增删）才 `_list.Items.Clear()/_map.Clear()/UpdateCounters()`，并记日志“全部打印完成，已自动清空列表…”。`_runHadWarnings` 在 Done 且 `u.Message` 非空时置位（队列超时等）；因此失败、取消、告警、只打印选中一部分都不会自动清空。`OnJobUpdate` 的 Done 必须保证逐文件日志：有 `DualCoverPlanNote`/`CoverPlanNote`/`_runDailyNote` 用“完成（…）”；有警告用“完成；…”；两者都没有也要写 `完成（N 页）`（表格是 `完成（N 个工作表）`），不能因 `logText=null` 丢掉普通日常完成记录。不要去掉自动清空后的逐文件日志，也不要把清空条件放宽到失败/告警任务。
- **PDF / PDF-XChange Editor CLI 坑**：`PdfXChangeCli.FindEditorPath()` 先读 `.pdf` 的 UserChoice 默认程序（本机为 `PDFXEdit.exe`，默认 PDF 工具就是它），再查 App Paths 与常见安装目录；找不到就在开始前提示。命令格式 `"/print:default=no;showui=no;printer=\"<打印机名>\";pages=<range> \"<文件>\" [\"<文件>\" ...]"`。**必须带 `default=no;showui=no`**，否则 printer/pages 会被静默忽略且退出码 0、无作业。**带空格/中文的 printer 名必须用 `ProcessStartInfo.Arguments` 传原生带引号字符串**：用 `ArgumentList` 会被转义成 `\"`，PDFXEdit 也退出 0 但**不打印**（已实测 Xerox 中文名/临时英文空格名）；文件路径也要双引号。`pages` 支持逗号多段（`1,3,5-7`），同一文件路径在参数里重复 N 次可在一次调用输出 N 份（已用 priPrinter 实测 3 份×1,3 页=6 页）。设了间隔时：每份一次调用（`pages` 可多段），每次后 `WaitDrain` + 间隔，共 `Copies` 个作业；未设间隔时：一次调用、重复文件路径 `Copies` 次（`jobCount=1`），不要退回每份各启一个 4–5s 的进程。PDFXEdit 约 4.5s 冷启动，脚本别误以为卡住；`RunPdfEditor` 超时 10–60s kill 本轮进程，取消也 kill。`PdfPageCounter` 扫描 `/Type /Page` 并解压 `/Type /ObjStm`+Flate 对象流读取页数；读不出（加密/损坏/特殊结构）就失败，不用 WinRT/第三方渲染库（本机 `Windows.Data.Pdf` 不可激活）。
- 真实打印机 `Collate=false` 物理顺序、并发插入尚未真机验证；禁止把共享打印机限制从 README 删除。

## 更新与安装

- 资产：Release 只发**框架依赖单文件 exe**（1.4.0 起不发布 `selfcontained`，1.3.1 为最后一个）；`UpdateService` 仍按部署方式评分选资产（历史兼容），不要改成永远精简版，也不要在 workflow/发布加回带运行时包。
- 更新只替换主程序 exe：不整目录复制/备份/删除其他文件；更新器是临时副本；`backup\<exe>`、目标旁 `.tmp` 核哈希后同卷改名、失败还原；**替换/还原前清只读属性**（`ClearReadOnly`，微信 exe 只读）；不要加回整目录复制。
- 用当前进程实际文件名（`Environment.ProcessPath`），不要假设 `DocxPrint.exe`；`ProcessStartInfo.ArgumentList` 传参；`--apply-update` 参数 `<newExe> <targetDir> <parentPid> <tempRoot> <exeName>`，`newExe` 在 `tempRoot` 内、`exeName` 纯文件名。`IsRunningFromTemp` 时禁用更新；启动后台清理 `%TEMP%\DocxPrint-update-*`（跳过当前程序目录，`--apply-update` 不清理）。
- **更新检查仍只走 GitHub API**；1.4.4.1 起**下载默认 Gitee 镜像、失败回退 GitHub**（1.4.4 是先 GitHub 后 Gitee）。`GiteeMirrorUrl(tag,fileName)` = `https://gitee.com/kjhg345tr/docx-batch-print/releases/download/{tag}/{fileName}`；`DownloadUpdateAsync` 默认 Gitee 40 秒（大包 2 分钟），失败/超时不完整且未取消才回退；**校验清单必须跟来源**（`UsedGitee=true` 用 Gitee 的 `SHA256SUMS.txt`，否则 `info.SumsUrl`，不混用）；自动下载回退 GitHub 时日志 `{tag}：Gitee 镜像下载失败，已改用 GitHub 下载`。不要改成用 Gitee 检查版本。
- **安装永远需要用户确认**：所有入口走 `UpdateForm`；自动下载只准备包，安装点「立即更新并重启」。状态：`检查更新/已是最新版本/发现新版本/正在下载 vX…N%/新版本 vX 已就绪/下载失败/校验失败`；点击已就绪必须打开弹窗。`跳过此版本` 只抑制自动提醒，手动检查忽略；下载中跳过/关闭要清理临时目录且不能把状态改回已就绪。并发保护 `_updateChecking/_updateDownloading/_updateDialogOpen` 不要拆。打印中可看说明但禁用安装。
- **版本号四位**：`AppInfo.VersionText` 用 `FormatVersion`（第四位 >0 显示 `1.4.4.4`，否则三位）；不要改回 `ToString(3)`。`ParseVersion` 支持四位 tag，比较时 `1.4.4` 视作 `1.4.4.0`。四位只用于微小 bug 修复，规则见 CONTRIBUTING。

## 界面（改之前先看，别改回去）

- 主界面：顶部设备行（打印机下拉 + 右侧两行状态区 + 刷新；状态区宽 `Sc(404)`：行1 `● 可打印/不可打印/未知`、`设备：…`、`告警：…`，行2 `耗材：…`、`纸盒：…`；小字 8.25pt、两行共 `Sc(34)`，880 下下拉框约 330px 仍显示完整默认打印机名）→ 固定高度「打印设置」（打印方式单选 + 参数同行 + 提示行；切换模式顶部高度不变）→ 主体左列表/日志、右操作栏（列宽 `Sc(128)`、按钮宽 120）→ 底部进度/当前文件 + 更新状态（固定 `Sc(220)` 右对齐）。**状态区必须在设备行右侧，不要另起一行**；否则最小高度会从 880×520 被抬高（用户要求界面尽量扁）。
- 右栏顺序：`开始打印`（加粗 120×48，顶边与列表顶对齐，Margin top `Sc(2)`）/ `停止`（120×48）→ `添加文件…` / `清空列表`（Win32 标准高约 27）→ 弹性空白 → 分隔线 → `关于` / `设置` / `日志目录` / `清空打印队列`（标准高约 27）。**「更多」已取消**；`_btnAdd/_btnClear/_btnPurge` 打印中禁用，`_btnClear` 空列表禁用。添加文件仍支持整窗拖放/`Ctrl+O`/双击空列表/右键；清空列表保留右键。`MinimumSize` 880×520。
- 参数数字框与标签/单位同一中线（行标签 Margin top 4、数字框 Margin top 3；`_txtPages` Margin top 3）；设备行/设置区/底排用 `TableLayoutPanel`+Anchor 居中，不要靠 Margin.Top 硬凑。日常行参数为 `份数 [份] 间隔 [秒] 页范围 [文本框]`（同一 `_dailyParams` FlowLayout，880×520 已截图验证不挤出；页范围框 placeholder `如 1,3,5-7`，悬停有完整说明“Word/PDF 按页，Excel 按工作表序号”）；`_numInterval/_txtPages` 只在日常可见，打印中随 `SetRunningUi` 禁用；`_runDailyNote` 用于完成日志/tooltip 的份数/页范围/间隔说明。列表第二列列头为「页数/表数」，Word/PDF 显示数字页数，Excel 显示 `N 表`（如 `2 表`）；日志里 Excel 无附加说明时写 `完成（N 个工作表）`。封皮参数仍在各自隐藏 FlowLayout。
- **列表/日志分栏绝对不要用 WinForms `SplitContainer`**：它内部布局/高 DPI 会抛 `SplitterDistance 必须在 Panel1MinSize 和 Width - Panel2MinSize 之间`；1.4.4.2 的 `SafeSplitContainer` 子类仍被 Win11 复现。现为 `_splitGrid`（TableLayoutPanel 3 行：列表 Percent 100 / 分隔条 Absolute `Sc(6)` / 日志 Absolute 高度）+ `_splitBar`（Panel，`Cursor.SizeNS`，`AccessibleName=日志分隔条`，屏幕坐标拖动）+ `_logHeight`。`SplitLayoutMath.TryClampLogHeight(available, wanted, Sc(86), Sc(60))` 夹取；空间不足返回 false 保持原布局；`wanted<=0` 默认一半；`ApplySavedLogHeight`（Shown 后）/`NormalizeLogHeight`（SizeChanged）/`ApplyLogHeight`（拖动）。`SaveSettings` 只写合法 `_logHeight`。不要再引入 `SplitContainer`/`SplitterDistance`。
- 整窗拖放：`EnableWholeWindowDrop(this)` 递归挂拖放 + `DragAcceptFiles`/`WM_DROPFILES` 兜底；行拖拽排序只在 `sender == _list`；任意控件拖入调 `AddPaths`（去重）。空列表提示只铺表头下方（`PositionEmptyHint` 按实测表头高度），不要 Dock=Fill 盖住表头。日志区同列表观感（1px 边框+白底+同高标题行），不要回 GroupBox。
- 改 UI 要实际打开窗口截图确认（设置/关于/发现新版本三个对话框 + 主界面），不要只静态审计。

## 打印机状态 / 设置 / 关于诊断

- 状态只显示：不阻止/不等待/不独占；选中/刷新/点击重探，10 秒静默刷新；`_running` 期间不探测、显示 `设备：打印中`，结束后静默重探；虚拟/离线不探测；不要查全部打印机。来源：`PRINTER_INFO_2.Status`（`PrinterEntry.SpoolerStatusText`）+ 当前选中 TCP/IP 端口的只读 IPP（`POST http://<host>/ipp`，Get-Printer-Attributes 2.0：state/reasons/alerts/accepting/queued/model）、SNMP Printer MIB v2c community `public`（`43.11.1.1` 耗材、`43.8.2.1` 纸盒、`43.18.1.1` 告警、`43.5.1.1` 型号/序列号、`43.10.2.1.4.1.1` 累计页数）+ PJL 9100（STATUS+PAGECOUNT，总超时 3s）。**Xerox 的嵌入网络栈不能并行 IPP+SNMP**（并行实测 2.8s 两者皆超时；串行 IPP~0.2s、SNMP~0.35s）；`ProbeAsync` 必须先 IPP，成功后再 SNMP，PJL 只在剩余 ≤1s 内尽力而为；IPP 为空时走 PJL 快路径（HP），PJL 也空才试 SNMP。不要改回并行或把 PJL 放回 700ms 读超时（Xerox 要 2.6–8s，是旧版显示“未知”的根因）。新增只读来源：IPP 能力/`printer-device-id`、`Validate-Job`（仅当 IPP accepting=false 且 state 3/4 时；无纸、不创建作业，超时 2.5s）、HP 网页 EWS（`/DevMgmt/ProductConfigDyn.xml` 与 `/DevMgmt/ProductUsageDyn.xml`，仅 HP 机型、总超时 1.5s、失败忽略）。型号优先 IPP model，SNMP 用 `hrDeviceDescr`（`sysDescr` 常是 `HP ETHERNET MULTI-ENVIRONMENT`）。`TryResolvePjlHost` 同时读标准 TCP/IP 与 HP Standard TCP/IP Port 的 `Ports\<端口>`，支持 `IP_<地址>` 兜底。PJL 只回 CODE 时 10001=就绪、10002=离线、10003=预热（M128fn 只回 CODE=10001）。EWS 只读补充序列号/产品号/累计印量/卡纸事件/碳粉预计剩余页；不要在非 HP 上请求。
- **可打印/不可打印（`ReadinessText/Level/Tip`）是独立结论，不要和 ShortText/告警混用**：`● 可打印`（绿，level1）需后台就绪/打印中且 IPP state 3/4（或 IPP 为空的 PJL 在线且面板就绪/在线/正在打印/处理中/预热），无阻断项；单个纸盒空/纸量低/耗材低≤15%只算 warning，仍显示 `● 可打印` + 黄色告警（资料室当前 `● 可打印`、`设备：就绪`、`告警：纸盒4 缺纸`；`设备：缺纸` 只留给 PJL/后台明确缺纸，不再被 SNMP 单盒警告覆盖）。`● 不可打印`（红，level2）：离线/暂停、后台非就绪/打印中/处理中、SNMP severity=3、IPP state=5、Validate-Job 明确拒绝、无 IPP 时 PJL 面板非就绪类、所有主纸盒都空或耗材 0%（`BuildAlerts` 会补合成阻断告警）。`● 未知`（灰，level0）：只有后台就绪、没有 IPP/PJL 可确认；或 IPP accepting=false 但 Validate-Job 未能确认，不谎报可打印。**IPP accepting=false 不再一票否决**：state 3/4 时必须用 Validate-Job 复核；Accepted → 可打印并在 tip/tooltip 注明固件误报；Rejected → 不可打印；Inconclusive/NotChecked → 未知。虚拟显示 `● 虚拟`。详情/原因在 `ReadinessTip` 与 tooltip；`PrinterStatusComposerTests`（`PrinterNetStatusTests`）覆盖当前实测状态、卡纸、停止、仅 IPP、仅 PJL、全盒空与未知。真实故障状态（卡纸/门开等）未在资料室实机触发，仅单测/映射验证；`正在打印` 不区分来源。
- 设置：三组「打印与队列（180s/120s/顺序模板每步间隔 1000ms/顺序模板每步先等队列清空 开/顺序模板 编辑…）」「日志与配置（30 天，0=永不）」「更新」；关闭自动检查时自动下载置灰但**保留用户勾选值**；恢复默认只重置字段不自动保存；按钮左下「打开配置与日志目录」「恢复默认」，右下**确定在左、取消在右**；Enter/Esc 保留。默认值来自 `new AppSettings()`。`CoverPairStepIntervalMs` 0–60000 步进 100，`CoverPairWaitDrainEachStep` 仅调试可关；设置保存后写入 `PrintOptions`。顺序模板由「编辑顺序模板…」打开 `CoverSequenceManagerForm`（640×470，工作副本，确定校验）；`SettingsForm` 点确定后返回 `CoverSequenceTemplates`，取消/关闭不写回；「恢复默认」同时还原预置模板。主界面提示行右侧 `LinkLabel`（仅双文件模式可见）文本 `顺序：默认规则 ▾` 或模板名，点击 `ContextMenuStrip`：默认规则、各模板（无效模板禁用）、`管理顺序模板…`；`SelectCoverSequence` 切换即写 `CoverSequenceTemplateId` 并保存。模板选中时 P/N 控件隐藏，精确避免二者冲突。
- 关于/诊断：统一产品名 `AppInfo.DisplayName`；`AboutForm` 链接/复制诊断/检查更新只设 `CheckUpdateRequested` 后回主窗口统一流程，不复制一套更新逻辑。`AppDiagnostics` 只读注册表和运行时，不建 WPS COM、不枚举打印机；诊断不含文档内容/文件名/打印机列表。

## 文档与自动化（只维护一处）

- 手工：代码 + `CHANGELOG.md [Unreleased]`（用户可见变化）；确有变化才改 README（用法/限制）、本文件（硬约束）、DEVELOPMENT（实现/无法自动化的手工验证）与截图。**不写 release notes、不逐版改 AGENTS/DEVELOPMENT/截图**。
- 自动：`tools\release.ps1` 生成 csproj 版本、CHANGELOG 收口、`docs/release-notes/vX.md`，完成 commit/tag/push/CI/Gitee/GitHub Release；完整模式追加 `docs/DEVELOPMENT.md` 的 `<!-- release-verification:start ... -->` 自动验证区并更新 `docs/screenshot-update.png`。`tools\mirror-gitee.ps1` 负责镜像；`tools\verify-upgrade.ps1` 可单独重跑实升验证。
- token 只用 `GITEE_TOKEN` / `-TokenFile`，不入库不打印；发版脚本/镜像默认只读本地凭据，不把凭据写进日志。

## 已知未验证 / 未做（接手可挑）

- 对方 Win11 对 1.4.4.3（移除 SplitContainer）的复测；本机 Win10 100% 已做启动/最小化/最大化/缩放/拖动分隔条压力测试。
- Gitee 默认下载失败后回退 GitHub 的**成功**路径（本机 Gitee 一直可用；GitHub CDN 时好时坏）；1.4.3 及更早无备用源、GitHub 下载不通时需手动从 Gitee 下载新版。
- 真实打印机单面物理顺序、`Collate=false` 真机输出、`Copies` 逐份真机行为、并发作业插入；目前 priPrinter/PDF 已验证分段与页数，Xerox 离线。本轮新增功能（间隔、页范围、xlsx/pdf）已用 priPrinter 实测页数与顺序、GUI 实战 3 文件成功；PDFXEdit 带空格/中文打印机名只在离线 Xerox 队列验证到正确排队 1 页（已只移除自己的测试作业），**未在真机出纸**；真机双面/纸盒等驱动设置未验证。
- 表格的已知边界：直接打印依赖 WPS 表格与 Windows Devices 的 `NeXX` 别名；已实测单表 sample.xlsx（1 个工作表、3 张物理页）和两表 multi.xlsx：`pages=2` 打印整个第 2 表（3 张物理页）、`pages=1,2 × copies2` 顺序为四张整表（共 12 页）、`interval=1` 两表间约等 1 秒；中文/空格打印机名 Xerox 已排入离线队列后只删除自己的测试作业；未在真机出纸。隐藏工作表/图表工作表、复杂工作簿/图片/图表未验证；图表工作表不在 `Worksheets` 内。PDF 页数解析器对加密/损坏/特殊压缩结构可能失败；PDF-XChange Editor 之外的默认 PDF 工具不支持（会提示找不到）；加密 PDF 未验证；未做 PDF 页面级编辑/预览。
- 更新弹窗“跳过/稍后”的鼠标点击未单独自动化（逻辑走查）；1.4.0 及更早升级走旧更新器。
- Win7 真机、真实微信目录 E2E 未验证；未签名 SmartScreen/AppLocker 可能拦。
- 未做：只重打失败项/单行重打（封面部分送出整行重打会重复）、按修改时间等其他列排序、页数预统计、总行独立份数、代码签名。
- 低优先级：`Visible=false` 可能隐藏用户自己的 WPS 窗口；未处理异常弹框后继续运行；多屏恢复未 clamp 到工作区；`--selftest` 仅本机验证过。
