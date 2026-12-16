# 文印助手 — 开发交接说明

写给接手的下一个人/下一个会话。这里**只放硬约束、踩过的坑、已验证/未验证边界**：

- 流程（提交/发版/文档规则）→ [CONTRIBUTING.md](CONTRIBUTING.md)（唯一来源，本文件不重复）
- 实现与验收记录 → [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md)
- 用户用法/限制 → [README.md](README.md)

## 项目与常用命令

Windows WinForms / .NET 8 小工具，把一批 `.docx` 通过 WPS COM（`KWPS.Application`）串行送进指定打印机，不依赖 Word。仓库：https://github.com/n9isw274rt/docx-batch-print

```powershell
dotnet build src\DocxPrint.csproj -c Release -warnaserror     # 必须零警告
dotnet test tests\DocxPrint.Tests\DocxPrint.Tests.csproj -c Release
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1           # 无界面打印链路自检
```

当前版本：`src\DocxPrint.csproj` 的 `<Version>` / 最新 tag。配置与日志：`%LOCALAPPDATA%\DocxPrint\{settings.json,logs\}`，不写注册表。

**发版（用户明确确认后）**：统一 `tools\release.ps1`，两套流程见 CONTRIBUTING：

```powershell
pwsh tools\release.ps1 -Mode light -Bump revision -Note "修复……" -TokenFile <凭据> -Yes   # 轻量：微小修复
pwsh tools\release.ps1 -Mode full  -Bump minor -TokenFile <凭据> -Yes                     # 完整：功能/界面/需实升验证
```

`-Yes` 之前只预览；`-PrepareOnly` 只生成本地文件。脚本负责版本/CHANGELOG 收口/release notes/commit/tag/push/CI/Gitee 镜像/GitHub Release；完整模式还会跑 `tools\verify-upgrade.ps1` 并自动追加验证记录/截图。**不要手写 release notes，不要每版改 AGENTS/DEVELOPMENT/截图**；手工只需 `CHANGELOG.md [Unreleased]`（可用 `-Note`）和在确有变化时更新 README/AGENTS/DEVELOPMENT。

## 打印与队列（不要擅自“改进”）

- **WPS COM 只在 STA 线程**；`PrintEngine` 自建 STA，UI 线程不碰 COM；进度用 `IProgress<T>`。看门狗只杀本轮新建的 `wps.exe`；连用户已有实例时只标记不杀；`WaitDrain` 期间要 `Beat()`。
- **完成判定**：`PrintOut` 返回 ≠ 打完；用 `EnumJobs` 等本机**整台打印机队列**清空（超时 `TimeoutSec` 兜底）。`完成` = 已交给本机队列，不等于物理出纸；其他电脑直连打印机的作业本机不可见、不可等、不可控。不要宣称能独占/保证整批连续。
- **串行是正确性要求**：并发会打乱顺序。**停止**只在文件边界生效（只停后续提交，不取消已排队作业）；**清空打印队列**只清本机队列（管理员权限可能清掉他人作业）；这两处行为/文案不加确认、不改。不要加开始前队列确认、job 级追踪、独占/暂停、合并 job。
- 三种打印方式（`PrintPlan.cs`）：`日常打印`（份数）、`封面/内容分打`（旧：第 1 页封皮、`P>=N`、先补 `P-N` 张再整份 N 份；1 页失败）、`封皮按页分打`（新：前 K 页封皮，每页 P 份按页分组 `1×P…K×P`，再 K+1..L 内容整份 N 份；不要求 `P>=N`，必须 `1<=K<L`）。都是队列级模式，不是每行方案；切换不清列表/顺序/状态；参数各自记忆、`PrintMode` 切换即存。
- **WPS 坑**：`PrintOut` 第 9 个参数 `Pages` 不生效，页码范围用 `Range=3 + From/To`；第 12 个参数 `Collate`：按套 `123 123` 用 true、按页分组 `1111 2222 3333` 必须 false（新模式的封皮段 `Collate=false`、内容段 true，旧模式全 true），不要丢。
- 分段**连续提交、最后只等一次队列**，段间不等、不查取消；部分送出标 `Failed` 写明已送出段数，**不自动重打整行**。完成日志/tooltip 实际页数：旧 `P + N×(L-1)`、新 `P×K + N×(L-K)`；列表“页数”列仍是逻辑页数。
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
- 参数数字框与标签/单位同一中线（行标签 Margin top 4、数字框 Margin top 3）；设备行/设置区/底排用 `TableLayoutPanel`+Anchor 居中，不要靠 Margin.Top 硬凑。份数/封皮参数在「打印设置」组内。
- **列表/日志分栏绝对不要用 WinForms `SplitContainer`**：它内部布局/高 DPI 会抛 `SplitterDistance 必须在 Panel1MinSize 和 Width - Panel2MinSize 之间`；1.4.4.2 的 `SafeSplitContainer` 子类仍被 Win11 复现。现为 `_splitGrid`（TableLayoutPanel 3 行：列表 Percent 100 / 分隔条 Absolute `Sc(6)` / 日志 Absolute 高度）+ `_splitBar`（Panel，`Cursor.SizeNS`，`AccessibleName=日志分隔条`，屏幕坐标拖动）+ `_logHeight`。`SplitLayoutMath.TryClampLogHeight(available, wanted, Sc(86), Sc(60))` 夹取；空间不足返回 false 保持原布局；`wanted<=0` 默认一半；`ApplySavedLogHeight`（Shown 后）/`NormalizeLogHeight`（SizeChanged）/`ApplyLogHeight`（拖动）。`SaveSettings` 只写合法 `_logHeight`。不要再引入 `SplitContainer`/`SplitterDistance`。
- 整窗拖放：`EnableWholeWindowDrop(this)` 递归挂拖放 + `DragAcceptFiles`/`WM_DROPFILES` 兜底；行拖拽排序只在 `sender == _list`；任意控件拖入调 `AddPaths`（去重）。空列表提示只铺表头下方（`PositionEmptyHint` 按实测表头高度），不要 Dock=Fill 盖住表头。日志区同列表观感（1px 边框+白底+同高标题行），不要回 GroupBox。
- 改 UI 要实际打开窗口截图确认（设置/关于/发现新版本三个对话框 + 主界面），不要只静态审计。

## 打印机状态 / 设置 / 关于诊断

- 状态只显示：不阻止/不等待/不独占；选中/刷新/点击重探，10 秒静默刷新；`_running` 期间不探测、显示 `设备：打印中`，结束后静默重探；虚拟/离线不探测；不要查全部打印机。来源：`PRINTER_INFO_2.Status`（`PrinterEntry.SpoolerStatusText`）+ 当前选中 TCP/IP 端口的只读 IPP（`POST http://<host>/ipp`，Get-Printer-Attributes 2.0：state/reasons/alerts/accepting/queued/model）、SNMP Printer MIB v2c community `public`（`43.11.1.1` 耗材、`43.8.2.1` 纸盒、`43.18.1.1` 告警、`43.5.1.1` 型号/序列号、`43.10.2.1.4.1.1` 累计页数）+ PJL 9100（STATUS+PAGECOUNT，总超时 3s）。**Xerox 的嵌入网络栈不能并行 IPP+SNMP**（并行实测 2.8s 两者皆超时；串行 IPP~0.2s、SNMP~0.35s）；`ProbeAsync` 必须先 IPP，成功后再 SNMP，PJL 只在剩余 ≤1s 内尽力而为；IPP 为空时走 PJL 快路径（HP），PJL 也空才试 SNMP。不要改回并行或把 PJL 放回 700ms 读超时（Xerox 要 2.6–8s，是旧版显示“未知”的根因）。
- **可打印/不可打印（`ReadinessText/Level/Tip`）是独立结论，不要和 ShortText/告警混用**：`● 可打印`（绿，level1）需后台就绪/打印中且 IPP state 3/4（或 IPP 为空的 PJL 在线且面板就绪/在线/正在打印/处理中/预热），无阻断项；单个纸盒空/纸量低/耗材低≤15%只算 warning，仍显示 `● 可打印` + 黄色告警（资料室当前 `● 可打印`、`设备：就绪`、`告警：纸盒4 缺纸`；`设备：缺纸` 只留给 PJL/后台明确缺纸，不再被 SNMP 单盒警告覆盖）。`● 不可打印`（红，level2）：离线/暂停、后台非就绪/打印中/处理中、SNMP severity=3、IPP state=5 或 accepting=false、无 IPP 时 PJL 面板非就绪类、所有主纸盒都空或耗材 0%（`BuildAlerts` 会补合成阻断告警）。`● 未知`（灰，level0）：只有后台就绪、没有 IPP/PJL 可确认，不谎报可打印。虚拟显示 `● 虚拟`。详情/原因在 `ReadinessTip` 与 tooltip；`PrinterStatusComposerTests`（`PrinterNetStatusTests`）覆盖当前实测状态、卡纸、停止、仅 IPP、仅 PJL、全盒空与未知。真实故障状态（卡纸/门开等）未在资料室实机触发，仅单测/映射验证；`正在打印` 不区分来源。
- 设置：三组「打印与队列（180s/120s）」「日志与配置（30 天，0=永不）」「更新」；关闭自动检查时自动下载置灰但**保留用户勾选值**；恢复默认只重置字段不自动保存；按钮左下「打开配置与日志目录」「恢复默认」，右下**确定在左、取消在右**；Enter/Esc 保留。默认值来自 `new AppSettings()`。
- 关于/诊断：统一产品名 `AppInfo.DisplayName`；`AboutForm` 链接/复制诊断/检查更新只设 `CheckUpdateRequested` 后回主窗口统一流程，不复制一套更新逻辑。`AppDiagnostics` 只读注册表和运行时，不建 WPS COM、不枚举打印机；诊断不含文档内容/文件名/打印机列表。

## 文档与自动化（只维护一处）

- 手工：代码 + `CHANGELOG.md [Unreleased]`（用户可见变化）；确有变化才改 README（用法/限制）、本文件（硬约束）、DEVELOPMENT（实现/无法自动化的手工验证）与截图。**不写 release notes、不逐版改 AGENTS/DEVELOPMENT/截图**。
- 自动：`tools\release.ps1` 生成 csproj 版本、CHANGELOG 收口、`docs/release-notes/vX.md`，完成 commit/tag/push/CI/Gitee/GitHub Release；完整模式追加 `docs/DEVELOPMENT.md` 的 `<!-- release-verification:start ... -->` 自动验证区并更新 `docs/screenshot-update.png`。`tools\mirror-gitee.ps1` 负责镜像；`tools\verify-upgrade.ps1` 可单独重跑实升验证。
- token 只用 `GITEE_TOKEN` / `-TokenFile`，不入库不打印；发版脚本/镜像默认只读本地凭据，不把凭据写进日志。

## 已知未验证 / 未做（接手可挑）

- 对方 Win11 对 1.4.4.3（移除 SplitContainer）的复测；本机 Win10 100% 已做启动/最小化/最大化/缩放/拖动分隔条压力测试。
- Gitee 默认下载失败后回退 GitHub 的**成功**路径（本机 Gitee 一直可用；GitHub CDN 时好时坏）；1.4.3 及更早无备用源、GitHub 下载不通时需手动从 Gitee 下载新版。
- 真实打印机单面物理顺序、`Collate=false` 真机输出、`Copies` 逐份真机行为、并发作业插入；目前 priPrinter/PDF 已验证分段与页数，Xerox 离线。
- 更新弹窗“跳过/稍后”的鼠标点击未单独自动化（逻辑走查）；1.4.0 及更早升级走旧更新器。
- Win7 真机、真实微信目录 E2E 未验证；未签名 SmartScreen/AppLocker 可能拦。
- 未做：只重打失败项/单行重打（封面部分送出整行重打会重复）、按修改时间等其他列排序、页数预统计、总行独立份数、代码签名。
- 低优先级：`Visible=false` 可能隐藏用户自己的 WPS 窗口；未处理异常弹框后继续运行；多屏恢复未 clamp 到工作区；`--selftest` 仅本机验证过。
