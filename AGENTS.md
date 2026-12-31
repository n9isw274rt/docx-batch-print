# 文印助手 — 开发交接说明

只留硬约束、禁区、入口与已知未验证。**改架构、拆主窗体、动打印编排/更新流程/DPI 前先查 [docs/TECH-DEBT.md](docs/TECH-DEBT.md)**; 流程/提交/检查/发版见 [CONTRIBUTING.md](CONTRIBUTING.md)(唯一来源); 实现细节、证据与历史见 [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md); 用法见 [README.md](README.md).

## 项目与入口

WinForms/.NET 8: `.docx/.doc`、`.xlsx/.xls` 默认经 WPS COM 直接打印, `.pdf` 经 PDF-XChange Editor CLI; 严格串行; 封面模式仅 Word. 版本看 `src/DocxPrint.csproj`/最新 tag.

```powershell
pwsh -NoProfile -File tools\check.ps1   # 锁定还原 / Release 构建 -warnaserror / Release 测试 / 格式
pwsh -NoProfile -File tools\build-single.ps1 [-SkipCheck]  # 当前源码→单文件 exe（out\single，非发版）
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1
```

- **允许多开**: 不要 Mutex/单实例检查/"已在运行"提示; `--selftest`、`--apply-update` 仍先于界面. 多实例共享配置/日志与本机队列, 后保存配置生效.
- **发版**: 仅用户确认后 `tools\release.ps1`(light/full 见 CONTRIBUTING); full 另跑 `verify-upgrade.ps1` 并追加记录/截图. 不手写 release notes, 不逐版改 AGENTS/DEVELOPMENT/截图.

## 打印引擎与队列

- **WPS COM 仅 STA**: 引擎自建 STA, UI 不碰 COM/不阻塞, 进度用 `IProgress<T>`. **看门狗只杀本轮新建的 `wps.exe`/`et.exe`**, 用户已有实例只标记不杀; 等队列/间隔/PDF 进程要心跳. 混合批次仅遇 Word 才启 WPS 文字; 进表格/PDF 前暂停 Word 看门狗, 结束恢复(DEVELOPMENT「线程模型」「卡死看门狗」).
- **完成判定**: `PrintOut` 返回≠打完; `EnumJobs` 等本机整台队列清空(`TimeoutSec` 兜底). `完成`=交本机队列, 不等于出纸; 他机直连作业不可见/不可等; 不宣称独占/整批连续.
- **严格串行/停止/清屏**: 禁止并发. **停止**只停后续提交, 不取消已排队作业; 日常有间隔时在间隔处中断未送出的份数/文件(已送出的仍打, 行标失败并写已送份数); 封面/旧规则在文件边界生效(双文件/模板步间等待中可停止, 见下). **清空打印队列**只清本机队列(管理员可能清到他人作业, 无确认). 这两处不改行为/文案、不加确认; 不加开始前队列确认、job 追踪、独占/暂停、合并 job(DEVELOPMENT「共享打印机与打印队列」).
- **四种方式**(细则/实测见 DEVELOPMENT 同名小节):
  - **日常**: 份数+可选间隔(0–600 秒, 默认 0)+页范围(仅日常). 间隔>0 时每份/每作业单独送印, 送后等本机队列清空再等间隔. **Word/PDF 按打印页**; **Excel 按工作表序号整表打印**(非物理页, 列表/日志记工作表数). 语法错开始前拒绝, 越界按该文件失败.
  - **封面/内容分打**: 默认 `P>=N`: 先补 `P−N` 份封皮(第 1 页), 再整份内容 `N` 份; `同一文档` 固定第 1 页封皮、1 页失败; `两个文件` 各自整份、可多页. 旧同文档默认规则两段连续提交, 最后只等一次队列; 部分送出标失败并写已送份数, 不自动整行重打. 实际页数与日志公式见 DEVELOPMENT.
  - **封皮按页分打**: 前 `K` 页每页各 P 份按页分组, 余下内容整份 N 份; 不要求 `P>=N`, 必须 `1<=K<L`.
  - **成套打印(模式3)**: 列表顺序/当前清单可混合 Word/PDF/Excel; 每个项独立范围(Word/PDF 页、Excel 工作表序号整表, 留空=全部)由 `SetPrintPlanBuilder` 校验并生成 `SetPrintPlan`/`SetPrintOccurrence`(套→项顺序)。**入口已整合**：模式3下右栏主按钮 `_btnStart` 文本为「成套清单…」（列表为空也启用），点击/提示行 `_lnkBatchSet`「按文件夹成套…」/右键「成套清单…」都走 `OpenSetBatchWorkbench` 打开 `SetBatchForm`；旧的 `SetRangesForm`/`_btnSetRanges`/`StartSetPrintAsync` 已删除，模式3不显示右栏「规则预览…」与右键预览（`_btnPreview.Visible=false`、菜单项隐藏）。主列表在成套中用于“当前列表”来源或显示当前正在打印的组；`_setRanges` 从当前组计划回填供列表展示，不再由范围对话框编辑、不入配置。`RunSetPlanCoreAsync` 仍逐套逐项用 `setContext` 调现有单任务引擎（`copies=1`、`pages=该项范围`, rule=null），每项完成后等队列/`WaitForUiIdleAsync` 再下一项；外层进度 `_runTotal=套数×项数`，`OnJobUpdate` 用 `_runSetNote`/`_runSetLabel` 记「第几组/第几套/第几项/范围」。**终态 `_runDone` 含 Failed/Skipped，成功数必须用仅统计无告警 Done 的 `_runSucceeded`**。任一项失败/告警/`_setStopRequested`（点击停止且模式3且非等待决定）即停止后续项/套，保留列表、不自动补打；仅全部项/套成功无告警且列表未变才由核心成功路径同步调用 `AutoClearAfterSetPrintSuccess` 清空并清 `_setRanges`（不得再以 `_batchRunning` 拦截，也不得延后到解锁后）。不要并行、不要合并 PDF 或把不同文件当成一个作业；模式3 下从主窗口拖入文件夹时，`AddPaths(fromDrop:true)` 不展开成主列表文件，而是 `OpenSetBatchWorkbench(preferFolder:false, initialFolders, initialFiles)` 打开工作台（文件夹/父文件夹子目录各成一套）；只拖文件仍按原主列表添加。自动装订不在本功能内。
  - **成套清单工作台/进度看板（模式3扩展，未发版）**: `SetBatchForm` 是“清单优先”的统一工作台：来源二选一「当前列表（单套，1 组）」/「按文件夹生成（多组）」；规则方案降为可选“方案”菜单（`SetScheme`/`SetSlotRule`、本机库 `%LOCALAPPDATA%\DocxPrint\set-schemes.json`、导出/导入 `.set-scheme.json` 信封 `kind/schemaVersion=1`，UTF-8、无源路径/文件清单；拒绝错误/更高版本，重名替换/副本/取消；原子写、损坏库/坏条目保留并提示，下次保存前备份 `.corrupt-*.bak`）。**不要退回“先建方案/双表预检”**：文件夹默认用 `CreateAutoScheme()` 直接出草稿（无需先有方案；内置默认名 `SetBatchPlanner.DefaultSchemeName = "华锦签证"`；Word→PDF→Excel，Excel 默认 `1`=工作表 1，Word 默认排除 `*j114*`=文件名含 j114 不区分大小写；PDF 项位 `MultiMatch=All`=默认勾选全部 PDF、每张全部页；`CreateStarterScheme` 的 PDF 也 All；默认规则只是可编辑数据，可另存/编辑高级规则/导入导出，不把具体项目名/编号/表名写死）。`Scan` 的排除/未命中文件进 `group.Unused`，工作台用 `AppendUnusedAsExcludedItems` 把本组全部支持文件放进唯一一张 `SetBatchItemDraft` 清单（`SortOrder` 保持项位顺序，`Included=false` 灰显排在下方，打勾即打印）；`NormalizeItemOrder` 按 `SortOrder` 且打勾在前，`BuildPlan` 内 Included 按 `SortOrder` 排序，保证勾选后仍是 Word→PDF→Excel 而不是把 Word 挪到后面。默认同类型单个自动勾选；多个候选 Confirm 默认全不勾选并阻塞（“需选择”可勾选，或 `ResolveAllPendingAsExcluded`＝“全部不打印待选择项”解除）；`ResolveSlotPending` 在勾选任一候选时清该位待确认；`ApplyRangeToKind` 让某项范围一键应用到全批同类；顶部套数应用到全部组、本组套数只改当前组；范围列显示用 `CellFormatting→DescribeScope`，`NormalizeFriendlyRange` 兼容“全部页/工作表 N/页 N”，留空=全部。`SetSchemeForm` 仅作为“保存/编辑高级规则”。执行：`OpenSetBatchWorkbench→SetBatchProgressForm` + `StartSetBatchAsync(plan, board)`；看板逐组显示等待/运行（第几套第几项）/完成/失败或已停止/未开始，按钮事件由 `WireBatchBoard` 接回 MainForm；失败/停止后**不能用 Yes/No 弹窗选择续打**：保持 `_batchRunning=true`+`_batchAwaitingDecision=true` 锁定并禁用 Stop（主窗按钮同样禁用），看板显示「只继续未开始的组」→`ContinueSetBatchAsync(pending)`（`SetBatchRunState.CreateContinuationPlan` 只取从未开始的 Pending，已成功/失败/当前组绝不重打）与「结束并保留当前组」→`FinalizeSetBatchStopped`；看板关闭、主窗关闭确认同样只能经这两个出口解锁。`StartPrintingAsync` 对 `setContext` 的失败 MessageBox 必须抑制，统一由看板提示；`AutoClearAfterSetPrintSuccess` 仍只由核心成功路径调用。窗体 AutoScaleMode.Font+Dock/Anchor/TableLayout；工作台默认 1040×640、最小 900×560，看板 820×560、最小 720×480，100%/150% 与最小窗均需截图核对；批次的勾选/顺序/范围/套数只属本次草稿，不写回方案。**方案入口与默认名**：`_btnScheme` 在所有来源常显（`ApplySourceUi` 不再按来源隐藏），按钮文本为 `方案：{_activeSchemeName ?? 华锦签证} ▾`；当前列表/自由清单里 `SelectScheme` 只切 `_activeScheme/_activeSchemeName`、不重建现有清单，只影响之后新增文件夹/文件；仅 Folder 且已扫描时先 `ConfirmDiscardDraft` 再 `RebuildDraft`。每个 `SetBatchGroupDraft.Scheme` 记录生成方案，`ValidateGroup` 用 `group.Scheme ?? draft.Scheme`（自由清单可混用不同方案）；菜单「按当前方案重新生成文件夹套组…」→ `ReapplySchemeToFolderGroups` 确认后 `ReapplyFolderGroupsCore` 仅重扫 Directory 非空的组（保留原名/Copies，替换为当前方案 SingleFolder 扫描结果），手动新建套组/文件不变。"华锦签证"为内置名：`SaveSchemeEntry` 拒绝同名、`SaveAsNewScheme` 默认建议“华锦签证 副本”、导入同名自动加“ 导入”区分；内置默认不占方案库。**清单支持自由增删/拖放/排序**：`SetBatchSource.Custom`（无来源）由拖入文件夹/新建空组初始化；`ImportPaths` 对每个文件夹调 `AddFolderGroupsInternal`（目录有直接支持文档→用自动/当前 scheme 以 SingleFolder 扫描成 1 组并 `AppendUnusedAsExcludedItems`；无直接文档→展开一级子目录递归建组；按 Directory 去重），散文件 `AddFilesToGroupInternal` 加到当前选中组或新建“拖入文件”组；`SetBatchForm` 用 `DragAcceptFiles/WM_DROPFILES` 接住拖到窗口的文件夹/文件。左侧「添加文件夹…」「新建空组」「上移/下移」「删除本组」（分组 ListBox Delete）、右侧「添加文件…」「移除所选」（网格 Delete）管理清单；删除只改本次草稿、**不动磁盘文件**，删套组需确认。新建/删除/勾选/范围/套数/移动/批量范围/忽略候选都置 `_draftDirty`；`OnSourceChanged`/`BrowseRoot`/`SelectScheme`/`EditActiveScheme`/`DeleteActiveScheme`/`ImportScheme` 重建前先 `ConfirmDiscardDraft`；`OnFormClosing` 仅在非 `ConfirmAndClose`（`_allowClose=false`）且有修改时询问放弃。空组报错并禁用开始，空清单由 `ShowEmptyState/RefreshSummary` 引导添加；任何结构变更后必须刷新组列表、当前组、汇总和组按钮。
- **WPS 坑**: `PrintOut` 第 9 参 `Pages` 无效, 页范围用 `Range=3`+`From/To`; 第 12 参 `Collate` 不能丢: 按套 `123 123` 用 `true`, 按页分组的封皮段必须 `false`(内容段 `true`). 连续分段(段间不等/不查取消/最后只等一次)仅用于封面类旧规则与未设间隔 Word 日常.

## 双文件、批量、模板、节流、补打与自动清空

- **两个文件/批量多对**: 来源切 `同一文档`(默认)/`两个文件`. 角色按名: `封皮/报验/报审/封面/cover` 为封皮, `内容/正文/内文/content/body` 反推内容, 否则按前封皮后内容; 恰 2 个可「互换」(仅当前批). 支持**单对**或**成对多对批量**(偶数 4、6… Word): 自动配对后逐对串行; 全部对成功且列表未变才清空, 一对失败停后续并保留列表; 多对禁用「互换」, 批量期间锁 UI/预览/设置/关窗. **批量与补打显式传已确定配对, 不重猜角色**. 配对细则见 DEVELOPMENT「批量多对文件配对」.
- **顺序模板(禁止再为单个顺序写死分支)**: 同一文档与双文件共用配置(空 Id=默认规则). `皮/封/C` **每字符=1 份封皮**, `内/N` 每字符=1 份内容; 支持简写/分组重复/全角; 角色份数 1–999、总单位≤1998; 非法/空/括号错/越界开始前整体拒绝, 不送半截作业; 相邻同角色合并. **同一文档**: `皮`=仅第 1 页, `内`=第 2～末页, 不足 2 页失败, 可批多文件各自成败; **双文件**: `皮/内`=整份文件×份数. 选有效模板隐藏 P/N, 份数由模板统计(不要求 `P>=N`); 未选/失效回退默认规则. 语法见 DEVELOPMENT「封面/内容输出顺序模板」.
- **步间节流(双文件默认规则/模板与同文档模板)**: 每步送印后默认先等本机队列清空, 再等「顺序模板每步间隔」(默认 1000ms, 0–60000 步进 100, 配置档可覆盖)才送下一步, 最后再等队列; 双文件与同文档模板共用. 「每步先等队列清空」默认开, 关闭仅调试(可能再次堆队列). 等待/间隔检查取消并心跳; 停止后已送出的仍打、剩余不送, 两行失败并写已送份数、不自动清空; 最终等待取消提示"全部步骤已送出但未确认队列清空", 不算成功. 同文档默认规则与封皮按页分打不按步节流, 仍连续分段、最后只等一次队列.
- **补打剩余**: 仅双文件(默认规则+模板)与同文档模板在部分步骤已送出后(失败/超时/停止)提示. 列出还缺份数与步骤, 点「是」才只补打未送出部分; 已送出绝不重打; 同文档多文件只补打中断文件; 补打传显式剩余计划(不重解析模板/覆盖份数), 仍走当前打印机/文件类型/离线/交互确认校验, 解锁后再启动; 计数非完整前缀或已送完不提示. **同文档未选模板的普通规则、PDF、表格不自动补打.**
- **自动清空与完成日志**: 仅全部成功(`Ok==任务数`, 失败/跳过/告警=0; Done 带消息如超时也算告警)、全列表参与且期间未增删, 延后进度回调后清空; 部分选中/失败/取消/告警不清空. 清空后每个文件仍有完成日志: Word/PDF 至少 `完成（N 页）`, Excel `完成（N 个工作表）`; 有份数/范围/间隔/规则/模板带说明, 告警 `完成；…`; 不能因无附加说明丢日志.

## 表格与 PDF 直打

- **表格(xlsx/xls)直打**: 默认 `KET.Application`; 不恢复 `ExportAsFixedFormat` 临时 PDF、渲染库或 `PdfPageCounter`. 只读打开; 只退出本轮新建空 ET; 看门狗只杀本轮新增 `et.exe`, 不杀用户已有实例, 等待/循环要心跳. **别名**: 从 `Devices` 解析该打印机 `NeXX:`; WPS 用 `打印机名 在 NeXX:`, ProgID 含 Excel 用 `打印机名 on NeXX:`; 找不到明确失败, 不用裸名. **按工作表序号整表打**: 表数=`Worksheets.Count`; 页范围=工作表序号展开为每份×所选表(升序); 逐表整表 `Worksheet.PrintOut`; **不用 `wb.PrintOut` 全局物理页号/范围/临时 PDF**; `PageSetup.Pages.Count` 仅整表 From/To. **ET `Copies` 坑**: `Copies=2, Collate=true` 只出 1 份 → 始终 `Copies=1` 逐份调用. 封面模式禁用表格, 开始前拦截. 见 DEVELOPMENT「表格: WPS 表格直接 PrintOut」.
- **PDF(PDF-XChange Editor CLI)**: 默认按 `.pdf` 默认程序/App Paths/常见目录定位; 手动覆盖必须是存在的真实 `PDFXEdit.exe`(或版本信息明确为 PDF-XChange)且过身份校验, 不能是任意 exe, 不静默回退自动检测; 不可用开始前提示. 命令必须含 `/print:default=no;showui=no;printer="<打印机名>";pages=<范围> "<文件>"…`; **缺 `default=no;showui=no` 会静默忽略 printer/pages 却退出 0**(可能落到默认打印机). **含空格/中文的打印机名和路径必须经 `ProcessStartInfo.Arguments` 传原生带引号字符串**; `ArgumentList` 会转义成 `\"`, 退出 0 但不打印. `pages` 支持多段(`1,3,5-7`), 同一路径重复 N 次可一次调用出 N 份; 无间隔一次调用, 有间隔每份一次后等队列+间隔. 超时/取消 kill 本轮进程树. 页数解析失败(加密/损坏/特殊结构)即失败; 不引 WinRT/第三方渲染库. 见 DEVELOPMENT「PDF: 默认 PDF-XChange Editor 命令行」.
- **外部工具**: 默认优先 WPS, 回退 Word/Excel(`KWPS.Application`→`Word.Application`; `KET.Application`→`Excel.Application`), 不要删回退顺序. 设置→外部工具可覆盖 ProgID/进程名/PDF 路径并持久化; 不可用提示并确认. 未知 ProgID 的进程名只尝试从 `LocalServer32` 推导, 推不出时警告"卡死时无法自动重启/强制停止". 检测/诊断只读, 不启动外部程序; Word/Excel 后端未真机实测(Excel `on NeXX:` 待确认).

## 更新与安装

- **资产/原子替换**: 只发**框架依赖单文件 exe**+`SHA256SUMS.txt`; 1.4.0 起不发布自带运行时版(1.3.1 最后), 不要加回 `selfcontained`. 更新只替换主程序 exe, **不整目录复制/备份/删除其他文件**; 替换/还原前清只读属性(微信 exe 常只读); 新 exe 先到同目录 `.tmp` 核哈希, 备份旧 exe 后同卷改名, 失败还原. 用实际进程文件名(不假设 `DocxPrint.exe`); `--apply-update` 只接受临时目录内新 exe、纯文件名、存在的目标 exe, 不放宽校验. 见 DEVELOPMENT「自动更新」.
- **默认 Gitee, 失败回退 GitHub**: **检查**仍只走 GitHub API(不改用 Gitee). 下载自 1.4.4.1 默认 Gitee 镜像; 失败/超时/内容不完整且未取消时回退 GitHub, 进度从 0 重来. **校验清单必须跟来源**: Gitee 用 Gitee 的 `SHA256SUMS.txt`, 回退 GitHub 用 GitHub 的, 不混用; `UsedGitee` 必须准确并写回退日志. 不要改回"先 GitHub 后 Gitee".
- **校验 fail-closed(本轮加固)+安装确认**: 只有 SHA256 与清单明确一致才通过; 清单缺失/非 HTTPS/获取失败/超时/取消/无条目/包读失败/不匹配一律失败并提示重试, **绝不把"无法校验"当通过**. **安装前复核**: 预下载包点安装时必须用**与预下载来源一致**的清单重校验(不信任可被替换的预下载文件, 也不跨源混用); 弹窗内新下载的按来源清单校验; 失败清理临时目录. 安装永远需用户确认: 所有入口走确认弹窗, 自动下载只准备, 点「立即更新并重启」才安装; 打印中禁安装; 就绪点击须开弹窗; 「跳过此版本」只抑制自动提醒, 手动检查仍可见; 下载中跳过/关闭清临时目录且不能回到就绪; 检查/下载/弹窗互斥保护不拆. 版本号支持四位(第四位>0 显示四位), 比较时 `1.4.4`=`1.4.4.0`.

## 设置、配置迁移与只读诊断

- **配置迁移**: `SchemaVersion` 当前 `2`(缺字段旧 JSON 按 0). 旧版首次加载先备份 `settings.json.v<旧版本>-时间.bak` 再迁移写回; 损坏/空配置备份 `.corrupt-时间.bak` 后回退默认并写启动提示; 不要静默吞坏配置无备份. 见 DEVELOPMENT「设置版本、迁移与导入导出」.
- **按打印机配置档**: `PrinterProfiles` 按打印机名(忽略大小写)保存队列超时/卡死判定/模板步间隔/每步等队列/空窗宽限/轮询; 开始打印必须用当前打印机解析后的有效值(引擎、交互超时提示、模板日志), 不得绕回全局; 无档回退全局; 配置档不影响状态刷新/更新定时器等全局值. 勾选「按打印机专属配置」只写当前档并保持全局值; 取消勾选删档并把对话框值写回全局; 导出快照同规则.
- **导出/导入**: 导出快照含全部设置及未保存修改(模板/外部工具/配置档); 导入先校验 JSON(根对象非空、至少一个已知设置字段、字段名大小写不敏感、拒绝更高版本/未知字段垃圾), 确认后备份现有 `settings.json` 为 `.before-import-时间.bak`, 再临时文件+原子替换. **导入后须重启生效**: 导入成功即关设置框; 重启前任何保存/关窗/切模式/切模板/跳过版本不得用旧内存配置覆盖刚导入文件(所有保存走统一入口, 导入待重启时保存直接返回).
- **设置页**: 三页 Tab; 「恢复默认」只重置字段、点「确定」才保存, 取消/关闭不写回; 关闭自动检查时自动下载置灰但保留勾选值; 空窗宽限/轮询/状态刷新/更新检查间隔四个高级参数必须真实传给队列等待与定时器; 确定在左、取消在右.
- **只读诊断/预览**: 关于/诊断只读注册表/运行时/目录, 不建 COM、不枚举打印机、不写回/迁移配置, 不含文档内容/文件名/打印机列表. **打印链路诊断**只读查 Spooler/队列/端口/Ping/9100/631/80 并给建议, 不打印/不发数据/不自动清队列/不改设置. **规则预览只读**: 不启动 WPS/Excel/PDF、不打印/联网/改设置; PDF 实际页数, DOCX 取 `docProps/app.xml` 的 `Pages`(可能滞后, 实测属性 1 页而 WPS 4 页), DOC/XLS 读不到, XLSX 为工作表数; 仅估算; 封面模式遇非 Word 明确拒绝提示, 日常页范围按所选页估算; 须反映「互换」与配置档节流值.

## 界面禁区(改前先看)

- **最小尺寸 880×520(逻辑96 DPI)**, 尽量"扁". 顶部设备行=打印机下拉 + **右侧两行状态区**(可打印/设备/告警; 耗材/纸盒); **状态区不能另起一行**, 否则最小高度被抬高; 880 宽下拉仍显示完整默认打印机名. 其下固定高度「打印设置」(单选+参数同行+提示行), 切模式顶部高度不变; 主体左列表/日志、右操作栏; 底部进度/当前文件与更新状态(固定宽右对齐).
- **右栏顺序与模式联动**: `开始打印`（模式3 文本变「成套清单…」且空列表也启用，加粗）/`停止` → `添加文件…`/`清空列表` → 弹性空白 → 分隔线 → `关于`/`设置`/`日志目录`/`打印机详情`/`清空打印队列`；「规则预览…」仅非成套模式显示，`_btnPreview` 在模式3 隐藏且禁用。**「更多」已取消, 不加回**。打印中禁用添加/清空/清空队列等, 空列表禁用清空列表。
- **列表/日志分栏绝不用 `SplitContainer`**(`SplitterDistance` 布局/高 DPI 抛异常, 曾致崩溃): 保留自管 TableLayoutPanel+分隔条拖动+高度夹取, 空间不足保持原布局, 只保存合法高度. 空列表提示只在表头下方, 不用 `Dock=Fill` 盖表头; 日志区与列表同观感, 不改回 `GroupBox`.
- **整窗拖放**: 递归挂主窗体与子控件并用 `DragAcceptFiles`/`WM_DROPFILES` 兜底; 任意位置拖入统一添加去重; 行拖拽排序只由列表自身发起. `MainForm.OnDragDrop`/`WM_DROPFILES` 只能调 `QueueDropPaths`（`BeginInvoke` 延后），禁止在拖放回调内同步 `AddPaths`/`ShowDialog`；`SetBatchForm.WndProc` 也延迟导入。数值框/标签用 `TableLayoutPanel`+Anchor 对齐, 不靠 Margin 硬凑.
- **UI 改动必须实际打开窗口截图确认**(主界面、设置三页、外部工具、关于/诊断、更新弹窗, 尤其 880×520), 不能只静态审计或离屏测试.
- **底栏进度**: 进度条宽 112px(200 会挤掉文件名, 最小 880×520 下较长文件名将省略), `_lblProgress` 用 `Dock=Fill + AutoEllipsis` 吃掉 `bottomLeft` 剩余宽度, 不能改回 `AutoSize=true` 或 `ShortName(...,12)` 硬截; `SetProgressText` 同时更新 `_progressTip`, OnJobUpdate 打印中给完整文件名(必要时尾部省略)并在 tooltip 给完整路径+成套「第几组/第几套/第几项/范围」; 右侧 `_lblUpdateStatus` 固定 220px, 进度标签右边缘不得与其重叠。成套提示 `BuildSetHint` 用简短清单摘要（不列完整文件名，完整内容看工作台/日志/tooltip）。 `RefreshCoverFileUi` 在非打印/非批次时同步 `_btnStart.Enabled = setActive || _list.Items.Count > 0`（修复从其他模式切到成套且空列表时主按钮仍禁用）。
- **高 DPI 主窗体**: `MainForm` 必须保持 `AutoScaleDimensions=96×96` + `AutoScaleMode=Dpi`(Program PerMonitorV2 + SystemFonts.MessageBoxFont), 不要改回 Inherit/None 或把 Sc 手动乘第二次; 基准像素用 Sc(96 DPI). `OnLoad` 需 `NormalizeDpiMinimumSize()`(按实际 DPI 重设最小窗, WinForms 自动缩放 MinimumSize 会略小) 再 `RestoreWindow()`; `OnDpiChanged` 重设最小窗并按新旧 DPI 比例缩放 `_logHeight`. 保存 Width/Height/LogHeight 必须换算成 96 DPI 逻辑值, 恢复时再 Sc; 否则 150% 启动/保存会反复放大. 右栏主按钮 48、次按钮 25、紧凑上下边距(合计约315逻辑px) 不要放大回原27/大间距, 否则 880×520 及150%最小窗 `规则预览…` 会被下面按钮覆盖.
- **子窗口 DPI**: 所有子 Form 必须通过 `UiFormFit.Configure(...)` 设 96×96 基线 + `AutoScaleMode.Dpi`，不要退回 `AutoScaleMode.Font` 或省略 `AutoScaleDimensions`（Win11/150% 首次打开会保持 1040×640 等物理像素而显得特别小）；不要写死 9pt 正文。`MinimumSize` 在 `Load` 与 `DpiChanged` 后按 `DeviceDpi` 归一，`DpiChanged` 的修正要延后到本次 `WM_DPICHANGED` 处理完；`Shown` 夹回工作区。新增/调整子窗体要用 `out/UiFormsProbe` 或同等 100%/150% 截图核对，真实 Win11 首次即高缩放仍须人工目视。
- **性能护栏**: 工作台界面校验必须走 `SetBatchForm.CachedFileExists`（`ValidateGroup` 可选探针），只有最终 `BuildPlan` 用实时 `File.Exists`；缓存随 `RebuildDraft`/`ImportPaths`/`ReapplyFolderGroupsCore` 清空。保持 `BufferedDataGridView`、固定行高和 `RefreshItemRowOrder` 的顺序不变快路径，不要退回逐行 `AutoSizeRowsMode.AllCells` 或每次无条件 `Rows.Clear()`（顺序变化才回退 `PopulateItems`）。日志磁盘写走 `LogFileWriter` 后台队列，界面 RichTextBox 仍同步；`LoadPrinters` 必须后台枚举，`ShowPrintPreview` 必须后台读页数；`AddFolderGroupsInternal` 的深度上限/Visited/ReparsePoint 跳过不能删。网络盘扫描/首开耗时仍未完全异步化，改动前先量 `out/CompatProbe`。
- **默认程序/兼容探测**: 外部工具留空是默认用法：Word 先按 `.docx` Windows 默认打开程序映射并确认 COM 已注册，无法判断才 WPS→Word；表格保留已验证的 WPS `KET.Application` 优先，未注册才按 `.xlsx` 关联回退；PDF 按 `.pdf` UserChoice→类关联→App Paths→卸载信息→常见目录找 `PDFXEdit.exe`，不得把 Edge/Acrobat 当 PDF 工具；ProgID/设备别名/App Paths/卸载信息要读 64/32 注册表视图。设置页文案与 `docs/COMPATIBILITY.md` 是环境边界单一说明，改探测逻辑时同步更新。
- **WPS/Excel 自动化护栏**: `PrintEngine` 只有 `ownsInstance/owns`（本次新 PID 且无用户文档）才能隐藏、关告警、让看门狗强杀、最终 `Quit`；复用已有实例必须保持可见/告警设置并恢复原 `ActivePrinter`，读取原值失败时中止而非继续。PDF 无间隔调用必须经 `PdfXChangeCli.TryBuildArgumentBatches`（每批≤30000 字符），超过上限返回明确错误；`BuildArguments`/`BuildStartInfo` 旧签名保留兼容但不要绕过批次校验。真实三格式打印回归用 `--selftest <含 docx/xlsx/pdf 的临时目录> priPrinter 1 ""`，结束只清理自己启动的 priPrinter，不动用户已有 WPS/Excel。
- **模态入口与菜单**: 会弹 `ShowDialog`/MessageBox 的 `ContextMenuStrip` 项必须 `PostToUi`/`PostMenuAction` 延后到菜单关闭后执行（见主窗右键/顺序模板菜单、`SetBatchForm.ShowSchemeMenu`）；方案菜单复用 `_schemeMenu` 并在 `Dispose` 释放。`SetBatchProgressForm` 因 `ShowInTaskbar=false` 禁止 `MinimizeBox=true`；等待决定时要恢复/激活看板并设 `ActiveControl`；成套每项开始不要再 `_btnStop.Focus()` 抢焦点。`MessageBox.Show` 必须传 Owner（`this`）。

## 打印机状态(只显示, 不控制)

- 只显示, 不阻止/暂停/等待/独占. 选中/刷新/点击即重探, 之后约每 10 秒静默刷新; 本机批量打印时不探测、显示 `设备：打印中`, 结束后重探; 虚拟/离线不探测; 不探测全部打印机. 来源: 后台状态位 + 当前选中 TCP/IP 端口的只读 IPP/SNMP/PJL + 仅 HP 网页只读补充; 单项失败不影响其余, 全失败才未知.
- **探测顺序/固件坑**: Xerox 等不能并行 IPP+SNMP → 先 IPP 成功后 SNMP; IPP 为空走 PJL 快路径(HP), 仍空才 SNMP; PJL 只在剩余预算内尽力. 不要改回并行或短超时(旧版"未知"根因). 旧 HP 固件空闲误报 `accepting=false` 时仅 state 3/4 用无副作用 `Validate-Job` 复核: 通过仍可打印并注明误报, 明确拒绝才不可打印, 无法确认→未知.
- **结论与告警分离**: `● 可打印`需后台就绪/打印中且 IPP 可用(或 IPP 空且 PJL 在线)无阻断; 单盒空/纸少/耗材低(≤15%)只算黄色告警. **耗材(碳粉/感光鼓等)余量 0% 或 supply-empty 告警只作提醒(仍可试打), 不再一票否决**: 实测 HP M128fn SNMP 碳粉0%+IPP toner-low-warning 仍可打印, 故 `BuildAlerts` 对 group11/耗材归零只补非严重告警, `DescribeIppReason` 把 marker-supply-empty/toner-empty 设非阻断; 耗材位仍可红色提醒. 真正阻断看离线/暂停、后台报错、卡纸/门开/出纸满等硬件严重告警、IPP state 5/Validate-Job 拒绝、PJL 非就绪、主纸盒全空; 仅后台就绪而无 IPP/PJL 确认或无法复核→`● 未知`, 不谎报; 虚拟显示 `● 虚拟`. 真实卡纸/门开仅单测/映射; `设备：正在打印`不区分来源. 详见 DEVELOPMENT「打印机状态增强」「碳粉 0% 可打印判定微调」.

## 发布与凭据边界

- 发布走 `tools\release.ps1`, 检查走 `tools\check.ps1`; CI release workflow 也先校验 tag 与 csproj `<Version>` 一致再复跑 check, 不要绕过. 脚本自动产物(版本/CHANGELOG 收口/notes/验证区/截图)不要手改.
- **凭据不入库、不写日志、不打印**: Gitee token 只经 `GITEE_TOKEN`/`-TokenFile <本机凭据文件>` 本机读取; `mirror-gitee.ps1` 不输出/落盘 token. 文档不写具体凭据路径/token; 可能含内网信息的本地原型/设计稿按 `.gitignore` 不入库.
- 文档分工: 手工只写代码、`CHANGELOG.md [Unreleased]` 及确有变化的 README/AGENTS/DEVELOPMENT/截图; README 面向使用者不放内部流程; 实现验证进 DEVELOPMENT; 历史 release notes 不回改.

## 已知未验证 / 未做

- 更新: Gitee 下载失败回退 GitHub 的**成功**路径未实测(本机 Gitee 常可用); 1.4.3 及更早无备用源; 弹窗"跳过/稍后"点击、1.4.0 及更早旧更新器未自动化; 本轮 fail-closed/安装前复核以单测为主, 未重做真实跨版本升级. **已知限制**: 自动回退只覆盖 Gitee 下载失败/超时/不完整; 若包下载成功但校验清单获取失败或不匹配, 按失败关闭拒绝安装, 不会在同一次流程自动换 GitHub 重下, 用户需重试或从发布页手动下载.
- 真机: 物理顺序、`Collate=false` 实物、`Copies` 逐份、并发插入均未真机验证, 仅 priPrinter/离线 Xerox 队列(中文/空格打印机名 PDF 只验证排入离线队列 1 页并已清理); 真实 HP 出纸未回归; 双面/纸盒依赖驱动. Win11 分栏修复复测待做(本机 Win10 已做窗口压力测试).
- 表格: 依赖 WPS 表格与 `Devices` 的 `NeXX` 别名; 已测 sample.xlsx(1 表 3 页)、两表 multi.xlsx 整表/范围/多份顺序/间隔; 隐藏/图表工作表、复杂工作簿、图片/图表未验证(图表工作表不在 `Worksheets`). Word/Excel 后端未真机实测(Excel `on NeXX:` 待确认).
- 成套打印: 已用真实 Word+PDF+两表 Excel(只选工作表1) 对 priPrinter 跑 2 套×3 项全成功/自动清空, 并验证中途停止只送出 1 项后保留列表; 未在真实打印机出纸、未验证停止落在每项内部份数/页范围的中段、未验证失败后自动接续(本就不自动补打成套剩余), 未做自动装订/跨文件合并; 人工装订. 成套工作台: 真实目录(2026-12-31 为 17 组)按自动规则只读预检 51 项、每组 3 项；071 的 J114 Word 默认排除且在工作台灰显未勾选；方案导出导入往返、100%/150% 窗体和最小窗截图通过; `out/BatchFlowSmoke` 用 priPrinter 实测：两组 PDF 全成功/逐组清空；另三组中缺失 PDF 组失败后看板「只继续未开始的组」成功继续第 3 组、最终成功 2/3、失败 1、重申计数证明前两组未重打; `out/WorkbenchFlowSmoke` 实测主窗口→工作台（模态）取消无异常，再打开→点开始→priPrinter 单组 PDF 完成/列表清空。未对真实 17 组整批打印或真实 HP 出纸; 方案编辑/导入导出按钮与看板「结束并保留当前组」按钮及关闭确认未逐个鼠标自动点击（状态机/存储层单测+截图/代码走查）。默认规则/方案: 默认名华锦签证、PDF 全部文件全部页自动勾选（多 PDF 单测）、方案按钮在 Custom 常显、自由清单切换方案不改清单（3 组 7 项保持）、显式重新生成文件夹套组 5 项/手动组不变；BatchSmoke 实测通过（工具检查 406 项测试通过）。增删/拖放: BatchSmoke 程序化验证 3 文件夹→3 组 9 项、删/加文件、套组上移、删组、空组+加文件、父文件夹展开 17 组；WorkbenchFlowSmoke 验证主窗口成套模式 AddPaths(fromDrop:true) 传入 3 文件夹→工作台 3 组且主列表 0；真实 Explorer 鼠标拖放未经人工鼠标回归（与测试共用 ImportPaths/AddPaths 代码路径）。
- PDF: 加密/损坏/特殊压缩结构可能解析失败; 仅支持 PDF-XChange Editor 兼容命令行; 加密 PDF、页面级编辑/预览未验证/未做.
- 其它: Win7、真实微信目录端到端未验证; 未签名可能被 SmartScreen/AppLocker 拦截. 未做: 单行/失败项重打(封面部分送出重打会重复, 只有"补打剩余")、按修改时间等排序、页数预统计、总行份数、代码签名. 低优先级: `Visible=false` 可能隐藏用户自己的 WPS 窗口; 未处理异常弹框后继续运行; 多屏恢复未 clamp; `--selftest` 仅本机验证.
