# docx 批量打印

[![release](https://img.shields.io/github/v/release/n9isw274rt/docx-batch-print?color=blue)](https://github.com/n9isw274rt/docx-batch-print/releases)
[![downloads](https://img.shields.io/github/downloads/n9isw274rt/docx-batch-print/total)](https://github.com/n9isw274rt/docx-batch-print/releases)
[![license](https://img.shields.io/github/license/n9isw274rt/docx-batch-print)](LICENSE)
[![.NET](https://img.shields.io/badge/.NET-8.0-512bd4)](https://dotnet.microsoft.com/)

Windows 桌面小工具：把一堆 `.docx` 按顺序、可控地送到指定打印机。

A tiny Windows utility that batch-prints `.docx` files to a chosen printer, one job at a time,
waiting for the spooler queue to drain before sending the next. Requires **WPS Office** (it drives
WPS through COM) — it does not need Microsoft Word.

![截图](docs/screenshot.png)

## 特性

- **拖进来就能用**：文件或文件夹拖进窗口，重复拖入自动去重，忽略 `~$` 临时文件
- **串行送印**：一份打完、打印队列清空，才送下一份；并发送印会让打印机顺序错乱
- **真实完成判定**：`PrintOut` 返回不代表打完，靠 `EnumJobs` 轮询打印队列，排空才算完成
- **打印机能选**：下拉列出所有打印机，标出默认与离线；状态探测在后台，不卡界面
- **份数 / 只打选中**：滚轮一格 1 份；选中几行只打那几行，双击一行直接打
- **清空打印队列**：一键清空当前打印机的所有作业（他人作业需管理员权限）
- **失败可控**：单份自动重试一次，连续 3 份失败自动中止，失败原因进日志
- **有日志**：界面 + `%LOCALAPPDATA%\DocxPrint\logs\yyyyMMdd.log` 双写
- **更新检测**：启动后异步查 GitHub Releases，24 小时最多一次，可跳过指定版本
- **窗口记忆**：位置、大小、打印机、份数都会记住；多屏拔掉后回落到屏幕中央
- **高 DPI**：PerMonitorV2，150% 缩放不糊

## 快速开始

1. 到 [Releases](https://github.com/n9isw274rt/docx-batch-print/releases) 下载 `DocxPrint-vX.Y.Z-win-x64.zip`
2. 解压到任意目录（不要在压缩包里直接运行）
3. 双击 `DocxPrint.exe`

### 缺运行时会怎样

程序基于 **.NET 8**（框架依赖发布，包体只有几百 KB）。如果机器上没装
[.NET 8 Desktop Runtime (x64)](https://dotnet.microsoft.com/download/dotnet/8.0)，
双击后会弹出一个“需要安装 .NET”的提示框，点里面的链接装完再运行即可。

### 会被 SmartScreen 拦

exe 没有数字签名，首次运行会提示“Windows 已保护你的电脑”。
点 **更多信息 → 仍要运行**。压缩包的校验值在每个 Release 里以 `SHA256SUMS.txt` 给出。

## 使用

| 操作 | 说明 |
|---|---|
| 拖入文件/文件夹 | 只扫第一层，不递归；`.docx` / `.doc` |
| 双击列表空白处 | 打开文件选择框 |
| 双击某一行 | 只打印这一行 |
| `Ctrl+O` / `Delete` / `F5` / `Ctrl+Enter` | 添加 / 移除选中 / 刷新打印机 / 开始打印 |
| 右键列表 | 打印选中、移除、打开所在文件夹、清空列表 |

「状态」列的含义：待打印 / 打印中… / 完成 / 失败 / 已取消。
失败的行会标红，异常（作业已送出但队列长时间未清空）标橙，鼠标悬停看原因。

## 常见问题

**提示找不到 WPS？**
本工具通过 WPS 的 COM 接口（`KWPS.Application`）送印，必须装 WPS Office。
只有 Microsoft Word 的机器用不了。

**打印到一半卡住不动？**
多半是 WPS 弹了模态对话框（文档有密码、文件损坏、字体缺失、宏安全警告）。
切到 WPS 窗口处理掉对话框就会继续。这也是目前最需要修的问题，见 Roadmap。

**打印机离线还能打吗？**
作业会堆在 spooler 队列里，打印机恢复后自动打出来；如果一直离线，脚本会等
`TimeoutSec`（默认 180 秒）后继续下一份。

**「清空打印队列」提示拒绝访问？**
清空整队是打印机级操作，需要管理员权限。普通权限下会退化成逐条取消，
能清掉自己提交的作业，别人的会报“拒绝访问”。

**为什么不用 Word？**
现场机器装的是 WPS。想加 Word 支持见 Roadmap，`PrintOut` 参数基本通用。

## 工作原理

1. 通过 `KWPS.Application` 创建 WPS 实例（**必须在 STA 线程**上，UI 线程不碰 COM）
2. `Documents.Open(path, ReadOnly:=true)` → `PrintOut(Background:=false, …)` → `Close` → 释放 COM 对象
3. `PrintOut` 只是把作业交给打印后台，**不代表打完**。用 `winspool` 的
   `OpenPrinter` + `EnumJobs` 轮询该打印机队列，排空才认为这份完成
4. 队列空 → 送下一份。全程串行，绝不并发

.NET 5+ 移除了 `System.Printing`，所以队列查询是直接 P/Invoke `winspool.drv`，
也不走 WMI（慢、还要额外包）。

## 从源码构建

```powershell
dotnet build src/DocxPrint.csproj -c Release
dotnet publish src/DocxPrint.csproj -c Release -r win-x64 --self-contained false -o publish
```

产物 4 个文件，约 250 KB。需要 .NET 8 SDK。

**自检模式**（无界面，走完整打印链路，适合先拿虚拟打印机验证）：

```powershell
DocxPrint.exe --selftest "D:\某文件夹" priPrinter 1
```

退出码 `0` 表示全部成功。

## 已知限制 / Roadmap

- [ ] WPS 弹模态框时没有看门狗，会卡在“打印中”（**优先级最高**）
- [ ] 只重打失败项 / 单行重打
- [ ] 列表排序（文件名、修改时间）与手动调整顺序
- [ ] 页数预统计、总页数估算
- [ ] 每行独立份数
- [ ] Microsoft Word 回退（`Word.Application`）
- [ ] 双面 / 纸盒 / 纸张（需要 `PrintTicket`）
- [ ] PDF、图片等非 docx 格式
- [ ] 打印记录导出 CSV

## License

[MIT](LICENSE)
