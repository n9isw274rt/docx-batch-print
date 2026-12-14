# 文印助手

[![release](https://img.shields.io/github/v/release/n9isw274rt/docx-batch-print?color=blue)](https://github.com/n9isw274rt/docx-batch-print/releases/latest)
[![downloads](https://img.shields.io/github/downloads/n9isw274rt/docx-batch-print/total)](https://github.com/n9isw274rt/docx-batch-print/releases)
[![license](https://img.shields.io/github/license/n9isw274rt/docx-batch-print)](LICENSE)
[![.NET](https://img.shields.io/badge/.NET-8.0-512bd4)](https://dotnet.microsoft.com/)

面向 Windows 的 docx 批量打印工具。将多个文档拖入窗口，选定打印机后按顺序逐份送出，
待系统打印队列清空后再送下一份，适用于合同、通知、报告等需要批量输出且要求顺序正确的场景。

![界面截图](docs/screenshot.png)

列表为空时，列标题与拖放提示仍然保留：

![空列表](docs/screenshot-empty.png)

## 解决的问题

- 文档数量较多时，逐份打开、打印、确认的操作重复且耗时
- 并发提交打印任务会导致作业顺序错乱，输出纸张与预期顺序不符
- 打印过程中难以判断当前进度与失败原因

本工具将上述流程合并为一步：拖入文档、选择打印机、开始打印。
由于严格串行送印，输出顺序与列表顺序一致；每份的页数、状态与耗时均记录在列表中。

## 下载与安装

1. 从 [Releases](https://github.com/n9isw274rt/docx-batch-print/releases/latest) 下载 `DocxPrint-vX.Y.Z-win-x64.exe`
2. 将文件放在固定目录（不建议留在“下载”文件夹）
3. 双击运行

程序为单文件绿色版，配置文件写入 `%LOCALAPPDATA%\DocxPrint`，不写注册表，删除即彻底卸载。

### 运行环境

| 项目 | 要求 |
|---|---|
| 操作系统 | Windows 10 1607 及以上，64 位 |
| 运行时 | .NET 8 桌面运行时（[下载](https://dotnet.microsoft.com/download/dotnet/8.0)） |
| 办公软件 | WPS Office（通过其 COM 接口送印，不需要 Microsoft Word） |

缺少 .NET 运行时时，双击后会弹出系统提示并给出下载链接，安装后重新运行即可。

### 关于安全提示

程序未做数字签名，首次运行可能提示“Windows 已保护您的电脑”，此时选择
“更多信息 → 仍要运行”。各版本的 SHA256 校验值随 Release 一并提供。

## 使用方法

| 操作 | 方式 |
|---|---|
| 添加文档 | 将 docx 文件或文件夹拖入窗口；列表为空时双击空白处；或按 `Ctrl+O` |
| 选择打印机 | 顶部下拉框，标注“（默认）”“（离线）” |
| 设置份数 | 顶部“份数”，滚轮单次调整 1 份 |
| 部分打印 | 选中目标行后右键“打印选中” |
| 打开文档 | 双击该行，或右键“打开文档” |
| 调整顺序 | 点列标题「文件名」按名称排序（再点切换升序/降序）；也可上下拖动列表行手动排序 |
| 移除文档 | 选中后按 `Delete`，或右键“移除选中” |
| 清空列表 | 右上“清空列表”，即时生效 |
| 清空打印队列 | 右下“清空打印队列”，取消该打印机全部排队作业 |
| 查看日志 | 右下“日志目录”，文件位于 `%LOCALAPPDATA%\DocxPrint\logs` |
| 修改参数 | 右下“设置”，可调整队列超时、卡死判定、日志保留与更新策略 |

**状态说明**：待打印 → 打印中 → 完成 / 失败 / 已取消。
失败行标红、异常行标橙，鼠标悬停可查看具体原因。

打印过程不阻塞界面，可随时点击“停止”：当前文档仍会正常送出，后续不再提交。

## 常见问题

**提示找不到 WPS**
本工具依赖 WPS 的 COM 接口，须安装 WPS Office；仅安装 Microsoft Word 无法使用。

**打印中途长时间停顿**
通常由 WPS 弹出模态窗口引起（文档加密、文件损坏、字体缺失、宏安全提示）。
超过设定时间无响应时，程序会重启其自行启动的 WPS 实例并重试当前文档，
不影响用户自行打开的文档。

**打印机处于离线状态**
作业会留在系统打印队列中，待打印机恢复后自动输出；程序等待至设定超时后继续处理下一份。

**清空打印队列提示拒绝访问**
清空整个队列属于打印机级操作，需要管理员权限。普通权限下可取消本用户提交的作业，
其余作业需以管理员身份运行后再试。

**是否支持 PDF 或图片**
暂不支持，当前仅处理 `.docx` 与 `.doc`。

**是否会修改原文件**
不会。所有文档均以只读方式打开，打印完成后立即关闭。

## 更新机制

- 程序启动后延迟检查一次新版本；运行期间每 30 分钟复查一次（24 小时内最多一次）
- 右下角状态文字常驻「检查更新」，点击即可立即检查；右键该文字可选择「检查更新」或「跳过此版本」
- 发现新版本后自动下载并校验，完成后提示「新版本 vX 已就绪，点此更新」，由用户决定何时重启安装
- 更新仅在程序位于固定目录时启用；若检测到运行于临时目录，将自动禁用并提示先解压或移动

除版本检查与更新下载外，程序不进行任何网络通信，也不收集任何数据。

## 反馈

- 问题与建议请提交至 [Issues](https://github.com/n9isw274rt/docx-batch-print/issues)，
  Bug 模板要求附上日志，便于定位 WPS 版本、驱动与权限相关问题
- 参与开发请参阅 [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md)、[CONTRIBUTING.md](CONTRIBUTING.md) 与 [AGENTS.md](AGENTS.md)

## 已知限制

- 仅支持 `.docx` / `.doc`，不递归子文件夹
- 双面、纸盒、纸张等参数需在打印机驱动中设置默认值
- 依赖 WPS，当前仅在 WPS 11.x 上验证
- 未签名，企业 AppLocker 策略可能禁止运行

## 许可证

[MIT](LICENSE)






