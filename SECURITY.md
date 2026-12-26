# 安全说明

## 报告问题

发现安全问题请通过以下任一方式联系维护者：

- 在仓库开启 **Security Advisory**（Security → Advisories → Report a vulnerability），内容不会公开
- 或提交普通 Issue，但**不要**在 Issue 中包含可被利用的细节，先只说影响

请尽量提供复现步骤、版本号与影响范围。修复发布前请不要公开细节。

## 已知的安全边界

- 程序**未做数字签名**；下载后的完整性依赖 Release 中提供的 `SHA256SUMS.txt` 与 GitHub 渠道本身
- 自动更新会下载并执行新版本 exe；下载后已做 SHA256 校验，且采用失败关闭策略：只有校验清单可取得并明确匹配才允许安装，预下载的包在安装前也会重新复核。但校验清单与安装包来自同一发布渠道（Gitee 镜像或 GitHub Release），仍无法防御发布方账号或镜像被攻破；根治需要代码签名或使用独立公钥校验的签名清单
- 程序不联网（除 GitHub Releases 版本检查与更新下载），不收集或上报任何数据
- 程序本身不使用第三方 NuGet 包（测试项目仅用 xUnit）
- 配置文件与日志位于 `%LOCALAPPDATA%\DocxPrint`
