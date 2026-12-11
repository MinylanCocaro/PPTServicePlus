# 安全策略

## 支持范围

| 版本 | 安全更新 |
| --- | --- |
| 1.6.x | 支持 |
| < 1.6 | 不再支持，建议升级 |

## 报告漏洞

请**不要**通过公开 Issue 报告安全漏洞。优先使用 GitHub 仓库的 **Security → Advisories → Report a vulnerability** 私下报告。

报告中请尽量包含：

- 受影响版本（安装包文件名或 `PPTService+.exe` 文件版本）；
- Windows 版本、Office/WPS 版本与位数；
- 复现步骤或最小复现样例；
- 影响说明（权限提升、任意代码执行、数据泄露等）；
- 如有可能，提供修复建议。

我们会在确认后尽快回复，并在修复版本发布后致谢（如果你希望匿名也可以说明）。

## 安全模型

- 程序不联网、无遥测、无账号系统；
- 批注、白板、缩略图、设置与日志仅写入 `%LOCALAPPDATA%\PPTService.Next\`；
- 加载项与托盘进程通过**本机命名管道**通信，管道名包含当前会话 ID，不监听网络端口；
- 安装包需要管理员权限，用于写入 `%ProgramFiles%\PPTService+`、注册 32/64 位 COM 加载项与卸载信息；
- 安装包内置的 .NET Framework 4.8 安装程序来自 Microsoft，校验与分发遵循 Microsoft 的条款。

## 不在范围内

- 需要攻击者已经拥有本机管理员权限的问题；
- 第三方组件（PowerPoint/WPS、.NET Framework、perfect-freehand）自身的漏洞，请向其上游报告；
- 因从非官方渠道下载被篡改的安装包导致的问题。请只从本仓库 Releases 下载，并使用 `SHA256SUMS.txt` 校验。
