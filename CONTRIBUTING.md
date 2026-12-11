# 贡献指南

感谢你愿意改进 PPTService+。这个项目直接运行在演讲现场，稳定性和“不打断放映”比新功能更重要，请优先修复可复现的问题。

## 开始之前

- 提交较大的功能或交互改动前，先开 Issue 说明场景与方案，避免方向不一致；
- 安全问题请不要公开提交 Issue，按 [SECURITY.md](SECURITY.md) 的方式私下报告；
- 参与本项目即表示同意遵守 [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md)。

## 开发环境

| 依赖 | 说明 |
| --- | --- |
| Windows 10 / 11 | WPF 与 Office COM 只能在 Windows 上运行 |
| Visual Studio 2022 或 .NET SDK 8+ | 解决方案目标框架为 `net48` |
| .NET Framework 4.8 Developer Pack | 或依赖 NuGet 的引用程序集包 |
| PowerPoint 2016+ / WPS 演示 | 手动验证用 |
| NSIS 3.x | 仅构建安装包时需要 |

## 构建与运行

```powershell
dotnet restore PPTService.Next.sln
dotnet build PPTService.Next.sln -c Release
```

产物在 `src\PPTService.Next.Overlay\bin\Release\`。开发时建议使用 `scripts\register-addin.ps1` 注册加载项：

```powershell
# 以管理员身份运行
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "D:\path\to\dist"
```

注册后启动 PowerPoint，功能区会出现“演示”选项卡。修改代码后需要重新编译、覆盖 `dist` 文件，并重启 PowerPoint 与托盘进程。

完整的打包步骤见 [docs/BUILD.md](docs/BUILD.md)。

## 分支与提交

- 从 `main` 切出 `fix/<简短描述>` 或 `feat/<简短描述>`；
- 一个 PR 只做一件事，避免把格式化、重命名和功能混在一起；
- 提交信息建议使用：

```
fix(ink): 修复快速短笔画丢失采样点
feat(toolbar): 支持自定义画笔粗细
docs: 补充 WPS 排障说明
```

- 提交前请确认没有把 `bin/`、`obj/`、`dist/`、`installer/staging/`、`release/`、`installer/runtime/*.exe` 加入版本库。

## 代码风格

- C# 使用 4 空格缩进，文件编码 UTF-8；
- 保持现有命名空间与项目结构，不为了改名做大规模重构；
- UI 事件处理集中在 `InkOverlayWindow` / `ToolbarWindow` / `StageWindow`，新增窗口请继承 `OverlayWindowBase`；
- WPF 窗口默认 `ShowActivated=false`、`Topmost=true`，不要抢放映窗口焦点；
- COM 调用必须留在 STA/UI 线程，不要为了“异步”把 PowerPoint COM 调到后台线程；
- 注释只解释“为什么”，不要复述代码。

## 手动测试清单

提交 PR 前至少验证：

- [ ] PowerPoint 2016/365 能加载“演示”选项卡；
- [ ] 开始放映后工具条出现，退出放映后消失；
- [ ] 画笔、荧光笔、橡皮、颜色、粗细可用；
- [ ] 大角度 C/G、快速逗号、长笔画都正常显示；
- [ ] 撤销/重做/清空/PNG 导出正常；
- [ ] 白板与当前页批注互不覆盖，重新打开演示文稿后仍在；
- [ ] 翻页胶囊与键盘翻页正常，加载期间连续点击不丢页；
- [ ] 三指触摸进入橡皮，两指不误触；
- [ ] 防误触开启后无法点击放映画面，但托盘可关闭；
- [ ] 100% 与 150% DPI、多显示器移动放映窗口后位置正确；
- [ ] 安装包覆盖升级后旧 `PPTService.Next` 目录与启动项被清理。

## Pull Request

请使用 [PR 模板](.github/PULL_REQUEST_TEMPLATE.md)，并说明：

1. 问题现象与复现步骤；
2. 修改思路；
3. 手动测试环境（Windows 版本、Office/WPS 版本、DPI、输入方式）；
4. 是否影响已有批注数据或安装升级路径。

## 发布

维护者发布流程见 [docs/PUBLISHING.md](docs/PUBLISHING.md)。
