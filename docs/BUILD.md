# 构建与打包

## 1. 环境要求

| 依赖 | 版本 / 说明 |
| --- | --- |
| Windows | Windows 10 / 11（运行与调试 WPF/COM 必需） |
| .NET SDK | 8.0 或更高（用于编译 `net48` 项目） |
| .NET Framework | 4.8 Developer Pack，或依赖已声明的 `Microsoft.NETFramework.ReferenceAssemblies` NuGet 包 |
| NSIS | 3.x，仅构建安装包时需要 |
| PowerShell | 5.1+ / 7.x，执行构建与注册脚本 |
| Office / WPS | 手动测试用，不是编译依赖 |

> 在 Linux/macOS 上可以用 `EnableWindowsTargeting` 交叉编译出 DLL/EXE，但无法运行与调试。

## 2. 编译

```powershell
dotnet restore PPTService.Next.sln
dotnet build PPTService.Next.sln -c Release
```

Linux / macOS：

```bash
dotnet restore PPTService.Next.sln -p:EnableWindowsTargeting=true
dotnet build PPTService.Next.sln -c Release --no-restore -p:EnableWindowsTargeting=true
```

产物：

```
src/PPTService.Next.Overlay/bin/Release/PPTService+.exe
src/PPTService.Next.AddIn/bin/Release/PPTService+.AddIn.dll
```

## 3. 组装 dist

`scripts/build.ps1` 会编译解决方案、复制主程序与加载项到 `dist\`，并同步到 `installer\staging\`：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\build.ps1
powershell -ExecutionPolicy Bypass -File scripts\verify.ps1
```

`verify.ps1` 检查：

- 关键文件是否齐全；
- Overlay / AddIn / 安装脚本的版本号是否一致；
- 两个项目是否都目标 `net48`；
- 是否误引入了已删除的白板窗口。

## 4. 构建安装包

### 4.1 准备 .NET Framework 4.8 离线安装包

从 Microsoft 官方下载：

- 文件名：`NDP48-x86-x64-AllOS-ENU.exe`
- 放到：`installer/runtime/NDP48-x86-x64-AllOS-ENU.exe`

该文件体积较大，已在 `.gitignore` 中排除，不纳入仓库。

### 4.2 生成安装包

```powershell
makensis installer\PPTService.Next.nsi
```

输出：`release\PPTService+.Setup.exe`

安装脚本会：

1. 检查 PowerPoint / WPS 是否仍在运行；
2. 结束旧版与当前版本进程；
3. 清理旧 `PPTService.Next` 安装目录、卸载项、开机启动值与 COM 注册；
4. 复制 `installer\staging\*` 到 `%ProgramFiles%\PPTService+`；
5. 如未安装 .NET Framework 4.8，静默安装内置运行时；
6. 用 32/64 位 `RegAsm /codebase` 注册加载项；
7. 写入卸载信息与可选开机启动项。

> NSIS 可能提示 `warning 8021: 'SetCompress off' encountered`，这是脚本中的压缩设置提示，不影响安装包生成。

## 5. 生成便携包

```powershell
Compress-Archive -Path dist\* -DestinationPath release\PPTService+.Portable.zip -Force
```

Linux：

```bash
cd dist && zip -9 ../release/PPTService+.Portable.zip *
```

便携包解压后直接运行 `PPTService+.exe`。若需要 PowerPoint 功能区入口，以管理员身份运行：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "解压目录"
```

## 6. 版本号更新

发布前同步以下位置（`scripts/verify.ps1` 会校验一致性）：

| 文件 | 字段 |
| --- | --- |
| `src/PPTService.Next.Overlay/PPTService.Next.Overlay.csproj` | `<Version>` |
| `src/PPTService.Next.AddIn/Properties/AssemblyInfo.cs` | `AssemblyVersion` / `AssemblyFileVersion` |
| `installer/PPTService.Next.nsi` | `VIProductVersion`、`FileVersion`、`DisplayVersion` |
| `CHANGELOG.md` | 新增版本段落 |

版本号建议遵循语义化版本：`主版本.次版本.修订号`，安装包使用四段式 `1.6.0.0`。

## 7. 本地调试

1. 运行 `scripts/build.ps1` 生成 `dist`；
2. 关闭 PowerPoint；
3. 以管理员身份注册：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "<仓库>\dist"
```

4. 启动 `dist\PPTService+.exe`（或等待加载项自动启动）；
5. 打开 PowerPoint 放映验证；
6. 调试结束后撤销注册：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\uninstall.ps1 -InstallDir "<仓库>\dist"
```

日志位于 `%LOCALAPPDATA%\PPTService.Next\logs\`。

## 8. 常见构建错误

| 错误 | 处理 |
| --- | --- |
| `MSB3644: 找不到 .NETFramework,Version=v4.8 的引用程序集` | 安装 .NET Framework 4.8 Developer Pack，或确认 NuGet 已还原 `Microsoft.NETFramework.ReferenceAssemblies` |
| `NETSDK1100: To build a project targeting Windows on this operating system...` | 加 `-p:EnableWindowsTargeting=true` |
| `makensis: command not found` | 安装 NSIS 3.x 并加入 PATH |
| 安装包提示缺少 `NDP48-...exe` | 按 4.1 下载并放入 `installer/runtime/` |
| 覆盖安装时报文件被占用 | 先关闭 PowerPoint / WPS；安装脚本也会主动结束旧进程 |
| `RegAsm` 注册失败 | 确认以管理员运行，且 `%WINDIR%\Microsoft.NET\Framework(64)\v4.0.30319\RegAsm.exe` 存在 |

## 9. 持续集成

`.github/workflows/build.yml` 在 `windows-latest` 上执行：

1. `dotnet restore`
2. `scripts/build.ps1`
3. `scripts/verify.ps1`
4. 上传 `dist` 作为构建产物

安装包与便携包在本地或发布流程中生成，见 [PUBLISHING.md](PUBLISHING.md)。
