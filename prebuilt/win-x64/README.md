# 预编译程序（1.6.5）

本目录是免安装版程序，方便没有构建环境的人直接试用。

| 文件 | 说明 |
| --- | --- |
| `PPTService+.exe` | 主程序（托盘），运行后开始放映即出现工具条 |
| `PPTService+.AddIn.dll` | PowerPoint COM 加载项，提供功能区“演示”选项卡 |
| `PPTService+.exe.config` | 运行配置 |
| `Newtonsoft.Json.dll`、`Office.dll`、`Microsoft.Office.Interop.PowerPoint.dll` | 依赖库 |
| `libmypaint-0.dll`、`libglib-2.0-0.dll`、`libgobject-2.0-0.dll`、`libintl-8.dll`、`libiconv-2.dll`、`libcharset-1.dll`、`libjson-c-5.dll`、`libpcre2-8-0.dll`、`libffi-8.dll` | 1.6.4 及更早版本“中/英”笔迹的笔刷引擎；当前版本已改为矢量轮廓，这些文件仍随包附带但不再参与渲染 |
| `*.pdb` | 调试符号，可选 |

## 使用

1. 复制整个目录到固定位置（不要放临时目录）；
2. 双击 `PPTService+.exe`，托盘出现图标；
3. 需要功能区入口时，**在解压目录下**以管理员身份运行（`scripts\register-addin.ps1` 已随包附带）：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "该目录的完整路径"
```

## 说明

- 需要 .NET Framework 4.8（Windows 10 1809 及以上一般已自带）；
- 支持 PowerPoint 2016+ 与 WPS 演示；
- 安装包 `PPTService+.Setup.exe` 约 119 MB（内置 .NET Framework 4.8 离线安装），超过 GitHub 单文件 100 MB 限制，因此只发布在 [Releases](https://github.com/MinylanCocaro/PPTServicePlus/releases/latest)。
