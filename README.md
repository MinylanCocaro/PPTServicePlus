<p align="center">
  <img src="docs/images/banner.svg" alt="PPTService+ — PowerPoint / WPS 演示批注与放映辅助工具" width="100%">
</p>

<h1 align="center">PPTService+</h1>

<p align="center">
  Windows 下用于 PowerPoint / WPS 演示的放映辅助工具：开始放映后自动出现悬浮工具条，支持手绘批注、白板、幻灯片总览、翻页、防误触与三指橡皮。
</p>

<p align="center">
  <a href="LICENSE"><img alt="License: GPL-3.0" src="https://img.shields.io/badge/license-GPL--3.0-blue.svg"></a>
  <a href="https://github.com/MinylanCocaro/PPTServicePlus/actions/workflows/build.yml"><img alt="Build" src="https://github.com/MinylanCocaro/PPTServicePlus/actions/workflows/build.yml/badge.svg"></a>
  <img alt="Platform" src="https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0078D4.svg">
  <img alt=".NET Framework" src="https://img.shields.io/badge/.NET%20Framework-4.8-512BD4.svg">
  <img alt="PowerPoint" src="https://img.shields.io/badge/PowerPoint-2016%2B-D24726.svg">
  <img alt="WPS" src="https://img.shields.io/badge/WPS-演示-FF6A00.svg">
</p>

> 当前版本 **2.0.0**。对外名称、进程名与安装目录均为 `PPTService+`；源码目录、命名空间与本地数据目录沿用早期的 `PPTService.Next`，用于兼容已有安装与批注数据。

> **直接下载**：安装包与便携版见 [Releases](https://github.com/MinylanCocaro/PPTServicePlus/releases/latest)；不想构建的话，仓库内 [prebuilt/win-x64](prebuilt/win-x64) 已放好可直接运行的程序。

> **维护说明**：本项目由个人在业余时间维护。如遇特殊情况，受开发者时间所限，后续可能无法继续更新，敬请谅解。

## 目录

- [为什么是 PPTService+](#为什么是-pptservice)
- [功能特性](#功能特性)
- [界面与架构](#界面与架构)
- [快速开始](#快速开始)
- [使用指南](#使用指南)
- [批注数据在哪里](#批注数据在哪里)
- [兼容性](#兼容性)
- [项目结构](#项目结构)
- [构建与打包](#构建与打包)
- [常见问题](#常见问题)
- [隐私说明](#隐私说明)
- [贡献](#贡献)
- [许可证与第三方组件](#许可证与第三方组件)
- [致谢](#致谢)

## 为什么是 PPTService+

PowerPoint 自带的墨迹在放映模式下功能有限：笔迹风格偏“电子线”，大角度转折容易出现折线/缺口，白板、总览、防误触这些演示现场常用的能力也需要来回切换菜单。

PPTService+ 把常用操作收敛到一条随放映出现的悬浮工具条上，笔迹渲染也重写过，提供两套笔迹风格：

- “中”：用 [perfect-freehand](https://github.com/steveruizok/perfect-freehand) 的轮廓算法做**闭合轮廓填充**，不经过 WPF 原生 `Stroke` 的节点渲染，大角度 C/G/折笔不会断角；起收笔有明显的毛笔笔锋；
- “中/英”：同样走 perfect-freehand 轮廓，按硬笔调参——起收笔只留轻微笔尖（保留最小半径，不会收成尖锋）、直角/折角做斜接补角，并按书写速度自动分慢 / 中 / 快三档改粗细（约 82% / 60% / 40%）；触摸屏压感笔只做轻微修正（最细 75%），提笔压力下降不会把收笔压尖；
- 荧光笔保持等宽、半透明、无笔锋；
- 屏幕显示、落笔重绘与 PNG 导出走同一套渲染，导出效果和看到的一致。

## 功能特性

| 模块 | 能力 |
| --- | --- |
| 手绘批注 | 画笔、荧光笔、橡皮、颜色面板、细/中/粗预设与圆点共用一个滑杆面板（1–40px，可 ± 或拖动）、撤销/重做、清空、PNG 导出 |
| 笔迹风格 | “更多”里切换“中 / 中/英”两套笔迹：“中”是毛笔笔锋、折角补正；“中/英”是硬笔尖、轻微笔尖、直角补角，按书写速度自动分慢 / 中 / 快三档改粗细 |
| 完美手绘笔迹 | “中”与“中/英”都走 C# 移植的 perfect-freehand 闭合轮廓：大角度不断角、起收笔笔锋；“中/英”额外按速度三档改宽度，并给笔锋保留最小半径，收笔圆润不扎人 |
| 白板 | 在当前页上覆盖一层白板，不切换幻灯片；白板与幻灯片批注分开保存 |
| 幻灯片总览 | 缩略图总览，点击缩略图直接跳页；缩略图按需缓存 |
| 翻页 | 底部左右翻页胶囊 + 快捷键；加载期间到达的翻页事件不会丢失 |
| 防误触 | 阻断对放映画面的点击/触摸，避免演讲时误触；仍可用本工具翻页、标注 |
| 触摸橡皮 | 同时三根手指进入橡皮，避免两指误触；大面积压掌也可触发；全部手指松开才退出 |
| 双宿主 | PowerPoint COM 加载项（“演示”选项卡）+ WPS 演示（托盘常驻自动识别） |
| 本地优先 | 不联网、无遥测；批注、白板、设置、日志全部保存在本机 |
| 安装升级 | 安装包内置 .NET Framework 4.8 离线安装；升级时自动清理旧的 `PPTService.Next` 安装与开机启动项 |

## 界面与架构

```mermaid
flowchart LR
    subgraph Office["PowerPoint / WPS"]
        A[PowerPoint COM 加载项<br/>或 WPS 托盘启动]
    end

    A -->|命名管道<br/>show / whiteboard / overview / hide| B[PPTService+ Overlay<br/>WPF 托盘进程]

    B --> C[ToolbarWindow<br/>放映工具条]
    B --> D[StageWindow<br/>全屏覆盖层宿主]
    B --> G[PageNavWindow<br/>左右翻页胶囊]
    B --> H[GuardWindow<br/>防误触层]

    D --> E[InkOverlayWindow<br/>批注 / 白板]
    D --> F[OverviewWindow<br/>缩略图总览]

    E --> I[PerfectFreehand<br/>“中”：矢量轮廓 + 毛笔笔锋]
    E --> K[PerfectFreehand + InkStrokeStyle<br/>“中/英”：矢量轮廓 + 速度三档宽度]
    E --> J[(%LOCALAPPDATA%\\PPTService.Next)]
    F --> J
```

更完整的进程模型、窗口层级、COM 线程模型与笔迹管线见 [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)。

## 快速开始

### 方式一：安装包（推荐）

从 [Releases](https://github.com/MinylanCocaro/PPTServicePlus/releases/latest) 下载 `PPTService+.Setup.exe`，然后：

1. 关闭所有 PowerPoint / WPS 演示文稿；
2. 运行 `PPTService+.Setup.exe`；
3. 按向导安装到 `%ProgramFiles%\PPTService+`（安装包会自动检测并安装 .NET Framework 4.8）；
4. 安装完成后会自动打开安装目录，双击其中的 `PPTService+.exe` 启动托盘程序；
5. 打开 PowerPoint，功能区会出现“演示”选项卡；开始放映后工具条自动出现。

安装包会同时注册 32/64 位 COM 加载项、写入开机启动项（可选组件），并在升级时清理旧的 `PPTService.Next` 安装目录与启动项。

### 方式二：便携版

1. 下载并解压 `PPTService+.zip`（或复制仓库内 [prebuilt/win-x64](prebuilt/win-x64)）到固定位置（不要放在临时目录），目录里应能看到 `PPTService+.exe`、`PPTService+.AddIn.dll`、`scripts\` 文件夹，以及随包附带的 9 个 libmypaint 运行库 DLL（1.6.4 及更早版本用于“中/英”笔迹，当前版本已改为矢量轮廓，不再参与渲染）；
2. 直接运行 `PPTService+.exe`，托盘会出现图标；
3. 若需要 PowerPoint 功能区入口，以管理员身份打开 PowerShell，在解压目录下运行：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "解压目录的完整路径"
```

> WPS 演示不依赖加载项注册，保持托盘程序运行即可。

### 方式三：从源码构建

```powershell
git clone https://github.com/MinylanCocaro/PPTServicePlus.git
cd PPTServicePlus
powershell -ExecutionPolicy Bypass -File scripts\build.ps1
powershell -ExecutionPolicy Bypass -File scripts\verify.ps1
```

构建产物在 `dist\`。安装包与发布流程见 [docs/BUILD.md](docs/BUILD.md)。

## 使用指南

完整说明见 [docs/USAGE.md](docs/USAGE.md)，这里是最常用的部分。

### 放映工具条

开始放映后，屏幕底部会出现工具条：

- **选择模式**：把鼠标交还给 PowerPoint，单击即可播放动画/下一页；
- **标注**：打开批注层（画笔、荧光笔、橡皮、颜色、粗细、撤销、导出）；
- **白板**：在当前页上盖一层白板，不切换幻灯片；
- **总览**：缩略图总览并跳页；
- **更多**：切换到放映软件的原生笔 / 橡皮；
- **防误触**：阻断对放映画面的点击/触摸；
- **退出放映**：结束当前放映。

### 批注工具条

打开“标注”后，底部会出现批注工具条：

- 鼠标模式、画笔、荧光笔、橡皮、橡皮大小；
- 白板切换、7 色调色板；
- 细 / 中 / 粗（4 / 9 / 16px）预设：单击即套用该档，并弹出同一个自定义大小面板（1–40px），面板里可继续 `−` / `+` 或拖动滑杆；旁边的圆点按钮直接打开面板；
- 撤销、重做、清空、关闭批注；
- “更多 ⋯”面板里切换笔迹风格（`中` / `中/英`），并可把本页保存为 PNG；面板底部有一行引擎诊断，说明当前风格实际用的渲染引擎；
- 页码显示（翻页胶囊位于屏幕底部左右两侧）。

### 手势与快捷键

| 操作 | 效果 |
| --- | --- |
| 三指同时触摸 | 进入触摸橡皮（全部手指松开后退出） |
| 大面积压掌（≥55 DIP） | 进入触摸橡皮 |
| `Ctrl` + `Z` | 撤销 |
| `Ctrl` + `Y` | 重做 |
| `Esc` | 优先关闭粗细弹层；再次按下关闭批注层 |
| `←` / `PageUp` / `Backspace` | 上一页 |
| `→` / `PageDown` / `Space` / `Enter` | 下一页 |
| 画笔/橡皮模式下滚轮 | 不翻页，避免批注时误触 |

### 托盘菜单

- 显示工具条
- 打开白板
- 幻灯片总览
- 防误触（逃生开关：即使防误触层盖住画面也能从托盘关闭）
- 退出放映
- 退出程序

## 批注数据在哪里

所有数据都在本机：

```
%LOCALAPPDATA%\PPTService.Next\
├─ annotations\v2\<DeckKey>\slide-N.isf   幻灯片批注
├─ whiteboards\v2\<DeckKey>\board-N.isf  白板
├─ cache\<DeckKey>\<Stamp>\              总览缩略图
├─ settings.json                         画笔颜色、粗细等设置
└─ logs\                                 运行日志
```

- `DeckKey` 只由演示文稿路径决定（未保存时使用文稿名），保存或编辑幻灯片不会丢失批注；
- 缩略图使用“页数 + 文件修改时间”的缓存戳，幻灯片变化后自动重新生成；
- 旧版本的键目录会在首次放映时自动迁移；
- 目录名沿用 `PPTService.Next` 是为了不丢已有批注；卸载程序不会删除这些数据。

## 兼容性

| 项目 | 支持范围 |
| --- | --- |
| 操作系统 | Windows 10 / 11（x64 / x86） |
| 运行时 | .NET Framework 4.8（安装包自动安装） |
| PowerPoint | 2016 / 2019 / 2021 / Microsoft 365，32 位与 64 位 |
| WPS | WPS Office 演示（通过托盘常驻识别放映窗口） |
| 显示 | 单屏 / 多屏、100%–200% DPI、放映窗口移动后自动跟随 |

> 说明：WPS 没有可靠的 COM 加载项注册方式，因此 WPS 场景依赖开机启动的托盘进程；PowerPoint 场景两种入口都可用。

## 项目结构

```
.
├─ assets/                         应用图标
├─ docs/                           架构、构建、使用、排障、发布文档
├─ installer/
│  ├─ PPTService.Next.nsi          NSIS 安装脚本
│  ├─ runtime/                     .NET 4.8 离线安装包（不入库）
│  └─ staging/                     安装包暂存目录（构建生成）
├─ prebuilt/win-x64/               便携版目录（含随包附带的 libmypaint 运行库）
├─ runtime/mypaint-x64/            libmypaint 运行库（历史版本使用，仍随构建复制）
├─ scripts/
│  ├─ build.ps1                    构建并组装 dist / staging
│  ├─ register-addin.ps1           开发环境注册加载项
│  ├─ uninstall.ps1                撤销注册与开机启动
│  └─ verify.ps1                   文件与版本号一致性检查
├─ src/
│  ├─ PPTService.Next.AddIn/       PowerPoint COM 加载项（net48）
│  └─ PPTService.Next.Overlay/     WPF 悬浮层与托盘（net48）
├─ third_party/Office/             Office PIA（构建/运行依赖）
├─ PPTService.Next.sln
├─ CHANGELOG.md
├─ THIRD-PARTY-NOTICES.md
├─ LICENSE                         GPL-3.0
└─ README.md
```

## 构建与打包

详细步骤、版本号更新位置与常见报错见 [docs/BUILD.md](docs/BUILD.md)。

最短路径：

```powershell
dotnet restore PPTService.Next.sln
dotnet build PPTService.Next.sln -c Release
powershell -ExecutionPolicy Bypass -File scripts\build.ps1
```

生成安装包（需要 NSIS 3.x，并把 .NET 4.8 离线安装包放到 `installer\runtime\`）：

```powershell
makensis installer\PPTService.Next.nsi
```

输出：

- `release\PPTService+.Setup.exe`
- `release\PPTService+.zip`

## 常见问题

- 加载项不出现 / 被 Office 禁用；
- 放映时工具条不出现；
- 批注不显示或翻页没反应；
- 安装时提示文件被占用；
- 日志在哪里、如何重置设置。

请先查看 [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md)。提交 Issue 时请附上 Windows 版本、Office/WPS 版本、安装方式与 `%LOCALAPPDATA%\PPTService.Next\logs\` 中的相关日志。

## 隐私说明

- 不发送任何网络请求，不包含遥测、统计或账号系统；
- 批注、白板、缩略图、设置与日志只写入本机 `%LOCALAPPDATA%`；
- 只有在你主动导出 PNG 时才会写入你选择的文件位置。

## 贡献

欢迎提交 Issue 与 Pull Request。开始之前请阅读：

- [CONTRIBUTING.md](CONTRIBUTING.md)
- [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md)
- [SECURITY.md](SECURITY.md)

## 许可证与第三方组件

本项目以 **GNU General Public License v3.0** 发布，完整文本见 [LICENSE](LICENSE)。

Copyright (C) 2026 PPTService+ Contributors.

第三方组件及其许可证见 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)，主要包括：

- [perfect-freehand](https://github.com/steveruizok/perfect-freehand)（MIT）——笔迹轮廓算法；
- [libmypaint](https://github.com/mypaint/libmypaint)（ISC）——1.6.4 及更早版本“中/英”笔迹的笔刷引擎，当前版本仍随包附带 9 个运行库 DLL（其中 GLib 系列为 LGPL-2.1+），笔迹本身已改为矢量轮廓；
- [Newtonsoft.Json](https://www.newtonsoft.com/json)（MIT）——设置持久化；
- Microsoft Office Primary Interop Assemblies —— Office 互操作，遵循 Microsoft 的授权条款，不属于 GPL 范围；
- .NET Framework 4.8 离线安装包 —— Microsoft 可再发行组件，不纳入本仓库。

## 致谢

- [perfect-freehand](https://github.com/steveruizok/perfect-freehand)：优雅的自由手绘轮廓算法；
- [libmypaint](https://github.com/mypaint/libmypaint)：成熟的笔刷引擎，早期为“中/英”提供了硬笔尖与速度变化的宽度；
- [Ink-Canvas](https://github.com/WXRIW/Ink-Canvas)：早期批注交互的参考项目（GPL-3.0）；
- 所有提交 Issue、反馈实机效果与帮忙测试的老师与同学。
