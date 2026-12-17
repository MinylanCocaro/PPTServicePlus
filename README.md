<p align="center">
  <img src="docs/images/banner.svg" alt="PPTService+ — PowerPoint / WPS 演示批注与放映辅助工具" width="100%">
</p>

<h1 align="center">PPTService+</h1>

<p align="center">
  给 PowerPoint 和 WPS 演示用的放映辅助工具。开始放映后自动出现一条悬浮工具条，手绘批注、白板、幻灯片总览、翻页、防误触、三指橡皮都在上面。
</p>

<p align="center">
  <a href="LICENSE"><img alt="License: GPL-3.0" src="https://img.shields.io/badge/license-GPL--3.0-blue.svg"></a>
  <a href="https://github.com/MinylanCocaro/PPTServicePlus/actions/workflows/build.yml"><img alt="Build" src="https://github.com/MinylanCocaro/PPTServicePlus/actions/workflows/build.yml/badge.svg"></a>
  <img alt="Platform" src="https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0078D4.svg">
  <img alt=".NET Framework" src="https://img.shields.io/badge/.NET%20Framework-4.8-512BD4.svg">
  <img alt="PowerPoint" src="https://img.shields.io/badge/PowerPoint-2016%2B-D24726.svg">
  <img alt="WPS" src="https://img.shields.io/badge/WPS-演示-FF6A00.svg">
</p>

> 当前版本 **2.0.0**。对外名称、进程名和安装目录都是 `PPTService+`；源码目录、命名空间和本地数据目录仍沿用早期的 `PPTService.Next`，这样老用户已有的安装和批注不会因为改名而丢失。

> **直接下载**：[Releases](https://github.com/MinylanCocaro/PPTServicePlus/releases/latest) 里有安装包和便携版；不打算构建的话，仓库里的 [prebuilt/win-x64](prebuilt/win-x64) 就是能直接运行的程序。

> **维护说明**：个人业余时间维护。如果之后工作生活有变动，更新可能会停，这里先说声抱歉。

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

PowerPoint 自带的墨迹在放映时能干的事不多：笔迹偏“电子线”，大的转折容易断角或者缺一块；白板、总览、防误触这些现场真用得上的功能，又都散在菜单里，讲课时来回点很打断节奏。

PPTService+ 把常用操作收进一条跟着放映出现的悬浮工具条，笔迹渲染整个重写了，分成两套风格：

- **“中”**：偏毛笔。用 [perfect-freehand](https://github.com/steveruizok/perfect-freehand) 的轮廓算法填充闭合轮廓，不走 WPF 原生 `Stroke`，C、G 这类大角度转折不会断角，起笔收笔带笔锋。
- **“中/英”**：偏硬笔。同一套 perfect-freehand 轮廓，起收笔只留一点笔尖（有最小半径，不会收成针尖），直角和折角做斜接补角；粗细跟着书写速度分慢、中、快三档（约 82% / 60% / 40%），换档按走过的距离过渡，不会突然粗一截。触摸屏压感笔只做小幅修正（最细 75%），提笔时压力骤降也不会把收笔压尖。
- 荧光笔始终等宽、半透明、没有笔锋。
- 屏幕上看见的、落笔后重绘的、导出 PNG 的，用的是同一套渲染，所见即所得。

## 功能特性

| 模块 | 能力 |
| --- | --- |
| 手绘批注 | 画笔、荧光笔、橡皮，7 色，细 / 中 / 粗预设与旁边的圆点共用一个滑杆面板（1–40px，可 `−` / `+` 或拖动），撤销 / 重做、清空、导出 PNG |
| 笔迹风格 | “更多”面板里切换“中 / 中/英”：一套毛笔笔锋、一套硬笔尖；都走 perfect-freehand 闭合轮廓，大角度不断角，“中/英”再按速度分三档改粗细 |
| 白板 | 在当前页上盖一层白板，不切幻灯片；白板和幻灯片批注分开保存 |
| 幻灯片总览 | 缩略图总览，点缩略图直接跳页；缩略图按需缓存 |
| 翻页 | 屏幕底部左右各一个翻页胶囊，另配快捷键；页面还在加载时到达的翻页不会丢 |
| 防误触 | 挡住对放映画面的点击和触摸，讲课时不容易点错；本工具自己的翻页和标注照常可用 |
| 触摸橡皮 | 三根手指同时按下进入橡皮，避开两指误触；手掌大面积压下也能触发；手指全部抬起才退出 |
| 双宿主 | PowerPoint COM 加载项（“演示”选项卡）+ WPS 演示（托盘常驻，自动识别） |
| 本地优先 | 不联网、没有遥测；批注、白板、设置、日志全部留在本机 |
| 安装升级 | 安装包内置 .NET Framework 4.8 离线安装；升级时会清掉旧的 `PPTService.Next` 安装和开机启动项 |

## 界面与架构

进程和窗口的分工大致是这样，更完整的进程模型、窗口层级、COM 线程模型和笔迹管线见 [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)。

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

## 快速开始

### 方式一：安装包（推荐）

从 [Releases](https://github.com/MinylanCocaro/PPTServicePlus/releases/latest) 下载 `PPTService+.Setup.exe`，然后：

1. 先把打开着的 PowerPoint / WPS 文稿全部关掉；
2. 运行 `PPTService+.Setup.exe`；
3. 按向导装到 `%ProgramFiles%\PPTService+`，安装包会自动检测并安装 .NET Framework 4.8；
4. 装完会自动打开安装目录，双击里面的 `PPTService+.exe` 启动托盘程序；
5. 打开 PowerPoint，功能区会多出一个“演示”选项卡；开始放映，工具条自己就出来了。

安装包会同时注册 32 / 64 位 COM 加载项、写入开机启动项（可选组件），升级时顺手清理旧的 `PPTService.Next` 目录和启动项。

### 方式二：便携版

1. 下载并解压 `PPTService+.zip`（或者直接用仓库里的 [prebuilt/win-x64](prebuilt/win-x64)），放到一个固定位置，别放临时目录。目录里应当有 `PPTService+.exe`、`PPTService+.AddIn.dll`、`scripts\` 文件夹，以及随包附带的 9 个 libmypaint 运行库 DLL（1.6.4 及更早版本用它渲染“中/英”笔迹，现在已改成矢量轮廓，不再加载，但目录结构要保持原样）；
2. 直接运行 `PPTService+.exe`，托盘里会出现图标；
3. 想要 PowerPoint 功能区入口，就以管理员身份打开 PowerShell，在解压目录下执行：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "解压目录的完整路径"
```

> WPS 演示不需要注册加载项，托盘程序开着就行。

### 方式三：从源码构建

```powershell
git clone https://github.com/MinylanCocaro/PPTServicePlus.git
cd PPTServicePlus
powershell -ExecutionPolicy Bypass -File scripts\build.ps1
powershell -ExecutionPolicy Bypass -File scripts\verify.ps1
```

产物在 `dist\`。安装包怎么打、版本号要改哪几处，见 [docs/BUILD.md](docs/BUILD.md)。

## 使用指南

完整说明见 [docs/USAGE.md](docs/USAGE.md)，这里只挑最常用的部分。

### 放映工具条

开始放映后，屏幕底部会出现工具条：

- **选择模式**：把鼠标交还给 PowerPoint，单击就是播放动画 / 下一页；
- **标注**：打开批注层（画笔、荧光笔、橡皮、颜色、粗细、撤销、导出）；
- **白板**：在当前页上盖一层白板，不切幻灯片；
- **总览**：缩略图总览，点一下跳过去；
- **更多**：切到放映软件自带的笔 / 橡皮；
- **防误触**：挡住对放映画面的点击和触摸；
- **退出放映**：结束当前放映。

### 批注工具条

打开“标注”后，底部换成批注工具条：

- 鼠标模式、画笔、荧光笔、橡皮、橡皮大小；
- 白板切换、7 色调色板；
- 细 / 中 / 粗（4 / 9 / 16px）预设：单击就套用这一档，同时弹出同一个自定义面板（1–40px），可以接着 `−` / `+` 或者拖滑杆；旁边的圆点直接打开面板；
- 撤销、重做、清空、关闭批注；
- “更多 ⋯”面板里切换笔迹风格（`中` / `中/英`），也能把本页存成 PNG；面板底部有一行引擎诊断，写明当前风格实际用的渲染引擎；
- 页码显示（翻页胶囊在屏幕底部左右两侧）。

### 手势与快捷键

| 操作 | 效果 |
| --- | --- |
| 三指同时触摸 | 进入触摸橡皮（手指全部松开后退出） |
| 大面积压掌（≥55 DIP） | 进入触摸橡皮 |
| `Ctrl` + `Z` | 撤销 |
| `Ctrl` + `Y` | 重做 |
| `Esc` | 先关粗细弹层；再按一次关闭批注层 |
| `←` / `PageUp` / `Backspace` | 上一页 |
| `→` / `PageDown` / `Space` / `Enter` | 下一页 |
| 画笔 / 橡皮模式下滚轮 | 不翻页，免得批注时误触 |

### 托盘菜单

- 显示工具条
- 打开白板
- 幻灯片总览
- 防误触（逃生开关：防误触层盖住画面时也能从托盘关掉）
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

- `DeckKey` 只由演示文稿路径决定（没保存过就用文稿名），保存文件、编辑幻灯片都不会丢批注；
- 缩略图用“页数 + 文件修改时间”作缓存戳，幻灯片一改就重新生成；
- 旧版本的键目录会在第一次放映时自动迁移过来；
- 目录名保留 `PPTService.Next` 是为了不丢已有批注；卸载程序不会删这些数据。

## 兼容性

| 项目 | 支持范围 |
| --- | --- |
| 操作系统 | Windows 10 / 11（x64 / x86） |
| 运行时 | .NET Framework 4.8（安装包自动安装） |
| PowerPoint | 2016 / 2019 / 2021 / Microsoft 365，32 位与 64 位 |
| WPS | WPS Office 演示（靠托盘常驻识别放映窗口） |
| 显示 | 单屏 / 多屏、100%–200% DPI，放映窗口移动后自动跟随 |

> WPS 没有可靠的 COM 加载项注册方式，所以 WPS 场景靠开机启动的托盘进程；PowerPoint 两种入口都能用。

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
├─ runtime/mypaint-x64/            libmypaint 运行库（历史版本使用，构建时仍会复制）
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

详细步骤、版本号要改的地方、常见报错，见 [docs/BUILD.md](docs/BUILD.md)。

最短的一条路：

```powershell
dotnet restore PPTService.Next.sln
dotnet build PPTService.Next.sln -c Release
powershell -ExecutionPolicy Bypass -File scripts\build.ps1
```

打安装包需要 NSIS 3.x，并先把 .NET 4.8 离线安装包放进 `installer\runtime\`：

```powershell
makensis installer\PPTService.Next.nsi
```

输出：

- `release\PPTService+.Setup.exe`
- `release\PPTService+.zip`

## 常见问题

比较常见的是这几种：

- 加载项不出现，或者被 Office 禁用了；
- 放映时工具条不出现；
- 批注不显示，或者翻页没反应；
- 安装时提示文件被占用；
- 日志在哪、怎么重置设置。

先看 [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md)。提 Issue 时请附上 Windows 版本、Office / WPS 版本、安装方式，以及 `%LOCALAPPDATA%\PPTService.Next\logs\` 里对应的日志。

## 隐私说明

- 不发任何网络请求，没有遥测、统计和账号系统；
- 批注、白板、缩略图、设置、日志只写本机 `%LOCALAPPDATA%`；
- 只有你自己导出 PNG 时，才会写到你选的位置。

## 贡献

欢迎提 Issue 和 Pull Request。动手之前先看一下：

- [CONTRIBUTING.md](CONTRIBUTING.md)
- [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md)
- [SECURITY.md](SECURITY.md)

## 许可证与第三方组件

本项目以 **GNU General Public License v3.0** 发布，完整文本见 [LICENSE](LICENSE)。

Copyright (C) 2026 PPTService+ Contributors.

第三方组件和它们的许可证见 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)，主要有：

- [perfect-freehand](https://github.com/steveruizok/perfect-freehand)（MIT）——笔迹轮廓算法；
- [libmypaint](https://github.com/mypaint/libmypaint)（ISC）——1.6.4 及更早版本“中/英”笔迹的笔刷引擎；现在笔迹改成了矢量轮廓，9 个运行库 DLL 仍随包附带（其中 GLib 系列为 LGPL-2.1+）；
- [Newtonsoft.Json](https://www.newtonsoft.com/json)（MIT）——设置持久化；
- Microsoft Office Primary Interop Assemblies——Office 互操作，遵循 Microsoft 的授权条款，不属于 GPL 范围；
- .NET Framework 4.8 离线安装包——Microsoft 可再发行组件，不纳入本仓库。

## 致谢

- [perfect-freehand](https://github.com/steveruizok/perfect-freehand)：优雅的自由手绘轮廓算法；
- [libmypaint](https://github.com/mypaint/libmypaint)：成熟的笔刷引擎，早期为“中/英”提供了硬笔尖和随速度变化的宽度；
- [Ink-Canvas](https://github.com/WXRIW/Ink-Canvas)：早期批注交互的参考项目（GPL-3.0）；
- 所有提过 Issue、帮忙在真机上试效果、一起测试的老师和同学。
