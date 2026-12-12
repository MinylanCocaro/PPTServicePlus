# 架构说明

本文说明 PPTService+ 的进程模型、窗口层级、输入与笔迹管线、数据存储和安装注册方式，方便定位问题和二次开发。

## 1. 进程与通信

```mermaid
flowchart LR
    subgraph PPT["PowerPoint 进程（STA）"]
        ADDIN["PPTService+.AddIn.dll<br/>COM 加载项"]
    end

    subgraph OVL["PPTService+.exe（WPF，单实例）"]
        PIPE["PipeServer<br/>本机命名管道"]
        CTRL["AppController"]
        SESSION["PowerPointSession<br/>COM 会话"]
        UI["Toolbar / Stage / PageNav / Guard"]
    end

    ADDIN -- "show / hide / whiteboard / overview / exit" --> PIPE
    PIPE --> CTRL
    CTRL --> SESSION
    CTRL --> UI
    SESSION -- "COM（仅 UI 线程）" --> PPT
```

- **加载项进程**：PowerPoint 以 COM 方式在自身进程内加载 `PPTService+.AddIn.dll`。功能区按钮只负责通过命名管道发送命令，不在 PowerPoint 进程里做 UI。
- **Overlay 进程**：`PPTService+.exe` 是单实例 WPF 托盘程序，负责识别放映窗口、显示悬浮 UI、处理笔迹与数据落盘。
- **命名管道**：`PPTService.Next.Overlay.<SessionId>`（沿用旧名）。包含会话 ID，避免多用户/多会话冲突；只监听本机，不开放网络端口。
- **启动方式**：PowerPoint 加载项在需要时启动 Overlay；WPS 场景由开机启动的 Overlay 托盘进程轮询识别放映窗口。
- **单实例**：Overlay 使用互斥体保证只运行一个实例；重复启动会直接退出。

### 命令

| 命令 | 作用 |
| --- | --- |
| `show` | 显示放映工具条并附着到当前放映窗口 |
| `hide` | 隐藏工具条与覆盖层 |
| `whiteboard` | 打开白板 |
| `overview` | 打开幻灯片总览 |
| `exit` | 退出 Overlay |
| `ping` | 探活，不产生 UI 动作 |

## 2. 放映会话识别

`PowerPointSession` 依次尝试以下 ProgID 附着到正在运行的应用：

1. `PowerPoint.Application`
2. `KWPP.Application`（WPS）
3. `wpp.Application`（WPS）

附着后读取：

- `SlideShowWindow` 与 `View.CurrentShowPosition`：当前页与放映状态；
- `SlideShowWindow.HWND`：放映窗口句柄；
- `GetWindowRect`：放映区域（用于把 WPF 窗口精确盖在放映画面上）；
- `Presentation`：演示文稿路径、页数、标题。

`AppController` 每 900ms 做一次状态同步，并额外使用 `SetWinEventHook(EVENT_SYSTEM_FOREGROUND)` 监听前台窗口变化：当 PowerPoint 编辑窗口试图抢到前台时，立即把放映窗口抬回最上层，避免编辑界面闪现。

> 放映窗口被最小化、隐藏或 PowerPoint 漏发 `SlideShowEnd` 时，`AppController` 有对应的兜底清理逻辑。覆盖层打开期间会跳过大部分 COM 查询，避免 PowerPoint 概率性弹回编辑界面。

## 3. 窗口模型

所有悬浮窗口继承 `OverlayWindowBase`：

- `WindowStyle=None`、`AllowsTransparency=true`、`Topmost=true`、`ShowActivated=false`；
- 不抢放映窗口焦点；
- 通过 `AttachTo(ownerHwnd, bounds, fullScreen)` 跟随放映窗口的位置与 DPI。

| 窗口 | 职责 |
| --- | --- |
| `ToolbarWindow` | 底部主工具条；颜色/更多面板；选择模式、标注、白板、总览、防误触、退出 |
| `PageNavWindow` | 左右两个翻页胶囊，与工具条同基线 |
| `StageWindow` | 全屏透明覆盖层，承载批注或总览内容 |
| `InkOverlayWindow` | 批注工具条、颜色面板、粗细弹层、批注画布；**本身不 Show**，其 `Content` 被 `StageWindow` 接管 |
| `OverviewWindow` | 缩略图总览与跳页 |
| `GuardWindow` | 防误触层，插在放映窗口正上方、工具条下方 |

### 为什么 InkOverlayWindow 不显示自己

`StageWindow` 需要在不频繁创建/销毁窗口的前提下切换“批注”和“总览”。`InkOverlayWindow` 只作为内容与逻辑的容器，构造后被 `Detach`，根 Grid 被挂到 `StageWindow.Host` 中。这样：

- 批注状态（当前工具、撤销栈）在打开/关闭覆盖层时得以保留；
- 只有一个全屏窗口参与 z 序与 DPI 处理。

由此带来一个容易踩的坑：**挂在 `InkOverlayWindow` 这个 `Window` 上的鼠标事件永远不会触发**，必须挂到内容根节点 `RootLayer` 上（粗细弹层的自动关闭就是这么修的）。

### z 序

目标层级（从下到上）：

```
放映窗口（topmost）
  └─ GuardWindow（防误触，插在放映窗口上沿）
  └─ StageWindow（批注/总览）
  └─ ToolbarWindow / PageNavWindow（必须始终可用）
```

`EnsureShowOnTop` 只在放映窗口被同进程编辑窗口压住时才调整，并带 300ms 冷却，避免和 PowerPoint 反复抢 z 序造成闪烁。

## 4. 输入与笔迹管线

```mermaid
flowchart LR
    A["鼠标 / 笔 / 触摸<br/>（触摸提升为鼠标）"] --> B["Surface_MouseDown/Move/Up<br/>触屏三指 / 压掌"]
    B --> C["逐帧补采的采样点<br/>位置 + 笔宽编码"]
    C --> D{"当前笔迹风格"}
    D -- "中" --> E["PerfectFreehand<br/>streamline / taper / 圆角补帽"]
    E --> F["StreamGeometry 闭合轮廓"]
    F --> G["InkLayer（Path 填充）"]
    D -- "中/英" --> H["MypaintPainter<br/>libmypaint dab → 2× 位图"]
    H --> I["Image（WriteableBitmap）"]
    C --> J["InkCanvas（透明 Stroke，仅存数据）"]
    F --> K["PNG 导出"]
    I --> K
```

### 4.1 输入采样

- 鼠标 / 触摸按下后开始记录点；
- 系统会合并高速移动的 `MouseMove`，因此绘制期间额外监听 `CompositionTarget.Rendering`，每帧补采一次鼠标位置；
- `MouseUp` 的位置也作为一个采样点，极快的一笔至少保留“按下 + 抬起”两个点；
- 位置重复（<0.25px）直接丢弃，避免零长度线段。

### 4.2 perfect-freehand（矢量，“中”风格）

`Services/PerfectFreehand.cs` 是 [perfect-freehand](https://github.com/steveruizok/perfect-freehand) 的 C# 移植，主要步骤：

1. `GetStrokePoints`：按 `Streamline` 做指数平滑，按速度模拟压力（封顶 0.5，保证慢笔不变粗），并用 `Smoothing` 细分；
2. 短笔（总长度 < 1.5 个笔宽）跳过“丢弃起始一个笔宽”的过滤，避免快速逗号整笔消失；
3. `GetStrokeOutlinePoints`：按 `Thinning` 计算半径，应用起笔/收笔 taper 与圆角尖角补帽，输出左右两侧轮廓点；
4. UI 层把轮廓转换为 `StreamGeometry`，用当前颜色填充。

笔锋参数集中在 `Services/InkStrokeStyle.cs`：

| 参数 | 规则 |
| --- | --- |
| 起笔 taper | ≤12px：`0.06 × 笔宽`；12–20px 平滑增至 `0.14 × 笔宽` |
| 收笔 taper | ≤12px：`0.10 × 笔宽`；12–20px 平滑增至 `0.24 × 笔宽` |
| 起笔曲线 | >12px 使用指数 `0.65`，笔尖更快展开，减少“削尖”感 |
| 荧光笔 | 无 taper、`Thinning=0`、约 `0x88` 透明 |

> 以上参数只作用于“中”风格；“中”不读压感，笔宽字段统一写 `0.5`。荧光笔在两种风格下都走这条矢量路径。

### 4.3 libmypaint（位图，“中/英”风格）

“中/英”不画轮廓，而是把轨迹喂给 libmypaint 笔刷引擎，再由托管代码把每个 dab 光栅化成预乘 BGRA 像素：

| 文件 | 职责 |
| --- | --- |
| `Services/MypaintInterop.cs` | P/Invoke 声明；`MypaintNative.CreateSurface` 在托管内存里填 6 个函数指针，实现 `MyPaintSurface` |
| `Services/MypaintInk.cs` | `MypaintPainter`：建笔刷、喂轨迹、光栅化 dab、按脏区导出裁剪位图 |
| `Services/MypaintInkImage.cs` | 画布级缓冲（1600×900 逻辑、2× 像素）与 `RenderStroke`，实时预览、落笔重绘、导出共用 |

流水线要点：

1. **超采样**：dab 按 `RenderScale = 2` 渲染，界面用 `BitmapScalingMode.HighQuality` 缩小显示，裁剪对齐偶像素，斜线不再有台阶；
2. **抗锯齿**：`DrawDab` 用“像素中心到圆周的距离”算覆盖率，固定 1 像素过渡带（圆内实心、圆周半透明、圆外渐隐）；
3. **并集合成**：重叠 dab 取最大覆盖率而不是 source-over 叠加，不透明笔尖不会出现颗粒或串珠；
4. **补点**：相邻采样点之间按二次贝塞尔过中点补点（约每 1.2px 一个），相邻段切线连续，快速书写时也不会在采样点折一下；
5. **笔宽**：速度三档（慢 / 中 / 快 = 1 : 0.66 : 0.34，带迟滞阈值）逐点编码进 `StylusPoint.PressureFactor`，重绘、导出、重开文件读的是同一份数据；
6. **笔锋**：起笔 `0.6 → 1`（长度 `max(8, 笔宽 × 2.5)`），收笔末段 7~11px 收到 25%，短笔不收锋；
7. **兜底**：DLL 缺失或位数不匹配时 `IsSupported` 为 false，调用方退回 perfect-freehand 轮廓，程序不会崩。

> 两个已验证的坑：`mypaint_brush_stroke_to` 首帧会从 (0,0) 拉一条线，每笔先用零宽在丢弃型表面上预热一次；`OPAQUE_MULTIPLY` 必须设 `1.0`，否则 dab 叠不到全不透明。

### 4.4 InkCanvas 的角色

`InkCanvas` 仍然负责：

- 保存/加载 `.isf`；
- 撤销/重做栈；
- 命中测试与橡皮擦除。

但它的 `DrawingAttributes.Color` 的 alpha 为 0——**屏幕上看到的笔迹不是 InkCanvas 画的**，而是自绘层：`中` 是 `InkLayer` 里按 perfect-freehand 轮廓绘制的 `Path`，`中/英` 是覆盖在同一层的 `Image` 位图。这样绕开了 WPF 原生 `StrokeNode` 在大角度处的拆段渲染，也不必受 `InkCanvas` 渲染质量的限制。

加载旧批注时，`InkStore` 会把颜色转成透明（保留 RGB、宽度、荧光笔标记），交给自绘层显示；PNG 导出使用同一套轮廓算法，保证导出与屏幕一致。

### 4.5 触摸橡皮

- `TouchDown` 记录触点 ID；同时 3 个触点进入橡皮；大面积压掌（≥55 DIP）也进入；
- 所有手指松开才退出；
- 三指手势期间忽略触摸提升出的鼠标事件，避免边擦边画。

## 5. 数据存储

```
%LOCALAPPDATA%\PPTService.Next\
├─ annotations\v2\<DeckKey>\slide-N.isf
├─ whiteboards\v2\<DeckKey>\board-N.isf
├─ cache\<DeckKey>\<Stamp>\
├─ settings.json
└─ logs\
```

- `DeckKey`：由演示文稿完整路径生成的稳定短键；未保存的文稿使用文稿名。这样“另存为”不会复用错误批注，而普通保存/编辑不会丢批注；
- `DeckStamp`：页数与文件修改时间，用于缩略图缓存失效；
- 旧版本键目录会在首次附着时自动迁移；
- 目录名保留 `PPTService.Next`，避免升级后丢失已有批注；
- 卸载程序不删除该目录。

## 6. 安装与注册

`installer/PPTService.Next.nsi`：

1. 检查 PowerPoint / WPS 是否运行，要求用户先关闭；
2. 结束旧 `PPTService.Next.Overlay.exe` 与当前 `PPTService+.exe`；
3. 删除旧的 `PPTService.Next` 安装目录、卸载项、开机启动值与 COM 注册；
4. 复制 `installer/staging` 到 `%ProgramFiles%\PPTService+`；
5. 如未安装 .NET Framework 4.8，运行内置离线安装包；
6. 使用 32/64 位 `RegAsm /codebase` 注册加载项；
7. 写入 `HKLM\Software\Microsoft\Windows\CurrentVersion\Uninstall\PPTService+`；
8. 可选写入 `HKCU\...\Run\PPTService+`（`--watch`）。

PowerPoint 加载项键：

```
HKCU/HKLM\Software\Microsoft\Office\PowerPoint\AddIns\PPTService.Next.AddIn
```

> ProgID 保留 `PPTService.Next.AddIn`，这样覆盖升级时无需删除旧键，也不会出现两个加载项实例。

## 7. 线程模型

- PowerPoint COM 是 STA，所有 COM 调用都在 WPF UI 线程完成；
- `AppController.Post` 把管道回调切回 UI 线程；
- 页面加载、翻页、缩略图导出使用 `DispatcherTimer` / `BeginInvoke` 重试，不把 COM 调到后台线程；
- 覆盖层打开期间跳过 COM 查询，避免 PowerPoint 弹回编辑界面。
