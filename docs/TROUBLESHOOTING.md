# 常见问题与排障

## 1. 功能区没有“演示”选项卡

PowerPoint 会禁用加载失败或启动太慢的 COM 加载项，这是最常见的原因。

1. 关闭 PowerPoint；
2. 打开“文件 → 选项 → 加载项”，底部“管理”选择 **COM 加载项** → 转到，确认 `PPTService.Next.AddIn` 已勾选；
3. 若列表中没有，检查注册表：

```
HKCU\Software\Microsoft\Office\PowerPoint\AddIns\PPTService.Next.AddIn
HKLM\Software\Microsoft\Office\PowerPoint\AddIns\PPTService.Next.AddIn
```

`LoadBehavior` 应为 `3`（启动时加载）。若为 `2` 或 `0`，改成 `3` 后重启 PowerPoint；
4. 仍未出现时，以管理员身份重新注册：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "%ProgramFiles%\PPTService+"
```

5. 确认 Office 位数与注册的 `RegAsm` 一致（安装包会同时注册 32/64 位）。

> 如果之前装过旧版，确认 `%ProgramFiles%\PPTService.Next` 已被清理，避免加载到旧 DLL。

## 2. 开始放映后工具条不出现

- 确认托盘中有 `PPTService+` 图标；没有则手动运行 `PPTService+.exe`；
- 只支持**放映模式**，编辑界面不会出现工具条；
- 确认放映窗口不是被其他置顶软件（录屏、直播、远程控制）遮挡；
- 查看日志：

```
%LOCALAPPDATA%\PPTService.Next\logs\
```

- 若使用 WPS，确认开机启动项 `HKCU\Software\Microsoft\Windows\CurrentVersion\Run\PPTService+` 存在，或手动启动托盘程序；
- 退出所有 Office/WPS 后重启托盘程序，再重新放映。

## 3. 工具条出现了但点击没反应

- 是否开启了“防误触”？从托盘菜单关闭；
- 是否处于“选择模式”？点击“标注”恢复批注；
- 放映窗口可能被 PowerPoint 编辑窗口压住，工具条逻辑会自动抬升，等待 1–2 秒；
- 若使用远程桌面/虚拟机，窗口 z 序与 DPI 可能异常，尝试把放映窗口切到主屏。

## 4. 批注不显示 / 重新打开后丢失

- 批注按“演示文稿路径”关联。另存为新文件会被视为新文稿；
- 未保存的新文稿使用文稿名作为键，重命名后会找不到旧批注；
- 确认 `%LOCALAPPDATA%\PPTService.Next\annotations\v2\<DeckKey>\` 下有 `slide-N.isf`；
- 如果从很旧的版本升级，首次放映会自动迁移旧键目录；迁移失败时日志中会有记录；
- 杀毒软件拦截写入时，批注可能保存失败，检查日志。

## 5. 翻页要点两次 / 第一下只推进动画

这是**预期行为**：翻页遵循 PowerPoint 原生语义，第一下只推进当前页的动画/步骤，动画播完才进入下一页。与 PowerPoint 自带翻页一致。

如果你希望“一下直接跳页”，可以在放映设置中关闭动画，或使用总览跳页。

## 6. 白板 / 总览

- 白板只覆盖当前页，不新增幻灯片；翻页后每页独立；
- 总览首次打开大文稿时会生成缩略图，稍慢；缓存位于 `cache\`；
- 缩略图与当前文件不一致时，删除对应 `cache\<DeckKey>\` 目录后重新打开。

## 7. 安装 / 升级失败

| 现象 | 处理 |
| --- | --- |
| 提示 PowerPoint/WPS 正在运行 | 保存并关闭所有演示文稿后重试 |
| 文件被占用（覆盖 DLL 失败） | 关闭 Office、WPS 与托盘程序；必要时注销/重启 |
| 安装包被 SmartScreen 拦截 | 确认来源与 SHA-256 后再选择“仍要运行” |
| .NET 4.8 安装失败 | 手动安装 `installer/runtime/NDP48-x86-x64-AllOS-ENU.exe` 后重试 |
| 升级后出现两个托盘图标 | 旧进程未结束；任务管理器结束 `PPTService.Next.Overlay.exe` 与 `PPTService+.exe` 后重新安装 |

安装包会清理旧的 `PPTService.Next` 安装目录、启动项与卸载项。若仍有残留，可手动删除 `%ProgramFiles%\PPTService.Next`。

## 8. 防误触关不掉

托盘菜单 → **防误触** 是逃生开关，即使覆盖层挡住画面也可关闭。退出放映时防误触会自动关闭，不会带到下一次放映。

## 9. 多显示器 / 高 DPI 位置错位

- 把放映窗口移动到目标显示器后，等待 1 秒让工具条重新贴合；
- 修改缩放比例后，建议退出放映再重新开始；
- 若仍错位，从托盘关闭再显示工具条。

## 10. 日志与重置

日志：

```
%LOCALAPPDATA%\PPTService.Next\logs\
```

重置设置（不会删除批注）：

1. 退出托盘程序；
2. 删除 `%LOCALAPPDATA%\PPTService.Next\settings.json`；
3. 重新启动。

彻底重置（会删除所有批注、白板、缓存与设置）：

1. 退出托盘程序与 Office/WPS；
2. 删除整个 `%LOCALAPPDATA%\PPTService.Next` 目录；
3. 重新启动。

## 11. 笔迹没有粗细变化 / 边缘发虚

先看批注工具条“更多”面板底部那行引擎诊断：

| 显示 | 含义 | 处理 |
| --- | --- | --- |
| `引擎：libmypaint 位图笔刷（当前生效）` | 正常 | — |
| `libmypaint 未加载，已退回矢量轮廓` | 目录里缺运行库 | 确认 `libmypaint-0.dll`、`libglib-2.0-0.dll` 等 9 个 DLL 与 `PPTService+.exe` 同目录；便携版重新解压，安装包装一遍 |
| `引擎：perfect-freehand 矢量轮廓` | 当前选的是“中”风格 | “中”本来就没有速度分档，切到“中/英”才有三档粗细 |

其他可能：

- “中/英”的粗细按书写速度分慢/中/快三档，单字过小或写得过于匀速时变化不明显，可以在同一笔里慢起快收对比；
- 远程桌面、虚拟机里系统的笔/鼠标事件合并严重，轨迹会比本机“钝”，属于输入层限制；
- 高 DPI 下若觉得边缘发虚，确认没有对程序开启兼容性里的“替代高 DPI 缩放行为”。

## 12. 提交 Issue 时请附上

- Windows 版本与位数；
- PowerPoint / WPS 版本与位数；
- 安装方式（安装包 / 便携 / 源码）与版本号；
- 是否多显示器、缩放比例；
- 复现步骤与截图/录屏；
- `%LOCALAPPDATA%\PPTService.Next\logs\` 中对应时间的日志。
