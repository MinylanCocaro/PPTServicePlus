# 第三方组件声明

本项目以 GPL-3.0 发布，但下列第三方组件仍归其各自作者所有，并遵循各自的许可证。发布二进制或源码时请保留本文件。

## perfect-freehand

- 项目：https://github.com/steveruizok/perfect-freehand
- 用途：笔迹轮廓算法，`src/PPTService.Next.Overlay/Services/PerfectFreehand.cs` 为其 C# 移植
- 许可证：MIT

```
MIT License

Copyright (c) 2021 Steve Ruiz

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## Newtonsoft.Json

- 项目：https://www.newtonsoft.com/json
- 版本：13.0.3
- 用途：`settings.json` 等设置持久化
- 许可证：MIT

```
MIT License

Copyright (c) 2007 James Newton-King

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## Microsoft Office Primary Interop Assemblies

- 组件：`Microsoft.Office.Interop.PowerPoint`（NuGet 15.0.4420.1018）、`third_party/Office/Office.dll`
- 用途：与 PowerPoint 进行 COM 互操作，属于运行与构建依赖
- 许可证：Microsoft 的 Office 主互操作程序集授权条款

这些程序集不属于本项目的 GPL-3.0 授权范围，其版权与许可归 Microsoft 所有。仓库中的 `Office.dll` 仅为方便构建而保留；你也可以使用本机 Office 安装目录中的同名 PIA 替换。分发本项目时请同时遵守 Microsoft 的相关条款。

## .NET Framework 4.8 离线安装包

- 组件：`NDP48-x86-x64-AllOS-ENU.exe`
- 用途：安装程序内置的 .NET Framework 4.8 运行时
- 许可证：Microsoft 可再发行组件条款

该文件体积较大且由 Microsoft 分发，因此**不纳入本仓库**，构建安装包前请从 Microsoft 官方下载页获取并放入 `installer/runtime/`。详见 [docs/BUILD.md](docs/BUILD.md)。

## libmypaint

- 项目：https://github.com/mypaint/libmypaint
- 版本：1.6.1（Windows 预编译包来自 MSYS2 `mingw-w64-ucrt-x86_64-libmypaint`）
- 用途：“中/英”笔迹风格由 libmypaint 笔刷引擎渲染，`src/PPTService.Next.Overlay/Services/MypaintInterop.cs` 与 `MypaintInk.cs` 为其 P/Invoke 封装
- 许可证：ISC

```
ISC License

Copyright (C) 2008-2016 Martin Renold and contributors

Permission to use, copy, modify, and/or distribute this software for any
purpose with or without fee is hereby granted, provided that the above
copyright notice and this permission notice appear in all copies.

THE SOFTWARE IS PROVIDED "AS IS" AND THE AUTHOR DISCLAIMS ALL WARRANTIES
WITH REGARD TO THIS SOFTWARE INCLUDING ALL IMPLIED WARRANTIES OF
MERCHANTABILITY AND FITNESS. IN NO EVENT SHALL THE AUTHOR BE LIABLE FOR ANY
SPECIAL, DIRECT, INDIRECT, OR CONSEQUENTIAL DAMAGES OR ANY DAMAGES
WHATSOEVER RESULTING FROM LOSS OF USE, DATA OR PROFITS, WHETHER IN AN ACTION
OF CONTRACT, NEGLIGENCE OR OTHER TORTIOUS ACTION, ARISING OUT OF OR IN
CONNECTION WITH THE USE OR PERFORMANCE OF THIS SOFTWARE.
```

随程序分发的 libmypaint 运行库位于仓库 `runtime/mypaint-x64/`，均为未修改的独立 DLL，可自行替换：

| 组件 | 版本 | 许可证 |
| --- | --- | --- |
| libmypaint-0.dll | 1.6.1 | ISC |
| libglib-2.0-0.dll / libgobject-2.0-0.dll | 2.90.2 | LGPL-2.1-or-later |
| libintl-8.dll（gettext-runtime） | 1.0 | LGPL-2.1-or-later |
| libiconv-2.dll / libcharset-1.dll | 1.19.1 | LGPL-2.1-or-later |
| libjson-c-5.dll | 0.19 | MIT |
| libpcre2-8-0.dll | 10.49 | BSD-3-Clause |
| libffi-8.dll | 3.8.3 | MIT |

LGPL 组件以动态库形式分发，可单独替换；如需重新链接，请从 MSYS2 官方仓库获取同版本源码。

## Ink-Canvas

- 项目：https://github.com/WXRIW/Ink-Canvas
- 用途：早期批注交互与实现思路的参考
- 许可证：GPL-3.0

本项目未直接包含 Ink-Canvas 的源代码；如果你在其基础上继续修改并分发，请遵循 GPL-3.0。
