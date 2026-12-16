# 发布到 GitHub

本仓库已发布在 <https://github.com/MinylanCocaro/PPTServicePlus>（`main` 分支；已推送的标签为 `v1.6.0`、`v1.6.1`、`v1.6.3`、`v1.6.4`、`v1.6.6`、`v2.0.0`；后续版本的标签与 Release 按第 5、7 节新建）。下面是从本地推送到 GitHub 并发布 Release 的完整流程，后续发新版本时按此操作。

## 1. 推送源码

如果还没有远程仓库，先在 GitHub 新建一个**空仓库**（不要勾选自动生成 README / .gitignore / LICENSE），然后：

```bash
git remote add origin https://github.com/MinylanCocaro/PPTServicePlus.git
git branch -M main
git push -u origin main
git push origin v2.0.0
```

首次提交使用的是仓库内配置的占位身份 `PPTService+ Maintainers <ppt-service-plus@users.noreply.github.com>`。如需改成你自己的信息：

```bash
git config user.name "你的名字"
git config user.email "你的邮箱"
git commit --amend --reset-author --no-edit
git tag -f -a v2.0.0 -m "PPTService+ 2.0.0"
```

> 只有在你确认要改写历史时才使用 `--amend` / `git tag -f`；已经推送过的仓库请改用一个新标签（例如 `v2.0.0`）。

## 2. 仓库地址

仓库地址已固定为 `https://github.com/MinylanCocaro/PPTServicePlus`，README 里的克隆地址、顶部徽章都已指向它。如果仓库改名或迁移，需要同步替换这些位置：

- `README.md` → “从源码构建”里的 `git clone` 地址与 `cd` 目录名；
- `README.md` 顶部 Build 徽章中的 `MinylanCocaro/PPTServicePlus`；
- 本文件中的仓库地址。

`.github/workflows/build.yml` 不依赖仓库地址，无需修改。

## 3. 仓库设置建议

- **Description**：`PowerPoint / WPS 演示批注与放映辅助工具：完美手绘笔迹、白板、总览、翻页、防误触、三指橡皮。`
- **Topics**：`powerpoint`、`wps`、`wpf`、`dotnet-framework`、`annotation`、`perfect-freehand`、`presentation`、`ink`、`slideshow`
- **License**：GitHub 会自动识别 GPL-3.0；
- **Features**：启用 Issues；Discussions 可选；
- **Security**：启用 Private vulnerability reporting（对应 [SECURITY.md](../SECURITY.md)）；
- **Actions**：允许运行 workflow。

## 4. 生成发布资产

在本地完成构建后，`release/` 中应包含：

| 文件 | 说明 |
| --- | --- |
| `PPTService+.Setup.exe` | NSIS 安装包（内置 .NET 4.8） |
| `PPTService+.zip` | 免安装版 |
| `PPTService+.Source.zip` | `git archive` 生成的源码包（只含被 Git 跟踪的文件） |
| `SHA256SUMS.txt` | 上面三个文件的 SHA-256 |

生成源码包与校验和：

```bash
git archive --format=zip --prefix=ppt-service-plus-2.0.0/ \
  -o "release/PPTService+.Source.zip" HEAD

cd release
sha256sum "PPTService+.Setup.exe" "PPTService+.zip" "PPTService+.Source.zip" > SHA256SUMS.txt
```

Windows PowerShell：

```powershell
git archive --format=zip --prefix=ppt-service-plus-2.0.0/ -o "release\PPTService+.Source.zip" HEAD
Get-FileHash "release\PPTService+.Setup.exe", "release\PPTService+.zip", "release\PPTService+.Source.zip" -Algorithm SHA256 |
  ForEach-Object { "$($_.Hash.ToLower())  $([IO.Path]::GetFileName($_.Path))" } |
  Set-Content "release\SHA256SUMS.txt" -Encoding ascii
```

> `release/` 已在 `.gitignore` 中排除，二进制通过 GitHub Releases 分发，不进入源码历史。

## 5. 创建 Release

1. GitHub → Releases → **Draft a new release**；
2. 选择标签 `v2.0.0`；
3. 标题：`PPTService+ 2.0.0`；
4. 说明可直接使用 [CHANGELOG.md](../CHANGELOG.md) 中 2.0.0 的段落；
5. 上传四个资产：Setup、zip、Source、SHA256SUMS；
6. 勾选“Set as the latest release”后发布。

建议在 Release 说明中附上：

```
Windows 10/11 · .NET Framework 4.8 · PowerPoint 2016+ / WPS
安装前请关闭 PowerPoint/WPS。
下载后可用 SHA256SUMS.txt 校验文件完整性。
```

## 6. 发布前检查清单

- [ ] `scripts/verify.ps1` 通过，版本号一致；
- [ ] README 中的克隆地址与 `cd` 目录名指向真实仓库；
- [ ] `LICENSE`、`THIRD-PARTY-NOTICES.md`、`CHANGELOG.md` 已更新；
- [ ] `release/` 中三个资产均来自同一次构建；
- [ ] `SHA256SUMS.txt` 已生成并校验；
- [ ] `third_party/Office/Office.dll` 的来源与授权说明保留；
- [ ] `installer/runtime/*.exe` 未被提交（体积大且属于 Microsoft 可再发行组件）；
- [ ] Actions 构建成功。

## 7. 后续版本

1. 更新版本号（见 [BUILD.md](BUILD.md) 第 6 节）；
2. 在 `CHANGELOG.md` 增加新版本段落；
3. 构建安装包与便携包；
4. 提交并打新标签：

```bash
git add -A
git commit -m "release: v2.0.0"
git tag -a v2.0.0 -m "PPTService+ 2.0.0"
git push origin main --tags
```

5. 按第 4、5 节生成资产并创建 Release。
