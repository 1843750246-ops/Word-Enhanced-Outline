# Word 增强大纲 · Word Enhanced Outline

**本项目的插件和安装程序代码由 OpenAI 的 GPT 编写。**  
**The code for this add-in and its installer was written by GPT from OpenAI.**

[中文](#中文) · [English](#english) · [下载 / Download](https://github.com/1843750246-ops/Word-Enhanced-Outline/releases/latest)

## 中文

在 Word 表格里写长报告时，章节标题也需要能搜索、跳转和改名。增强大纲把表格内外的标题放在同一个侧边栏中。点击标题即可定位，无需把内容移出表格。

### 使用方法

1. 在 [Releases](https://github.com/1843750246-ops/Word-Enhanced-Outline/releases) 中下载 **WordOutline-1.5-x64.zip** 并解压。请选这个安装包，GitHub 自动生成的 Source code 压缩包用于开发。
2. 保存工作并关闭 Word，运行 `WordOutline-1.5-Setup.exe`，确认安装。安装程序未签名，仅为当前 Windows 账户安装。请核对来源和下方校验值。
3. 打开 `.doc` 或 `.docx` 文档，在 **视图 → 章节导航 → 增强大纲** 中打开窗格。每个文档窗口可以独立开关。
4. 卸载时退出 Word，再次运行同一版本的安装程序并确认卸载。

| 操作 | 效果 |
| --- | --- |
| 搜索标题或编号 | 筛选 1 至 9 级标题，包括表格内的标题 |
| 单击条目 | 将目标滚动到靠近窗口顶部的位置，保留正文插入点 |
| 按 F2 | 在大纲里改名。自动编号由 Word 管理，编辑框只显示文字 |
| 按 Enter 或移出编辑框 | 将改名写回文档。**移出前按 Esc 可取消**，提交后可在 Word 中撤销 |
| 强制刷新 | 批量替换、跨窗口操作或重新编号后，手动重新扫描主文档 |

在「研究内容」和「实施方案」等特定标题下，插件还会识别（1）（2）及（a）（b）等子项。日常编辑由 Word 事件触发局部更新，无需定时扫描全文。插件不会自动保存文档。详见[使用说明](使用说明.md)。

**适用环境**为 Windows 上的 64 位 Microsoft Word 桌面版、.NET Framework 4.8 和 Office 互操作程序集。界面为中文。未适配 32 位 Office、Word 网页版、Mac 或 WPS。只读、受保护或含复杂对象的标题可能无法在窗格中改名。

## English

Word Enhanced Outline puts headings inside and outside tables into a single searchable sidebar. Use it to navigate a long report or rename a section without moving text out of its table.

### Getting started

1. Download **WordOutline-1.5-x64.zip** from [Releases](https://github.com/1843750246-ops/Word-Enhanced-Outline/releases) and extract it. GitHub’s automatic source archives contain the development files.
2. Save your work, close Word and run `WordOutline-1.5-Setup.exe`. The installer is unsigned and installs for the current Windows user. Check the download source and SHA-256 below.
3. Open a `.doc` or `.docx` file. Go to **View → 章节导航 → 增强大纲**. The add-in interface is in Chinese. Each document window has its own pane.
4. To uninstall, close Word and run the same installer again.

| Action | Result |
| --- | --- |
| Search by heading or number | Filter outline levels 1–9, including headings in table cells |
| Click an entry | Scroll near the top of the viewport while preserving the insertion point |
| Press F2 | Rename the selected entry. Word manages automatic numbering separately |
| Press Enter or move the pointer out of the editor | Commit the change. **Press Esc before leaving to cancel.** Use Undo in Word after committing |
| Click 强制刷新 | Rescan the main document after bulk edits, changes in another window or renumbering |

The pane also recognizes numbered and lettered entries such as (1) and (a) under specific Chinese headings, including 研究内容 and 实施方案. Word events trigger incremental updates. Save the document yourself to keep changes.

**Requirements** include 64-bit Microsoft Word for Windows, .NET Framework 4.8 and the Office interop assemblies. The add-in does not target 32-bit Office, Word for the web, macOS or WPS. Protected documents and headings with complex objects may restrict inline editing.

## 构建 / Build

在项目根目录用 64 位 PowerShell 执行以下命令。编译依赖 .NET Framework 的 C# 编译器、Word 和 Office 15.0 互操作程序集、MSADDNDR.OLB 和 Windows SDK 的 x64 TlbImp.exe。

Run the following command from the repository root in 64-bit PowerShell. The build uses the .NET Framework C# compiler, Word and Office 15.0 interop assemblies, MSADDNDR.OLB and the x64 TlbImp.exe from the Windows SDK.

```powershell
.\build.ps1
```

- 自定义依赖路径 / Dependency path overrides — `-WordPia`, `-OfficePia`, `-TypeLib`, `-TlbImp`
- 加载项及安装程序源码 / Add-in and installer source — [WordOutline.cs](WordOutline.cs), [Setup.cs](Setup.cs)
- 打包输出 / Output — `out/WordOutline-1.5-x64.zip`

## 发行包校验 / Release verification

下列 SHA-256 适用于发布的 1.5 安装包。自行编译的文件哈希可能不同。  
This SHA-256 applies to the published 1.5 ZIP. Local rebuilds may produce different hashes.

```text
272828AF6F1C3FDE119B3FA12A1DC4B8D80CF69BC0B043C60F9657BEBAE370E2  WordOutline-1.5-x64.zip
```
