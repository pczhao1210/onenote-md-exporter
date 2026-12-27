# OneNote Md Exporter

[English](./README.md) | **简体中文**

在 Windows 上将桌面版 OneNote 笔记本导出为 **Obsidian**、**Joplin RAW** 或**通用 Markdown** 格式。
程序会一起导出笔记、图片和附件，转换内部链接，并生成逐页报告，方便在切换应用前核对迁移结果。

[快速开始](#快速开始) · [导入方式](#导出格式与导入方式) · [离线核查](#离线核查) · [重试与修复](#原地重试与修复) · [源码构建](#从源码构建)

## 系统要求

- Windows 10 或更高版本，系统须支持运行 x64 应用。即使选择 x86 或 ARM64 安装包，内置的 Pandoc 仍是 x64 版本。
- 新建导出或联机重试需要桌面版 OneNote 和 Word，版本均为 2013 或更高。旧版 **OneNote for Windows 10** 应用不提供所需的自动化接口。
- 发布包已包含 .NET 运行时和 Pandoc。只读核查和离线修复无需安装 Office。

## 快速开始

1. 下载 [x64（推荐）](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.x64.zip)、[x86](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.x86.zip) 或 [ARM64](https://github.com/pczhao1210/onenote-md-exporter/releases/latest/download/OneNoteMdExporter.latest.arm64.zip) 压缩包，解压到新目录。[最新发布页](https://github.com/pczhao1210/onenote-md-exporter/releases/latest) 提供对应的源码提交和校验文件 `SHA256SUMS`。
2. 先备份笔记本。在桌面版 OneNote 中打开需要导出的笔记本，等待同步完成，下载所有图片和文件，解锁受密码保护的分区。
3. 运行 `OneNoteMdExporter.exe`，选择笔记本和导出格式。需要调整高级设置时，可按提示编辑 [appSettings.json](./src/OneNoteMdExporter/appSettings.json)。
4. 检查每个导出会话中的 `export-summary.json`。如果导出的是 Markdown，建议在导入前运行 `--audit`。
5. **只导入 `output/`，不要导入整个会话目录。** 在目标应用中抽查图片、附件、页面层级和内部链接，确认无误后再开启同步。

### 导出格式与导入方式

| 参数 | 目标应用 | 导入方式 |
| --- | --- | --- |
| `-f 1` | Obsidian（交互模式默认） | 将整个 `output/` 作为仓库打开。默认情况下，`resources/` 与笔记本目录同级，只移动笔记本目录会导致资源链接失效。 |
| `-f 2` | Joplin | 选择 **文件 → 导入 → RAW - Joplin Export Directory**，然后选择 `output/`。不要选择 Markdown 导入。 |
| `-f 3` | 其他 Markdown 应用 | 复制完整的 `output/` 目录树。转换后的页面链接使用经过 URL 编码的相对路径，不使用双链语法。复杂表格仍可能包含 HTML。 |

### 命令行

在程序解压目录中打开 PowerShell。将示例中的 `My Notebook` 替换为 OneNote 中的完整笔记本名称。
如需导出所有已打开的笔记本，用 `--all-notebooks` 替换 `-n "My Notebook"`。

```powershell
.\OneNoteMdExporter.exe --help
.\OneNoteMdExporter.exe --no-input -n "My Notebook" -f 1
```

使用 `--no-input` 导出时必须明确指定格式。`--ignore-errors` 会在出错后继续导出后续笔记本，但不会把失败当作成功。
退出码：`0` 完成，`1` 输入或配置无效，`2` OneNote 启动失败，`3` 有页面需要处理，`4` 选择或校验不完整，`5` 笔记本处理或文件读写失败。

### 导入前检查

每次正常导出都会为每个笔记本创建独立的会话目录。以 Obsidian 的默认配置为例：

```text
Exports/md/My Notebook-<timestamp>-<id>/
  export-summary.json
  output/
    My Notebook/
      Section/
        Page.md
    resources/
```

- 如果 `Complete: false`，请查看 `Issues`。即使 `PagesWritten` 与 `PagesExpected` 相等，已写出的笔记仍可能缺少资源或包含无法解析的链接。
- `Pages` 记录 OneNote 页面 ID、标题和导出路径。通过 `Metrics`、`Resources` 和 `Notices` 查看每页的统计、资源清单和恢复情况，尤其注意追加到文末而非原位显示的图片。
- 如果 `ResourceTotalsFromOriginalExport` 为 `true`，说明部分未替换的旧页面没有逐页统计。报告顶层的资源总数仍来自首次导出，请以已更新的逐页记录和核查结果为准。
- 报告、`retry-<id>/`、`sources/`、诊断文件和检查点可能包含私人内容或本地路径，不要把它们放进导入目录。

### 离线核查

将以下路径替换为**主会话目录**，不要指向 `output/` 或某次重试目录。下文的修复命令也使用这个 `$session` 变量。

```powershell
$session = "D:\Exports\md\My Notebook-..."
.\OneNoteMdExporter.exe --audit "$session"
```

也可以传入主会话的报告文件。`--audit` 只读，不启动 OneNote、Word 或 Pandoc，也不写日志。
它会检查报告中列出的每一页，包括未标记异常的页面，并按从 1 开始的页码列出已有问题、残留的临时图片路径、
缺失或空白的本地图片文件及 GUID 命名的资源文件。报告中有校验值时，还会核对笔记和资源的哈希。

核查不验证外部网址或排版效果。手动编辑笔记也会导致哈希变化。退出码 `0` 表示检查通过且报告完整；
`3` 表示有页面需要复核；`4` 表示页面未发现异常，但原报告仍不完整。
核查不会修改报告或改变可重试的页面范围，即使旧报告显示成功，也可能查出正文断图。Joplin RAW 在导出时另行校验。

### 原地重试与修复

`--retry` 仅适用于已有的 **Obsidian 或通用 Markdown** 导出，不支持 Joplin RAW。
请将 `output/` 与 `export-summary.json` 保留在同一会话目录。旧版报告可能没有格式或笔记本 ID，
因此请将会话保留在 `md/`（Obsidian）或 `markdown/`（通用 Markdown）下。
使用原导出设置，另做一份备份，关闭仓库并暂停同步。请在支持文件替换的 Windows 本地目录中操作，不要使用 WSL 网络共享路径。

**联机重试：** 先预览需要处理的页面。这一步无需启动 Office。

```powershell
.\OneNoteMdExporter.exe --retry "$session" --dry-run
```

在桌面版 OneNote 中打开已同步的原笔记本。将 `1,7` 替换为要重试的异常页码：

```powershell
.\OneNoteMdExporter.exe --retry "$session" --retry-pages "1,7"
```

- 页码是**主报告中从 1 开始的位置**，不是 OneNote 当前的页面顺序，也不是重试报告中的序号。联机预览不读取页面正文。省略 `--retry-pages` 会重试所有仍有异常的页面。
- 程序会重建完整的链接索引，但只转换所选 OneNote 页面 ID 对应的内容，不按标题猜测。无需旧日志或 `--resume` 缓存。不要同时指定常规导出的笔记本、分区、页面、格式或检查点参数。
- 候选笔记和重试报告会先写入与主 `output/` 同级的 `retry-<id>/`。只有通过校验的候选笔记才会替换原文件。相同的资源沿用原文件名，计入 `ReusedResources`，不会覆盖已有资源。
- 只有被替换的笔记或历史 `retry-*/backup/` 中的笔记曾引用，且当前所有笔记和报告记录均不再引用的 GUID 资源，才会被移入新备份。检查时会识别 URL 编码和 HTML 字符实体。旧报告、被替换的笔记和移走的资源都保存在 `retry-<id>/backup/`。如需还原，请关闭仓库，从最新一次重试开始，按时间倒序将备份内容复制回主会话。导入时仍只选择主会话的 `output/`。
- 如有未解决的告警、找不到页面 ID、图片或附件数量少于报告记录，或检测到本地修改，程序会保留原笔记。请检查重试报告、未合并的候选文件和日志。新版报告用哈希识别编辑，旧版依赖修改时间，无法检测所有改动。即使所选页面全部修复，只要主报告还有异常页，联机重试仍会返回 `3`。
- 对于未解析的附件，即使原 XML 报告图片和附件均为 0，联机重试也必须为原笔记的每个文件名占位符复制匹配的附件，并且图片引用数不能减少。仅仅让占位符消失不算恢复成功。

#### 使用历史重试结果离线修复

`--retry` 指向**主会话**，`--offline` 指向它下面已有的 `retry-<id>` 直属子目录，可填写目录名或完整路径。
按提供修复依据的历史重试目录对页面分组。替换示例中的目录名和页码，先预览这一组：

```powershell
$prior = "retry-0123456789abcdef0123456789abcdef"
.\OneNoteMdExporter.exe --retry "$session" --offline "$prior" --retry-pages "7,12" --dry-run
```

核对预览后，去掉 `--dry-run` 合并通过校验的页面，再次核查整个会话：

```powershell
.\OneNoteMdExporter.exe --retry "$session" --offline "$prior" --retry-pages "7,12"
.\OneNoteMdExporter.exe --audit "$session"
```

- 离线预览会读取笔记、资源及两份报告，但不会写入文件。所选页面全部通过校验时返回 `0`，有页面无法通过时返回 `3`。预览和正式离线修复都不启动 Office 或 Pandoc。
- 如果某页已被旧版重试**合并**，但 `Notices` 中仍有 `Appended ... unmatched original image(s)`，请指定当时的重试目录，并通过 `--retry-pages` 明确指定主报告页码。这是允许重试未标记异常页面的特例，仅限离线模式。请保留全部重试备份：原笔记必须在当次备份中，资源可能已移入后续备份。每个图片位置都必须通过 SHA-256 核对。程序只替换已有且已核实的临时图片标签，去掉重复的文末原图，保留 PDF。
- 对于尚未合并的旧版候选文件，图片修复需要完整、有序的 `OneNote original` 原图附录、PDF 和匹配的重试资源清单。程序会核对页面身份、时间、哈希、正文、Word 图片编号、重复引用、原图顺序和最终链接，不会猜测缺失位置。视觉比对和 GIF 校验需要 Windows。正文完全相同且确认为附件占位符误报的页面也可离线处理。
- 对于 `0x80042001`，如果历史重试的提示只有 `through styling`，候选笔记除了新增的 PDF 链接外必须与原文完全一致，PDF、图片数量和哈希也必须通过校验，且不能有其他告警。其他 XML 错误不会被自动忽略。
- 正式修复会创建**新的**暂存和备份目录，保留未通过校验的原笔记和历史重试目录。合并失败会回滚本次更改。对于其他 XML 问题、缺少证据、有附件或内部链接、比对结果存在歧义的异常页，请使用联机重试。两种重试模式均不支持 Joplin RAW。

## 大型笔记本与中断后继续导出

**首次和后续完整导出**都要使用 `--resume`，并指定同一个检查点目录：

```powershell
.\OneNoteMdExporter.exe --no-input -n "My Notebook" -f 1 --resume "D:\private\OneNote-checkpoints"
```

与 `--retry` 不同，`--resume` 会创建**新会话**。程序重新读取 OneNote，对未变化的页面复用已校验的 Pandoc 中间结果，
重新转换没有有效缓存的页面，并重新生成目标 ID、链接和资源。这不是 Joplin 增量导入。
调试模式和 `KeepOneNoteTempFiles` 会禁用缓存。检查点包含未加密的笔记和媒体文件，请存放在私有本地目录，
不要放在导入或同步目录中，用完后及时清理。

`DeduplicateResources` 默认关闭。启用后，同一资源目录中类型和字节内容相同的图片可以复用；附件还要求文件名相同。
可在报告中查看 `ResumedPages` 和 `ReusedResources`。

## 功能与限制

### 图片与附件

- 程序通过 SHA-256 识别相同的原图。Word 可能缩放或重新编码图片，视觉比对仅在双向匹配都唯一、出现次数也一致时才会接受。用高清原图替换缩略图前，还会检查细节、色彩、其他候选图片和原图顺序。
- 即使 OneNote 只提供静态首帧，程序也会保留 GIF 动画。校验会检查后续帧以及透明背景上的白色图案。极小、空白或透明的占位图需要与原图字节一致；无法解码的图片仍会报告。
- 无法匹配的原图会追加在文末，不会猜测插入位置。请对照 PDF 检查 `OneNote original` 条目。即使附录补齐了图片数量，程序仍会检查正文中是否残留 `./media/image3.jpg` 等临时路径，跳过代码和已转义的示例。
- HTML 表格内的图片保留 `src` 链接。考虑到部分阅读器无法解析这些图片，Obsidian 格式还会追加可点击的 Markdown 链接。图片说明中的反引号不会截断标签。
- 单个附件丢失不会导致整篇笔记被丢弃。无法匹配正文占位符的附件会追加到文末并记录告警。`<<更多>>` 之类的文本只有在匹配已知附件名或符合文件名特征时才会被识别为附件占位符。
- 如果 Word 显示 `<<预算.xlsx>>` 这样的文件名，但 OneNote 首次读取时未列出任何附件，程序会再读取该页一次。只有页面 ID 和修改时间一致，才会使用重新读取的附件和预览图。预览图不能替代可编辑的工作簿。如果仍有告警，请同步该页，确认能在 OneNote 中打开工作簿，再联机重试异常页。

### 内容保留

- 使用默认 GFM 格式时，Pandoc 能识别的 Word 公式会转换为用 `$...$` 或 `$$...$$` 包裹的 LaTeX。显示效果取决于阅读器。
- OneNote 标记会写入 Markdown 的 YAML 属性，或转换为 Joplin 原生标签。待办事项会转换成复选框。简单表格使用 Markdown，复杂表格、颜色和高亮依赖 HTML 支持。通用 Markdown 不保留 OneNote 颜色样式。
- 程序会尝试展开折叠段落。请在导出前解锁受保护的分区。修订历史不会导出。如果 Word 或 Pandoc 转换失败，程序会尽量保留文字、原图和附件，并将页面标记为不完整。
- `AttachPdfFallback` 默认值为 `true`。检测到墨迹、媒体异常、XML 处理降级或转换不完整时，程序会请求 OneNote 将原页另存为 PDF，保留视觉布局，但不会把手写内容识别为可搜索的文字。
- `0x80042001` 表示 OneNote 拒绝了临时页面的 XML。程序会逐步减少转换操作后重试，记录跳过的步骤，不缓存降级转换结果。如果所有修改后的副本都被拒绝，程序会直接发布原页并记录异常。若只改动了样式，且按顺序核对正文、媒体数量、PDF 和最终引用后全部通过，则可降为提示。颜色或高亮仍可能有差异。
- `PreserveSourceXml`、`PreserveSourceDocx` 和 `PreserveSourcePdf` 默认均为 `false`。启用后，原始页面文件会保存到与 `output/` 同级的 `sources/`，不会自动导入。这些文件可能包含私人元数据、本地路径和个人内容，请预留磁盘空间，不要分享整个会话目录。

### Markdown

分区和分区组会转换为文件夹。文件排序由目标应用决定，不一定保留 OneNote 的原始页面顺序。
[appSettings.json](./src/OneNoteMdExporter/appSettings.json) 中的常用设置如下：

| 设置 | 默认值 | 作用 |
| --- | --- | --- |
| `ProcessingOfPageHierarchy` | `HierarchyAsFolderTree` | 默认用父页面目录表示层级。`HierarchyAsPageTitlePrefix` 使用文件名前缀，`IgnoreHierarchy` 忽略页面层级。 |
| `ResourceFolderLocation` | `RootFolder` | 默认将 `resources/` 放在导出根目录。`PageParentFolder` 将资源目录放在笔记旁边。 |
| `OneNoteLinksHandling` | `ConvertToWikilink` | Obsidian 优先使用相对于仓库根目录的双链。`ConvertToMarkdown` 使用 Markdown 链接，`KeepOriginal` 保留 OneNote 原链接，`Remove` 仅保留显示文字。 |
| `AddFrontMatterHeader` | `true` | 在 YAML 属性中写入标题、作者、标签和日期。 |
| `UseHtmlStyling` | `true` | 在格式允许时使用 HTML 保留颜色和高亮。 |
| `PanDocMarkdownFormat` | `gfm` | 选择 [Pandoc 输出格式](https://pandoc.org/MANUAL.html#general-options)。 |
| `PanDocTimeoutSeconds` | `300` | 单次转换超时时间，单位为秒。设为 `0` 可禁用超时。 |
| `OneNoteConnectionRenewalPageInterval` | `100` | 每导出指定页数后重建 OneNote 连接，减少空白图片。设为 `0` 可禁用。 |
| `ValidateExportedImages` | `true` | 检查无法解码或疑似空白的位图，并保留已导出的文件。 |

转换链接时，如果无法确定目标页面，程序会保留 OneNote 原链接并报告受影响的页面。
导出到 Obsidian 时，如果双链可能产生歧义，程序会改用相对路径的 Markdown 链接。

### Joplin RAW 目录

[Joplin](https://github.com/laurent22/joplin) 会将根目录中的每个 `.md` 文件视为一个独立条目，请将这些文件与 `resources/` 一起保留。
RAW 格式可保存嵌套笔记本、自定义页面顺序、原生标签和基于条目 ID 的链接。
程序会校验父级 ID、资源元数据、文件大小、链接和标签关联。详见 [Joplin 迁移指南](./doc/migration-to-joplin.md)。

## 常见问题

**OneNote 无法启动或出现 COM 错误。** 请在桌面版 OneNote 中打开笔记本，确保 OneNote 和导出程序使用同一普通用户身份运行，并确认已安装 Word。尝试重启或修复 Office，也可以[将笔记本迁移到另一台电脑](./doc/notebook-onepkg-export.md)后再导出。

**部分图片缺失。** 在 OneNote 的**文件 → 选项 → 同步**中启用**下载所有文件和图像**，强制同步后重新检查页面。导出大型笔记本时建议保留定期重建连接的设置。对于已有的 Markdown 导出，请先核查，再选择要重试的页面。

**Joplin 导入后出现附件冲突。** 请使用较新的 Joplin 版本，等待导入完成后再开启同步。重复导入 RAW 会分配新 ID，不是增量更新。如需替换上一次迁移结果，请使用新的配置文件或空的同步目标。

## 技术说明

这是一个自包含的 .NET 10 控制台程序，通过桌面 Office 自动化接口工作。程序在临时副本上预处理 OneNote XML，
将页面发布为 DOCX，再使用 Pandoc 转换，并在本地检查 Markdown 和资源文件。导出程序不依赖 Microsoft 云端 API。

## 许可证

本项目采用 [GPL v3](./LICENSE) 许可证，不提供任何担保。在确认导入结果之前，请保留 OneNote 原始笔记本备份。

### Pandoc 许可条款

发布包包含 [Pandoc](https://github.com/jgm/pandoc)。完整许可和版权信息请参阅包内的相关文件。

> © 2006-2021 John MacFarlane (jgm@berkeley.edu). Released under the GPL, version 2 or greater. This software carries no warranty of any kind.

## 从源码构建

安装 [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0)，并将 [Pandoc](https://pandoc.org/installing.html) 加入 `PATH`。
使用浅克隆可避免下载历史版本中的二进制文件：

```sh
git clone --depth 1 https://github.com/pczhao1210/onenote-md-exporter.git
cd onenote-md-exporter
dotnet build src/OneNoteMdExporter.sln
dotnet test src/OneNoteMdExporter.sln --filter "TestCategory!=Office"
```

- 非 Office 测试使用模拟的 OneNote 接口和真实的 DOCX 测试文件。位图解码测试需要 Windows。
- 如需验证真实的 Joplin RAW 导入，请将 `JOPLIN_CLI` 设置为 Joplin 终端程序的绝对路径，运行 `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory=JoplinCli"`，并确认测试实际执行而非跳过。该测试使用临时配置文件，导入后重新导出，再比较资源哈希、重新映射的链接和标签。
- 在 Windows 上运行 Office 测试时，请安装 Word，在桌面版 OneNote 中打开 [TestBloc.onepkg](https://raw.githubusercontent.com/pczhao1210/onenote-md-exporter/bdb736b1834de85fbb94bcc3cc69564561f6b03f/src/OneNoteMdExporter.IntTests/Resources/TestBloc.onepkg)，将笔记本命名为 `TestBloc`，然后运行 `dotnet test src/OneNoteMdExporter.sln --filter "TestCategory=Office"`。也可下载[更大的示例笔记本](https://github.com/pczhao1210/onenote-md-exporter/blob/bdb736b1834de85fbb94bcc3cc69564561f6b03f/sample/TestNotebook.onepkg)。

每次推送到任意分支都会触发 GitHub Actions 在 Windows 上构建和测试。
只有当前 `main` 提交构建成功后，才会更新唯一的[滚动发布版本 `latest`](./doc/publish-new-release.md)。

## 参与贡献

请参阅[贡献指南](./doc/contribute.md)和[开发指南](./Agents.md)。不要提交私人笔记本、导出报告或日志。
原项目相关问题可在[上游问题跟踪页](https://github.com/alxnbl/onenote-md-exporter/issues)反馈。

## 支持

你可以[请原作者喝杯咖啡](https://www.buymeacoffee.com/alxnbl)。
