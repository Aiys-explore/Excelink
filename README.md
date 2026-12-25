# Excelink

[DEV 一键升级与离线回退](docs/Updates.md) · 从完整的 DEV 1.2.2 包启动，窗格出现新版时点一次「升级到…」，保存并退出测试 Word 后自动安装。冻结版 v1.1.0 保持不变。

> **开发与实机测试**　从 `develop` 构建默认得到 **Excelink DEV**。安装后用 `Start-Dev.bat` 新开测试 Word，在左侧 **Excelink DEV** 窗格操作测试副本。[双环境安装、测试与卸载](docs/Development.md)
>
> **日常使用**　请继续使用下方 v1.1.0 正式安装包。下面的使用指南与演示对应正式版。

**在 Word 里写报告，让正文和表格引用同一格 Excel 数据。**

财报审阅到第三轮，正文里的审计费已经改成 128,000，表格和底稿却还停在 120,000。Excelink 把数字和来源放在 Word 右侧，让你看清每一处引用，再决定改报告、回写底稿，还是从底稿更新全文。

[下载 Excelink v1.1.0 Windows 安装包](https://github.com/Aiys-explore/Excelink/releases/download/v1.1.0/Excelink-v1.1.0-Windows.zip)

[v1.1.0 使用指南 PDF](docs/Excelink-Guide.pdf) · [可编辑 DOCX](docs/Excelink-Guide.docx) · [实机演示](#演示视频) · [发布说明](https://github.com/Aiys-explore/Excelink/releases/tag/v1.1.0) · [SHA-256 校验文件](https://github.com/Aiys-explore/Excelink/releases/download/v1.1.0/SHA256SUMS.txt)

![Excelink 在 Word 中的功能区、正文标记与字段窗格](docs/images/word-ribbon.png)

## 安装 v1.1.0 或从 v1.0.0 升级

请下载 **Excelink-v1.1.0-Windows.zip** 和 **SHA256SUMS.txt**。在下载目录打开 PowerShell，运行以下命令，将结果与校验文件中同名 ZIP 的值比对。

```powershell
Get-FileHash .\Excelink-v1.1.0-Windows.zip -Algorithm SHA256
```

校验一致后完整解压。保存文档并退出 Word，运行 **Check.bat**。看到 `CHECK OK` 后运行 **Install.bat**，核对信息并输入 `Y`。从 v1.0.0 升级无需先卸载。再次运行 **Check.bat**，看到 `MATCH` 即表示插件文件与注册信息都匹配 v1.1.0。已安装 v1.1.0 的用户可直接下载新版指南，无需重装。

## 用示例跑一次

1. 复制 [examples](examples) 文件夹，保持三个文件在一起。打开副本里的 **财报.docx**，在 **Excelink** 选项卡点击 **监测字段**。确认后，4 处标记会转换成 Word 内容控件。
2. 在功能区点击 **批量导入映射**，或在右侧窗格点击 **批量导入映射文件**，选择 **字段映射.xlsx**。核对来源是 **财报底稿.xlsx**。同名标记只需一条映射，正文和表格的 `{{AUDIT}}` 都会读到 120000。
3. 在底稿副本将 **费用明细!B4** 改为 128000，保存并关闭 Excel。在 Word 点击 **更新全文档**，检查两处审计费。要显示为 128,000，选中任一处 **AUDIT**，选择 **Number**、0 位小数和千分位符，点击 **应用格式到同名字段** 后保存文档。同名字段会一起更新。

![更新后的两处审计费和保持不变的其他费用](docs/images/updated.png)

## 审阅时，三个按钮有什么区别？

<img align="right" src="docs/images/field-editor.png" width="280" alt="窗格内的单元格来源、当前值、回写和数字格式">

| 操作 | 改动范围 |
| --- | --- |
| 更新 Word | 只修改当前文档的同名字段，适合试算或讨论。 |
| 回写 Excel | 核对后仅写入一个获准的输入格，保留备份。Word 不会跟着改。 |
| 更新全文档 | 重新读取已保存的底稿，刷新已映射字段。未映射项保留。 |

**刷新会覆盖 Word 中的临时调整。** 在可编辑文档中，点击 **更新全文档** 后立即按一次 `Ctrl+Z`，即可整批撤销本次 Word 更新。已写入 Excel 的值不会随之撤销。

双击右侧列表可定位到正文或表格，单击可查看来源和显示格式。字体与段落仍在 Word 里设置。窗格可按待映射、可回写或损坏链接筛选；点击底部状态可查看完整诊断。

Excelink 通过 Word 原生内容控件和文档变量保存链接。更新由用户触发，没有常驻的双向同步。保存过链接的文档可能包含底稿路径和数值，分享前请检查。一条损坏的链接会被隔离，不会阻止其他字段刷新。

<br clear="right">

## 自己定义字段

在 Word **正文或表格**里输入 `{{字段名}}`。页眉、页脚、文本框和脚注目前不会扫描。字段名支持中文、字母、数字和下划线，后续字符还可用点号和短横线，最多 50 个字符。匹配时忽略大小写。

复制示例映射表，保留工作表名 **Mapping**。映射文件可以是 `.xlsx` 或 `.xlsm`。在 **B3** 填同目录底稿文件名，或留空并在导入时选择底稿。第 5 行为列名，第 6 行起每个字段一行。

| id | sheet | cell | writable |
| --- | --- | --- | --- |
| AUDIT | 费用明细 | B4 | false |
| ADVICE | 费用明细 | B5 | |
| OFFICE | 费用明细 | B6 | |

- 工作表名和地址同时留空会跳过该行。地址使用单个 A1 格式的单元格。
- `writable` 列可选。省略或填 `false` 时保持只读。只有明确写成 `true` 或 `1` 的字段会开放回写申请。
- 映射表里多出来、Word 中尚未出现的字段名会提示未使用，不会因此整单失败。
- 仍可用 UTF-8 CSV 开放回写。中文 Excel 默认另存的 GBK/ANSI CSV 也可导入；无法识别时请改存 **CSV UTF-8**。

```csv
id,sheet,cell,writable
AUDIT,费用明细,B4,true
```

回写前保存并关闭底稿。核对路径、输入格和新旧值后确认。程序先在候选副本上验证，替换时保留同目录的 `.backup-*.xlsx`。回写失败会尽量删除候选文件。回写后再点 **更新全文档**。请按底稿的保密要求管理备份。

对于没有公式、定义名称或其他复杂内容的简单底稿，已有数值格的常规数值修改会直接写入候选副本，无需启动后台 Excel。含公式的底稿仍由桌面 Excel 打开并保存，以便按工作簿计算设置更新公式结果。

空单元格在 Word、窗格和导出的 PDF 中均留空，Excel 省略空格子也能正常导入。公式没有缓存结果、地址无效或工作表不存在时，仍会跳过并保留 Word 原值。日期按底稿的常用日期和时间格式显示，例如 `yyyy/mm/dd` 或 `yyyy年m月d日`。内置短日期和月份名称受本机区域设置影响。未支持的复杂格式回退到标准日期或时间，无法完全复现 Excel 的区域和条件格式。

## 演示视频

[下载 Excelink v1.1.0 实机演示（75 秒，竖屏 MP4）](https://github.com/Aiys-explore/Excelink/releases/download/v1.1.0/Excelink-demo.mp4)

同一笔审计费在正文和表格里各出现一次。看如何统一两处格式、用一次 Ctrl + Z 撤销全文刷新，再筛选可回写字段，把 128,000 写入底稿并刷新报告。最后模拟一条链接损坏，演示如何查看诊断。

[![Excelink v1.1.0 实机演示，正文和表格同步更新审计费，点击下载完整视频](docs/images/preview-v1.1.0.gif)](https://github.com/Aiys-explore/Excelink/releases/download/v1.1.0/Excelink-demo.mp4)

动图为 24 秒节选。视频和动图使用虚构示例数据，取自 Windows 桌面版 Word 和 Excel 的实际操作，局部放大并压缩了等待时间。点击指示和高亮框为后期添加。

## 环境与限制

- Windows 桌面 Word、.NET Framework 4.8、Windows PowerShell 5.1。已在 64 位 Windows 桌面 Word 验证。未实测 32 位 Office。Mac、网页版 Word 和移动版不支持 COM 加载项。
- 读取本地 `.xlsx`、`.xlsm` 已保存的值。公式需要在 Excel 中重算并保存。旧式 `.xls` 只读，需要桌面 Excel；不能回写。只使用可信的文档、底稿与映射。
- 回写限本机固定磁盘上的普通 `.xlsx`。`.xlsm`、公式、受保护或合并单元格、原值已变更、含数据连接、只读文件，以及 OneDrive 等同步盘或重解析路径会阻止写入。跨电脑迁移时重新检查来源路径和回写权限。
- 监测字段只扫描主文档正文和表格，不包括页眉页脚、文本框与脚注。
- BAT 调用可审阅的 PowerShell 脚本，仅为当前用户注册 COM 类，程序放在 `%LOCALAPPDATA%\Excelink`。安装包不带 EXE 安装器或 Microsoft DLL。脚本与插件未签名，受管理设备请先由 IT 审核。若提示策略或签名限制，保留安全设置并联系 IT。
- 运行 **Check.bat** 前请先保存并退出 Word（包括后台实例）。检查通过后再安装，安装后可再次检查 `MATCH`。要回退，关闭 Word，用**当前版本**安装包运行 **Restore.bat**，确认后恢复该次安装前的注册值。若 Word 曾把加载项的 `LoadBehavior` 改成 `2`，仍可用同一安装包回退。程序文件和文档保留。从 v1.0.0 升级到 v1.1.0 后，Restore 回到升级前的 v1.0.0 注册；若要回到更早状态，再使用 v1.0.0 安装包的 Restore。

## 从源码构建

**[v1.1.0](https://github.com/Aiys-explore/Excelink/tree/v1.1.0) 是冻结的正式基准。后续开发与实机测试使用 `develop` 分支的 DEV 包。** [发布页](https://github.com/Aiys-explore/Excelink/releases/tag/v1.1.0) 的 Source code（ZIP 和 tar.gz）包含源码、使用指南、截图和演示动图。Windows 安装包和完整演示视频可在同一页面单独下载。

安装 Visual Studio Build Tools 的 MSBuild 和 .NET Framework 4.8 开发工具，准备 Office 与 Extensibility 互操作程序集。用 Windows PowerShell 在源码根目录运行以下命令。非默认安装位置可通过参数指定。

```powershell
.\Build.ps1
# 自定义引用路径
.\Build.ps1 -OfficePath 'D:\Interop\office.dll' -ExtensibilityPath 'D:\Interop\extensibility.dll'
```

默认版本来自 `src/Excelink.csproj` 的 `ExcelinkVersion`。可在上述命令后加 `-Version 1.2.2` 显式指定开发版本。脚本会校验 DLL 的程序集、文件和产品版本，再生成对应版本的安装脚本与 ZIP。

默认输出 `dist/Dev/v<版本>-<摘要>/ExcelinkDev-v<版本>-Windows.zip`。同一构建再次打包会使用新的子目录。解压后依次运行 `Check-Dev.bat`、`Install-Dev.bat` 和 `Start-Dev.bat`。开发包不含正式版安装或回退入口。正式版发布构建须显式传入 `-Channel Release`，输出到 `dist/Release/`，不会更新 GitHub 或本机安装。

单元测试可在不启动 Word 和 Excel 的情况下运行。

```powershell
dotnet test tests\Excelink.Tests.csproj
```

[MIT License](LICENSE) · 欢迎通过 Issues 提交复现步骤。请使用虚构数据，去除账号、路径和真实业务信息。
