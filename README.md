# Excelink

**在 Word 里写报告，让正文和表格引用同一格 Excel 数据。**

财报审阅到第三轮，正文里的审计费已经改成 128,000，表格和底稿却还停在 120,000。Excelink 把数字和来源放在 Word 右侧，让你看清每一处引用，再决定改报告、回写底稿，还是从底稿更新全文。

[下载 Windows 安装包](https://github.com/Aiys-explore/Excelink/releases/download/v1.0.0/Excelink-v1.0.0-Windows.zip) · [安装与使用指南](docs/Excelink-Guide.pdf) · [75 秒视频演示](https://github.com/Aiys-explore/Excelink/releases/download/v1.0.0/Excelink-demo.mp4) · [版本与校验值](https://github.com/Aiys-explore/Excelink/releases/tag/v1.0.0)

![Excelink 在 Word 中的功能区、正文标记与字段窗格](docs/images/word-ribbon.png)

## 用示例跑一次

1. 将安装包完整解压到本地文件夹。保存并关闭 Word，运行 **Check.bat**，看到 `CHECK OK` 后运行 **Install.bat**。核对信息并输入 `Y`。
2. 复制 [examples](examples) 文件夹，保持三个文件在一起。打开副本里的 **财报.docx**，在 **Excelink** 选项卡点击 **监测字段**。确认后，4 处标记会转换成 Word 内容控件。
3. 点击 **批量导入映射**，选择 **字段映射.xlsx**。核对来源是 **财报底稿.xlsx**。同名标记只需一条映射，正文和表格的 `{{AUDIT}}` 都会读到 120000。
4. 在底稿副本将 **费用明细!B4** 改为 128000，保存并关闭 Excel。在 Word 点击 **更新全文档**，检查两处审计费。要显示为 128,000，可逐项选择 **Number**、0 位小数和千分位符，应用格式后保存文档。

![更新后的两处审计费和保持不变的其他费用](docs/images/updated.png)

## 审阅时，三个按钮有什么区别？

<img align="right" src="docs/images/field-editor.png" width="280" alt="窗格内的单元格来源、当前值、回写和数字格式">

| 操作 | 改动范围 |
| --- | --- |
| 更新 Word | 只修改当前文档的同名字段，适合试算或讨论。 |
| 回写 Excel | 核对后仅写入一个获准的输入格，保留备份。Word 不会跟着改。 |
| 更新全文档 | 重新读取已保存的底稿，刷新已映射字段。未映射项保留。 |

**刷新会覆盖 Word 中的临时调整。** 先处理需要保留的审阅意见。双击右侧列表可定位到正文，单击可查看来源和显示格式。字体与段落仍在 Word 里设置。

Excelink 通过 Word 原生内容控件和文档变量保存链接。更新由用户触发，没有常驻的双向同步。保存过链接的文档可能包含底稿路径和数值，分享前请检查。

<br clear="right">

## 自己定义字段

在 Word 正文或表格里输入 `{{字段名}}`。字段名支持中文、字母、数字和下划线，后续字符还可用点号和短横线，最多 50 个字符。匹配时忽略大小写。

复制示例映射表，保留工作表名 **Mapping**。在 **B3** 填同目录底稿文件名，或留空并在导入时选择底稿。第 5 行为列名，第 6 行起每个字段一行。

| id | sheet | cell |
| --- | --- | --- |
| AUDIT | 费用明细 | B4 |
| ADVICE | 费用明细 | B5 |
| OFFICE | 费用明细 | B6 |

- 工作表名和地址同时留空会跳过该行。地址使用单个 A1 格式的单元格。
- Excel 映射默认只读。若确实需要回写，请先在副本中设置并核对 Excel 来源，另行导入如下 UTF-8 CSV。只有明确标记的字段会开放回写申请。

```csv
id,sheet,cell,writable
AUDIT,费用明细,B4,true
```

回写前保存并关闭底稿。核对路径、输入格和新旧值后确认。程序先在候选副本上验证，替换时保留同目录的 `.backup-*.xlsx`。回写后再点 **更新全文档**。请按底稿的保密要求管理备份。

## 演示视频

[![点击观看 Excelink 的完整竖屏演示](docs/images/preview.gif)](https://github.com/Aiys-explore/Excelink/releases/download/v1.0.0/Excelink-demo.mp4)

[下载 75 秒竖屏 MP4](https://github.com/Aiys-explore/Excelink/releases/download/v1.0.0/Excelink-demo.mp4) · 视频和截图使用虚构数据，界面局部经过裁切和脱敏。

## 环境与限制

- Windows 桌面 Word、.NET Framework 4.8、Windows PowerShell 5.1。已在 64 位 Windows 桌面 Word 验证。未实测 32 位 Office。Mac、网页版 Word 和移动版不支持 COM 加载项。
- 读取本地 `.xlsx`、`.xlsm` 已保存的值。公式需要在 Excel 中重算并保存。旧式 `.xls` 读取和回写需要桌面 Excel。只使用可信的文档、底稿与映射。
- 回写限本地可写的 `.xlsx`。公式、受保护或合并单元格、原值已变更、含数据连接等情况会阻止写入。跨电脑迁移时重新检查来源路径和回写权限。
- BAT 调用可审阅的 PowerShell 脚本，仅为当前用户注册 COM 类，程序放在 `%LOCALAPPDATA%\Excelink`。安装包不带 EXE 安装器或 Microsoft DLL。脚本与插件未签名，受管理设备请先由 IT 审核。若提示策略或签名限制，保留安全设置并联系 IT。
- 安装后再次运行 **Check.bat** 查看 `MATCH`。要回退，关闭 Word，用同一安装包运行 **Restore.bat**，确认后恢复安装前的注册值。程序文件和文档保留。

## 从源码构建

安装 Visual Studio Build Tools 的 MSBuild 和 .NET Framework 4.8 开发工具，准备 Office 与 Extensibility 互操作程序集。用 Windows PowerShell 在源码根目录运行以下命令。非默认安装位置可通过参数指定。

```powershell
.\Build.ps1
# 自定义引用路径
.\Build.ps1 -OfficePath 'D:\Interop\office.dll' -ExtensibilityPath 'D:\Interop\extensibility.dll'
```

两条命令任选其一。脚本编译 [C# 源码](src)，嵌入所需的互操作类型，将 DLL 的 SHA-256 写入[安装脚本模板](installer/Excelink.ps1.in)，生成 `dist/Excelink-v1.0.0-Windows.zip`。再次构建前请移走原有 dist 目录。要安装请使用 Releases 的 Windows ZIP，GitHub 自动生成的源码 ZIP 不包含编译好的插件。

[MIT License](LICENSE) · 欢迎通过 Issues 提交复现步骤。请使用虚构数据，去除账号、路径和真实业务信息。
