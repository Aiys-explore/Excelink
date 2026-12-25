# Excelink DEV 使用与验证

[DEV 一键升级与离线回退](Updates.md) · 首次使用请完整解压 DEV 1.2.2 或更高版本，使用新包内的启动器。

日常写报告使用 v1.2.0 正式版。开发和实机回归在 `develop` 分支进行，只用 DEV 包和测试副本。两版可以装在同一台 Windows 电脑、同一用户下。

## 启动一次测试

1. 在源码根目录运行 `.\Build.ps1`，或完整解压开发包 `ExcelinkDev-v<版本>-Windows.zip`。不要从压缩包内直接运行。默认输出位置为 `dist\Dev\v<版本>-<摘要>\`，重复打包时目录名可能附加随机后缀。
2. 在 `ExcelinkDev` 目录运行 `Check-Dev.bat`。首次安装或更换构建时运行 `Install-Dev.bat`，核对目标为 Excelink DEV，输入 `Y`。再次检查应显示 `DEV MATCH`。使用同一包重复安装不会重复注册。
3. 运行 `Start-Dev.bat`。程序另开一个 Word 进程，将示例复制到 `%LOCALAPPDATA%\ExcelinkDev\Workspaces\<随机目录>\`，打开 `财报-DEV.docx`。每次启动使用新目录，一次只允许一个测试会话。
4. 只在左侧深色标题 **Excelink DEV / 仅测试副本** 下操作。窗格隐藏时，从 **Excelink DEV → 打开联动面板** 进入。启动器确认 DEV 窗格就绪且正式版窗格已隐藏或未加载后，才显示测试窗口。切换测试副本时会重新检查。正式版加载项仍可保持连接，功能区里可能仍有正式版选项卡。普通 Word 窗格照常显示。若 8 秒内无法确认，启动器会停止本次启动。请检查 DEV 包与正式版版本，勿手动切换加载项连接。
5. 点击 **监测字段**，确认识别 4 处。点击 **批量导入映射文件**，选择同一目录的 `字段映射.xlsx`。回写测试可先在映射表 Mapping 的 D5 填 `writable`、D6 填 `TRUE` 并保存，关闭 Excel 后再导入。选择 AUDIT，将 120000 改为 128000 并回写。核对副本底稿 B4，再点 **更新全文档** 核对两处数值。
6. 关闭测试 Word 即结束会话。测试文档、回写备份会保留。再次测试历史副本时，先启动新 DEV 窗口，再在该窗口内打开原测试目录中的文件。

DEV 只接受 Workspaces 目录内已保存的本地文档、映射和底稿。先复制脱敏样例，将映射的来源改到副本。目录外文件、网络路径、未保存文档和重解析点会被拒绝。不要使用指向原件的链接或在开发窗口编辑日常文档。这些检查用于防止误操作，不能替代虚拟机对不可信代码的隔离。

## 两版如何区分

| 项目 | 日常正式版 | 开发版 |
| --- | --- | --- |
| 程序目录（相对 %LOCALAPPDATA%） | Excelink | ExcelinkDev |
| 程序集 | Excelink.dll | ExcelinkDev.dll |
| Word 加载项 | Excelink.Word.Connect | ExcelinkDev.Word.Connect |
| 任务窗格 | Excelink.Word.TaskPane | ExcelinkDev.Word.TaskPane |
| 默认启动 | Word 启动时加载，LoadBehavior=3 | LoadBehavior=0，启动器仅放行新进程 PID |
| 文档标记 | EXCELINK3&#124; | EXCELINKDEV3&#124; |
| 文档变量 | EXCELINKL_ | EXCELINKDEVL_ |

两版各有独立的 COM 类标识、选项卡、来源变量和输出目录。即使版本数字相同，也要按 DEV 标识区分。请勿在 Word 的 COM 加载项对话框手动勾选 DEV。普通 Word 不应连接开发版。自动化先核对启动器输出的 PID、文档目录和 Excelink DEV 窗格，再定位按钮。不要按全桌面第一个同名按钮操作。

## 升级、卸载与恢复

- **开发版**　先关闭测试 Word。用新包的 `Install-Dev.bat` 升级，或用当前包的 `Uninstall-Dev.bat` 输入 `Y` 卸载。只移除匹配的开发版注册及 DLL，保留测试文件。回到旧构建时用保留的旧 DEV 包重装。文件校验失败、注册项不匹配或版本不符时先核对对应的安装包，勿手改正式版注册表。
- **正式版**　使用 GitHub v1.2.0 正式包，按正式指南安装。`Restore.bat` 恢复安装前的注册状态，从旧版升级的用户会回到旧版。
- **单独移除正式版**　只在明确要卸载正式版时使用。冻结的安装包不含新工具。在 develop 源码根目录运行下列命令，传入当初安装的正式包解压目录。默认只检查。若确实要卸载，保存并退出全部 Word，追加 `-Uninstall`，核对路径后输入 `UNINSTALL`。工具会核对已安装 DLL、注册和版本，在正式版目录备份 DLL 和注册值，移除匹配的正式版，保留 DEV 和文档。需要恢复时用对应的正式包安装。日常开发不要执行正式版变更。

```powershell
.\installer\Uninstall-Release.ps1 -Package 'D:\Packages\Excelink'
```

## 验证一键升级

用带新启动器的低版本 DEV 测试构建，配合已发布的更高版本 DEV 预发布包。在窗格点击「升级到…」，等校验完成后先取消，确认版本未变。再点一次，确认关闭测试 Word 前仍为旧版。退出后从同一入口重开，在「版本更新」确认目标版本。再用原包独立更新器回退。补测点击后立即退出、离线、无新版及正常退出后无更新进程残留。未取得授权时不要发布测试包。

## 交付前检查

```powershell
dotnet test tests\Excelink.Tests.csproj
.\Build.ps1
# 将路径换成上一步实际输出的解压目录
.\tests\Test-DevPackage.ps1 -Package 'D:\Packages\ExcelinkDev'
```

用普通 Word 打开空白文档，再启动 DEV。确认两个 PID 不同，普通窗口只显示正式版窗格，测试窗口从首次显示起只显示 DEV 窗格。来回切换两个测试副本，再关闭其中一个，确认没有出现第二个 Excelink 窗格。确认测试窗口能完成上述回写，且测试期间拒绝卸载。确认切换到目录外文档时 DEV 窗格消失，退出后再做 DEV 卸载和重装。核对正式版文件摘要、注册和普通窗口内容在前后保持一致。正式版安装与卸载的破坏性测试使用独立临时注册和文件副本。

`.\Build.ps1 -Channel Release` 仅供显式正式构建，产物在 `dist\Release`。开发构建和测试不移动已发布标签，不更新发布附件。交付正式版前执行 tests/Test-ReleasePackage.ps1，校验正式版不含独立 EXE。
