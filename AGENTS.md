# Excelink 开发与实机测试

- 冻结基准为 v1.1.0。日常开发从 develop 开始，默认构建 DEV。未经明确发布授权，不改 main、发布附件或已发布标签。
- 运行 dotnet test tests/Excelink.Tests.csproj 和默认 Build.ps1。实机测试按照 docs/Development.md，仅用 Start-Dev.bat 新建的 Word 进程及 Excelink DEV 窗格。先验证 PID、窗口、文档和来源副本，再触发写操作。测试窗口必须只显示 DEV 窗格，若同时看到正式版窗格则停止测试。
- 日常正式版仅做只读比对。不要切换其 COM 连接、改注册、运行正式版安装或回退、关闭用户 Office 窗口。正式版变更测试放在独立测试环境。
