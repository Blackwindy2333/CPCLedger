# 党员台账管理系统 v2.0

一个面向单党支部的离线桌面台账系统：WinForms + .NET Framework 4.8 + SQLite。数据只保存在本机，不联网、不上传。覆盖党员精简档案、按月党费登记与汇总、支委会/学习活动与民主评议、党建经费与党费两本账、历年与当年结余、提醒、Excel/Word 导出导入、纯数据库备份恢复以及可选的本地启动密码。

> 交付文档：[部署到 Win7](docs/部署到Win7.md) · [用户操作手册](docs/用户操作手册.md) · [决策记录](docs/决策记录.md)

## 1. v2.0 功能范围

- **党员信息**：姓名、身份证号、联系电话、工作单位、行政职务、单位地址、入党时间、进入本支部日期、转出本支部日期、备注共 10 项；身份证脱敏可切换；删除前显示级联影响的党费/出席/评议/豁免数并在单事务清除（不删收支）。
- **党费收缴**：每人每月最多一行；金额手填不舍入，已缴/未缴/“/”空缺三态；单月登记、年度矩阵、单人/单月/支部年度汇总和对应 Excel/Word 导出；连续未缴分级提醒（“/”跳过不中断）。
- **支委会与活动**：支委会独立台账与专属记录格式；普通活动支持计划/已开展/已取消、组织生活统计、民主评议、按支委名单或全部在册党员带入出席；“复制为计划”；不提供法定人数/表决票数判断；无附件、无照片。
- **两本账**：党建经费、党费各有分类、期初和流水，另可合并查看；分类增改停用、改名校验快照、超结余提醒不阻断、活动删除仅置空关联；五项年度指标与逐年结余表，Excel/Word 导出。
- **提醒与首页**：三类提醒（党费连续未缴、未参加组织生活、当月入党周年），四张概况卡、快捷入口和启动提醒窗口。
- **数据安全**：可选 PBKDF2 启动密码、日志强制脱敏、日志轮转清理、启动/手动数据库备份、完整性及版本校验、恢复前安全备份与失败回滚。
- **其他**：纯空白首次初始化向导、活动类型/收支分类字典、任务导出提醒脱敏确认、纯数据库 `.db` 备份（无照片、无 zip、无转接/上缴模块）。

完整的“为什么这样做”见[决策记录](docs/决策记录.md)，日常操作见[用户操作手册](docs/用户操作手册.md)。

## 2. 目录结构

```text
PartyLedger.sln / build.cmd / verify.cmd
src/PartyLedger/
  Program.cs                  启动顺序：目录→建库→日志清理→启动备份→密码门→主窗体
  Core/                       DbContext、建库初始化、AppPaths、Logger、AppServices
  Models/                     领域模型与查询 DTO
  Data/                       9 个参数化仓储与事务重载
  Services/                   党员、党费、活动、经费、提醒、密码、备份、清理、导入导出服务
  Export/                     OpenXML WordBuilder 与 ClosedXML ExcelBuilder
  UI/                         MainForm、7 个页面、对话框、Theme
  Sql/V1__init.sql            10 张业务表的唯一结构来源
  app.manifest / App.config / NLog.config / Properties
tests/PartyLedger.Tests/      xUnit 集成/单元/导出解析/STA UI 冒烟测试
scripts/                      build-release.ps1 / verify-release.ps1
redist/                       VC++ 2015–2022 x86 运行库（兜底）
docs/                         部署、用户手册、决策记录
```

## 3. 环境要求（开发机）

- Windows 10/11（发布目标含 Windows 7 SP1 + SHA-2 补丁 + .NET Framework 4.8）。
- Visual Studio 2022/2026 或 Build Tools，含 MSBuild 与 .NET Framework 4.8 Developer Pack；测试需 vstest.console。
- PowerShell 5.1+；首次 NuGet 还原需网络或本地包缓存。
- .NET Framework 4.8、C# 7.3、WinForms；主工程经典 csproj，支持 `Debug|x86`、`Release|x86`、`Release|x64`。

## 4. 构建与运行

### 4.1 一键脚本

```bat
:: 双击显示交互菜单；命令行可传任务开关（-NoPause 用于 CI/自动化）
build.cmd -BuildX86 -NoPause
build.cmd -BuildX64 -NoPause
build.cmd -VerifyX86 -NoPause
verify.cmd x86
```

`scripts/build-release.ps1` 会自动查找 MSBuild（优先 `MSBUILD_EXE` 环境变量），编译前按需使用 NuGet 源（华为云镜像优先、失败回退），分别构建 `Release|x86`/`Release|x64` 到 `src/PartyLedger/bin/<平台>/Release/`，然后调用 `scripts/verify-release.ps1` 做交付自检。绿色版就是把该 Release 目录整体复制到任意**可写**位置，双击 `PartyLedger.exe`。

### 4.2 直接命令（调试/复现）

```powershell
$msbuild = 'D:\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe'
& $msbuild .\PartyLedger.sln /t:Build /p:Configuration=Debug /p:Platform=x86 /m:1 /nologo /v:minimal
```

构建产物：`src/PartyLedger/bin/x86/Debug/PartyLedger.exe`（及依赖 DLL）。不要只复制 exe，必须复制整个输出目录。

## 5. 自动化测试

测试工程 `tests/PartyLedger.Tests/PartyLedger.Tests.csproj`（net48、x86、xUnit，禁止并行执行共享数据库测试）已加入解决方案。

```powershell
$msbuild = 'D:\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe'
$vstest  = 'D:\Microsoft Visual Studio\18\Community\Common7\IDE\Extensions\TestPlatform\vstest.console.exe'
& $msbuild .\tests\PartyLedger.Tests\PartyLedger.Tests.csproj /t:Build /p:Configuration=Debug /p:Platform=x86 /m:1 /nologo /v:minimal
& $vstest .\tests\PartyLedger.Tests\bin\x86\Debug\net48\PartyLedger.Tests.dll /Platform:x86 "/Logger:console;verbosity=normal"
```

`build.cmd -RunTests -NoPause` 完成 Release x86 构建、交付自检并运行全套测试。测试使用临时目录/临时数据库，不读写真实用户数据目录。

### 5.1 交付测试结果

- **验证时间与环境**：2026-12-26，Windows 11（Windows NT 10.0.26300.0）、Visual Studio 18 Community MSBuild、.NET Framework 4.8、xUnit 2.9.2。
- **高 DPI 修复前基线（Debug | x86）**：标准 MSBuild 构建 exit 0、0 个编译错误；`vstest.console.exe` 全量运行 `测试总数: 67 / 通过数: 67 / 失败数: 0`，总时间 24.3227 秒，exit 0（测试工程有 38 条 xUnit 分析器风格告警，产品工程无告警）。
- **高 DPI 修复后 Release | x86**：`build.cmd -RunTests -NoPause` exit 0（构建 Release x86 → 交付自检 → `vstest`），`测试总数: 68 / 通过数: 68 / 失败数: 0`，总时间 29.4255 秒。
- **高 DPI 修复后 Release | x64**：`build.cmd -BuildX64 -RunTests -NoPause` exit 0（重建 Release x86 → Release x64 → 双平台交付自检 → `vstest`），`测试总数: 68 / 通过数: 68 / 失败数: 0`，总时间 29.2234 秒。交付项目位于 `D:\WorkBuddyWorkspace\PartyLedger`，绿色产物位于 `D:\WorkBuddyWorkspace\PartyLedger\src\PartyLedger\bin\x86\Release\`。
- **交付目录最终复验（2026-12-26 21:21）**：在 `D:\WorkBuddyWorkspace\PartyLedger` 内执行 `build-release.ps1 -NoPause -BuildX64 -RunTests`，exit 0，Release x86/x64 均重新构建并通过自检，`测试总数: 68 / 通过数: 68 / 失败数: 0`，总时间 29.7466 秒；交付目录产物：x86 722,432 字节 / 21:21:07，x64 721,920 字节 / 21:21:12。
- **覆盖范围**：计划 §14.2 的 A1–A20、B21–B30、C31–C40、D41–D49、E50–E56 共 56 组全部自动化覆盖。实际 68 个测试方法 = A 组 20 + B/C 组 20 + D 组 Excel 8 + D49 Word 10 + E 组安全/备份 6 + E56 STA 冒烟 1 + 主程序回归 2 + 高 DPI 回归 1（T57）。测试使用独立临时目录与临时 SQLite 库；恢复测试以可注入回调代替真实重启。
- 完整命令、耗时、Release 自检、两次干净启动的日志与数据库核验结果见[验证记录](docs/验证记录.md)。

测试覆盖（按计划 §14.2 编号）：

| 组 | 编号 | 范围 | 测试文件 |
|---|---|---|---|
| A | 1–20 | 党员校验/删除、党费三态与保存、汇总、连续未缴、提醒、密码 | `TestA_MemberDuesTests.cs` |
| B | 21–30 | 支委会/活动校验保存、出席带入、统计、评议 | `TestBC_ActivityFundTests.cs` |
| C | 31–40 | 两账余额、超结余、分类、年度结余指标与导出数据 | `TestBC_ActivityFundTests.cs` |
| D | 41–49 | Excel 各工作簿/工作表列头、党员导入预览与错误、Word 双版式与字体 | `TestD_ExcelWordTests.cs`、`D_Word_WordExportTests.cs` |
| E | 50–56 | 备份命名/清理/校验/恢复、日志清理与脱敏、红线静态检查、7 页与对话框 STA 冒烟 | `TestE_BackupUiTests.cs`、`E_UiSmokeTests.cs` |
| 补充（高 DPI） | T57 | 200% 缩放下只缩放一次、表格行高/表头、固定列与主窗体控件尺寸回归 | `F_HighDpiUiTests.cs` |

## 6. 发布与 Win7 交付

1. 在开发机运行 `build.cmd -BuildX86`（及 `-BuildX64` 需要时）得到 Release 目录；`verify-release.ps1` 验证 20 项必需文件、exe 的 PE 机器类型（x86=0x14C，x64=0x8664）、`.NETFramework,Version=v4.8` 目标标记、`supportedRuntime v4.0/net48`、四个绑定重定向、`PerMonitorV2` 与 app.manifest 的 Win7 GUID/无重复 DPI 节点。
2. 将整个 `src\PartyLedger\bin\x86\Release\` 复制到干净的临时目录运行：首次启动自行创建 `Data`、`Backup`、`Logs`、`Export` 与 `Data\party.db`（不创建 `Attachments`），日志应显示 `64bit进程 = False` 且无 Error；第二次启动生成 `auto_*.db` 自动备份。
3. Win7 目标机先按[部署到 Win7](docs/部署到Win7.md)安装 SP1、SHA-2 补丁、.NET Framework 4.8 并重启；Office/WPS 与字体按文档说明准备。VC++ 运行库位于 `redist\vcredist_x86.exe` 作为兜底。
4. 本机没有 `dumpbin`，未在 Win7 实机验证；部署文档已如实注明，不编造导入表或实机结果。

### 6.1 本次交付验证记录

- **Release x86（高 DPI 修复后）**：`build.cmd -RunTests -NoPause` 完成 Release x86 构建、交付自检与测试（exit 0），`PartyLedger.exe` 722,432 字节，生成时间 2026-12-26 21:18:42；PE Machine=0x014C、目标框架 v4.8；`verify-release.ps1 -Platform x86` 的 20 项必需文件、绑定重定向、PerMonitorV2 与 Win7 manifest 检查全部通过。
- **Release x64（高 DPI 修复后）**：`build.cmd -BuildX64 -RunTests -NoPause` 构建成功（exit 0），`PartyLedger.exe` 721,920 字节，生成时间 2026-12-26 21:18:45；PE Machine=0x8664、目标框架 v4.8；`verify.cmd x64` 的 20 项文件与配置检查全部通过。
- **高分辨率验证**：在 Windows 11、系统缩放 200% 的真实进程（`ProcessDpiAwareness=PerMonitorV2`、`Dpi=192`）中逐页构造主窗体并 `DrawToBitmap` 比对，修复标题栏/正文清晰度、首页卡片截断、表格行高和表头、固定列、设置输入框宽度及底部状态栏的问题；T57 锁定关键度量。筛选栏在 200% 下允许自动换行，支委会页较窄的关联经费表保留横向滚动。
- **干净目录首启（Release x86 最终产物，24 个文件、32,186,906 字节）**：复制到 `%TEMP%\PartyLedger-CleanVerify` 后启动，标题为“党员台账管理系统”、进程存活且响应；未出现 `Attachments` 目录，未生成自动备份。`Data\party.db` 139,264 字节，`PRAGMA integrity_check=ok`、`user_version=1`、10 张业务表；预置 `AppSetting=23`、`ActivityTypeDict=9`、`FundCategory=22`，其余业务表均 0 行。日志包含目标框架、`64bit进程 = False`、干净目录 `BaseDir`、“数据库初始化完成，user_version=1”“首次新建数据库跳过自动备份”“主窗体显示，应用启动完成”，WARN/ERROR/FATAL 为 0。
- **干净目录第二次启动**：`Backup\auto_20261226_204044.db` 自动生成（139,264 字节，`integrity_check=ok`、`user_version=1`）；日志记录创建自动备份成功及主窗体启动完成，WARN/ERROR/FATAL 为 0。两次验证后均按准确 PID 结束测试进程。
- **验证边界**：本机未对真实 Windows 7 SP1 或 Microsoft Office/WPS 图形界面做人工验收；导出由 OpenXML/ClosedXML 解析与结构断言验证。干净目录验证确认启动、目录、种子库、日志和自动备份，未进行逐页人工点击走查。
- 逐步证据与日志摘录见[验证记录](docs/验证记录.md)。

## 7. 数据与隐私

- 数据库文件：`Data\party.db`；自动备份：`Backup\auto_yyyyMMdd_HHmmss.db`；手动备份默认 `manual_yyyyMMdd_HHmmss.db`；恢复前保护 `safety_beforeRestore_*.db`；通用备份 `PartyLedgerBackup_*.db`。**只有 `auto_*.db` 会按设置份数自动清理**。
- 程序目录必须可写；建议解压/拷贝到非 Program Files 的普通目录。数据库使用 `Journal Mode=Delete`、`Synchronous=Full`、`Pooling=False`（非 WAL），运行中不要手工移动/覆盖数据库；请在关闭程序后复制数据文件，或使用界面备份恢复。
- 默认无启动密码，可在设置中启用；列表身份证默认脱敏；日志不写完整身份证。导出的完整名单 Excel 属于敏感文件，请妥善保管并按单位规定传递。
- 病态/损坏备份会被拒绝且不改当前库；恢复失败自动用安全备份回滚。重要操作前建议额外做手动备份并把备份复制到另一个磁盘。

## 8. 已知边界

- 单机单用户，无并发多端/联网/云同步/权限角色；不保证多进程同时打开同一数据库。
- 不包含删除的转接/党小组/附件照片/党费分档公式/上缴勾稽；这是 v2.0 的明确范围，不是遗漏。
- 报告/文档在 Word/WPS、Excel/WPS 可能有轻微版式差异；字体需本机安装，或改用通用预设。
- 未在真实 Windows 7 机器或实际 Office 安装上做端到端人工验收；已用程序化解析校验导出内容与结构。
- 若发现数据问题，请保留 `Logs` 与 `Backup` 目录并联系维护者，不要反复重装或直接删除数据库。

## 9. 许可

见仓库 [LICENSE](LICENSE)。本系统为内部党务台账辅助工具；涉及党员个人信息与财务数据，请遵循所在党组织的保密与档案管理制度。
