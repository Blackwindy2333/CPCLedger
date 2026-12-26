# 党员台账管理系统 · Windows 7 SP1 部署手册

> 适用版本：v2.0.0（2026-12-26）
> 交付形态：免安装绿色文件夹，双击 `PartyLedger.exe` 运行；目标平台为 .NET Framework 4.8 x86（可在 32/64 位 Windows 7 SP1 上运行，也兼容 Windows 10/11）。

> **诚实验证声明**：本项目在 Windows 11 开发机上完成编译、自动化测试与干净目录启动验证。**本机没有 Windows 7 SP1 实机，未在 Win7 实机上运行过**；Win7 兼容性依据 `v4.8` 目标框架、x86 进程、无 Win8+ API、无 DPI manifest 节点及 Windows 7 `supportedOS` GUID 等静态约束与 Win11 实测推断。正式启用前，请在目标机按本文第一、三、五节逐项自检。

---

## 一、Win7 前置条件与不可颠倒的安装顺序

| 顺序 | 项目 | 要求与验证方式 | 说明 |
|---|---|---|---|
| 1 | Windows 7 **Service Pack 1**（Build 7601） | `Win+R` → `winver`，必须显示「Service Pack 1」 | 非 SP1 无法安装 .NET Framework 4.8 |
| 2 | **KB4490628**（服务堆栈更新） | 「控制面板 → 程序 → 查看已安装的更新」或 `systeminfo` | **先装本补丁并重启**；它更新 Windows 7 的 Windows Update 服务堆栈，为后续 SHA-2 签名更新提供基础 |
| 3 | **KB4474419**（SHA-2 代码签名支持） | 同上；装完**重启** | 跳过它直接装 .NET 4.8，安装程序常报 **`0x800b0109`：已处理证书链，但终止于不受信任的根证书**。原因是 .NET 4.8 安装包使用 SHA-2 签名，而缺少该补丁的 Win7 不信任 SHA-2 代码签名证书链 |
| 4 | **.NET Framework 4.8**（**不是 4.8.1**） | 注册表 `HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full` 的 `Release`（DWORD）**≥ 528040**；装完**重启** | Windows 7 不支持 .NET Framework 4.8.1；本项目强制 `TargetFrameworkVersion=v4.8` |
| 5 | Microsoft Visual C++ 2015–2022 x86 运行库（兜底） | 仅在启动报缺少 `msvcp140.dll` / `vcruntime140.dll` 时运行随包的 `redist\vcredist_x86.exe` | 本包已从参考工程带入 `redist\vcredist_x86.exe`；它属于备用安装包，不随 bin 目录复制 |

### 为什么顺序不能颠倒

1. **SP1 是地基**：.NET 4.8 的安装条件检查会拒绝 RTM/无 SP1 的 Windows 7。
2. **KB4490628 必须早于 KB4474419**：前者更新服务堆栈，后者依赖它才能正确安装。
3. **KB4474419 必须早于 .NET 4.8**：它让系统信任 SHA-2 签名。若跳过它，安装 .NET 4.8 时可能出现 **`0x800b0109`**（证书链终止于不受信任的根证书）。遇到该错误不是 .NET 安装包坏了，应回退到第 3 步安装 KB4474419、重启，再装 4.8。
4. 每一步安装后都重启，避免待重启的 MSI 事务、注册表挂起变更或文件锁定导致下一项安装失败。

### 查看已安装补丁与 .NET 版本

```powershell
# 在目标机（PowerShell 或 CMD）查看 .NET Framework 4.x Release
reg query "HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" /v Release

# 查看系统版本（也可用 Win+R → winver）
systeminfo | findstr /B /C:"OS Name" /C:"OS Version"
```

`Release` 为 `528040` 或更大（Win7 常见 `528049` 等），且系统为 6.1.7601 SP1 即满足运行时要求。

### 关于 VC++ 运行库与 `dumpbin` 实测

- **实测说明（如实记录）**：在开发机（Visual Studio 18 Community 安装目录与 `PATH`）检索 `dumpbin.exe`，**未找到该工具**，因此**未在本机运行 `dumpbin /dependents`，本文不提供或编造其输出**。随包 `redist\vcredist_x86.exe` 作为备用兜底。
- 如果目标 Win7 首次启动提示缺少 `msvcp140.dll`、`vcruntime140.dll` 或 `concrt140.dll`，双击 `redist\vcredist_x86.exe` 安装 VC++ 2015–2022 x86 运行库后重试。即使不安装，亦不影响导出 Word/Excel（程序本身不需要 Office 或本机 Word/Excel 进程）。

---

## 二、部署运行

1. **复制整个程序目录**：把打包好的 `PartyLedger` 发布文件夹（或 `src\PartyLedger\bin\x86\Release\` 整目录）完整复制到**可写位置**，例如 `D:\党员台账\PartyLedger\`。**不要只复制单个 exe**，也不建议放在 `C:\Program Files\`（普通用户对该目录无写权限，程序无法在 exe 旁创建数据和日志）。
2. **核对文件完整性**：至少确认根目录有 `PartyLedger.exe`、`PartyLedger.exe.config`、`NLog.config`、`System.Data.SQLite.dll`、`x86\SQLite.Interop.dll` 及 ClosedXML / OpenXml / NLog 等托管 DLL。发布自检脚本 `scripts\verify-release.ps1` 会核对 20 项必需输出，详见第四节。
3. **双击 `PartyLedger.exe`**。首次启动自动在 exe 同级目录创建且只创建四个运行目录：
   - `Data\`：主数据库 `party.db`（全部业务数据保存在此单文件）；
   - `Backup\`：自动备份 `auto_*.db`、手动备份 `manual_*.db`、恢复前安全备份 `safety_beforeRestore_*.db` 等；
   - `Logs\`：按天滚动日志 `party-yyyyMMdd.log`；
   - `Export\`：各类导出的 `.xlsx` / `.docx`（也可另存到用户选择的路径）。
   不会创建 `Attachments` 等附件目录，不写注册表，不安装服务，不联网。
4. **首次启动向导**：数据库初始化完成后主窗体显示并弹出「初始化向导」，可填支部全称、支部书记、支委委员名单（每行一名，仅支持真实姓名，不预填任何假人名）、党建经费期初、党费期初；可一键跳过。填入的值保存到 `AppSetting`，期初余额仅进入报表计算，不生成假收支流水。首次数据为**纯空白**：仅预置 23 个设置键、9 个活动类型和 22 个经费分类字典，不含任何演示党员或演示流水。
5. **启动密码**（可选，默认关闭）：在「设置与备份 → 安全设置」启用后，**下次启动先弹登录框**，验证通过才创建主窗体；取消登录即退出。忘记密码的重置步骤见《用户操作手册》与 README（用 SQLite 工具把 `AppSetting` 中 `PasswordEnabled` 改为 `0`，软件不提供 UI 后门）。
6. **打开导出的 Word/Excel**：程序只负责生成 `.docx` / `.xlsx`，不需要本机安装 Office；但在 Win7 上查看、编辑或打印这些文件，需要目标机装有 Microsoft Office 2007 及以上或 WPS Office（任意支持 docx/xlsx 的版本）。详见第三节字体说明。

### 首次启动时程序在做什么（顺序）

1. 初始化 NLog 日志，启用视觉样式并挂接全局异常处理；确定 `AppPaths.BaseDir = AppDomain.CurrentDomain.BaseDirectory`（与快捷方式的“起始位置”无关）。
2. 创建四个运行目录 → 初始化/检查 SQLite 数据库（新建 `Data\party.db`、建 10 张表、写 23 项设置、9 个活动类型、22 个经费分类；外键开启、`user_version=1`）。
3. 清理 `Logs` 使日志总量不超过设置值（默认 32 MB，删除最旧的 `.log`，不删正在使用的文件）。
4. **仅当启动前数据库文件已存在**时，自动生成 `Backup\auto_yyyyMMdd_HHmmss.db` 并只保留最近 10 份 `auto_*.db`；第一次全新启动不生成自动备份。手动备份 `manual_*` 与安全备份 `safety_beforeRestore_*` 永不自动清理。
5. 若 `PasswordEnabled=1`，先登录；校验失败/取消不进入主窗体。
6. 显示主窗体：先做初始化向导（若尚未完成/跳过），再按需弹出提醒（仅党费连续未缴、长期未参加组织生活两类有则弹窗；当月政治生日只在首页与状态栏展示）。

---

## 三、Word/WPS 查看软件与字体

- **生成端**：Word 采用 OpenXML SDK 纯托管拼装，Excel 采用 ClosedXML 纯托管生成，**全程不调用 Office COM、不需要 Word/Excel 进程，不导出 PDF**。因此服务器或未装 Office 的机器也可正常运行和导出。
- **查看端**：Win7 上打开 `.docx` / `.xlsx` 需要 Microsoft Office 2007 及以上或 WPS Office（任一可打开 OOXML 的版本）。也可将导出文件拷贝到装有 Office/WPS 的其他电脑上查看或打印。
- **字体**：
  - 界面统一使用微软雅黑 9F；Windows 7 自带微软雅黑。未改变系统字体缩放时界面亦可用。
  - Word 导出默认显示预设为「黑体标题 + 仿宋正文」，Win7 自带「宋体、黑体、楷体、仿宋、微软雅黑」，开箱可正常显示。
  - 若选用「公文标准预设」（标题 `方正小标宋简体`、正文 `仿宋_GB2312`），目标机未安装这两个字体时 Word/WPS 会以替代字体回退（不报错、不阻断导出）；需要严格公文字形时请在排版电脑自行安装单位取得正版授权的字体。程序检测到缺失字体会提示但不阻断。
  - **Word 表格列宽**按纵向可用宽度 8958 twips、公文纵向 8844 twips、横向 14570 twips 固定设置；不安装字体会影响显示字形，不改变文档结构。
- **查看时请关闭同名文件**：如果 `Export\` 中目标 `.docx/.xlsx` 正被 Word/WPS 打开，再次导出会提示文件被占用；关闭该文件后重试或换一个保存路径。

---

## 四、发布包自检（20 项必需文件）

### 4.1 打包内容

在程序根目录必须存在（非空）以下 20 项（`x86` 为子目录相对路径）：

```text
PartyLedger.exe, PartyLedger.exe.config, NLog.config,
System.Data.SQLite.dll, x86\SQLite.Interop.dll,
ClosedXML.dll, ClosedXML.Parser.dll,
DocumentFormat.OpenXml.dll, DocumentFormat.OpenXml.Framework.dll,
ExcelNumberFormat.dll, Microsoft.Bcl.HashCode.dll,
RBush.dll, RBush.Signed.dll, SixLabors.Fonts.dll,
System.Buffers.dll, System.Memory.dll, System.IO.Packaging.dll,
System.Numerics.Vectors.dll, System.Runtime.CompilerServices.Unsafe.dll,
NLog.dll
```

如发布的是自定义 x64 主工程，则 SQLite 互操作 DLL 位于 `x64\SQLite.Interop.dll`，PE Machine 应为 x64。**正式交付默认使用 x86 绿色产物**（`src\PartyLedger\bin\x86\Release\`）。

### 4.2 自动校验命令

在 Windows 11 开发机或目标机（需 PowerShell 5.1 及以上）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\verify-release.ps1 -Platform x86
```

脚本逐项检查：

- 20 项文件全部存在且长度 > 0；
- `PartyLedger.exe` 的 PE Machine 与 `Platform` 一致（x86=0x014C，x64=0x8664），并含 `.NETFramework,Version=v4.8` 目标框架标记；
- `PartyLedger.exe.config` 的 `supportedRuntime version="v4.0" sku=".NETFramework,Version=v4.8"`、含 `System.Memory` / `System.Buffers` / `System.Runtime.CompilerServices.Unsafe` / `System.Numerics.Vectors` 的 `bindingRedirect`、含 WinForms `PerMonitorV2` 配置；
- `app.manifest` 不包含任何 DPI 节点字样，并含 Win7 `supportedOS` GUID `35138b9a-5d96-4fbd-8e2d-a2440225f93a`；
- 构建过程本身的 MSBuild 目标 `VerifyWin7Compat` 会在每次编译后重复核对目标框架 v4.8、平台 x86/x64、LangVersion 7.3、SQLite.Interop 输出、NLog.config、app.manifest 以及上述 20 项文件。

> 若脚本提示某项缺失，最常见原因是只拷贝了 exe：请从完整 Release 目录重新复制，含 `x86` 子目录、`NLog.config`、`PartyLedger.exe.config` 及所有依赖 DLL。`RBush.Signed.dll` 是 MSBuild 从 `RBush.dll` 复制出的别名副本，不应手工删除。

### 4.3 本次开发机构建与自检记录

见 [README 的“交付测试结果”与“本次交付验证记录”](../README.md#51-交付测试结果)及[验证记录](验证记录.md)（本文不预先写未实际执行的结果）。

---

## 五、首次启动自检清单（目标机逐项勾选）

启动一次后，在程序目录 `Logs\party-yyyyMMdd.log` 中查找；核对以下内容：

- [ ] 程序目录只新增/存在 `Data`、`Backup`、`Logs`、`Export` 四个子目录，**没有** `Attachments` 目录，没有 ZIP 备份包。
- [ ] `Data\party.db` 存在且非空；软件不联网、不写注册表。
- [ ] 日志无 `ERROR`/`Fatal`；日志开头横幅包含主机系统、CLR、目标框架、**`64bit进程 = False`**（使用 x86 包时）、`BaseDir` 为 exe 所在目录。
- [ ] 日志包含数据库初始化/检查通过的信息，以及应用启动成功日志。
- [ ] 关闭程序后**第二次启动**，`Backup\` 出现 `auto_yyyyMMdd_HHmmss.db`；再启动若干次并超过 10 份时只有 `auto_*.db` 被清理，手动备份和安全备份不受影响。
- [ ] 主界面正常显示，左侧 7 个一级菜单按顺序为：首页与提醒、党员信息管理、支部委员会会议、学习会议活动、党费收缴、支部费用收支、设置与备份。无文字乱码、无缺字体造成的方框。
- [ ] 若系统缩放不是 100%，界面文字清晰、控件可操作、弹窗底部按钮未被任务栏遮挡；可正常调整窗口大小。
- [ ] 试录一名党员并保存，重启后仍在；或直接进入各空白页面确认无报错、无演示数据。
- [ ] 导出一次 Word 与 Excel 并确认可被本机 Office/WPS 打开（若目标机未装查看软件，可拷到其他电脑查看，不视为程序故障）。
- [ ] 日志中的身份证号（若路径或异常消息包含）已脱敏为前 3 后 4 样式，无完整 18 位号码与明文密码。
- [ ] 若启用启动密码：关闭程序再启动会先弹登录框，错误密码不能进入、取消登录即退出；修改/关闭密码需验证原密码。
- [ ] 如启动提示缺 `msvcp140.dll` / `vcruntime140.dll`：运行 `redist\vcredist_x86.exe` 后重试。
- [ ] 如日志有 `FileLoadException` 或绑定重定向错误：确认 `PartyLedger.exe.config` 与 exe 同目录且为发布包原文件，整目录重新拷贝，不要只手拷 exe。

---

## 六、备份、恢复与换机

- **自动备份**：每次启动（若启动前数据库已存在）自动在 `Backup\` 生成 `auto_yyyyMMdd_HHmmss.db`。默认自动保留最近 10 份（`MaxAutoBackupCount`），清理只匹配 `auto_*.db`，不删 `manual_*.db`（手动备份）、`safety_beforeRestore_*.db`（恢复前保护备份）、`PartyLedgerBackup_*.db`（通用备份）。
- **手动备份**：`设置与备份` 页面或菜单「文件 → 手动备份数据库…」可另存到 U 盘等位置。本软件只备份纯数据库单文件 `.db`（不含日志、导出文件或附件包）。
- **恢复**：
  1. 在 `设置与备份 → 备份与恢复` 或菜单「文件 → 从备份恢复数据库…」选择 `.db`；
  2. 程序先校验 SQLite 文件头、`PRAGMA integrity_check`、`user_version` 上限（不高于当前程序版本）及 10 张业务表，损坏或高版本文件拒绝恢复且**不改动当前库**；
  3. 校验通过后先将当前库备份为 `safety_beforeRestore_yyyyMMdd_HHmmss.db`，随后原子替换；替换后再次校验，若失败自动用安全备份回滚并报错；
  4. 成功后程序自动重启（测试环境用可注入的 `RestartAction` 替代，不会结束测试进程），请勿在重启时断电。
- **换机**：在旧机备份得到 `.db` → 新机解压/复制完整程序目录 → 把 `.db` 拷入新机 `Data\` 目录（覆盖 `party.db`）或用「恢复备份」功能导入 → 启动核对党员数、党费、会议、经费流水与期初余额。换机前建议保留旧机原库的只读副本。
- **保密**：备份中包含党员身份证号等个人信息，请存放在受控介质；不要上传公共网盘，不要把含完整身份证号的名册通过非受控渠道传播。导出名册/报表前程序会弹出敏感信息保管确认提示。

---

## 七、常见问题排查

| 现象 | 可能原因 | 处理 |
|---|---|---|
| 安装 .NET 4.8 报 `0x800b0109` | 未装 KB4474419 或未重启 | 先装 KB4490628 → 重启 → KB4474419 → 重启 → 再装 .NET 4.8 → 重启 |
| 提示当前系统不支持 .NET 4.8 | 不是 Windows 7 SP1（Build 7601）或不是 x86/对应组件 | `winver` 确认 SP1；先在 Windows Update 获取 SP1（或安装单位认可的 SP1 离线包） |
| 双击无反应/提示缺少 .NET Framework | 未安装 .NET 4.8 或系统不满足 | 按第一节顺序安装；确认注册表 Release ≥ 528040；检查是否误装 4.8.1 以外的错误包 |
| 启动报缺少 `msvcp140.dll` / `vcruntime140.dll` | 系统缺 VC++ 运行库 | 运行 `redist\vcredist_x86.exe`（随包分发）；再不行安装 .NET 4.8 修复 |
| 启动报 `FileLoadException`（System.Memory 等） | 未整目录拷贝或 `PartyLedger.exe.config` 缺失/被替换 | 重新复制完整 Release 目录，确保配置文件与 exe 同目录；用 `verify-release.ps1` 检查 |
| 双击后没有数据文件夹 | 放到只读目录（如 `C:\Program Files`）或杀软拦截 | 移到可写目录（如 `D:\党员台账\`）；添加信任或查看 `Logs` |
| 导出 Excel/Word 提示被占用 | 文件已在 Word/WPS 打开 | 关闭该文件或另选路径后重试 |
| 用户界面部分字体是方框/与文档字体不同 | 系统缺微软雅黑或使用了公文预设字体 | 界面在 Win7 通常自带微软雅黑；文档按第三节安装字体。缺失仅回退提示，不阻断 |
| 忘记启动密码 | — | 关闭程序；用 SQLite 工具打开 `Data\party.db`，执行 `UPDATE AppSetting SET Value='0' WHERE Key='PasswordEnabled';`，保存后重新启动（登录即关闭，可再进设置重新启用）。详见用户手册/README |
| 恢复备份提示“文件损坏/版本较高/不是有效备份” | 备份文件被截断、非 SQLite 文件、加密或来自更高软件版本 | 换用其他 `Backup\*.db` 或 `safety_beforeRestore_*.db`；本程序拒绝恢复并保持当前库不变 |
| 日志总量持续增大 | 长期未清理或手动删除日志目录失败 | 启动时自动按 `LogMaxTotalBytes`（默认 32 MB）删最旧 `.log`；被占用的文件会跳过并记录警告，不影响程序。可在设置页调整阈值后重启 |

---

## 八、验收边界与未验证事项

- **本开发机为 Windows 11，已完成**：Release x86/x64 构建与打包自检、覆盖计划 56 组及高 DPI 回归的 68 个自动化测试（含 Excel/Word 导出程序化解析）、Win11 200% 缩放的逐页渲染检查、Win11 干净临时目录的两次启动验证（启动验证记录为修复前基线）。实际结果、时间与证据见 [README](../README.md)及[验证记录](验证记录.md)。
- **未完成/需目标机验证**：Windows 7 SP1 实机上的首次部署、补丁安装、图形界面显示与打印效果。需由使用单位在目标 Win7 机器按本手册第一、三、五节自检并留存记录。
- 未进行 Microsoft Office/WPS 各版本的逐一兼容性测试；导出文件为标准 OOXML，如遇特定版本显示差异请升级查看软件或换用 WPS/Office 验证。

（部署手册结束）
