# win-legacy-scan：Windows 老脚本还能跑吗？

**WMIC 已经从 Windows 11 删掉了**：24H2/25H2 自 **2026-08** 预览更新、26H1 自 **2026-09** 预览更新起删除，而且**不能再作为“可选功能”装回**。网上大量“`DISM /Online /Add-Capability /CapabilityName:WMIC~~~~` 装回就好了”的帖子，8 月之后都不灵了。
用 `wmic csproduct get uuid`、`wmic baseboard get serialnumber` 拿机器码做授权的 bat，在新装或更新过的机器上取到空值、授权失败；调 wmic 的 Node/Python 程序起不来。

同一批要一起查的还有：

- **VBScript**：约 2027 年起默认不启用，之后从 Windows 移除；Windows Server 2028（预览）已列入移除。`.vbs`、`cscript xxx.vbs`、`slmgr.vbs`、`winrm`、打印管理 `prn*.vbs` 都在其中。
- **VBA 里的 `VBScript.RegExp`**、工程引用“Microsoft VBScript Regular Expressions 5.5”：Microsoft 365 Office 2508 以下，遇到 Windows 禁用/移除 VBScript 就会报错。
- **PowerShell 2.0**：已移除（KB5065506），`powershell -Version 2` 会改用 5.1。
- **Windows Server 2016**：扩展支持 **2027-01-12** 结束。国内企业多半**买不到 ESU**：Arc 版 ESU 在世纪互联 Azure（中国区）不可用；ESU 要有效 SA，OEM 预装许可一般没有；Essentials 版不在范围；2016 的 ESU 在 Azure 上也收费。`doctor` 在 2016 上会说清这几条（见下）。

这个工具扫一遍目录，逐条告诉你**哪一行、为什么、什么时候坏、改成什么**，每条风险旁边标微软原文的日期和链接。

只用 Python 3.8+ 标准库，单文件，MIT 许可。**只读**：不改、不删任何被扫的文件，唯一会写的是你用 `-o` 指定的报告。

## 微软原文依据（报告里每条都会带）

| 等级 | 事项 | 微软原文日期 | 链接 |
|---|---|---|---|
| 已经坏了 | WMIC 从受支持的 Windows 11 删除，不再作为可选功能(FoD)提供；临时包 wmic_dlc.zip 微软自己说“not a secure, long-term solution” | 2026-08 / 2026-09 预览更新 | [support.microsoft.com](https://support.microsoft.com/en-us/servicing/os/windows/docs/2025/09/windows-management-instrumentation-command-line-wmic-removal-from-windows) |
| 定了要坏 | VBScript 第 2 阶段“约 2027 年”默认不启用，第 3 阶段移除（未给日期） | 2024-05-22（2024-06-13 更新） | [techcommunity](https://techcommunity.microsoft.com/blog/windows-itpro-blog/vbscript-deprecation-timelines-and-next-steps/4148301) |
| 定了要坏 | Windows Server 2028（预览）移除 VBScript 和 WMIC；Server 2025 里两者是可选功能 | 页面 2026-11-20 更新 | [learn.microsoft.com](https://learn.microsoft.com/en-us/windows-server/get-started/removed-deprecated-features-windows-server) |
| 定了要坏 | slmgr.vbs 改用 PowerShell **OSLicense** 模块 | 2026-09-10（2026-10-19 更新） | [techcommunity](https://techcommunity.microsoft.com/blog/windows-itpro-blog/keep-windows-activation-automation-working-with-powershell/4540459) |
| 定了要坏 | Office 2508（Build 19127.20154）起 VBA 自带 RegExp；2508 以下在禁用 VBScript 的 Windows 上 `VBScript.RegExp` 失败 | 2025-09-09 | [devblogs](https://devblogs.microsoft.com/microsoft365dev/how-to-prepare-vba-projects-for-vbscript-deprecation/) |
| 提示 | PowerShell 2.0 移除，`-Version 2` 改用 5.1 | 2025-08（Win11 24H2）/ 2025-09（Server 2025） | [KB5065506](https://support.microsoft.com/en-us/topic/powershell-2-0-removal-from-windows-fe6d1edc-2ed2-4c33-b297-afe82a64200a) |

注意：**删的是 `wmic.exe` 命令行，不是 WMI**。PowerShell 的 `Get-CimInstance`、VBS/VBA 里的 `GetObject("winmgmts:...")` 都照常能用，本工具不会把它们报成问题。

## 三条命令先自查

```bat
where wmic
python win_legacy_scan.py doctor
python win_legacy_scan.py scan D:\脚本目录 -o 报告.html
```

`doctor` 只读地看本机：wmic.exe 还在不在、vbscript.dll 在不在、有没有 OSLicense 模块、系统版本。

在 **Windows Server 2016 / 2012 R2** 上，`doctor` 还会多查几样（v0.2 起，PowerShell CIM 只读查询，可能要十几秒）：

```text
Server 停支持    Windows Server 2016 Standard：扩展支持 2027-01-12 结束（美国太平洋时间当天，约北京时间 1-13 下午），还剩 38 天；之后没有安全补丁
许可通道        OEM:DM：OEM 预装许可。买 ESU 要有效 SA/订阅/SPLA，OEM 一般没有 SA；微软 FAQ 对 OEM 的建议是迁到受支持版本
ESU 计费核数    看起来是物理机，按微软最低计费规则至少 20 核（pCore 每颗 CPU 最少 8、每台最少 16）
国内注意        Arc 版 ESU 在世纪互联 Azure（中国区）不可用；走 Arc 要国际版 Azure 订阅、代理 ≥1.62、30 天内至少联网一次。不走 Arc 只能经批量许可/CSP 买 ESU 许可（MAK 密钥），同样要 SA
升级路径        可用安装介质直接就地升级到 2019/2022/2025（每次升级都要买新版本许可）；本机有 1 个 NIC Teaming，就地升级前要先停用
SQL Server      MSSQLSERVER 13.0.5026.0：SQL Server 2016，扩展支持 2026-07-14 已结束
```

（上面是两路 10 核戴尔物理机、OEM 许可、装了 SQL Server 2016 的模拟输出。）版本看注册表 CurrentBuild（14393 = 2016），许可通道看 `SoftwareLicensingProduct.ProductKeyChannel`，核数看 `Win32_Processor.NumberOfCores`，虚拟机按 `Win32_ComputerSystem` 的厂商/型号猜，SQL Server 看注册表 `Instance Names\SQL`。不联网、不改任何设置。

依据：[微软生命周期 ESU FAQ](https://learn.microsoft.com/en-us/lifecycle/faq/extended-security-updates)（2026-11-11 更新）、[Arc 版 ESU 准备](https://learn.microsoft.com/en-us/azure/azure-arc/servers/prepare-extended-security-updates)（2026-10-13 更新，“aren't available in Microsoft Azure operated by 21Vianet regions”）、[升级路径](https://learn.microsoft.com/en-us/windows-server/get-started/install-upgrade-migrate)（2026-04-14 更新）、[SQL Server 2016 生命周期](https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2016)。

## 用法

```bash
# 扫目录（bat/cmd/ps1/vbs/vbe/wsf/hta、常见源码、.xlsm/.xlsb/.xls/.docm/.doc/.pptm 里的 VBA）
python win_legacy_scan.py scan D:\scripts D:\报表 -o report.html     # 扩展名决定格式：.html/.csv/.md/.json
python win_legacy_scan.py scan . --all-text                           # 连 .txt/.md/.log 也扫
python win_legacy_scan.py scan . --fail-on broken -o r.md             # 有“已经坏了”的问题时退出码 1，给 CI 用

# 对照表：常用 wmic 写法、全部 81 个 wmic 别名 → WMI 类、slmgr → OSLicense
python win_legacy_scan.py rules -o wmic-对照表.md

# 现成模板
python win_legacy_scan.py template machine-id-bat -o machine-id.bat   # bat 取机器码（带降级）
python win_legacy_scan.py template machine-id-ps1 -o machine-id.ps1
python win_legacy_scan.py template for-f -o for-f.bat                 # bat 用 for /f 接 PowerShell 输出的常见写法
```

CSV 带 BOM，Excel 双击直接打开不乱码。报告里的文件路径是相对扫描目录的，不带本机绝对路径；产品密钥只留后 5 位。

## 查什么

| 规则 | 等级 | 查什么 | 给什么 |
|---|---|---|---|
| W01 | 已经坏了 | 任何调用 `wmic` 的地方（bat、ps1、VBA 的 Shell、Python/Node 源码里的命令串） | 解析 wmic 子命令，生成 `Get-CimInstance` 写法；bat 里再给一行能直接替换的 `for /f`；VBA/VBS 里给 `winmgmts` 直接查的写法 |
| W02 | 已经坏了 | `DISM /Add-Capability ... WMIC~~~~`、`Add-WindowsCapability ... WMIC` | 这一步删掉 |
| V01 | 定了要坏 | `.vbs` / `.vbe`，含 VBScript 的 `.wsf` / `.hta` | 改写成 PowerShell |
| V02 | 定了要坏 | `cscript` / `wscript` 调 `.vbs`、`//E:VBScript` | 同上 |
| V03 | 定了要坏 | `slmgr` / `slmgr.vbs` | OSLicense 写法（见下） |
| V04 | 定了要坏 | `winrm`（winrm.cmd 里就是 `cscript winrm.vbs`）、`prnmngr/prnport/prndrvr/prnjobs/prncnfg/prnqctl/pubprn` | 对应的 PowerShell 命令（WSMan、PrintManagement 模块） |
| V05 | 定了要坏 | `VBScript.RegExp`、`VBScript_RegExp_55`，以及 VBA 工程引用里的 VBScript 正则库（按类型库 GUID `3F4DACA7-160D-11D2-A8E9-00104B365C9F` 认） | VBA：升级到 Office 2508+；其它语言：换宿主自己的正则 |
| V06 | 定了要坏 | ScriptControl 设 `.Language = "VBScript"` | 改写 |
| P01/P02 | 提示 | `powershell -Version 2`、启用 `MicrosoftWindowsPowerShellV2` 可选功能 | 删掉参数/步骤 |
| P03 | 提示 | ps1 里的 `Get-WmiObject` / `gwmi` 等（5.1 能用，PowerShell 7 没有；Server 2028 预览弃用 Windows PowerShell 5.1） | 换成 CIM 命令 |

注释行（`rem`、`::`、`#`、`<# #>`、`'`、`//`）不报。`wmic_dlc.zip`、`mywmic` 这类词不会误报。

### wmic → PowerShell 怎么核的

- **别名 → 类**：从 Windows 自带的 WMIC 别名定义（`root\cli` 命名空间的 `MSFT_CliAlias`，`wmic.exe` 删了它还在）逐条读出，共 81 个。
- **常用属性**：`UUID`、`SerialNumber`、`ProcessorId`、`MACAddress`、`LocalDateTime` 等都用 `Get-CimClass` 在 Windows 11 上核过存在；`Terminate`、`Create` 等方法也核过。
- **slmgr → OSLicense**：`/ato → Invoke-OSLicense -ActivateOnline`、`/ipk → Invoke-OSLicense -InstallProductKey`、`/dlv → Get-OSLicenseInfo` 三条是微软原文给的；`/dli /xpr /upk /cpky /rearm /ilc /rilc /skms /ckms /sprt` 按本机 OSLicense 1.0.0 模块自带的 `Get-Help` 参数说明对照，报告里会注明“用前 Get-Help 复核”。`/dti /atp`（电话激活）没核实一一对应，不给写法。
- `wmic os get localdatetime`（bat 拿时间戳的老写法）直接给 `Get-Date -Format yyyyMMddHHmmss`。
- `wmic product` 给出读注册表卸载项的写法，并提示 `Win32_Product` 慢、会让 Windows Installer 逐个校验已装的 MSI。
- `/node:主机` 换成 `-ComputerName` 时会提示：`Get-CimInstance` 默认走 WinRM，不是 wmic 用的 DCOM，对方没开 WinRM 要用 `New-CimSessionOption -Protocol Dcom`。

### bat 里接 PowerShell 输出

规则就三条：`usebackq` + 反引号；PowerShell 代码整个放在一对双引号里，里面只用单引号（过滤条件里的单引号写两个）；不要再 `skip=1`（PowerShell 只输出值，没有表头和空行）。

```bat
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "(Get-CimInstance Win32_BIOS).SerialNumber"`) do set "BIOS_SN=%%a"
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "(Get-CimInstance Win32_LogicalDisk -Filter 'DeviceID=''C:''').FreeSpace"`) do set "FREE_C=%%a"
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "Get-Date -Format yyyyMMddHHmmss"`) do set "NOW=%%a"
```

### 机器码降级

组装机、虚拟机、部分品牌机上，UUID 可能是全 0 / 全 F / `03000200-0400-0500-0006-000700080009`，主板/BIOS 序列号可能是空、`To be filled by O.E.M.`、`Default string`、`System Serial Number`。模板按 **UUID → 主板序列号 → BIOS 序列号 → 0 号硬盘序列号 → MachineGuid** 的顺序取第一个像样的值，输出“来源|原值|SHA256(来源:原值)”。MachineGuid 重装系统会变，只作最后兜底。

注意：换了取值来源，算出来的机器码可能和老授权不一样，老用户要走一次重新授权。

## 测试

```bash
python -m unittest -v test_win_legacy_scan
```

53 项（含 9 项 Server 停支持自查）。在 Windows 上会多跑几项**真执行**的测试：把生成的 `for /f` 写法、机器码模板（含塞进各种占位值看降级）、`for-f` 模板交给 cmd + PowerShell 跑，把给 VBA 的 `winmgmts` 写法交给 cscript 跑，核对取到的值。

### VBA 提取是怎么验证的

`.xlsm/.docm` 是 zip，里面的 `vbaProject.bin` 是 OLE 复合文档（MS-CFB），模块源码是 MS-OVBA 压缩流。本工具按公开规范自己实现了读取和解压。除了测试里自己造的样本（含 `.xls` 的 `_VBA_PROJECT_CUR`、`.doc` 的 `Macros` 存储、大流和小流、GBK 代码页、工程引用记录），还用**真实 Excel 生成的文件**测过：XlsxWriter 3.3.5 源码包里的 `examples/vbaProject.bin`（SHA256 `0ced1464…bf9f`）和 `examples/vbaProject_custom_ui.bin`（SHA256 `47e6f9be…1d89`，Mac 版 Excel 生成），模块名、源码、工程引用（stdole2.tlb、MSO.DLL、MSForms 等）都正确取出。想自己复测：

```bash
WLS_REAL_VBA=path/to/vbaProject.bin python -m unittest test_win_legacy_scan.TestVba.test_real_file
```

## 局限

- 编译好的 exe/dll、`.vbe` 编码脚本（只报“整份要改”，读不了内容）、数据库或注册表里存的脚本、组态软件工程文件里的脚本都扫不到。**没扫到不等于没问题**。
- 工控/组态软件自带的 VBS 是不是走系统 VBScript 引擎，要问厂商，本工具不下结论。
- `.ppt`（老 PowerPoint 二进制）里的 VBA 不扫。
- WPS 的 JS 宏、WPS 的 VBA 环境和微软 RegExp 内置的关系，微软原文没说，本工具不下结论。
- 替换写法是“建议”，上线前请在目标机器上实测；机器码换来源会影响老授权。

## 目录

```
win_legacy_scan.py          工具本体（单文件）
test_win_legacy_scan.py     测试
examples/scripts/           合成样例脚本（授权 bat、装机 cmd、ps1、vbs、Node、VBA 模块）
examples/sample-report.*    对样例跑出来的 HTML / CSV / Markdown 报告
examples/wmic-对照表.md      rules 子命令的输出
examples/templates/         机器码 bat/ps1 模板、for /f 模板
examples/make_examples.py   重新生成上面这些
```

---

## English

**win-legacy-scan** finds Windows scripts that are already broken or scheduled to break, and tells you what to replace them with. Every finding links to the Microsoft source and its date.

- **WMIC is gone from Windows 11.** It was removed in the August 2026 preview update for 24H2/25H2 and the September 2026 preview update for 26H1, and it is **no longer available as a Feature on Demand**, so `DISM /Add-Capability ... WMIC~~~~` no longer brings it back. Windows Server 2028 (preview) also lists WMIC as removed. WMI itself is not removed.
- **VBScript** will be disabled by default "around 2027" and later removed. Windows Server 2028 (preview) lists it as removed. This covers `.vbs`, `cscript`/`wscript`, `slmgr.vbs` (use the **OSLicense** PowerShell module instead), `winrm` (which is a `.vbs` under the hood), and the `prn*.vbs` printer scripts.
- **VBA `VBScript.RegExp`** and the "Microsoft VBScript Regular Expressions 5.5" reference fail on Office builds older than 2508 once VBScript is disabled. Office 2508 (Build 19127.20154) and later ship RegExp in VBA itself.
- **PowerShell 2.0** has been removed (KB5065506). `-Version 2` falls back to 5.1.

What it scans: `.bat/.cmd/.ps1/.vbs/.vbe/.wsf/.hta`, common source files (Python, Node, C#, AutoIt, NSIS…), and VBA inside `.xlsm/.xlsb/.xls/.docm/.doc/.pptm`. The OLE compound-file reader and MS-OVBA decompressor are written from scratch and tested against real Excel-generated `vbaProject.bin` files.

What it outputs: HTML, CSV, Markdown and JSON reports in Chinese. Each finding includes the line number, a suggested `Get-CimInstance` / OSLicense / PowerShell replacement, and a ready-to-paste `for /f` line for batch files.

Also included:

- the full table of 81 WMIC aliases mapped to WMI classes, read from the OS's own `MSFT_CliAlias` definitions;
- a batch/PowerShell machine-ID template that falls back when UUID or serial numbers are empty, all-zero, or "To be filled by O.E.M.";
- a read-only `doctor` command that checks the local machine. On Windows Server 2016 (v0.2+) it also reports the 2027-01-12 end of support, ESU eligibility (Essentials excluded, Software Assurance required, OEM licenses usually not eligible, Arc-enabled ESU not available in Azure operated by 21Vianet), the minimum billable ESU core count, in-place upgrade paths, and SQL Server 2016 instances.

```bash
python win_legacy_scan.py scan C:\scripts -o report.html
python win_legacy_scan.py rules
python win_legacy_scan.py template machine-id-bat -o machine-id.bat
python win_legacy_scan.py doctor
python -m unittest -v test_win_legacy_scan
```

The tool is read-only. It needs only the Python 3.8+ standard library and is released under the MIT License.

## 作者

格里灰丝 · [myagilab.com](https://myagilab.com)：做 AI 落地和业务自动化。有问题欢迎提 Issue。
