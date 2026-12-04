# wmic → PowerShell 对照

## 常用写法（属性名在 Windows 11 上用 Get-CimClass 核过）

| 旧 wmic | PowerShell | 说明 |
|---|---|---|
| `wmic csproduct get uuid` | `(Get-CimInstance Win32_ComputerSystemProduct).UUID` | 机器码常用；组装机/虚拟机可能是全 0 或全 F，见降级模板 |
| `wmic baseboard get serialnumber` | `(Get-CimInstance Win32_BaseBoard).SerialNumber` | 可能是空或“To be filled by O.E.M.” |
| `wmic bios get serialnumber` | `(Get-CimInstance Win32_BIOS).SerialNumber` | 同上；版本号用 SMBIOSBIOSVersion |
| `wmic cpu get processorid` | `(Get-CimInstance Win32_Processor).ProcessorId` | 同型号 CPU 相同，不适合单独当机器码 |
| `wmic cpu get name,numberofcores` | `Get-CimInstance Win32_Processor \| Select-Object Name,NumberOfCores,NumberOfLogicalProcessors` |  |
| `wmic diskdrive get serialnumber,model,size` | `Get-CimInstance Win32_DiskDrive \| Select-Object Index,Model,SerialNumber,Size` | 序列号前后可能带空格，取用前 Trim() |
| `wmic nic get macaddress,name` | `Get-CimInstance Win32_NetworkAdapter -Filter "PhysicalAdapter=True" \| Select-Object Name,MACAddress` | 也可用 Get-NetAdapter |
| `wmic nicconfig where ipenabled=true get ipaddress` | `Get-CimInstance Win32_NetworkAdapterConfiguration -Filter "IPEnabled=True" \| Select-Object -ExpandProperty IPAddress` |  |
| `wmic os get caption,version,buildnumber` | `Get-CimInstance Win32_OperatingSystem \| Select-Object Caption,Version,BuildNumber,OSArchitecture` |  |
| `wmic os get localdatetime` | `Get-Date -Format yyyyMMddHHmmss` | bat 里拿时间戳的老写法；CIM 返回的 LocalDateTime 是日期对象，不是 2026…+480 那种串 |
| `wmic os get lastbootuptime` | `(Get-CimInstance Win32_OperatingSystem).LastBootUpTime` |  |
| `wmic computersystem get model,manufacturer,totalphysicalmemory` | `Get-CimInstance Win32_ComputerSystem \| Select-Object Manufacturer,Model,TotalPhysicalMemory` |  |
| `wmic memorychip get capacity` | `Get-CimInstance Win32_PhysicalMemory \| Select-Object Capacity,Speed` |  |
| `wmic logicaldisk get deviceid,freespace,size` | `Get-CimInstance Win32_LogicalDisk \| Select-Object DeviceID,FreeSpace,Size,DriveType` |  |
| `wmic process where name="x.exe" get processid,commandline` | `Get-CimInstance Win32_Process -Filter "Name='x.exe'" \| Select-Object ProcessId,CommandLine` |  |
| `wmic process where name="x.exe" delete` | `Get-CimInstance Win32_Process -Filter "Name='x.exe'" \| Invoke-CimMethod -MethodName Terminate` | 也可 Stop-Process -Name x |
| `wmic process call create "notepad.exe"` | `Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{CommandLine='notepad.exe'}` | 本机直接 Start-Process 更简单 |
| `wmic service where name="x" get state,startmode` | `Get-CimInstance Win32_Service -Filter "Name='x'" \| Select-Object Name,State,StartMode` | 也可 Get-Service |
| `wmic qfe get hotfixid,installedon` | `Get-CimInstance Win32_QuickFixEngineering \| Select-Object HotFixID,InstalledOn` | 也可 Get-HotFix |
| `wmic product get name,version` | `Get-ItemProperty HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*, HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\* \| Select-Object DisplayName,DisplayVersion` | Get-CimInstance Win32_Product 也能用，但只列 MSI 装的软件、很慢，还会让 Windows Installer 逐个校验已装的 MSI；查软件清单读注册表卸载项 |

## 全部 wmic 别名 → WMI 类（来自 Windows 自带的 MSFT_CliAlias 定义）

通用改法：`wmic 别名 get 属性` → `Get-CimInstance 类 | Select-Object 属性`；`where 条件` → `-Filter "条件"`（WQL 语法不变，双引号改单引号）；`/node:主机` → `-ComputerName 主机`。

| wmic 别名 | WMI 类 |
|---|---|
| baseboard | Win32_BaseBoard |
| bios | Win32_BIOS |
| bootconfig | Win32_BootConfiguration |
| cdrom | Win32_CDROMDrive |
| computersystem | Win32_ComputerSystem |
| cpu | Win32_Processor |
| csproduct | Win32_ComputerSystemProduct |
| datafile | CIM_DataFile |
| dcomapp | Win32_DCOMApplication |
| desktop | Win32_Desktop |
| desktopmonitor | Win32_DesktopMonitor |
| devicememoryaddress | Win32_DeviceMemoryAddress |
| diskdrive | Win32_DiskDrive |
| diskquota | Win32_DiskQuota |
| dmachannel | Win32_DMAChannel |
| environment | Win32_Environment |
| fsdir | Win32_Directory |
| group | Win32_Group |
| idecontroller | Win32_IDEController |
| irq | Win32_IRQResource |
| job | Win32_ScheduledJob |
| loadorder | Win32_LoadOrderGroup |
| logicaldisk | Win32_LogicalDisk |
| logon | Win32_LogonSession |
| memcache | Win32_CacheMemory |
| memorychip | Win32_PhysicalMemory |
| memphysical | Win32_PhysicalMemoryArray |
| netclient | Win32_NetworkClient |
| netlogin | Win32_NetworkLoginProfile |
| netprotocol | Win32_NetworkProtocol |
| netuse | Win32_NetworkConnection |
| nic | Win32_NetworkAdapter |
| nicconfig | Win32_NetworkAdapterConfiguration |
| ntdomain | Win32_NTDomain |
| ntevent | Win32_NTLogEvent |
| nteventlog | Win32_NTEventlogFile |
| onboarddevice | Win32_OnBoardDevice |
| os | Win32_OperatingSystem |
| pagefile | Win32_PageFileUsage |
| pagefileset | Win32_PageFileSetting |
| partition | Win32_DiskPartition |
| port | Win32_PortResource |
| portconnector | Win32_PortConnector |
| printer | Win32_Printer |
| printerconfig | Win32_PrinterConfiguration |
| printjob | Win32_PrintJob |
| process | Win32_Process |
| product | Win32_Product |
| qfe | Win32_QuickFixEngineering |
| quotasetting | Win32_QuotaSetting |
| rdaccount | Win32_TSAccount |
| rdnic | Win32_TSNetworkAdapterSetting |
| rdpermissions | Win32_TSPermissionsSetting |
| rdtoggle | Win32_TerminalServiceSetting |
| recoveros | Win32_OSRecoveryConfiguration |
| registry | Win32_Registry |
| scsicontroller | Win32_SCSIController |
| server | Win32_PerfRawData_PerfNet_Server |
| service | Win32_Service |
| shadowcopy | Win32_ShadowCopy |
| shadowstorage | Win32_ShadowStorage |
| share | Win32_Share |
| softwareelement | Win32_SoftwareElement |
| softwarefeature | Win32_SoftwareFeature |
| sounddev | Win32_SoundDevice |
| startup | Win32_StartupCommand |
| sysaccount | Win32_SystemAccount |
| sysdriver | Win32_SystemDriver |
| systemenclosure | Win32_SystemEnclosure |
| systemslot | Win32_SystemSlot |
| tapedrive | Win32_TapeDrive |
| temperature | Win32_TemperatureProbe |
| timezone | Win32_TimeZone |
| ups | Win32_UninterruptiblePowerSupply |
| useraccount | Win32_UserAccount |
| voltage | Win32_VoltageProbe |
| volume | Win32_Volume |
| volumequotasetting | Win32_VolumeQuotaSetting |
| volumeuserquota | Win32_VolumeUserQuota |
| wmiset | Win32_WMISetting |

## slmgr.vbs → OSLicense 模块

| slmgr | PowerShell | 依据 |
|---|---|---|
| /ato | `Invoke-OSLicense -ActivateOnline` | 微软 2026-09-10 原文 |
| /ipk | `Invoke-OSLicense -InstallProductKey <密钥>` | 微软 2026-09-10 原文 |
| /dlv | `Get-OSLicenseInfo` | 微软 2026-09-10 原文 |
| /dli | `Get-OSLicenseInfo` | OSLicense 1.0.0 自带帮助 |
| /xpr | `Get-OSLicenseInfo（帮助写明含到期时间）` | OSLicense 1.0.0 自带帮助 |
| /upk | `Invoke-OSLicense -UninstallProductKey [-ActivationID <ID>]` | OSLicense 1.0.0 自带帮助 |
| /cpky | `Invoke-OSLicense -ClearProductKeyFromRegistry` | OSLicense 1.0.0 自带帮助 |
| /rearm | `Invoke-OSLicense -Rearm` | OSLicense 1.0.0 自带帮助 |
| /ilc | `Invoke-OSLicense -InstallLicenseFile <文件>` | OSLicense 1.0.0 自带帮助 |
| /rilc | `Invoke-OSLicense -ReinstallSystemLicenses` | OSLicense 1.0.0 自带帮助 |
| /skms | `Set-KmsLicenseInfo -ServerName <主机> [-Port <端口>]` | OSLicense 1.0.0 自带帮助 |
| /ckms | `Invoke-KmsLicense -ClearServer` | OSLicense 1.0.0 自带帮助 |
| /skms-domain | `Set-KmsLicenseInfo -Domain <域>` | OSLicense 1.0.0 自带帮助 |
| /ckms-domain | `Invoke-KmsLicense -ClearDomain` | OSLicense 1.0.0 自带帮助 |
| /sprt | `Set-KmsLicenseInfo -ListeningPort <端口>` | OSLicense 1.0.0 自带帮助 |

## 依据

- 2026-08 / 2026-09：微软：WMIC 已从受支持的 Windows 11 删除（24H2/25H2 自 2026-08 预览更新，26H1 自 2026-09 预览更新），不再作为可选功能(FoD)提供 https://support.microsoft.com/en-us/servicing/os/windows/docs/2025/09/windows-management-instrumentation-command-line-wmic-removal-from-windows
- 页面 2026-11-20 更新：微软 Learn：Windows Server 2025 中 WMIC、VBScript 是可选功能；Windows Server 2028（预览）移除 WMIC 和 VBScript、弃用 Windows PowerShell 5.1 https://learn.microsoft.com/en-us/windows-server/get-started/removed-deprecated-features-windows-server
- 2024-05-22（2024-06-13 更新）：微软：VBScript 第 2 阶段“约 2027 年”起默认不启用，第 3 阶段从未来的 Windows 移除（未给日期） https://techcommunity.microsoft.com/blog/windows-itpro-blog/vbscript-deprecation-timelines-and-next-steps/4148301
- 2026-09-10（2026-10-19 更新）：微软：Windows 激活自动化改用 PowerShell OSLicense 模块，slmgr.vbs 随 VBScript 移除将不可用 https://techcommunity.microsoft.com/blog/windows-itpro-blog/keep-windows-activation-automation-working-with-powershell/4540459
- 2025-09-09：微软：Microsoft 365 Office 2508（Build 19127.20154）起 VBA 自带 RegExp；2508 以下在禁用/移除 VBScript 的 Windows 上 VBScript.RegExp 会失败 https://devblogs.microsoft.com/microsoft365dev/how-to-prepare-vba-projects-for-vbscript-deprecation/
- 2025-08（Win11 24H2）/ 2025-09（Server 2025）：微软 KB5065506：Windows PowerShell 2.0 已从 Windows 移除，powershell -Version 2 会改用 5.1 https://support.microsoft.com/en-us/topic/powershell-2-0-removal-from-windows-fe6d1edc-2ed2-4c33-b297-afe82a64200a
