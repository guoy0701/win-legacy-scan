#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""win-legacy-scan —— 扫出 Windows 老脚本里已经坏掉/定了要坏的写法，给出替换写法。

查三类问题（每条都标微软原文日期和链接）：
  1. WMIC：Windows 11 24H2/25H2 自 2026-08 预览更新、26H1 自 2026-09 预览更新起已删除，
     且不能再作为“可选功能”(FoD) 装回；Windows Server 2028（预览）列入移除。
  2. VBScript：约 2027 年起默认不启用（第 2 阶段），之后从 Windows 移除；Server 2028（预览）已列入移除。
     包括 .vbs/.vbe/.wsf/.hta、cscript/wscript 调 .vbs、slmgr.vbs、winrm、prn*.vbs、
     VBA 里的 VBScript.RegExp / “Microsoft VBScript Regular Expressions 5.5” 引用、ScriptControl。
  3. PowerShell 2.0：已移除（KB5065506），-Version 2 自动改用 5.1。

能扫：.bat .cmd .ps1 .psm1 .vbs .vbe .wsf .hta 以及常见源码文件；
     .xlsm/.xlsb/.xls/.docm/.doc/.pptm 等 Office 文件里的 VBA 宏（自己解析 OLE 复合文档 + MS-OVBA 压缩）。
只用 Python 标准库。MIT License.
"""

from __future__ import annotations

import argparse
import csv
import html
import io
import json
import math
import os
import re
import struct
import subprocess
import sys
import zipfile

__version__ = "0.2.0"

# ===========================================================================
# 0. 依据（微软原文）
# ===========================================================================

SOURCES = {
    "wmic_win11": {
        "date": "2026-08 / 2026-09",
        "title": "微软：WMIC 已从受支持的 Windows 11 删除（24H2/25H2 自 2026-08 预览更新，26H1 自 2026-09 预览更新），不再作为可选功能(FoD)提供",
        "url": "https://support.microsoft.com/en-us/servicing/os/windows/docs/2025/09/windows-management-instrumentation-command-line-wmic-removal-from-windows",
    },
    "server_list": {
        "date": "页面 2026-11-20 更新",
        "title": "微软 Learn：Windows Server 2025 中 WMIC、VBScript 是可选功能；Windows Server 2028（预览）移除 WMIC 和 VBScript、弃用 Windows PowerShell 5.1",
        "url": "https://learn.microsoft.com/en-us/windows-server/get-started/removed-deprecated-features-windows-server",
    },
    "vbs_timeline": {
        "date": "2024-05-22（2024-06-13 更新）",
        "title": "微软：VBScript 第 2 阶段“约 2027 年”起默认不启用，第 3 阶段从未来的 Windows 移除（未给日期）",
        "url": "https://techcommunity.microsoft.com/blog/windows-itpro-blog/vbscript-deprecation-timelines-and-next-steps/4148301",
    },
    "slmgr": {
        "date": "2026-09-10（2026-10-19 更新）",
        "title": "微软：Windows 激活自动化改用 PowerShell OSLicense 模块，slmgr.vbs 随 VBScript 移除将不可用",
        "url": "https://techcommunity.microsoft.com/blog/windows-itpro-blog/keep-windows-activation-automation-working-with-powershell/4540459",
    },
    "vba_regexp": {
        "date": "2025-09-09",
        "title": "微软：Microsoft 365 Office 2508（Build 19127.20154）起 VBA 自带 RegExp；2508 以下在禁用/移除 VBScript 的 Windows 上 VBScript.RegExp 会失败",
        "url": "https://devblogs.microsoft.com/microsoft365dev/how-to-prepare-vba-projects-for-vbscript-deprecation/",
    },
    "ws2016_esu": {
        "date": "2026-11-11 更新",
        "title": "微软生命周期 FAQ：Windows Server 2016 扩展支持 2027-01-12 结束，ESU 最多 3 年（至 2030-01-08）；只限 Standard/Datacenter；要有效 SA、订阅许可或 SPLA；2016 的 ESU 在 Azure 上也收费；本地 ESU 每年 100% 完整许可价；pCore 每台最少 16 核、vCore 每台 VM 最少 8 核",
        "url": "https://learn.microsoft.com/en-us/lifecycle/faq/extended-security-updates",
    },
    "arc_esu": {
        "date": "2026-10-13 更新",
        "title": "微软 Learn：Arc 版 ESU 在世纪互联运营的 Azure（中国区）不可用；Windows Server 2016 要 Connected Machine 代理 1.62 以上",
        "url": "https://learn.microsoft.com/en-us/azure/azure-arc/servers/prepare-extended-security-updates",
    },
    "upgrade_paths": {
        "date": "2026-04-14 更新",
        "title": "微软 Learn：Windows Server 2016 可用安装介质直接就地升级到 2019/2022/2025；每次升级都要新版本许可；Server Core 与桌面体验不能互转；有 NIC Teaming 先停用",
        "url": "https://learn.microsoft.com/en-us/windows-server/get-started/install-upgrade-migrate",
    },
    "sql2016": {
        "date": "2025-10-23 更新",
        "title": "微软生命周期：SQL Server 2016 扩展支持 2026-07-14 结束，ESU 第 1～3 年至 2029-07",
        "url": "https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2016",
    },
    "ps2": {
        "date": "2025-08（Win11 24H2）/ 2025-09（Server 2025）",
        "title": "微软 KB5065506：Windows PowerShell 2.0 已从 Windows 移除，powershell -Version 2 会改用 5.1",
        "url": "https://support.microsoft.com/en-us/topic/powershell-2-0-removal-from-windows-fe6d1edc-2ed2-4c33-b297-afe82a64200a",
    },
}

LEVELS = {
    "broken": ("已经坏了", 0),
    "scheduled": ("定了要坏", 1),
    "info": ("提示", 2),
}

# ===========================================================================
# 1. 对照表（逐条核过）
# ===========================================================================

# wmic 别名 -> WMI 类。来自 Windows 自带的 WMIC 别名定义（root\cli 命名空间 MSFT_CliAlias 的 Target 字段），
# 在 Windows 11 build 26300 上逐条读出。wmic.exe 删了，这份定义和 WMI 本身都还在。
WMIC_ALIASES = {
    "baseboard": "Win32_BaseBoard", "bios": "Win32_BIOS", "bootconfig": "Win32_BootConfiguration",
    "cdrom": "Win32_CDROMDrive", "computersystem": "Win32_ComputerSystem", "cpu": "Win32_Processor",
    "csproduct": "Win32_ComputerSystemProduct", "datafile": "CIM_DataFile", "dcomapp": "Win32_DCOMApplication",
    "desktop": "Win32_Desktop", "desktopmonitor": "Win32_DesktopMonitor", "devicememoryaddress": "Win32_DeviceMemoryAddress",
    "diskdrive": "Win32_DiskDrive", "diskquota": "Win32_DiskQuota", "dmachannel": "Win32_DMAChannel",
    "environment": "Win32_Environment", "fsdir": "Win32_Directory", "group": "Win32_Group",
    "idecontroller": "Win32_IDEController", "irq": "Win32_IRQResource", "job": "Win32_ScheduledJob",
    "loadorder": "Win32_LoadOrderGroup", "logicaldisk": "Win32_LogicalDisk", "logon": "Win32_LogonSession",
    "memcache": "Win32_CacheMemory", "memorychip": "Win32_PhysicalMemory", "memphysical": "Win32_PhysicalMemoryArray",
    "netclient": "Win32_NetworkClient", "netlogin": "Win32_NetworkLoginProfile", "netprotocol": "Win32_NetworkProtocol",
    "netuse": "Win32_NetworkConnection", "nic": "Win32_NetworkAdapter", "nicconfig": "Win32_NetworkAdapterConfiguration",
    "ntdomain": "Win32_NTDomain", "ntevent": "Win32_NTLogEvent", "nteventlog": "Win32_NTEventlogFile",
    "onboarddevice": "Win32_OnBoardDevice", "os": "Win32_OperatingSystem", "pagefile": "Win32_PageFileUsage",
    "pagefileset": "Win32_PageFileSetting", "partition": "Win32_DiskPartition", "port": "Win32_PortResource",
    "portconnector": "Win32_PortConnector", "printer": "Win32_Printer", "printerconfig": "Win32_PrinterConfiguration",
    "printjob": "Win32_PrintJob", "process": "Win32_Process", "product": "Win32_Product",
    "qfe": "Win32_QuickFixEngineering", "quotasetting": "Win32_QuotaSetting", "rdaccount": "Win32_TSAccount",
    "rdnic": "Win32_TSNetworkAdapterSetting", "rdpermissions": "Win32_TSPermissionsSetting",
    "rdtoggle": "Win32_TerminalServiceSetting", "recoveros": "Win32_OSRecoveryConfiguration",
    "registry": "Win32_Registry", "scsicontroller": "Win32_SCSIController", "server": "Win32_PerfRawData_PerfNet_Server",
    "service": "Win32_Service", "shadowcopy": "Win32_ShadowCopy", "shadowstorage": "Win32_ShadowStorage",
    "share": "Win32_Share", "softwareelement": "Win32_SoftwareElement", "softwarefeature": "Win32_SoftwareFeature",
    "sounddev": "Win32_SoundDevice", "startup": "Win32_StartupCommand", "sysaccount": "Win32_SystemAccount",
    "sysdriver": "Win32_SystemDriver", "systemenclosure": "Win32_SystemEnclosure", "systemslot": "Win32_SystemSlot",
    "tapedrive": "Win32_TapeDrive", "temperature": "Win32_TemperatureProbe", "timezone": "Win32_TimeZone",
    "ups": "Win32_UninterruptiblePowerSupply", "useraccount": "Win32_UserAccount", "voltage": "Win32_VoltageProbe",
    "volume": "Win32_Volume", "volumequotasetting": "Win32_VolumeQuotaSetting", "volumeuserquota": "Win32_VolumeUserQuota",
    "wmiset": "Win32_WMISetting",
}

# 常用写法。属性名都用 Get-CimClass 在 Windows 11 上核过存在。
WMIC_RECIPES = [
    ("wmic csproduct get uuid", "(Get-CimInstance Win32_ComputerSystemProduct).UUID", "机器码常用；组装机/虚拟机可能是全 0 或全 F，见降级模板"),
    ("wmic baseboard get serialnumber", "(Get-CimInstance Win32_BaseBoard).SerialNumber", "可能是空或“To be filled by O.E.M.”"),
    ("wmic bios get serialnumber", "(Get-CimInstance Win32_BIOS).SerialNumber", "同上；版本号用 SMBIOSBIOSVersion"),
    ("wmic cpu get processorid", "(Get-CimInstance Win32_Processor).ProcessorId", "同型号 CPU 相同，不适合单独当机器码"),
    ("wmic cpu get name,numberofcores", "Get-CimInstance Win32_Processor | Select-Object Name,NumberOfCores,NumberOfLogicalProcessors", ""),
    ("wmic diskdrive get serialnumber,model,size", "Get-CimInstance Win32_DiskDrive | Select-Object Index,Model,SerialNumber,Size", "序列号前后可能带空格，取用前 Trim()"),
    ("wmic nic get macaddress,name", "Get-CimInstance Win32_NetworkAdapter -Filter \"PhysicalAdapter=True\" | Select-Object Name,MACAddress", "也可用 Get-NetAdapter"),
    ("wmic nicconfig where ipenabled=true get ipaddress", "Get-CimInstance Win32_NetworkAdapterConfiguration -Filter \"IPEnabled=True\" | Select-Object -ExpandProperty IPAddress", ""),
    ("wmic os get caption,version,buildnumber", "Get-CimInstance Win32_OperatingSystem | Select-Object Caption,Version,BuildNumber,OSArchitecture", ""),
    ("wmic os get localdatetime", "Get-Date -Format yyyyMMddHHmmss", "bat 里拿时间戳的老写法；CIM 返回的 LocalDateTime 是日期对象，不是 2026…+480 那种串"),
    ("wmic os get lastbootuptime", "(Get-CimInstance Win32_OperatingSystem).LastBootUpTime", ""),
    ("wmic computersystem get model,manufacturer,totalphysicalmemory", "Get-CimInstance Win32_ComputerSystem | Select-Object Manufacturer,Model,TotalPhysicalMemory", ""),
    ("wmic memorychip get capacity", "Get-CimInstance Win32_PhysicalMemory | Select-Object Capacity,Speed", ""),
    ("wmic logicaldisk get deviceid,freespace,size", "Get-CimInstance Win32_LogicalDisk | Select-Object DeviceID,FreeSpace,Size,DriveType", ""),
    ("wmic process where name=\"x.exe\" get processid,commandline", "Get-CimInstance Win32_Process -Filter \"Name='x.exe'\" | Select-Object ProcessId,CommandLine", ""),
    ("wmic process where name=\"x.exe\" delete", "Get-CimInstance Win32_Process -Filter \"Name='x.exe'\" | Invoke-CimMethod -MethodName Terminate", "也可 Stop-Process -Name x"),
    ("wmic process call create \"notepad.exe\"", "Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{CommandLine='notepad.exe'}", "本机直接 Start-Process 更简单"),
    ("wmic service where name=\"x\" get state,startmode", "Get-CimInstance Win32_Service -Filter \"Name='x'\" | Select-Object Name,State,StartMode", "也可 Get-Service"),
    ("wmic qfe get hotfixid,installedon", "Get-CimInstance Win32_QuickFixEngineering | Select-Object HotFixID,InstalledOn", "也可 Get-HotFix"),
    ("wmic product get name,version", "Get-ItemProperty HKLM:\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\*, HKLM:\\Software\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\* | Select-Object DisplayName,DisplayVersion",
     "Get-CimInstance Win32_Product 也能用，但只列 MSI 装的软件、很慢，还会让 Windows Installer 逐个校验已装的 MSI；查软件清单读注册表卸载项"),
]

# slmgr.vbs -> OSLicense。source=ms：微软 2026-09-10 原文给的三条；source=help：按本机 OSLicense 1.0.0 的 Get-Help 参数说明对照。
SLMGR_MAP = {
    "ato": ("Invoke-OSLicense -ActivateOnline", "ms"),
    "ipk": ("Invoke-OSLicense -InstallProductKey <密钥>", "ms"),
    "dlv": ("Get-OSLicenseInfo", "ms"),
    "dli": ("Get-OSLicenseInfo", "help"),
    "xpr": ("Get-OSLicenseInfo（帮助写明含到期时间）", "help"),
    "upk": ("Invoke-OSLicense -UninstallProductKey [-ActivationID <ID>]", "help"),
    "cpky": ("Invoke-OSLicense -ClearProductKeyFromRegistry", "help"),
    "rearm": ("Invoke-OSLicense -Rearm", "help"),
    "ilc": ("Invoke-OSLicense -InstallLicenseFile <文件>", "help"),
    "rilc": ("Invoke-OSLicense -ReinstallSystemLicenses", "help"),
    "skms": ("Set-KmsLicenseInfo -ServerName <主机> [-Port <端口>]", "help"),
    "ckms": ("Invoke-KmsLicense -ClearServer", "help"),
    "skms-domain": ("Set-KmsLicenseInfo -Domain <域>", "help"),
    "ckms-domain": ("Invoke-KmsLicense -ClearDomain", "help"),
    "sprt": ("Set-KmsLicenseInfo -ListeningPort <端口>", "help"),
}

# Windows 自带的、底层其实是 VBScript 的命令
SYSTEM_VBS_CMDS = {
    "winrm": "winrm.cmd 内容就是 cscript //nologo winrm.vbs，底层是 VBScript。改用 PowerShell：Enable-PSRemoting / Set-WSManQuickConfig / Test-WSMan / Get-WSManInstance / Set-WSManInstance，或 Set-Item WSMan:\\localhost\\...",
    "prnmngr": "打印机管理脚本 prnmngr.vbs。改用 PrintManagement 模块：Add-Printer / Get-Printer / Remove-Printer",
    "prnport": "prnport.vbs。改用 Add-PrinterPort / Get-PrinterPort",
    "prndrvr": "prndrvr.vbs。改用 Add-PrinterDriver / Get-PrinterDriver",
    "prnjobs": "prnjobs.vbs。改用 Get-PrintJob / Remove-PrintJob",
    "prncnfg": "prncnfg.vbs。改用 Set-Printer / Get-Printer",
    "prnqctl": "prnqctl.vbs。改用 Get-Printer / Get-PrintJob 等 PrintManagement 命令",
    "pubprn": "pubprn.vbs。改用 Set-Printer -Published",
}

REGEXP_TYPELIB = "3F4DACA7-160D-11D2-A8E9-00104B365C9F"  # Microsoft VBScript Regular Expressions 1.0/5.5，本机注册表核过


# ===========================================================================
# 2. 发现项
# ===========================================================================

class Finding:
    __slots__ = ("file", "line", "level", "rule", "title", "code", "fix", "sources", "note")

    def __init__(self, file, line, level, rule, title, code, fix, sources, note=""):
        self.file, self.line, self.level, self.rule = file, line, level, rule
        self.title, self.code, self.fix = title, code, fix
        self.sources, self.note = list(sources), note

    def to_dict(self):
        d = {k: getattr(self, k) for k in self.__slots__}
        d["level_cn"] = LEVELS[self.level][0]
        d["source_refs"] = [dict(id=s, **SOURCES[s]) for s in self.sources]
        return d


_KEY_RE = re.compile(r"\b[A-Z0-9]{5}(?:-[A-Z0-9]{5}){4}\b", re.I)


def mask_secrets(s: str) -> str:
    """报告里不留完整产品密钥。"""
    return _KEY_RE.sub(lambda m: "XXXXX-XXXXX-XXXXX-XXXXX-" + m.group(0)[-5:], s)


def _clip(s: str, n=240) -> str:
    s = mask_secrets(s.strip())
    return s if len(s) <= n else s[:n - 1] + "…"


# ===========================================================================
# 3. 文件类型与注释
# ===========================================================================

BAT_EXT = {".bat", ".cmd"}
PS_EXT = {".ps1", ".psm1", ".psd1"}
VBS_EXT = {".vbs", ".vbe"}
WSH_EXT = {".wsf", ".hta"}
VBA_TEXT_EXT = {".bas", ".cls", ".frm"}
OFFICE_EXT = {".xlsm", ".xlsb", ".xls", ".xla", ".xlam", ".xltm", ".docm", ".doc", ".dotm", ".pptm", ".potm", ".ppam"}
CODE_EXT = {".py", ".js", ".mjs", ".cjs", ".ts", ".cs", ".vb", ".java", ".go", ".rs", ".c", ".cpp", ".h", ".kt",
            ".lua", ".rb", ".pl", ".php", ".ahk", ".au3", ".nsi", ".iss", ".ini", ".cfg", ".conf", ".json", ".xml",
            ".yml", ".yaml", ".toml", ".html", ".htm", ".reg", ".sh"}
DOC_EXT = {".txt", ".md", ".log"}
SKIP_DIRS = {".git", ".svn", ".hg", "__pycache__", ".venv", "venv", ".idea", ".vs"}


def file_kind(path: str) -> str:
    ext = os.path.splitext(path)[1].lower()
    if ext in BAT_EXT:
        return "bat"
    if ext in PS_EXT:
        return "ps"
    if ext in VBS_EXT:
        return "vbs"
    if ext in WSH_EXT:
        return "wsh"
    if ext in VBA_TEXT_EXT:
        return "vba"
    if ext in OFFICE_EXT:
        return "office"
    if ext in CODE_EXT:
        return "code"
    if ext in DOC_EXT:
        return "doc"
    return ""


def is_comment(kind: str, ext: str, stripped: str) -> bool:
    low = stripped.lower()
    if not low:
        return True
    if kind == "bat":
        return low.startswith("::") or re.match(r"@?rem(\s|$)", low) is not None
    if kind in ("vbs", "vba") or ext == ".vb":
        return low.startswith("'") or re.match(r"rem(\s|$)", low) is not None
    if kind == "ps" or ext in (".py", ".rb", ".pl", ".sh", ".yml", ".yaml", ".toml", ".conf", ".cfg"):
        return low.startswith("#")
    if ext in (".js", ".mjs", ".cjs", ".ts", ".cs", ".java", ".go", ".rs", ".c", ".cpp", ".h", ".kt", ".php"):
        return low.startswith("//") or low.startswith("/*") or low.startswith("*")
    if ext in (".ini", ".ahk", ".au3", ".nsi", ".iss", ".reg"):
        return low.startswith(";")
    if ext == ".lua":
        return low.startswith("--")
    return False


def decode_text(raw: bytes) -> str:
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16", "replace")
    if raw[:3] == b"\xef\xbb\xbf":
        return raw[3:].decode("utf-8", "replace")
    if len(raw) >= 4 and raw[1:4:2] == b"\0\0" and raw[0:4:2] != b"\0\0":
        return raw.decode("utf-16-le", "replace")
    for enc in ("utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


# ===========================================================================
# 4. wmic 命令解析与替换写法
# ===========================================================================

WMIC_RE = re.compile(r"(?<![\w.\-])wmic(?:\.exe)?(?![\w\-])", re.I)
WMIC_FOD_RE = re.compile(r"(Add-Capability|Add-WindowsCapability)\b.*\bWMIC\b|\bWMIC~~~~", re.I)


def split_cmdline(s: str) -> list:
    """按 cmd 的习惯切词：空白分隔，双引号里的空白不切，引号保留在词里；遇到 | > < & ) ` 或闭合引号就停。"""
    toks, cur, inq, depth, i = [], "", False, 0, 0
    while i < len(s):
        c = s[i]
        if c == '"':
            inq = not inq
            cur += c
        elif not inq and c == "(":
            depth += 1
            cur += c
        elif not inq and c == ")" and depth > 0:
            depth -= 1
            cur += c
        elif not inq and depth > 0:
            cur += c
        elif not inq and c in " \t,":
            if c == "," and cur:
                cur += c
            elif cur:
                toks.append(cur)
                cur = ""
        elif not inq and (c in "|<>&)`'" or (c == "^" and i + 1 < len(s) and s[i + 1] in "|&<>")):
            break
        else:
            cur += c
        i += 1
    if cur:
        toks.append(cur)
    # "get a, b" → 把逗号结尾的词和下一个词合并
    out = []
    for t in toks:
        if out and out[-1].endswith(","):
            out[-1] += t
        else:
            out.append(t)
    return out


def _unq(s: str) -> str:
    s = s.strip()
    if len(s) >= 2 and s[0] == s[-1] == '"':
        s = s[1:-1]
    return s


def parse_wmic(rest: str) -> dict:
    """rest 是 wmic 后面的部分。返回 {alias, cls, where, verb, props, args, node, fmt}；解析不了返回 {}。"""
    toks = split_cmdline(rest)
    info = {"alias": "", "cls": "", "where": "", "verb": "", "props": [], "args": [], "node": "", "fmt": ""}
    i = 0
    while i < len(toks) and toks[i].startswith("/"):
        t = toks[i]
        m = re.match(r"/node:(.+)", t, re.I)
        if m:
            info["node"] = _unq(m.group(1))
        i += 1
    if i >= len(toks):
        return {}
    head = toks[i].lower()
    if head in ("path", "class"):
        if i + 1 >= len(toks):
            return {}
        info["cls"] = _unq(toks[i + 1])
        i += 2
    else:
        info["alias"] = head
        info["cls"] = WMIC_ALIASES.get(head, "")
        i += 1
    if i < len(toks) and toks[i].lower() == "where":
        if i + 1 < len(toks):
            w = _unq(toks[i + 1])
            if w.startswith("(") and w.endswith(")"):
                w = w[1:-1]
            info["where"] = w.replace('"', "'")
        i += 2
    while i < len(toks):
        t = toks[i]
        tl = t.lower()
        if tl.startswith("/"):
            if tl.startswith("/format") or tl in ("/value", "/all"):
                info["fmt"] = tl
            i += 1
            continue
        if not info["verb"]:
            info["verb"] = tl
            if tl == "get":
                j = i + 1
                while j < len(toks) and not toks[j].startswith("/"):
                    info["props"] += [p for p in toks[j].split(",") if p]
                    j += 1
                i = j
                continue
            if tl == "call" and i + 1 < len(toks):
                info["method"] = toks[i + 1]
                info["args"] = toks[i + 2:]
                break
            if tl in ("set", "create"):
                info["args"] = toks[i + 1:]
                break
        i += 1
    if not info["verb"]:
        info["verb"] = "list"
    return info


def _ps_filter(where: str, for_bat: bool) -> str:
    if not where:
        return ""
    if for_bat:  # 整段放在 cmd 的一对双引号里，里面不再出现双引号
        return " -Filter '" + where.replace("'", "''") + "'"
    return ' -Filter "' + where + '"'


def _prop_case(cls: str, p: str) -> str:
    known = {"uuid": "UUID", "serialnumber": "SerialNumber", "processorid": "ProcessorId", "name": "Name",
             "caption": "Caption", "version": "Version", "buildnumber": "BuildNumber", "macaddress": "MACAddress",
             "processid": "ProcessId", "commandline": "CommandLine", "freespace": "FreeSpace", "size": "Size",
             "deviceid": "DeviceID", "model": "Model", "manufacturer": "Manufacturer", "capacity": "Capacity",
             "identifyingnumber": "IdentifyingNumber", "smbiosbiosversion": "SMBIOSBIOSVersion", "vendor": "Vendor",
             "product": "Product", "ipaddress": "IPAddress", "state": "State", "startmode": "StartMode",
             "lastbootuptime": "LastBootUpTime", "localdatetime": "LocalDateTime", "hotfixid": "HotFixID",
             "installedon": "InstalledOn", "numberofcores": "NumberOfCores", "totalphysicalmemory": "TotalPhysicalMemory",
             "executablepath": "ExecutablePath", "volumename": "VolumeName", "drivetype": "DriveType",
             "osarchitecture": "OSArchitecture", "username": "UserName", "domain": "Domain"}
    return known.get(p.lower(), p)


def wmic_to_ps(info: dict, for_bat: bool = False) -> tuple:
    """返回 (PowerShell 写法, 附加说明)。for_bat=True 时写法可以直接放进 powershell -Command \"...\"。"""
    cls = info.get("cls")
    if not cls:
        return "", "没认出 wmic 别名“%s”，运行 python win_legacy_scan.py rules 查别名对照表" % info.get("alias", "")
    notes = []
    base = "Get-CimInstance " + cls + _ps_filter(info["where"], for_bat)
    if info["node"]:
        base += " -ComputerName " + info["node"]
        notes.append("Get-CimInstance -ComputerName 默认走 WinRM(WSMan)，不是 wmic 用的 DCOM；对方没开 WinRM 时用 "
                     "New-CimSession -ComputerName 主机 -SessionOption (New-CimSessionOption -Protocol Dcom) 建会话再 -CimSession")
    verb, props = info["verb"], [_prop_case(cls, p) for p in info["props"]]
    if cls == "Win32_OperatingSystem" and verb == "get" and [p.lower() for p in props] == ["localdatetime"]:
        return "Get-Date -Format yyyyMMddHHmmss", "老 bat 用 wmic os get localdatetime 拿时间戳；直接用 Get-Date 格式化"
    if cls == "Win32_Product":
        notes.append("Win32_Product 很慢且会让 Windows Installer 逐个校验已装的 MSI；只想列已装软件就读注册表卸载项："
                     "Get-ItemProperty HKLM:\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\*")
    if verb == "get":
        if len(props) == 1 and props[0] != "*":
            ps = "(" + base + ")." + props[0]
            if cls in ("Win32_ComputerSystemProduct", "Win32_BaseBoard", "Win32_BIOS", "Win32_DiskDrive", "Win32_SystemEnclosure"):
                notes.append("拿序列号/UUID 做机器码：组装机、虚拟机常见空值、全 0、“To be filled by O.E.M.”，"
                             "要降级到别的字段（python win_legacy_scan.py template machine-id-bat）")
        elif props:
            ps = base + " | Select-Object " + ",".join(props)
        else:
            ps = base
        if info["fmt"] in ("/value", "/format:list") and len(props) != 1:
            ps += " | Format-List"
    elif verb == "list":
        ps = base + " | Format-List"
    elif verb == "delete":
        if cls == "Win32_Process":
            ps = base + " | Invoke-CimMethod -MethodName Terminate"
        else:
            ps = base + " | Remove-CimInstance"
    elif verb == "call":
        m = info.get("method", "")
        if cls == "Win32_Process" and m.lower() == "create":
            cmd = _unq(" ".join(info["args"])).replace("'", "''")
            ps = "Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{CommandLine='" + cmd + "'}"
        elif info["where"]:
            ps = base + " | Invoke-CimMethod -MethodName " + m
            if info["args"]:
                notes.append("方法参数改成 -Arguments @{参数名=值}，参数名用 (Get-CimClass %s).CimClassMethods['%s'].Parameters 查" % (cls, m))
        else:
            ps = "Invoke-CimMethod -ClassName " + cls + " -MethodName " + m
            if info["args"]:
                notes.append("方法参数改成 -Arguments @{参数名=值}")
    elif verb == "set":
        kv = []
        for a in info["args"]:
            for part in a.split(","):
                if "=" in part:
                    k, v = part.split("=", 1)
                    kv.append("%s=%s" % (k.strip(), ("'" + _unq(v).replace("'", "''") + "'") if not re.fullmatch(r"\d+|true|false", _unq(v), re.I) else _unq(v)))
        ps = base + " | Set-CimInstance -Property @{" + "; ".join(kv) + "}"
    else:
        ps = base
    return ps, "；".join(notes)


def wmic_to_wql(info: dict) -> str:
    """VBA/VBS 里用 winmgmts 直接查 WMI 的写法（只处理 get/list）。"""
    cls = info.get("cls")
    if not cls or info.get("verb") not in ("get", "list"):
        return ""
    props = [_prop_case(cls, p) for p in info.get("props", [])] or ["*"]
    where = (" WHERE " + info["where"].replace('"', "'")) if info.get("where") else ""
    q = "SELECT %s FROM %s%s" % (",".join(props), cls, where)
    first = props[0] if props != ["*"] else "Name"
    return (r'For Each o In GetObject("winmgmts:\\.\root\cimv2").ExecQuery("%s"): v = o.%s: Exit For: Next'
            % (q.replace('"', '""'), first))


def bat_line_for(ps: str, var: str = "VAL") -> str:
    """bat 里接 PowerShell 输出的 for /f 写法（ps 里不能有双引号）。"""
    return 'for /f "usebackq delims=" %%%%i in (`powershell -NoProfile -Command "%s"`) do set "%s=%%%%i"' % (ps, var)


def bat_run_for(ps: str) -> str:
    return 'powershell -NoProfile -Command "%s"' % ps


# ===========================================================================
# 5. 规则
# ===========================================================================

PS2_RE = re.compile(r"\bpowershell(?:\.exe)?\b[^\n]*?\s[-/]v(?:e(?:r(?:s(?:i(?:o(?:n)?)?)?)?)?)?\s+2(?:\.0)?(?![\d.])", re.I)
PS2_FEATURE_RE = re.compile(r"MicrosoftWindowsPowerShellV2(?:Root)?", re.I)
VBSFILE_RE = re.compile(r"[\w\\/:.\-%~$!{}]*?([\w\-.%~$!{}]+)\.(vbs|vbe)\b", re.I)
WSH_HOST_RE = re.compile(r"\b(cscript|wscript)(?:\.exe)?\b", re.I)
WSH_VBS_ENGINE_RE = re.compile(r"//e:vbs(cript)?\b", re.I)
SLMGR_RE = re.compile(r"(?<![\w.\-])slmgr(?:\.vbs)?(?![\w\-])", re.I)
SYSVBS_RE = re.compile(r"(?<![\w.\-])(winrm|prnmngr|prnport|prndrvr|prnjobs|prncnfg|prnqctl|pubprn)(?:\.vbs|\.cmd)?(?![\w\-])", re.I)
REGEXP_RE = re.compile(r"VBScript\.RegExp|VBScript_RegExp_(?:55|10)\b", re.I)
SCRIPTCTL_LANG_RE = re.compile(r"\.Language\s*=\s*\"?VBScript\"?", re.I)
GWMI_RE = re.compile(r"(?<![\w\-])(Get-WmiObject|gwmi|Invoke-WmiMethod|Set-WmiInstance|Remove-WmiObject|Register-WmiEvent)(?![\w\-])", re.I)
WSH_LANG_RE = re.compile(r"language\s*=\s*[\"']?vbscript|type\s*=\s*[\"']text/vbscript", re.I)


def _slmgr_fix(rest: str) -> tuple:
    m = re.search(r"(?:^|\s)[/\-]([a-z][a-z\-]*)", rest, re.I)
    if not m:
        return "", "没认出 slmgr 参数"
    opt = m.group(1).lower()
    if opt in SLMGR_MAP:
        cmd, src = SLMGR_MAP[opt]
        if opt == "ipk":
            km = _KEY_RE.search(rest)
            cmd = "Invoke-OSLicense -InstallProductKey " + ("<你的密钥>" if not km else "<原密钥>")
        elif opt == "skms":
            am = re.search(r"[/\-]skms\s+([^\s:\"]+)(?::(\d+))?", rest, re.I)
            if am:
                cmd = "Set-KmsLicenseInfo -ServerName " + am.group(1) + (" -Port " + am.group(2) if am.group(2) else "")
        how = "微软原文给的对照" if src == "ms" else "按 OSLicense 模块自带帮助(Get-Help)对照，用前 Get-Help %s -Full 复核" % cmd.split()[0]
        return cmd, how
    if opt in ("dti", "atp"):
        return "", "离线电话激活：OSLicense 有 Invoke-OSLicense -ActivateOffline/-ConfirmationID 参数，但本工具没核实与 /%s 的一一对应，先看 Get-Help Invoke-OSLicense -Full" % opt
    return "", "/%s 没有核过的对照，先看 Get-Command -Module OSLicense" % opt


def scan_lines(text: str, path: str, kind: str, ext: str) -> list:
    """逐行扫一个文本（脚本、源码或 VBA 模块）。"""
    out = []
    in_block = False
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    is_bat_like = kind == "bat"
    for no, line in enumerate(lines, 1):
        st = line.strip()
        if kind == "ps":
            if in_block:
                if "#>" in st:
                    in_block = False
                continue
            if st.startswith("<#"):
                in_block = "#>" not in st[2:]
                continue
        if is_comment(kind, ext, st):
            continue
        low = st.lower()

        # --- WMIC ---
        if WMIC_FOD_RE.search(st):
            out.append(Finding(path, no, "broken", "W02", "想用 DISM/可选功能装回 WMIC：Windows 11 上已经装不回了",
                               st, "删掉这一步，把脚本里的 wmic 换成 PowerShell（见同文件其它 W01 条目）",
                               ["wmic_win11", "server_list"],
                               "微软提供的临时包 wmic_dlc.zip 自己写明“not a secure, long-term solution”；Windows Server 2025 仍可用 FoD 装，Server 2028（预览）列入移除"))
        else:
            for m in WMIC_RE.finditer(st):
                rest = st[m.end():]
                info = parse_wmic(rest)
                if (not info or not info.get("cls")) and kind == "code":
                    # 源码里常见 ['wmic', 'csproduct', 'get', 'uuid'] 这种列表写法
                    info = parse_wmic(re.sub(r"[\"'\[\],]", " ", rest.split(")")[0])) or info
                if info:
                    ps, note = wmic_to_ps(info)
                    fix = ps or ""
                    if ps and kind == "bat":
                        ps_bat, _ = wmic_to_ps(info, for_bat=True)
                        fix = "PowerShell：%s\nbat：%s" % (ps, bat_line_for(ps_bat) if info["verb"] == "get" else bat_run_for(ps_bat))
                    if ps and kind in ("vba", "vbs"):
                        wql = wmic_to_wql(info)
                        if wql:
                            fix = "%s：%s\nPowerShell：%s" % ("VBA" if kind == "vba" else "VBS", wql, ps)
                            note = (note + "；" if note else "") + "VBA/VBS 直接用 WMI 不用起进程（WMI 没删，删的是 wmic.exe）"
                    if kind == "bat" and re.match(r"for\s+/f", low):
                        note = (note + "；" if note else "") + "for /f 里：改用 usebackq + 反引号，去掉 skip=1 和处理表头/空行的写法（PowerShell 只输出值）"
                else:
                    fix, note = "", "没解析出 wmic 子命令，对照 python win_legacy_scan.py rules"
                out.append(Finding(path, no, "broken", "W01", "调用 wmic：Windows 11 已删除，Server 2028（预览）列入移除",
                                   st, fix, ["wmic_win11", "server_list"], note))
                break

        # --- slmgr ---
        sm = SLMGR_RE.search(st)
        if sm:
            cmd, how = _slmgr_fix(st[sm.end():])
            out.append(Finding(path, no, "scheduled", "V03", "slmgr.vbs 是 VBScript：随 VBScript 移除不可用",
                               st, cmd, ["slmgr", "vbs_timeline"],
                               how + "；先 Get-Module -ListAvailable OSLicense 确认本机有这个模块"))

        # --- Windows 自带的 .vbs 命令（winrm 等）---
        if kind in ("bat", "ps", "vba"):
            for m in SYSVBS_RE.finditer(st):
                name = m.group(1).lower()
                if name == "winrm" and kind == "ps" and re.search(r"\bwinrm\s*[:\\]|WSMan:", st, re.I):
                    continue
                out.append(Finding(path, no, "scheduled", "V04", "%s 底层是 VBScript 脚本" % m.group(1),
                                   st, SYSTEM_VBS_CMDS[name], ["vbs_timeline", "server_list"]))
                break

        # --- 调 .vbs / cscript ---
        if kind in ("bat", "ps", "code", "vba", "wsh") and not sm:
            vm = VBSFILE_RE.search(st)
            host = WSH_HOST_RE.search(st)
            engine = WSH_VBS_ENGINE_RE.search(st)
            sysname = vm and vm.group(1).lower() in SYSTEM_VBS_CMDS
            if (vm and not sysname) or (host and engine):
                out.append(Finding(path, no, "scheduled", "V02", "调用 VBScript 脚本（cscript/wscript/.vbs）",
                                   st, "把被调的 .vbs 改写成 PowerShell（.ps1），这里改成 powershell -NoProfile -ExecutionPolicy Bypass -File xxx.ps1",
                                   ["vbs_timeline", "server_list"],
                                   "约 2027 年起 VBScript 默认不启用（可手动启用），之后移除；Server 2028（预览）已移除"))

        # --- VBScript.RegExp ---
        if kind != "vbs":
            rm = REGEXP_RE.search(st)
            if rm:
                if kind == "vba":
                    fix = "升级到 Microsoft 365 Office 2508（Build 19127.20154）或更高：VBA 自带 RegExp，CreateObject 写法照常可用"
                    note = "停在 2508 以下的 Office，遇到 Windows 禁用/移除 VBScript 后这里会报错；老的永久版/LTSC 微软没写，需要自己测"
                else:
                    fix = "改用宿主语言自己的正则（PowerShell 用 -match / [regex]）"
                    note = ""
                out.append(Finding(path, no, "scheduled", "V05", "使用 VBScript.RegExp（vbscript.dll 里的正则）",
                                   st, fix, ["vba_regexp", "vbs_timeline"], note))

        # --- ScriptControl 跑 VBScript ---
        if SCRIPTCTL_LANG_RE.search(st):
            out.append(Finding(path, no, "scheduled", "V06", "ScriptControl 用 VBScript 引擎执行代码",
                               st, "把要动态执行的逻辑直接写成 VBA，或改由 PowerShell 处理", ["vbs_timeline"],
                               "Language=\"VBScript\" 走的就是系统 VBScript 引擎"))

        # --- PowerShell 2.0 ---
        if PS2_RE.search(st):
            out.append(Finding(path, no, "info", "P01", "powershell -Version 2：2.0 引擎已移除，会改用 5.1",
                               st, "删掉 -Version 2 参数，用 5.1 实测一遍", ["ps2"], "微软：多数脚本照常能跑，少数依赖 2.0 行为的会出错"))
        if PS2_FEATURE_RE.search(st):
            out.append(Finding(path, no, "info", "P02", "启用 PowerShell 2.0 可选功能：这个功能已从 Windows 移除",
                               st, "删掉这一步", ["ps2"]))

        # --- Get-WmiObject（不是本次删除对象，顺带提示）---
        if kind == "ps" and GWMI_RE.search(st):
            g = GWMI_RE.search(st).group(1)
            rep = {"get-wmiobject": "Get-CimInstance", "gwmi": "Get-CimInstance", "invoke-wmimethod": "Invoke-CimMethod",
                   "set-wmiinstance": "Set-CimInstance", "remove-wmiobject": "Remove-CimInstance",
                   "register-wmievent": "Register-CimIndicationEvent"}[g.lower()]
            out.append(Finding(path, no, "info", "P03", "%s：Windows PowerShell 5.1 里还能用，PowerShell 7 没有" % g,
                               st, "换成 %s" % rep, ["server_list"],
                               "Windows Server 2028（预览）弃用 Windows PowerShell 5.1、建议迁到 PowerShell 7"))
    return out


def scan_text_file(path: str, text: str, kind: str) -> list:
    ext = os.path.splitext(path)[1].lower()
    out = []
    if kind == "vbs":
        if ext == ".vbe":
            out.append(Finding(path, 1, "scheduled", "V01", "VBScript 编码脚本(.vbe)：内容加密，本工具读不了，整份要改写",
                               "（.vbe 编码内容）", "找到原始 .vbs 源码改写成 PowerShell", ["vbs_timeline", "server_list"]))
            return out
        out.append(Finding(path, 1, "scheduled", "V01", "整份是 VBScript 脚本：约 2027 年起默认不启用，之后移除",
                           "（整个 .vbs 文件）", "改写成 PowerShell；临时可在“可选功能”里保持 VBScript 启用",
                           ["vbs_timeline", "server_list"]))
    if kind == "wsh":
        for no, line in enumerate(text.splitlines(), 1):
            if WSH_LANG_RE.search(line):
                out.append(Finding(path, no, "scheduled", "V01", "%s 里有 VBScript 代码" % ext,
                                   line, "VBScript 部分改写成 PowerShell 或 JavaScript", ["vbs_timeline", "server_list"]))
                break
    out.extend(scan_lines(text, path, kind if kind != "wsh" else "code", ext))
    return out


# ===========================================================================
# 6. Office 文件里的 VBA（OLE 复合文档 + MS-OVBA 解压）
# ===========================================================================

CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")
_END, _FREE = 0xFFFFFFFE, 0xFFFFFFFF


class VbaError(Exception):
    pass


class Cfb:
    """只读 OLE 复合文档（MS-CFB）。"""

    def __init__(self, data: bytes):
        if len(data) < 512 or data[:8] != CFB_MAGIC:
            raise VbaError("不是 OLE 复合文档")
        self.data = data
        major = struct.unpack_from("<H", data, 0x1A)[0]
        self.ss = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.ms = 1 << struct.unpack_from("<H", data, 0x20)[0]
        if self.ss not in (512, 4096) or major not in (3, 4):
            raise VbaError("OLE 版本或扇区大小不支持")
        n_fat, first_dir, _t, self.cutoff, first_mf, n_mf, first_difat, n_difat = struct.unpack_from("<8I", data, 0x2C)
        difat = list(struct.unpack_from("<109I", data, 0x4C))
        sect, guard, per = first_difat, 0, self.ss // 4 - 1
        while sect not in (_END, _FREE) and guard <= n_difat:
            vals = struct.unpack_from("<%dI" % (per + 1), self._sector(sect))
            difat.extend(vals[:per])
            sect, guard = vals[per], guard + 1
        self.fat = []
        for s in [s for s in difat if s not in (_FREE, _END)][:n_fat]:
            self.fat.extend(struct.unpack_from("<%dI" % (self.ss // 4), self._sector(s)))
        d = self._chain(first_dir, None)
        self.ents = []
        for i in range(len(d) // 128):
            r = d[i * 128:(i + 1) * 128]
            nl = struct.unpack_from("<H", r, 64)[0]
            name = r[:max(0, nl - 2)].decode("utf-16-le", "replace") if 2 <= nl <= 64 else ""
            left, right, child = struct.unpack_from("<III", r, 68)
            start = struct.unpack_from("<I", r, 116)[0]
            size = struct.unpack_from("<Q", r, 120)[0] & (0xFFFFFFFF if major == 3 else 0xFFFFFFFFFFFFFFFF)
            self.ents.append({"name": name, "type": r[66], "l": left, "r": right, "c": child,
                              "start": start, "size": size, "path": ""})
        if not self.ents or self.ents[0]["type"] != 5:
            raise VbaError("OLE 目录损坏")
        root = self.ents[0]
        self.minifat = []
        if n_mf and first_mf not in (_END, _FREE):
            mf = self._chain(first_mf, None)
            self.minifat = list(struct.unpack_from("<%dI" % (len(mf) // 4), mf))
        self.mini = self._chain(root["start"], root["size"]) if root["start"] not in (_END, _FREE) else b""
        self._walk(0, "", {0})

    def _sector(self, sid):
        off = (sid + 1) * self.ss
        chunk = self.data[off:off + self.ss]
        if not chunk:
            raise VbaError("OLE 扇区越界")
        return chunk + b"\0" * (self.ss - len(chunk))

    def _chain(self, start, size):
        out, s, seen = [], start, set()
        while s not in (_END, _FREE):
            if s in seen or s >= len(self.fat):
                raise VbaError("OLE 扇区链损坏")
            seen.add(s)
            out.append(self._sector(s))
            s = self.fat[s]
            if size is not None and len(out) * self.ss >= size:
                break
        b = b"".join(out)
        return b if size is None else b[:size]

    def _minichain(self, start, size):
        out, s, seen = [], start, set()
        while s not in (_END, _FREE) and len(out) * self.ms < size:
            if s in seen or s >= len(self.minifat):
                raise VbaError("OLE 小流链损坏")
            seen.add(s)
            out.append(self.mini[s * self.ms:(s + 1) * self.ms])
            s = self.minifat[s]
        return b"".join(out)[:size]

    def _walk(self, sid, prefix, seen):
        stack = [self.ents[sid]["c"]]
        while stack:
            k = stack.pop()
            if k == _FREE or k >= len(self.ents) or k in seen:
                continue
            seen.add(k)
            e = self.ents[k]
            e["path"] = prefix + e["name"]
            stack += [e["l"], e["r"]]
            if e["type"] in (1, 5):
                self._walk(k, e["path"] + "/", seen)

    def find(self, path):
        low = path.lower()
        for e in self.ents:
            if e["path"].lower() == low and e["path"]:
                return e
        return None

    def read(self, e):
        if e["size"] < self.cutoff:
            return self._minichain(e["start"], e["size"])
        return self._chain(e["start"], e["size"])


def ovba_decompress(data: bytes) -> bytes:
    """MS-OVBA 2.4.1 压缩容器解压。"""
    if not data or data[0] != 1:
        raise VbaError("VBA 压缩容器签名不对")
    out, pos, n = bytearray(), 1, len(data)
    while pos + 2 <= n:
        hdr = struct.unpack_from("<H", data, pos)[0]
        end = min(pos + (hdr & 0x0FFF) + 3, n)
        pos += 2
        base = len(out)
        if not hdr & 0x8000:
            out += data[pos:pos + 4096]
            pos += 4096
            continue
        while pos < end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if not (flags >> bit) & 1:
                    out.append(data[pos])
                    pos += 1
                    continue
                if pos + 2 > end:
                    raise VbaError("VBA 压缩数据截断")
                tok = struct.unpack_from("<H", data, pos)[0]
                pos += 2
                dlen = len(out) - base
                bc = max(math.ceil(math.log2(dlen)) if dlen > 1 else 0, 4)
                length = (tok & (0xFFFF >> bc)) + 3
                src = len(out) - ((tok >> (16 - bc)) + 1)
                if src < base:
                    raise VbaError("VBA 压缩数据损坏")
                for k in range(length):
                    out.append(out[src + k])
        pos = end
    return bytes(out)


def _cp(cp: int) -> str:
    return {936: "gbk", 950: "big5", 932: "cp932", 949: "cp949", 65001: "utf-8", 1200: "utf-16-le",
            10008: "gb2312"}.get(cp, "cp%d" % cp)


def _dec(b: bytes, cp: int) -> str:
    try:
        return b.decode(_cp(cp), "replace")
    except LookupError:
        return b.decode("latin-1")


def parse_dir(d: bytes):
    """解析解压后的 VBA/dir 流：返回 (代码页, 模块列表, 引用串列表)。"""
    pos, n, cp, mods, refs, cur = 0, len(d), 1252, [], [], None
    while pos + 6 <= n:
        rid, size = struct.unpack_from("<HI", d, pos)
        pos += 6
        if rid == 0x0009:  # PROJECTVERSION：size 写 4，实际 6 字节
            pos += 6
            continue
        if pos + size > n:
            break
        body = d[pos:pos + size]
        pos += size
        if rid == 0x0003 and size == 2:
            cp = struct.unpack("<H", body)[0]
        elif rid in (0x000D, 0x000E, 0x0016, 0x003E, 0x002F, 0x0030, 0x0033):  # 各类 REFERENCE 记录：只取里面的可读串
            refs.append(_dec(body, cp))
        elif rid == 0x0019:
            cur = {"name": _dec(body, cp), "stream": None, "offset": 0}
            mods.append(cur)
        elif cur is not None and rid == 0x0047:
            cur["name"] = body.decode("utf-16-le", "replace") or cur["name"]
        elif cur is not None and rid == 0x001A:
            cur["stream"] = _dec(body, cp)
        elif cur is not None and rid == 0x0032 and body:
            cur["stream"] = body.decode("utf-16-le", "replace")
        elif cur is not None and rid == 0x0031 and size == 4:
            cur["offset"] = struct.unpack("<I", body)[0]
        elif rid == 0x0010:
            break
    return cp, mods, refs


def vba_from_cfb(cfb: Cfb, source: str) -> list:
    """返回 [(模块名, 代码)]，另加一项 ('<引用>', 引用串) 方便查工程引用。"""
    res = []
    for e in cfb.ents:
        parts = e["path"].split("/")
        if e["type"] != 2 or len(parts) < 2 or parts[-1].lower() != "dir" or parts[-2].lower() != "vba":
            continue
        vdir = "/".join(parts[:-1])
        cp, mods, refs = parse_dir(ovba_decompress(cfb.read(e)))
        if refs:
            res.append(("<工程引用>", "\n".join(refs)))
        for m in mods:
            se = cfb.find(vdir + "/" + (m["stream"] or m["name"]))
            if se is None:
                continue
            try:
                code = _dec(ovba_decompress(cfb.read(se)[m["offset"]:]), cp)
            except VbaError as ex:
                code = "' [解压失败：%s]" % ex
            res.append((m["name"], code))
    return res


def extract_vba(path: str, data: bytes = None) -> list:
    if data is None:
        with open(path, "rb") as f:
            data = f.read()
    if data[:8] == CFB_MAGIC:
        return vba_from_cfb(Cfb(data), path)
    if data[:2] == b"PK":
        try:
            zf = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile:
            raise VbaError("压缩包损坏")
        res = []
        for zi in zf.infolist():
            if zi.filename.lower().endswith("vbaproject.bin"):
                res += vba_from_cfb(Cfb(zf.read(zi)), path)
        return res
    raise VbaError("不认识的 Office 文件格式")


def scan_office(path: str, shown: str = None) -> tuple:
    """返回 (发现项, 模块数)。"""
    mods = extract_vba(path)
    out, count = [], 0
    for name, code in mods:
        loc = "%s!%s" % (shown or path, name)
        if name == "<工程引用>":
            if REGEXP_TYPELIB.lower() in code.lower() or "vbscript regular expressions" in code.lower():
                out.append(Finding(loc, 0, "scheduled", "V05",
                                   "工程引用了“Microsoft VBScript Regular Expressions”（vbscript.dll）",
                                   "工具→引用：Microsoft VBScript Regular Expressions",
                                   "升级到 Microsoft 365 Office 2508（Build 19127.20154）或更高：VBA 自带 RegExp，2508 之前建的引用照常能用",
                                   ["vba_regexp", "vbs_timeline"],
                                   "停在 2508 以下的 Office，遇到 Windows 禁用/移除 VBScript 后会报错"))
            continue
        count += 1
        out.extend(scan_lines(code, loc, "vba", ".bas"))
    return out, count


# ===========================================================================
# 7. 扫描入口
# ===========================================================================

def iter_files(paths):
    """产出 (真实路径, 报告里显示的路径)。目录里的文件显示成“目录名/相对路径”，报告里不带本机绝对路径。"""
    for p in paths:
        if os.path.isdir(p):
            top = os.path.basename(os.path.abspath(p)) or p
            for root, dirs, files in os.walk(p):
                dirs[:] = sorted(d for d in dirs if d not in SKIP_DIRS)
                for f in sorted(files):
                    fp = os.path.join(root, f)
                    yield fp, os.path.join(top, os.path.relpath(fp, p))
        else:
            yield p, p


def scan(paths, all_text=False, max_mb=5.0) -> dict:
    findings, stats = [], {"files": 0, "office_files": 0, "vba_modules": 0, "skipped": [], "errors": []}
    for fp, shown in iter_files(paths):
        kind = file_kind(fp)
        if not kind or (kind == "doc" and not all_text):
            continue
        if os.path.basename(fp).startswith("~$"):
            continue
        try:
            size = os.path.getsize(fp)
        except OSError as e:
            stats["errors"].append("%s：%s" % (shown, e))
            continue
        if size > max_mb * 1024 * 1024:
            stats["skipped"].append("%s（超过 %.0f MB）" % (shown, max_mb))
            continue
        stats["files"] += 1
        if kind == "office":
            try:
                fs, n = scan_office(fp, shown)
            except (VbaError, struct.error, IndexError, ValueError) as e:
                stats["errors"].append("%s：%s" % (shown, e))
                continue
            stats["office_files"] += 1
            stats["vba_modules"] += n
            findings += fs
            continue
        try:
            with open(fp, "rb") as f:
                raw = f.read()
        except OSError as e:
            stats["errors"].append("%s：%s" % (shown, e))
            continue
        if b"\0" in raw[:4096] and not raw.startswith((b"\xff\xfe", b"\xfe\xff")) and kind != "vbs":
            if not (len(raw) >= 4 and raw[1:4:2] == b"\0\0"):
                continue  # 二进制
        findings += scan_text_file(shown, decode_text(raw), kind)
    findings.sort(key=lambda f: (LEVELS[f.level][1], f.file, f.line))
    return {"findings": findings, "stats": stats}


def summarize(rep: dict) -> dict:
    fs = rep["findings"]
    by_level = {k: 0 for k in LEVELS}
    by_rule = {}
    for f in fs:
        by_level[f.level] += 1
        by_rule.setdefault(f.rule, [f.title, 0])
        by_rule[f.rule][1] += 1
    files = sorted({f.file.split("!")[0] for f in fs})
    return {"total": len(fs), "by_level": by_level, "by_rule": by_rule, "files_with_findings": len(files)}


# ===========================================================================
# 8. 报告
# ===========================================================================

DISCLAIMER = ("没扫到不等于没问题：编译好的 exe/dll、.vbe 编码脚本、数据库里存的脚本、组态软件工程文件里的脚本本工具都读不到；"
              "工控/组态软件自带的 VBS 是否走系统 VBScript 引擎要问厂商。替换写法请在目标机器上实测后再上线。")


def _src_text(f: Finding) -> str:
    return "；".join("%s %s" % (SOURCES[s]["date"], SOURCES[s]["url"]) for s in f.sources)


def render_markdown(rep: dict, title="Windows 老脚本体检报告") -> str:
    s, st = summarize(rep), rep["stats"]
    L = ["# " + title, "",
         "扫描文件 %d 个（Office 文件 %d 个、VBA 模块 %d 个），有问题的文件 %d 个。" % (
             st["files"], st["office_files"], st["vba_modules"], s["files_with_findings"]), "",
         "| 等级 | 条数 |", "|---|---|"]
    for k, (cn, _o) in LEVELS.items():
        L.append("| %s | %d |" % (cn, s["by_level"][k]))
    L += ["", "## 明细", "", "| 等级 | 规则 | 位置 | 原代码 | 建议改法 | 依据 |", "|---|---|---|---|---|---|"]
    for f in rep["findings"]:
        fix = (f.fix + ("（" + f.note + "）" if f.note else "")).replace("\n", "<br>")
        L.append("| %s | %s %s | %s:%s | `%s` | %s | %s |" % (
            LEVELS[f.level][0], f.rule, _md(f.title), _md(f.file), f.line, _md(_clip(f.code, 120)).replace("`", "'"),
            _md(fix), "<br>".join("[%s](%s)" % (SOURCES[x]["date"], SOURCES[x]["url"]) for x in f.sources)))
    L += ["", "## 依据（微软原文）", ""]
    for k, v in SOURCES.items():
        L.append("- %s：%s %s" % (v["date"], v["title"], v["url"]))
    if st["errors"]:
        L += ["", "## 读取失败", ""] + ["- " + _md(e) for e in st["errors"]]
    L += ["", "> " + DISCLAIMER, ""]
    return "\n".join(L)


def _md(s: str) -> str:
    return str(s).replace("|", "\\|").replace("\n", " ")


CSV_HEAD = ["等级", "规则", "问题", "文件", "行号", "原代码", "建议改法", "说明", "依据日期与链接"]


def render_csv(rep: dict) -> str:
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(CSV_HEAD)
    for f in rep["findings"]:
        w.writerow([LEVELS[f.level][0], f.rule, f.title, f.file, f.line, _clip(f.code), f.fix, f.note, _src_text(f)])
    return buf.getvalue()


def render_json(rep: dict) -> str:
    return json.dumps({"tool": "win-legacy-scan", "version": __version__, "summary": summarize(rep),
                       "stats": rep["stats"], "findings": [f.to_dict() for f in rep["findings"]]},
                      ensure_ascii=False, indent=2)


HTML_CSS = """body{font-family:"Microsoft YaHei","PingFang SC",sans-serif;margin:24px;color:#222}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{border:1px solid #ccc;padding:6px;vertical-align:top}
th{background:#f3f3f3}code,pre{font-family:Consolas,monospace;white-space:pre-wrap;word-break:break-all;margin:0}
.lv{padding:2px 6px;border-radius:3px;color:#fff;white-space:nowrap}.broken{background:#c62828}.scheduled{background:#ef6c00}
.info{background:#1565c0}.cards span{display:inline-block;margin-right:16px;font-size:15px}.note{color:#555;font-size:12px}
.src a{display:block;font-size:12px}"""


def render_html(rep: dict, title="Windows 老脚本体检报告") -> str:
    s, st, e = summarize(rep), rep["stats"], html.escape
    rows = []
    for f in rep["findings"]:
        src = "".join('<a href="%s" target="_blank" rel="noopener" title="%s">%s</a>' % (
            e(SOURCES[x]["url"]), e(SOURCES[x]["title"]), e(SOURCES[x]["date"])) for x in f.sources)
        rows.append('<tr><td><span class="lv %s">%s</span></td><td>%s<br>%s</td><td>%s:%s</td><td><code>%s</code></td>'
                    '<td><pre>%s</pre><div class="note">%s</div></td><td class="src">%s</td></tr>' % (
                        f.level, e(LEVELS[f.level][0]), e(f.rule), e(f.title), e(f.file), f.line, e(_clip(f.code)),
                        e(f.fix), e(f.note), src))
    cards = "".join('<span><span class="lv %s">%s</span> %d 条</span>' % (k, e(cn), s["by_level"][k])
                    for k, (cn, _o) in LEVELS.items())
    srcs = "".join('<li>%s：%s <a href="%s">%s</a></li>' % (e(v["date"]), e(v["title"]), e(v["url"]), e(v["url"]))
                   for v in SOURCES.values())
    errs = ("<h2>读取失败</h2><ul>%s</ul>" % "".join("<li>%s</li>" % e(x) for x in st["errors"])) if st["errors"] else ""
    return ("<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\"><title>%s</title><style>%s</style></head><body>"
            "<h1>%s</h1><p>扫描文件 %d 个（Office 文件 %d 个、VBA 模块 %d 个），有问题的文件 %d 个。</p><p class=\"cards\">%s</p>"
            "<table><tr><th>等级</th><th>规则</th><th>位置</th><th>原代码</th><th>建议改法</th><th>依据（微软原文日期）</th></tr>%s</table>"
            "<h2>依据（微软原文）</h2><ul>%s</ul>%s<p class=\"note\">%s</p>"
            "<p class=\"note\">win-legacy-scan %s · MIT License</p></body></html>") % (
        e(title), HTML_CSS, e(title), st["files"], st["office_files"], st["vba_modules"], s["files_with_findings"],
        cards, "".join(rows) or '<tr><td colspan="6">没有发现问题</td></tr>', srcs, errs, e(DISCLAIMER), __version__)


# ===========================================================================
# 9. 模板
# ===========================================================================

# 机器码降级逻辑写成一行 PowerShell，放进 bat 的 for /f。里面不能出现双引号、%、!。
_MID_BAD = (
    r"$bad='^(|0+|F+|None|Unknown|N/A|Default string|To be filled by O\.E\.M\.|System Serial Number|"
    r"Base Board Serial Number|Chassis Serial Number|Not Applicable|Not Specified|Not Available|0123456789|"
    r"123456789|03000200-0400-0500-0006-000700080009)$';"
)
_MID_CANDS = (
    r"$c=@(@('UUID',{(Get-CimInstance Win32_ComputerSystemProduct).UUID}),"
    r"@('BASEBOARD',{(Get-CimInstance Win32_BaseBoard).SerialNumber}),"
    r"@('BIOS',{(Get-CimInstance Win32_BIOS).SerialNumber}),"
    r"@('DISK0',{(Get-CimInstance Win32_DiskDrive -Filter 'Index=0').SerialNumber}),"
    r"@('MACHINEGUID',{(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Cryptography').MachineGuid}));"
)
_MID_LOOP = (
    r"foreach($i in $c){try{$v=([string](& $i[1])).Trim()}catch{$v=''};"
    r"$n=$v -replace '[\s-]','';"
    r"if(($v -notmatch $bad) -and ($n -notmatch '^(0+|F+)$')){"
    r"$h=[BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($i[0]+':'+$v))).Replace('-','');"
    r"Write-Output ($i[0]+'|'+$v+'|'+$h);break}}"
)
_MID_PS = _MID_BAD + _MID_CANDS + _MID_LOOP

TEMPLATES = {
    "machine-id-bat": (
        "@echo off\r\n"
        "rem 取机器码（不依赖 wmic）：UUID -> 主板序列号 -> BIOS 序列号 -> 0 号硬盘序列号 -> MachineGuid\r\n"
        "rem 值为空、全 0/全 F、\"To be filled by O.E.M.\"、\"Default string\" 等占位值时自动降级到下一个。\r\n"
        "rem MachineGuid 重装系统会变，只作最后兜底。输出：MID_SRC=来源  MID=原值  MID_HASH=SHA256(来源:原值)\r\n"
        "rem 注意：本文件不要开 EnableDelayedExpansion（PowerShell 代码里没有 ! 也最好保持关闭）。\r\n"
        "setlocal\r\n"
        "set \"MID_SRC=\" & set \"MID=\" & set \"MID_HASH=\"\r\n"
        "for /f \"usebackq tokens=1,2,3 delims=|\" %%a in (`powershell -NoProfile -Command \"" + _MID_PS + "\"`) do (\r\n"
        "  set \"MID_SRC=%%a\"\r\n"
        "  set \"MID=%%b\"\r\n"
        "  set \"MID_HASH=%%c\"\r\n"
        ")\r\n"
        "if not defined MID (\r\n"
        "  echo 取不到可用的机器码\r\n"
        "  exit /b 1\r\n"
        ")\r\n"
        "echo MID_SRC=%MID_SRC%\r\n"
        "echo MID=%MID%\r\n"
        "echo MID_HASH=%MID_HASH%\r\n"
        "endlocal & set \"MID_SRC=%MID_SRC%\" & set \"MID=%MID%\" & set \"MID_HASH=%MID_HASH%\"\r\n"
        "exit /b 0\r\n"
    ),
    "machine-id-ps1": (
        "# 取机器码（不依赖 wmic）：UUID -> 主板序列号 -> BIOS 序列号 -> 0 号硬盘序列号 -> MachineGuid\r\n"
        "# 占位值（空、全 0/全 F、To be filled by O.E.M.、Default string 等）自动降级。\r\n"
        "function Get-MachineKey {\r\n"
        "    $bad = '^(|0+|F+|None|Unknown|N/A|Default string|To be filled by O\\.E\\.M\\.|System Serial Number|' +\r\n"
        "           'Base Board Serial Number|Chassis Serial Number|Not Applicable|Not Specified|Not Available|0123456789|' +\r\n"
        "           '123456789|03000200-0400-0500-0006-000700080009)$'\r\n"
        "    $candidates = [ordered]@{\r\n"
        "        UUID        = { (Get-CimInstance Win32_ComputerSystemProduct).UUID }\r\n"
        "        BASEBOARD   = { (Get-CimInstance Win32_BaseBoard).SerialNumber }\r\n"
        "        BIOS        = { (Get-CimInstance Win32_BIOS).SerialNumber }\r\n"
        "        DISK0       = { (Get-CimInstance Win32_DiskDrive -Filter 'Index=0').SerialNumber }\r\n"
        "        MACHINEGUID = { (Get-ItemProperty 'HKLM:\\SOFTWARE\\Microsoft\\Cryptography').MachineGuid }\r\n"
        "    }\r\n"
        "    foreach ($k in $candidates.Keys) {\r\n"
        "        try { $v = ([string](& $candidates[$k])).Trim() } catch { $v = '' }\r\n"
        "        $n = $v -replace '[\\s-]', ''\r\n"
        "        if ($v -match $bad -or $n -match '^(0+|F+)$') { continue }\r\n"
        "        $bytes = [Text.Encoding]::UTF8.GetBytes(\"${k}:$v\")\r\n"
        "        $hash = [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($bytes)).Replace('-', '')\r\n"
        "        return [pscustomobject]@{ Source = $k; Value = $v; Hash = $hash }\r\n"
        "    }\r\n"
        "    throw '取不到可用的机器码'\r\n"
        "}\r\n"
        "Get-MachineKey\r\n"
    ),
    "for-f": (
        "@echo off\r\n"
        "rem bat 里用 for /f 接 PowerShell 输出，替换常见 wmic 写法。\r\n"
        "rem 规则：usebackq + 反引号；PowerShell 代码整体放在一对双引号里，里面只用单引号；\r\n"
        "rem       bat 里的 %% 照旧写两个；不要再 skip=1（PowerShell 只输出值，没有表头）。\r\n"
        "setlocal\r\n"
        "rem 旧：for /f \"skip=1 delims=\" %%a in ('wmic bios get serialnumber') do ...\r\n"
        "for /f \"usebackq delims=\" %%a in (`powershell -NoProfile -Command \"(Get-CimInstance Win32_BIOS).SerialNumber\"`) do set \"BIOS_SN=%%a\"\r\n"
        "rem 旧：wmic os get localdatetime（拿时间戳）\r\n"
        "for /f \"usebackq delims=\" %%a in (`powershell -NoProfile -Command \"Get-Date -Format yyyyMMddHHmmss\"`) do set \"NOW=%%a\"\r\n"
        "rem 旧：wmic logicaldisk where \"DeviceID='C:'\" get FreeSpace\r\n"
        "for /f \"usebackq delims=\" %%a in (`powershell -NoProfile -Command \"(Get-CimInstance Win32_LogicalDisk -Filter 'DeviceID=''C:''').FreeSpace\"`) do set \"FREE_C=%%a\"\r\n"
        "rem 旧：wmic os get caption\r\n"
        "for /f \"usebackq delims=\" %%a in (`powershell -NoProfile -Command \"(Get-CimInstance Win32_OperatingSystem).Caption\"`) do set \"OS_NAME=%%a\"\r\n"
        "rem 旧：wmic process where name=\"notepad.exe\" get processid（多个值取第一个）\r\n"
        "set \"PID1=\"\r\n"
        "for /f \"usebackq delims=\" %%a in (`powershell -NoProfile -Command \"(Get-CimInstance Win32_Process -Filter 'Name=''notepad.exe''').ProcessId\"`) do if not defined PID1 set \"PID1=%%a\"\r\n"
        "rem 旧：wmic process where name=\"notepad.exe\" delete\r\n"
        "powershell -NoProfile -Command \"Get-CimInstance Win32_Process -Filter 'Name=''notepad.exe''' | Invoke-CimMethod -MethodName Terminate | Out-Null\"\r\n"
        "echo BIOS_SN=%BIOS_SN%\r\n"
        "echo NOW=%NOW%\r\n"
        "echo FREE_C=%FREE_C%\r\n"
        "echo OS_NAME=%OS_NAME%\r\n"
        "echo PID1=%PID1%\r\n"
        "endlocal\r\n"
    ),
}


# ===========================================================================
# 10. rules / doctor
# ===========================================================================

def render_rules_md() -> str:
    L = ["# wmic → PowerShell 对照", "", "## 常用写法（属性名在 Windows 11 上用 Get-CimClass 核过）", "",
         "| 旧 wmic | PowerShell | 说明 |", "|---|---|---|"]
    for a, b, c in WMIC_RECIPES:
        L.append("| `%s` | `%s` | %s |" % (_md(a), _md(b), _md(c)))
    L += ["", "## 全部 wmic 别名 → WMI 类（来自 Windows 自带的 MSFT_CliAlias 定义）", "",
          "通用改法：`wmic 别名 get 属性` → `Get-CimInstance 类 | Select-Object 属性`；"
          "`where 条件` → `-Filter \"条件\"`（WQL 语法不变，双引号改单引号）；`/node:主机` → `-ComputerName 主机`。", "",
          "| wmic 别名 | WMI 类 |", "|---|---|"]
    for k in sorted(WMIC_ALIASES):
        L.append("| %s | %s |" % (k, WMIC_ALIASES[k]))
    L += ["", "## slmgr.vbs → OSLicense 模块", "", "| slmgr | PowerShell | 依据 |", "|---|---|---|"]
    for k, (cmd, src) in SLMGR_MAP.items():
        L.append("| /%s | `%s` | %s |" % (k, _md(cmd), "微软 2026-09-10 原文" if src == "ms" else "OSLicense 1.0.0 自带帮助"))
    L += ["", "## 依据", ""] + ["- %s：%s %s" % (v["date"], v["title"], v["url"]) for v in SOURCES.values()]
    return "\n".join(L) + "\n"


def _ps(cmd: str, timeout=30) -> str:
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-Command", cmd], capture_output=True, timeout=timeout)
        return decode_text(r.stdout).strip()
    except (OSError, subprocess.TimeoutExpired):
        return ""


def doctor() -> list:
    """本机自查（只读）：wmic.exe、vbscript.dll、OSLicense 模块、系统版本。"""
    if os.name != "nt":
        return [("系统", "不是 Windows，跳过本机自查")]
    sysroot = os.environ.get("SystemRoot", r"C:\Windows")
    res = []
    try:
        import winreg
        k = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion")
        get = lambda n: str(winreg.QueryValueEx(k, n)[0]) if n else ""
        try:
            disp = get("DisplayVersion")
        except OSError:
            disp = ""
        name, build = get("ProductName"), get("CurrentBuild")
        if build.isdigit() and int(build) >= 22000:  # Windows 11 注册表里 ProductName 仍写 Windows 10
            name = name.replace("Windows 10", "Windows 11")
        res.append(("系统版本", "%s %s build %s" % (name, disp, build)))
    except (ImportError, OSError):
        pass
    wmic = os.path.join(sysroot, "System32", "wbem", "WMIC.exe")
    res.append(("wmic.exe", "还在（%s），但已弃用" % wmic if os.path.exists(wmic) else "没有了：调 wmic 的脚本会报“不是内部或外部命令”"))
    vbs = os.path.join(sysroot, "System32", "vbscript.dll")
    res.append(("VBScript 引擎", "vbscript.dll 在（VBScript 可选功能已装）" if os.path.exists(vbs) else "vbscript.dll 不在：.vbs、VBScript.RegExp 已不可用"))
    osl = _ps("(Get-Module -ListAvailable OSLicense | Select-Object -First 1).Version.ToString()")
    res.append(("OSLicense 模块", ("有，版本 " + osl) if osl else "没找到：slmgr.vbs 暂时没有本机替代，等系统更新"))
    info = _server_info()
    if str(info.get("build")) in SERVER_BUILDS:
        info = _server_info_ps(info)
    res.extend(server_eol(info))
    return res


# 10b. Windows Server 停支持自查（纯函数，doctor 调用；方便单测）
# ---------------------------------------------------------------------------

SERVER_BUILDS = {  # CurrentBuild -> (名称, 扩展支持结束日, 说明)
    "9200": ("Windows Server 2012", "2023-10-10", "ESU 第 3 年已于 2026-10-13 结束，不再有任何补丁"),
    "9600": ("Windows Server 2012 R2", "2023-10-10", "ESU 第 3 年已于 2026-10-13 结束，不再有任何补丁"),
    "14393": ("Windows Server 2016", "2027-01-12", ""),
}

SQL_MAJOR = {"10": "SQL Server 2008/2008 R2", "11": "SQL Server 2012", "12": "SQL Server 2014",
             "13": "SQL Server 2016", "14": "SQL Server 2017", "15": "SQL Server 2019",
             "16": "SQL Server 2022", "17": "SQL Server 2025"}

VM_HINTS = ("virtual", "vmware", "kvm", "qemu", "hvm domu", "openstack", "bochs", "xen", "alibaba cloud ecs",
            "cvm", "huawei cloud")


def esu_min_cores(is_vm, cores_per_proc, vcpus=0):
    """ESU 最少计费核数（微软 FAQ）：虚机 vCore 每台最少 8；物理机 pCore 每颗 CPU 最少 8、每台最少 16。"""
    if is_vm:
        return max(8, int(vcpus or 0))
    per = sum(max(8, int(c or 0)) for c in (cores_per_proc or [0]))
    return max(16, per)


def server_eol(info: dict, today=None) -> list:
    """info 键：build, product, edition_id, install_type, channel, model, manufacturer,
    cores_per_proc(list), vcpus, lbfo_teams(int), sql(list of (实例, 版本号))。返回 [(项, 说明)]。"""
    import datetime as _dt
    today = today or _dt.date.today()
    build = str(info.get("build") or "")
    res = []
    sql = info.get("sql") or []
    for inst, ver in sql:
        major = (ver or "").split(".")[0]
        name = SQL_MAJOR.get(major, "SQL Server（版本 %s）" % ver)
        if major in ("10", "11", "12"):
            res.append(("SQL Server", "%s %s：%s，扩展支持早已结束" % (inst, ver, name)))
        elif major == "13":
            res.append(("SQL Server", "%s %s：SQL Server 2016，扩展支持 2026-07-14 已结束（%s）" % (inst, ver, SOURCES["sql2016"]["url"])))
        else:
            res.append(("SQL Server", "%s %s：%s" % (inst, ver, name)))
    if build not in SERVER_BUILDS:
        return res
    name, end, note = SERVER_BUILDS[build]
    end_d = _dt.date(*map(int, end.split("-")))
    days = (end_d - today).days
    if build != "14393":
        res.insert(0, ("Server 停支持", "%s：%s。建议直接迁到 2022/2025 或换系统" % (name, note)))
        return res
    edition = (info.get("edition_id") or "").lower()
    product = info.get("product") or name
    if days > 0:
        head = "%s：扩展支持 2027-01-12 结束（美国太平洋时间当天，约北京时间 1-13 下午），还剩 %d 天；之后没有安全补丁" % (product, days)
    else:
        head = "%s：扩展支持已于 2027-01-12 结束，没买 ESU 就不再有安全补丁" % product
    res.insert(0, ("Server 停支持", head))
    items = []
    if "solution" in edition or "essentials" in product.lower():
        items.append(("ESU 资格", "Essentials 版不在 ESU 范围（只有 Standard/Datacenter），只能升级或迁移"))
    channel = (info.get("channel") or "").upper()
    if channel.startswith("OEM"):
        items.append(("许可通道", "%s：OEM 预装许可。买 ESU 要有效 SA/订阅/SPLA，OEM 一般没有 SA；微软 FAQ 对 OEM 的建议是迁到受支持版本" % info.get("channel")))
    elif channel.startswith("VOLUME"):
        items.append(("许可通道", "%s：批量许可。有有效 SA 才能买 ESU；本地 ESU 每年按 100%% 完整许可价计" % info.get("channel")))
    elif channel.startswith("RETAIL"):
        items.append(("许可通道", "Retail：零售许可，没有 SA，买不了 ESU"))
    elif channel:
        items.append(("许可通道", channel))
    model = ("%s %s" % (info.get("manufacturer") or "", info.get("model") or "")).lower()
    is_vm = any(h in model for h in VM_HINTS)
    mc = esu_min_cores(is_vm, info.get("cores_per_proc") or [], info.get("vcpus") or 0)
    items.append(("ESU 计费核数", "%s，按微软最低计费规则至少 %d 核（%s）" % (
        "看起来是虚拟机（%s）" % model.strip() if is_vm else "看起来是物理机",
        mc, "vCore 每台 VM 最少 8" if is_vm else "pCore 每颗 CPU 最少 8、每台最少 16")))
    items.append(("国内注意", "Arc 版 ESU 在世纪互联 Azure（中国区）不可用；走 Arc 要国际版 Azure 订阅、代理 ≥1.62、30 天内至少联网一次。不走 Arc 只能经批量许可/CSP 买 ESU 许可（MAK 密钥），同样要 SA"))
    up = "可用安装介质直接就地升级到 2019/2022/2025（每次升级都要买新版本许可"
    if (info.get("install_type") or "").lower() == "server core":
        up += "；Server Core 升级后仍是 Server Core"
    up += "）"
    if int(info.get("lbfo_teams") or 0) > 0:
        up += "；本机有 %d 个 NIC Teaming，就地升级前要先停用" % int(info["lbfo_teams"])
    items.append(("升级路径", up))
    res[1:1] = items
    res.append(("依据", "；".join(SOURCES[k]["url"] for k in ("ws2016_esu", "arc_esu", "upgrade_paths"))))
    return res


def _server_info() -> dict:
    info = {}
    try:
        import winreg
        k = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion")
        for key, name in (("build", "CurrentBuild"), ("product", "ProductName"), ("edition_id", "EditionID"),
                          ("install_type", "InstallationType")):
            try:
                info[key] = str(winreg.QueryValueEx(k, name)[0])
            except OSError:
                pass
    except (ImportError, OSError):
        return info
    try:
        import winreg
        sql = []
        k = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL")
        i = 0
        while True:
            try:
                inst, iid, _ = winreg.EnumValue(k, i)
            except OSError:
                break
            i += 1
            try:
                s2 = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Microsoft SQL Server\%s\Setup" % iid)
                sql.append((inst, str(winreg.QueryValueEx(s2, "Version")[0])))
            except OSError:
                sql.append((inst, ""))
        info["sql"] = sql
    except (ImportError, OSError):
        pass
    return info


def _server_info_ps(info: dict) -> dict:
    """只在 Windows Server 上多问几样（PowerShell CIM，只读，可能要十几秒）。"""
    out = _ps("$p=@(Get-CimInstance Win32_Processor); $c=Get-CimInstance Win32_ComputerSystem; "
              "$l=Get-CimInstance SoftwareLicensingProduct -Filter \"PartialProductKey IS NOT NULL AND "
              "ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f'\" | Select-Object -First 1; "
              "$t=0; try { $t=@(Get-NetLbfoTeam -ErrorAction Stop).Count } catch {}; "
              "[pscustomobject]@{cores=@($p | ForEach-Object { $_.NumberOfCores }); vcpus=$c.NumberOfLogicalProcessors; "
              "model=$c.Model; manufacturer=$c.Manufacturer; channel=$l.ProductKeyChannel; lbfo=$t} | ConvertTo-Json -Compress",
              timeout=90)
    try:
        d = json.loads(out) if out else {}
    except ValueError:
        d = {}
    cores = d.get("cores") or []
    if not isinstance(cores, list):
        cores = [cores]
    info.update(cores_per_proc=cores, vcpus=d.get("vcpus") or 0, model=d.get("model") or "",
                manufacturer=d.get("manufacturer") or "", channel=d.get("channel") or "", lbfo_teams=d.get("lbfo") or 0)
    return info


# ===========================================================================
# 11. 命令行
# ===========================================================================

def _write(text: str, out: str, fmt: str):
    if not out or out == "-":
        sys.stdout.write(text)
        return
    enc = "utf-8-sig" if fmt == "csv" else "utf-8"
    newline = "" if fmt == "csv" else None
    with open(out, "w", encoding=enc, newline=newline) as f:
        f.write(text)
    print("已写出 %s" % out)


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except (ValueError, OSError):
            pass
    ap = argparse.ArgumentParser(prog="win_legacy_scan.py",
                                 description="扫 Windows 老脚本里的 wmic / VBScript / PowerShell 2.0 依赖，给替换写法")
    ap.add_argument("--version", action="version", version=__version__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("scan", help="扫描文件或目录")
    p.add_argument("paths", nargs="+")
    p.add_argument("-o", "--out", default="-", help="输出文件；扩展名 .html/.csv/.md/.json 决定格式，默认打印 Markdown")
    p.add_argument("--format", choices=["auto", "html", "csv", "md", "json"], default="auto")
    p.add_argument("--all-text", action="store_true", help="连 .txt/.md/.log 也扫")
    p.add_argument("--max-mb", type=float, default=5.0, help="单文件大小上限（MB），默认 5")
    p.add_argument("--fail-on", choices=["broken", "scheduled", "info"], help="有这个等级及以上的问题时退出码为 1（给 CI 用）")
    r = sub.add_parser("rules", help="打印 wmic 别名对照表、常用写法、slmgr 对照")
    r.add_argument("-o", "--out", default="-")
    t = sub.add_parser("template", help="打印现成模板")
    t.add_argument("name", choices=sorted(TEMPLATES))
    t.add_argument("-o", "--out", default="-")
    sub.add_parser("doctor", help="本机自查：wmic、VBScript、OSLicense 还在不在；Windows Server 2012/2016 停支持、ESU 资格和计费核数、SQL Server 版本（只读）")
    a = ap.parse_args(argv)

    if a.cmd == "scan":
        fmt = a.format
        if fmt == "auto":
            fmt = {".html": "html", ".htm": "html", ".csv": "csv", ".json": "json"}.get(
                os.path.splitext(a.out)[1].lower(), "md")
        rep = scan(a.paths, all_text=a.all_text, max_mb=a.max_mb)
        text = {"html": render_html, "csv": render_csv, "md": render_markdown, "json": render_json}[fmt](rep)
        _write(text, a.out, fmt)
        s = summarize(rep)
        sys.stderr.write("共 %d 条：已经坏了 %d、定了要坏 %d、提示 %d\n" % (
            s["total"], s["by_level"]["broken"], s["by_level"]["scheduled"], s["by_level"]["info"]))
        if a.fail_on:
            lim = LEVELS[a.fail_on][1]
            if any(LEVELS[f.level][1] <= lim for f in rep["findings"]):
                return 1
        return 0
    if a.cmd == "rules":
        _write(render_rules_md(), a.out, "md")
        return 0
    if a.cmd == "template":
        text = TEMPLATES[a.name]
        if a.out and a.out != "-":
            enc = "utf-8"
            if a.name.endswith("bat") or a.name == "for-f":
                enc = "gbk"  # cmd 默认按本地代码页读 bat，中文注释用 GBK 存
            with open(a.out, "w", encoding=enc, newline="") as f:
                f.write(text if not a.out.lower().endswith(".ps1") else "\ufeff" + text)
            print("已写出 %s" % a.out)
        else:
            sys.stdout.write(text.replace("\r\n", "\n"))
        return 0
    if a.cmd == "doctor":
        for k, v in doctor():
            print("%-14s %s" % (k, v))
        return 0
    return 2


if __name__ == "__main__":
    sys.exit(main())
