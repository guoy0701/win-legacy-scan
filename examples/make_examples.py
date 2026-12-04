# -*- coding: utf-8 -*-
"""重新生成 examples/scripts 里的合成样例脚本和 examples 下的样例报告、模板。

用法：python examples/make_examples.py
样例全是合成的，主机名、密钥、路径都是虚构的。
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
TOOL = os.path.join(os.path.dirname(HERE), "win_legacy_scan.py")
D = os.path.join(HERE, "scripts")

FILES = {
    "授权校验.bat": ("gbk", "\r\n", [
        r'@echo off',
        r'rem 某软件的授权脚本：用主板序列号 + UUID 生成机器码（合成样例）',
        r'''for /f "skip=1 delims=" %%a in ('wmic baseboard get serialnumber') do if not defined SN set "SN=%%a"''',
        r'''for /f "tokens=2 delims==" %%a in ('wmic csproduct get uuid /value') do set "UUID=%%a"''',
        r'''for /f "skip=1 delims=." %%t in ('wmic os get localdatetime') do if not defined NOW set "NOW=%%t"''',
        r'rem 网上流传的“装回 WMIC”办法，Windows 11 上已经无效',
        r'DISM /Online /Add-Capability /CapabilityName:WMIC~~~~',
        r'wmic process where name="oldapp.exe" delete',
        r'cscript //nologo "%~dp0helper.vbs"',
        r'echo %SN%-%UUID%-%NOW%',
    ]),
    "部署.cmd": ("gbk", "\r\n", [
        r'@echo off',
        r'rem 装机脚本（合成样例）',
        r'cscript //nologo %windir%\system32\slmgr.vbs /skms kms.example.local:1688',
        r'cscript //nologo %windir%\system32\slmgr.vbs /ato',
        r'slmgr /dlv',
        r'winrm quickconfig -q',
        r'cscript %windir%\System32\Printing_Admin_Scripts\zh-CN\prnport.vbs -a -r IP_10.0.0.20 -h 10.0.0.20',
        r'powershell -Version 2 -ExecutionPolicy Bypass -File "%~dp0inventory.ps1"',
        r'''wmic /node:srv-file01 logicaldisk where "DeviceID='D:'" get freespace,size''',
    ]),
    "inventory.ps1": ("utf-8-sig", "\r\n", [
        r'# 资产盘点（合成样例）',
        r'$bios = Get-WmiObject Win32_BIOS',
        r'$cpu  = wmic cpu get name,numberofcores',
        r'$sw   = wmic product get name,version',
        r'Get-CimInstance Win32_OperatingSystem | Select-Object Caption, Version',
    ]),
    "helper.vbs": ("gbk", "\r\n", [
        r"' 老的辅助脚本（合成样例）",
        r'Set re = New RegExp',
        r're.Pattern = "^\d+$"',
        r'WScript.Echo re.Test("123")',
    ]),
    "monitor.js": ("utf-8", "\n", [
        r'// Node 服务里查进程（合成样例）：不少 npm 包在 Windows 上就是这么调 wmic 的',
        r"const { execSync } = require('child_process');",
        r"""const out = execSync('wmic process where name="node.exe" get processid,commandline').toString();""",
        r'console.log(out);',
    ]),
    "导出报表.bas": ("gbk", "\r\n", [
        r'Attribute VB_Name = "导出报表"',
        r'Function 取机器码() As String',
        r'    Shell "cmd /c wmic csproduct get uuid > %TEMP%\uuid.txt", vbHide',
        r'End Function',
        r'Function 只留数字(s As String) As String',
        r'    Dim re As Object',
        r'    Set re = CreateObject("VBScript.RegExp")',
        r'    re.Pattern = "\D": re.Global = True',
        r'    只留数字 = re.Replace(s, "")',
        r'End Function',
    ]),
}


def main():
    os.makedirs(D, exist_ok=True)
    for name, (enc, nl, lines) in FILES.items():
        with open(os.path.join(D, name), "w", encoding=enc, newline="") as f:
            f.write(nl.join(lines) + nl)
    run = lambda *a: subprocess.run([sys.executable, TOOL] + list(a), check=True)
    for ext in ("html", "csv", "md"):
        run("scan", D, "-o", os.path.join(HERE, "sample-report." + ext))
    run("rules", "-o", os.path.join(HERE, "wmic-对照表.md"))
    os.makedirs(os.path.join(HERE, "templates"), exist_ok=True)
    run("template", "machine-id-bat", "-o", os.path.join(HERE, "templates", "machine-id.bat"))
    run("template", "for-f", "-o", os.path.join(HERE, "templates", "for-f.bat"))
    run("template", "machine-id-ps1", "-o", os.path.join(HERE, "templates", "machine-id.ps1"))


if __name__ == "__main__":
    main()
