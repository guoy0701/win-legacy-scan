@echo off
rem 装机脚本（合成样例）
cscript //nologo %windir%\system32\slmgr.vbs /skms kms.example.local:1688
cscript //nologo %windir%\system32\slmgr.vbs /ato
slmgr /dlv
winrm quickconfig -q
cscript %windir%\System32\Printing_Admin_Scripts\zh-CN\prnport.vbs -a -r IP_10.0.0.20 -h 10.0.0.20
powershell -Version 2 -ExecutionPolicy Bypass -File "%~dp0inventory.ps1"
wmic /node:srv-file01 logicaldisk where "DeviceID='D:'" get freespace,size
