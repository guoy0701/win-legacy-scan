@echo off
rem 某软件的授权脚本：用主板序列号 + UUID 生成机器码（合成样例）
for /f "skip=1 delims=" %%a in ('wmic baseboard get serialnumber') do if not defined SN set "SN=%%a"
for /f "tokens=2 delims==" %%a in ('wmic csproduct get uuid /value') do set "UUID=%%a"
for /f "skip=1 delims=." %%t in ('wmic os get localdatetime') do if not defined NOW set "NOW=%%t"
rem 网上流传的“装回 WMIC”办法，Windows 11 上已经无效
DISM /Online /Add-Capability /CapabilityName:WMIC~~~~
wmic process where name="oldapp.exe" delete
cscript //nologo "%~dp0helper.vbs"
echo %SN%-%UUID%-%NOW%
