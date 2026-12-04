@echo off
rem bat 里用 for /f 接 PowerShell 输出，替换常见 wmic 写法。
rem 规则：usebackq + 反引号；PowerShell 代码整体放在一对双引号里，里面只用单引号；
rem       bat 里的 %% 照旧写两个；不要再 skip=1（PowerShell 只输出值，没有表头）。
setlocal
rem 旧：for /f "skip=1 delims=" %%a in ('wmic bios get serialnumber') do ...
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "(Get-CimInstance Win32_BIOS).SerialNumber"`) do set "BIOS_SN=%%a"
rem 旧：wmic os get localdatetime（拿时间戳）
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "Get-Date -Format yyyyMMddHHmmss"`) do set "NOW=%%a"
rem 旧：wmic logicaldisk where "DeviceID='C:'" get FreeSpace
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "(Get-CimInstance Win32_LogicalDisk -Filter 'DeviceID=''C:''').FreeSpace"`) do set "FREE_C=%%a"
rem 旧：wmic os get caption
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "(Get-CimInstance Win32_OperatingSystem).Caption"`) do set "OS_NAME=%%a"
rem 旧：wmic process where name="notepad.exe" get processid（多个值取第一个）
set "PID1="
for /f "usebackq delims=" %%a in (`powershell -NoProfile -Command "(Get-CimInstance Win32_Process -Filter 'Name=''notepad.exe''').ProcessId"`) do if not defined PID1 set "PID1=%%a"
rem 旧：wmic process where name="notepad.exe" delete
powershell -NoProfile -Command "Get-CimInstance Win32_Process -Filter 'Name=''notepad.exe''' | Invoke-CimMethod -MethodName Terminate | Out-Null"
echo BIOS_SN=%BIOS_SN%
echo NOW=%NOW%
echo FREE_C=%FREE_C%
echo OS_NAME=%OS_NAME%
echo PID1=%PID1%
endlocal
