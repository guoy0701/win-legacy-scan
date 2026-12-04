@echo off
rem 取机器码（不依赖 wmic）：UUID -> 主板序列号 -> BIOS 序列号 -> 0 号硬盘序列号 -> MachineGuid
rem 值为空、全 0/全 F、"To be filled by O.E.M."、"Default string" 等占位值时自动降级到下一个。
rem MachineGuid 重装系统会变，只作最后兜底。输出：MID_SRC=来源  MID=原值  MID_HASH=SHA256(来源:原值)
rem 注意：本文件不要开 EnableDelayedExpansion（PowerShell 代码里没有 ! 也最好保持关闭）。
setlocal
set "MID_SRC=" & set "MID=" & set "MID_HASH="
for /f "usebackq tokens=1,2,3 delims=|" %%a in (`powershell -NoProfile -Command "$bad='^(|0+|F+|None|Unknown|N/A|Default string|To be filled by O\.E\.M\.|System Serial Number|Base Board Serial Number|Chassis Serial Number|Not Applicable|Not Specified|Not Available|0123456789|123456789|03000200-0400-0500-0006-000700080009)$';$c=@(@('UUID',{(Get-CimInstance Win32_ComputerSystemProduct).UUID}),@('BASEBOARD',{(Get-CimInstance Win32_BaseBoard).SerialNumber}),@('BIOS',{(Get-CimInstance Win32_BIOS).SerialNumber}),@('DISK0',{(Get-CimInstance Win32_DiskDrive -Filter 'Index=0').SerialNumber}),@('MACHINEGUID',{(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Cryptography').MachineGuid}));foreach($i in $c){try{$v=([string](& $i[1])).Trim()}catch{$v=''};$n=$v -replace '[\s-]','';if(($v -notmatch $bad) -and ($n -notmatch '^(0+|F+)$')){$h=[BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($i[0]+':'+$v))).Replace('-','');Write-Output ($i[0]+'|'+$v+'|'+$h);break}}"`) do (
  set "MID_SRC=%%a"
  set "MID=%%b"
  set "MID_HASH=%%c"
)
if not defined MID (
  echo 取不到可用的机器码
  exit /b 1
)
echo MID_SRC=%MID_SRC%
echo MID=%MID%
echo MID_HASH=%MID_HASH%
endlocal & set "MID_SRC=%MID_SRC%" & set "MID=%MID%" & set "MID_HASH=%MID_HASH%"
exit /b 0
