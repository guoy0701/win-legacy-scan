# 资产盘点（合成样例）
$bios = Get-WmiObject Win32_BIOS
$cpu  = wmic cpu get name,numberofcores
$sw   = wmic product get name,version
Get-CimInstance Win32_OperatingSystem | Select-Object Caption, Version
