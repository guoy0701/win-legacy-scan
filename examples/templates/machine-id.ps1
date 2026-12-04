# 取机器码（不依赖 wmic）：UUID -> 主板序列号 -> BIOS 序列号 -> 0 号硬盘序列号 -> MachineGuid
# 占位值（空、全 0/全 F、To be filled by O.E.M.、Default string 等）自动降级。
function Get-MachineKey {
    $bad = '^(|0+|F+|None|Unknown|N/A|Default string|To be filled by O\.E\.M\.|System Serial Number|' +
           'Base Board Serial Number|Chassis Serial Number|Not Applicable|Not Specified|Not Available|0123456789|' +
           '123456789|03000200-0400-0500-0006-000700080009)$'
    $candidates = [ordered]@{
        UUID        = { (Get-CimInstance Win32_ComputerSystemProduct).UUID }
        BASEBOARD   = { (Get-CimInstance Win32_BaseBoard).SerialNumber }
        BIOS        = { (Get-CimInstance Win32_BIOS).SerialNumber }
        DISK0       = { (Get-CimInstance Win32_DiskDrive -Filter 'Index=0').SerialNumber }
        MACHINEGUID = { (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Cryptography').MachineGuid }
    }
    foreach ($k in $candidates.Keys) {
        try { $v = ([string](& $candidates[$k])).Trim() } catch { $v = '' }
        $n = $v -replace '[\s-]', ''
        if ($v -match $bad -or $n -match '^(0+|F+)$') { continue }
        $bytes = [Text.Encoding]::UTF8.GetBytes("${k}:$v")
        $hash = [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($bytes)).Replace('-', '')
        return [pscustomobject]@{ Source = $k; Value = $v; Hash = $hash }
    }
    throw '取不到可用的机器码'
}
Get-MachineKey
