' 老的辅助脚本（合成样例）
Set re = New RegExp
re.Pattern = "^\d+$"
WScript.Echo re.Test("123")
