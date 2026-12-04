Attribute VB_Name = "导出报表"
Function 取机器码() As String
    Shell "cmd /c wmic csproduct get uuid > %TEMP%\uuid.txt", vbHide
End Function
Function 只留数字(s As String) As String
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\D": re.Global = True
    只留数字 = re.Replace(s, "")
End Function
