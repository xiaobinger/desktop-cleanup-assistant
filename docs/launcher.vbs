' 桌面清理助手 - 无黑窗启动器 / Desktop Cleanup Assistant - console-free launcher
' ---------------------------------------------------------------------------
' 由 install.ps1 自动生成到桌面（GBK 编码 + CRLF）。
' 自动生成到桌面（GBK 编码 + CRLF）时，请勿手动编辑本文件的编码。
'
' 作用：以「图形子系统」方式拉起 PowerShell，因此全程不会出现黑色控制台窗口。
' 用法：把这个文件与「桌面清理助手.ps1」放在同一个目录，双击即可。

Option Explicit

Dim fso, shell, folder, script, cmd

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

folder = fso.GetParentFolderName(WScript.ScriptFullName)
script = fso.BuildPath(folder, "桌面清理助手.ps1")

If Not fso.FileExists(script) Then
    MsgBox "找不到清理脚本：" & vbCrLf & script, vbExclamation, "桌面清理助手"
    WScript.Quit 1
End If

' 0 = 隐藏窗口运行（不显示控制台）；False = 不等待，脚本独立运行
cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File """ & script & """"
shell.Run cmd, 0, False
