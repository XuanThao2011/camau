' Chay file nay 1 lan de cai dat. Sau do nut "Update" tren trang web se chay CAPNHAT.bat
Option Explicit
Const BAT = "C:\web-camau\CAPNHAT.bat"
Dim sh, fso
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

If WScript.Arguments.Count = 0 Then
    Call CaiDat
Else
    Call ChayUpdate
End If

Sub CaiDat()
    Dim thuMuc, dich
    thuMuc = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\XTUpdate"
    If Not fso.FolderExists(thuMuc) Then fso.CreateFolder thuMuc
    dich = thuMuc & "\UpdateWeb.vbs"
    fso.CopyFile WScript.ScriptFullName, dich, True
    sh.RegWrite "HKCU\Software\Classes\xtupdate\", "URL:XT Update Web"
    sh.RegWrite "HKCU\Software\Classes\xtupdate\URL Protocol", ""
    sh.RegWrite "HKCU\Software\Classes\xtupdate\shell\open\command\", "wscript.exe """ & dich & """ ""%1"""
    MsgBox "Da cai dat xong.", 64, "XT Update"
End Sub

Sub ChayUpdate()
    If MsgBox("Chay CAPNHAT de cap nhat web?", 4 + 32 + 262144, "XT Update") <> 6 Then Exit Sub
    If Not fso.FileExists(BAT) Then
        MsgBox "Khong tim thay " & BAT, 48, "XT Update"
        Exit Sub
    End If
    sh.Run "cmd /c """ & BAT & """", 1, False
End Sub
