' Chay file nay 1 lan de cai dat. Sau do nut "Update web" tren trang web se goi lai no.
Option Explicit
Dim sh, fso
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

If WScript.Arguments.Count = 0 Then CaiDat Else ChayUpdate

Sub CaiDat()
    Dim xl, p, thuMuc, dich
    Set xl = CreateObject("Excel.Application")
    p = xl.GetOpenFilename("Excel (*.xls*),*.xls*", , "Chon file XT - Tong hop BOM")
    xl.Quit
    If VarType(p) = vbBoolean Then Exit Sub
    thuMuc = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\XTUpdate"
    If Not fso.FolderExists(thuMuc) Then fso.CreateFolder thuMuc
    dich = thuMuc & "\UpdateWeb.vbs"
    fso.CopyFile WScript.ScriptFullName, dich, True
    sh.RegWrite "HKCU\Software\XTUpdate\File", p
    sh.RegWrite "HKCU\Software\Classes\xtupdate\", "URL:XT Update Web"
    sh.RegWrite "HKCU\Software\Classes\xtupdate\URL Protocol", ""
    sh.RegWrite "HKCU\Software\Classes\xtupdate\shell\open\command\", "wscript.exe """ & dich & """ ""%1"""
    MsgBox "Da cai dat xong.", 64, "XT Update"
End Sub

Sub ChayUpdate()
    Dim p, xl, wb, w, ws, shp, t, m
    If MsgBox("Mo file Tong hop BOM va chay UPdate web?", 4 + 32 + 262144, "XT Update") <> 6 Then Exit Sub
    p = sh.RegRead("HKCU\Software\XTUpdate\File")
    If Not fso.FileExists(p) Then
        MsgBox "Khong tim thay file BOM. Hay chay lai file cai dat.", 48, "XT Update"
        Exit Sub
    End If
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    On Error GoTo 0
    If Not IsObject(xl) Then Set xl = CreateObject("Excel.Application")
    xl.Visible = True
    For Each w In xl.Workbooks
        If LCase(w.Name) = LCase(fso.GetFileName(p)) Then Set wb = w
    Next
    If Not IsObject(wb) Then Set wb = xl.Workbooks.Open(p)

    For Each ws In wb.Worksheets
        For Each shp In ws.Shapes
            t = LCase(Replace(Replace(Replace(ChuNut(shp), " ", ""), vbCr, ""), vbLf, ""))
            m = TenMacro(shp)
            If InStr(t, "updateweb") > 0 And m <> "" Then
                If InStr(m, "!") = 0 Then m = "'" & Replace(wb.Name, "'", "''") & "'!" & m
                wb.Activate
                ws.Activate
                On Error Resume Next
                xl.Run m
                If Err.Number <> 0 Then MsgBox "Loi khi chay macro: " & Err.Description, 48, "XT Update"
                Exit Sub
            End If
        Next
    Next
    MsgBox "Khong tim thay nut UPdate web trong file BOM.", 48, "XT Update"
End Sub

Function ChuNut(shp)
    On Error Resume Next
    ChuNut = ""
    ChuNut = shp.TextFrame2.TextRange.Text
    If ChuNut = "" Then ChuNut = shp.TextFrame.Characters.Text
End Function

Function TenMacro(shp)
    On Error Resume Next
    TenMacro = ""
    TenMacro = shp.OnAction
End Function
