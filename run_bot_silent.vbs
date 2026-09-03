Set fso = CreateObject("Scripting.FileSystemObject")
Set WshShell = CreateObject("WScript.Shell")

' Cho den khi o K:\ khoi dong & mount xong (toi da 60 giay)
drivePath = "k:\My Drive\5. VICO - Bao cao cai tien\Antigravity report automate"
maxWait = 60
waited = 0

Do While Not fso.FolderExists(drivePath) And waited < maxWait
    WScript.Sleep 2000 ' Cho 2 giay moi lan kiem tra
    waited = waited + 2
Loop

If fso.FolderExists(drivePath) Then
    WshShell.Run chr(34) & "k:\My Drive\5. VICO - Bao cao cai tien\Antigravity report automate\run_bot.bat" & chr(34), 0
End If

Set fso = Nothing
Set WshShell = Nothing
