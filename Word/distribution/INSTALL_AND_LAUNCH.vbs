Set shell = CreateObject("WScript.Shell")
shell.Run "powershell -NoProfile -ExecutionPolicy Bypass -File """ & Replace(WScript.ScriptFullName, "INSTALL_AND_LAUNCH.vbs", "INSTALL_AND_LAUNCH.ps1") & """", 0, False
