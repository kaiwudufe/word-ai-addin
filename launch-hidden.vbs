' Launches the Word AI add-in server with no visible console window.
' Used by the "Word AI Add-in Server" scheduled task.
' Run() with window style 0 hides the window; waiting (True) keeps this
' wrapper alive so Task Scheduler still tracks node and can restart it.

Dim sh, code
Set sh = CreateObject("WScript.Shell")
sh.CurrentDirectory = "D:\OneDrive\Documents\Default Project\word-ai-addin"
code = sh.Run("""C:\Program Files\nodejs\node.exe"" server.js", 0, True)
WScript.Quit(code)
