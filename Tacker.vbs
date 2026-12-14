Set WshShell = CreateObject("WScript.Shell")
WshShell.CurrentDirectory = "C:\Users\vital\Desktop\my-pet-projects\Tracker"
WshShell.Run "pythonw bot_tracker.py", 0, False
