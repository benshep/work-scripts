#NoEnv  ; Recommended for performance and compatibility with future AutoHotkey releases.
; 2 = window title contains specified text
SetTitleMatchMode, 2
; 60 second timeout
WinWait, Reminder(s), , 60
Sleep, 5000
; Press "Dismiss All" button in reminder window
ControlClick, Button5, Reminder(s)