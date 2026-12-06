#NoTrayIcon
#SingleInstance Off

#include UX\install.ahk

if A_Args.Length {
    Install_Main
    ExitApp
}

#include UX\ui-setup.ahk

UnpackFiles(inst) {
    DirCreate dir := inst.InstallDir "\.staging\" A_Now
    SetWorkingDir dir
    OnExit cleanup
    FileInstall "AutoHotkey.cab", "AutoHotkey.cab", 1
    RunWait '"' A_WinDir '\system32\expand.exe" AutoHotkey.cab . -f:*',, 'Hide'
    return dir
    cleanup(*) {
        SetWorkingDir A_ScriptDir
        DirDelete dir, true
        try DirDelete inst.InstallDir "\.staging"
    }
}
