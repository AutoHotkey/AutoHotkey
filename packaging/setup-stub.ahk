#NoTrayIcon
#SingleInstance Off

#include UX\install.ahk

if A_Args.Length {
    Install_Main
    ExitApp
}

#include UX\ui-setup.ahk

UnpackFiles(installDir) {
    DirCreate dir := installDir "\.staging\" A_ScriptName
    SetWorkingDir dir
    OnExit cleanup
    FileInstall "AutoHotkey.zip", "AutoHotkey.zip", 1
    DirCopy "AutoHotkey.zip", dir, true
    return dir
    cleanup(*) {
        SetWorkingDir A_ScriptDir
        DirDelete dir, true
        try DirDelete installDir "\.staging"
    }
}
