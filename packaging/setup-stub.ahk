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
    FileInstall "AutoHotkey.zip", "AutoHotkey.zip", 1
    loop 60
        try {
            f := FileOpen("AutoHotkey.zip", "r-wd")
            break ; Keep open to prevent lock/race condition.
        } catch OSError as e {
            if e.number != 32 ; ERROR_SHARING_VIOLATION 
                throw
            Sleep 500 ; Wait for file lock (by AV?) to release.
        }
    try
        DirCopy "AutoHotkey.zip", dir, true
    catch as err
        inst.FatalError("Unable to extract setup files.`n`n" err.Message)
    finally
        f.Close
    return dir
    cleanup(*) {
        SetWorkingDir A_ScriptDir
        DirDelete dir, true
        try DirDelete inst.InstallDir "\.staging"
    }
}
