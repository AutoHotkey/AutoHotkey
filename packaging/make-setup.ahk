#Requires AutoHotkey v2.0

Trace(s) {
    s := "[" A_ScriptName "] " s
    try if EnvGet("CI") {
        FileAppend s "`n", "*"
        return
    }
    OutputDebug s "`n"
}

if EnvGet("CI") ; Don't let an error dialog hang an automated build.
    OnError (e, *) => (Trace("Error: " e.Message "`n" e.Callstack "`n"), ExitApp(e.Line))

if !FileExist(SevenZip := A_ProgramFiles '\7-zip\7z.exe')
&& !FileExist(SevenZip := EnvGet('ProgramW6432') '\7-zip\7z.exe')
    throw Error("7z.exe not found")

; Files to include in the installer
Trace "Gather installer content"
FileCopy "..\license.txt", "content", 1
FileCopy "..\bin\AutoHotkey32.exe", "content", 1
FileCopy "..\bin\AutoHotkey64.exe", "content", 1
FileCopy "..\help\AutoHotkey.chm", "content", 1

; Base file of the installer itself
; (AutoHotkey32.exe with custom version info)
Trace "Copy base file for setup"
FileCopy "..\bin\AutoHotkey_setup.exe", ".", 1

SetWorkingDir "content"

; Make AutoHotkey.zip for the release workflow
Trace "Make AutoHotkey.zip"
try FileDelete "AutoHotkey.zip"
RunWait '"' SevenZip '" a AutoHotkey.zip @..\files.txt'

; Make AutoHotkey.cab for the installer itself
; 7z fails with "not implemented", so we use makecab.exe
Trace "Make AutoHotkey.cab"
MakeCab

Trace "Parse #Includes"
resources := ParseIncludes({resource: 1, path: "..\setup-stub.ahk"}, A_WorkingDir, 'bounce-v1')
resources['AUTOHOTKEY.CAB'] := {resource: 'AUTOHOTKEY.CAB', data: FileRead("AutoHotkey.cab", "RAW")}

Trace "Add resources"
AddResources("..\AutoHotkey_setup.exe", resources)

Trace "Complete"

MakeCab() {
    directives := FileOpen(tempfile := 'cab-directives.tmp', 'w')
    directives.WriteLine("
    (
        .Set CabinetName1=AutoHotkey.cab
        .Set DiskDirectory1=.
        .Set CompressionType=LZX
        .Set Cabinet=on
        .Set Compress=on
        .Set CabinetFileCountThreshold=0
        .Set FolderFileCountThreshold=0
        .Set FolderSizeThreshold=0
        .Set MaxCabinetSize=0
        .Set MaxDiskFileCount=0
        .Set MaxDiskSize=0
    )")
    last_dest := ""
    Loop Read "..\files.txt" {
        Loop Files A_LoopReadLine (DirExist(A_LoopReadLine) ? '\*' : '') {
            SplitPath A_LoopFilePath,, &dest
            if last_dest != dest {
                last_dest := dest
                directives.WriteLine(".Set DestinationDir=" dest)
            }
            directives.WriteLine('"' A_LoopFilePath '"')
        }
    }
    directives.Close()
    RunWait 'makecab /f ' tempfile
}

AddResources(ExePath, resources) {
    if !(hupd := DllCall("BeginUpdateResource", "str", ExePath, "int", false))
        throw OSError()
    try {
        for rn, r in resources {
            rn := r.resource
            data := r.data
            if !DllCall("UpdateResource", "ptr", hupd, "ptr", 10 ; RCDATA
                        , "ptr", rn is String ? StrPtr(rn) : rn ; Resource name or ID
                        , "ushort", 1033, "ptr", data, "uint", data.size)
                throw OSError()
        }
        updated := IsSet(data)
    }
    finally {
        updated := DllCall("EndUpdateResource", "ptr", hupd, "int", !IsSet(updated))
    }
    if !updated
        throw OSError()
}

ParseIncludes(first, root_dir, excludes) {
    all := Map(), all.CaseSense := false
    visit(all[first.resource] := first, root_dir)
    visit(this, dir := this.path "\..") {
        source := FileRead(this.path, "`n")
        code := ""
        n := 1
        while RegExMatch(source, 'mi)^#include "?([^"`r`n]++)"?', &m, n) {
            code .= SubStr(source, n, m.Pos - n)
            n := m.Pos + m.Len
            if SubStr(m.1, 1, 3) == '*i '
                continue
            loop files dir '\' m.1, 'F' {
                f := {path: A_LoopFileFullPath}
                f.resource := StrReplace(f.path, root_dir '\', '',, &c)
                if c != 1
                    throw
                if all.Has(f.resource) || f.path ~= excludes
                    continue 2
                all[f.resource] := f
                code .= '#Include *' f.resource
                visit(f)
            }
            else
                throw Error("#Include not found",, dir '\' m.1)
        }
        code := Chr(0xFEFF) code .= SubStr(source, n)
        StrPut(code, data := Buffer(StrPut(code, 'UTF-8') - 1), 'UTF-8')
        this.data := data
    }
    return all
}