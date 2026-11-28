#Requires AutoHotkey v2.0

if EnvGet("CI") ; Don't let an error dialog hang an automated build.
    OnError (e, *) => ExitApp(e.Line)

if !FileExist(SevenZip := A_ProgramFiles '\7-zip\7z.exe')
&& !FileExist(SevenZip := EnvGet('ProgramW6432') '\7-zip\7z.exe')
    throw Error("7z.exe not found")

; Files to include in the installer
FileCopy "..\license.txt", "content", 1
FileCopy "..\bin\AutoHotkey32.exe", "content", 1
FileCopy "..\bin\AutoHotkey64.exe", "content", 1
FileCopy "..\help\AutoHotkey.chm", "content", 1

; Base file of the installer itself
; (AutoHotkey32.exe with custom version info)
FileCopy "..\bin\AutoHotkey_setup.exe", ".", 1

SetWorkingDir "content"

try FileDelete "AutoHotkey.zip"

RunWait '"' SevenZip '" a AutoHotkey.zip @..\files.txt'

resources := ParseIncludes({resource: 1, path: "..\setup-stub.ahk"}, A_WorkingDir, 'bounce-v1')
resources['AUTOHOTKEY.ZIP'] := {resource: 'AUTOHOTKEY.ZIP', data: FileRead("AutoHotkey.zip", "RAW")}

AddResources("..\AutoHotkey_setup.exe", resources)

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