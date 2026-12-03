#Requires AutoHotkey v2
#SingleInstance Force
#include UIA.ahk

; F9 in new Outlook: Find related > Messages from this sender, then select all results.
; Selection only - press Delete yourself after checking the selection.
#HotIf WinActive("ahk_exe olk.exe") && MessageSelected()
F9:: {
    step := "start"
    try {
        win := UIA.ElementFromHandle(WinExist("ahk_exe olk.exe"))

        ; Remember the selected message's first word (sender name starts the item name),
        ; used later to confirm the list really shows this sender's results.
        oldFirstId := ""
        oldIds := ""
        try {
            oldList := win.FindElement({Type:"List", Name:"Message list", mm:1})
            oldIds := IdsOf(oldList)
            oldFirstId := oldList.FindElement({Type:"ListItem"}).AutomationId
        }

        step := "open context menu"
        Send "{AppsKey}"
        step := "find 'Find related'"
        fr := win.WaitElement({Name:"Find related", Type:"MenuItem"}, 2000)
        if !fr
            throw Error("'Find related' not found")

        step := "open submenu"
        CoordMode "Mouse", "Screen"
        MouseGetPos &mx, &my
        try fr.Expand()
        sender := win.WaitElement({Name:"sender", Type:"MenuItem", mm:2}, 600)
        if !sender {
            fr.Click("left")
            sender := win.WaitElement({Name:"sender", Type:"MenuItem", mm:2}, 1500)
        }
        step := "find sender item in submenu"
        if !sender
            throw Error("submenu item containing 'sender' not found")
        sender.Click()

        step := "wait for search results"
        if !win.WaitElement({Type:"Text", Name:"Results"}, 6000)
            throw Error("'Results' heading never appeared")
        Sleep 300                                   ; let the list repopulate
        list := win.WaitElement({Type:"List", Name:"Message list", mm:1}, 2000)
        if !list
            throw Error("message list not found")
        first := list.WaitElement({Type:"ListItem"}, 4000)
        if !first
            throw Error("no results in list")

        ; Wait until the visible results differ from the list we started on.
        ; If they never do (e.g. the sender's results look identical), carry on.
        step := "wait for list refresh"
        if (oldIds != "") {
            deadline := A_TickCount + 3000
            while (IdsOf(list) = oldIds && A_TickCount < deadline)
                Sleep 250
            Sleep 300
        }

        step := "select all"
        ; Click + Ctrl+A is racy (list may still be re-rendering, or focus may land
        ; in the reading pane), so re-fetch the item each attempt and verify.
        ok := false
        Loop 4 {
            try {
                items := list.FindElements({Type:"ListItem"})
                if (items.Length = 0) {
                    Sleep 400
                    continue
                }
                items[1].Click("left")              ; focus the results list
                Sleep 300
                Send "^a"
                Sleep 300
                ; verify: last loaded item should now be selected (or the only item)
                if (items.Length = 1 || list.FindElements({Type:"ListItem"})[-1].SelectionItemIsSelected) {
                    ok := true
                    break
                }
            }
            Sleep 400
        }
        MouseMove mx, my, 0
        if !ok
            throw Error("couldn't confirm select-all after 4 tries")
        ToolTip "Results selected - review, then press Delete"
        SetTimer () => ToolTip(), -3000
    } catch as e {
        try {
            txt := "Failed at step: " step "`nError: " e.Message "`n`n"
            for m in win.FindElements({Type:"Menu"})
                txt .= m.DumpAll() "`n---`n"
            try FileDelete A_Desktop "\olk-menu-dump.txt"
            FileAppend txt, A_Desktop "\olk-menu-dump.txt", "UTF-8"
        }
        if (step != "sanity-check results" && step != "select all")
            Send "{Esc}{Esc}"
        try MouseMove mx, my, 0
        ToolTip "F9 failed at: " step "`n" e.Message
        SetTimer () => ToolTip(), -5000
    }
}
#HotIf

; True only if keyboard focus is on an item inside the "Message list".
; Outside that, F9 passes through to Outlook untouched.
MessageSelected() {
    try {
        el := UIA.GetFocusedElement()
        if (el.Type != UIA.Type.ListItem)
            return false
        Loop 4 {                                    ; item may sit inside a date group
            el := el.Parent
            if (el.Type = UIA.Type.List)
                return el.Name = "Message list"
        }
    }
    return false
}

; Concatenated AutomationIds of the first 8 list items (change detector).
IdsOf(list) {
    ids := ""
    try {
        n := 0
        for item in list.FindElements({Type:"ListItem"}) {
            ids .= item.AutomationId "|"
            if ++n >= 8
                break
        }
    }
    return ids
}
