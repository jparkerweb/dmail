# dmail

<img src="https://github.com/jparkerweb/dmail/blob/main/banner.jpg?raw=true" style="max-width:800px;">

An AutoHotkey v2 script for the **new Outlook for Windows** (`olk.exe`).  
With a message selected, press **F9** and dmail finds every message from that sender and selects them all, so you can review the selection and press **Delete** yourself.

dmail never deletes anything. It only selects.

## What it does

With a message highlighted in the message list, F9:

1. Opens the context menu and picks **Find related > Messages from this sender**.
2. Waits for the search results to load and the list to refresh.
3. Clicks the first result and sends `Ctrl+A`, retrying and verifying the selection.
4. Shows a tooltip: *"Results selected - review, then press Delete"*.

## When F9 is active

The hotkey only fires when both are true:

- The active window belongs to `olk.exe` (new Outlook).
- Keyboard focus is on an item inside the **Message list**.

Anywhere else, F9 passes through to the application unchanged.

## Requirements

- Windows 10 or 11
- [AutoHotkey v2](https://www.autohotkey.com/)
- New Outlook for Windows (`olk.exe`). Classic Outlook (`OUTLOOK.EXE`) is not supported.
- `UIA.ahk` (UIA-v2), included in this repo

## Usage

1. Install AutoHotkey v2.
2. Keep `dmail.ahk` and `UIA.ahk` in the same folder.
3. Run `dmail.ahk`.
4. In Outlook, click a message so it is highlighted, then press **F9**.
5. Check the selection, then press **Delete**.

## Building a standalone exe

Ahk2Exe embeds `#include`d files, so `UIA.ahk` is compiled in and you only need to ship `dmail.exe`. Target machines don't need AutoHotkey installed.

```
"C:\Program Files\AutoHotkey\Compiler\Ahk2Exe.exe" /in dmail.ahk /out dmail.exe /base "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe"
```

Use a **v2** base file. A v1 base fails with a syntax error.

Compiled AutoHotkey executables are often flagged by antivirus and endpoint-protection tools because they use keystroke injection and UI automation. You may need to ask IT to allow the exe, or sign it with a code-signing certificate.

## Troubleshooting

When F9 fails, a tooltip names the step that failed, for example `F9 failed at: select all`. The script also writes a dump of the open menus to `olk-menu-dump.txt` on your desktop.

| Failed step | Likely cause |
|---|---|
| `find 'Find related'` | The context menu didn't open, or Outlook's menu wording changed |
| `find sender item in submenu` | The submenu didn't expand, or its item no longer contains "sender" |
| `wait for search results` | The "Results" heading never appeared |
| `select all` | The selection couldn't be confirmed after 4 tries |

The script finds Outlook controls by their UI Automation names ("Find related", "Message list", "Results"). If a new Outlook update renames them, the script will need updating.

## Known limitations

- The script waits for the list to refresh but doesn't confirm the results are from the same sender. It relies on the "Messages from this sender" menu item doing that.
- Timings (`Sleep` values and wait timeouts) were tuned on one machine. If the selection fails intermittently, increase them in `dmail.ahk`.

## Credits

- [UIA-v2](https://github.com/Descolada/UIA-v2) by Descolada, with credits to thqby, neptercn and jethrow, as noted in the header of `UIA.ahk`. Check its license before redistributing.
