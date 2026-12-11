# VB6 FileSystem Watcher

A folder watcher class for Visual Basic 6.  
  
It raises an event whenever a file or folder is created, changed, deleted or renamed in a folder you choose, and optionally in its subfolders.  
  
The code is easy to copy into existing VB6 projects:  
Add `FileSystemWatcher.cls` and `modFileSystemWatcher.bas`, and that's it.  
No external dependencies or runtime modules needed.  
  
**Key points:**
- Event-driven: `Created`, `Changed`, `Deleted` and `Renamed` events, with the name of the file or folder.
- No change is missed while your event handlers run. If Windows ever has to drop changes, you get an `Overflow` event.
- Watch one folder or a whole tree (`IncludeSubfolders`), and choose which kinds of changes to report (`NotifyFilter`).
- Unicode file names.
- Any number of watchers at once.
- Safe to stop, restart, change or release the watcher inside its own events.
- The watched folder can still be renamed or deleted. If it is, you get a `WatchError` event.

---

## Requirements

- Visual Basic 6
- Windows 2000 or later. Tested on Windows XP, 10 and 11.

---

## Usage

```vb
Private WithEvents fsw As FileSystemWatcher

Private Sub Form_Load()
   Set fsw = New FileSystemWatcher
   fsw.Path = "C:\Data"
   fsw.IncludeSubfolders = True
   fsw.Enabled = True      ' raises error 76 if the folder does not exist
End Sub

Private Sub fsw_Created(ByVal Name As String)
   Debug.Print "Created: " & fsw.Path & Name
End Sub

Private Sub fsw_Changed(ByVal Name As String)
   Debug.Print "Changed: " & Name
End Sub

Private Sub fsw_Deleted(ByVal Name As String)
   Debug.Print "Deleted: " & Name
End Sub

Private Sub fsw_Renamed(ByVal OldName As String, ByVal NewName As String)
   Debug.Print "Renamed: " & OldName & " -> " & NewName
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set fsw = Nothing       ' stops watching
End Sub
```

---

## Design Overview

- Class `FileSystemWatcher` exposes:
  - Properties:
    - `Path As String`: the folder to watch. It is made absolute and always ends with `\`.
    - `IncludeSubfolders As Boolean`: also watch every subfolder (False by default).
    - `NotifyFilter As FswNotifyFilters`: which changes to report.  
    The default, `fswDefault`, is `fswFileName Or fswFolderName Or fswLastWrite`.  
    The others are `fswAttributes`, `fswSize`, `fswLastAccess`, `fswCreation` and `fswSecurity`.
    - `Enabled As Boolean`: starts or stops watching (False by default).  
    Setting it to True raises error 76 (path not found), 75 (access denied) or another run-time error if the folder cannot be watched.
  - Changing `Path`, `IncludeSubfolders` or `NotifyFilter` while enabled restarts the watch.

  - Events:
    - `Created(Name)`, `Changed(Name)`, `Deleted(Name)`.  
    `Name` is relative to `Path`, for example `file.txt` or `sub\file.txt`.  
    Use `fsw.Path & Name` for the full path.
    - `Renamed(OldName, NewName)`.  
    A file moved out of the watched folder is reported as `Deleted`, and one moved in as `Created`.
    - `Overflow()`.  
    Is raised when changes came in faster than they could be read, and Windows dropped some of them.
    - `WatchError(Number, Description)`.  
    Watching has stopped and `Enabled` is now False. `Number` is a Windows error code, for example 3 when the watched folder was deleted.

- Module `modFileSystemWatcher`:
  - Each watcher keeps an overlapped `ReadDirectoryChangesW` pending, which sets an event when changes
    come in. `RegisterWaitForSingleObject` waits for that event on a thread pool thread, so your
    program's thread never waits and nothing is polled.
  - VB code must not run on that thread. So the wait callback is a small machine-code thunk that only
    posts a message to a hidden message-only window. The window procedure hands the changes to the
    watcher, which raises the events on your program's thread.
  - The watcher starts the next read before it raises the events, so changes that happen while your
    handlers run are not lost.
  - The hidden window exists only while a watcher runs.

---

## Best practices and tips

- One save in an editor often gives several `Changed` events (and sometimes `Created`, `Renamed` and
  `Deleted` for temporary files). If you only care that a file changed, wait a moment and handle it once.
- A `Changed` event can come while the program that writes the file still has it open. Be ready to
  retry when you open it.
- Windows sometimes reports a short (8.3) name, such as `LONGFI~1.TXT`, especially for files that are
  deleted right after being created.
- Errors raised inside the events are ignored, so handle them in the events themselves.
- On a network share, changes are only reported if the server supports it, and the buffer is limited to
  64 KB (the size this class uses). Expect `Overflow` more often there.
- Do not press End in the IDE while a watcher runs: VB6 skips `Class_Terminate`, so the watcher is never
  stopped and the IDE may crash. Disable the watchers (or close the forms) first.
- `FileSystemWatcher` is a private class (`VB_Exposed = False`). To expose it from an ActiveX DLL, set its
  Instancing to MultiUse.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  

[GitHub Profile](https://github.com/Ubehage)
