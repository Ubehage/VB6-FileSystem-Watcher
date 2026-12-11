Attribute VB_Name = "modFileSystemWatcher"
Option Explicit

' Support for FileSystemWatcher.
'
' Each running FileSystemWatcher has a pending ReadDirectoryChangesW that sets
' an event when changes come in. The program's own thread never waits for
' that event. Instead, RegisterWaitForSingleObject waits for it on a thread
' pool thread, so nothing is polled.
'
' VB code must not run on that thread. So the wait callback is a small
' machine-code thunk that only posts a message to a hidden message-only window
' owned by this module. The window procedure, on the program's own thread,
' hands the notification to the FileSystemWatcher, which raises its events.
'
' If the wait cannot be registered, the events are checked every 100 ms with
' SetTimer on the hidden window instead.

Private Declare Function RegisterWaitForSingleObject Lib "kernel32" (phNewWaitObject As Long, ByVal hObject As Long, ByVal Callback As Long, ByVal Context As Long, ByVal dwMilliseconds As Long, ByVal dwFlags As Long) As Long
Private Declare Function UnregisterWaitEx Lib "kernel32" (ByVal WaitHandle As Long, ByVal CompletionEvent As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function FlushInstructionCache Lib "kernel32" (ByVal hProcess As Long, ByVal lpBaseAddress As Long, ByVal dwSize As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

' What a FileSystemWatcher reports (its NotifyFilter property).
Public Enum FswNotifyFilters
   fswFileName = &H1       ' file created, deleted or renamed
   fswFolderName = &H2     ' folder created, deleted or renamed
   fswAttributes = &H4
   fswSize = &H8
   fswLastWrite = &H10
   fswLastAccess = &H20
   fswCreation = &H40
   fswSecurity = &H100
   fswDefault = &H13       ' fswFileName Or fswFolderName Or fswLastWrite
End Enum

Private Type WatchSlot
   Obj As Long          ' ObjPtr of the FileSystemWatcher (uncounted), 0 = slot free
   Cookie As Long       ' identifies this registration in posted messages
   hEvent As Long
   hWait As Long        ' 0 = checked by the polling timer instead
End Type

Private Const MEM_COMMIT As Long = &H1000
Private Const MEM_RESERVE As Long = &H2000
Private Const PAGE_EXECUTE_READWRITE As Long = &H40
Private Const GWL_WNDPROC As Long = (-4)
Private Const HWND_MESSAGE As Long = (-3)
Private Const WM_TIMER As Long = &H113
Private Const WM_FSWNOTIFY As Long = &H81C3&        ' WM_APP + &H1C3
Private Const POLL_TIMER_ID As Long = 1
Private Const POLL_INTERVAL As Long = 100
Private Const INFINITE As Long = -1
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const WT_EXECUTEINWAITTHREAD As Long = &H4
Private Const WAIT_OBJECT_0 As Long = 0
Private Const THUNK_SIZE As Long = 32

Private m_Slots() As WatchSlot
Private m_SlotCount As Long
Private m_Active As Long
Private m_Polled As Long        ' active slots without a registered wait
Private m_InDispatch As Long
Private m_LastCookie As Long
Private m_hWnd As Long
Private m_OldProc As Long
Private m_Thunk As Long         ' 0 = not made yet; never freed
Private m_ThunkFailed As Boolean

' ****************************************************
'  Called by FileSystemWatcher
' ****************************************************
Public Function FswRegister(ByVal ObjAddr As Long, ByVal hEvent As Long) As Long
   ' Watches hEvent for the FileSystemWatcher at ObjAddr.
   ' Returns a cookie for FswUnregister, or 0 on failure.
   Dim i As Long

   If m_hWnd = 0 Then
      If Not CreateMsgWindow() Then Exit Function
   End If

   ' Find a free slot, or add one.
   For i = 1 To m_SlotCount
      If m_Slots(i).Obj = 0 Then Exit For
   Next i
   If i > m_SlotCount Then
      m_SlotCount = m_SlotCount + 1
      ReDim Preserve m_Slots(1 To m_SlotCount)
      i = m_SlotCount
   End If

   If m_LastCookie = &H7FFFFFFF Then m_LastCookie = 1 Else m_LastCookie = m_LastCookie + 1
   m_Slots(i).Obj = ObjAddr
   m_Slots(i).Cookie = m_LastCookie
   m_Slots(i).hEvent = hEvent
   m_Slots(i).hWait = 0
   m_Active = m_Active + 1

   ' The event is auto-reset, so the wait can stay registered: each signal
   ' runs the thunk once. The thunk only posts a message, so it may run in
   ' the wait thread itself.
   If m_Thunk <> 0 Then
      If RegisterWaitForSingleObject(m_Slots(i).hWait, hEvent, m_Thunk, m_LastCookie, INFINITE, WT_EXECUTEINWAITTHREAD) = 0 Then m_Slots(i).hWait = 0
   End If
   If m_Slots(i).hWait = 0 Then
      m_Polled = m_Polled + 1
      If m_Polled = 1 Then
         If SetTimer(m_hWnd, POLL_TIMER_ID, POLL_INTERVAL, 0) = 0 Then
            ' Nothing can tell us about changes.
            m_Polled = 0
            FreeSlot i
            ReleaseWindowIfIdle
            Exit Function
         End If
      End If
   End If

   FswRegister = m_LastCookie
End Function

Public Sub FswUnregister(ByVal Cookie As Long)
   ' Stops watching. When this returns, the thunk no longer runs for this
   ' registration, so the caller may close its event.
   Dim i As Long
   i = FindSlot(Cookie)
   If i = 0 Then Exit Sub
   If m_Slots(i).hWait <> 0 Then
      ' INVALID_HANDLE_VALUE: wait until a running callback has finished.
      Call UnregisterWaitEx(m_Slots(i).hWait, INVALID_HANDLE_VALUE)
   Else
      m_Polled = m_Polled - 1
      If m_Polled = 0 Then Call KillTimer(m_hWnd, POLL_TIMER_ID)
   End If
   FreeSlot i
   ReleaseWindowIfIdle
End Sub

' ****************************************************
'  Internal
' ****************************************************
Private Sub FreeSlot(ByVal i As Long)
   m_Slots(i).Obj = 0
   m_Slots(i).Cookie = 0
   m_Slots(i).hEvent = 0
   m_Slots(i).hWait = 0
   m_Active = m_Active - 1
End Sub

Private Function FindSlot(ByVal Cookie As Long) As Long
   Dim i As Long
   If Cookie = 0 Then Exit Function
   For i = 1 To m_SlotCount
      If m_Slots(i).Cookie = Cookie Then
         FindSlot = i
         Exit Function
      End If
   Next i
End Function

Private Sub Dispatch(ByVal Cookie As Long)
   ' Hand a notification to its FileSystemWatcher.
   Dim i As Long
   Dim oWatcher As FileSystemWatcher

   i = FindSlot(Cookie)
   If i = 0 Then Exit Sub         ' stopped since the message was posted

   m_InDispatch = m_InDispatch + 1
   ' A counted reference keeps the object alive even if an event handler
   ' releases the last reference of its own.
   Set oWatcher = ObjFromPtr(m_Slots(i).Obj)
   On Error Resume Next
   oWatcher.FswNotify
   On Error GoTo 0
   Set oWatcher = Nothing
   m_InDispatch = m_InDispatch - 1

   ReleaseWindowIfIdle
End Sub

Private Sub PollAll()
   ' Fallback without registered waits: check every such event.
   Dim i As Long
   Dim Cookie As Long
   i = 1
   Do While i <= m_SlotCount
      If m_Slots(i).Obj <> 0 And m_Slots(i).hWait = 0 Then
         Cookie = m_Slots(i).Cookie
         If WaitForSingleObject(m_Slots(i).hEvent, 0) = WAIT_OBJECT_0 Then Dispatch Cookie
      End If
      i = i + 1
   Loop
End Sub

Private Function ObjFromPtr(ByVal ObjAddr As Long) As FileSystemWatcher
   Dim oTemp As FileSystemWatcher
   CopyMemory oTemp, ObjAddr, 4     ' uncounted copy of the pointer
   Set ObjFromPtr = oTemp           ' counted reference (AddRef)
   CopyMemory oTemp, 0&, 4          ' drop the uncounted copy without Release
End Function

' ****************************************************
'  Hidden window
' ****************************************************
Private Function CreateMsgWindow() As Boolean
   ' A message-only window. Before Windows 2000 HWND_MESSAGE is not
   ' supported, so fall back to an ordinary hidden top-level window.
   m_hWnd = CreateWindowEx(0, "STATIC", "FileSystemWatcher", 0, 0, 0, 0, 0, HWND_MESSAGE, 0, 0, 0)
   If m_hWnd = 0 Then m_hWnd = CreateWindowEx(0, "STATIC", "FileSystemWatcher", 0, 0, 0, 0, 0, 0, 0, 0, 0)
   If m_hWnd = 0 Then Exit Function
   m_OldProc = SetWindowLong(m_hWnd, GWL_WNDPROC, AddressOf WndProc)
   ' No wait is registered while there is no window, so the thunk may be
   ' rewritten for the new window.
   MakeThunk
   CreateMsgWindow = True
End Function

Private Sub ReleaseWindowIfIdle()
   ' Destroy the window when nothing is watched, so that a DLL containing
   ' this code can be unloaded safely. Not while an event is being raised:
   ' the window is then destroyed when the event returns.
   If m_Active = 0 And m_InDispatch = 0 And m_hWnd <> 0 Then
      Call KillTimer(m_hWnd, POLL_TIMER_ID)
      m_Polled = 0
      Call SetWindowLong(m_hWnd, GWL_WNDPROC, m_OldProc)
      Call DestroyWindow(m_hWnd)
      m_hWnd = 0
      m_OldProc = 0
   End If
End Sub

Private Function WndProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
   Select Case uMsg
      Case WM_FSWNOTIFY
         Dispatch lParam
      Case WM_TIMER
         If wParam = POLL_TIMER_ID Then PollAll
      Case Else
         WndProc = CallWindowProc(m_OldProc, hWnd, uMsg, wParam, lParam)
   End Select
End Function

' ****************************************************
'  Thunk
' ****************************************************
Private Sub MakeThunk()
   ' VOID CALLBACK WaitOrTimerCallback(PVOID lpParameter, BOOLEAN TimerOrWaitFired)
   '
   '  0: 8B 44 24 04      mov  eax, [esp+4]       ; lpParameter = cookie
   '  4: 50               push eax                ; lParam
   '  5: 6A 00            push 0                  ; wParam
   '  7: 68 [msg]         push WM_FSWNOTIFY
   ' 12: 68 [hwnd]        push hWnd
   ' 17: B8 [PostMessageA] mov eax, PostMessageA
   ' 22: FF D0            call eax
   ' 24: C2 08 00         ret  8
   Dim b(0 To THUNK_SIZE - 1) As Byte
   Dim pPost As Long

   If m_ThunkFailed Then Exit Sub
   pPost = GetProcAddress(GetModuleHandle("user32"), "PostMessageA")
   If m_Thunk = 0 And pPost <> 0 Then
      m_Thunk = VirtualAlloc(0, THUNK_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
   End If
   If m_Thunk = 0 Then
      m_ThunkFailed = True
      Exit Sub
   End If

   b(0) = &H8B: b(1) = &H44: b(2) = &H24: b(3) = &H4
   b(4) = &H50
   b(5) = &H6A: b(6) = &H0
   b(7) = &H68: PutLong b, 8, WM_FSWNOTIFY
   b(12) = &H68: PutLong b, 13, m_hWnd
   b(17) = &HB8: PutLong b, 18, pPost
   b(22) = &HFF: b(23) = &HD0
   b(24) = &HC2: b(25) = &H8: b(26) = &H0

   CopyMemory ByVal m_Thunk, b(0), THUNK_SIZE
   Call FlushInstructionCache(GetCurrentProcess(), m_Thunk, THUNK_SIZE)
End Sub

Private Sub PutLong(b() As Byte, ByVal Offset As Long, ByVal Value As Long)
   CopyMemory b(Offset), Value, 4
End Sub
