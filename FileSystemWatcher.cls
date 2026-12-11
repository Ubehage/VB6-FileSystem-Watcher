VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FileSystemWatcher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Watches a folder and raises an event for every file or folder that is
' created, changed, deleted or renamed in it. Set Path, then Enabled = True.
' Names in the events are relative to Path (Path always ends with "\").
' Needs modFileSystemWatcher.bas.

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long
Private Declare Function GetFullPathNameW Lib "kernel32" (ByVal lpFileName As Long, ByVal nBufferLength As Long, ByVal lpBuffer As Long, ByVal lpFilePart As Long) As Long
Private Declare Function ReadDirectoryChangesW Lib "kernel32" (ByVal hDirectory As Long, ByVal lpBuffer As Long, ByVal nBufferLength As Long, ByVal bWatchSubtree As Long, ByVal dwNotifyFilter As Long, ByVal lpBytesReturned As Long, ByVal lpOverlapped As Long, ByVal lpCompletionRoutine As Long) As Long
Private Declare Function GetOverlappedResult Lib "kernel32" (ByVal hFile As Long, ByVal lpOverlapped As Long, lpNumberOfBytesTransferred As Long, ByVal bWait As Long) As Long
Private Declare Function CancelIo Lib "kernel32" (ByVal hFile As Long) As Long
Private Declare Function CreateEventW Lib "kernel32" (ByVal lpEventAttributes As Long, ByVal bManualReset As Long, ByVal bInitialState As Long, ByVal lpName As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function GetProcessHeap Lib "kernel32" () As Long
Private Declare Function HeapAlloc Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal lpMem As Long) As Long
Private Declare Function FormatMessage Lib "kernel32" Alias "FormatMessageA" (ByVal dwFlags As Long, ByVal lpSource As Long, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As String, ByVal nSize As Long, ByVal Arguments As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Private Const FILE_LIST_DIRECTORY As Long = &H1
Private Const FILE_SHARE_ALL As Long = &H7                 ' read, write and delete
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_FLAG_BACKUP_SEMANTICS As Long = &H2000000
Private Const FILE_FLAG_OVERLAPPED As Long = &H40000000
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const HEAP_ZERO_MEMORY As Long = &H8
Private Const STATUS_PENDING As Long = &H103
Private Const FORMAT_MESSAGE_FROM_SYSTEM As Long = &H1000
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200

Private Const ERROR_FILE_NOT_FOUND As Long = 2
Private Const ERROR_PATH_NOT_FOUND As Long = 3
Private Const ERROR_ACCESS_DENIED As Long = 5
Private Const ERROR_NOT_ENOUGH_MEMORY As Long = 8
Private Const ERROR_BAD_NETPATH As Long = 53
Private Const ERROR_BAD_NET_NAME As Long = 67
Private Const ERROR_INVALID_NAME As Long = 123
Private Const ERROR_DIRECTORY As Long = 267
Private Const ERROR_NOTIFY_ENUM_DIR As Long = 1022

Private Const FILE_ACTION_ADDED As Long = 1
Private Const FILE_ACTION_REMOVED As Long = 2
Private Const FILE_ACTION_MODIFIED As Long = 3
Private Const FILE_ACTION_RENAMED_OLD_NAME As Long = 4
Private Const FILE_ACTION_RENAMED_NEW_NAME As Long = 5

' The OVERLAPPED structure and the buffer live in one heap block, which stays
' put while the read is pending. 64 KB is the most a network share accepts.
Private Const OFS_BYTES As Long = 20       ' after OVERLAPPED (20 bytes)
Private Const OFS_BUFFER As Long = 32      ' DWORD aligned
Private Const BUFFER_SIZE As Long = 65536

Private m_Path As String
Private m_IncludeSubfolders As Boolean
Private m_NotifyFilter As FswNotifyFilters
Private m_Enabled As Boolean

Private m_hDir As Long
Private m_hEvent As Long
Private m_Mem As Long
Private m_Cookie As Long       ' registration in modFileSystemWatcher
Private m_Pending As Boolean   ' a read is pending
Private m_Gen As Long          ' changes at every start and stop
Private m_InNotify As Boolean

Private Const defIncludeSubfolders As Boolean = False
Private Const defNotifyFilter As Long = fswDefault

' Name is relative to Path, e.g. "file.txt" or "sub\file.txt".
Public Event Created(ByVal Name As String)
Public Event Changed(ByVal Name As String)
Public Event Deleted(ByVal Name As String)
Public Event Renamed(ByVal OldName As String, ByVal NewName As String)
' Changes came in faster than they could be read, and some were lost.
' Read the folder again if you keep a list of its contents.
Public Event Overflow()
' Watching has stopped (Enabled is False), e.g. because the folder was deleted.
Public Event WatchError(ByVal Number As Long, ByVal Description As String)

Private Sub Class_Initialize()
   m_IncludeSubfolders = defIncludeSubfolders
   m_NotifyFilter = defNotifyFilter
End Sub

Private Sub Class_Terminate()
   StopWatch
End Sub

' ****************************************************
'  Public Properties
' ****************************************************
Public Property Get Path() As String
   Path = m_Path
End Property

Public Property Let Path(ByVal NewPath As String)
   m_Path = FullPath(NewPath)
   If m_Enabled Then Restart
End Property

Public Property Get IncludeSubfolders() As Boolean
   IncludeSubfolders = m_IncludeSubfolders
End Property

Public Property Let IncludeSubfolders(ByVal NewValue As Boolean)
   m_IncludeSubfolders = NewValue
   If m_Enabled Then Restart
End Property

Public Property Get NotifyFilter() As FswNotifyFilters
   NotifyFilter = m_NotifyFilter
End Property

Public Property Let NotifyFilter(ByVal NewFilter As FswNotifyFilters)
   If NewFilter = 0 Then Err.Raise 380   ' Invalid property value
   m_NotifyFilter = NewFilter
   If m_Enabled Then Restart
End Property

Public Property Get Enabled() As Boolean
   Enabled = m_Enabled
End Property

Public Property Let Enabled(ByVal NewEnabled As Boolean)
   If NewEnabled = m_Enabled Then Exit Property
   If NewEnabled Then
      Restart
   Else
      StopWatch
      m_Enabled = False
   End If
End Property

' ****************************************************
'  Called by modFileSystemWatcher
' ****************************************************
Friend Sub FswNotify()
   ' A read has (probably) completed. Read every completed buffer, start the
   ' next read at once so that no change is missed, then raise the events.
   Dim Status As Long
   Dim Bytes As Long
   Dim ErrNum As Long
   Dim Overflowed As Boolean
   Dim Gen As Long
   Dim Count As Long
   Dim Actions() As Long
   Dim Names() As String
   Dim i As Long

   ' An event handler that calls DoEvents can bring us here again. The
   ' outer call finds the new buffer when its handler returns.
   If m_InNotify Then Exit Sub
   m_InNotify = True

   Do While m_Pending
      CopyMemory Status, ByVal m_Mem, 4              ' OVERLAPPED.Internal
      If Status = STATUS_PENDING Then Exit Do
      m_Pending = False
      Gen = m_Gen
      Count = 0
      ErrNum = 0
      Overflowed = False

      If GetOverlappedResult(m_hDir, m_Mem, Bytes, 0) <> 0 Then
         If Bytes = 0 Then
            Overflowed = True
         Else
            Count = ParseBuffer(Bytes, Actions, Names)
         End If
      Else
         ErrNum = Err.LastDllError
         If ErrNum = ERROR_NOTIFY_ENUM_DIR Then
            Overflowed = True
            ErrNum = 0
         End If
      End If
      If ErrNum = 0 Then ErrNum = IssueRead()

      For i = 1 To Count
         If Gen <> m_Gen Then Exit For
         Select Case Actions(i)
            Case FILE_ACTION_ADDED
               RaiseEvent Created(Names(i))
            Case FILE_ACTION_MODIFIED
               RaiseEvent Changed(Names(i))
            Case FILE_ACTION_REMOVED
               RaiseEvent Deleted(Names(i))
            Case FILE_ACTION_RENAMED_OLD_NAME
               If i < Count Then
                  If Actions(i + 1) = FILE_ACTION_RENAMED_NEW_NAME Then
                     i = i + 1
                     RaiseEvent Renamed(Names(i - 1), Names(i))
                  Else
                     RaiseEvent Deleted(Names(i))   ' moved out of the watched folder
                  End If
               Else
                  RaiseEvent Deleted(Names(i))
               End If
            Case FILE_ACTION_RENAMED_NEW_NAME
               RaiseEvent Created(Names(i))         ' moved into the watched folder
         End Select
      Next i

      If Overflowed And Gen = m_Gen Then RaiseEvent Overflow
      If ErrNum <> 0 And Gen = m_Gen Then
         StopWatch
         m_Enabled = False
         ' A deleted folder ends the read with "access denied". Now that our
         ' handle is closed, it is gone: say so.
         If ErrNum = ERROR_ACCESS_DENIED Then
            If GetFileAttributesW(StrPtr(m_Path)) = -1 Then ErrNum = ERROR_PATH_NOT_FOUND
         End If
         RaiseEvent WatchError(ErrNum, SysErrText(ErrNum))
      End If
   Loop

   m_InNotify = False
End Sub

' ****************************************************
'  Internal
' ****************************************************
Private Sub Restart()
   ' Start watching m_Path, stopping a current watch first. Raises a
   ' run-time error if the folder cannot be watched.
   Dim ErrNum As Long
   StopWatch
   m_Enabled = False
   ErrNum = StartWatch()
   If ErrNum <> 0 Then
      StopWatch
      Select Case ErrNum
         Case ERROR_FILE_NOT_FOUND, ERROR_PATH_NOT_FOUND, ERROR_BAD_NETPATH, ERROR_BAD_NET_NAME, ERROR_INVALID_NAME, ERROR_DIRECTORY
            Err.Raise 76, "FileSystemWatcher", "Path not found: " & m_Path
         Case ERROR_ACCESS_DENIED
            Err.Raise 75, "FileSystemWatcher", "Path/File access error: " & m_Path
         Case Else
            Err.Raise vbObjectError + 513, "FileSystemWatcher", SysErrText(ErrNum)
      End Select
   End If
   m_Enabled = True
End Sub

Private Function StartWatch() As Long
   ' Returns 0, or a Win32 error code.
   Dim Attr As Long

   m_Gen = m_Gen + 1
   If Len(m_Path) = 0 Then
      StartWatch = ERROR_PATH_NOT_FOUND
      Exit Function
   End If
   Attr = GetFileAttributesW(StrPtr(m_Path))
   If Attr = -1 Then
      StartWatch = Err.LastDllError
      Exit Function
   End If
   If (Attr And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      StartWatch = ERROR_DIRECTORY                ' a file, not a folder
      Exit Function
   End If

   m_hDir = CreateFileW(StrPtr(m_Path), FILE_LIST_DIRECTORY, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS Or FILE_FLAG_OVERLAPPED, 0)
   If m_hDir = INVALID_HANDLE_VALUE Then
      m_hDir = 0
      StartWatch = Err.LastDllError
      Exit Function
   End If

   m_hEvent = CreateEventW(0, 0, 0, 0)          ' auto-reset
   m_Mem = HeapAlloc(GetProcessHeap(), HEAP_ZERO_MEMORY, OFS_BUFFER + BUFFER_SIZE)
   If m_hEvent = 0 Or m_Mem = 0 Then
      StartWatch = ERROR_NOT_ENOUGH_MEMORY
      Exit Function
   End If
   CopyMemory ByVal (m_Mem + 16), m_hEvent, 4    ' OVERLAPPED.hEvent

   m_Cookie = FswRegister(ObjPtr(Me), m_hEvent)
   If m_Cookie = 0 Then
      StartWatch = ERROR_NOT_ENOUGH_MEMORY
      Exit Function
   End If

   StartWatch = IssueRead()
End Function

Private Function IssueRead() As Long
   ' Start the next read. Returns 0, or a Win32 error code.
   If ReadDirectoryChangesW(m_hDir, m_Mem + OFS_BUFFER, BUFFER_SIZE, IIf(m_IncludeSubfolders, 1, 0), m_NotifyFilter, m_Mem + OFS_BYTES, m_Mem, 0) <> 0 Then
      m_Pending = True
   Else
      IssueRead = Err.LastDllError
      If IssueRead = 0 Then IssueRead = ERROR_ACCESS_DENIED
   End If
End Function

Private Sub StopWatch()
   ' Stop watching and free everything. Safe to call at any time.
   Dim Bytes As Long

   m_Gen = m_Gen + 1
   If m_Cookie <> 0 Then
      FswUnregister m_Cookie
      m_Cookie = 0
   End If
   If m_Pending Then
      ' Windows writes into m_Mem until the read has ended.
      Call CancelIo(m_hDir)
      Call GetOverlappedResult(m_hDir, m_Mem, Bytes, 1)
      m_Pending = False
   End If
   If m_hDir <> 0 Then
      Call CloseHandle(m_hDir)
      m_hDir = 0
   End If
   If m_hEvent <> 0 Then
      Call CloseHandle(m_hEvent)
      m_hEvent = 0
   End If
   If m_Mem <> 0 Then
      Call HeapFree(GetProcessHeap(), 0, m_Mem)
      m_Mem = 0
   End If
End Sub

Private Function ParseBuffer(ByVal Bytes As Long, Actions() As Long, Names() As String) As Long
   ' Copy the FILE_NOTIFY_INFORMATION records out of the buffer.
   '   NextEntryOffset As Long, Action As Long, FileNameLength As Long (bytes),
   '   FileName (UTF-16, not terminated)
   Dim Ofs As Long
   Dim Hdr(0 To 2) As Long
   Dim n As Long
   Dim s As String

   ReDim Actions(1 To 16)
   ReDim Names(1 To 16)
   Do
      If Ofs + 12 > Bytes Then Exit Do
      CopyMemory Hdr(0), ByVal (m_Mem + OFS_BUFFER + Ofs), 12
      If Hdr(2) < 0 Or Ofs + 12 + Hdr(2) > Bytes Then Exit Do
      s = String$(Hdr(2) \ 2, vbNullChar)
      If Hdr(2) > 0 Then CopyMemory ByVal StrPtr(s), ByVal (m_Mem + OFS_BUFFER + Ofs + 12), Hdr(2)
      n = n + 1
      If n > UBound(Actions) Then
         ReDim Preserve Actions(1 To n * 2)
         ReDim Preserve Names(1 To n * 2)
      End If
      Actions(n) = Hdr(1)
      Names(n) = s
      If Hdr(0) <= 0 Then Exit Do
      Ofs = Ofs + Hdr(0)
   Loop
   ParseBuffer = n
End Function

Private Function FullPath(ByVal p As String) As String
   ' Absolute path ending with "\", or "" for "".
   Dim Buf As String
   Dim n As Long

   If Len(p) = 0 Then Exit Function
   Buf = String$(1024, vbNullChar)
   n = GetFullPathNameW(StrPtr(p), Len(Buf), StrPtr(Buf), 0)
   If n > Len(Buf) Then
      Buf = String$(n, vbNullChar)
      n = GetFullPathNameW(StrPtr(p), Len(Buf), StrPtr(Buf), 0)
   End If
   If n > 0 And n <= Len(Buf) Then p = Left$(Buf, n)
   If Right$(p, 1) <> "\" Then p = p & "\"
   FullPath = p
End Function

Private Function SysErrText(ByVal ErrNum As Long) As String
   Dim Buf As String
   Dim n As Long
   Buf = String$(512, vbNullChar)
   n = FormatMessage(FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS, 0, ErrNum, 0, Buf, Len(Buf), 0)
   If n > 0 Then
      Buf = Left$(Buf, n)
      Do While Right$(Buf, 1) = vbCr Or Right$(Buf, 1) = vbLf Or Right$(Buf, 1) = " "
         Buf = Left$(Buf, Len(Buf) - 1)
      Loop
      SysErrText = Buf & " (" & ErrNum & ")"
   Else
      SysErrText = "Windows error " & ErrNum
   End If
End Function
