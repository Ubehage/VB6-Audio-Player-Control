VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "AudioPlayer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Declare Function StatusCall Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, dwParam2 As MCI_STATUS_PARMS) As Long
Private Declare Function SeekCall Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, dwParam2 As MCI_SEEK_PARMS) As Long
Private Declare Function OpenCall Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, dwParam2 As MCI_OPEN_PARMS) As Long
Private Declare Function SetCall Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, dwParam2 As MCI_SET_PARMS) As Long
Private Declare Function GenericCall Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, dwParam2 As MCI_GENERIC_PARMS) As Long
Private Declare Function PlayCall Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, dwParam2 As MCI_PLAY_PARMS) As Long
Private Declare Function mciGetErrorString Lib "winmm.dll" Alias "mciGetErrorStringA" (ByVal dwError As Long, ByVal lpstrBuffer As String, ByVal uLength As Long) As Long

'MCI_DGV_OPEN_PARMS: MCI_OPEN_PARMS with a parent window for the video
Private Type AUDIO_OPEN_PARMS
  dwCallback As Long
  wDeviceID As Long
  lpstrDeviceType As String
  lpstrElementName As String
  lpstrAlias As String
  dwStyle As Long
  hWndParent As Long
End Type

Private Declare Function OpenParentCall Lib "winmm.dll" Alias "mciSendCommandA" (ByVal wDeviceID As Long, ByVal uMessage As Long, ByVal dwParam1 As Long, dwParam2 As AUDIO_OPEN_PARMS) As Long
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long

Private Const DIRECTSHOW_DEVICE As String = "mpegvideo"
Private Const WS_CHILD As Long = &H40000000

Private Const ERR_SOURCE As String = "AudioPlayer_Control.AudioPlayer"
Private Const ERR_FILE_NOT_FOUND As Long = 53

Dim m_FileName As String

Dim DeviceID As Long
'Never shown: the parent of DirectShow's video window, so video files play without a window.
Dim m_hWndHidden As Long

Public Property Get FileName() As String
  FileName = m_FileName
End Property
Public Property Get Length() As Long
  Dim cLength As Long
  If IsFileOpen Then
    If GetStatus(MCI_STATUS_LENGTH, cLength) Then
      Length = cLength
    End If
  End If
End Property
Public Property Get Position() As Long
  Dim cPosition As Long
  Dim cLength As Long
  If IsFileOpen Then
    If GetStatus(MCI_STATUS_POSITION, cPosition) Then
      cLength = Length
      If cPosition < 0 Then
        cPosition = 0
      ElseIf cPosition > cLength Then
        cPosition = cLength
      End If
      Position = cPosition
    End If
  End If
End Property
Public Property Let FileName(New_FileName As String)
  If Not StrComp(m_FileName, New_FileName, vbTextCompare) = 0 Then
    'A different file: the open one no longer matches FileName.
    CloseFile
  End If
  m_FileName = New_FileName
End Property
Public Property Let Position(New_Position As Long)
  Dim cPosition As Long
  Dim cLength As Long
  Dim cWasPlaying As Boolean
  If IsFileOpen Then
    cPosition = New_Position
    cLength = Length
    If cPosition < 0 Then
      cPosition = 0
    ElseIf cPosition > cLength Then
      cPosition = cLength
    End If
    'MCI stops playback on a seek: resume it afterwards.
    cWasPlaying = IsPlaying
    SeekTo cPosition
    If cWasPlaying Then
      PlayFromCurrent
    End If
  End If
End Property
Public Property Let Command(New_Command As MULTIMEDIA_COMMAND)
  Select Case New_Command
    Case MULTIMEDIA_COMMAND.mcOpen
      OpenFile
    Case MULTIMEDIA_COMMAND.mcClose
      CloseFile
    Case MULTIMEDIA_COMMAND.mcPlay
      StartPlay
    Case MULTIMEDIA_COMMAND.mcPause
      PausePlay
    Case MULTIMEDIA_COMMAND.mcStop
      StopPlay
    Case MULTIMEDIA_COMMAND.mcRewind
      RewindPlayer
  End Select
End Property

Private Function IsFileOpen() As Boolean
  IsFileOpen = Not (DeviceID = 0)
End Function

Private Function GetStatus(ByVal Item As Long, Value As Long) As Boolean
  Dim cParms As MCI_STATUS_PARMS
  cParms.dwItem = Item
  If StatusCall(DeviceID, MCI_STATUS, MCI_WAIT Or MCI_STATUS_ITEM, cParms) = 0 Then
    Value = cParms.dwReturn
    GetStatus = True
  End If
End Function

Private Function IsPlaying() As Boolean
  Dim cMode As Long
  If IsFileOpen Then
    If GetStatus(MCI_STATUS_MODE, cMode) Then
      IsPlaying = (cMode = MCI_MODE_PLAY)
    End If
  End If
End Function

Private Sub RaiseMciError(ByVal ErrorCode As Long)
  Dim cText As String
  Dim cEnd As Long
  cText = String$(256, vbNullChar)
  If Not mciGetErrorString(ErrorCode, cText, Len(cText)) = 0 Then
    cEnd = InStr(cText, vbNullChar)
    If cEnd > 0 Then
      cText = Left$(cText, cEnd - 1)
    End If
  Else
    cText = "MCI error " & ErrorCode
  End If
  Err.Raise vbObjectError + ErrorCode, ERR_SOURCE, cText
End Sub

Private Sub CheckResult(ByVal Result As Long)
  If Not Result = 0 Then
    RaiseMciError Result
  End If
End Sub

Private Sub CloseFile()
  Dim cParms As MCI_GENERIC_PARMS
  If IsFileOpen Then
    GenericCall DeviceID, MCI_CLOSE, MCI_WAIT, cParms
    DeviceID = 0
  End If
  If Not m_hWndHidden = 0 Then
    DestroyWindow m_hWndHidden
    m_hWndHidden = 0
  End If
End Sub

'Opens m_FileName with DirectShow, inside the hidden window.
'Returns the MCI result; sets DeviceID when it succeeds.
Private Function TryOpenDirectShow() As Long
  Dim cOpenParms As AUDIO_OPEN_PARMS
  If m_hWndHidden = 0 Then
    m_hWndHidden = CreateWindowEx(0, "STATIC", vbNullString, 0, 0, 0, 0, 0, 0, 0, 0, 0)
  End If
  If m_hWndHidden = 0 Then
    TryOpenDirectShow = -1
    Exit Function
  End If
  With cOpenParms
    .dwCallback = 0
    .wDeviceID = 0
    .lpstrDeviceType = DIRECTSHOW_DEVICE
    .lpstrElementName = m_FileName
    .lpstrAlias = vbNullString
    .dwStyle = WS_CHILD
    .hWndParent = m_hWndHidden
  End With
  TryOpenDirectShow = OpenParentCall(0, MCI_OPEN, MCI_WAIT Or MCI_OPEN_ELEMENT Or MCI_OPEN_TYPE Or MCI_DGV_OPEN_PARENT Or MCI_DGV_OPEN_WS, cOpenParms)
  If TryOpenDirectShow = 0 Then
    DeviceID = cOpenParms.wDeviceID
  End If
End Function

'Opens m_FileName on the device Windows picks from the file extension.
'Returns the MCI result; sets DeviceID when it succeeds.
Private Function TryOpenDefault() As Long
  Dim cOpenParms As MCI_OPEN_PARMS
  With cOpenParms
    .dwCallback = 0
    .wDeviceID = 0
    .lpstrDeviceType = vbNullString
    .lpstrAlias = vbNullString
    .lpstrElementName = m_FileName
  End With
  TryOpenDefault = OpenCall(0, MCI_OPEN, MCI_WAIT Or MCI_OPEN_ELEMENT, cOpenParms)
  If TryOpenDefault = 0 Then
    DeviceID = cOpenParms.wDeviceID
  End If
End Function

Private Sub OpenFile()
  Dim cParms As MCI_SET_PARMS
  Dim cResult As Long
  CloseFile
  If Not FileExists(m_FileName) Then
    Err.Raise ERR_FILE_NOT_FOUND, ERR_SOURCE, "File not found: " & m_FileName
  End If
  'DirectShow plays the most formats. If it can't open the file, let Windows
  'pick the device from the file extension (its error is the more useful one).
  If Not TryOpenDirectShow = 0 Then
    CheckResult TryOpenDefault
  End If
  cParms.dwTimeFormat = MCI_FORMAT_MILLISECONDS
  cResult = SetCall(DeviceID, MCI_SET, MCI_WAIT Or MCI_SET_TIME_FORMAT, cParms)
  If Not cResult = 0 Then
    'Without milliseconds Length and Position would be wrong: don't keep the file open.
    CloseFile
    RaiseMciError cResult
  End If
End Sub

Private Sub SeekTo(ByVal NewPosition As Long)
  Dim cParms As MCI_SEEK_PARMS
  cParms.dwTo = NewPosition
  CheckResult SeekCall(DeviceID, MCI_SEEK, MCI_WAIT Or MCI_TO, cParms)
End Sub

Private Sub SeekToStart()
  Dim cParms As MCI_SEEK_PARMS
  CheckResult SeekCall(DeviceID, MCI_SEEK, MCI_WAIT Or MCI_SEEK_TO_START, cParms)
End Sub

Private Sub PlayFromCurrent()
  Dim cParms As MCI_PLAY_PARMS
  CheckResult PlayCall(DeviceID, MCI_PLAY, 0, cParms)
End Sub

Private Sub StartPlay()
  Dim cPosition As Long
  Dim cLength As Long
  If Not IsFileOpen Then
    OpenFile
  End If
  If GetStatus(MCI_STATUS_POSITION, cPosition) Then
    If GetStatus(MCI_STATUS_LENGTH, cLength) Then
      If cLength > 0 And cPosition >= cLength Then
        'Finished: play again from the start.
        SeekToStart
      End If
    End If
  End If
  PlayFromCurrent
End Sub

Private Sub PausePlay()
  Dim cParms As MCI_GENERIC_PARMS
  If IsFileOpen Then
    CheckResult GenericCall(DeviceID, MCI_STOP, MCI_WAIT, cParms)
  End If
End Sub

Private Sub StopPlay()
  Dim cParms As MCI_GENERIC_PARMS
  If IsFileOpen Then
    CheckResult GenericCall(DeviceID, MCI_STOP, MCI_WAIT, cParms)
    SeekToStart
  End If
End Sub

Private Sub RewindPlayer()
  Dim cWasPlaying As Boolean
  If IsFileOpen Then
    cWasPlaying = IsPlaying
    SeekToStart
    If cWasPlaying Then
      PlayFromCurrent
    End If
  End If
End Sub

Private Sub Class_Terminate()
  'Closing the device also stops playback.
  CloseFile
End Sub
