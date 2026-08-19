Attribute VB_Name = "mdRemote"
Option Explicit

Private Const EVENT_OBJECT_DESTROY As Long = &H8001&
Private Const WINEVENT_OUTOFCONTEXT As Long = &H0&
Private Const WINEVENT_SKIPOWNPROCESS As Long = &H2& ' пропускать события своего процесса (при необходимости убрать)

Private Declare PtrSafe Function SetWinEventHook Lib "user32" ( _
    ByVal eventMin As Long, ByVal eventMax As Long, _
    ByVal hmodWinEventProc As LongPtr, _
    ByVal pfnWinEventProc As LongPtr, _
    ByVal idProcess As Long, ByVal idThread As Long, _
    ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function UnhookWinEvent Lib "user32" ( _
    ByVal hWinEventHook As LongPtr) As Long
Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Declare PtrSafe Function FindWindowW Lib "user32" ( _
    ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function FindWindowExW Lib "user32" ( _
    ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, _
    ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, lpdwProcessId As Long) As Long

Private EventMap As New Dictionary
Private AppMap As New Dictionary

Private Sub WinEventProc( _
    ByVal HookHandle As LongPtr, _
    ByVal LEvent As Long, _
    ByVal hWnd As LongPtr, _
    ByVal idObject As Long, _
    ByVal idChild As Long, _
    ByVal idEventThread As Long, _
    ByVal dwmsEventTime As Long)
    
    If LEvent = EVENT_OBJECT_DESTROY Then
    If EventMap.Exists(hWnd) Then
        UnhookWinEvent HookHandle
        Dim oAD As AppData: Set oAD = AppMap(EventMap(hWnd).AppID)
          With oAD
            On Error Resume Next
              .App.OnTime Now, .sProc & hWnd & "'"
              If Err.Number Then _
                  MsgBox "Ошибка в StateLossDetectorRemote!: " & vbCr & _
                         Err.Description, vbCritical, "StateLossDetectorRemote Error"
            On Error GoTo 0
          End With
          EventMap.Remove hWnd
    End If
    End If
End Sub

Sub AppRegister(ByVal AppID As LongPtr, oApp As Application, sProc As String)
    Dim oAD As New AppData
    Set oAD.App = oApp
    oAD.sProc = sProc
    Set AppMap(AppID) = oAD
End Sub
Sub AppUnRegister(ByVal AppID As LongPtr)
    AppMap.Remove AppID
    If AppMap.Count Then Else Application.Quit
End Sub
' Установка хука на события уничтожение окон
Sub StartStateLossDetector(ByVal AppID As LongPtr, ByVal hWndForm As LongPtr) ', oApp As Application, sProc1 As String, sProc2 As String)
    If EventMap.Exists(hWndForm) Then Exit Sub
    
    Dim hHook As LongPtr, procID As Long, threadID As Long
    threadID = GetWindowThreadProcessId(hWndForm, procID)
    hHook = SetWinEventHook( _
        EVENT_OBJECT_DESTROY, EVENT_OBJECT_DESTROY, _
        0, AddressOf WinEventProc, _
        procID, threadID, _
        WINEVENT_OUTOFCONTEXT Or WINEVENT_SKIPOWNPROCESS)     ' WINEVENT_SKIPOWNPROCESS можно добавить при желании
    
    If hHook Then
        Dim oED As New EventData
        oED.AppID = AppID
        oED.hHook = hHook
        EventMap.Add hWndForm, oED
    Else: MsgBox "Не удалось установить хук", vbExclamation
    End If
End Sub

Sub StopStateLossDetector(ByVal hWndForm As LongPtr)
    If EventMap.Exists(hWndForm) Then
        UnhookWinEvent EventMap(hWndForm).hHook
        EventMap.Remove hWndForm
    End If
End Sub




