Attribute VB_Name = "mdLocal"
Option Explicit

'#Const debugMode = True

Private Declare PtrSafe Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" _
        (ByVal pIUnk As IUnknown, hWnd As LongPtr) As Long

Private wbRemote As Workbook
Private appRemote As Application
Private Init As Boolean
Private EventMap As New Dictionary
Public Handles As New Collection
Public PersistData As New Dictionary
Private LocalRunPath As String
Private RemoteRunPath As String
Private RemotePath As String

Function StoreHandle(ByVal hHandle As LongPtr) As LongPtr
    Handles.Add hHandle
    StoreHandle = hHandle
End Function
Private Sub Initialize()
    RemotePath = ThisWorkbook.Path & "\StateLossDetectorRemote.xlsm" '.xlam
    Set wbRemote = GetObject(RemotePath)
    Set appRemote = wbRemote.Application
    If appRemote Is Application Then
        wbRemote.Close True
        Set appRemote = New Application 'wbRemote.Application
      #If debugMode Then
        appRemote.Visible = True
      #End If
        Set wbRemote = appRemote.Workbooks.Open(RemotePath, ReadOnly:=True)
    End If
'    DoEvents
    RemoteRunPath = "'" & RemotePath & "'!"
    LocalRunPath = "'" & ThisWorkbook.FullName & "'!"
    appRemote.Run RemoteRunPath & "mdRemote.AppRegister", _
                    ObjPtr(Application), _
                    Application, _
                    LocalRunPath & "'mdLocal.AfterStateLoss_Event "
    Init = True
End Sub
Private Sub AppUnRegister()
    If Init Then Else Exit Sub
    appRemote.OnTime Now, RemoteRunPath & "'mdRemote.AppUnRegister " & ObjPtr(Application) & "'"
'    DoEvents
    Set wbRemote = Nothing
    Set appRemote = Nothing
End Sub

Private Sub AfterStateLoss_Event(ByVal hWndForm As LongPtr)
    If EventMap.Exists(hWndForm) Then
        On Error Resume Next
          Application.OnTime Now, EventMap(hWndForm)
          If Err.Number Then Debug.Print Err.Description
        On Error GoTo 0
        EventMap.Remove hWndForm
    End If
End Sub
Sub StartStateLossDetector(ByVal hWndForm As LongPtr, Optional sEventProc As String)
    If hWndForm Then Else Exit Sub
    If Init Then Else Initialize
    If LenB(sEventProc) Then EventMap(hWndForm) = sEventProc
    If TypeName(appRemote) = "Object" Then Initialize
    appRemote.Run "StartStateLossDetector", ObjPtr(Application), hWndForm
End Sub
Sub StopStateLossDetector(ByVal hWndForm As LongPtr)
    If Init Then appRemote.Run RemoteRunPath & "StopStateLossDetector", hWndForm
End Sub
' ‘абрика объектов класса. “ак работает VBA PublicNoCreatable. »спользовать
' экземпл€р класса в чужом проекте можно, но создать новый экземпл€р там нельз€
Function New_SLDetector() As SLDetector
    Set New_SLDetector = New SLDetector
End Function
Function GetFormHwnd(form As UserForm) As LongPtr
    IUnknown_GetWindow form, GetFormHwnd
End Function

'Private Sub test_OnTime_Call()
'    Application.OnTime Now, "'" & ThisWorkbook.FullName & "'!'mdLocal.AfterStateLoss_Event 123'"
'End Sub

Private Sub asfdf()
    Dim a As Long
    a = CLng(&H80001)
    Debug.Print Hex(a)
End Sub
    
Private Sub afds()
    Const a1 As Long = &H8001
    Const a2 As Long = &H8001&
    Const a3 = &H8001
    Debug.Print Hex(CLng(&H8001))   ' 8001
    Debug.Print Hex(CLng(&H8001&))  ' 8001
    Debug.Print Hex(a1)       ' FFFF8001 (внезапно!)
    Debug.Print Hex(a2)       ' 8001
    Debug.Print Hex(a3)       ' 8001
    Debug.Print a1 = a2       ' False
End Sub

