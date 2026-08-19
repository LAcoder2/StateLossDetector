Attribute VB_Name = "Example1"
Option Explicit

Private hWndForm As LongPtr
Private Productions As New Collection
Private Init As Boolean
Private DymmyForm As New DummyForm

Private Sub ExapmleUsing()
    If Init Then Else Initialize      ' инициализируем все нужные переменные
    Start_StateLossDetector           ' запускаем детектор

    Dim filePath$: filePath = "C:\Test\5555.txt"
    Dim fileNum&
    fileNum = StoreHandle(FreeFile)   ' открываем условный хэндл и сохраняем его в надежном месте
    Open filePath For Binary Access Read As #fileNum

    End ' не предвиденная плохая ситуация, сопровождаемая "State Loss", и прерывание кода

    '***
    Close fileNum
End Sub

Private Sub Initialize()
    If PersistData.Exists("Продукты") Then
        Set Productions = PersistData("Продукты")
    Else
        Productions.Add "редиска"
        Productions.Add "картошка"
        Productions.Add "укроп"
        Productions.Add "повидло"

        PersistData.Add "Продукты", Productions
    End If
    If DummyForm Is Nothing Then Set DummyForm = New DummyForm
    Init = True
End Sub

Private Sub Start_StateLossDetector()
    ' В VBA-проекте обязательно должна быть форма!
    hWndForm = getformhwnd(DummyForm)
    StartStateLossDetector _
         hWndForm, _
        "'" & ThisWorkbook.FullName & "'!Module1.AfterStateLoss_Event"
End Sub
Private Sub Stop_StateLossDetector()
    If hWndForm Then Else hWndForm = getformhwnd(DummyForm)
    mdLOcal.StopStateLossDetector hWndForm
End Sub
Private Function StoreHandle(ByVal lHandle As Long) As Long
    ' Handles - объект Collection, находящийся в модуле надстройки, т.о. он защищен от сбоя в данной книге
    Handles.Add lHandle
    StoreHandle = lHandle
End Function
Private Sub GetError()
    Dim l&: l = l / 0
End Sub
' При возникновении сбоя, если быть точнее сразу после него будет запщено это "событие"
Private Sub AfterStateLoss_Event()
    Debug.Print "AfterStateLoss_Event"
    ReleaseAllHandles ' освобождение всех хэндлов, оставшихся после аварийного завершения
    Initialize        ' восстанавливаем инициализацию переменных
'    Start_StateLossDetector ' запускаем по новой
'    DummySub
End Sub
'Private Sub DummySub()
'    Stop
'End Sub
Private Sub ReleaseAllHandles()
    Dim Handle
    For Each Handle In Handles
        Close Handle
    Next
    Set Handles = New Collection
End Sub
