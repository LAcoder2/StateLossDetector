Attribute VB_Name = "Example2"
Option Explicit

Private SLDetector As SLDetector

Private Sub ExampeUsing()
    Set SLDetector = New_SLDetector
    SLDetector.StartDetector "'" & ThisWorkbook.FullName & "'!Example2.AfterStateLoss_Event"
'    End
End Sub

Private Sub AfterStateLoss_Event()
    Debug.Print "AfterStateLoss_Event"
    ' Производим необходимые действия
    
    ' Перезапускаем детектор (если необходимо)
    Set SLDetector = New_SLDetector
'    SLDetector.StartDetector "'" & ThisWorkbook.FullName & "'!Example2.AfterStateLoss_Event"
End Sub
