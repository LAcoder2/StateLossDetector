Attribute VB_Name = "Example2"
Option Explicit

Private SLDetector As SLDetector

Private Sub ExampeUsing2()
    Set SLDetector = New_SLDetector
    SLDetector.StartDetector "'" & ThisWorkbook.FullName & "'!Example2.TestEvent"
'    End
End Sub

Private Sub TestEvent()
    Debug.Print "TestEvent"
    ' Производим необходимые действия
    
    ' Перезапускаем детектор (если необходимо)
    Set SLDetector = New_SLDetector
    SLDetector.StartDetector "'" & ThisWorkbook.FullName & "'!Example2.TestEvent"
End Sub
