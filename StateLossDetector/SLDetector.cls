VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SLDetector"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private oForm As New SLDForm
Private hWndForm As LongPtr

Private Sub Class_Initialize()
    hWndForm = GetFormHwnd(oForm)
End Sub

Public Sub StartDetector(Optional sEventProc As String)
    StartStateLossDetector hWndForm, sEventProc
End Sub
Public Sub StopDetector()
    StopStateLossDetector hWndForm
End Sub

Private Sub Class_Terminate()
    StopStateLossDetector hWndForm
End Sub
