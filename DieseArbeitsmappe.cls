VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DieseArbeitsmappe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Workbook_Open()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Entscheidungsfindung")
    
    Application.ScreenUpdating = False
    If ws Is Nothing Then
        Call EntscheidungsfindungTool
    Else
        If ws.Cells(4, 2).Value = "" Then AddDecisionRow ws, 4, 2
    End If
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub
