VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tabelle2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim rng As Range, cell As Range
    
    ' Nur reagieren auf Änderungen in Spalte C (Typ) oder F (Gewichtung)
    Set rng = Intersect(Target, Me.Range("C:C,F:F"))
    If rng Is Nothing Then Exit Sub
    
    Application.EnableEvents = False
    For Each cell In rng
        Dim rowNum As Long
        rowNum = cell.row
        If rowNum >= 4 Then ' nur Datenzeilen
            ' Nutzwert in Spalte G berechnen
            Me.Cells(rowNum, 7).FormulaR1C1 = "=IF(RC[-4]=""Pro"",1,-1)*RC[-1]"
        End If
    Next cell
    Application.EnableEvents = True
End Sub
