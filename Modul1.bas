Attribute VB_Name = "Modul1"
Option Explicit

' --------------------------
' Haupt-Sub: Tabelle erstellen
' --------------------------
Sub EntscheidungsfindungTool()
    Dim ws As Worksheet
    Dim tblStartRow As Long, tblStartCol As Long

    ' Arbeitsblatt erstellen oder verwenden
    On Error Resume Next
    Set ws = Worksheets("Entscheidungsfindung")
    If ws Is Nothing Then
        Set ws = Worksheets.Add
        ws.Name = "Entscheidungsfindung"
    End If
    On Error GoTo 0
    ws.Cells.Clear

    ' Tabellenüberschriften
    tblStartRow = 3
    tblStartCol = 2
    ws.Cells(tblStartRow, tblStartCol).Value = "Option"
    ws.Cells(tblStartRow, tblStartCol + 1).Value = "Typ (Pro/Kontra)"
    ws.Cells(tblStartRow, tblStartCol + 2).Value = "Kriterium"
    ws.Cells(tblStartRow, tblStartCol + 3).Value = "Gewichtung"
    ws.Cells(tblStartRow, tblStartCol + 4).Value = "Wert"
    ws.Cells(tblStartRow, tblStartCol + 5).Value = "Nutzwert"

    ' Formatierung
    ws.Columns("B:G").ColumnWidth = 20
    ws.Range(ws.Cells(tblStartRow, tblStartCol), ws.Cells(tblStartRow, tblStartCol + 5)).Font.Bold = True

    ' Erste Datenzeile (Zeile 4)
    AddDecisionRow ws, tblStartRow + 1, tblStartCol

    ' Button zum Hinzufügen neuer Zeilen
    AddAddButton ws

    ' Diagramm erstellen
    CreateNutzwertChart ws, tblStartRow, tblStartCol
End Sub

' --------------------------
' Neue Datenzeile hinzufügen
' --------------------------
Sub AddDecisionRow(ws As Worksheet, targetRow As Long, targetCol As Long)
    Dim gewichtungWerte As Variant
    Dim btn As Button
    gewichtungWerte = Array("erwähnenswert", "wichtig", "sehr wichtig", "unentbehrlich")

    With ws
        ' Standardwerte
        .Cells(targetRow, targetCol).Value = "weitere Option"          ' B
        .Cells(targetRow, targetCol + 1).Value = "Pro"                ' C Typ
        .Cells(targetRow, targetCol + 2).Value = "Kriterium XYZ"      ' D

        ' Dropdown Typ (C)
        With .Cells(targetRow, targetCol + 1).Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="Pro,Kontra"
            .IgnoreBlank = True
            .InCellDropdown = True
        End With

        ' Dropdown Gewichtung (F)
        With .Cells(targetRow, targetCol + 3).Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=Join(gewichtungWerte, ",")
            .IgnoreBlank = True
            .InCellDropdown = True
        End With

        ' Gewichtungswert (F)
        .Cells(targetRow, targetCol + 4).FormulaR1C1 = _
            "=IF(RC[-1]=""erwähnenswert"",1," & _
            "IF(RC[-1]=""wichtig"",10," & _
            "IF(RC[-1]=""sehr wichtig"",100," & _
            "IF(RC[-1]=""unentbehrlich"",1000,0))))"

        ' Nutzwert (G)
        .Cells(targetRow, targetCol + 5).FormulaR1C1 = _
            "=IF(RC[-4]=""Pro"",1,-1)*RC[-1]"

        ' Löschen-Button in Spalte I (9) **erst ab Zeile 4**
        If targetRow >= 4 Then
            ' Vorherige Buttons dieser Zeile löschen
            On Error Resume Next
            ws.Buttons("DeleteButton_" & targetRow).Delete
            On Error GoTo 0

            Set btn = ws.Buttons.Add(.Cells(targetRow, 9).Left, .Cells(targetRow, 9).Top, 80, 20)
            btn.Caption = "Löschen"
            btn.OnAction = "DeleteRow"
            btn.Name = "DeleteButton_" & targetRow
        End If
    End With
End Sub

' --------------------------
' Button zum Hinzufügen neuer Zeilen
' --------------------------
Sub AddAddButton(ws As Worksheet)
    Dim addBtn As Button, existingBtn As Button

    On Error Resume Next
    Set existingBtn = ws.Buttons("AddRowButton")
    On Error GoTo 0
    If Not existingBtn Is Nothing Then existingBtn.Delete

    Set addBtn = ws.Buttons.Add(ws.Cells(1, 2).Left, ws.Cells(1, 2).Top, 150, 30)
    addBtn.Caption = "Neue Zeile hinzufügen"
    addBtn.OnAction = "AddNewRow"
    addBtn.Name = "AddRowButton"
End Sub

' --------------------------
' Neue Zeile über Button
' --------------------------
Sub AddNewRow()
    Dim ws As Worksheet, lastRow As Long
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).row
    AddDecisionRow ws, lastRow + 1, 2
    UpdateNutzwertChart ws
End Sub

' --------------------------
' Löschen-Button
' --------------------------
Sub DeleteRow()
    Dim ws As Worksheet, btn As Button, targetRow As Long
    Set ws = ActiveSheet
    Set btn = ws.Buttons(Application.Caller)
    targetRow = btn.TopLeftCell.row
    If targetRow >= 4 Then ws.Rows(targetRow).Delete
    UpdateNutzwertChart ws
End Sub

' --------------------------
' Diagramm erstellen
' --------------------------
Sub CreateNutzwertChart(ws As Worksheet, tblStartRow As Long, tblStartCol As Long)
    Dim chartObj As ChartObject, lastRow As Long
    Dim chartLeft As Double, chartTop As Double, chartWidth As Double, chartHeight As Double

    lastRow = ws.Cells(ws.Rows.Count, tblStartCol).End(xlUp).row
    If lastRow <= tblStartRow Then Exit Sub

    ' Vorhandenes Diagramm löschen
    For Each chartObj In ws.ChartObjects
        If chartObj.Name = "NutzwertDiagramm" Then chartObj.Delete
    Next chartObj

    ' Position
    chartLeft = ws.Cells(2, tblStartCol + 8).Left
    chartTop = ws.Cells(2, tblStartCol + 8).Top
    chartWidth = 400
    chartHeight = 300

    Set chartObj = ws.ChartObjects.Add(chartLeft, chartTop, chartWidth, chartHeight)
    chartObj.Name = "NutzwertDiagramm"

    With chartObj.Chart
        .ChartType = xlBarClustered
        .SetSourceData ws.Range(ws.Cells(tblStartRow + 1, tblStartCol + 5), ws.Cells(lastRow, tblStartCol + 5))
        .SeriesCollection(1).XValues = ws.Range(ws.Cells(tblStartRow + 1, tblStartCol), ws.Cells(lastRow, tblStartCol))
        .HasTitle = True
        .ChartTitle.Text = "Nutzwertanalyse"
        .Axes(xlValue).MinimumScale = -1000
        .Axes(xlValue).MaximumScale = 1000
        .Axes(xlValue).MajorUnit = 500
    End With
End Sub

' --------------------------
' Diagramm aktualisieren
' --------------------------
Sub UpdateNutzwertChart(ws As Worksheet)
    CreateNutzwertChart ws, 3, 2
End Sub

