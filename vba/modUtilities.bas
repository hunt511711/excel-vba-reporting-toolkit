Attribute VB_Name = "modUtilities"
'==============================================================================
' modUtilities
' Shared helpers used by every other module: fast mode, last row, logging,
' sheet lookup and a folder picker. Import this module first.
'==============================================================================
Option Explicit

Private mCalcMode As XlCalculation

' Turn off screen updates, events and automatic calculation while a macro runs.
Public Sub FastModeOn()
    mCalcMode = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
End Sub

' Always call this in the exit path, also after an error.
Public Sub FastModeOff()
    If mCalcMode = 0 Then mCalcMode = xlCalculationAutomatic
    Application.Calculation = mCalcMode
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

' Last used row in a column, or 0 when the column is empty.
Public Function LastRow(ws As Worksheet, Optional col As Long = 1) As Long
    If Application.WorksheetFunction.CountA(ws.Columns(col)) = 0 Then
        LastRow = 0
    Else
        LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    End If
End Function

' Return the sheet with this name, creating it (or clearing it) as asked.
Public Function GetSheet(name As String, Optional clearIt As Boolean = False, _
                         Optional wb As Workbook = Nothing) As Worksheet
    Dim ws As Worksheet
    If wb Is Nothing Then Set wb = ThisWorkbook
    On Error Resume Next
    Set ws = wb.Worksheets(name)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = name
    ElseIf clearIt Then
        ws.Cells.Clear
        Dim co As ChartObject
        For Each co In ws.ChartObjects
            co.Delete
        Next co
    End If
    Set GetSheet = ws
End Function

' Append one line to the Log sheet: time, macro, message.
Public Sub WriteLog(macroName As String, message As String)
    Dim ws As Worksheet, r As Long
    Set ws = GetSheet("Log")
    If LastRow(ws) = 0 Then ws.Range("A1:C1").Value = Array("Time", "Macro", "Message")
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    ws.Cells(r, 2).Value = macroName
    ws.Cells(r, 3).Value = message
End Sub

' Ask for a folder. Returns "" if the user cancels.
Public Function PickFolder(Optional title As String = "Choose a folder") As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = title
        If .Show = -1 Then PickFolder = .SelectedItems(1) & Application.PathSeparator
    End With
End Function

' Column number of a header in row 1, or 0 when missing.
Public Function HeaderCol(ws As Worksheet, header As String) As Long
    Dim found As Range
    Set found = ws.Rows(1).Find(What:=header, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If Not found Is Nothing Then HeaderCol = found.Column
End Function
