Attribute VB_Name = "modRefresh"
'==============================================================================
' modRefresh
' One button to refresh everything: Power Query connections (waiting for each
' to finish), then pivot tables, then stamp the time on the Settings sheet.
' Entry points: RefreshEverything, RunWeeklyProcess
'==============================================================================
Option Explicit

Public Sub RefreshEverything()
    Dim cn As WorkbookConnection, ws As Worksheet, pt As PivotTable, n As Long, t As Double

    On Error GoTo Fail
    t = Timer
    FastModeOn
    For Each cn In ThisWorkbook.Connections
        Application.StatusBar = "Refreshing " & cn.Name
        If cn.Type = xlConnectionTypeOLEDB Then cn.OLEDBConnection.BackgroundQuery = False
        cn.Refresh
        n = n + 1
    Next cn
    For Each ws In ThisWorkbook.Worksheets
        For Each pt In ws.PivotTables
            pt.RefreshTable
        Next pt
    Next ws
    Application.Calculate
    GetSheet("Settings").Range("B1").Value = Now
    GetSheet("Settings").Range("A1").Value = "Last refresh"
    WriteLog "RefreshEverything", n & " connections in " & Format(Timer - t, "0.0") & " s"
    FastModeOff
    Exit Sub
Fail:
    FastModeOff
    WriteLog "RefreshEverything", "Error: " & Err.Description
    MsgBox "Refresh stopped: " & Err.Description, vbExclamation
End Sub

' The whole Monday routine in order. Stops before export if the checks find problems.
Public Sub RunWeeklyProcess()
    Dim folder As String
    folder = PickFolder("Folder with this week's files")
    If folder = "" Then Exit Sub
    CombineFolderPath folder
    RunDataChecks
    If LastRow(GetSheet("Issues")) > 1 Then
        If MsgBox("The checks found issues. Build the report anyway?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If
    BuildWeeklyReport
End Sub
