Attribute VB_Name = "modWeeklyReport"
'==============================================================================
' modWeeklyReport
' Build the weekly fill-rate report from the Data sheet:
'   rows = week ending (Saturday), columns = DC, values = unit fill rate
'   (QtyShipped / QtyOrdered), plus a network total, a red/green format
'   against the target and a line chart.
' Rows listed on the Issues sheet (from RunDataChecks) are left out, so bad
' rows never reach the report. Aggregation runs in memory with a Dictionary,
' not with formulas, so the report is values only and opens fast.
' Entry point: BuildWeeklyReport
'==============================================================================
Option Explicit

Private Const TARGET_FILL As Double = 0.97

Public Sub BuildWeeklyReport()
    Dim ws As Worksheet, rpt As Worksheet, lr As Long, r As Long, data As Variant
    Dim cDate As Long, cOrd As Long, cShip As Long, cDC As Long
    Dim ordered As Object, shipped As Object, weeks As Object, dcs As Object
    Dim wk As Date, k As String, i As Long, j As Long
    Dim weekList As Variant, dcList As Variant, out() As Variant
    Dim totO As Double, totS As Double, skip As Object

    On Error GoTo Fail
    FastModeOn
    Set ws = GetSheet("Data")
    lr = LastRow(ws)
    If lr < 2 Then Err.Raise vbObjectError + 1, , "The Data sheet is empty. Run CombineFolder first."
    cDate = HeaderCol(ws, "ShipDate"): cOrd = HeaderCol(ws, "QtyOrdered")
    cShip = HeaderCol(ws, "QtyShipped"): cDC = HeaderCol(ws, "DC")

    Set ordered = CreateObject("Scripting.Dictionary")
    Set shipped = CreateObject("Scripting.Dictionary")
    Set weeks = CreateObject("Scripting.Dictionary")
    Set dcs = CreateObject("Scripting.Dictionary")
    data = ws.Range("A1").Resize(lr, ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column).Value
    Set skip = FlaggedRows()

    For r = 2 To lr
        If skip.Exists(r) Then
            ' listed on the Issues sheet: leave it out
        ElseIf IsDate(data(r, cDate)) And IsNumeric(data(r, cOrd)) And IsNumeric(data(r, cShip)) _
               And Not IsEmpty(data(r, cOrd)) And Not IsEmpty(data(r, cShip)) Then
            wk = WeekEnding(CDate(data(r, cDate)))
            k = CStr(CLng(wk)) & "|" & data(r, cDC)
            ordered(k) = ordered(k) + data(r, cOrd)
            shipped(k) = shipped(k) + data(r, cShip)
            weeks(CLng(wk)) = True
            dcs(CStr(data(r, cDC))) = True
        End If
    Next r

    weekList = SortedKeys(weeks)
    dcList = SortedKeys(dcs)
    ReDim out(0 To UBound(weekList) + 1, 0 To UBound(dcList) + 2)
    out(0, 0) = "Week ending"
    For j = 0 To UBound(dcList): out(0, j + 1) = dcList(j): Next j
    out(0, UBound(dcList) + 2) = "Network"

    For i = 0 To UBound(weekList)
        out(i + 1, 0) = CDate(weekList(i))
        totO = 0: totS = 0
        For j = 0 To UBound(dcList)
            k = CStr(weekList(i)) & "|" & dcList(j)
            If ordered.Exists(k) Then
                If ordered(k) > 0 Then out(i + 1, j + 1) = shipped(k) / ordered(k)
                totO = totO + ordered(k): totS = totS + shipped(k)
            End If
        Next j
        If totO > 0 Then out(i + 1, UBound(dcList) + 2) = totS / totO
    Next i

    Set rpt = GetSheet("Weekly Report", clearIt:=True)
    rpt.Range("A1").Value = "Unit fill rate by week and DC"
    rpt.Range("A1").Font.Size = 14: rpt.Range("A1").Font.Bold = True
    rpt.Range("A2").Value = "Target " & Format(TARGET_FILL, "0%") & ". Built " & Format(Now, "yyyy-mm-dd hh:mm") & "."
    With rpt.Range("A4").Resize(UBound(out, 1) + 1, UBound(out, 2) + 1)
        .Value = out
        .Rows(1).Font.Bold = True
        .Rows(1).Interior.Color = RGB(37, 125, 224)
        .Rows(1).Font.Color = vbWhite
        .Columns(1).NumberFormat = "yyyy-mm-dd"
        .Offset(1, 1).Resize(.Rows.Count - 1, .Columns.Count - 1).NumberFormat = "0.0%"
        AddTargetFormat .Offset(1, 1).Resize(.Rows.Count - 1, .Columns.Count - 1)
    End With
    rpt.Columns.AutoFit
    AddChart rpt, UBound(out, 1) + 1, UBound(out, 2) + 1

    WriteLog "BuildWeeklyReport", (UBound(weekList) + 1) & " weeks, " & (UBound(dcList) + 1) & " DCs, " & _
             skip.Count & " flagged rows left out"
    FastModeOff
    rpt.Activate
    Exit Sub
Fail:
    FastModeOff
    WriteLog "BuildWeeklyReport", "Error: " & Err.Description
    MsgBox "Report stopped: " & Err.Description, vbExclamation
End Sub

' Sheet rows listed in column A of the Issues sheet, if the checks have run.
Private Function FlaggedRows() As Object
    Dim d As Object, ws As Worksheet, r As Long
    Set d = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Issues")
    On Error GoTo 0
    If Not ws Is Nothing Then
        For r = 2 To LastRow(ws)
            If IsNumeric(ws.Cells(r, 1).Value) Then d(CLng(ws.Cells(r, 1).Value)) = True
        Next r
    End If
    Set FlaggedRows = d
End Function

' Saturday that ends the Sunday-to-Saturday week containing d.
Public Function WeekEnding(d As Date) As Date
    WeekEnding = DateValue(d) + (7 - Weekday(d, vbSunday))
End Function

Private Function SortedKeys(dict As Object) As Variant
    Dim arr As Variant, i As Long, j As Long, tmp As Variant
    arr = dict.Keys
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j) < arr(i) Then tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
        Next j
    Next i
    SortedKeys = arr
End Function

Private Sub AddTargetFormat(rng As Range)
    Dim fc As FormatCondition
    rng.FormatConditions.Delete
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="=" & TARGET_FILL)
    fc.Interior.Color = RGB(251, 213, 213)
    Set fc = rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreaterEqual, Formula1:="=" & TARGET_FILL)
    fc.Interior.Color = RGB(214, 242, 230)
End Sub

Private Sub AddChart(rpt As Worksheet, nRows As Long, nCols As Long)
    Dim co As ChartObject
    Set co = rpt.ChartObjects.Add(Left:=rpt.Cells(4, nCols + 2).Left, Top:=rpt.Range("A4").Top, Width:=520, Height:=280)
    With co.Chart
        .ChartType = xlLine
        .SetSourceData rpt.Range("A4").Resize(nRows, nCols)
        .HasTitle = True
        .ChartTitle.Text = "Unit fill rate"
        .Axes(xlValue).TickLabels.NumberFormat = "0%"
        .Axes(xlValue).MinimumScale = 0.85
        .Axes(xlValue).MaximumScale = 1
    End With
End Sub
