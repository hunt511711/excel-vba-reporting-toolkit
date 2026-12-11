Attribute VB_Name = "modDataChecks"
'==============================================================================
' modDataChecks
' Check the Data sheet before a report goes out and list every problem on an
' Issues sheet, with a link to the cell.
' Checks: blank required fields, duplicate keys, negative or non-numeric
' quantities, dates outside the reporting window, shipped more than ordered.
' Entry point: RunDataChecks
'==============================================================================
Option Explicit

Private mIssues As Worksheet
Private mCount As Long

Public Sub RunDataChecks()
    Dim ws As Worksheet, lr As Long, r As Long, data As Variant
    Dim cKey As Long, cDate As Long, cOrd As Long, cShip As Long, cDC As Long
    Dim seen As Object, key As String, minDate As Date, maxDate As Date

    On Error GoTo Fail
    FastModeOn
    Set ws = GetSheet("Data")
    lr = LastRow(ws)
    If lr < 2 Then Err.Raise vbObjectError + 1, , "The Data sheet is empty."

    cKey = HeaderCol(ws, "OrderLineID")
    cDate = HeaderCol(ws, "ShipDate")
    cOrd = HeaderCol(ws, "QtyOrdered")
    cShip = HeaderCol(ws, "QtyShipped")
    cDC = HeaderCol(ws, "DC")
    If cKey * cDate * cOrd * cShip * cDC = 0 Then Err.Raise vbObjectError + 2, , _
        "Data needs the columns OrderLineID, ShipDate, QtyOrdered, QtyShipped and DC."

    Set mIssues = GetSheet("Issues", clearIt:=True)
    mIssues.Range("A1:D1").Value = Array("Row", "Column", "Problem", "Value")
    mIssues.Rows(1).Font.Bold = True
    mCount = 0

    ' The reporting window comes from the Settings sheet if present, else the last 13 weeks.
    maxDate = Date
    minDate = Date - 91
    On Error Resume Next
    minDate = ThisWorkbook.Worksheets("Settings").Range("WindowStart").Value
    maxDate = ThisWorkbook.Worksheets("Settings").Range("WindowEnd").Value
    On Error GoTo Fail

    data = ws.Range(ws.Cells(1, 1), ws.Cells(lr, ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column)).Value
    Set seen = CreateObject("Scripting.Dictionary")

    For r = 2 To lr
        key = CStr(data(r, cKey))
        If Len(Trim$(key)) = 0 Then
            AddIssue ws, r, cKey, "Blank OrderLineID", ""
        ElseIf seen.Exists(key) Then
            AddIssue ws, r, cKey, "Duplicate OrderLineID (first on row " & seen(key) & ")", key
        Else
            seen.Add key, r
        End If

        If Len(Trim$(CStr(data(r, cDC)))) = 0 Then AddIssue ws, r, cDC, "Blank DC", ""

        If Not IsDate(data(r, cDate)) Then
            AddIssue ws, r, cDate, "ShipDate is not a date", data(r, cDate)
        ElseIf CDate(data(r, cDate)) < minDate Or CDate(data(r, cDate)) > maxDate Then
            AddIssue ws, r, cDate, "ShipDate outside the reporting window", data(r, cDate)
        End If

        If Not IsNumeric(data(r, cOrd)) Or IsEmpty(data(r, cOrd)) Then
            AddIssue ws, r, cOrd, "QtyOrdered is not a number", data(r, cOrd)
        ElseIf data(r, cOrd) < 0 Then
            AddIssue ws, r, cOrd, "Negative QtyOrdered", data(r, cOrd)
        End If

        If Not IsNumeric(data(r, cShip)) Or IsEmpty(data(r, cShip)) Then
            AddIssue ws, r, cShip, "QtyShipped is not a number", data(r, cShip)
        ElseIf IsNumeric(data(r, cOrd)) And Not IsEmpty(data(r, cOrd)) Then
            If data(r, cShip) > data(r, cOrd) Then AddIssue ws, r, cShip, "Shipped more than ordered", data(r, cShip)
        End If
    Next r

    mIssues.Columns.AutoFit
    WriteLog "RunDataChecks", mCount & " issues in " & (lr - 1) & " rows"
    FastModeOff
    If mCount = 0 Then
        MsgBox "No issues found in " & (lr - 1) & " rows.", vbInformation
    Else
        mIssues.Activate
        MsgBox mCount & " issues found. See the Issues sheet.", vbExclamation
    End If
    Exit Sub
Fail:
    FastModeOff
    WriteLog "RunDataChecks", "Error: " & Err.Description
    MsgBox "Checks stopped: " & Err.Description, vbExclamation
End Sub

Private Sub AddIssue(ws As Worksheet, r As Long, c As Long, problem As String, v As Variant)
    Dim outRow As Long
    mCount = mCount + 1
    outRow = mCount + 1
    mIssues.Hyperlinks.Add Anchor:=mIssues.Cells(outRow, 1), Address:="", _
        SubAddress:="'" & ws.Name & "'!" & ws.Cells(r, c).Address(False, False), TextToDisplay:=CStr(r)
    mIssues.Cells(outRow, 2).Value = ws.Cells(1, c).Value
    mIssues.Cells(outRow, 3).Value = problem
    mIssues.Cells(outRow, 4).Value = v
End Sub
