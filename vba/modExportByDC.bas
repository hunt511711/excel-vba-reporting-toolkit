Attribute VB_Name = "modExportByDC"
'==============================================================================
' modExportByDC
' Split the Data sheet into one workbook per DC, save each with a PDF of the
' weekly report, and create an Outlook draft per DC with both attached.
' Drafts open for review and are never sent by the macro.
' Recipients come from the Contacts sheet (columns DC, Email).
' Entry point: ExportByDC
'==============================================================================
Option Explicit

Public Sub ExportByDC()
    Dim ws As Worksheet, outFolder As String, dcs As Object, dc As Variant
    Dim cDC As Long, lr As Long, r As Long, n As Long, files As Collection

    On Error GoTo Fail
    Set ws = GetSheet("Data")
    lr = LastRow(ws)
    cDC = HeaderCol(ws, "DC")
    If lr < 2 Or cDC = 0 Then Err.Raise vbObjectError + 1, , "The Data sheet needs rows and a DC column."
    outFolder = PickFolder("Where should the DC files go?")
    If outFolder = "" Then Exit Sub

    FastModeOn
    Set dcs = CreateObject("Scripting.Dictionary")
    For r = 2 To lr
        If Len(ws.Cells(r, cDC).Value) > 0 Then dcs(CStr(ws.Cells(r, cDC).Value)) = True
    Next r

    For Each dc In dcs.Keys
        Application.StatusBar = "Exporting " & dc
        Set files = New Collection
        files.Add SaveDCWorkbook(ws, CStr(dc), cDC, outFolder)
        files.Add SaveReportPdf(CStr(dc), outFolder)
        CreateDraft CStr(dc), files
        n = n + 1
    Next dc

    WriteLog "ExportByDC", n & " DC files and drafts in " & outFolder
    FastModeOff
    MsgBox n & " DC files saved. Review the Outlook drafts before sending.", vbInformation
    Exit Sub
Fail:
    FastModeOff
    WriteLog "ExportByDC", "Error: " & Err.Description
    MsgBox "Export stopped: " & Err.Description, vbExclamation
End Sub

Private Function SaveDCWorkbook(ws As Worksheet, dc As String, cDC As Long, folder As String) As String
    Dim wb As Workbook, path As String
    Set wb = Workbooks.Add(xlWBATWorksheet)
    ws.Range("A1").CurrentRegion.AutoFilter Field:=cDC, Criteria1:=dc
    ws.Range("A1").CurrentRegion.SpecialCells(xlCellTypeVisible).Copy wb.Worksheets(1).Range("A1")
    ws.AutoFilterMode = False
    wb.Worksheets(1).Name = "Data"
    wb.Worksheets(1).Columns.AutoFit
    path = folder & dc & "_data_" & Format(Date, "yyyymmdd") & ".xlsx"
    wb.SaveAs Filename:=path, FileFormat:=xlOpenXMLWorkbook
    wb.Close SaveChanges:=False
    SaveDCWorkbook = path
End Function

Private Function SaveReportPdf(dc As String, folder As String) As String
    Dim path As String
    path = folder & dc & "_weekly_report_" & Format(Date, "yyyymmdd") & ".pdf"
    ThisWorkbook.Worksheets("Weekly Report").ExportAsFixedFormat Type:=xlTypePDF, Filename:=path, _
        Quality:=xlQualityStandard, IgnorePrintAreas:=False, OpenAfterPublish:=False
    SaveReportPdf = path
End Function

' Late-bound Outlook, so the workbook needs no reference to the Outlook library.
Private Sub CreateDraft(dc As String, files As Collection)
    Dim ol As Object, mail As Object, f As Variant, toAddr As String
    toAddr = LookupContact(dc)
    If toAddr = "" Then
        WriteLog "ExportByDC", "No contact for " & dc & "; files saved, no draft created"
        Exit Sub
    End If
    Set ol = CreateObject("Outlook.Application")
    Set mail = ol.CreateItem(0)
    With mail
        .To = toAddr
        .Subject = dc & " weekly fill rate - week ending " & Format(WeekEnding(Date - 1), "mmm d")
        .Body = "Hi," & vbCrLf & vbCrLf & "Attached are this week's fill rate report and your DC's order lines." & _
                vbCrLf & vbCrLf & "Thanks"
        For Each f In files
            .Attachments.Add CStr(f)
        Next f
        .Display     ' opens the draft for review; the macro never calls .Send
    End With
End Sub

Private Function LookupContact(dc As String) As String
    Dim ws As Worksheet, r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Contacts")
    On Error GoTo 0
    If ws Is Nothing Then Exit Function
    For r = 2 To LastRow(ws)
        If CStr(ws.Cells(r, 1).Value) = dc Then LookupContact = CStr(ws.Cells(r, 2).Value): Exit Function
    Next r
End Function
