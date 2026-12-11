Attribute VB_Name = "modCombineFiles"
'==============================================================================
' modCombineFiles
' Stack every CSV and Excel file in a folder onto one Data sheet.
' - Keeps the header from the first file only.
' - Adds a SourceFile column so every row can be traced back.
' - Reads values in one block per file (no cell-by-cell loops), so it stays
'   fast on tens of thousands of rows.
' Entry point: CombineFolder
'==============================================================================
Option Explicit

Private Const TARGET_SHEET As String = "Data"

Public Sub CombineFolder()
    Dim folder As String
    folder = PickFolder("Folder with the weekly files")
    If folder = "" Then Exit Sub
    CombineFolderPath folder
End Sub

' Separate from the picker so it can be called from other macros or tests.
Public Sub CombineFolderPath(folder As String)
    Dim target As Worksheet, fileName As String, files As Long, rowsAdded As Long
    Dim headerDone As Boolean, nextRow As Long

    On Error GoTo Fail
    FastModeOn
    Set target = GetSheet(TARGET_SHEET, clearIt:=True)
    nextRow = 1

    fileName = Dir(folder & "*.*")
    Do While fileName <> ""
        If IsDataFile(fileName) Then
            Application.StatusBar = "Reading " & fileName
            rowsAdded = AppendFile(folder & fileName, fileName, target, nextRow, headerDone)
            nextRow = nextRow + rowsAdded + IIf(nextRow = 1, 1, 0)
            headerDone = True
            files = files + 1
        End If
        fileName = Dir()
    Loop

    target.Rows(1).Font.Bold = True
    target.Columns.AutoFit
    WriteLog "CombineFolder", files & " files, " & (LastRow(target) - 1) & " rows from " & folder
    FastModeOff
    MsgBox files & " files combined into " & TARGET_SHEET & ".", vbInformation
    Exit Sub
Fail:
    FastModeOff
    WriteLog "CombineFolder", "Error " & Err.Number & ": " & Err.Description
    MsgBox "Combine stopped: " & Err.Description, vbExclamation
End Sub

Private Function IsDataFile(fileName As String) As Boolean
    Dim ext As String
    If Left$(fileName, 2) = "~$" Then Exit Function          ' Excel lock files
    ext = LCase$(Mid$(fileName, InStrRev(fileName, ".") + 1))
    IsDataFile = (ext = "csv" Or ext = "xlsx" Or ext = "xls")
End Function

' Copy one file's rows under the existing data. Returns the number of data rows added.
Private Function AppendFile(path As String, shortName As String, target As Worksheet, _
                            nextRow As Long, headerDone As Boolean) As Long
    Dim src As Workbook, ws As Worksheet, data As Variant
    Dim nRows As Long, nCols As Long, startRow As Long

    Set src = Workbooks.Open(Filename:=path, ReadOnly:=True, Local:=False)
    Set ws = src.Worksheets(1)
    nRows = LastRow(ws, 1)
    nCols = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If nRows >= 1 Then
        data = ws.Range(ws.Cells(1, 1), ws.Cells(nRows, nCols)).Value
        If Not headerDone Then
            target.Cells(1, 1).Resize(1, nCols).Value = ws.Range(ws.Cells(1, 1), ws.Cells(1, nCols)).Value
            target.Cells(1, nCols + 1).Value = "SourceFile"
            startRow = 2
        Else
            startRow = nextRow
        End If
        If nRows > 1 Then
            target.Cells(startRow, 1).Resize(nRows - 1, nCols).Value = _
                ws.Range(ws.Cells(2, 1), ws.Cells(nRows, nCols)).Value
            target.Cells(startRow, nCols + 1).Resize(nRows - 1, 1).Value = shortName
        End If
        AppendFile = nRows - 1
    End If
    src.Close SaveChanges:=False
End Function
