Attribute VB_Name = "modUtilities"
Option Explicit

Public Sub SaveExcelState()
End Sub

Public Sub RestoreExcelState()
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
End Sub

Public Function LastRowInColumn(ByVal ws As Worksheet, ByVal columnLetter As String) As Long
    If ws Is Nothing Then Err.Raise 5, "LastRowInColumn", "Worksheet is required"
    LastRowInColumn = ws.Cells(ws.Rows.Count, columnLetter).End(xlUp).Row
End Function

Public Function WorksheetExists(ByVal workbook As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = workbook.Worksheets(sheetName)
    WorksheetExists = Not ws Is Nothing
End Function

Public Sub CalculateProcessingTime()
    MsgBox "Processing times are measured with VBA Timer calls around RunLegacyProcess and RunOptimisedProcess.", vbInformation
End Sub
