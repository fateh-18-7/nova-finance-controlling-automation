Attribute VB_Name = "modReporting"
Option Explicit

Public Sub GenerateMonthlyReport()
    Dim panel As Worksheet: Set panel = ThisWorkbook.Worksheets("CONTROL_PANEL")
    Dim period As String: period = Trim(CStr(panel.Range("B5").Value))
    If Len(period) = 0 Then Err.Raise vbObjectError + 200, "GenerateMonthlyReport", "Reporting period is required"
    ThisWorkbook.Worksheets("BUDGET_V_ACTUAL").Calculate
    ThisWorkbook.Worksheets("DASHBOARD").Calculate
    panel.Range("B11").Value = "GENERATED " & Format(Now, "yyyy-mm-dd hh:mm")
End Sub

Public Sub ExportManagementReport()
    Dim exportFolder As String
    exportFolder = ThisWorkbook.Path & Application.PathSeparator & "Management_Reports"
    If Len(Dir(exportFolder, vbDirectory)) = 0 Then MkDir exportFolder
    ThisWorkbook.Worksheets("DASHBOARD").ExportAsFixedFormat xlTypePDF, exportFolder & Application.PathSeparator & "Management_Report_" & Format(Date, "yyyymmdd") & ".pdf"
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B11").Value = "EXPORTED"
End Sub

Public Sub ResetReportingPeriod()
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B5").Value = Format(Date, "yyyy-mm")
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B9").Value = "NOT RUN"
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B11").Value = "NOT GENERATED"
End Sub

Public Sub ResolveSelectedException()
    Dim exceptionId As String
    exceptionId = Trim(InputBox("Enter the Exception ID or Transaction ID to resolve:", "Resolve Exception"))
    If exceptionId = "" Then Exit Sub
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("EXCEPTION_REPORT")
    Dim found As Range
    Set found = ws.Columns(1).Find(exceptionId, LookIn:=xlValues, LookAt:=xlWhole)
    If found Is Nothing Then Set found = ws.Columns(2).Find(exceptionId, LookIn:=xlValues, LookAt:=xlWhole)
    If found Is Nothing Then
        MsgBox "Exception not found.", vbExclamation
    Else
        ws.Cells(found.Row, 8).Value = "RESOLVED"
    End If
End Sub
