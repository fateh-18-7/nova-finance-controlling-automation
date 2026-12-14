Attribute VB_Name = "modRunLogger"
Option Explicit
Private mStart As Double
Private mStartTimestamp As Date

Public Sub BeginRun(ByVal macroName As String)
    mStart = Timer
    mStartTimestamp = Now
End Sub

Public Sub EndRun(ByVal status As String, ByVal rows As Long, ByVal valid As Long, ByVal rejected As Long)
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("RUN_LOG")
    Dim r As Long: r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = "RUN-" & Format(Now, "yyyymmdd-hhnnss")
    ws.Cells(r, 2).Value = Now
    ws.Cells(r, 3).Value = Application.UserName
    ws.Cells(r, 4).Value = "Automation execution"
    ws.Cells(r, 5).Value = ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B5").Value
    ws.Cells(r, 6).Value = mStartTimestamp
    ws.Cells(r, 7).Value = Now
    ws.Cells(r, 8).Value = Round(Timer - mStart, 3)
    ws.Cells(r, 9).Value = rows
    ws.Cells(r, 10).Value = valid
    ws.Cells(r, 11).Value = rejected
    ws.Cells(r, 12).Value = IIf(status = "FAILED", 1, 0)
    ws.Cells(r, 13).Value = IIf(status = "WARNING", 1, 0)
    ws.Cells(r, 14).Value = status
End Sub

Public Sub LogFailure(ByVal macroName As String, ByVal description As String)
    Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("RUN_LOG")
    Dim r As Long: r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = "RUN-" & Format(Now, "yyyymmdd-hhnnss")
    ws.Cells(r, 2).Value = Now
    ws.Cells(r, 3).Value = Application.UserName
    ws.Cells(r, 4).Value = macroName
    ws.Cells(r, 12).Value = 1
    ws.Cells(r, 14).Value = "FAILED"
End Sub

Public Sub ViewRunLog()
    ThisWorkbook.Worksheets("RUN_LOG").Activate
End Sub
