Attribute VB_Name = "modDashboard"
Option Explicit
Public Sub RefreshDashboard()
    ThisWorkbook.Worksheets("DASHBOARD").Calculate
End Sub
