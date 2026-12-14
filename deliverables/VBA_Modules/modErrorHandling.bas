Attribute VB_Name = "modErrorHandling"
Option Explicit

Public Sub HandleError(ByVal procedureName As String, ByVal errorNumber As Long, ByVal description As String)
    modUtilities.RestoreExcelState
    modRunLogger.LogFailure procedureName, description
    MsgBox "Procedure: " & procedureName & vbCrLf & "Error " & errorNumber & vbCrLf & description, vbCritical, "NOVA Finance Automation"
End Sub
