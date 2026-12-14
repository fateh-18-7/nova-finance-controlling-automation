Attribute VB_Name = "modLegacy"
Option Explicit
Public Sub RunLegacyProcess()
    Dim startTime As Double: startTime = Timer
    Dim wsSrc As Worksheet, wsOut As Worksheet
    Set wsSrc = ThisWorkbook.Worksheets("RAW_GL_DATA")
    Set wsOut = ThisWorkbook.Worksheets("LEGACY_VS_OPTIMISED")
    Dim lastRow As Long: lastRow = modUtilities.LastRowInColumn(wsSrc, "A")
    Dim i As Long
    For i = 2 To lastRow
        wsOut.Cells(i, 2).Value = wsSrc.Cells(i, 15).Value
    Next i
    wsOut.Cells(2, 5).Value = Timer - startTime
    wsOut.Cells(2, 6).Value = lastRow - 1
End Sub
