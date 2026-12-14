Attribute VB_Name = "modOptimised"
Option Explicit
Public Sub RunOptimisedProcess()
    Dim startTime As Double: startTime = Timer
    Dim wsSrc As Worksheet, wsOut As Worksheet
    Set wsSrc = ThisWorkbook.Worksheets("RAW_GL_DATA")
    Set wsOut = ThisWorkbook.Worksheets("LEGACY_VS_OPTIMISED")

    Dim lastRow As Long: lastRow = modUtilities.LastRowInColumn(wsSrc, "A")
    Dim sourceArray As Variant: sourceArray = wsSrc.Range("A2:Q" & lastRow).Value
    Dim outputArray As Variant: ReDim outputArray(1 To UBound(sourceArray, 1), 1 To 1)
    Dim i As Long
    For i = 1 To UBound(sourceArray, 1)
        outputArray(i, 1) = sourceArray(i, 15)
    Next i

    wsOut.Range("D2").Resize(UBound(outputArray, 1), 1).Value = outputArray
    wsOut.Cells(2, 7).Value = Timer - startTime
    wsOut.Cells(2, 8).Value = lastRow - 1
End Sub
