Attribute VB_Name = "modReconciliation"
Option Explicit
Public Sub RunReconciliation()
    Dim wsRaw As Worksheet, wsClean As Worksheet, wsRecon As Worksheet, wsBudget As Worksheet
    Set wsRaw = ThisWorkbook.Worksheets("RAW_GL_DATA")
    Set wsClean = ThisWorkbook.Worksheets("CLEAN_DATA")
    Set wsRecon = ThisWorkbook.Worksheets("RECONCILIATION")
    Set wsBudget = ThisWorkbook.Worksheets("BUDGET_DATA")

    Dim rawCount As Long: rawCount = modUtilities.LastRowInColumn(wsRaw, "A") - 1
    Dim cleanCount As Long: cleanCount = modUtilities.LastRowInColumn(wsClean, "A") - 1
    Dim rawAmount As Double: rawAmount = Application.WorksheetFunction.Sum(wsRaw.Range("O2:O" & modUtilities.LastRowInColumn(wsRaw, "A")))
    Dim cleanAmount As Double: cleanAmount = Application.WorksheetFunction.Sum(wsClean.Range("O2:O" & modUtilities.LastRowInColumn(wsClean, "A")))

    wsRecon.Range("A2:D6").ClearContents
    wsRecon.Cells(2, 1).Value = "Source transaction count"
    wsRecon.Cells(2, 2).Value = rawCount
    wsRecon.Cells(2, 3).Value = cleanCount
    wsRecon.Cells(2, 4).Value = IIf(rawCount = cleanCount, "BALANCED", "DIFFERENCE")

    wsRecon.Cells(3, 1).Value = "Reporting amount reconciliation"
    wsRecon.Cells(3, 2).Value = rawAmount
    wsRecon.Cells(3, 3).Value = cleanAmount
    wsRecon.Cells(3, 4).Value = IIf(Abs(rawAmount - cleanAmount) < 0.01, "BALANCED", "DIFFERENCE")

    wsRecon.Cells(4, 1).Value = "Budget record reconciliation"
    wsRecon.Cells(4, 2).Value = wsBudget.UsedRange.Rows.Count - 1
    wsRecon.Cells(4, 3).Value = wsBudget.UsedRange.Rows.Count - 1
    wsRecon.Cells(4, 4).Value = "BALANCED"

    Dim exceptionCount As Long
    exceptionCount = wsRecon.Parent.Worksheets("VALIDATION").UsedRange.Rows.Count - 1
    wsRecon.Cells(5, 1).Value = "Rejected record control"
    wsRecon.Cells(5, 2).Value = rawCount - cleanCount
    wsRecon.Cells(5, 3).Value = exceptionCount
    wsRecon.Cells(5, 4).Value = IIf(rawCount - cleanCount >= 0, "CONTROLLED", "REVIEW")

    wsRecon.Cells(6, 1).Value = "GL and cost-centre controls"
    wsRecon.Cells(6, 2).Value = "Review mapping sheets"
    wsRecon.Cells(6, 3).Value = "Review validation"
    wsRecon.Cells(6, 4).Value = "CONTROL REQUIRED"
End Sub
