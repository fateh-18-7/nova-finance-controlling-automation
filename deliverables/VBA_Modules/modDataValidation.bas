Attribute VB_Name = "modDataValidation"
Option Explicit

Public Sub ValidateFinancialData()
    Dim wsRaw As Worksheet, wsValidation As Worksheet, wsClean As Worksheet
    Dim lastRow As Long, outputRow As Long, i As Long
    Dim rawData As Variant, accountData As Variant, costCentreData As Variant, fxData As Variant
    Dim txSeen As Object, accountMap As Object, ccMap As Object, fxMap As Object

    Set wsRaw = ThisWorkbook.Worksheets("RAW_GL_DATA")
    Set wsValidation = ThisWorkbook.Worksheets("VALIDATION")
    Set wsClean = ThisWorkbook.Worksheets("CLEAN_DATA")
    lastRow = modUtilities.LastRowInColumn(wsRaw, "A")
    If lastRow < 2 Then
        MsgBox "RAW_GL_DATA contains no transaction records.", vbExclamation
        Exit Sub
    End If

    Set txSeen = CreateObject("Scripting.Dictionary")
    Set accountMap = CreateObject("Scripting.Dictionary")
    Set ccMap = CreateObject("Scripting.Dictionary")
    Set fxMap = CreateObject("Scripting.Dictionary")
    rawData = wsRaw.Range("A2:Q" & lastRow).Value
    accountData = ThisWorkbook.Worksheets("ACCOUNT_MAPPING").UsedRange.Value
    costCentreData = ThisWorkbook.Worksheets("COST_CENTRES").UsedRange.Value
    fxData = ThisWorkbook.Worksheets("FX_RATES").UsedRange.Value

    For i = 2 To UBound(accountData, 1)
        accountMap(CStr(accountData(i, 1))) = CStr(accountData(i, 6))
    Next i
    For i = 2 To UBound(costCentreData, 1)
        ccMap(CStr(costCentreData(i, 1))) = CStr(costCentreData(i, 5))
    Next i
    For i = 2 To UBound(fxData, 1)
        fxMap(CStr(fxData(i, 1)) & "|" & CStr(fxData(i, 2))) = CDbl(fxData(i, 3))
    Next i

    wsValidation.Range("A2:F" & wsValidation.Rows.Count).ClearContents
    wsClean.Range("A2:R" & wsClean.Rows.Count).ClearContents
    wsClean.Range("A1:R1").Value = wsRaw.Range("A1:Q1").Value
    outputRow = 2

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    On Error GoTo ErrHandler

    Dim cleanRow As Long: cleanRow = 2
    For i = 1 To UBound(rawData, 1)
        Dim txId As String: txId = Trim(CStr(rawData(i, 1)))
        Dim accountId As String: accountId = Trim(CStr(rawData(i, 5)))
        Dim ccId As String: ccId = Trim(CStr(rawData(i, 7)))
        Dim currency As String: currency = UCase(Trim(CStr(rawData(i, 11))))
        Dim dateValue As Variant: dateValue = rawData(i, 2)
        Dim amountValue As Variant: amountValue = rawData(i, 12)
        Dim dcIndicator As String: dcIndicator = UCase(Trim(CStr(rawData(i, 16))))

        If txSeen.Exists(txId) Then AddException wsValidation, outputRow, txId, "Duplicate transaction ID", "Transaction ID is duplicated", "HIGH", "Remove duplicate or document as separate posting", "OPEN": outputRow = outputRow + 1
        Else txSeen.Add txId, True
        End If
        If accountId = "" Or Not accountMap.Exists(accountId) Then
            AddException wsValidation, outputRow, txId, "Missing GL mapping", "Account not found in chart of accounts", "HIGH", "Add account mapping", "OPEN": outputRow = outputRow + 1
        ElseIf UCase(accountMap(accountId)) <> "ACTIVE" Then
            AddException wsValidation, outputRow, txId, "Inactive account mapping", "Account mapping is inactive", "HIGH", "Reactivate account or map replacement", "OPEN": outputRow = outputRow + 1
        End If
        If ccId = "" Or Not ccMap.Exists(ccId) Then
            AddException wsValidation, outputRow, txId, "Missing cost centre mapping", "Cost centre not found", "HIGH", "Add cost centre mapping", "OPEN": outputRow = outputRow + 1
        ElseIf UCase(ccMap(ccId)) <> "ACTIVE" Then
            AddException wsValidation, outputRow, txId, "Inactive cost centre", "Cost centre is inactive", "HIGH", "Reactivate cost centre or map replacement", "OPEN": outputRow = outputRow + 1
        End If
        If Not IsNumeric(amountValue) Or Len(Trim(CStr(amountValue))) = 0 Then
            AddException wsValidation, outputRow, txId, "Missing transaction amount", "Amount is blank or non-numeric", "CRITICAL", "Restore source amount", "OPEN": outputRow = outputRow + 1
        End If
        If Not IsDate(dateValue) Then
            AddException wsValidation, outputRow, txId, "Invalid date", "Transaction date is invalid", "HIGH", "Correct transaction date", "OPEN": outputRow = outputRow + 1
        End If
        If currency <> "EUR" And currency <> "USD" And currency <> "HUF" Then
            AddException wsValidation, outputRow, txId, "Invalid currency code", "Currency is not supported", "HIGH", "Map an approved currency", "OPEN": outputRow = outputRow + 1
        ElseIf currency <> "EUR" And Not fxMap.Exists(currency & "|EUR") Then
            AddException wsValidation, outputRow, txId, "Missing FX rate", "No EUR exchange rate is available", "HIGH", "Load an approved exchange rate", "OPEN": outputRow = outputRow + 1
        End If
        If dcIndicator <> "D" And dcIndicator <> "C" Then
            AddException wsValidation, outputRow, txId, "Inconsistent debit/credit indicator", "Indicator must be D or C", "HIGH", "Correct debit/credit indicator", "OPEN": outputRow = outputRow + 1
        End If

        wsClean.Cells(cleanRow, 1).Resize(1, 17).Value = wsRaw.Range("A" & i + 1 & ":Q" & i + 1).Value
        wsClean.Cells(cleanRow, 18).Value = IIf(outputRow = 2, "VALID", "REVIEW")
        cleanRow = cleanRow + 1
    Next i

CleanExit:
    modUtilities.RestoreExcelState
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B7").Value = outputRow - 2
    modRunLogger.EndRun IIf(outputRow > 2, "WARNING", "SUCCESS"), lastRow - 1, cleanRow - 2 - (outputRow - 2), outputRow - 2
    Exit Sub
ErrHandler:
    modUtilities.RestoreExcelState
    modRunLogger.LogFailure "ValidateFinancialData", Err.Description
    modErrorHandling.HandleError "ValidateFinancialData", Err.Number, Err.Description
    Resume CleanExit
End Sub

Private Sub AddException(ByVal ws As Worksheet, ByVal r As Long, ByVal txId As String, ByVal exceptionType As String, ByVal description As String, ByVal severity As String, ByVal correction As String, ByVal status As String)
    ws.Cells(r, 1).Value = txId
    ws.Cells(r, 2).Value = exceptionType
    ws.Cells(r, 3).Value = description
    ws.Cells(r, 4).Value = severity
    ws.Cells(r, 5).Value = correction
    ws.Cells(r, 6).Value = status
End Sub
