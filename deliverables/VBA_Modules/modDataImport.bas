Attribute VB_Name = "modDataImport"
Option Explicit

Public Sub ImportFinancialDataFromWorkbook()
    Dim sourceDialog As FileDialog
    Dim sourceBook As Workbook
    Dim targetNames As Variant
    Dim i As Long
    targetNames = Array("GeneralLedger|RAW_GL_DATA", "Budget|BUDGET_DATA", "FXRates|FX_RATES", "ChartOfAccounts|ACCOUNT_MAPPING", "CostCentres|COST_CENTRES")

    Set sourceDialog = Application.FileDialog(msoFileDialogFilePicker)
    With sourceDialog
        .Title = "Select Financial_Data_Source.xlsx"
        .Filters.Clear
        .Filters.Add "Excel workbooks", "*.xlsx"
        .AllowMultiSelect = False
        If Not .Show Then Exit Sub
        Set sourceBook = Workbooks.Open(.SelectedItems(1), UpdateLinks:=0, ReadOnly:=True)
    End With

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    On Error GoTo CleanExit

    For i = LBound(targetNames) To UBound(targetNames)
        ImportSheet sourceBook, CStr(Split(targetNames(i), "|")(0)), CStr(Split(targetNames(i), "|")(1))
    Next i
CleanExit:
    On Error Resume Next
    If Not sourceBook Is Nothing Then sourceBook.Close SaveChanges:=False
    modUtilities.RestoreExcelState
    If Err.Number <> 0 Then Err.Raise Err.Number, , Err.Description
End Sub

Private Sub ImportSheet(ByVal sourceBook As Workbook, ByVal sourceSheet As String, ByVal targetSheet As String)
    Dim source As Worksheet
    Dim target As Worksheet
    If Not modUtilities.WorksheetExists(sourceBook, sourceSheet) Then Err.Raise vbObjectError + 100, "ImportFinancialData", "Missing source sheet: " & sourceSheet
    Set source = sourceBook.Worksheets(sourceSheet)
    Set target = ThisWorkbook.Worksheets(targetSheet)
    target.Cells.Clear
    source.UsedRange.Copy Destination:=target.Range("A1")
    target.UsedRange.Columns.AutoFit
End Sub
