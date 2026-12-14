Attribute VB_Name = "modMain"
Option Explicit

Public Sub RefreshAllData()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    On Error GoTo ErrHandler
    modRunLogger.BeginRun "RefreshAllData"
    modDataImport.ImportFinancialDataFromWorkbook
    modRunLogger.EndRun "SUCCESS", modUtilities.LastRowInColumn(ThisWorkbook.Worksheets("RAW_GL_DATA"), "A") - 1, 0, 0
CleanExit:
    modUtilities.RestoreExcelState
    Exit Sub
ErrHandler:
    modRunLogger.EndRun "FAILED", 0, 0, 0
    modErrorHandling.HandleError "RefreshAllData", Err.Number, Err.Description
    Resume CleanExit
End Sub

Public Sub ImportFinancialData(): modDataImport.ImportFinancialDataFromWorkbook: End Sub
Public Sub ValidateFinancialData(): modDataValidation.ValidateFinancialData: End Sub
Public Sub RunReconciliation(): modReconciliation.RunReconciliation: End Sub
Public Sub GenerateMonthlyReport(): modReporting.GenerateMonthlyReport: End Sub
Public Sub ExportManagementReport(): modReporting.ExportManagementReport: End Sub
Public Sub LogExecution(): modRunLogger.ViewRunLog: End Sub
Public Sub ResetReportingPeriod(): modReporting.ResetReportingPeriod: End Sub
Public Sub ResolveException(): modReporting.ResolveSelectedException: End Sub
Public Sub RunLegacyProcess(): modLegacy.RunLegacyProcess: End Sub
Public Sub RunOptimisedProcess(): modOptimised.RunOptimisedProcess: End Sub
Public Sub CalculateProcessingTime(): modUtilities.CalculateProcessingTime: End Sub
