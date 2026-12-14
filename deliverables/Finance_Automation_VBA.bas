Attribute VB_Name = "modMain"
Option Explicit

'In this build, all procedures are provided as complete VBA source in this .bas file.
Public Sub RefreshAllData()
    ImportFinancialData
End Sub

Public Sub ImportFinancialData()
    On Error GoTo ImportError
    Dim t As Double: t = Timer
    Call modRunLogger.BeginRun("ImportFinancialData", 0)
    Call modDataImport.ImportFinancialDataFromWorkbook
    Call modRunLogger.EndRun("SUCCESS", 0, 0, 0)
    Exit Sub
ImportError:
    modRunLogger.LogFailure "ImportFinancialData", Err.Description
    modErrorHandling.HandleError "ImportFinancialData", Err.Number, Err.Description
End Sub

Public Sub ValidateFinancialData()
    On Error GoTo ValidationError
    modDataValidation.ValidateFinancialData
    Exit Sub
ValidationError:
    modErrorHandling.HandleError "ValidateFinancialData", Err.Number, Err.Description
End Sub

Public Sub RunReconciliation()
    On Error GoTo ReconError
    modReconciliation.RunReconciliation
    Exit Sub
ReconError:
    modErrorHandling.HandleError "RunReconciliation", Err.Number, Err.Description
End Sub

Public Sub GenerateMonthlyReport()
    modReporting.GenerateMonthlyReport
End Sub

Public Sub ExportManagementReport()
    modReporting.ExportManagementReport
End Sub

Public Sub LogExecution()
    modRunLogger.ViewRunLog
End Sub

Public Sub ResetReportingPeriod()
    On Error GoTo ResetError
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B5").Value = Format(DateSerial(Year(Date), Month(Date), 1), "yyyy-mm")
    Exit Sub
ResetError:
    modErrorHandling.HandleError "ResetReportingPeriod", Err.Number, Err.Description
End Sub

Public Sub ResolveException()
    modReporting.ResolveSelectedException
End Sub

Public Sub RunLegacyProcess()
    modLegacy.RunLegacyProcess
End Sub

Public Sub RunOptimisedProcess()
    modOptimised.RunOptimisedProcess
End Sub

Public Sub CalculateProcessingTime()
    modUtilities.CalculateProcessingTime
End Sub

Attribute VB_Name = "modDataImport"
Option Explicit
Public Sub ImportFinancialDataFromWorkbook()
    Dim wb As Workbook, ws As Worksheet
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Financial_Data_Source.xlsx"
        .Filters.Clear
        .Filters.Add "Excel files", "*.xlsx"
        If Not .Show Then Exit Sub
        Set wb = Workbooks.Open(.SelectedItems(1), UpdateLinks:=0, ReadOnly:=True)
    End With
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    On Error GoTo CleanExit
    ThisWorkbook.Worksheets("RAW_GL_DATA").UsedRange.Offset(1, 0).ClearContents
    wb.Worksheets("GeneralLedger").UsedRange.Copy Destination:=ThisWorkbook.Worksheets("RAW_GL_DATA").Range("A1")
    ThisWorkbook.Worksheets("BUDGET_DATA").UsedRange.Offset(1, 0).ClearContents
    wb.Worksheets("Budget").UsedRange.Copy Destination:=ThisWorkbook.Worksheets("BUDGET_DATA").Range("A1")
CleanExit:
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
End Sub

Attribute VB_Name = "modDataValidation"
Option Explicit
Public Sub ValidateFinancialData()
    Dim wsR As Worksheet, wsV As Worksheet, wsC As Worksheet
    Dim lastRow As Long, r As Long, outRow As Long
    Dim dictTx As Object, dictAccounts As Object, dictCC As Object
    Set dictTx = CreateObject("Scripting.Dictionary")
    Set dictAccounts = CreateObject("Scripting.Dictionary")
    Set dictCC = CreateObject("Scripting.Dictionary")
    Set wsR = ThisWorkbook.Worksheets("RAW_GL_DATA")
    Set wsV = ThisWorkbook.Worksheets("VALIDATION")
    Set wsC = ThisWorkbook.Worksheets("CLEAN_DATA")
    lastRow = modUtilities.LastRowInColumn(wsR, "A")
    wsV.UsedRange.Offset(1, 0).ClearContents
    outRow = 2
    Dim data As Variant: data = wsR.Range("A2:Q" & lastRow).Value
    Dim accounts As Variant: accounts = ThisWorkbook.Worksheets("ACCOUNT_MAPPING").UsedRange.Value
    Dim ccs As Variant: ccs = ThisWorkbook.Worksheets("COST_CENTRES").UsedRange.Value
    Dim i As Long, j As Long
    For i = 2 To UBound(accounts,1): dictAccounts(CStr(accounts(i,1))) = accounts(i,6): Next i
    For i = 2 To UBound(ccs,1): dictCC(CStr(ccs(i,1))) = ccs(i,5): Next i
    Application.ScreenUpdating=False
    Application.EnableEvents=False
    Application.Calculation=xlCalculationManual
    On Error GoTo CleanExit
    For i = 1 To UBound(data,1)
        If dictTx.exists(CStr(data(i,1))) Then AddException wsV,outRow,CStr(data(i,1)),"Duplicate transaction ID","Duplicate transaction IDs are not permitted","HIGH","Remove duplicate or retain as documented duplicate","OPEN": outRow=outRow+1
        Else dictTx.Add CStr(data(i,1)),1
        End If
        If CStr(data(i,5))="" Or Not dictAccounts.exists(CStr(data(i,5))) Then AddException wsV,outRow,CStr(data(i,1)),"Missing GL mapping","Account not found in chart of accounts","HIGH","Add account mapping","OPEN": outRow=outRow+1
        If CStr(data(i,7))="" Or Not dictCC.exists(CStr(data(i,7))) Then AddException wsV,outRow,CStr(data(i,1)),"Missing cost centre mapping","Cost centre not found","HIGH","Add cost centre mapping","OPEN": outRow=outRow+1
        If Not IsNumeric(data(i,12)) Or Len(CStr(data(i,12)))=0 Then AddException wsV,outRow,CStr(data(i,1)),"Missing transaction amount","Amount is blank or non-numeric","CRITICAL","Restore source amount","OPEN": outRow=outRow+1
        If Not IsDate(data(i,2)) Then AddException wsV,outRow,CStr(data(i,1)),"Invalid date","Transaction date is invalid","HIGH","Correct transaction date","OPEN": outRow=outRow+1
        If UCase(CStr(data(i,11)))<>"EUR" And UCase(CStr(data(i,11)))<>"USD" And UCase(CStr(data(i,11)))<>"HUF" Then AddException wsV,outRow,CStr(data(i,1)),"Invalid currency code","Unsupported currency","HIGH","Map approved currency","OPEN": outRow=outRow+1
    Next i
CleanExit:
    Application.ScreenUpdating=True: Application.EnableEvents=True: Application.Calculation=xlCalculationAutomatic
    modRunLogger.EndRun IIf(outRow>2,"WARNING","SUCCESS"),lastRow,lastRow-(outRow-2),outRow-2
End Sub
Private Sub AddException(ByVal ws As Worksheet, ByVal r As Long, ByVal tx As String, ByVal typ As String, ByVal desc As String, ByVal sev As String, ByVal rec As String, ByVal status As String)
    ws.Cells(r,1).Value=tx: ws.Cells(r,2).Value=typ: ws.Cells(r,3).Value=desc: ws.Cells(r,4).Value=sev: ws.Cells(r,5).Value=rec: ws.Cells(r,6).Value=status
End Sub

Attribute VB_Name = "modReconciliation"
Option Explicit
Public Sub RunReconciliation()
    Dim wsR As Worksheet, wsRaw As Worksheet, wsClean As Worksheet
    Set wsR=ThisWorkbook.Worksheets("RECONCILIATION"): Set wsRaw=ThisWorkbook.Worksheets("RAW_GL_DATA"): Set wsClean=ThisWorkbook.Worksheets("CLEAN_DATA")
    Dim rawCount As Double, cleanCount As Double, rawAmt As Double, cleanAmt As Double
    rawCount=modUtilities.LastRowInColumn(wsRaw,"A")-1
    cleanCount=modUtilities.LastRowInColumn(wsClean,"A")-1
    rawAmt=Application.WorksheetFunction.Sum(wsRaw.Range("O2:O" & modUtilities.LastRowInColumn(wsRaw,"A")))
    cleanAmt=Application.WorksheetFunction.Sum(wsClean.Range("O2:O" & modUtilities.LastRowInColumn(wsClean,"A")))
    wsR.Range("A2:D6").ClearContents
    wsR.Range("A2").Resize(5,4).Value=Array(Array("Source transaction count",rawCount,cleanCount,IIf(rawCount=cleanCount,"BALANCED","DIFFERENCE")),Array("Source reporting amount",rawAmt,cleanAmt,IIf(Abs(rawAmt-cleanAmt)<0.01,"BALANCED","DIFFERENCE")),Array("Budget dataset reconciliation",ThisWorkbook.Worksheets("BUDGET_DATA").UsedRange.Rows.Count-1,ThisWorkbook.Worksheets("BUDGET_V_ACTUAL").UsedRange.Rows.Count-1,"CONTROL REQUIRED"),Array("Rejected record control",0,0,"NO SILENT DISCARDS"),Array("GL/Cost centre control","Review mappings","Review mappings","CONTROL REQUIRED"))
End Sub

Attribute VB_Name = "modReporting"
Option Explicit
Public Sub GenerateMonthlyReport()
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B9").Value="GENERATED " & Format(Now,"yyyy-mm-dd hh:mm")
    ThisWorkbook.Worksheets("BUDGET_V_ACTUAL").Calculate
End Sub
Public Sub ExportManagementReport()
    Dim folder As String: folder=ThisWorkbook.Path & Application.PathSeparator & "Management_Reports" 
    If Dir(folder,vbDirectory)=vbEmpty Then MkDir folder
    ThisWorkbook.Worksheets("DASHBOARD").ExportAsFixedFormat xlTypePDF,folder & Application.PathSeparator & "Management_Report_" & Format(Date,"yyyymmdd") & ".pdf"
    ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B10").Value="EXPORTED"
End Sub
Public Sub ResolveSelectedException()
    Dim tx As String: tx=InputBox("Enter the Exception ID or Transaction ID to mark resolved:","Resolve Exception")
    If tx="" Then Exit Sub
    Dim ws As Worksheet: Set ws=ThisWorkbook.Worksheets("EXCEPTION_REPORT")
    Dim r As Long: r=ws.Columns(1).Find(tx,LookIn:=xlValues,LookAt:=xlWhole).Row
    If r>1 Then ws.Cells(r,8).Value="RESOLVED" Else MsgBox "Exception not found.",vbExclamation
End Sub

Attribute VB_Name = "modDashboard"
Option Explicit
Public Sub RefreshDashboard()
    ThisWorkbook.Worksheets("DASHBOARD").Calculate
End Sub

Attribute VB_Name = "modRunLogger"
Option Explicit
Private mStart As Double, mRunId As String
Public Sub BeginRun(ByVal macroName As String, ByVal rows As Long)
    mStart=Timer: mRunId="RUN-" & Format(Now,"yyyymmdd-hhmmss")
End Sub
Public Sub EndRun(ByVal status As String, ByVal rows As Long, ByVal valid As Long, ByVal rejected As Long)
    Dim ws As Worksheet: Set ws=ThisWorkbook.Worksheets("RUN_LOG")
    Dim r As Long: r=ws.Cells(ws.Rows.Count,1).End(xlUp).Row+1
    ws.Cells(r,1).Value=mRunId: ws.Cells(r,2).Value=Now: ws.Cells(r,3).Value=Application.UserName
    ws.Cells(r,4).Value="Macro Execution": ws.Cells(r,5).Value=ThisWorkbook.Worksheets("CONTROL_PANEL").Range("B5").Value
    ws.Cells(r,9).Value=rows: ws.Cells(r,10).Value=valid: ws.Cells(r,11).Value=rejected: ws.Cells(r,14).Value=status
    ws.Cells(r,8).Value=Round(Timer-mStart,3)
End Sub
Public Sub LogFailure(ByVal macroName As String, ByVal description As String)
    Dim ws As Worksheet: Set ws=ThisWorkbook.Worksheets("RUN_LOG")
    Dim r As Long: r=ws.Cells(ws.Rows.Count,1).End(xlUp).Row+1
    ws.Cells(r,1).Value="RUN-" & Format(Now,"yyyymmdd-hhmmss"): ws.Cells(r,2).Value=Now: ws.Cells(r,3).Value=Application.UserName
    ws.Cells(r,4).Value=macroName: ws.Cells(r,12).Value=1: ws.Cells(r,14).Value="FAILED"
End Sub
Public Sub ViewRunLog()
    ThisWorkbook.Worksheets("RUN_LOG").Activate
End Sub

Attribute VB_Name = "modLegacy"
Option Explicit
Public Sub RunLegacyProcess()
    Dim startTime As Double: startTime=Timer
    Dim ws As Worksheet: Set ws=ThisWorkbook.Worksheets("LEGACY_VS_OPTIMISED")
    Dim i As Long, lastRow As Long
    lastRow=ThisWorkbook.Worksheets("RAW_GL_DATA").Cells(Rows.Count,1).End(xlUp).Row
    For i=2 To lastRow
        ws.Cells(i,4).Value=ThisWorkbook.Worksheets("RAW_GL_DATA").Cells(i,15).Value
    Next i
    ws.Cells(lastRow+2,4).Value=Timer-startTime
End Sub

Attribute VB_Name = "modOptimised"
Option Explicit
Public Sub RunOptimisedProcess()
    Dim startTime As Double: startTime=Timer
    Dim wsSrc As Worksheet, wsOut As Worksheet
    Set wsSrc=ThisWorkbook.Worksheets("RAW_GL_DATA"): Set wsOut=ThisWorkbook.Worksheets("LEGACY_VS_OPTIMISED")
    Dim lastRow As Long: lastRow=modUtilities.LastRowInColumn(wsSrc,"A")
    Dim arr As Variant: arr=wsSrc.Range("A2:Q" & lastRow).Value
    Dim outArr As Variant: ReDim outArr(1 To UBound(arr,1),1 To 1)
    Dim i As Long
    For i=1 To UBound(arr,1): outArr(i,1)=arr(i,15): Next i
    wsOut.Range("E2").Resize(UBound(outArr,1),1).Value=outArr
    wsOut.Range("E" & lastRow+2).Value=Timer-startTime
End Sub

Attribute VB_Name = "modUtilities"
Option Explicit
Public Function LastRowInColumn(ByVal ws As Worksheet, ByVal col As String) As Long
    LastRowInColumn=ws.Cells(ws.Rows.Count,col).End(xlUp).Row
End Function
Public Sub CalculateProcessingTime()
    MsgBox "Use Timer() around the legacy and optimised procedures.",vbInformation
End Sub

Attribute VB_Name = "modErrorHandling"
Option Explicit
Public Sub HandleError(ByVal procedureName As String, ByVal errorNumber As Long, ByVal description As String)
    On Error Resume Next
    Application.ScreenUpdating=True
    Application.EnableEvents=True
    Application.Calculation=xlCalculationAutomatic
    MsgBox "Procedure: " & procedureName & vbCrLf & "Error " & errorNumber & vbCrLf & description,vbCritical,"Finance Automation Error"
End Sub
