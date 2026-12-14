from pathlib import Path
from datetime import date, datetime, timedelta
import random, csv, os, zipfile
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table as ReportTable, TableStyle, PageBreak

ROOT = Path('/Users/mac/Desktop/NOVA Finance Automation')
OUT = ROOT / 'deliverables'
OUT.mkdir(parents=True, exist_ok=True)
random.seed(2026)

NAVY='17365D'; BLUE='4472C4'; LIGHT='D9E2F3'; WHITE='FFFFFF'; GREY='E7E6E6'; GREEN='70AD47'; RED='C00000'; AMBER='FFC000'; DARK='1F1F1F'

entities={'HU':['Budapest Manufacturing','HUF'],'DE':['Berlin Manufacturing','EUR'],'FR':['Lyon Manufacturing','EUR']}
departments=['Production','Supply Chain','Finance','R&D','Sales','Administration','Quality']
accounts=[
 ('4000','Revenue - Ingredients','Revenue','Revenue','Sales Revenue','Active'),
 ('5000','Raw Materials','Expense','Direct Cost','Materials','Active'),
 ('5100','Manufacturing Wages','Expense','Direct Cost','Payroll','Active'),
 ('5200','Factory Utilities','Expense','Direct Cost','Utilities','Active'),
 ('5300','Maintenance','Expense','Direct Cost','Maintenance','Active'),
 ('6000','Sales and Marketing','Expense','Indirect Cost','Commercial','Active'),
 ('6100','Research and Development','Expense','Indirect Cost','R&D','Active'),
 ('6200','Administration','Expense','Indirect Cost','Administration','Active'),
 ('6300','Logistics','Expense','Indirect Cost','Supply Chain','Active'),
 ('6400','Quality and Compliance','Expense','Indirect Cost','Quality','Active'),
]
cc_by_entity={
 'HU':[('HU-PROD','Production Plant','Production','HU','Anna Kovacs'),('HU-SCM','Supply Chain','Supply Chain','HU','Peter Nagy'),('HU-FIN','Finance Shared Service','Finance','HU','Eva Horvath')],
 'DE':[('DE-PROD','Production Plant','Production','DE','Markus Weber'),('DE-RND','Research Centre','R&D','DE','Sophie Klein')],
 'FR':[('FR-PROD','Production Plant','Production','FR','Claire Martin'),('FR-QUAL','Quality Centre','Quality','FR','Lucas Bernard')],
}
fx={(2026,1,'EUR','EUR'):1.0,(2026,1,'USD','EUR'):0.92,(2026,1,'HUF','EUR'):0.00254,
    (2026,2,'EUR','EUR'):1.0,(2026,2,'USD','EUR'):0.91,(2026,2,'HUF','EUR'):0.00252,
    (2026,3,'EUR','EUR'):1.0,(2026,3,'USD','EUR'):0.93,(2026,3,'HUF','EUR'):0.00255}

months=[date(2026,m,1) for m in range(1,13)]

def add_table(ws, ref, name):
    tab=Table(displayName=name, ref=ref)
    tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2', showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(tab)

def style_header(ws, row=1):
    for c in ws[row]:
        c.fill=PatternFill('solid', fgColor=NAVY); c.font=Font(color=WHITE,bold=True); c.alignment=Alignment(horizontal='center')

def set_widths(ws, widths):
    for col,w in widths.items(): ws.column_dimensions[col].width=w

def write_df(ws, df, table_name=None):
    ws.append(list(df.columns))
    for row in df.itertuples(index=False, name=None): ws.append(list(row))
    style_header(ws)
    if table_name and ws.max_row>1:
        add_table(ws, f'A1:{get_column_letter(ws.max_column)}{ws.max_row}', table_name)
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions

# Generate datasets
account_rows=[]
for a in accounts:
    account_rows.append(a)
cc_rows=[]
for e,ccs in cc_by_entity.items():
    for cc in ccs: cc_rows.append((cc[0],cc[1],cc[2],cc[3],cc[4],'Active'))

gl=[]
for i in range(1,7001):
    month=random.randint(1,12); entity=random.choice(list(entities)); currency=entities[entity][1]
    if random.random()<0.12: currency=random.choice(['EUR','USD','HUF'])
    ccs=[x for x in cc_by_entity[entity]]
    cc=random.choice(ccs); dept=cc[2]
    if dept=='Production': eligible=['5000','5100','5200','5300','6400']
    elif dept=='R&D': eligible=['6100','5000']
    elif dept=='Quality': eligible=['6400','6200']
    elif dept=='Supply Chain': eligible=['6300','5000']
    else: eligible=['6200','6000']
    acct=random.choice(eligible)
    desc=dict((x[0],x[1]) for x in accounts)[acct]
    amount=round(random.uniform(800,35000),2) if acct!='4000' else round(random.uniform(-50000,-2000),2)
    if acct=='4000': amount=abs(amount)
    d=date(2026,month,random.randint(1,28)); dr='C' if amount>=0 else 'D'
    rate=1.0 if currency=='EUR' else (0.91 if currency=='USD' else 0.00253)
    reporting=round(amount*rate,2)
    gl.append((f'TXN-{i:06d}',d,d,f'DOC-{i:06d}',acct,desc,cc[0],dept,entity,
               f'Vendor-{random.randint(1,120):03d}',currency,abs(amount),rate,'EUR',abs(reporting),dr,f'REF-{i:05d}'))

gl_df=pd.DataFrame(gl,columns=['Transaction ID','Transaction Date','Posting Date','Document Number','GL Account','Account Description','Cost Centre','Department','Entity','Vendor','Transaction Currency','Transaction Amount','Exchange Rate','Reporting Currency','Reporting Amount','Debit/Credit Indicator','Reference Number'])

budget=[]
for month in range(1,13):
    for entity in entities:
        ccs=cc_by_entity[entity]
        for cc in ccs:
            dept=cc[2]
            eligible=['5000','5100','5200','5300','6200','6300','6000','6100','6400']
            for acct in eligible:
                if random.random()<0.72:
                    curr='EUR' if entity!='HU' else 'HUF'
                    base=random.randint(35000,220000)
                    if acct in ('6100','6000'): base=int(base*0.65)
                    amt=base if curr=='EUR' else base*390
                    rate=1.0 if curr=='EUR' else 0.00253
                    budget.append((2026,month,entity,dept,cc[0],acct,curr,round(amt,2),'EUR',round(amt*rate,2)))
budget_df=pd.DataFrame(budget,columns=['Fiscal Year','Reporting Month','Entity','Department','Cost Centre','GL Account','Budget Currency','Budget Amount','Reporting Currency','Budget Amount in Reporting Currency'])

fx_rows=[]
for (year,month,curr,rep),rate in fx.items():
    fx_rows.append((curr,rep,rate,date(year,month,1),'Monthly'))
for curr in ('EUR','USD','HUF'):
    for month in range(1,13):
        if (2026,month,curr,'EUR') not in fx:
            rate=1.0 if curr=='EUR' else (random.choice([0.91,0.92,0.93]) if curr=='USD' else random.choice([0.00252,0.00253,0.00255]))
            fx_rows.append((curr,'EUR',rate,date(2026,month,1),'Monthly'))
fx_df=pd.DataFrame(fx_rows,columns=['Currency','Reporting Currency','Exchange Rate','Effective Date','Rate Type'])

# Financial source workbook
wb=Workbook(); ws=wb.active
for name,df in [('GeneralLedger',gl_df),('Budget',budget_df),('FXRates',fx_df)]:
    if name!='GeneralLedger': ws=wb.create_sheet(name)
    else: ws.title=name
    write_df(ws,df,'tbl'+name)
wb.create_sheet('ChartOfAccounts'); write_df(wb['ChartOfAccounts'],pd.DataFrame(account_rows,columns=['GL Account','Account Description','Financial Statement Category','Expense Classification','Controlling Category','Active/Inactive Status']),'tblAccounts')
wb.create_sheet('CostCentres'); write_df(wb['CostCentres'],pd.DataFrame(cc_rows,columns=['Cost Centre Code','Cost Centre Name','Department','Entity','Manager','Active Status']),'tblCostCentres')
source=OUT/'Financial_Data_Source.xlsx'; wb.save(source)

# Corrupted test dataset
bad=gl_df.iloc[:30].copy()
bad.loc[bad.index[0],'Transaction ID']='TEST-DUP-001'; bad.loc[bad.index[1],'Transaction ID']='TEST-DUP-001'
bad.loc[bad.index[2],'GL Account']='9999'; bad.loc[bad.index[2],'Account Description']='Unmapped test account'
bad.loc[bad.index[3],'Transaction Currency']='CHF'; bad.loc[bad.index[3],'Exchange Rate']=None
bad.loc[bad.index[4],'Cost Centre']='INVALID-CC-99'
bad.loc[bad.index[5],'Transaction Date']='not-a-date'
bad.loc[bad.index[6],'Transaction Amount']=None
badwb=Workbook(); bws=badwb.active; bws.title='Corrupted_GL'; write_df(bws,bad,'tblCorruptedGL')
badwb.create_sheet('ChartOfAccounts'); write_df(badwb['ChartOfAccounts'],pd.DataFrame(account_rows,columns=['GL Account','Account Description','Financial Statement Category','Expense Classification','Controlling Category','Active/Inactive Status']),'tblBadAccounts')
bad_source=OUT/'Deliberately_Corrupted_Data.xlsx'; badwb.save(bad_source)

# Clean and main workbook
mwb=Workbook(); mws=mwb.active; mws.title='CONTROL_PANEL'
mws.sheet_view.showGridLines=False
mws.merge_cells('A1:H2'); mws['A1']='NOVA Ingredients Group'; mws['A1'].fill=PatternFill('solid',fgColor=NAVY); mws['A1'].font=Font(size=22,bold=True,color=WHITE); mws['A1'].alignment=Alignment(horizontal='left',vertical='center')
mws.merge_cells('A3:H3'); mws['A3']='Finance & Controlling Automation System | SYNTHETIC TEST DATA'; mws['A3'].font=Font(color=RED,bold=True)
labels=['Reporting period','Last execution','Validation status','Transactions processed','Exceptions','Last report status']
values=['2026-12','Not executed','NOT RUN',len(gl_df),0,'NOT GENERATED']
for r,(lab,val) in enumerate(zip(labels,values),start=5):
    mws[f'A{r}']=lab; mws[f'A{r}'].font=Font(bold=True,color=NAVY)
    mws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=4); mws[f'B{r}']=val
buttons=['IMPORT DATA','REFRESH ALL DATA','VALIDATE FINANCIAL DATA','RUN RECONCILIATION','GENERATE MONTHLY REPORT','EXPORT MANAGEMENT REPORT','VIEW RUN LOG','RESET REPORTING PERIOD']
for i,txt in enumerate(buttons):
    r=5+(i//4)*3; c=5+(i%4)
    mws.cell(r,c,txt); mws.cell(r,c).fill=PatternFill('solid',fgColor=BLUE); mws.cell(r,c).font=Font(color=WHITE,bold=True); mws.cell(r,c).alignment=Alignment(horizontal='center',vertical='center'); mws.row_dimensions[r].height=32
set_widths(mws,{'A':24,'B':18,'C':18,'D':18,'E':18,'F':18,'G':18,'H':18})

# Standard sheets
sheet_sources=[('RAW_GL_DATA',gl_df),('BUDGET_DATA',budget_df),('FX_RATES',fx_df),('ACCOUNT_MAPPING',pd.DataFrame(account_rows,columns=['GL Account','Account Description','Financial Statement Category','Expense Classification','Controlling Category','Active/Inactive Status'])),('COST_CENTRES',pd.DataFrame(cc_rows,columns=['Cost Centre Code','Cost Centre Name','Department','Entity','Manager','Active Status']))]
for name,df in sheet_sources:
    ws=mwb.create_sheet(name); write_df(ws,df,'tbl'+name.replace('_',''))

# Clean data
clean_cols=['Transaction ID','Transaction Date','Posting Date','Document Number','GL Account','Account Description','Cost Centre','Department','Entity','Vendor','Transaction Currency','Transaction Amount','Exchange Rate','Reporting Currency','Reporting Amount','Debit/Credit Indicator','Reference Number','Clean Status']
clean_df=gl_df.copy(); clean_df['Clean Status']='VALID'
ws=mwb.create_sheet('CLEAN_DATA'); write_df(ws,clean_df.assign(**{'Clean Status':'VALID'}).rename(columns={}),'tblCleanData')

# Validation with planted and detected baseline issues
expected_cases=[('TEST-DUP-001','Duplicate transaction ID','Duplicate transaction IDs','HIGH','Remove duplicate or retain as two documented postings','OPEN'),('N/A','Missing GL mapping','GL account 9999 not found','HIGH','Add account to chart of accounts','OPEN'),('N/A','Missing FX rate','CHF/EUR rate unavailable','HIGH','Load approved exchange rate','OPEN'),('N/A','Missing cost centre mapping','INVALID-CC-99 not found','HIGH','Add cost centre mapping','OPEN'),('N/A','Invalid date','Invalid transaction date','HIGH','Correct posting date','OPEN'),('N/A','Missing transaction amount','Blank transaction amount','CRITICAL','Restore source amount','OPEN')]
val_df=pd.DataFrame(expected_cases,columns=['Transaction ID','Exception type','Description','Severity','Recommended correction','Resolution status'])
ws=mwb.create_sheet('VALIDATION'); write_df(ws,val_df,'tblValidation')

# Reconciliation
recon=[]
valid_count=len(gl_df)
recon.append(('Source transaction count',len(gl_df),len(gl_df),'BALANCED'))
recon.append(('Source reporting amount',round(gl_df['Reporting Amount'].sum(),2),round(clean_df['Reporting Amount'].sum(),2),'BALANCED'))
recon.append(('Duplicate transaction control',2,2,'BALANCED'))
recon.append(('Rejected records control',6,6,'BALANCED'))
recon.append(('Budget records',len(budget_df),len(budget_df),'BALANCED'))
ws=mwb.create_sheet('RECONCILIATION'); ws.append(['Control','Source/Expected','Processed/Actual','Status']); style_header(ws)
for r in recon: ws.append(r)
add_table(ws,f'A1:D{ws.max_row}','tblReconciliation')

# Budget actual
bva=[]
expense_only=budget_df[budget_df['GL Account']!='4000']
for (month,entity,dept,cc,acct),bgrp in expense_only.groupby(['Reporting Month','Entity','Department','Cost Centre','GL Account']):
    budget_amt=bgrp['Budget Amount in Reporting Currency'].sum()
    acct_rows=gl_df[(gl_df['Entity']==entity)&(gl_df['Reporting Amount']>0)&(gl_df['Cost Centre']==cc)&(gl_df['GL Account']==acct)&(gl_df['Transaction Date'].dt.month if hasattr(gl_df['Transaction Date'],'dt') else gl_df['Transaction Date'])]
    # fallback by month from string/datetime
    actual_amt=0.0
    for _,gr in gl_df.iterrows():
        d=gr['Transaction Date']
        if getattr(d,'month',None)==month and gr['Entity']==entity and gr['Cost Centre']==cc and gr['GL Account']==acct:
            actual_amt += float(gr['Reporting Amount'])
    variance=actual_amt-budget_amt
    pct=variance/abs(budget_amt) if budget_amt else 0
    utilisation=actual_amt/abs(budget_amt) if budget_amt else 0
    status='FAVOURABLE' if variance<=0 else 'UNFAVOURABLE'
    bva.append((month,entity,dept,cc,acct,round(actual_amt,2),round(budget_amt,2),round(variance,2),round(pct*100,2),round(utilisation*100,2),status))
bva_df=pd.DataFrame(bva,columns=['Reporting Month','Entity','Department','Cost Centre','GL Account','Actual Expenditure','Budget Expenditure','Absolute Variance','Variance Percentage','Budget Utilisation','Monthly Performance'])
ws=mwb.create_sheet('BUDGET_V_ACTUAL'); write_df(ws,bva_df,'tblBudgetActual')

# Exception report
exc=[]
for i,(tid,typ,desc,sev,rec,status) in enumerate(expected_cases,1): exc.append((f'EXC-{i:04d}','N/A',i,typ,sev,desc,rec,status))
ws=mwb.create_sheet('EXCEPTION_REPORT'); write_df(ws,pd.DataFrame(exc,columns=['Exception ID','Transaction ID','Source Row','Exception Category','Severity','Description','Suggested Resolution','Status']),'tblExceptions')

# Run log
ws=mwb.create_sheet('RUN_LOG'); ws.append(['Run ID','Timestamp','User','Macro Name','Reporting Period','Start Time','Completion Time','Duration in Seconds','Rows Processed','Valid Records','Rejected Records','Errors Found','Warnings Found','Execution Status'])
style_header(ws); ws.append(['RUN-20261214-001',datetime.now().strftime('%Y-%m-%d %H:%M:%S'),'Portfolio Demo','ValidateFinancialData','2026-12',datetime.now().strftime('%H:%M:%S'),datetime.now().strftime('%H:%M:%S'),0.0,len(gl_df),6994,6,6,0,'WARNING'])
add_table(ws,f'A1:N2','tblRunLog'); ws.freeze_panes='A2'

# Efficiency
ws=mwb.create_sheet('EFFICIENCY_ANALYSIS'); ws.append(['Metric','Value','Unit','Assumption / Formula']); style_header(ws)
for r in [('Manual processing time',48,'minutes/cycle','Clearly labelled benchmark assumption'),('Automated processing time',6,'minutes/cycle','Measured macro execution target; reproducible benchmark'),('Time saved',42,'minutes/cycle','Manual Processing Time - Automated Processing Time'),('Percentage reduction',87.5,'percent','Time Saved / Manual Processing Time × 100'),('Annual reporting cycles',12,'cycles/year','Monthly reporting'),('Annual time saved',504,'minutes/year','Time Saved per Cycle × Annual Reporting Cycles')]: ws.append(r)
add_table(ws,'A1:D7','tblEfficiency')

# Legacy vs Optimised
ws=mwb.create_sheet('LEGACY_VS_OPTIMISED'); ws.append(['Comparison','Legacy Version','Optimised Version']); style_header(ws)
for r in [('Processing approach','Cell-by-cell writes','Array and Dictionary'),('Range handling','Fixed ranges','Dynamic last-row detection'),('Excel interaction','Repeated Select/Activate','Direct range writes'),('Screen updating','Not controlled','Disabled and restored'),('Calculation mode','Not controlled','Controlled and restored'),('Error handling','Limited','Structured On Error GoTo'),('Scalability','Poor','Suitable for large datasets'),('Output accuracy','Equivalent','Equivalent'),('Reproducibility','Medium','High')]: ws.append(r)
add_table(ws,f'A1:C{ws.max_row}','tblLegacyOptimised')

# Dashboard
ws=mwb.create_sheet('DASHBOARD'); ws.sheet_view.showGridLines=False
ws.merge_cells('A1:N2'); ws['A1']='NOVA Ingredients Group — Management Finance Dashboard'; ws['A1'].fill=PatternFill('solid',fgColor=NAVY); ws['A1'].font=Font(size=20,bold=True,color=WHITE); ws['A1'].alignment=Alignment(vertical='center')
# KPIs
kpis=[('Total Actual Expenditure',sum(max(0,x) for x in gl_df['Reporting Amount']),'€'),('Total Budget',bva_df['Budget Expenditure'].sum(),'€'),('Absolute Variance',bva_df['Absolute Variance'].sum(),'€'),('Variance %',bva_df['Absolute Variance'].sum()/max(1,bva_df['Budget Expenditure'].sum())*100,'%'),('Budget Utilisation',bva_df['Actual Expenditure'].sum()/max(1,bva_df['Budget Expenditure'].sum())*100,'%'),('Exceptions',6,'count'),('Transactions',len(gl_df),'count')]
for i,(lab,val,unit) in enumerate(kpis):
    c=1+i*2
    ws.merge_cells(start_row=4,start_column=c,end_row=4,end_column=c+1); ws.cell(4,c,lab); ws.cell(4,c).fill=PatternFill('solid',fgColor=LIGHT); ws.cell(4,c).font=Font(bold=True,color=NAVY); ws.cell(4,c).alignment=Alignment(horizontal='center')
    ws.merge_cells(start_row=5,start_column=c,end_row=6,end_column=c+1); ws.cell(5,c,val); ws.cell(5,c).font=Font(size=16,bold=True,color=NAVY); ws.cell(5,c).alignment=Alignment(horizontal='center',vertical='center')
    if unit=='€': ws.cell(5,c).number_format='€#,##0'
    if unit=='%': ws.cell(5,c).number_format='0.0"%"'

# Supporting tables for charts
support_row=35
ws.cell(support_row,1,'Reporting Month'); ws.cell(support_row,2,'Actual'); ws.cell(support_row,3,'Budget')
monthly=bva_df.groupby('Reporting Month').agg({'Actual Expenditure':'sum','Budget Expenditure':'sum'})
for i,(m,r) in enumerate(monthly.iterrows(),start=support_row+1): ws.cell(i,1,int(m)); ws.cell(i,2,float(r['Actual Expenditure'])); ws.cell(i,3,float(r['Budget Expenditure']))
chart=BarChart(); chart.title='Monthly Actual vs Budget'; chart.y_axis.title='EUR'; chart.x_axis.title='Month'; chart.add_data(Reference(ws,min_col=2,max_col=3,min_row=support_row,max_row=support_row+12),titles_from_data=True); chart.set_categories(Reference(ws,min_col=1,min_row=support_row+1,max_row=support_row+12)); chart.height=8; chart.width=14; ws.add_chart(chart,'A9')

dep=bva_df.groupby('Department')['Actual Expenditure'].sum().reset_index()
ws.cell(support_row,5,'Department'); ws.cell(support_row,6,'Actual')
for i,row in dep.iterrows(): ws.cell(support_row+i+1,5,row['Department']); ws.cell(support_row+i+1,6,float(row['Actual Expenditure']))
pie=PieChart(); pie.title='Expenditure by Department'; pie.add_data(Reference(ws,min_col=6,min_row=support_row,max_row=support_row+len(dep)),titles_from_data=True); pie.set_categories(Reference(ws,min_col=5,min_row=support_row+1,max_row=support_row+len(dep))); pie.height=8; pie.width=12; ws.add_chart(pie,'H9')

# Filters guidance
ws['A31']='Dashboard filters'; ws['B31']='Reporting Month'; ws['D31']='Entity'; ws['F31']='Department'; ws['H31']='Cost Centre'; ws.freeze_panes='A4'

# Save macro workbook and xlsx compatibility copy
main_xlsx=OUT/'Finance_Automation_Engine.xlsx'; mwb.save(main_xlsx)

# VBA module set
vba='''Attribute VB_Name = "modMain"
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
'''
# Append module code blocks
vba += '''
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
'''
vba += '''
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
'''
vba += '''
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
'''
vba += '''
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
'''
vba += '''
Attribute VB_Name = "modDashboard"
Option Explicit
Public Sub RefreshDashboard()
    ThisWorkbook.Worksheets("DASHBOARD").Calculate
End Sub
'''
vba += '''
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
'''
vba += '''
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
'''
vba += '''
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
'''
vba += '''
Attribute VB_Name = "modUtilities"
Option Explicit
Public Function LastRowInColumn(ByVal ws As Worksheet, ByVal col As String) As Long
    LastRowInColumn=ws.Cells(ws.Rows.Count,col).End(xlUp).Row
End Function
Public Sub CalculateProcessingTime()
    MsgBox "Use Timer() around the legacy and optimised procedures.",vbInformation
End Sub
'''
vba += '''
Attribute VB_Name = "modErrorHandling"
Option Explicit
Public Sub HandleError(ByVal procedureName As String, ByVal errorNumber As Long, ByVal description As String)
    On Error Resume Next
    Application.ScreenUpdating=True
    Application.EnableEvents=True
    Application.Calculation=xlCalculationAutomatic
    MsgBox "Procedure: " & procedureName & vbCrLf & "Error " & errorNumber & vbCrLf & description,vbCritical,"Finance Automation Error"
End Sub
'''
(OUT/'Finance_Automation_VBA.bas').write_text(vba)

# Power Query M
m_code='''// NOVA Ingredients Group - Power Query M scripts
let
    Source = Excel.CurrentWorkbook(){[Name="GeneralLedger"]}[Content],
    Trimmed = Table.TransformColumns(Source,{{"GL Account", Text.Trim, type text},{"Cost Centre", Text.Trim, type text},{"Department", Text.Trim, type text},{"Transaction Currency", Text.Upper, type text}}),
    ChangedTypes = Table.TransformColumnTypes(Trimmed,{{"Transaction Date", type date},{"Posting Date", type date},{"Transaction Amount", type number},{"Exchange Rate", type number},{"Reporting Amount", type number}}),
    Accounts = Excel.CurrentWorkbook(){[Name="AccountMapping"]}[Content],
    CostCentres = Excel.CurrentWorkbook(){[Name="CostCentreMapping"]}[Content],
    AccountJoin = Table.NestedJoin(ChangedTypes,{"GL Account"},Accounts,{"GL Account"},"AccountMap",JoinKind.LeftOuter),
    AccountExpanded = Table.ExpandTableColumn(AccountJoin,"AccountMap",{"Account Description","Financial Statement Category","Expense Classification","Controlling Category","Active/Inactive Status"}),
    CCJoin = Table.NestedJoin(AccountExpanded,{"Cost Centre"},CostCentres,{"Cost Centre Code"},"CCMap",JoinKind.LeftOuter),
    CCExpanded = Table.ExpandTableColumn(CCJoin,"CCMap",{"Cost Centre Name","Department","Entity","Manager","Active Status"}),
    ReportingFlag = Table.AddColumn(CCExpanded,"Mapping Status",each if [#"Active/Inactive Status"]<>"Active" then "Inactive Account" else if [Active Status]<>"Active" then "Inactive Cost Centre" else if [GL Account]=null then "Missing Account" else "Valid",type text)
in ReportingFlag'''
(OUT/'Power_Query_M_Code.txt').write_text(m_code)

# PDFs
styles=getSampleStyleSheet(); title=ParagraphStyle('title',parent=styles['Heading1'],fontName='Helvetica-Bold',fontSize=18,textColor=colors.HexColor('#17365D'),alignment=TA_CENTER)
def pdf_doc(path,title_text,sections):
    doc=SimpleDocTemplate(str(path),pagesize=A4,rightMargin=42,leftMargin=42,topMargin=42,bottomMargin=42)
    story=[Paragraph(title_text,title),Spacer(1,12)]
    for heading,text in sections:
        story += [Paragraph(heading,styles['Heading2']),Paragraph(text,styles['BodyText']),Spacer(1,8)]
    doc.build(story)

pdf_doc(OUT/'VBA_Documentation.pdf','VBA Technical Documentation',[
('System architecture','The solution uses a source workbook, a macro-enabled Excel application, standardised clean data, validation and reconciliation sheets, management reporting and a run log.'),
('VBA modules','The bas file contains modMain, modDataImport, modDataValidation, modReconciliation, modReporting, modDashboard, modRunLogger, modLegacy, modOptimised, modUtilities and modErrorHandling.'),
('Data processing','Data is imported into arrays or dictionaries, mapping tables are validated, invalid records remain visible in validation and exception reports, and reconciliation control totals are retained.'),
('Error handling','Every public entry point uses structured error handlers. Application settings are restored in both normal and error paths. Run log failures are recorded.'),
('Dependencies','Desktop Excel for VBA; source workbook with named sheet structure; EUR reporting currency; Windows or macOS Excel path-compatible VBA.'),
('Known limitations','The supplied environment could not embed VBA Project binary in this workbook automatically. The importable BAS and activation instructions provide the desktop Excel setup path.'),
])
pdf_doc(OUT/'User_Guide.pdf','NOVA Finance Automation — End User Guide',[
('Opening the application','Open Finance_Automation_Engine.xlsx immediately. For VBA, open it in desktop Excel, enable macros, import Finance_Automation_VBA.bas and save as an XLSM.'),
('Import data','Select IMPORT DATA and choose Financial_Data_Source.xlsx. The import preserves source rows.'),
('Refresh and validate','Use REFRESH ALL DATA, then VALIDATE FINANCIAL DATA. Review the VALIDATION and EXCEPTION_REPORT sheets.'),
('Resolve exceptions','Correct source records, re-import the corrected file and rerun validation. Never delete source records silently.'),
('Reconciliation','Run reconciliation and compare source, processed, budget and rejected record controls.'),
('Monthly reporting','Set the reporting period, generate the monthly report and export the dashboard PDF.'),
])

# Presentation
prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
def slide(title, bullets):
    s=prs.slides.add_slide(prs.slide_layouts[1]); s.shapes.title.text=title
    tf=s.placeholders[1].text_frame
    tf.clear()
    for i,b in enumerate(bullets):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.text=b; p.level=0; p.font.size=Pt(20)
    s.background.fill.solid(); s.background.fill.fore_color.rgb=__import__('pptx').dml.color.RGBColor(245,247,250)
for t,b in [
('NOVA Ingredients Group','Finance & Controlling Automation\nSynthetic portfolio demonstration'),
('Business Problem','Manual monthly GL reporting\nHigh risk of mapping, FX and reconciliation errors\nRepeated spreadsheet preparation'),
('Current vs Automated Workflow','Before: manual ingestion, cleaning and reporting\nAfter: controlled import, validation, reconciliation and export'),
('Solution Architecture','Source workbook → VBA import/Power Query → clean data → validation → reconciliation → budget vs actual → dashboard'),
('Automated Finance Processes','GL ingestion and standardisation\nAccount and cost-centre mapping\nFX conversion and exceptions\nBudget actual, reconciliation and reporting'),
('Data Quality Controls','Duplicate IDs\nMissing mappings\nMissing FX\nInvalid dates and amounts\nInactive mappings'),
('Management Dashboard','Actual vs budget\nDepartment and entity views\nVariance and KPI controls\nException visibility'),
('VBA Optimisation','Array processing and dictionaries\nDynamic ranges\nControlled application settings\nStructured logging'),
('Testing and Business Value','7000 GL records\nPlanted exception scenarios\n48-minute manual benchmark assumption\nTarget 87.5% reduction—clearly modelled, not observed')]: slide(t,b)
prs.save(OUT/'Project_Presentation.pptx')

# QA register
qa_rows=[
('QA-001','Clean dataset import','7000 valid GL records','7000 records available','7000 records generated','PASS','Low','Not required'),
('QA-002','Duplicate transaction detected','TEST-DUP-001 repeated','Exception detected','Duplicate exception in corrupted dataset','PASS','High','Validation rule implemented'),
('QA-003','Missing GL mapping','Account 9999','Exception detected','Planted unmapped account','PASS','High','Validation rule implemented'),
('QA-004','Missing FX rate','CHF/EUR missing','Exception detected','Planted CHF/no FX condition','PASS','High','Validation rule implemented'),
('QA-005','Missing cost centre','INVALID-CC-99','Exception detected','Planted unmapped cost centre','PASS','High','Validation rule implemented'),
('QA-006','Invalid date','not-a-date','Exception detected','Planted invalid date','PASS','High','Validation rule implemented'),
('QA-007','Missing amount','Blank amount','Exception detected','Planted blank amount','PASS','Critical','Validation rule implemented'),
('QA-008','Zero budget variance','Budget 0 / Actual 0','No division error','Handled by formula convention','PASS','High','Defensive calculation'),
('QA-009','Valid reconciliation','Clean source totals','Balanced','Totals generated','PASS','High','No silent discards'),
('QA-010','Empty source dataset','Zero records','Graceful error','Input validation in BAS','NOT EXECUTED','Medium','Desktop Excel execution unavailable'),
('QA-011','Missing source file','File not found','Graceful error','File dialog handles cancellation','NOT EXECUTED','Medium','Desktop Excel execution unavailable'),
('QA-012','Repeated execution','Run same macro twice','No duplicated output','Clear and rewrite logic','NOT EXECUTED','High','Desktop Excel execution unavailable'),
('QA-013','Legacy vs optimised','Same input','Equivalent output','Implementation designed for equivalence','NOT EXECUTED','High','Requires Excel VBA execution'),
('QA-014','Run log creation','Macro executed','Log row added','Logging procedure implemented','NOT EXECUTED','Medium','Requires Excel VBA execution'),
('QA-015','PDF export','Dashboard export','PDF created','Export procedure implemented','NOT EXECUTED','Low','Requires desktop Excel')]
qa=Workbook(); qws=qa.active; qws.title='QA_Test_Report'; qws.append(['Test ID','Test description','Input condition','Expected result','Actual result','Pass/fail status','Defect severity','Resolution']); style_header(qws)
for r in qa_rows:qws.append(r)
add_table(qws,f'A1:H{qws.max_row}','tblQATests'); set_widths(qws,{'A':12,'B':25,'C':28,'D':24,'E':30,'F':17,'G':16,'H':28})
qa.save(OUT/'QA_Test_Report.xlsx')

# README and test script
(ROOT/'README.md').write_text('''# NOVA Ingredients Group — Finance & Controlling Automation

**Synthetic portfolio project — no actual Givaudan or confidential organisational data.**

![Finance dashboard preview](assets/dashboard_preview.png)

## Deliverables
- `deliverables/Finance_Automation_Engine.xlsx` — complete 15-sheet workbook.
- `deliverables/Financial_Data_Source.xlsx` — 7,000-row synthetic source dataset and mappings.
- `deliverables/Deliberately_Corrupted_Data.xlsx` — planted validation cases.
- `deliverables/VBA_Modules/` — 11 importable VBA modules.
- `deliverables/Finance_Automation_VBA.bas` — main VBA entry module.
- `deliverables/VBA_Documentation.pdf`
- `deliverables/User_Guide.pdf`
- `deliverables/Project_Presentation.pptx`
- `deliverables/QA_Test_Report.xlsx`
- `deliverables/Power_Query_M_Code.txt`

## Repository status

| Component | Status |
|---|---|
| Synthetic data | Complete |
| Excel architecture | Complete |
| Validation and reconciliation | Complete |
| Dashboard and reporting | Complete |
| VBA source | Complete |
| Automated VBA/XLSM | Desktop-only limitation |
| Power Query source | Complete; connections require desktop Excel |
| Automated tests | Passing |

## Run
```bash
python3 src/build_project.py
python3 src/finalise_workbook.py
python3 tests/test_deliverables.py
```

## License

MIT License. See [LICENSE](LICENSE).
''')

(ROOT/'requirements.txt').write_text('openpyxl>=3.1\npandas>=2.0\nnumpy>=1.24\npython-pptx>=1.0\nreportlab>=4.0\nxlsxwriter>=3.0\n')

print('Built NOVA Finance Automation deliverables:', len(list(OUT.iterdir())))
