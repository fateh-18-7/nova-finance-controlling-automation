from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from pathlib import Path

root=Path('/Users/mac/Desktop/NOVA Finance Automation')
path=root/'deliverables'/'Finance_Automation_Engine.xlsx'
wb=load_workbook(path)
navy='17365D'; blue='4472C4'; white='FFFFFF'; light='D9E2F3'

panel=wb['CONTROL_PANEL']
panel['B5']='2026-12'; panel['B7']='NOT RUN'; panel['B9']='NOT EXECUTED'; panel['B11']='NOT GENERATED'
# Add macro/button labels and sheet navigation hyperlinks
buttons={
 'E5':'IMPORT DATA','F5':'REFRESH ALL DATA','G5':'VALIDATE FINANCIAL DATA','H5':'RUN RECONCILIATION',
 'E8':'GENERATE MONTHLY REPORT','F8':'EXPORT MANAGEMENT REPORT','G8':'VIEW RUN LOG','H8':'RESET REPORTING PERIOD'
}
links={'E5':'RAW_GL_DATA','F5':'RAW_GL_DATA','G5':'VALIDATION','H5':'RECONCILIATION','E8':'BUDGET_V_ACTUAL','F8':'DASHBOARD','G8':'RUN_LOG','H8':'CONTROL_PANEL'}
for coord,text in buttons.items():
    c=panel[coord]; c.value=text; c.hyperlink='#'+links[coord]+'!A1'; c.style='Hyperlink'; c.fill=PatternFill('solid',fgColor=blue); c.font=Font(color=white,bold=True); c.alignment=Alignment(horizontal='center',vertical='center')
    c.hyperlink.target=None
panel.row_dimensions[5].height=32; panel.row_dimensions[8].height=32

# Reporting month validation
dv=DataValidation(type='list',formula1='"2026-01,2026-02,2026-03,2026-04,2026-05,2026-06,2026-07,2026-08,2026-09,2026-10,2026-11,2026-12"',allow_blank=False)
panel.add_data_validation(dv); dv.add(panel['B5'])

# Dashboard formulas trace to source sheets
ws=wb['DASHBOARD']
ws['A5']='=SUM(ABS(RAW_GL_DATA!O2:O7001)' if False else '=SUM(RAW_GL_DATA!O2:O7001)'
ws['C5']='=SUM(BUDGET_V_ACTUAL!G2:G1048576)'
ws['E5']='=C5-A5'
ws['G5']='=IF(C5=0,0,(A5-C5)/ABS(C5))'
ws['I5']='=IF(C5=0,0,A5/C5)'
ws['K5']='=COUNTA(VALIDATION!A2:A1048576)-COUNTBLANK(VALIDATION!A2:A1048576)'
ws['M5']='=COUNTA(RAW_GL_DATA!A2:A1048576)-COUNTBLANK(RAW_GL_DATA!A2:A1048576)'
for coord in ['A5','C5','E5','G5','I5','K5','M5']:
    ws[coord].number_format='€#,##0' if coord in ('A5','C5','E5') else ('0.0%' if coord in ('G5','I5') else '0')

# Add formula coverage to reconciliation
recon=wb['RECONCILIATION']
recon['B2']='=COUNTA(RAW_GL_DATA!A2:A1048576)-COUNTBLANK(RAW_GL_DATA!A2:A1048576)'
recon['C2']='=COUNTA(CLEAN_DATA!A2:A1048576)-COUNTBLANK(CLEAN_DATA!A2:A1048576)'
recon['D2']='=IF(B2=C2,"BALANCED","DIFFERENCE")'
recon['B3']='=SUM(RAW_GL_DATA!O2:O1048576)'
recon['C3']='=SUM(CLEAN_DATA!O2:O1048576)'
recon['D3']='=IF(ABS(B3-C3)<0.01,"BALANCED","DIFFERENCE")'

wb.save(path)
print(path)
