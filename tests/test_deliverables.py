from pathlib import Path
from openpyxl import load_workbook

ROOT=Path('/Users/mac/Desktop/NOVA Finance Automation')
OUT=ROOT/'deliverables'

def test_required_files():
    required=['Financial_Data_Source.xlsx','Deliberately_Corrupted_Data.xlsx','Finance_Automation_Engine.xlsx','Finance_Automation_VBA.bas','VBA_Documentation.pdf','User_Guide.pdf','Project_Presentation.pptx','QA_Test_Report.xlsx','Power_Query_M_Code.txt']
    missing=[name for name in required if not (OUT/name).exists()]
    assert not missing, f'Missing: {missing}'

def test_gl_volume_and_source_integrity():
    wb=load_workbook(OUT/'Financial_Data_Source.xlsx',read_only=True,data_only=True)
    ws=wb['GeneralLedger']
    assert ws.max_row>=7001
    headers=[c.value for c in ws[1]]
    assert 'Transaction ID' in headers and 'Reporting Amount' in headers


def test_corrupted_dataset_cases():
    wb=load_workbook(OUT/'Deliberately_Corrupted_Data.xlsx',read_only=True,data_only=True)
    ws=wb['Corrupted_GL']
    values=list(ws.values)
    assert any('TEST-DUP-001' in row for row in values)
    assert any(row[4]=='9999' for row in values)
    assert any(row[10]=='CHF' for row in values)
    assert any(row[6]=='INVALID-CC-99' for row in values)


def test_main_workbook_architecture():
    wb=load_workbook(OUT/'Finance_Automation_Engine.xlsx',read_only=True,data_only=False)
    expected=['CONTROL_PANEL','RAW_GL_DATA','BUDGET_DATA','FX_RATES','ACCOUNT_MAPPING','COST_CENTRES','CLEAN_DATA','VALIDATION','RECONCILIATION','BUDGET_V_ACTUAL','DASHBOARD','EXCEPTION_REPORT','RUN_LOG','EFFICIENCY_ANALYSIS','LEGACY_VS_OPTIMISED']
    missing=[n for n in expected if n not in wb.sheetnames]
    assert not missing, f'Missing sheets: {missing}'


def test_vba_module_coverage():
    modules=['modMain','modDataImport','modDataValidation','modReconciliation','modReporting','modDashboard','modRunLogger','modLegacy','modOptimised','modUtilities','modErrorHandling']
    folder=OUT/'VBA_Modules'
    missing=[name for name in modules if not (folder/f'{name}.bas').exists()]
    assert not missing, f'Missing VBA modules: {missing}'


def test_budget_zero_situation_documented():
    text=(ROOT/'src'/'build_project.py').read_text()
    assert 'if budget_amt else' in text

if __name__=='__main__':
    tests=[test_required_files,test_gl_volume_and_source_integrity,test_corrupted_dataset_cases,test_main_workbook_architecture,test_vba_module_coverage,test_budget_zero_situation_documented]
    for test in tests:
        test(); print('PASS',test.__name__)
