# NOVA Finance Automation — Final Build Report

## Completed deliverables
- 7,000-row synthetic general ledger
- Complete 15-sheet Excel workbook
- Synthetic budgets, FX, account and cost-centre mappings
- Corrupted test dataset with known exceptions
- 11 VBA module source files
- Validation, reconciliation, dashboard and reporting structures
- Technical and end-user PDFs
- 9-slide presentation
- Power Query M script
- QA test register and automated test suite

## Scope decision
Automated creation and embedding of `.xlsm` VBA binary projects was deliberately dropped. This macOS environment cannot produce or verify `vbaProject.bin` safely. The project does not claim that an XLSM or embedded macro exists.

## Automated validation
The test suite verifies required files, 7,000-row source volume, planted corrupted cases, workbook architecture, VBA module coverage and zero-budget defensiveness.

## Desktop-only activation
A Windows or desktop-Excel environment can import the 11 modules, assign the CONTROL_PANEL buttons and test macros. Power Query connections can also be installed and refreshed there.

## Rebuild
```bash
cd '/Users/mac/Desktop/NOVA Finance Automation'
python3 src/build_project.py
python3 src/finalise_workbook.py
python3 tests/test_deliverables.py
```
