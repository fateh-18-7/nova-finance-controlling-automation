# NOVA Ingredients Group — Finance & Controlling Automation

**Synthetic portfolio project — no actual Givaudan or confidential organisational data.**

## Project files

- `deliverables/Finance_Automation_Engine.xlsx` — 15-sheet Excel workbook with populated finance data, formulas, dashboard and controls.
- `deliverables/Financial_Data_Source.xlsx` — synthetic 7,000-row general ledger, budgets, FX rates and mapping datasets.
- `deliverables/Deliberately_Corrupted_Data.xlsx` — identifiable test records for validation scenarios.
- `deliverables/VBA_Modules/` — importable VBA modules for validation, reconciliation, reporting and run logging.
- `deliverables/Finance_Automation_VBA.bas` — main VBA entry module.
- `deliverables/VBA_Documentation.pdf` — technical documentation.
- `deliverables/User_Guide.pdf` — end-user operating guide.
- `deliverables/Project_Presentation.pptx` — project presentation.
- `deliverables/QA_Test_Report.xlsx` — test register and results.
- `deliverables/Power_Query_M_Code.txt` — Power Query transformation script.

## Workbook scope

The workbook contains a control panel, raw and clean GL data, budgets, FX rates, mappings, validation, reconciliation, budget-versus-actual analysis, dashboard, exceptions, run log, efficiency analysis and legacy-versus-optimised VBA comparison.

All financial records are synthetic and clearly identified as portfolio demonstration data.

## VBA activation

Automated VBA binary embedding was intentionally excluded because it cannot be safely created or verified on macOS. In desktop Excel:

1. Open `deliverables/Finance_Automation_Engine.xlsx`.
2. Open the VBA editor with Alt+F11.
3. Import every `.bas` file from `deliverables/VBA_Modules/`.
4. Assign the CONTROL_PANEL buttons to the matching public procedures.
5. Test in desktop Excel and save as an `.xlsm` workbook if required.

## Validate and rebuild

```bash
python3 src/build_project.py
python3 src/finalise_workbook.py
python3 tests/test_deliverables.py
```

## Dependencies

```text
openpyxl
pandas
numpy
python-pptx
reportlab
xlsxwriter
```
