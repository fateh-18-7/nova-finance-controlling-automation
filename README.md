# NOVA Ingredients Group — Finance & Controlling Automation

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
