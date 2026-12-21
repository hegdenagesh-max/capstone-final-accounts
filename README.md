# Final accounts from a Tally trial balance (Excel + Python)

## Folder
- `python/tb_core.py` – reads the Tally TB export, maps ledgers to ICAI Guidance Note heads, computes adjustments and statements in Python.
- `python/build_final_accounts.py` – writes the Excel workbook (all statement figures are live Excel formulas).
- `python/verify_final_accounts.py` – cross-checks Excel results against the independent Python computation.
- `python/make_sample_tb.py` – creates the fictional sample TB used for the demo.
- `sample/` – sample Tally export and sample adjustments file.
- `output/` – generated workbooks.

## Run (Windows, Python 3.10+ with `pip install openpyxl`)
```
python python\build_final_accounts.py "TB_from_Tally.xlsx" adjustments.json output\Final_Accounts.xlsx
REM open output\Final_Accounts.xlsx in Excel, check the Checks sheet says ALL OK, save, close
python python\verify_final_accounts.py "TB_from_Tally.xlsx" adjustments.json output\Final_Accounts.xlsx
```

## Workbook sheets
Read Me, Checks, Balance Sheet, P&L, Notes, Ratios, Adjusted TB, Adjustments, Depreciation, TB, Entity, Heads.
Blue text on yellow = inputs. Change a ledger's head in `TB` column F, or an adjustment amount, and everything flows through.
