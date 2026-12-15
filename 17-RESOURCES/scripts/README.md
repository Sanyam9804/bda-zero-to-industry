# Scripts
1. `pip install openpyxl formulas`
2. `python build_all.py` – rebuilds all workbooks/datasets (deterministic, seed 2026) and `answer_key_data.json`
3. `python make_answer_keys.py` – regenerates the generated answer-key markdown files
4. `python validate_formulas.py` – recalculates workbook formulas and compares them with Python-computed values (known engine quirk: TRIM inner-space collapsing is normalised in the check; real Excel handles it)
Rebuilding overwrites the workbooks, so keep your own work in separate files.
