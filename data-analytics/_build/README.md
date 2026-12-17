# Data Analytics case studies: build scripts

These scripts regenerate everything under `data-analytics/` (pages, SQLite databases, SQL files, CSVs and Excel workbooks).
They are excluded from the live site by `.vercelignore`.

All data is **simulated** for portfolio use. `gen_data.py` creates the "system of record" with a fixed random seed,
and each `build_*.py` script then:

1. makes a messy raw export from it (the issues listed in each page's Cleaning Log),
2. loads it into SQLite and cleans it **with SQL**, then checks that the cleaned data matches the system of record,
3. runs the KPI and hypothesis queries, plus Welch t-tests (SciPy) that the Excel formulas must match,
4. writes the Excel workbook (live formulas), the `.sql` file, the `.db` file, the CSVs and the HTML page.

## Rebuild

```bash
cd data-analytics/_build
python3 gen_data.py
python3 build_production.py
python3 build_inventory.py
python3 build_content.py
```

Requires Python 3 with pandas, numpy, scipy and openpyxl. After building, open each `.xlsx` once in Excel
(or recalculate with LibreOffice) so the formula values are stored.

Front-end libraries in `data-analytics/assets/`: Chart.js 4.6.2 (MIT) and sql.js 1.17.0 (MIT), vendored so the pages work offline.
