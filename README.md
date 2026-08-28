# report-builder

Build Excel reports from pandas DataFrames. Each report gets a Metadata sheet, a Contents sheet with links to tables, and one sheet per group of tables.

Requires Python 3.8+ and:

- pandas
- xlsxwriter
- openpyxl

This project was started on a report from [BacterialGenomeComparision](https://github.com/GoularteVinicius/BacterialGenomeComparison/blob/main/code/ReportTables2.py) project, and now I'm formalizing it in a more usable version of it.

## Install

From this repo (editable):

```bash
pip install -e .
```

Or from a wheel:

```bash
pip install dist/report_builder-0.1.0-py3-none-any.whl
```

Then:

```python
from report_builder import Report
```

To use the module without installing, copy `src/report_builder/report.py` next to your script (install the dependencies from `requirements.txt` first):

```python
from report import Report
```

## Usage

```python
import pandas as pd
from report_builder import Report

report = Report(
    project_name="Test Project",
    project_code="TEST-123",
    client_sponsor="Tester LTDA",
    author="Vinicius Goularte",
    version="1.0.0",
    output_dir="./output",
)

df = pd.DataFrame({"n": [10, 20], "pct": ["33%", "67%"]})
report.add_to_report(sheet="Demographics", table=df, table_title="Counts")
report.write_report()
```

The Excel file is named from client, project name, and version (for example `Tester_LTDA_Test_Project_1.0.0.xlsx`). Missing parts are skipped; if all are empty the file is `report.xlsx`.

`Metadata` and `Contents` are reserved sheet names. `execution_date` is stamped when `write_report()` runs.

See `report_example.ipynb` for a fuller example.

## Build a wheel

```bash
pip install build
python -m build --wheel
```

The wheel is written to `dist/`.
