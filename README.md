# Excel & CSV Merge Cleaner

[![CI](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml)

**Author:** Raymond Hu ([github.com/mrhusiling](https://github.com/mrhusiling)) | **Interactive Demo:** [mrhusiling.github.io/#demo-excel](https://mrhusiling.github.io/#demo-excel)

Automated Python pipeline to merge multiple messy `.csv` / `.xlsx` exports, trim whitespace, standardize dates to ISO `YYYY-MM-DD`, normalize mixed currency strings, drop corrupt rows, deduplicate records, and output a multi-sheet styled `.xlsx` workbook (`Cleaned Master` + `Audit Summary`).

> Note: Sample names and emails are masked with `**` to demonstrate NDA-compliant privacy standards.

## Quick Start

```bash
pip install -r requirements.txt
python clean_spreadsheets.py
python -m unittest discover -s tests -v
```
