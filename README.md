# Excel & CSV Merge Cleaner

**Author:** Raymond Hu ([github.com/mrhusiling](https://github.com/mrhusiling)) | **Interactive Demo:** [mrhusiling.github.io/#demo-excel](https://mrhusiling.github.io/#demo-excel)

Automated Python pipeline to merge multiple messy `.csv` / `.xlsx` exports, trim whitespace, standardize dates to ISO `YYYY-MM-DD`, normalize mixed currency strings, drop corrupt rows, and deduplicate records.

## Quick Start

```bash
python clean_spreadsheets.py
# Merges sample_data/jan_sales.csv + feb_sales.csv -> sample_data/cleaned_master.csv
```
