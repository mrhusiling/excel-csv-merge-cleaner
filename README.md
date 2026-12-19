[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# Excel & CSV Merge Cleaner

[![CI](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml)
[![Live Demo](https://img.shields.io/badge/Interactive_Demo-mrhusiling.github.io-D97706?style=flat-square)](https://mrhusiling.github.io/#demo-excel)
[![NDA Privacy](https://img.shields.io/badge/Privacy-NDA_Masked_(**)-0B132B?style=flat-square)](https://github.com/mrhusiling)

> **Merge dozens of messy CSV/Excel exports, standardize broken dates & mixed currencies, strip duplicates and corrupt rows, and output an audited master `.xlsx` workbook—without Excel crashing.**

---

## Live Execution & Deliverable Preview

![Live Execution Demo](assets/demo.gif)

### Before (Split Dirty CSVs) → After (Unified Audited Master Excel)

![Before and After Preview](assets/preview.png)

> **NDA Privacy Notice:** All sample customer names and email addresses are masked with `**` while preserving deterministic deduplication keys.

---

## Who Needs This & Client Pain Points

| Client Use Case | Manual Bottleneck | Automated Outcome |
| :--- | :--- | :--- |
| **E-Commerce Finance Ops** | Merging 10–50 monthly export CSVs where Excel freezes or turns IDs into scientific notation | Consolidates all files in seconds into typed `Cleaned Master` + `Audit Summary` tabs |
| **CRM & Marketing Ops** | Fixing `  jo** D** `, mixed dates (`12/3/26` vs `Mar 18, 2026`), and duplicate leads across exports | Title-cases names safely, converts dates to ISO `YYYY-MM-DD`, and deduplicates by email + date |
| **Analysts & Controllers** | Manually hunting blank rows (`---`, `ERR`) and mixed currency strings (`USD 850` vs `$1,200`) | Drops corrupt rows cleanly and formats all amounts as numeric `$#,##0.00` |

---

## Features & Pipeline Architecture

```mermaid
flowchart LR
    A["Multiple Messy .CSV Files"] --> B["Drop Blank / Corrupt Rows"]
    B --> C["Trim & Title-Case (Safe with **)"]
    C --> D["ISO Date & USD Currency Parser"]
    D --> E["Deduplicate by Email + Date"]
    E --> F["2-Tab Styled .xlsx (Master + Audit Summary)"]
```

- **Mask-Safe Title-Casing:** Normalizes whitespace and capitalizes only word starts without breaking `**` redactions.
- **2-Tab Excel Workbook:** Outputs `Cleaned Master` (frozen header, `$#,##0.00` currency) plus `Audit Summary` counting merged files, corrupt rows dropped, and duplicates removed.
- **Zero Encoding Corruption:** Uses `utf-8-sig` (BOM) on both input reads and CSV exports.

---

## Core Code Highlights

```python
def title_case(text: str) -> str:
    return " ".join(w[0].upper() + w[1:] for w in text.strip().lower().split())

def clean_directory(input_dir: Path, output_csv: Path) -> dict:
    files = sorted(p for p in input_dir.glob("*.csv") if p.name != output_csv.name)
    seen: set[tuple[str, str]] = set()
    cleaned_rows: list[dict] = []
    dupes = dropped = 0

    for file in files:
        with file.open("r", encoding="utf-8-sig", newline="") as f:
            for row in csv.DictReader(f):
                name_raw, amount_raw = (row.get("name") or "").strip(), (row.get("amount") or "").strip()
                if not name_raw or name_raw in {"N/A", "---"} or amount_raw == "ERR":
                    dropped += 1
                    continue
                date_iso = to_iso_date(row.get("date") or "")
                dedupe_key = ((row.get("email") or "").strip().lower() or title_case(name_raw).lower(), date_iso)
                if dedupe_key in seen:
                    dupes += 1
                    continue
                seen.add(dedupe_key)
                cleaned_rows.append({"customer": title_case(name_raw), "email": dedupe_key[0], "date": date_iso, "amount_usd": f"{parse_usd(amount_raw):.2f}", "source_file": file.name})
    return {"files_merged": len(files), "clean_rows": len(cleaned_rows), "corrupt_dropped": dropped, "dupes_removed": dupes}
```

---

## Quick Start & Automated Tests

```bash
pip install -r requirements.txt
python clean_spreadsheets.py
python -m unittest discover -s tests -v
```

---

## Want a Free Cleanup Sample on Your Messy Sheets?

Upload a sample CSV directly in the browser lab at [mrhusiling.github.io/#demo-excel](https://mrhusiling.github.io/#demo-excel) or send 1–2 files for a **free 20-row cleaned preview**.
