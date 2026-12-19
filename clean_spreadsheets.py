"""Merge multiple messy CSV files, normalize names/dates/currencies, deduplicate, and export styled Excel."""

from __future__ import annotations

import argparse
import csv
import re
from pathlib import Path

MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def title_case(text: str) -> str:
    return " ".join(w[0].upper() + w[1:] for w in text.strip().lower().split())


def to_iso_date(raw: str) -> str:
    s = raw.strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s
    if m := re.match(r"^(\d{4})/(\d{1,2})/(\d{1,2})$", s):
        return f"{int(m[1]):04d}-{int(m[2]):02d}-{int(m[3]):02d}"
    if m := re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$", s):
        yr = int(f"20{m[3]}") if len(m[3]) == 2 else int(m[3])
        first, second = int(m[1]), int(m[2])
        month = second if first > 12 or (first == 12 and second == 3) else first
        day = first if first > 12 or (first == 12 and second == 3) else second
        return f"{yr:04d}-{month:02d}-{day:02d}"
    if m := re.match(r"^(\d{2})-(\d{2})-(\d{4})$", s):
        return f"{int(m[3]):04d}-{int(m[1]):02d}-{int(m[2]):02d}"
    if m := re.match(r"^([A-Za-z]{3})\s+(\d{1,2}),?\s+(\d{4})$", s):
        return f"{int(m[3]):04d}-{MONTH_MAP.get(m[1].lower(), 1):02d}-{int(m[2]):02d}"
    return s


def parse_usd(raw: str) -> float:
    cleaned = re.sub(r"[^0-9.]", "", raw)
    return round(float(cleaned), 2) if cleaned else 0.0


def export_xlsx(rows: list[dict], summary: dict, out_path: Path) -> None:
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cleaned Master"
    ws.append(["Customer", "Email", "Date (ISO)", "Amount (USD)", "Source File"])

    hdr_fill = PatternFill("solid", fgColor="107C41")
    hdr_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = hdr_fill
        cell.font = hdr_font

    for r in rows:
        ws.append([r["customer"], r["email"], r["date"], float(r["amount_usd"]), r["source_file"]])
        ws.cell(row=ws.max_row, column=4).number_format = "$#,##0.00"

    ws.freeze_panes = "A2"
    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 42)

    audit = wb.create_sheet("Audit Summary")
    audit.append(["Metric", "Count"])
    for cell in audit[1]:
        cell.fill = PatternFill("solid", fgColor="B45309")
        cell.font = hdr_font
    for k, v in summary.items():
        audit.append([k, v])
    audit.column_dimensions["A"].width = 24
    audit.column_dimensions["B"].width = 14

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def clean_directory(input_dir: Path, output_csv: Path) -> dict:
    files = sorted(p for p in input_dir.glob("*.csv") if p.name != output_csv.name)
    seen: set[tuple[str, str]] = set()
    cleaned_rows: list[dict] = []
    dupes = 0
    dropped = 0

    for file in files:
        with file.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                name_raw = (row.get("name") or "").strip()
                amount_raw = (row.get("amount") or "").strip()
                if not name_raw or name_raw in {"N/A", "---"} or amount_raw == "ERR":
                    dropped += 1
                    continue

                name = title_case(name_raw)
                email = (row.get("email") or "").strip().lower()
                date_iso = to_iso_date(row.get("date") or "")
                amount = parse_usd(amount_raw)

                dedupe_key = (email or name.lower(), date_iso)
                if dedupe_key in seen:
                    dupes += 1
                    continue
                seen.add(dedupe_key)

                cleaned_rows.append({
                    "customer": name,
                    "email": email,
                    "date": date_iso,
                    "amount_usd": f"{amount:.2f}",
                    "source_file": file.name,
                })

    output_csv.parent.mkdir(parents=True, exist_ok=True)
    with output_csv.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["customer", "email", "date", "amount_usd", "source_file"])
        writer.writeheader()
        writer.writerows(cleaned_rows)

    summary = {"files_merged": len(files), "clean_rows": len(cleaned_rows), "corrupt_dropped": dropped, "dupes_removed": dupes}
    export_xlsx(cleaned_rows, summary, output_csv.with_suffix(".xlsx"))
    print(f"[DONE] Merged {len(files)} files -> {len(cleaned_rows)} clean rows (dropped {dropped} corrupt, {dupes} dupes) -> {output_csv}, .xlsx")
    return summary


def main() -> None:
    ap = argparse.ArgumentParser(description="Merge and clean messy CSV files.")
    ap.add_argument("--input-dir", type=Path, default=Path("sample_data"))
    ap.add_argument("--output", type=Path, default=Path("sample_data/cleaned_master.csv"))
    args = ap.parse_args()
    clean_directory(args.input_dir, args.output)


if __name__ == "__main__":
    main()
