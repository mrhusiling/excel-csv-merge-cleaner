"""Merge multiple messy CSV files, normalize names/dates/currencies, and deduplicate."""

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


def clean_directory(input_dir: Path, output_csv: Path) -> None:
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

    print(f"[DONE] Merged {len(files)} files -> {len(cleaned_rows)} clean rows (dropped {dropped} corrupt, {dupes} dupes) -> {output_csv}")


def main() -> None:
    ap = argparse.ArgumentParser(description="Merge and clean messy CSV files.")
    ap.add_argument("--input-dir", type=Path, default=Path("sample_data"))
    ap.add_argument("--output", type=Path, default=Path("sample_data/cleaned_master.csv"))
    args = ap.parse_args()
    clean_directory(args.input_dir, args.output)


if __name__ == "__main__":
    main()
