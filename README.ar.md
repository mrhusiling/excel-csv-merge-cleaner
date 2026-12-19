[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

<div dir="rtl">

# أداة دمج وتنظيف ملفات Excel و CSV تلقائياً

</div>

[![CI](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml)
[![Live Demo](https://img.shields.io/badge/Interactive_Demo-mrhusiling.github.io-D97706?style=flat-square)](https://mrhusiling.github.io/#demo-excel)

<div dir="rtl">

> **ادمج عشرات ملفات CSV و Excel غير المنظمة، ووحّد صيغ التواريخ والعملات، وأزل الصفوف التالفة والتكرارات في ملف `.xlsx` موحد مع تقرير تدقيق—دون أن يتجمد Excel.**

---

## عرض التنفيذ الحي ومعاينة النتائج

</div>

![Live Execution Demo](assets/demo.gif)

<div dir="rtl">

### قبل المعالجة (ملفات CSV متفرقة) ← بعد المعالجة (ملف Excel موحد ومدقق)

</div>

![Before and After Preview](assets/preview.png)

<div dir="rtl">

> **ملاحظة الخصوصية (NDA):** تم إخفاء أسماء العملاء وعناوين البريد الإلكتروني بالرمز `**` مع الحفاظ على دقة مفاتيح إزالة التكرار.

---

## لمن هذا الحل وما المشكلات التي يعالجها؟

| حالة الاستخدام | التحدي اليدوي | النتيجة المؤتمتة |
| :--- | :--- | :--- |
| **الفرق المالية للتجارة الإلكترونية** | دمج 10–50 ملف CSV شهرياً يؤدي إلى بطء Excel أو تلف أرقام المعرفات | دمج جميع الملفات خلال ثوانٍ في ورقتي `Cleaned Master` و `Audit Summary` |
| **إدارة العملاء والتسويق (CRM)** | تباين المسافات وأحرف الأسماء وصيغ التواريخ والتكرارات | تنظيف الأسماء وتحويل التواريخ إلى `YYYY-MM-DD` وإزالة التكرار |
| **المحاسبون والمحللون** | البحث عن الصفوف الفارغة والتالفة واختلاف صيغ العملات (`USD 850` مقابل `$1,200`) | استبعاد الصفوف التالفة وتنسيق المبالغ رقمياً بصيغة `$#,##0.00` |

---

## المزايا ومخطط سير العمل

</div>

```mermaid
flowchart LR
    A["Multiple Messy .CSV Files"] --> B["Drop Blank / Corrupt Rows"]
    B --> C["Trim & Title-Case (Safe with **)"]
    C --> D["ISO Date & USD Currency Parser"]
    D --> E["Deduplicate by Email + Date"]
    E --> F["2-Tab Styled .xlsx (Master + Audit Summary)"]
```

<div dir="rtl">

- **توحيد حالة الأحرف بأمان:** إزالة المسافات الزائدة دون كسر رموز الإخفاء `**`.
- **ملف Excel من ورقتي عمل:** ورقة للبيانات النظيفة وورقة `Audit Summary` تعرض عدد الملفات والصفوف المحذوفة والمكررة.
- **حماية الترميز:** استخدام `utf-8-sig` (BOM) لمنع تلف الأحرف في Excel.

---

## مقتطف من الكود الأساسي

</div>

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

<div dir="rtl">

---

## التشغيل السريع والاختبارات

</div>

```bash
pip install -r requirements.txt
python clean_spreadsheets.py
python -m unittest discover -s tests -v
```

<div dir="rtl">

---

## جرّب تنظيف ملفاتك مجاناً

يمكنك رفع ملف `.csv` محلي للتجربة الفورية في [mrhusiling.github.io/#demo-excel](https://mrhusiling.github.io/#demo-excel) أو طلب **معاينة مجانية من 20 صفاً**.

</div>
