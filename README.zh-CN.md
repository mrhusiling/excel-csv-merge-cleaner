[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# 多表 Excel / CSV 合并与清洗自动化工具

[![CI](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/excel-csv-merge-cleaner/actions/workflows/ci.yml)
[![Live Demo](https://img.shields.io/badge/在线交互演示-mrhusiling.github.io-D97706?style=flat-square)](https://mrhusiling.github.io/#demo-excel)

> **批量合并数十份杂乱的 CSV/Excel 导出表，自动统一混乱日期与货币格式、清除空行错行与重复记录，并输出带审计汇总页的成品 `.xlsx` 工作簿——彻底告别 Excel 卡死崩溃。**

---

## 执行过程演示与成品预览

![Live Execution Demo](assets/demo.gif)

### 清洗前后对比（Before 分散脏表 → After 统一审计成品 Excel）

![Before and After Preview](assets/preview.png)

> **隐私脱敏说明**：样例姓名与邮箱均已用 `**` 脱敏处理，同时保留精准去重键，真实客户表格绝不外泄。

---

## 适用客户与业务痛点

| 客户场景 | 人工痛点 | 自动化收益 |
| :--- | :--- | :--- |
| **电商财务与对账团队** | 每月合并 10~50 份导出 CSV 时 Excel 频繁卡死，或者长单号变成科学计数法 | 秒级汇总全部文件，输出 `Cleaned Master` + `Audit Summary` 双 Sheet |
| **CRM 与营销运营** | 手动清理首尾空格、大小写混用、美/欧混杂日期（`12/3/26` vs `Mar 18, 2026`）及重复线索 | 自动清洗姓名、统一为 ISO `YYYY-MM-DD`，并按邮箱+日期精准去重 |
| **数据分析与内控** | 肉眼排查空白行（`---`、`ERR`）与混写货币（`USD 850` vs `$1,200`） | 自动丢弃坏行并统计数量，金额全转为标准数值 `$#,##0.00` |

---

## 核心功能与流程图

```mermaid
flowchart LR
    A["多份分散脏 CSV 文件"] --> B["剔除空白行与异常 ERR 行"]
    B --> C["去空格与安全首字母大写"]
    C --> D["ISO 日期与 USD 货币标准化"]
    D --> E["按邮箱 + 日期去重"]
    E --> F["双页签成品 .xlsx（主表 + 审计汇总）"]
```

- **脱敏兼容的大小写规范化**：只对单词首字母大写，不会把 `**` 后面的字符误大写。
- **双页签成品工作簿**：输出 `Cleaned Master`（冻结首行、`$#,##0.00`）与 `Audit Summary`（清晰列出合并文件数、剔除坏行数、去重数）。
- **彻底解决中文/特殊字符乱码**：读写与导出全流程采用 `utf-8-sig`（BOM）。

---

## 核心代码片段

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

## 快速运行与单元测试

```bash
pip install -r requirements.txt
python clean_spreadsheets.py
python -m unittest discover -s tests -v
```

---

## 想立刻测试你自己的脏表格？

可以直接在 [mrhusiling.github.io/#demo-excel](https://mrhusiling.github.io/#demo-excel) 本地上传 `.csv` 实时试洗，或发送 1~2 个文件获取**免费 20 行清洗预览**。
