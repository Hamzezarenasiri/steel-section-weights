# Steel section weights: IPE, HEA, HEB, HEM, UPN, angle, rebar, box, pipe, flat, plate

Open tables of steel section dimensions and weight per metre in CSV, JSON and Excel, with Persian market names.
441 rows, density 7850 kg/m³, with automatic tests for the computed weights.

<div dir="rtl">

## جدول وزن مقاطع فولادی، اکسل و CSV

وزن هر متر تیرآهن، هاش، ناودانی، نبشی، میلگرد، قوطی، لوله، تسمه و ورق، همراه با نام بازار ایران.
فایل اکسل یک برگهٔ «محاسبه وزن» دارد: مقطع را انتخاب کنید، طول و تعداد را بنویسید، وزن کل را بگیرید.

- **دانلود اکسل:** [steel-section-weights.xlsx](steel-section-weights.xlsx)
- **دانلود CSV و JSON:** پوشهٔ [data](data)
- وزن‌ها اسمی‌اند. وزن واقعی شاخه با تلرانس نورد فرق می‌کند؛ برای خرید، وزن باسکول را ملاک بگذارید.

</div>

## Files

| File | Rows | Standard | Weight comes from |
|---|---|---|---|
| `ipe` | 18 | EN 10365:2017 | catalogue nominal mass |
| `hea`, `heb`, `hem` | 24 each | EN 10365:2017 | catalogue nominal mass |
| `upn` | 18 | EN 10365:2017 (DIN 1026-1) | catalogue nominal mass |
| `angle` | 90 | EN 10056-1:2017, equal leg | catalogue nominal mass |
| `rebar` | 14 | EN 10080 nominal sizes | nominal area × 7850 |
| `box` | 111 | EN 10219, cold formed, with corner radii | area × 7850 |
| `pipe` | 43 | ASME B36.10M, Sch 40 and Sch 80, and 48.3 mm scaffold tube | area × 7850 |
| `flat` | 53 | none | width × thickness × 7850 |
| `plate` | 22 | none, kg/m² | thickness × 7.85 |

Columns: `designation`, `market_name_fa`, dimensions in mm, `area_cm2`, `kg_per_m` (`kg_per_m2` for plate).

## What was checked, and what was not

| Rows | Checked against | Result |
|---|---|---|
| all 198 rows of IPE, HEA, HEB, HEM, UPN and angle | ArcelorMittal Europe, *Sections and Merchant Bars*, v2024-2 (PDF): mass and each dimension, looked up in the catalogue row of the same section | all found |
| IPE, HEA, HEB, HEM, angle | area computed from the dimensions × 7850 | within 0.5 % (the catalogue rounds its figures) |
| 14 box rows | Murray Steel Products, table of cold formed square sections to EN 10219 | within 0.4 % (three-digit table) |
| other 97 box rows, pipe, rebar, flat, plate | **no manufacturer document**; computed from the nominal size | area × 7850 only |

Nominal weights only. Mill tolerances apply to real bars, so use the weighbridge for buying and invoicing, and a qualified engineer for design.

Sources: [ArcelorMittal catalogue](https://projects.arcelormittal.com/media/mn4nzgwp/sections_mb_arcelormittal_fr_en_de_v2024-2.pdf) ·
[Murray Steel Products](https://murraysteelproducts.com/offers/structural/cold-formed-square-hollow-sections) ·
[Nominal pipe size](https://en.wikipedia.org/wiki/Nominal_Pipe_Size)

## Use

```python
import pandas as pd
ipe = pd.read_csv("https://raw.githubusercontent.com/Hamzezarenasiri/steel-section-weights/main/data/ipe.csv")
```

`python build.py` rebuilds the files (needs `openpyxl` for the Excel file). `python -m unittest` runs the checks.

Found a wrong number? Open an issue with the row and your source.

## Licence

Data: [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). Code: MIT. See [LICENSE](LICENSE).
Maintained by [SteelERP](https://steelerp.ir/tables/), software for steel structure fabricators.
