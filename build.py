"""Build data/*.csv, data/*.json and steel-section-weights.xlsx from source.json. Usage: python build.py"""
import csv, json, math
from pathlib import Path

RHO = 7850  # kg/m3
HERE = Path(__file__).parent
SRC = json.loads((HERE / "source.json").read_text(encoding="utf-8"))
FA = str.maketrans("۰۱۲۳۴۵۶۷۸۹٫", "0123456789.")


def area_i(h, b, tw, tf, r):
    """I section with parallel flanges and root fillets, mm2."""
    return 2 * b * tf + (h - 2 * tf) * tw + (4 - math.pi) * r * r


def area_l(h, t, r1):
    """Equal angle, root radius r1, toe radius r1/2, mm2."""
    return t * (2 * h - t) + (1 - math.pi / 4) * (r1 * r1 - 2 * (r1 / 2) ** 2)


def rows():
    """family -> (standard, rows). kg_per_m is the published nominal mass for rolled sections, area x 7850 for the others."""
    out = {}
    for f in SRC["sections"]:
        rs = []
        for r in f["rows"]:
            row = {"designation": r["d"], "market_name_fa": r["market"].translate(FA), "h_mm": r["h"], "b_mm": r.get("b", r["h"])}
            if f["id"] == "angle":
                row |= {"t_mm": r["t"], "r_mm": r["r"]}
            else:
                row |= {"tw_mm": r["tw"], "tf_mm": r["tf"], "r_mm": r["r"]}
            row |= {"area_cm2": r["A"], "kg_per_m": r["G"]}
            rs.append(row)
        out[f["id"]] = rs
    for m in SRC["metals"]:
        rs = []
        for it in m["items"]:
            for r in it["rows"]:
                row = {"designation": "", "market_name_fa": it["market"].translate(FA)}
                if m["id"] == "plate":
                    row |= {"designation": f"PL {r['t']:g}", "t_mm": r["t"], "kg_per_m2": r["kgm"]}
                else:
                    name = {"rebar": "", "pipe": "Pipe ", "box": "", "flat": "FL "}[m["id"]] + r["k"].replace("Ø", "D").replace("×", "x").replace(" mm", "").replace(" = ", "=").replace(",", "")
                    if m["id"] in ("box", "pipe"):
                        size = row["market_name_fa"].split(" ", 1)[1].replace(" در ", "x").replace(" اینچ", " in").replace("داربست", "48.3")
                        name = f"{'BOX' if m['id'] == 'box' else 'PIPE'} {size} {name.replace('Pipe ', '')}"
                    row["designation"] = name
                    if "t" in r:
                        row["t_mm"] = r["t"]
                    row |= {"area_cm2": round(r["A"] / 100, 4), "kg_per_m": r["kgm"]}
                rs.append(row)
        out[m["id"]] = rs
    return out


STD = {"ipe": "EN 10365:2017", "hea": "EN 10365:2017", "heb": "EN 10365:2017", "hem": "EN 10365:2017", "upn": "EN 10365:2017 (DIN 1026-1)",
       "angle": "EN 10056-1:2017", "rebar": "EN 10080 nominal sizes", "box": "EN 10219 (cold formed, corner radii of EN 10219-2)", "pipe": "ASME B36.10M (Sch 40 and Sch 80)",
       "flat": "width x thickness x 7850", "plate": "thickness x 7850"}
FA_NAME = {"ipe": "تیرآهن IPE", "hea": "هاش سبک HEA", "heb": "هاش سنگین HEB", "hem": "هاش HEM", "upn": "ناودانی UPN", "angle": "نبشی", "rebar": "میلگرد",
           "box": "قوطی", "pipe": "لوله", "flat": "تسمه", "plate": "ورق"}
FA_HEAD = {"designation": "نام", "market_name_fa": "نام بازار", "h_mm": "h (mm)", "b_mm": "b (mm)", "tw_mm": "جان tw (mm)", "tf_mm": "بال tf (mm)", "t_mm": "ضخامت (mm)",
           "r_mm": "شعاع r (mm)", "area_cm2": "سطح مقطع (cm²)", "kg_per_m": "وزن هر متر (kg)", "kg_per_m2": "وزن هر متر مربع (kg)"}


def xlsx(data):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    calc = wb.active
    calc.title = "محاسبه وزن"
    bold, fill, inp = Font(bold=True), PatternFill("solid", fgColor="FFD0AC"), PatternFill("solid", fgColor="FFF6E5")

    def head(ws, row, names):
        for i, n in enumerate(names, 1):
            c = ws.cell(row, i, n)
            c.font, c.fill = bold, fill

    lst = wb.create_sheet("فهرست")
    head(lst, 1, ["نام", "وزن هر متر (kg)", "خانواده"])
    n = 1
    for fam, rs in data.items():
        ws = wb.create_sheet(FA_NAME[fam])
        cols = list(rs[0]) + (["شاخه ۶ متری (kg)", "شاخه ۱۲ متری (kg)"] if fam != "plate" else ["ورق 1.5x6 (kg)", "ورق 2x6 (kg)"])
        ws.append([f"استاندارد: {STD[fam]}"])
        head(ws, 2, [FA_HEAD.get(c, c) for c in cols])
        for k, r in enumerate(rs, 3):
            w = r.get("kg_per_m", r.get("kg_per_m2"))
            ws.append([*r.values(), *((w * 6, w * 12) if fam != "plate" else (w * 9, w * 12))])
            for c in ws[k][-2:]:
                c.number_format = "0.0"
            if fam != "plate":
                n += 1
                lst.append([r["designation"], w, FA_NAME[fam]])
        ws.freeze_panes = "A3"
    calc["A1"] = "در ستون نام یک مقطع انتخاب کنید و طول و تعداد را بنویسید؛ وزن خودش حساب می‌شود. وزن‌ها اسمی‌اند."
    head(calc, 2, ["نام مقطع", "طول هر قطعه (m)", "تعداد", "وزن هر متر (kg)", "وزن کل (kg)"])
    for i, (d, L, q) in enumerate([("IPE 200", 6, 4), ("HE 200 B", 3.2, 2)], 3):
        calc.cell(i, 1, d), calc.cell(i, 2, L), calc.cell(i, 3, q)
    for i in range(3, 103):
        calc.cell(i, 4, f'=IF(A{i}="","",VLOOKUP(A{i},\'فهرست\'!$A$2:$B${n},2,FALSE))')
        calc.cell(i, 5, f'=IF(A{i}="","",ROUND(B{i}*C{i}*D{i},1))')
        for c in range(1, 4):
            calc.cell(i, c).fill = inp
    calc["D104"], calc["E104"] = "جمع (kg)", "=SUM(E3:E102)"
    calc["D104"].font = calc["E104"].font = bold
    dv = DataValidation(type="list", formula1=f"'فهرست'!$A$2:$A${n}", allow_blank=True)
    calc.add_data_validation(dv)
    dv.add("A3:A102")
    about = wb.create_sheet("منبع")
    for r in [["نگه‌دارنده", "SteelERP, https://steelerp.ir"], ["مخزن داده", "https://github.com/Hamzezarenasiri/steel-section-weights"], ["مجوز", "CC BY 4.0"], ["چگالی", "7850 kg/m³"], *[[FA_NAME[k], v] for k, v in STD.items()]]:
        about.append(r)
    for ws in wb:
        ws.sheet_view.rightToLeft = True
        for c in "ABCDEFGHIJK":
            ws.column_dimensions[c].width = 20
    wb.save(HERE / "steel-section-weights.xlsx")


def main():
    data = rows()
    for fam, rs in data.items():
        with open(HERE / "data" / f"{fam}.csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, rs[0].keys())
            w.writeheader()
            w.writerows(rs)
        doc = {"family": fam, "name_fa": FA_NAME[fam], "standard": STD[fam], "density_kg_m3": RHO, "rows": rs}
        (HERE / "data" / f"{fam}.json").write_text(json.dumps(doc, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    xlsx(data)
    print({k: len(v) for k, v in data.items()}, sum(map(len, data.values())))


if __name__ == "__main__":
    main()
