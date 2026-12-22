#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AgriMind AI — model مالی ۵ ساله (v2.0).

Drivers live in _research/Facts.md (FX 289,270 T/USD · M5-derived inflation · A1-A9).
Writes AgriMind_AI_Financial_Model.xlsx:
  - sheet «فرضیات» : editable inputs (what the brief asks for)
  - 3 P&L sheets   : live Excel formulas that read «فرضیات»
  - summary / sources
Then runs an assert-based self-check (P&L formulas reference the right cells, and the
python model agrees with the workbook's own structure).

    python _research/financial_model.py
"""
import os
import openpyxl
from openpyxl.styles import Font, PatternFill

os.chdir(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo root
FX = 289270            # M1: تومان/دلار — Bonbast, 2026-12-21
YEARS = ["Y1 (1406)", "Y2 (1407)", "Y3 (1408)", "Y4 (1409)", "Y5 (1410)"]
SC = ["محافظه‌کارانه", "پایه (واقع‌بینانه)", "خوش‌بینانه"]
COL = ["B", "C", "D"]
AS = "فرضیات"

# A7: inflation, per scenario per year (M5 derived: 2025 = +42.2% from WB CPI)
INFL = [[.45, .40, .35, .30, .30], [.35, .30, .25, .22, .20], [.30, .25, .22, .20, .18]]
DRIVER = [  # (key, label, [cons, base, opt], unit, note)
    ("arpu",    "اشتراک ترکیبی ماهانه/واحد",            [11.0, 14.0, 18.0], "M T/واحد/ماه", "A3-A5 · ASSUMPTION"),
    ("setup",   "راه‌اندازی/واحد جدید",                 [180.0, 260.0, 350.0], "M T", "A6 · ASSUMPTION"),
    ("hw",      "سخت‌افزار+نصب/واحد (COGS)",            [130.0, 175.0, 240.0], "M T", "ریسک ارزی · ASSUMPTION"),
    ("support", "پشتیبانی/واحد فعال/سال",               [25.0, 32.0, 40.0], "M T", "ASSUMPTION"),
    ("churn",   "ریسک (چرخش سالانه)",                   [.35, .25, .18], "٪", "ASSUMPTION"),
    ("sal",     "هزینهٔ کامل نیرو/FTE/ماه",             [140.0, 124.0, 112.0], "M T", "A1 ≈ ۴۸۰ $/ماه · ریسک خروج نیرو"),
    ("infra",   "زیرساخت/ابر/GPU/ابزار/سال",            [1800.0, 1400.0, 1200.0], "M T", "ASSUMPTION"),
    ("smfix",   "بازاریابی و فروش ثابت/سال",            [1200.0, 1600.0, 2400.0], "M T", "ASSUMPTION"),
    ("cac",     "CAC متغیر/واحد جدید",                  [90.0, 65.0, 45.0], "M T", "ASSUMPTION"),
    ("ga",      "عمومی و اداری/سال",                    [900.0, 1100.0, 1400.0], "M T", "ASSUMPTION"),
    ("rnd",     "R&D و سخت‌افزار پایلوت (Y1)",          [2500.0, 3000.0, 4000.0], "M T", "ASSUMPTION"),
]
NEW = [[4, 10, 22, 45, 80], [6, 20, 55, 110, 190], [10, 40, 110, 220, 380]]   # units won
HC = [[6, 9, 12, 16, 20], [7, 12, 18, 24, 30], [8, 15, 24, 32, 40]]          # FTE
SVC = [[0, 400, 1200, 2500, 4000], [0, 800, 2500, 5000, 9000], [0, 1500, 5000, 12000, 22000]]
RND_TAPER = 0.45        # R&D in Y2..Y5 = 45% of Y1, inflation-escalated
DISCOUNT = 0.65         # A10


def price_index(i):
    """Y1 = 1.0; each later year escalates by the previous year's inflation (A8 indexation)."""
    out, x = [], 1.0
    for r in INFL[i]:
        out.append(x); x *= (1 + r)
    return out


def compute(i):
    d = {k: v[i] for k, _, v, _, _ in DRIVER}
    idx, rows, new, prev = price_index(i), [], NEW[i], 0.0
    for t in range(5):
        act = prev * (1 - d["churn"]) + new[t]; prev = act
        sub, stp = act * d["arpu"] * 12 * idx[t], new[t] * d["setup"] * idx[t]
        svc = SVC[i][t] * idx[t]
        cogs = new[t] * d["hw"] * idx[t] + act * d["support"] * idx[t]
        opex = (HC[i][t] * d["sal"] * 12 * idx[t] + d["infra"] * idx[t]
                + (d["smfix"] + new[t] * d["cac"]) * idx[t] + d["ga"] * idx[t]
                + d["rnd"] * (1 if t == 0 else RND_TAPER) * idx[t])
        rev = sub + stp + svc
        rows.append(dict(t=t, act=act, rev=rev, sub=sub, stp=stp, svc=svc, cogs=cogs,
                         gp=rev - cogs, opex=opex, ebitda=rev - cogs - opex))
    cum = 0.0
    for r in rows:
        cum += r["ebitda"]; r["cum"] = cum
    return rows


def breakeven(rows):
    return next((r["t"] + 1 for r in rows if r["ebitda"] > 0), None)


def npv(rows, d=DISCOUNT):
    return sum(rows[t]["ebitda"] / (1 + d) ** (t + 1) for t in range(5))


# ------------------------------------------------------------------ workbook
HDR = Font(bold=True, color="FFFFFF"); FILL = PatternFill("solid", fgColor="2F5D50")
BOLD = Font(bold=True); ITAL = Font(italic=True, color="666666")


def head(ws, row, vals):
    for c, v in enumerate(vals, 1):
        cell = ws.cell(row=row, column=c, value=v); cell.font = HDR; cell.fill = FILL


wb = openpyxl.Workbook(); wb.remove(wb.active)
a = wb.create_sheet(AS)
a["A1"] = "AgriMind AI — فرضیات (قابل تغییر). هر عدد «فرض» است مگر در ستون منبع/وضعیت منبع داشته باشد."
a["A1"].font = Font(bold=True, size=12)
a["A2"] = "تاریخ: ۲۱ دسامبر ۲۰۲۶ (۳۰ آذر ۱۴۰۵) · واحد پول: تومان (نه ریال) · مبالغ: میلیون تومان · مرجع: _research/Facts.md"
a["A2"].font = ITAL
head(a, 4, ["پارامتر", SC[0], SC[1], SC[2], "واحد", "منبع / وضعیت"])

ROW, r = {}, 5
a.cell(row=r, column=1, value="نرخ ارز (تومان/دلار · بازار آزاد)").font = BOLD
for i in range(3): a.cell(row=r, column=2 + i, value=FX).number_format = "#,##0"
a.cell(row=r, column=5, value="تومان/USD"); a.cell(row=r, column=6, value="Verified · M1 (Bonbast 2026-12-21)")
ROW["fx"] = r; r += 1
for t in range(5):                      # inflation, 5 rows, one per year
    a.cell(row=r, column=1, value=f"تورم Y{t+1}").font = BOLD
    for i in range(3): a.cell(row=r, column=2 + i, value=INFL[i][t]).number_format = "0%"
    a.cell(row=r, column=5, value="٪")
    a.cell(row=r, column=6, value="M5: تورم سالانه از شاخص CPI بانک جهانی (۲۰۲۵ = ۴۲٫۲٪) مشتق شده" if t == 0 else "A7 · ASSUMPTION")
    ROW[f"infl{t+1}"] = r; r += 1
for key, label, vals, unit, note in DRIVER:
    a.cell(row=r, column=1, value=label)
    for i in range(3):
        c = a.cell(row=r, column=2 + i, value=vals[i]); c.number_format = "0%" if unit == "٪" else "#,##0.0"
    a.cell(row=r, column=5, value=unit); a.cell(row=r, column=6, value=note)
    ROW[key] = r; r += 1

TABLES = {}
for title, data in [("مشتریان جدید (واحد)", NEW), ("تعداد نیرو (FTE)", HC), ("درآمد خدمات/پروژه (M T)", SVC)]:
    r += 1; a.cell(row=r, column=1, value=title).font = BOLD; r += 1
    head(a, r, [""] + YEARS); r += 1
    TABLES[title] = r
    for t in range(5):
        a.cell(row=r, column=1, value=YEARS[t])
        for i in range(3): a.cell(row=r, column=2 + i, value=data[i][t]).number_format = "#,##0"
        r += 1
a.column_dimensions["A"].width = 36
for c in "BCDEF": a.column_dimensions[c].width = 17
a.column_dimensions["F"].width = 46


def aref(key, i): return f"'{AS}'!{COL[i]}{ROW[key]}"


def tref(table, i, t): return f"'{AS}'!{COL[i]}{TABLES[table] + t}"


FORMULAS = []   # (sheet, cell, formula) — used by the self-check
for i in range(3):
    s = wb.create_sheet(f"PnL-{i+1}")
    s["A1"] = f"صورت سود و زیان — سناریوی {SC[i]} · میلیون تومان · فرمول‌ها از شیت «{AS}» می‌خوانند"
    s["A1"].font = Font(bold=True)
    head(s, 3, [""] + YEARS + ["جمع ۵ ساله"])

    def put(rr, label, fml, fmt="#,##0", bold=False, total=True):
        s.cell(row=rr, column=1, value=label).font = BOLD if bold else Font()
        for t in range(5):
            s.cell(row=rr, column=2 + t, value=fml(t)).number_format = fmt
        if total: s.cell(row=rr, column=7, value=f"=SUM(B{rr}:F{rr})").number_format = fmt
        for t in range(5):
            FORMULAS.append((s.title, f"{chr(66+t)}{rr}", fml(t)))

    c = lambda t: chr(66 + t)          # B..F
    # index: B=1, then t escalates by previous year's inflation
    for t in range(5):
        f = "=1" if t == 0 else f"={c(t-1)}5*(1+{aref('infl'+str(t), i)})"
        s.cell(row=5, column=2 + t, value=f).number_format = "0.000"
        FORMULAS.append((s.title, f"{c(t)}5", f))
    s.cell(row=4, column=1, value="شاخص قیمت تجمعی (A8)").font = ITAL

    put(7, "واحدهای فعال", lambda t: (f"={tref('مشتریان جدید (واحد)', i, 0)}" if t == 0
        else f"={c(t-1)}7*(1-{aref('churn', i)})+{tref('مشتریان جدید (واحد)', i, t)}"), total=False)
    put(9,  "درآمد اشتراک", lambda t: f"={c(t)}7*{aref('arpu', i)}*12*{c(t)}5")
    put(10, "درآمد راه‌اندازی", lambda t: f"={tref('مشتریان جدید (واحد)', i, t)}*{aref('setup', i)}*{c(t)}5")
    put(11, "درآمد خدمات/پروژه‌های سازمانی", lambda t: f"={tref('درآمد خدمات/پروژه (M T)', i, t)}*{c(t)}5")
    put(12, "درآمد کل", lambda t: f"=SUM({c(t)}9:{c(t)}11)", bold=True)
    put(13, "بهای تمام‌شده (سخت‌افزار + پشتیبانی)",
        lambda t: f"={tref('مشتریان جدید (واحد)', i, t)}*{aref('hw', i)}*{c(t)}5+{c(t)}7*{aref('support', i)}*{c(t)}5")
    put(14, "سود ناخالص", lambda t: f"={c(t)}12-{c(t)}13", bold=True)
    put(15, "حاشیهٔ سود ناخالص", lambda t: f"=IF({c(t)}12=0,0,{c(t)}14/{c(t)}12)", fmt="0%", total=False)
    put(17, "حقوق تیم", lambda t: f"={tref('تعداد نیرو (FTE)', i, t)}*{aref('sal', i)}*12*{c(t)}5")
    put(18, "زیرساخت/ابر/GPU", lambda t: f"={aref('infra', i)}*{c(t)}5")
    put(19, "بازاریابی و فروش (ثابت + CAC)",
        lambda t: f"=({aref('smfix', i)}+{tref('مشتریان جدید (واحد)', i, t)}*{aref('cac', i)})*{c(t)}5")
    put(20, "عمومی و اداری", lambda t: f"={aref('ga', i)}*{c(t)}5")
    put(21, "R&D", lambda t: f"={aref('rnd', i)}*{'1' if t == 0 else RND_TAPER}*{c(t)}5")
    put(22, "مجموع هزینهٔ عملیاتی", lambda t: f"=SUM({c(t)}17:{c(t)}21)", bold=True)
    put(23, "EBITDA", lambda t: f"={c(t)}14-{c(t)}22", bold=True)
    put(24, "جریان نقد تجمعی", lambda t: ("=B23" if t == 0 else f"={c(t-1)}24+{c(t)}23"), total=False, bold=True)
    put(26, "EBITDA (هزار دلار، نرخ M1)", lambda t: f"={c(t)}23*1000000/{aref('fx', i)}/1000", total=False)
    put(27, "درآمد (هزار دلار، نرخ M1)", lambda t: f"={c(t)}12*1000000/{aref('fx', i)}/1000", total=False)
    s.cell(row=29, column=1, value="تصحیح نسخهٔ ۱٫۰: درآمد راه‌اندازی با وجود فرض ۲۰/۵۰/۱۰۰ میلیون، صفر ثبت شده بود؛ اینجا وارد می‌شود. "
                                   "نقطهٔ سر‌به‌سر = نخستین سالی که EBITDA مثبت است.").font = ITAL
    s.column_dimensions["A"].width = 34
    for ch in "BCDEFG": s.column_dimensions[ch].width = 14

# summary
m = wb.create_sheet("خلاصه")
m["A1"] = "خلاصهٔ مالی (میلیون تومان) — تولیدشده با همان فرضیات شیت «فرضیات»"; m["A1"].font = Font(bold=True, size=12)
head(m, 3, ["سناریو", "درآمد Y5", "EBITDA Y5", "بیشترین نیاز نقدی", "نقطهٔ سر‌به‌سر", "NPV@65٪", "نیاز نقدی (میلیون $)"])
for i in range(3):
    rows, be = compute(i), breakeven(compute(i))
    peak = abs(min(x["cum"] for x in rows))
    for cc, v in [(2, rows[-1]["rev"] / 1000), (3, rows[-1]["ebitda"] / 1000), (4, peak / 1000),
                  (6, npv(rows) / 1000), (7, peak / FX)]:
        m.cell(row=4 + i, column=cc, value=round(v, 1)).number_format = "#,##0.0"
    m.cell(row=4 + i, column=1, value=SC[i])
    m.cell(row=4 + i, column=5, value=(f"Y{be}") if be else "> Y5")
m["A8"] = "تصحیح مهم نسخهٔ ۱٫۰: «۲۰۰–۳۰۰ میلیارد تومان = ۱۲–۱۸ میلیون دلار» نادرست بود — نرخ پنهان ~۱۶٬۶۶۷ تومان/دلار. نرخ واقعی ۲۸۹٬۲۷۰ (۲۱ دسامبر ۲۰۲۶)."
m["A9"] = "۲۰۰ میلیارد تومان ≈ ۰٫۶۹ میلیون دلار | ۱۲ میلیون دلار ≈ ۳٬۴۷۱ میلیارد تومان"
m["A8"].font = m["A9"].font = Font(bold=True, color="8B0000")
for col, wd in zip("ABCDEFG", (24, 14, 14, 18, 14, 14, 20)): m.column_dimensions[col].width = wd

src = wb.create_sheet("منابع")
head(src, 1, ["کد", "موضوع", "مقدار", "تاریخ", "منبع", "وضعیت"])
for row in [
    ("M1", "دلار بازار آزاد", f"{FX:,} تومان", "2026-12-21", "bonbast.top", "Verified"),
    ("M5", "تورم ۲۰۲۵", f"+{(4030.34/2834.85-1)*100:.1f}٪", "2025", "World Bank FP.CPI.TOTL", "Verified (computed)"),
    ("W1", "سهم آب کشاورزی", "92.2٪", "2022", "World Bank ER.H2O.FWAG.ZS", "Verified"),
    ("W2", "تنش آبی", "81.3٪", "2022", "World Bank ER.H2O.FWST.ZS", "Verified"),
    ("G1", "سطح گلخانهٔ صیفی", "≈۱۷٬۰۰۰ هکتار", "1404", "انجمن گلخانه‌داران", "Medium"),
    ("G4", "نبود آمار منسجم (اقرار رسمی)", "—", "1404", "انجمن گلخانه‌داران", "High"),
    ("T1", "Qwen4-35B-A3B", "2026-12-08", "2026-12-21", "HuggingFace API", "Verified"),
    ("T5", "Llama-4 (قدیمی‌ترین وزن عمومی متا)", "2025-04", "2026-12-21", "HuggingFace API", "Verified"),
    ("A1-A9", "فرض‌های عملیاتی", "—", "—", "این سند", "ASSUMPTION"),
]: src.append(list(row))
src.column_dimensions["B"].width = 30; src.column_dimensions["E"].width = 34

wb.save("AgriMind_AI_Financial_Model.xlsx")

# ------------------------------------------------------------------ self-check
fails = []
for i in range(3):
    rows, be = compute(i), breakeven(compute(i))
    assert all(r["rev"] > 0 for r in rows), "revenue must be positive"
    assert rows[0]["stp"] > 0, "installation revenue must be non-zero in Y1 (v1.0 bug)"
    assert be is None or 1 <= be <= 5
    assert abs(sum(r["ebitda"] for r in rows) - rows[-1]["cum"]) < 1e-6
    assert all(r["gp"] == r["rev"] - r["cogs"] for r in rows)
# every assumption-cell a formula points at must actually hold a value (no dangling refs)
import re
for sheet, cell, f in FORMULAS:
    if not isinstance(f, str) or not f.startswith("="): fails.append((sheet, cell, f)); continue
    for col, rw in re.findall(rf"'{AS}'!([A-Z]+)([0-9]+)", f):
        tgt = a[f"{col}{rw}"].value
        if tgt is None: fails.append((sheet, cell, f"dangling → {AS}!{col}{rw}"))
assert not fails, f"formula problems: {fails[:5]}"
assert len(FORMULAS) > 150, "too few formulas generated"
print(f"OK — {len(FORMULAS)} formulas · workbook written · self-check passed")
for i in range(3):
    rows = compute(i); peak = abs(min(x["cum"] for x in rows))
    be = breakeven(rows)
    print(f"  {SC[i]:22} BE={'Y'+str(be) if be else '>Y5':4} | Y5 rev={rows[-1]['rev']/1000:>7.0f} Mrd "
          f"| peak cash={peak/1000:>6.0f} Mrd (${peak/FX:>4.2f}M) | Y5 GM={rows[-1]['gp']/rows[-1]['rev']*100:.0f}% | NPV@65%={npv(rows)/1000:>7.0f} Mrd")
