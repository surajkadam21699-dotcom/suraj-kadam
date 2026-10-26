"""Rank an NGEN Markets compare export into a top-3-per-category workbook."""
import argparse
import collections
import csv

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NAVY, GOLD = "0F2B46", "8A6D3B"
GREEN, RED, GREY = "E8F3EA", "FBEEEE", "F7F9FA"
PCT = '0.00"%"'
BEST_3Y = 13.0          # Suraj's rule: 3-year return at or above 13% is "best"

PERIODS = [("1M!", "1 Month"), ("1Y", "1 Year"), ("2Y", "2 Year"),
           ("3Y", "3 Year"), ("5Y", "5 Year"), ("CAGR", "All Time")]

thin = Side(style="thin", color="D9E0E6")


def num(s):
    s = (s or "").strip().replace("%", "")
    try:
        return float(s)
    except ValueError:
        return None


def read_export(path):
    rows = list(csv.reader(open(path, encoding="utf-8-sig")))
    head = next(i for i, r in enumerate(rows) if r and r[0] == "AmfiCode")
    idx = {h: i for i, h in enumerate(rows[head])}
    funds = [r for r in rows[head + 1:] if len(r) > 5 and r[2].strip()]
    return idx, funds


def style(ws, cell, value, *, size=10, bold=False, color="1A1A1A", fill=None,
          align="left", fmt=None, wrap=False, indent=0):
    c = ws[cell]
    c.value = value
    c.font = Font(name="Calibri", size=size, bold=bold, color=color)
    c.alignment = Alignment(horizontal=align, vertical="center",
                            wrap_text=wrap, indent=indent)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        c.number_format = fmt
    return c


def title_block(ws, title, subtitle):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("B2:G2")
    style(ws, "B2", title, size=14, bold=True, color=NAVY)
    ws.merge_cells("B3:G3")
    style(ws, "B3", subtitle, size=9, color="777777")
    ws.row_dimensions[2].height = 20


def header_row(ws, row, labels):
    for i, (label, align) in enumerate(labels):
        col = get_column_letter(2 + i)
        style(ws, f"{col}{row}", label, size=9, bold=True,
              color="FFFFFF", fill=NAVY, align=align)
    ws.row_dimensions[row].height = 19


def period_sheet(wb, idx, funds, col, label, cats):
    ws = wb.create_sheet(f"Top 3 - {label}")
    for c, w in zip("ABCDEFGH", (2.5, 26, 5, 46, 12, 9, 9, 13)):
        ws.column_dimensions[c].width = w
    note = ("Least negative first - every fund in this export is down over the month."
            if col == "1M!" else
            "CAGR since launch. Funds of different ages are not comparable."
            if col == "CAGR" else
            f"Annualised {label.lower()} return, highest first.")
    title_block(ws, f"Top 3 by Category - {label}", note)

    labels = [("Category", "left"), ("#", "center"), ("Fund", "left"),
              ("Return", "right"), ("Age yrs", "right"), ("Score", "right")]
    if col == "3Y":
        labels.append((f"At/above {BEST_3Y:.0f}%", "center"))
    row = 5
    header_row(ws, row, labels)
    row += 1
    first = row
    for cat in cats:
        sel = [(num(r[idx[col]]), r[2], num(r[idx["Age (yrs)"]]),
                num(r[idx["ngenFundScore"]])) for r in funds
               if r[idx["Category"]] == cat]
        sel = [s for s in sel if s[0] is not None]
        sel.sort(key=lambda x: -x[0])
        shown = sel[:3]
        for i, (v, name, age, score) in enumerate(shown, 1):
            fill = GREY if i == 1 else None
            style(ws, f"B{row}", cat if i == 1 else "", size=9.5,
                  bold=(i == 1), color=NAVY if i == 1 else "1A1A1A", fill=fill)
            style(ws, f"C{row}", i, size=9.5, align="center", fill=fill)
            style(ws, f"D{row}", name, size=9.5, bold=(i == 1), fill=fill)
            style(ws, f"E{row}", v, size=9.5, bold=(i == 1), align="right",
                  fmt=PCT, fill=fill)
            style(ws, f"F{row}", age, size=9.5, align="right", fmt="0.0", fill=fill)
            style(ws, f"G{row}", score, size=9.5, align="right", fmt="0.00", fill=fill)
            if col == "3Y":
                style(ws, f"H{row}", "Yes" if v >= BEST_3Y else "No", size=9.5,
                      align="center", bold=(v >= BEST_3Y),
                      color="2D6A3E" if v >= BEST_3Y else "A94442", fill=fill)
            last_col = "H" if col == "3Y" else "G"
            for c in "BCDEFG" + ("H" if col == "3Y" else ""):
                ws[f"{c}{row}"].border = Border(bottom=thin)
            row += 1
        if len(sel) < 3:
            style(ws, f"D{row}", f"only {len(sel)} fund(s) with {label} data",
                  size=8.5, color="999999")
            row += 1
        row += 1   # blank line between categories

    rng = f"E{first}:E{row}"
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="lessThan", formula=["0"],
        fill=PatternFill("solid", bgColor=RED)))
    if col == "3Y":
        ws.conditional_formatting.add(rng, CellIsRule(
            operator="greaterThanOrEqual", formula=[str(BEST_3Y)],
            fill=PatternFill("solid", bgColor=GREEN)))
    ws.freeze_panes = f"A{first}"
    return ws


def all_funds_sheet(wb, idx, funds):
    ws = wb.create_sheet("All Funds")
    for c, w in zip("ABCDEFGHIJKL", (2.5, 46, 26, 9, 9, 10, 10, 10, 10, 10, 10, 13)):
        ws.column_dimensions[c].width = w
    title_block(ws, "All Funds in the Export",
                "Every fund with each period side by side. Blank where the fund is too young.")
    labels = [("Fund", "left"), ("Category", "left"), ("Score", "right"),
              ("Age yrs", "right"), ("1 Month", "right"), ("1 Year", "right"),
              ("2 Year", "right"), ("3 Year", "right"), ("5 Year", "right"),
              ("All Time", "right"), (f"3Y at/above {BEST_3Y:.0f}%", "center")]
    header_row(ws, 5, labels)
    row = 6
    ordered = sorted(funds, key=lambda r: (r[idx["Category"]],
                                           -(num(r[idx["3Y"]]) or -99)))
    for i, r in enumerate(ordered):
        fill = GREY if i % 2 else None
        v3 = num(r[idx["3Y"]])
        style(ws, f"B{row}", r[2], size=9.5, fill=fill)
        style(ws, f"C{row}", r[idx["Category"]], size=9.5, fill=fill)
        style(ws, f"D{row}", num(r[idx["ngenFundScore"]]), size=9.5,
              align="right", fmt="0.00", fill=fill)
        style(ws, f"E{row}", num(r[idx["Age (yrs)"]]), size=9.5,
              align="right", fmt="0.0", fill=fill)
        for j, c in enumerate(["1M!", "1Y", "2Y", "3Y", "5Y", "CAGR"]):
            style(ws, f"{get_column_letter(6 + j)}{row}", num(r[idx[c]]),
                  size=9.5, align="right", fmt=PCT, fill=fill)
        if v3 is not None:
            style(ws, f"L{row}", "Yes" if v3 >= BEST_3Y else "No", size=9.5,
                  align="center", bold=(v3 >= BEST_3Y),
                  color="2D6A3E" if v3 >= BEST_3Y else "A94442", fill=fill)
        row += 1
    last = row - 1
    ws.conditional_formatting.add(f"I6:I{last}", CellIsRule(
        operator="greaterThanOrEqual", formula=[str(BEST_3Y)],
        fill=PatternFill("solid", bgColor=GREEN)))
    for colL in "FGHIJK":
        ws.conditional_formatting.add(f"{colL}6:{colL}{last}", CellIsRule(
            operator="lessThan", formula=["0"],
            fill=PatternFill("solid", bgColor=RED)))
    ws.auto_filter.ref = f"B5:L{last}"
    ws.freeze_panes = "B6"
    return ws


def consistency_sheet(wb, idx, funds, cats):
    ws = wb.create_sheet("Consistency")
    for c, w in zip("ABCDEF", (2.5, 46, 26, 10, 34, 10)):
        ws.column_dimensions[c].width = w
    title_block(ws, "Which Funds Keep Appearing",
                "How many of the six periods each fund reaches the top 3 of its category.")
    hits, where = collections.Counter(), collections.defaultdict(list)
    size = collections.Counter(r[idx["Category"]] for r in funds)
    for col, label in PERIODS:
        for cat in cats:
            sel = [(num(r[idx[col]]), r[2]) for r in funds
                   if r[idx["Category"]] == cat]
            sel = [s for s in sel if s[0] is not None]
            sel.sort(key=lambda x: -x[0])
            for _, name in sel[:3]:
                hits[name] += 1
                where[name].append(label)
    cat_of_pre = {r[2]: r[idx["Category"]] for r in funds}
    header_row(ws, 5, [("Fund", "left"), ("Category", "left"),
                       ("In top 3", "center"), ("Periods", "left"),
                       ("Funds in category", "center")])
    row = 6
    cat_of = cat_of_pre
    for i, (name, n) in enumerate(sorted(
            hits.items(),
            key=lambda x: (-x[1], -size[cat_of_pre[x[0]]], x[0]))):
        fill = GREY if i % 2 else None
        cat = cat_of[name]
        real = size[cat] >= 5          # fewer than 5 funds = no real selection
        style(ws, f"B{row}", name, size=9.5, bold=(n >= 5 and real), fill=fill)
        style(ws, f"C{row}", cat, size=9.5, fill=fill)
        style(ws, f"D{row}", f"{n} of 6", size=9.5, align="center",
              bold=(n >= 5), color=NAVY if n >= 5 else "1A1A1A", fill=fill)
        style(ws, f"E{row}", ", ".join(where[name]), size=8.5,
              color="666666", fill=fill)
        style(ws, f"F{row}", size[cat], size=9.5, align="center",
              color="1A1A1A" if real else "A94442", fill=fill)
        row += 1
    row += 1
    ws.merge_cells(f"B{row}:F{row}")
    style(ws, f"B{row}",
          "Read the last column first. Where a category holds only three or four funds, "
          "being in the top three means nothing - it is everyone. Real selection happened "
          "only in Flexi Cap (12 funds), and in Large & Mid, Small Cap and Value (6 each).",
          size=9, wrap=True, color="A94442")
    ws.row_dimensions[row].height = 30
    ws.freeze_panes = "B6"
    return ws


def readme_sheet(wb, idx, funds, as_of):
    ws = wb.create_sheet("Read Me", 0)
    for c, w in zip("AB", (2.5, 104)):
        ws.column_dimensions[c].width = w
    title_block(ws, "Fund Ranking - How to Read This",
                f"Opulencia Capital Private Limited  |  ARN-207036  |  data as of {as_of}")
    neg1m = sum(1 for r in funds if (num(r[idx["1M!"]]) or 0) < 0)
    pos1y = sum(1 for r in funds if (num(r[idx["1Y"]]) or -1) > 0)
    best3 = sum(1 for r in funds if (num(r[idx["3Y"]]) or 0) >= BEST_3Y)
    notes = [
        ("What is in this workbook", True),
        ("One tab for each period - 1 Month, 1 Year, 2 Year, 3 Year, 5 Year and All Time - "
         "showing the top three funds in each of the nine categories. 'All Funds' has every "
         "fund with all periods side by side and a filter. 'Consistency' shows which funds "
         "keep reappearing.", False),
        (f"The {BEST_3Y:.0f}% rule", True),
        (f"A three-year return of {BEST_3Y:.0f}% or more is marked green and flagged Yes. "
         f"{best3} of {len(funds)} funds clear it.", False),
        ("What the market was doing", True),
        (f"All {neg1m} of {len(funds)} funds are negative over one month. On that tab 'top' "
         f"means least damaged, not good. Over one year only {pos1y} of {len(funds)} are positive.", False),
        ("Three things to check before using a ranking", True),
        ("1.  Four categories hold only three or four funds - Large Cap, Multi Cap, Focused and "
         "Mid Cap. There the top three is everyone, so the ranking carries no selection value. "
         "The 'Funds in category' column on the Consistency tab flags this in red.", False),
        ("2.  All-time CAGR is not comparable between funds. A six-year-old small cap fund and a "
         "thirty-year-old large cap fund have lived through different markets. Use the 3 Year and "
         "5 Year tabs to compare.", False),
        ("3.  Some newer funds have no five-year record and simply drop out of that tab. Their "
         "absence is not underperformance.", False),
        ("A note on what this is", True),
        ("These are past returns from a data export, nothing more. They say what happened, not "
         "what will. Expense ratio, fund manager tenure, portfolio concentration and the client's "
         "own goal all sit outside this sheet and matter as much as the numbers in it.", False),
    ]
    row = 5
    for text, is_head in notes:
        ws.merge_cells(f"B{row}:B{row}")
        if is_head:
            style(ws, f"B{row}", text, size=11, bold=True, color=NAVY)
            ws.row_dimensions[row].height = 22
        else:
            style(ws, f"B{row}", text, size=9.5, wrap=True)
            ws.row_dimensions[row].height = 15 + 11 * (len(text) // 100)
        row += 1
    row += 1
    style(ws, f"B{row}", "Mutual Fund investments are subject to market risk. Read all "
                         "scheme-related documents carefully.", size=8, color="8A8A8A")
    return ws


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    idx, funds = read_export(args.input)
    cats = sorted(set(r[idx["Category"]] for r in funds))
    as_of = funds[0][idx["As of"]]

    wb = Workbook()
    wb.remove(wb.active)
    for col, label in PERIODS:
        period_sheet(wb, idx, funds, col, label, cats)
    all_funds_sheet(wb, idx, funds)
    consistency_sheet(wb, idx, funds, cats)
    readme_sheet(wb, idx, funds, as_of)
    wb.save(args.out)
    print(f"{len(funds)} funds, {len(cats)} categories -> {args.out}")


if __name__ == "__main__":
    main()
