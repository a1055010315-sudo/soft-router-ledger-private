"""Workbook projections. Data rows move with their existing styles, not column positions."""

from store import *
from copy import copy, deepcopy
from collections import Counter
from functools import lru_cache
import unicodedata, math
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Side, Border
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils import get_column_letter as letter
from openpyxl.utils.datetime import to_excel
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.dimensions import ColumnDimension
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.cell.cell import MergedCell

PAL = {
    "使用中": ("DCFCE7", "166534"),
    "已配置": ("E2E8F0", "334155"),
    "待核实": ("FEF3C7", "92400E"),
    "待释放": ("FEF3C7", "92400E"),
    "故障": ("DC2626", "FFFFFF"),
    "停用": ("7F1D1D", "FFFFFF"),
    "待操作": ("DDEBF7", "1E3A8A"),
}
for label in ["备用", "空闲", "关闭", "未设置"]:
    PAL[label] = ("F1F5F9", "475569")
RED = {"故障", "停用"}
G = ["普通IP", "蓝V", "手机卡"]
PL = ["小红书", "抖音"]
CATS = ["使用中", "备用", "待核实", "故障", "停用"]
DATE = 'yyyy-mm-dd"\n"hh:mm:ss'
NAV = ["A7", "C7", "E7", "G7", "A8", "E8", "G8"]
REG = [
    ("2563EB", "FFFFFF"),
    ("E0E7FF", "4338CA"),
    ("DCFCE7", "166534"),
    ("FFF1DA", "92400E"),
    ("FEE2E2", "9F1239"),
    ("E0F2FE", "075985"),
    ("F3E8FF", "6B21A8"),
]


def txt(v):
    return "" if v is None else str(v).strip()


def first(v):
    return txt(v).split("\n")[0].strip()


def lines(v):
    return txt(v).split("\n")


def canon(v):
    return txt(v).upper()


def rgb(cl):
    return "FF" + cl


@lru_cache(None)
def color(bg):
    return PatternFill("solid", fgColor=rgb(bg), bgColor=rgb(bg))


@lru_cache(None)
def font(fg, bold=False, size=10):
    return Font(name="Microsoft YaHei", size=size, bold=bold, color=rgb(fg))


def paint(c, pair):
    c.fill = color(pair[0])
    c.font = font(pair[1])


def cellval(c, v):
    c.value = v
    if isinstance(v, str):
        c.data_type = "s"


def rich(v, small, fg):
    return CellRichText(
        v + "\n",
        TextBlock(InlineFont(rFont="Microsoft YaHei", sz=9, color=rgb(fg)), small),
    )


def display(counts):
    return "抖" + str(counts[0]) + "｜红" + str(counts[1])


def width(t):
    return sum(2 if unicodedata.east_asian_width(c) in "FW" else 1 for c in t)


def fit(s, i, n, minimum=45):
    height = minimum
    for j in range(1, n + 1):
        c = s.cell(i, j)
        v = c.value
        if not v or c.data_type == "f":
            continue
        w = max(6, int(s.column_dimensions[letter(j)].width or 12) - 2)
        length = sum(max(1, math.ceil(width(row) / w)) for row in lines(v))
        height = max(height, 16 * length + 6)
    require(height <= 405, f"{s.title} 第{i}行内容过长，请缩短备注")
    s.row_dimensions[i].height = max(height, s.row_dimensions[i].height or 0)


def newrow(s, i, vs, styles=None, h=45):
    for j, v in enumerate(vs, 1):
        c = s.cell(i, j)
        if styles and styles[j - 1]:
            c._style = copy(styles[j - 1])
        else:
            c.font = font("334155")
            c.fill = color("FFFFFF")
            c.alignment = Alignment(
                horizontal="left" if j in (4, 6, 8, 9) else "center",
                vertical="center",
                wrap_text=True,
            )
            c.border = Border(bottom=Side(style="thin", color="FFE2E8F0"))
        cellval(c, v)
        if not c.alignment.wrap_text:
            al = copy(c.alignment)
            al.wrap_text = True
            c.alignment = al
    s.row_dimensions[i].height = h


def snapshot(s, i, n):
    return (
        [s.cell(i, j).value for j in range(1, n + 1)],
        [copy(s.cell(i, j)._style) for j in range(1, n + 1)],
        s.row_dimensions[i].height or 45,
    )


def clear(s, start):
    for m in list(s.merged_cells.ranges):
        if m.min_row >= start:
            s.unmerge_cells(str(m))
    if s.max_row >= start:
        s.delete_rows(start, s.max_row - start + 1)
    for n in list(s.row_dimensions):
        if n >= start:
            del s.row_dimensions[n]


def band(s, i, rec, title, n):
    vs, styles, h = rec
    newrow(s, i, [title] + [None] * (n - 1), styles, h)
    s.merge_cells(start_row=i, start_column=1, end_row=i, end_column=n)


def rule(s, sqref, formula, pair):
    s.conditional_formatting.add(
        sqref,
        FormulaRule(
            formula=[formula], fill=color(pair[0]), font=font(pair[1]), stopIfTrue=True
        ),
    )


def status_rules(s, start, end, n, states, regions=None, skip=None):
    col = letter(n - 1)
    last = letter(n)
    skip = skip or set()
    if end < start:
        return
    for k in ("停用", "故障"):
        rule(s, f"A{start}:{last}{end}", f'${col}{start}="{k}"', PAL[k])
    if regions:
        for x, pair in regions.items():
            rule(s, f"F{start}:F{end}", f'$F{start}="{x}"', pair)
    for k in states:
        if k not in RED:
            rule(s, f"{col}{start}:{col}{end}", f'${col}{start}="{k}"', PAL[k])


def patch_title(s, txt2):
    if s["A2"].value != txt2:
        cellval(s["A2"], txt2)


def route_format(w, routes, stats, marks):
    cache = {}
    for idx, s in enumerate(w, 1):
        s.conditional_formatting = ConditionalFormattingList()
        s.column_dimensions["A"].width = max(16, s.column_dimensions["A"].width)
        for c in s[7]:
            c.fill = color("2563EB")
            c.font = font("FFFFFF", True)
        s.row_dimensions[7].height = 31
        last = s.max_row
        count = Counter()
        empty = 0
        for i in range(8, last + 1):
            k = s.title + "/" + first(s.cell(i, 1).value)
            r = routes[k]
            status = r[6]
            count[status] += 1
            if not any(r[3:6]) and not r[1]:
                empty += 1
            mark = marks.get(k)
            shade = status if status in RED or status == "待释放" else mark
            for j, v in enumerate(r, 1):
                c = s.cell(i, j)
                cellval(c, v)
                tone = (
                    PAL[shade]
                    if shade
                    else PAL[status]
                    if j == 7 and status
                    else ("FFFFFF", "334155")
                )
                paint(c, tone)
                c.alignment = Alignment(
                    horizontal="left" if j == 8 else "center",
                    vertical="center",
                    wrap_text=True,
                )
                if j == 1:
                    c.value = rich(
                        v, display(stats[k]), "FFFFFF" if status in RED else "475569"
                    )
            fit(s, i, 8, 48)
        s["A5"] = "未设代理"
        s["B4"] = last - 7
        s["D4"] = f'=COUNTIF(G8:G{last},"使用中")'
        s["F4"] = f'=COUNTIF(G8:G{last},"关闭")'
        s["B5"] = f'=COUNTIFS(B8:B{last},"",D8:D{last},"",E8:E{last},"",F8:F{last},"")'
        cache[idx] = {"D4": count["使用中"], "F4": count["关闭"], "B5": empty}
        status_rules(
            s,
            8,
            last,
            8,
            ["使用中", "已配置", "空闲", "关闭", "待释放", "待核实", "未设置"],
        )
    return cache


def inventory_format(w, items, groups, stats, marks, cfg):
    s = w.active
    headers = [i for i in range(1, s.max_row + 1) if s.cell(i, 1).value == "IP/域名"]
    require(len(headers) == 2, "IP平台分区有误")
    seed = [(snapshot(s, i - 1, 9), snapshot(s, i, 9)) for i in headers]
    clear(s, 10)
    s.conditional_formatting = ConditionalFormattingList()
    regions = {v: REG[i] for i, v in enumerate(cfg["regions"])}
    regions["待核实"] = PAL["待核实"]
    for i, k in enumerate(NAV):
        s[k] = list(cfg["regions"])[i] if i < len(cfg["regions"]) else None
    i = 10
    ranges = []
    counts = Counter()
    areas = Counter()
    for part, (title, header) in enumerate(seed):
        band(s, i, title, PL[part] + "IP库存", 9)
        newrow(s, i + 1, *header)
        i += 2
        start = i
        for addr in sorted(
            (k for k in items if groups[k] == PL[part]),
            key=lambda k: CATS.index(items[k][7]),
        ):
            r = items[addr]
            state = r[7]
            counts[state] += 1
            areas[r[5]] += 1
            newrow(s, i, r, h=60)
            for j in range(1, 10):
                c = s.cell(i, j)
                c.number_format = DATE if j == 7 else "@"
                c.alignment = Alignment(
                    horizontal="left" if j == 9 else "center",
                    wrap_text=True,
                    vertical="center",
                )
                shade = state if state in RED else marks.get(addr)
                pair = (
                    PAL[shade]
                    if shade
                    else PAL[state]
                    if j == 8
                    else regions.get(r[5], ("FFFFFF", "334155"))
                    if j == 6
                    else ("FFFFFF", "334155")
                )
                paint(c, pair)
                if j == 1:
                    c.value = rich(
                        r[0],
                        display(stats[addr]),
                        "FFFFFF" if state in RED else "475569",
                    )
            fit(s, i, 9, 60)
            i += 1
        if i > start:
            ranges.append((start, i - 1))
        status_rules(s, start, i - 1, 9, CATS, regions)

    def total(col, val):
        return (
            "+".join(f"COUNTIF({col}{lo}:{col}{hi},{val})" for lo, hi in ranges) or "0"
        )

    s["B4"] = "=" + ("+".join(f"COUNTA(A{lo}:A{hi})" for lo, hi in ranges) or "0")
    cache = {"B4": len(items)}
    for pos, name in [
        ("D4", "使用中"),
        ("F4", "备用"),
        ("B5", "停用"),
        ("D5", "故障"),
        ("F5", "待核实"),
    ]:
        label = chr(ord(pos[0]) - 1) + pos[1]
        s[label]._style = copy(s["A5"]._style)
        s[label] = name
        s[pos]._style = copy(s["B4"]._style)
        s[pos] = "=" + total("H", '"' + name + '"')
        cache[pos] = counts[name]
        paint(s[label], PAL[name])
    for label in NAV:
        pos = chr(ord(label[0]) + 1) + label[1]
        s[pos] = f'=IF({label}="",0,{total("F", label)})'
        cache[pos] = areas[s[label].value] if s[label].value else 0
    cache["D8"] = len(items) - sum(
        cache[k] for k in ["B7", "D7", "F7", "H7", "B8", "F8", "H8"]
    )
    s["D8"] = "=B4-SUM(B7,D7,F7,H7,B8,F8,H8)"
    return {1: cache}


def phones_format(w, phones, pages, marks):
    cache = {}
    for idx, s in enumerate(w, 1):
        old = {
            canon(s.cell(i, 1).value): snapshot(s, i, 9)
            for i in range(8, s.max_row + 1)
        }
        clear(s, 8)
        n = 7
        models = 0
        for k, v in phones.items():
            if pages[v[8]] != s.title:
                continue
            n += 1
            models += bool(v[1])
            prior = old.get(k)
            newrow(s, n, v, prior[1] if prior else None, prior[2] if prior else 54)
            s.cell(n, 1).number_format = "@"
            for c in s[n][:9]:
                if k in marks:
                    paint(c, PAL[marks[k]])
                elif (
                    c.fill.fgColor.value in ["FFDDEBF7", "FFFFF2CC", "FFFEF3C7"]
                    and k in marks.cleared
                ):
                    paint(c, ("FFFFFF", "334155"))
            fit(s, n, 9)
        patch_title(
            s,
            f"{s.title}登记{n - 7}台，抖音{sum(bool(s.cell(j, 6).value) for j in range(8, n + 1))}个，小红书{sum(bool(s.cell(j, 4).value) for j in range(8, n + 1))}个。",
        )
        s["B4"] = f"=COUNTA(A8:A{max(n, 8)})"
        s["F4"] = f"=COUNTA(B8:B{max(n, 8)})"
        cache[idx] = {"B4": n - 7, "F4": models}
    return cache


def master_records(w):
    rows = {}
    labels = {}
    seeds = {}
    for s in w:
        label = None
        for i in range(6, s.max_row + 1):
            tok = txt(s.cell(i, 1).value)
            part = tok.split(" · ")[0]
            if part in G:
                label = part
                seeds[s.title, label] = snapshot(s, i, 11)
                continue
            if not tok:
                continue
            k = canon(tok)
            require(k not in rows and label, "总表编号重复或分区异常 " + k)
            rows[k] = snapshot(s, i, 11)
            labels[k] = (s.title, label)
    return rows, labels, seeds


def master_format(w, rows, labels, seeds, changed):
    for s in w:
        if s.title not in changed:
            continue
        clear(s, 6)
        i = 6
        counts = []
        for group in G:
            ids = [k for k in rows if labels[k] == (s.title, group)]
            counts.append(group + str(len(ids)) + "台")
            band(s, i, seeds[s.title, group], group + " · " + str(len(ids)) + "台", 11)
            i += 1
            for k in ids:
                newrow(s, i, *rows[k])
                s.cell(i, 1).number_format = "@"
                s.cell(i, 10).number_format = DATE
                fit(s, i, 11, 45)
                i += 1
        patch_title(s, s.title + str(i - 9) + "台　" + "　".join(counts))
        s.column_dimensions["A"].width = max(12, s.column_dimensions["A"].width)
        s.column_dimensions.group("L", "XFD", hidden=True)


def save_book(w, p, meta=None, caches=None):
    w.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True)
    w.save(p)
    pack(
        p, meta, {"xl/worksheets/sheet%d.xml" % i: v for i, v in (caches or {}).items()}
    )
