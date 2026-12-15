"""Excel projections and account-level monitoring for 0.4.0. No device access."""

from state import *
from datetime import date
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.utils.datetime import from_excel
from io import BytesIO
import base64, zlib

TAGS = ("实名", "未实名", "待确认")
HEADER = [
    "手机编号",
    "设备型号",
    "地区",
    "小红书账号",
    "实名状态",
    "小红书状态",
    "抖音账号",
    "抖音状态",
    "备注",
    "业务",
]
WATCH = [
    "手机编号 / 平台\n账号名称 / ID",
    "主页截图",
    "粉丝数",
    "近 5 条作品\n播放量 / 阅读量",
    "近 5 条互动及均值\n赞 / 评 / 藏 / 分享",
    "账号状态",
    "违规情况",
    "最近发布",
    "距今天数",
    "更新判断",
]
MASTER_HEAD = [
    "手机编号",
    "抖音账号",
    "抖音状态 /\n上次更新日期",
    "是否推流 /\n推流日期",
    "小红书账号",
    "小红书状态 /\n上次更新日期",
    "是否推流 /\n推流日期",
    "WiFi / 槽位",
    "IP / 地区或\n手机号 / 卡主",
    "到期日",
    "备注",
]
STATES = {
    "正常": ("DCFCE7", "166534"),
    "限流": ("FED7AA", "9A3412"),
    "违规": ("DC2626", "FFFFFF"),
    "封禁": ("7F1D1D", "FFFFFF"),
    "掉线": ("FEF3C7", "854D0E"),
    "未登录": ("FEF3C7", "854D0E"),
    "暂停运营": ("E2E8F0", "475569"),
    "未核实": ("FFFFFF", "475569"),
}
JUDGE = {
    "封禁": "下号处理",
    "未登录": "先恢复登录",
    "掉线": "先恢复登录",
    "违规": "先处理违规",
    "限流": "待评估",
    "暂停运营": "暂不安排",
}
PROVINCES = ("浙江", "上海", "湖北", "广东", "江苏", "其他", "待核实")
PLAT = (("抖音", 5, 1), ("小红书", 3, 4))
MARKER = r"<!-- ledger-views-v4 ([0-9a-f]{64}) ([A-Za-z0-9+/=]+) -->"


def baseline(log):
    m = re.search(MARKER, log)
    if not m:
        return None
    data = zlib.decompress(base64.b64decode(m[2]))
    require(sha(data) == m[1], "上次同步校验信息已损坏")
    return json.loads(data)


def closed_snapshot(obj):
    b = dump(obj).encode()
    return (
        "<!-- ledger-views-v4 "
        + sha(b)
        + " "
        + base64.b64encode(zlib.compress(b, 9)).decode()
        + " -->"
    )


def fp(x):
    return sha(txt(x).encode())[:24] if txt(x) else ""


def read_phone(sh):
    head = list(next(sh.iter_rows(min_row=7, max_row=7, values_only=True)))
    modern = head == HEADER
    require(modern or head == HEADER[:4] + HEADER[5:], "手机表表头错误")
    for row in sh.iter_rows(min_row=8, values_only=True):
        if row[0] is None:
            continue
        v = list(row)
        tag = txt(v.pop(4)) if modern else ""
        require(not tag or tag in TAGS, "实名状态不可识别 " + txt(v[0]))
        require(not tag or v[3], "无小红书账号却有实名属性 " + txt(v[0]))
        yield v, tag


def legacy_tag(v):
    text = txt(v)
    matches = set()
    if re.search(r"(?:^|[，,；。;\s])(?:未实名|非实名)(?:[，,；。;\s]|$)", text):
        matches.add("未实名")
    if re.search(
        r"(?:^|[，,；。;\s])(?:已?实名(?:[，,；。;\s]|$)|实名栏[：:]\s*[^，,；。;\s])",
        text,
    ):
        matches.add("实名")
    if re.search(
        r"是否实名|实名待|实名情况|实名[：:]?不详|实名栏[：:]?\s*(?:待|无|空|未|$)",
        text,
    ):
        return ""
    require(len(matches) < 2, "实名标记存在相反记录，请先确认")
    return next(iter(matches)) if matches else ""


def split_identity(v):
    seg = lines(v)
    tag = ""
    if len(seg) >= 3 and seg[-1] in TAGS:
        tag = seg.pop()
    return "\n".join(seg) or None, tag


def status_date(v):
    a, _, b = txt(v).partition("/")
    return a.strip(), b.strip()


def dateonly(v):
    if not v:
        return ""
    if isinstance(v, (int, float)):
        v = from_excel(v)
    if isinstance(v, datetime):
        v = v.date()
    return date.fromisoformat(str(v)).isoformat()


def datecell(v):
    return datetime.fromisoformat(dateonly(v)) if v else None


def badge(state, dt):
    return (state + ("/" + dateonly(dt) if dt else "")) or None


def rgbpage(s):
    if not s.sheet_properties.tabColor:
        s.sheet_properties.tabColor = rgb(
            {"家居": "2563EB", "调查": "0F766E", "夜场": "7C3AED"}.get(
                s.title, "1F4E78"
            )
        )
    t = s.sheet_properties.tabColor
    return t.rgb[-6:] if t and t.type == "rgb" else "1F4E78"


def block(
    s, i, j, v, bg="FFFFFF", ink="334155", bold=False, size=10, end=None, align="center"
):
    if end and end > j:
        s.merge_cells(start_row=i, end_row=i, start_column=j, end_column=end)
    c = s.cell(i, j)
    cellval(c, v)
    c.fill = color(bg)
    c.font = font(ink, bold, size)
    c.alignment = Alignment(
        horizontal=align,
        vertical="center",
        wrap_text=True,
        indent=1 if align == "left" else 0,
    )
    c.border = Border(bottom=Side(style="thin", color="FFE2E8F0"))
    return c


def set_contract(s, n):
    s.sheet_view.showGridLines = False
    s.freeze_panes = None
    s.auto_filter.ref = None
    s.conditional_formatting = ConditionalFormattingList()
    s.data_validations.dataValidation = []
    for col, d in list(s.column_dimensions.items()):
        if d.max and d.max > n:
            del s.column_dimensions[col]
    s.column_dimensions.group(letter(n + 1), "XFD", hidden=True)
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0


def header(s, i, fields):
    for j, label in enumerate(fields, 1):
        block(s, i, j, label, "1F4E78", "FFFFFF", True)
    s.row_dimensions[i].height = 38


def title(s, n, label):
    block(s, 1, 1, label, rgbpage(s), "FFFFFF", True, 14, n, "left")
    s.row_dimensions[1].height = 33


def state_rules(s, letter_, start, last):
    for text, pair in STATES.items():
        rule(
            s,
            f"{letter_}{start}:{letter_}{max(last,start)}",
            f'OR(${letter_}{start}="{text}",LEFT(${letter_}{start},{len(text)+1})="{text}/")',
            pair,
        )


def phone_sheet(w, phones, pages, marks, tags):
    cache = {}
    for idx, s in enumerate(w, 1):
        modern = s["E7"].value == "实名状态"
        old = {
            canon(s.cell(i, 1).value): snapshot(s, i, 10 if modern else 9)
            for i in range(8, s.max_row + 1)
        }
        if not modern:
            widths = [s.column_dimensions[letter(i)].width for i in range(1, 10)]
            widths.insert(4, 12)
        set_contract(s, 10)
        if not modern:
            for j, v in enumerate(widths, 1):
                s.column_dimensions[letter(j)].width = v
        clear(s, 1)
        title(s, 10, "手机账号对应表｜" + s.title)
        block(
            s,
            2,
            1,
            "小红书实名状态按账号 ID 记录。换手机保留原状态，换账号重新确认。",
            "EFF6FF",
            "334E68",
            False,
            10,
            10,
            "left",
        )
        s.row_dimensions[2].height = 24
        for j, t in ((1, "手机数量"), (3, "业务范围"), (5, "已填型号")):
            block(s, 4, j, t, "E2E8F0", "334155", True)
        block(s, 4, 4, s.title)
        s.row_dimensions[4].height = 25
        header(s, 7, HEADER)
        n = 7
        models = 0
        count = Counter()
        for k, v in phones.items():
            if pages[v[8]] != s.title:
                continue
            n += 1
            models += bool(v[1])
            rec = old.get(k)
            styles = list(rec[1]) if rec else None
            if styles and not modern:
                styles.insert(4, copy(styles[4]))
            tag = tags.get(k) if v[3] else None
            count[tag] += 1
            newrow(s, n, v[:4] + [tag] + v[4:], styles, rec[2] if rec else 54)
            s.cell(n, 1).number_format = "@"
            for c in s[n][:10]:
                if k in marks:
                    paint(c, PAL[marks[k]])
                elif (
                    c.fill.fgColor.value in ["FFDDEBF7", "FFFFF2CC", "FFFEF3C7"]
                    and k in marks.cleared
                ):
                    paint(c, ("FFFFFF", "334155"))
                if c.column == 5 and k not in marks:
                    paint(
                        c,
                        {
                            "实名": ("E0F2FE", "075985"),
                            "未实名": ("F1F5F9", "475569"),
                            "待确认": ("FFF7ED", "9A3412"),
                        }.get(tag, ("FFFFFF", "334155")),
                    )
            fit(s, n, 10, 55)
        for pos, col in [("B4", "A"), ("F4", "B")]:
            s[pos] = f"=COUNTA({col}8:{col}{max(8,n)})"
            s[pos].font = font("1F4E78", True)
            s[pos].alignment = Alignment(horizontal="center", vertical="center")
        block(
            s,
            4,
            7,
            "　".join(f"{z} {count[z]}" for z in TAGS),
            "F1F5F9",
            "334155",
            True,
            10,
            10,
        )
        for i in [3, 5, 6]:
            s.row_dimensions[i].height = 5
        cache[idx] = {"B4": n - 7, "F4": models}
    return cache


def region(cfg, v):
    if not v or "待核" in v or "待确认" in v or "未知" in v:
        return "待核实"
    for label, pattern in cfg["regions"].items():
        if re.search(pattern, v):
            return next((i for i in PROVINCES[:5] if i in label), "其他")
    return "其他"


def matrix(records, labels, tags, area, cfg, page):
    counter = Counter()
    seen = set()
    for k, (r, _, _) in records.items():
        if labels[k][0] != page or not r[4]:
            continue
        aid = parse_id(r[4])
        if not aid:
            continue
        require(aid not in seen, "重复小红书 ID")
        seen.add(aid)
        counter[tags.get(k) or "待确认", region(cfg, area.get(k))] += 1
    return [[counter[tag, g] for g in PROVINCES] for tag in TAGS]


def summary_row(s, grid):
    spans = [(1, 2), (3, 3), (4, 4), (5, 5), (6, 6), (7, 7), (8, 8), (9, 9), (10, 11)]
    total = [sum(v) for v in zip(*grid)]
    for i, (tag, cols) in enumerate(
        zip(["小红书账号"] + list(TAGS) + ["合计"], [list(PROVINCES)] + grid + [total]),
        4,
    ):
        for j, ((start, end), value) in enumerate(
            zip(spans, [tag] + cols + ["合计" if i == 4 else sum(cols)])
        ):
            bg, ink = (
                ("DCEAF6", "173B5D")
                if i == 4
                else (
                    ("DBEAFE", "1E40AF")
                    if i == 8 or j == 8
                    else ("F1F5F9", "334155") if i % 2 else ("FFFFFF", "334155")
                )
            )
            block(s, i, start, value, bg, ink, j in (0, 8) or i in (4, 8), 10, end)
        s.row_dimensions[i].height = 22


def master_sheet(w, rows, labels, seeds, tags, area, cfg, now):
    cache = {}
    for idx, s in enumerate(w, 1):
        set_contract(s, 11)
        clear(s, 1)
        title(s, 11, "业务总表｜" + s.title)
        ids = [k for k in rows if labels[k][0] == s.title]
        vs = [rows[k][0] for k in ids]
        cnt = Counter(labels[k][1] for k in ids)
        dy = sum(bool(parse_id(v[1])) for v in vs)
        red = sum(bool(parse_id(v[4])) for v in vs)
        block(
            s,
            2,
            1,
            f"手机 {len(ids)} 台　　抖音 {dy} 个　　小红书 {red} 个　　　"
            + "　　".join(f"{g} {cnt[g]} 台" for g in G),
            "EAF2FB",
            "1F4E78",
            True,
            10,
            11,
            "left",
        )
        s.row_dimensions[2].height = 25
        sts = Counter(status_date(r[q])[0] for r in vs for q in [2, 5] if r[q - 1])
        ads = sum(
            status_date(r[q])[0] in ("已推流", "是", "已推", "推流")
            for r in vs
            for q in [3, 6]
        )
        alarms = sum(sts[z] for z in ("限流", "违规", "封禁", "掉线", "未登录"))
        block(
            s,
            3,
            1,
            f'已知异常 {alarms} 个　　限流 {sts["限流"]}　　违规 / 封禁 {sts["违规"]+sts["封禁"]}　　掉线 / 未登录 {sts["掉线"]+sts["未登录"]}　　已登记推流 {ads} 个',
            "F8FAFC",
            "334155",
            False,
            10,
            8,
            "left",
        )
        s.row_dimensions[3].height = 25
        h = 5
        if red:
            summary_row(s, matrix(rows, labels, tags, area, cfg, s.title))
            h = 9
        else:
            s.row_dimensions[4].height = 6
        header(s, h, MASTER_HEAD)
        n = h
        endings = {}
        firsts = []
        for group in G:
            keys = [k for k in ids if labels[k][1] == group]
            n += 1
            band(s, n, seeds[s.title, group], group + " · " + str(len(keys)) + "台", 11)
            for k in keys:
                n += 1
                r, styles, height = rows[k]
                v = r.copy()
                if v[4] and tags.get(k):
                    v[4] += "\n" + tags[k]
                newrow(s, n, v, styles, height)
                s.cell(n, 1).number_format = "@"
                s.cell(n, 10).number_format = "yyyy-mm-dd"
                fit(s, n, 11, 55)
                if v[9] and v[8] and first(v[8]) not in endings:
                    endings[first(v[8])] = v[9]
                    firsts.append(n)
        block(s, 3, 9, "7天内到期 IP", "FEF3C7", "92400E", True, 10, 10)
        formula = (
            "+".join(f'COUNTIFS(J{i},">="&NOW(),J{i},"<"&TODAY()+8)' for i in firsts)
            or "0"
        )
        if len(formula) > 7800:
            formula = f'SUMPRODUCT((J{h+1}:J{n}>=TODAY())*(J{h+1}:J{n}<TODAY()+8)/COUNTIF(I{h+1}:I{n},I{h+1}:I{n}&""))'
        c = block(s, 3, 11, None, "FEF3C7", "92400E", True)
        c.value = "=" + formula
        cache[idx] = {
            "K3": sum(
                d >= now and (d.date() - now.date()).days <= 7 for d in endings.values()
            )
        }
        for col in ("C", "F"):
            state_rules(s, col, h + 1, n)
        rule(
            s,
            f"J{h+1}:J{n}",
            f"AND(ISNUMBER(J{h+1}),J{h+1}<NOW())",
            ("DC2626", "FFFFFF"),
        )
        rule(
            s,
            f"J{h+1}:J{n}",
            f"AND(ISNUMBER(J{h+1}),J{h+1}>=NOW(),J{h+1}<TODAY()+8)",
            ("FEF3C7", "92400E"),
        )
    return cache


def period(cfg, page):
    p = cfg.get("monitorDays", {}).get(page, [3, 7])
    require(
        len(p) == 2 and all(type(i) == int for i in p) and 0 < p[0] < p[1],
        "更新周期应为递增的正整数",
    )
    return p


def judge(st, day, today, cycle):
    if st in JUDGE:
        return JUDGE[st]
    if not day:
        return "日期待补"
    n = (today - date.fromisoformat(day)).days
    return (
        "日期异常"
        if n < 0
        else (
            "优先更新"
            if n >= cycle[1]
            else "建议更新" if n >= cycle[0] else "暂不需更新"
        )
    )


def formulas(i, cycle):
    d = f'=IF(OR(A{i}="",H{i}=""),"",TODAY()-INT(H{i}))'
    f = f'IF(H{i}="","日期待补",IF(I{i}<0,"日期异常",IF(I{i}>={cycle[1]},"优先更新",IF(I{i}>={cycle[0]},"建议更新","暂不需更新"))))'
    for key, v in JUDGE.items():
        f = f'IF(F{i}="{key}","{v}",{f})'
    return d, f'=IF(A{i}="","",{f})'


def aidkey(pl, ident, phone):
    return dump([pl, parse_id(ident) or "@" + canon(phone)])


def watcher_identity(v, modern):
    parts = lines(v)
    phone = parts.pop(0)
    tag = ""
    if modern:
        phone, pl = phone.split("｜", 1)
        require(pl in PL, "监看表平台异常")
        ident, tag = split_identity("\n".join(parts))
    else:
        phone = phone.removesuffix("号手机")
        pl = "抖音"
        ident = "\n".join(parts)
    require(
        ident and (parse_id(ident) or ident == "待补"), "监看表账号缺少 ID " + phone
    )
    return phone, pl, ident, tag


def watch_read(path, verify=False, cfg=None):
    w = load_workbook(path)
    records = {}
    mapping = {}
    for s in w:
        modern = s["J5"].value == WATCH[-1]
        require(modern or s["F5"].value == "距今天数", "监看表表头错误")
        if verify:
            require(modern and [c.value for c in s[5][:10]] == WATCH, "监看表列错误")
        for i in range(6, s.max_row + 1):
            if not s.cell(i, 1).value:
                continue
            row = [c.value for c in s[i]]
            phone, pl, ident, tag = watcher_identity(row[0], modern)
            key = aidkey(pl, ident, phone)
            require(key not in records, "监看账号重复 " + phone)
            mapping[s.title, i] = key
            if verify:
                require(
                    tuple(row[8:10]) == formulas(i, period(cfg, s.title)),
                    "监看自动公式不一致 " + phone,
                )
            comments = {
                str(j): s.cell(i, j).comment.text
                for j in (2, 3, 4, 5, 7)
                if s.cell(i, j).comment
            }
            records[key] = dict(
                phone=phone,
                pl=pl,
                page=s.title,
                ident=ident,
                tag=tag,
                state=txt(row[5] if modern else row[3]),
                date=dateonly(row[7] if modern else row[4]),
                fans=row[2] if modern else None,
                views=row[3] if modern else None,
                inter=row[4] if modern else None,
                violation=row[6] if modern else None,
                comments=comments,
            )
        for im in s._images:
            pos = im.anchor._from
            key = mapping.get((s.title, pos.row + 1))
            require(
                key and pos.col == 1 and "pic" not in records[key],
                "主页截图位置异常，请核对 " + s.title + " " + str(pos.row + 1),
            )
            records[key]["pic"] = im._data()
    return records


def build_watch(w, records, cfg, today):
    cache = {}
    for idx, s in enumerate(w, 1):
        s._images = []
        clear(s, 1)
        set_contract(s, 10)
        title(s, 10, "账号监看表｜" + s.title)
        rows = [v for v in records.values() if v["page"] == s.title]
        cycle = period(cfg, s.title)
        for j, width_ in enumerate((26, 24, 14, 26, 36, 14, 23, 16, 12, 16), 1):
            s.column_dimensions[letter(j)].width = width_
        dy = sum(r["pl"] == "抖音" and bool(parse_id(r["ident"])) for r in rows)
        red = sum(r["pl"] == "小红书" and bool(parse_id(r["ident"])) for r in rows)
        pics = sum(bool(r.get("pic")) for r in rows)
        block(
            s,
            2,
            1,
            f"登记 {len(rows)} 行　　抖音 {dy} 个　　小红书 {red} 个　　主页截图 {pics} 张　　待补 ID {len(rows)-dy-red} 个",
            "EAF2FB",
            "1F4E78",
            True,
            10,
            10,
            "left",
        )
        s.row_dimensions[2].height = 25
        block(
            s,
            3,
            1,
            f"满 {cycle[0]} 天建议更新，满 {cycle[1]} 天优先更新。异常状态优先。作品从新到旧排列，缺失值不参与均值。",
            "F1F5F9",
            "475569",
            False,
            10,
            10,
            "left",
        )
        s.row_dimensions[3].height = 23
        s.row_dimensions[4].height = 5
        header(s, 5, WATCH)
        cache[idx] = {}
        last = max(6, len(rows) + 5)
        for i, r in enumerate(rows or [None], 6):
            val = [None] * 10
            pic = None
            if r:
                phone, platform = r["phone"], r["pl"]
                day = r["date"]
                st = r["state"]
                tag = r["tag"]
                ident = (
                    phone
                    + "｜"
                    + platform
                    + "\n"
                    + r["ident"]
                    + ("\n" + tag if tag else "")
                )
                val = [
                    ident,
                    None,
                    r.get("fans"),
                    r.get("views"),
                    r.get("inter"),
                    st or None,
                    r.get("violation"),
                    datecell(day),
                    None,
                    None,
                ]
                pic = r.get("pic")
                if day:
                    cache[idx]["I" + str(i)] = (today - date.fromisoformat(day)).days
                cache[idx]["J" + str(i)] = judge(st, day, today, cycle)
            for j, v in enumerate(val, 1):
                bg = "F5F8FC" if i % 2 else "FFFFFF"
                fg = "334155"
                if r and j == 1:
                    bg, fg = (
                        ("EFF6FF", "1E40AF")
                        if platform == "抖音"
                        else ("FFF1F2", "9F1239")
                    )
                if j == 4 and "流量异常" in txt(v):
                    bg, fg = "FFF7ED", "9A3412"
                c = block(
                    s,
                    i,
                    j,
                    v,
                    bg,
                    fg,
                    j in (1, 9, 10),
                    10,
                    align="left" if j in (4, 5, 7) else "center",
                )
                if r and str(j) in r.get("comments", {}):
                    c.comment = Comment(r["comments"][str(j)], "台账")
            s.cell(i, 8).number_format = "yyyy-mm-dd"
            s.cell(i, 9).number_format = '0" 天"'
            s.cell(i, 9).value, s.cell(i, 10).value = formulas(i, cycle)
            if pic:
                image = Image(BytesIO(pic))
                ratio = min(144 / image.width, 164 / image.height)
                wid, hei = int(image.width * ratio), int(image.height * ratio)
                image.anchor = OneCellAnchor(
                    _from=AnchorMarker(
                        col=1,
                        row=i - 1,
                        colOff=pixels_to_EMU((168 - wid) // 2),
                        rowOff=pixels_to_EMU(6),
                    ),
                    ext=XDRPositiveSize2D(pixels_to_EMU(wid), pixels_to_EMU(hei)),
                )
                s.add_image(image)
            fit(s, i, 10, 134 if pic else 76)
        state_rules(s, "F", 6, last)
        for a, pair in {
            "暂不需更新": STATES["正常"],
            "建议更新": STATES["掉线"],
            "优先更新": STATES["限流"],
            "先恢复登录": STATES["掉线"],
            "待评估": STATES["限流"],
            "日期待补": STATES["暂停运营"],
            "日期异常": STATES["违规"],
            "下号处理": STATES["封禁"],
            "先处理违规": STATES["违规"],
            "暂不安排": STATES["暂停运营"],
        }.items():
            rule(s, f"J6:J{last}", f'$J6="{a}"', pair)
    return cache


def value_list(seq):
    require(
        isinstance(seq, list)
        and 1 <= len(seq) <= 5
        and all(v is None or type(v) == int and v >= 0 for v in seq),
        "每项提供最近 1 至 5 条非负整数，缺项用 null",
    )
    return seq


def render_seq(seq):
    vals = [v for v in value_list(seq) if v is not None]
    avg = round(sum(vals) / len(vals), 1) if vals else None
    return (
        " / ".join("—" if z is None else str(z) for z in seq)
        + "　均 "
        + (f"{avg:g}" if avg is not None else "—")
    )


def update_detail(r, options, today):
    day = dateonly(options.get("collected") or today)
    require(day <= today, "采集日期不能晚于今天")
    fields = options.get("fields", {})
    fields = json.loads(fields) if isinstance(fields, str) else fields
    require(isinstance(fields, dict) and fields, "缺少监看数据")
    valid = {
        "粉丝",
        "播放量",
        "阅读量",
        "点赞",
        "评论",
        "收藏",
        "分享",
        "违规情况",
        "主页截图",
        "流量异常",
        "状态",
        "最近发布",
        "实名状态",
    }
    require(set(fields) <= valid, "存在未知监看字段")
    require(not ("播放量" in fields and "阅读量" in fields), "每个平台使用一项浏览指标")
    comments = r.setdefault("comments", {})
    when = "采集 " + day

    def record(col, field, value):
        old = comments.get(str(col), "")
        m = re.match(r"采集 (\d{4}-\d\d-\d\d)", old)
        require(not m or m[1] <= day, "不能用旧资料覆盖较新的采集结果")
        r[field] = value
        comments[str(col)] = when

    if "粉丝" in fields:
        v = fields["粉丝"]
        require(type(v) == int and v >= 0, "粉丝数需要非负整数")
        record(3, "fans", v)
    if "违规情况" in fields:
        v = txt(fields["违规情况"])
        err_if_secret(v)
        require(v or options.get("confirm"), "清空违规详情需要确认")
        record(7, "violation", v or None)
    if "主页截图" in fields:
        p = Path(fields["主页截图"]).expanduser()
        require(
            p.is_file() and p.suffix.lower() in (".png", ".jpg", ".jpeg"),
            "需使用 PNG 或 JPEG 主页截图",
        )
        data = p.read_bytes()
        im = Image(BytesIO(data))
        require(im.format in ("jpeg", "png"), "截图格式与后缀不一致")
        record(2, "pic", data)
    if "播放量" in fields or "阅读量" in fields:
        earlier = "流量异常" in txt(r.get("views"))
        seq = fields.get("播放量", fields.get("阅读量"))
        s = render_seq(seq).replace("　均 ", "\n均值 ")
        record(4, "views", s + "\n" + day + ("\n流量异常" if earlier else ""))
    if "流量异常" in fields:
        require(type(fields["流量异常"]) == bool, "流量异常需要布尔值")
        r["views"] = (
            txt(r.get("views")).replace("流量异常", "").strip()
            + ("\n流量异常" if fields["流量异常"] else "")
            or None
        )
    ks = ("点赞", "评论", "收藏", "分享")
    if any(k in fields for k in ks):
        prior = {t[:2]: t[3:] for t in lines(r.get("inter")) if t[:2] in ks}
        out = []
        for k in ks:
            if k in fields:
                out.append(k + " " + render_seq(fields[k]) + "  " + day)
            elif k in prior:
                out.append(k + " " + prior[k])
        record(5, "inter", "\n".join(out))
    return fields


def metrics(r):
    return [fp(r.get(k)) for k in ["fans", "views", "inter", "violation"]] + [
        sha(r["pic"])[:24] if r.get("pic") else "",
        fp(dump(r.get("comments", {}))),
    ]


def normal_network(L, k):
    t = L.routeof(k)
    if not t:
        return None
    addr = L.routes[t][1]
    area = txt(L.inv[addr][4]) or "待核实"
    router, name = t.split("/")
    n = int(name[4:])
    wifi = L.slots[t]["current"][0] or "待核实"
    label = router.replace("软路由", "软")
    for ap, (lo, hi) in L.cfg["routers"][router[3:]].get("aps", {}).items():
        if lo <= n <= hi:
            return (
                f"{wifi}\n{label} {ap} Name{n-lo+1}\n全局 {name}",
                addr + "\n" + area,
                area,
            )
    return (f"{wifi}\n{label} {name}", addr + "\n" + area, area)


def normal_note(value):
    return "\n".join(x for x in lines(value) if x.rstrip("。") not in TAGS) or None


def remove_tag(v):
    return (
        re.sub(
            r"(^|[，；。\n ])(?:未实名|实名)(?=[。；\n，]|$)",
            lambda m: "" if m[1] == "，" else m[1],
            txt(v),
        )
        .replace("。。", "。")
        .strip()
        or None
    )


def clean_phone_note(v):
    # Keep the name after 实名栏 and any unrelated information, even in a network line.
    chunks = []
    for x in re.split("[；;。\n]", txt(v)):
        x = re.sub(r"^软路由\d+\s*/\s*Name\d+[，, ]*", "", x.strip())
        if (
            x
            and not re.match(
                r"^(?:WiFi[：:]|IP[：:]|软路由\d+\s*/\s*Name\d+$|原 IP 故障)", x, re.I
            )
            and x not in TAGS
        ):
            chunks.append(x)
    return "\n".join(dict.fromkeys(chunks))


class Daily:
    def __init__(self, L):
        self.L = L
        self.cfg = L.cfg
        self.base = baseline(L.store.log)
        self.migrating = not self.base
        self.today = L.now.date()
        self.conflicts = []
        self.pending = []
        self.unresolved = set()
        self.reg = {}
        self.mtag = {}
        self.fast = L.cmd in (
            "list-backend-tasks",
            "query-phone",
            "history",
            "list-alerts",
            "recommend-add-account",
            "compare-backend",
        )
        self.area = {}
        self.watch = {}
        self.dirtywatch = False
        if self.migrating:
            require(
                L.cmd == "migrate-layout"
                or L.cmd
                in (
                    "audit",
                    "list-backend-tasks",
                    "query-phone",
                    "history",
                    "list-alerts",
                    "recommend-add-account",
                    "compare-backend",
                ),
                "请先预演并执行 migrate-layout，保留原始文件",
            )
        if self.migrating and L.logins.get("viewVersion"):
            raise ValueError("同步基线丢失，请恢复根目录操作记录")
        for k, (v, _, _) in L.master.items():
            v[4], tag = split_identity(v[4])
            self.mtag[k] = tag
            if v[4]:
                self.reg[parse_id(v[4])] = L.in_tags.get(k, "")
        if self.fast:
            return
        self.watch = watch_read(
            L.store.files[MONITOR],
            not self.migrating and L.cmd != "migrate-layout",
            self.cfg,
        )
        self.original = deepcopy(self.watch)
        self.oldmap = {}
        require(
            L.phones.keys() == L.master.keys(),
            "手机编号与总表清单不符，请先核对增删或编号",
        )
        self.prepare(L.cmd in ("audit", "monitor-summary"))

    def rows(self):
        L = self.L
        for k, (m, _, _) in L.master.items():
            for pl, pj, mj in PLAT:
                if m[mj]:
                    yield k, m, pl, pj, mj, aidkey(pl, m[mj], k)

    def apply(self, k, pl, f, v):
        L = self.L
        p = L.phones[k]
        m = L.master[k][0]
        pj, mj = (3, 4) if pl == "小红书" else (5, 1)
        aid = parse_id(m[mj])
        st, day = status_date(m[mj + 1])
        page = L.labels[k][0]
        if f == "实名":
            require(pl == "小红书" and v in TAGS and aid, "需有效小红书 ID 和实名状态")
            self.reg[aid] = v
            L.edits.add("phones")
            L.real = True
        elif f == "名称":
            require(
                parse_id(v) == aid and len(lines(v)) == 2 and first(v),
                "请核实平台或账号 ID",
            )
            p[pj] = m[mj] = v
            L.edits.add("phones")
            L.real = True
        elif f == "状态":
            require(v in STATES or not v, "未知账号状态 " + v)
            m[mj + 1] = badge(v, day)
            if p[pj] and txt(p[pj + 1]) != v:
                p[pj + 1] = v or None
                L.edits.add("phones")
                L.real = True
        elif f == "日期":
            m[mj + 1] = badge(st, v)
        elif f == "推流":
            m[mj + 2] = v or None
        L.main.add(page)
        self.dirtywatch |= f != "推流"

    def values(self, k, m, pl, pj, mj, key, tag):
        return {
            "名称": txt(m[mj]),
            "状态": status_date(m[mj + 1])[0],
            "日期": status_date(m[mj + 1])[1],
            "实名": tag if pl == "小红书" else "",
            "推流": txt(m[mj + 2]),
        }

    def prepare(self, readonly):
        L = self.L
        first_run = self.migrating
        writing = not readonly
        seen = set()
        changed = []
        if first_run and writing:
            L.logins["viewVersion"] = 4
            L.edits.add("phones")
            L.main.update(L.pages.values())
            self.dirtywatch = True
            L.changed("升级五表布局，按平台和账号 ID 核对实名、地区、截图与状态")
        for t, route in L.routes.items():
            if not L.peers(t) or route[1] not in L.inv:
                continue
            area = txt(L.inv[route[1]][4])
            if not area or area in ("待核实", "未知"):
                continue
            if not route[2] and all(
                L.region(L.phones[k][2]) == L.region(area) for k in L.peers(t)
            ):
                self.pending.append(t + " 地区缺失")
                if writing:
                    route[2] = area
                    L.edits.add("routes")
                    L.changed(t + " 根据库存及手机登记补齐地区 " + area)
            elif route[2] and L.region(route[2]) != L.region(area):
                self.conflicts.append(dict(field=t + " 地区", sources=["库存", "路由"]))
        for k, m, pl, pj, mj, key in self.rows():
            p = L.phones[k]
            q = self.watch.get(key, {})
            aid = parse_id(m[mj])
            seen.add(key)
            require(parse_id(p[pj]) == aid, "账号 ID 跨表不符，请核对 " + k)
            require(
                not q or (canon(q["phone"]) == k and q["page"] == L.labels[k][0]),
                "监看表手机或业务不一致 " + k,
            )
            if not first_run:
                require(
                    q and key in self.base["accounts"],
                    "监看或基线缺少账号 " + k + " " + pl,
                )
            self.oldmap[key] = k
            if pl == "小红书":
                a = L.in_tags.get(k, "")
                b = self.mtag.get(k, "")
                if first_run:
                    vals = {
                        x
                        for x in (a, b, legacy_tag(p[7]), legacy_tag(m[10]))
                        if x and x != "待确认"
                    }
                    require(len(vals) <= 1, "实名依据冲突 " + k)
                    a = next(iter(vals), "待确认")
                    self.reg[aid] = a
                    if a != b:
                        self.pending.append(k + " 实名 " + a)
                    if writing:
                        m[10] = normal_note(m[10])
                        p[7] = remove_tag(p[7])
            vals = self.values(k, m, pl, pj, mj, key, self.mtag.get(k, ""))
            phone_state = txt(p[pj + 1])
            if phone_state in ("蓝V", "IP", "手机卡"):
                phone_state = ""
            if first_run and not writing:
                continue
            if first_run:
                old = vals["状态"] or q.get("state") or phone_state
                old = {"掉号": "未登录"}.get(old, old)
                evidence = {
                    ("未登录" if z == "掉号" else z)
                    for z in (vals["状态"], q.get("state"), phone_state)
                    if z and z != "未核实"
                }
                require(len(evidence) <= 1, "状态依据冲突 " + k)
                old = next(iter(evidence), old)
                if old:
                    self.apply(k, pl, "状态", old)
                if q.get("date") and not vals["日期"]:
                    self.apply(k, pl, "日期", q["date"])
                if q.get("date") and vals["日期"]:
                    require(q["date"] == vals["日期"], "迁移日期冲突 " + k)
                continue
            base = self.base["accounts"][key]
            src = {
                "手机": {
                    "名称": txt(p[pj]) or "待补",
                    "状态": phone_state if p[pj] else vals["状态"],
                },
                "总表": vals,
                "监看": {
                    "名称": q["ident"],
                    "状态": (
                        q["state"] if q["state"] != "未核实" or base["状态"] else ""
                    ),
                    "日期": q["date"],
                },
            }
            if pl == "小红书":
                src["手机"]["实名"] = a
                src["监看"]["实名"] = q["tag"]
            for field in vals:
                options = {source: d[field] for source, d in src.items() if field in d}
                delta = {s: v for s, v in options.items() if fp(v) != base[field]}
                if not delta:
                    continue
                rule_key = k + " " + pl + " " + field
                self.pending.append(rule_key)
                choices = set(delta.values())
                chosen = next(iter(choices))
                override = L.o.get("resolve", {})
                override = (
                    json.loads(override) if isinstance(override, str) else override
                )
                if rule_key in override:
                    require(
                        override[rule_key] in options,
                        "指定其中一个来源：手机、总表或监看",
                    )
                    chosen = options[override[rule_key]]
                elif (
                    len(choices) > 1
                    or not chosen
                    or (
                        field == "状态"
                        and (
                            (
                                chosen in ("正常", "未核实")
                                and base[field] in [fp(z) for z in JUDGE]
                            )
                            or chosen == "封禁"
                        )
                    )
                ):
                    self.conflicts.append(dict(field=rule_key, sources=list(delta)))
                    self.unresolved.add((key, field))
                    continue
                if writing:
                    if field == "状态" and "手机" in delta:
                        L.real = True
                        L.edits.add("phones")
                    self.apply(k, pl, field, chosen)
                    changed.append(rule_key)
            if metrics(q) != base["metrics"]:
                self.pending.append(k + " " + pl + " 监看数据")
                if writing:
                    self.dirtywatch = True
                    changed.append(self.pending[-1])
        require(not (set(self.watch) - seen), "存在无法归属的监看行，禁止丢弃截图")
        if not first_run:
            require(
                seen == set(self.base["accounts"]),
                "平台账号清单已被改动，需确认是否换号或下号",
            )
        if first_run and not writing:
            self.pending.append("需要迁移 0.4.0")
        if changed:
            L.changed("同步手动修改 " + str(len(changed)) + " 项", False)
        if self.conflicts:
            L.warnings.extend(
                x["field"] + " 有冲突，保留原值待确认" for x in self.conflicts
            )
        if not first_run:
            for sh in L.book[MASTER]:
                require(
                    (sh["A4"].value == "小红书账号")
                    == any(
                        L.labels[k][0] == sh.title and parse_id(m[4])
                        for k, (m, _, _) in L.master.items()
                    ),
                    "总表地区统计区异常 " + sh.title,
                )
                if sh["A4"].value == "小红书账号":
                    grid = matrix(
                        L.master,
                        L.labels,
                        {k: (v or "待确认") for k, v in self.mtag.items()},
                        {
                            k: (normal_network(L, k) or ("", "", ""))[2]
                            for k in L.phones
                        },
                        self.cfg,
                        sh.title,
                    )
                    if (
                        [
                            [sh.cell(i, j).value for j in range(3, 10)]
                            for i in range(5, 8)
                        ]
                        != grid
                        or [sh.cell(i, 10).value for i in range(5, 9)]
                        != [sum(g) for g in grid] + [sum(map(sum, grid))]
                        or [sh.cell(8, j).value for j in range(3, 10)]
                        != list(map(sum, zip(*grid)))
                    ):
                        self.pending.append(sh.title + " 分区统计待更新")
                        if writing:
                            L.main.add(sh.title)
                            L.changed(sh.title + " 刷新实名地区统计", False)
            for k, p in L.phones.items():
                m = L.master[k][0]
                net = normal_network(L, k)
                if net:
                    require(
                        m[7] == net[0] and m[8] == net[1],
                        "总表与路由、库存不一致 " + k + "，请先核对实际绑定",
                    )

    def update(self, o):
        L = self.L
        k = L.account(o)
        pl = o.get("platform")
        require(pl in PL, "指定平台")
        m = L.master[k][0]
        j = 4 if pl == "小红书" else 1
        ident = m[j]
        require(
            ident and parse_id(ident) and txt(o.get("id")) == parse_id(ident),
            "监看数据需匹配手机、平台、账号 ID",
        )
        key = aidkey(pl, ident, k)
        require(not any(key == x[0] for x in self.unresolved), "请先解决该账号冲突")
        r = self.watch.setdefault(key, {"comments": {}})
        previous = deepcopy(r)
        fields = update_detail(r, o, L.today)
        limit = self.cfg.get("lowTraffic", {}).get(L.labels[k][0])
        if limit is not None and "流量异常" not in fields:
            samples = fields.get("阅读量", fields.get("播放量", []))
            require(type(limit) in (float, int) and limit >= 0, "流量阈值无效")
            if (
                len(samples) == 5
                and None not in samples
                and sum(samples) / 5 < limit
                and "流量异常" not in r["views"]
            ):
                r["views"] += "\n流量异常"
        if r != previous:
            self.dirtywatch = True
            L.changed(k + " " + pl + " 更新监看资料", False)
        for label, f in (("状态", "状态"), ("最近发布", "日期"), ("实名状态", "实名")):
            if label not in fields:
                continue
            old = status_date(m[j + 1])
            v = txt(fields[label])
            before = {
                "日期": old[1],
                "状态": old[0],
                "实名": self.reg.get(parse_id(ident), ""),
            }[f]
            if before == v:
                continue
            require(
                v
                and (
                    o.get("confirm")
                    or not (
                        f == "状态"
                        and before in JUDGE
                        or f == "日期"
                        and before
                        and v < before
                    )
                ),
                "解除异常或回退日期需要确认",
            )
            self.apply(k, pl, f, v)
            L.changed(k + " " + pl + " 更新" + f, False)

    def rebuild(self):
        L = self.L
        records = {}
        self.tags = {}
        self.area = {}
        self.snapshot = {"accounts": {}, "version": 4}
        for k, p in L.phones.items():
            m = L.master[k][0]
            net = normal_network(L, k)
            if net:
                self.area[k] = net[2]
                if (m[7], m[8]) != net[:2]:
                    m[7], m[8] = net[:2]
                    L.main.add(L.labels[k][0])
            elif "密码" in txt(m[8]):
                raise ValueError("无网络绑定却有代理资料 " + k)
            if p[3]:
                self.tags[k] = self.reg.get(parse_id(p[3])) or "待确认"
        for k, m, pl, pj, mj, key in self.rows():
            page = L.labels[k][0]
            p = L.phones[k]
            tag = self.tags.get(k, "") if pl == "小红书" else ""
            st, day = status_date(m[mj + 1])
            q = deepcopy(self.watch.get(key, {}))
            q.setdefault("comments", {})
            require(
                not any(key == x[0] for x in self.unresolved) or k == self.oldmap[key],
                "冲突账号不能同时改编号",
            )
            locked = {f for a, f in self.unresolved if a == key}
            if p[pj] and "状态" not in locked and txt(p[pj + 1]) != st:
                p[pj + 1] = st or None
                L.edits.add("phones")
                L.real = True
            if pl == "小红书" and "实名" in locked:
                self.tags[k] = L.in_tags[k]
            q.update(phone=p[0], pl=pl, page=page)
            for name, field, val in [
                ("名称", "ident", m[mj]),
                ("状态", "state", st),
                ("日期", "date", dateonly(day)),
                ("实名", "tag", tag),
            ]:
                if name not in locked:
                    q[field] = (val or "未核实") if name == "状态" else val
            records[key] = q
            vals = self.values(k, m, pl, pj, mj, key, tag)
            self.snapshot["accounts"][key] = {
                f: self.base["accounts"][key][f] if f in locked else fp(v)
                for f, v in vals.items()
            }
            self.snapshot["accounts"][key]["metrics"] = metrics(q)
        require(
            all(key in records for key, f in self.unresolved),
            "冲突账号不能同时下号或替换",
        )
        self.mastertags = self.tags.copy()
        for key, f in self.unresolved:
            if f == "实名":
                k = self.oldmap[key]
                self.mastertags[k] = self.mtag[k]
        if (
            records != self.original
            or self.dirtywatch
            or self.migrating
            or L.config_grew
        ):
            L.mon.update(L.pages.values())
        else:
            L.mon.clear()
        for k, m, pl, pj, mj, key in self.rows():
            r = records[key]
            p = L.phones[k]
            st, day = status_date(m[mj + 1])
            if (key, "状态") not in self.unresolved:
                require(
                    (not p[pj] or txt(p[pj + 1]) == st)
                    and (st or "未核实") == r["state"],
                    "三表状态不同 " + k,
                )
            if (key, "日期") not in self.unresolved:
                require(dateonly(day) == r["date"], "总表与监看日期不同 " + k)
            if pl == "小红书" and (key, "实名") not in self.unresolved:
                require(
                    self.tags[k] == self.mastertags[k] == r["tag"]
                    and self.tags[k] in TAGS,
                    "实名不同步 " + k,
                )
        self.watch = records
        if L.main and self.unresolved:
            L.warnings.append("未结冲突保留分表原值，汇总以总表当前显示为准")

    def output(self):
        counts = {}
        for page in dict.fromkeys(self.L.pages.values()):
            c = Counter()
            for q in self.watch.values():
                if q["page"] != page:
                    continue
                c[judge(q["state"], q["date"], self.today, period(self.cfg, page))] += 1
                if q["state"] == "未核实":
                    c["状态未核实"] += 1
                if "流量异常" in txt(q.get("views")):
                    c["流量异常"] += 1
                if q["state"] in JUDGE and q["state"] != "暂停运营":
                    c["账号异常"] += 1
            counts[page] = dict(c)
        return {
            "monitor": counts,
            "manualChanges": self.pending,
            "conflicts": self.conflicts,
            "attention": [
                {
                    "phone": r["phone"],
                    "platform": r["pl"],
                    "status": r["state"],
                    "update": judge(
                        r["state"], r["date"], self.today, period(self.cfg, r["page"])
                    ),
                    "traffic": "流量异常" in txt(r.get("views")),
                }
                for r in self.watch.values()
                if r["state"] in JUDGE
                and r["state"] != "暂停运营"
                or "流量异常" in txt(r.get("views"))
            ],
        }
