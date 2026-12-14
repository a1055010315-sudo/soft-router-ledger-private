"""Reapply the current design to empty templates only."""

from layout import *


def refresh(folder):
    cfg = loadcfg({})
    for path in folder.glob("*.xlsx"):
        w = load_workbook(path)
        cache = {}
        if path.stem == LABEL["routes"]:
            table = {}
            for s in w:
                require(s.max_row == 67, "模板容量异常")
                for i in range(8, 68):
                    require(
                        not any(s.cell(i, j).value for j in [2, 3, 4, 5, 6, 8]),
                        "路由模板出现数据",
                    )
                    name = "Name" + str(i - 7)
                    table[s.title + "/" + name] = [
                        name,
                        None,
                        None,
                        None,
                        None,
                        None,
                        "空闲",
                        None,
                    ]
                s["A2"] = "空白底表模板｜槽位下方按平台显示次数，历史从启用日开始。"
            cache = route_format(w, table, {k: [0, 0] for k in table}, {})
        elif path.stem == LABEL["inventory"]:
            require(w.active.max_row == 13, "模板不能含库存")
            cache = inventory_format(w, {}, {}, {}, {}, cfg)
            w.active["A2"] = "空白底表模板｜地址、业务、抖音及小红书使用次数分行显示。"
            status_rules(w.active, 14, 14, 9, CATS)
        elif path.stem == LABEL["phones"]:
            for s in w:
                require(s.max_row == 7, "手机模板不能含数据")
                s["A2"] = "空白底表模板｜保留完整编号，账号昵称与 ID 分两行。"
                s.row_dimensions[7].height = 30
                for c in s[7]:
                    paint(c, (s.sheet_properties.tabColor.value[-6:], "FFFFFF"))
                    c.font = font("FFFFFF", True)
        else:
            for s in w:
                require(
                    s.max_row == (8 if path.name == MASTER else 6),
                    "总表或监看底表有数据",
                )
                s.sheet_properties.tabColor = rgb(
                    {"夜场": "7C3AED", "家居": "2563EB", "调查": "0F766E"}[s.title]
                )
                s.row_dimensions[5].height = 44
                if path.name == MASTER:
                    s.column_dimensions.group("L", "XFD", hidden=True)
                else:
                    require("TODAY" in s["F6"].value, "监看种子缺失")
                    s.row_dimensions[6].height = 120
        save_book(w, path, None, cache)


if __name__ == "__main__":
    refresh(TEMPLATES)
