"""Reapply the current design to empty templates only."""

from views import *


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
            require(all(s.max_row == 7 for s in w), "手机底表存在资料")
            cache = phone_sheet(w, {}, {}, Marks(), {})
        elif path.name == MASTER:
            rows, labels, seeds = master_records(w)
            require(not rows, "总表非空")
            cache = master_sheet(w, rows, labels, seeds, {}, {}, cfg, datetime.now())
        elif path.name == MONITOR:
            require(
                all(s.max_row == 6 and not s._images and not s["A6"].value for s in w),
                "监看底表非空",
            )
            cache = build_watch(w, {}, cfg, date.today())
        else:
            raise ValueError("未知模板")
        save_book(w, path, None, cache)


if __name__ == "__main__":
    refresh(TEMPLATES)
