"""Local workbook operations. No network or router access."""

from state import *
import csv, subprocess, calendar
from datetime import timedelta
import traceback
from contextlib import closing

PHONE = [
    "手机编号",
    "设备型号",
    "地区",
    "小红书账号",
    "小红书状态",
    "抖音账号",
    "抖音状态",
    "备注",
    "业务",
]
FIELDS = {
    "抖音状态": 2,
    "抖音状态/上次更新日期": 2,
    "抖音是否推流/推流日期": 3,
    "小红书状态": 5,
    "小红书状态/上次更新日期": 5,
    "小红书是否推流/推流日期": 6,
}
READ = {
    "audit",
    "list-alerts",
    "query-phone",
    "list-backend-tasks",
    "history",
    "recommend-add-account",
    "compare-backend",
}


def entries(o):
    raw = (
        Path(o["entries-file"]).read_text("utf-8-sig")
        if o.get("entries-file")
        else o.get("entries")
    )
    return json.loads(raw) if isinstance(raw, str) else raw


def slotinfo(cfg, key):
    router, name = key.split("/")
    n = int(name[4:])
    rid = router[3:]
    for ap, (lo, hi) in cfg["routers"][rid].get("aps", {}).items():
        if lo <= n <= hi:
            return f"{ap} / Name{n - lo + 1}\nSK5 / {name}"
    return ""


def slotkey(cfg, o, prefix=""):
    rid = txt(o.get(prefix + "router")).removeprefix("软路由")
    m = re.fullmatch(r"(?:Name)?(\d+)", txt(o.get(prefix + "name")), re.I)
    require(rid in cfg["routers"] and m, "路由及 Name 不明确")
    router = cfg["routers"][rid]
    n = int(m[1])
    ap = txt(o.get(prefix + "ap")).upper()
    if ap:
        require(ap in router.get("aps", {}), "AP 未定义")
        lo, hi = router["aps"][ap]
        require(1 <= n <= hi - lo + 1, "AP 本地 Name 越界")
        n += lo - 1
    require(1 <= n <= router["slots"], "Name 范围错误")
    return f"软路由{rid}/Name{n}"


def dt(v):
    try:
        return datetime.fromisoformat(txt(v)).replace(microsecond=0)
    except ValueError:
        raise ValueError("到期时间格式无效")


def business_label(page):
    return page.replace("抖音调查", "调查").replace("小红书调查", "调查")


def iprows(sheet):
    part = -1
    for row in sheet.values:
        if row[0] == "IP/域名":
            part += 1
            continue
        if part < 0 or not row[0] or row[0] in ("抖音IP库存", "小红书IP库存"):
            continue
        require(len(row) == 9 and part < 2, "库存表头或分区错误")
        yield PL[part], list(row)
    require(part == 1, "库存平台分区不完整")


def token(r):
    return [first(r[0]), r[1], r[3:6]]


def dated(old, new, field):
    if field.endswith("状态") and new and "/" not in new and "/" in txt(old):
        return new + "/" + txt(old).split("/", 1)[1]
    return new or None


class Ledger:
    def __init__(self, root, cfg, cmd, o):
        self.cfg = cfg
        self.store = z = Store(root, cfg)
        self.now = z.now
        self.today = str(z.now.date())
        self.stamp = z.now.isoformat(timespec="seconds")
        self.cmd = cmd
        self.o = o
        self.book = {k: load_workbook(z.files[k]) for k in (*LABEL, MASTER)}
        self.inv = {}
        self.group = {}
        self.routes = {}
        self.phones = {}
        self.pages = {k: v["page"] for k, v in cfg["businesses"].items()}
        self.rules = cfg["businesses"]
        self.warnings = []
        self.edits = set()
        self.main = set()
        self.mon = set()
        self.notes = []
        self.real = False
        self.changes = []
        self.marks = Marks()
        self.imarks = {}
        self.rmarks = {}
        self.full = (
            cmd
            in [
                "audit",
                "migrate-layout",
                "sync-backend",
                "compare-backend",
                "init",
                "batch",
            ]
            or bool(o.get("full"))
            or z.initial
        )
        self.config_grew = False
        if cmd == "migrate-layout" and not z.initial:
            for name in [MASTER, "phones", MONITOR]:
                wb = self.book.get(name)
                known = (
                    wb.sheetnames
                    if wb
                    else load_workbook(z.files[name], read_only=False).sheetnames
                )
                missing = set(self.pages.values()) - set(known)
                require(
                    not (set(known) - set(self.pages.values())), "不能移除已有业务页"
                )
                if not missing:
                    continue
                seed = load_workbook(
                    TEMPLATES / ((LABEL[name] + ".xlsx") if name in LABEL else name)
                ).worksheets[0]
                if not wb:
                    wb = load_workbook(z.files[name])
                    self.book[name] = wb
                for page in sorted(missing):
                    sh = wb.create_sheet(page)
                    clone_template(seed, sh)
                    sh["A1"] = seed["A1"].value.split("｜")[0] + "｜" + page
                    if name == "phones":
                        sh["D4"] = page
                    if name == MASTER:
                        sh["A2"] = page + "0台　普通IP0台　蓝V0台　手机卡0台"
                self.edits.add(name)
                self.config_grew = True
            wb = self.book["routes"]
            for rid, settings in cfg["routers"].items():
                page = "软路由" + rid
                if page not in wb.sheetnames:
                    sh = wb.create_sheet(page)
                    clone_template(
                        load_workbook(TEMPLATES / "软路由台账.xlsx").worksheets[0], sh
                    )
                    clear(sh, 8)
                    sh["A1"] = "软路由台账｜" + page
                sh = wb[page]
                require(sh.max_row - 7 <= settings["slots"], "禁止删除已有槽位")
                for i in range(sh.max_row + 1, settings["slots"] + 8):
                    newrow(
                        sh,
                        i,
                        [
                            "Name" + str(i - 7),
                            None,
                            None,
                            None,
                            None,
                            None,
                            "空闲",
                            None,
                        ],
                    )
                    self.config_grew = True
                    self.edits.add("routes")
        for platform, r in iprows(self.book["inventory"].active):
            addr = first(r[0])
            require(addr not in self.inv, "库存 IP 重复 " + addr)
            r[0] = addr + "\n" + (lines(r[0])[1] if len(lines(r[0])) > 1 else "未分配")
            r[7] = {"待核验": "待核实"}.get(r[7], r[7])
            require(r[7] in CATS, "未知库存状态")
            self.inv[addr] = r
            self.group[addr] = platform
        for s in self.book["routes"]:
            require(
                s.title.removeprefix("软路由") in cfg["routers"],
                "配置缺少路由 " + s.title,
            )
            for v in list(s.values)[7:]:
                if not v[0]:
                    continue
                r = list(v)
                r[0] = first(r[0])
                k = s.title + "/" + r[0]
                require(k not in self.routes, "槽位重复 " + k)
                if r[1] == "1.1.1.1":
                    r[1] = None
                self.routes[k] = r
        expected = {
            f"软路由{rid}/Name{n}"
            for rid, v in cfg["routers"].items()
            for n in range(1, v["slots"] + 1)
        }
        require(expected == set(self.routes), "Name 不完整或配置错误")
        for s in self.book["phones"]:
            require(list(s.values)[6][:9] == tuple(PHONE), "手机表表头错误")
            for r in list(s.values)[7:]:
                if not r[0]:
                    continue
                k = canon(r[0])
                require(
                    k not in self.phones and self.pages.get(r[8]) == s.title,
                    "手机编号冲突或业务不符 " + k,
                )
                self.phones[k] = list(r)
        self.master, self.labels, self.seeds = master_records(self.book[MASTER])
        self.olds = deepcopy(self.master)
        if z.initial:
            self.parts = {
                k: {"kind": k, "schema": 2, "since": self.stamp} for k in LABEL
            }
            self.parts["inventory"].update(ips={}, blocked=[])
            self.parts["routes"].update(slots={}, wifi={}, mac={}, events=[])
            self.parts["phones"].update(events=[], requests={}, pending={})
        else:
            self.parts = deepcopy(z.parts)
        self.network = self.parts["routes"]
        self.slots = self.network["slots"]
        self.ipdata = self.parts["inventory"]
        self.logins = self.parts["phones"]
        self.pending = self.logins["pending"]
        self.todo = Tasks(z.todo, self.logins, z.initial)
        if z.initial:
            require(
                not any(
                    re.search(r"抖\d+｜红\d+", txt(r[0]))
                    for r in self.book["inventory"].active.values
                )
                or not self.inv,
                "发现已显示的平台次数但内部记录缺失，禁止重新初始化",
            )
            for addr, r in self.inv.items():
                self.ipdata["ips"][addr] = {}
                if r[7] == "停用":
                    self.ipdata["blocked"].append(addr)
                if "累计" in txt(r[8]):
                    r[8] = re.sub(r"(?m)^累计(\d+)次", r"旧版累计\1次", r[8])
            for k, r in self.routes.items():
                self.slots[k] = init_slot(*wireless(r[7]))
                if r[6] == "停用" and r[1] and r[1] not in self.ipdata["blocked"]:
                    self.ipdata["blocked"].append(r[1])
                if "待统一释放" in txt(r[7]) and not any(r[3:6]):
                    r[6] = "待释放"
                    self.release(
                        k, txt(r[7]).split(" ")[0] if "掉线下号" in txt(r[7]) else ""
                    )
                elif r[6] == "空闲" and r[1]:
                    r[6] = "已配置"
                elif r[6] in ("未设置", None) and not r[1]:
                    r[6] = "空闲"
            self.logins["baseline"] = self.links()
            self.network["initialNotes"] = {
                k: r[7] for k, r in self.routes.items() if r[7] and "密码" not in r[7]
            }
            self.ipdata["initialNotes"] = {
                k: r[8] for k, r in self.inv.items() if r[8] and "密码" not in r[8]
            }
        else:
            if self.config_grew:
                for t in set(self.routes) - self.slots.keys():
                    self.slots[t] = init_slot("", "")
            require(
                set(self.slots) == set(self.routes)
                and set(self.inv) <= set(self.ipdata["ips"]),
                "内部历史与可见资源不一致，禁止重置",
            )
            require(
                self.logins["config"] == sha(dump(self.cfg).encode())
                or cmd == "migrate-layout",
                "业务配置已变更，需先预演迁移",
            )
            require(
                self.logins["bindings"] == self.links(),
                "手机或网络绑定已在 Excel 外部更改，请先核对差异",
            )
        self.problems = self.inspect()
        self.before = deepcopy(self.links())
        self.todo.refresh(self.inv, self.now, cfg["expiryDays"])
        self.was_marks = self.getmarks()
        if z.initial:
            for addr in self.inv:
                if len(self.owners(addr)) > 1:
                    self.todo.put(
                        "duplicate:" + addr,
                        addr
                        + " 见于 "
                        + "、".join(self.owners(addr))
                        + "，集中清理时核实多余配置。",
                        "集中处理",
                        managed=True,
                        ip=addr,
                    )
        if any(
            t in warning
            for t in filter(None, [o.get("ip"), o.get("new-ip")])
            for warning in self.problems
        ):
            self.full = True

    def routeof(self, k):
        return next(
            (t for t, r in self.routes.items() if k in map(canon, r[3:6])), None
        )

    def owners(self, addr):
        return [t for t, r in self.routes.items() if r[1] == addr] if addr else []

    def peers(self, t):
        return [canon(x) for x in self.routes[t][3:6] if x]

    def links(self):
        ret = {}
        for k, v in self.phones.items():
            t = self.routeof(k)
            r = self.routes.get(t)
            h = self.slots.get(t, {})
            for platform, j in [("抖音", 5), ("小红书", 3)]:
                aid = parse_id(v[j])
                if aid:
                    ret[dump([platform, aid])] = [
                        k,
                        t,
                        r[1] if r else None,
                        h.get("gen"),
                        *h.get("current", ["", ""]),
                    ]
        return ret

    def inspect(self):
        ids = set()
        seen = set()
        warnings = []
        used = {}
        for k, p in self.phones.items():
            require(
                re.fullmatch(self.cfg["phonePattern"], txt(p[0])),
                "手机编号格式不符 " + k,
            )
            for j in [3, 5]:
                aid = parse_id(p[j])
                if aid:
                    require((j, aid) not in ids, "同平台账号ID重复 " + aid)
                    ids.add((j, aid))
        for t, r in self.routes.items():
            for k in self.peers(t):
                require(k in self.phones and k not in seen, "手机关联重复或无登记 " + k)
                seen.add(k)
                if r[1]:
                    require(
                        r[1] not in used or used[r[1]] == t,
                        "同一独立 IP 多槽有在册手机 " + r[1],
                    )
                    used[r[1]] = t
                    require(r[1] in self.inv, "使用中的 IP 不在库存 " + t)
            if r[6] == "待释放":
                require(
                    not self.peers(t) and "release:" + t in self.todo.tasks,
                    "待释放槽位与任务不一致 " + t,
                )
        for addr in self.inv:
            loc = self.owners(addr)
            if len(loc) > 1:
                warnings.append(
                    "重复配置，按手机区分占用，禁止新分配 " + addr + " " + ",".join(loc)
                )
        for k, task in self.pending.items():
            require(
                "route:" + k in self.todo.tasks and self.routes[k][1] == task["ip"],
                "未完成事项与槽位不一致 " + k,
            )
        for addr, r in self.inv.items():
            if (
                r[7] == "使用中"
                and not any(self.peers(t) for t in self.owners(addr))
                and not any(v.get("old") == addr for v in self.pending.values())
            ):
                warnings.append(addr + " 使用中但缺少已登记绑定")
            if r[7] == "备用" and any(
                self.peers(t) and t not in self.pending for t in self.owners(addr)
            ):
                raise ValueError(addr + " 备用 IP 与在用手机冲突")
        return warnings

    def check_views(self):
        require(self.master.keys() == self.phones.keys(), "总表手机清单与三表不一致")
        for k, row in self.phones.items():
            m = self.master[k][0]
            t = self.routeof(k)
            require(self.labels[k][0] == self.pages[row[8]], "业务分页不一致 " + k)
            for a, b in [(1, 5), (4, 3)]:
                require(
                    txt(m[a]) == txt(row[b]) or (m[a] == "待补" and not row[b]),
                    "总表账号不一致 " + k,
                )
            if not t:
                continue
            addr = self.routes[t][1]
            wi = self.slots[t]["current"][0]
            require(
                addr
                and first(m[8]).split(":")[0] == addr
                and m[9] == self.inv[addr][6],
                "总表线路或到期时间不一致 " + k,
            )
            require(
                addr in txt(row[7])
                and (not wi or wi in txt(m[7]) and wi in txt(row[7])),
                "手机或总表 WiFi、IP 未同步 " + k,
            )
        if self.full:
            for k, h in self.slots.items():
                require(h["gen"] < len(h["groups"]), "历史代次不完整 " + k)
            if not self.store.initial and not self.notes and not self.config_grew:
                for sh in self.book["routes"]:
                    for r in list(sh.values)[7:]:
                        h = self.slots[sh.title + "/" + first(r[0])]
                        require(
                            lines(r[0])[-1] == display(counter(h["groups"][h["gen"]])),
                            "槽位计数被改动",
                        )
                for _, row in iprows(self.book["inventory"].active):
                    require(
                        lines(row[0])[-1]
                        == display(counter(self.ipdata["ips"][first(row[0])])),
                        "库存计数被改动",
                    )

    def changed(self, note, real=True):
        self.real |= real
        if note not in self.notes:
            self.notes.append(note)

    def release(self, t, phone=""):
        r = self.routes[t]
        wi, ma = self.slots[t]["current"]
        prev = self.todo.tasks.get("release:" + t, {})
        addr = prev.get("ip") or r[1]
        phone = phone or prev.get("phone", "")
        stage = "待统一释放" if r[1] else "代理已撤，待关闭 WiFi"
        self.todo.put(
            "release:" + t,
            f"{t} {phone} {stage}。原 IP {addr or '未核实'}，WiFi {wi or '未核实'}，MAC {ma or '未核实'}。",
            "集中处理",
            managed=True,
            slot=t,
            ip=addr,
            wifi=wi,
            mac=ma,
            phone=phone,
            cleared=not r[1],
        )

    def getmarks(self):
        return {
            k: (v.get("phone"), v.get("ip"), v.get("color", "待操作"))
            for k, v in self.pending.items()
        }

    def count_changes(self):
        now = self.links()
        before = self.before
        for ident in set(before) | set(now):
            old = before.get(ident)
            cur = now.get(ident)
            if cur == old:
                continue
            platform, aid = json.loads(ident)
            self.logins["events"].append([self.stamp, platform, aid, old, cur])
            if not cur:
                continue
            k, t, addr, gen, wi, ma = cur
            if not t or t in self.pending:
                continue
            self.charge(k, t, addr, platform, aid, old)
        self.before = deepcopy(now)

    def charge(self, k, t, addr, platform, aid, old=None):
        h = self.slots[t]
        wi, ma = h["current"]
        old = old or [None] * 6
        if (
            addr
            and addr != old[2]
            and add_seen(self.ipdata["ips"][addr], platform, aid)
        ):
            self.edits.add("inventory")
        if [t, h["gen"]] != old[1:2] + old[3:4] and add_seen(
            h["groups"][h["gen"]], platform, aid
        ):
            self.edits.add("routes")
        for i, val, kind in [(4, wi, "wifi"), (5, ma, "mac")]:
            if (
                val
                and val != old[i]
                and add_seen(self.network[kind].setdefault(val, {}), platform, aid)
            ):
                self.edits.add("routes")

    def region(self, val):
        return next(
            (key for key, p in self.cfg["regions"].items() if re.search(p, txt(val))),
            val or "待核实",
        )

    def account(self, o):
        k = canon(o.get("phone"))
        require(
            k in self.phones
            and (not o.get("business") or o["business"] == self.phones[k][8]),
            "手机或业务不匹配 " + k,
        )
        return k

    def resource(self, addr):
        require(addr in self.inv, "库存缺少 " + txt(addr))
        return self.inv[addr]

    def available(self, addr, t=None, share=False):
        item = self.resource(addr)
        require(
            item[7] in (["备用", "使用中"] if share else ["备用"])
            and addr not in self.ipdata["blocked"],
            "该 IP 未确认可用、已占用、风险或停用",
        )
        require(
            isinstance(item[6], datetime) and item[6] > self.now, "有效期未知或已过期"
        )
        require(not set(self.owners(addr)) - {t}, "原槽尚有配置，需先按迁槽流程核实")
        require(
            not any(addr in (v.get("ip"), v.get("old")) for v in self.pending.values()),
            "IP 已预留",
        )
        return item

    def dirty(self, k):
        self.edits.add("phones")
        self.main.add(
            self.labels[k][0] if k in self.labels else self.pages[self.phones[k][8]]
        )

    def sync(self, k, network=False):
        p = self.phones[k]
        page = self.pages[p[8]]
        t = self.routeof(k)
        cfg = self.rules[p[8]]
        self.main.add(page)
        if k not in self.master:
            label = {"蓝V": "蓝V", "手机卡": "手机卡", "IP": "普通IP"}.get(
                p[6], "手机卡" if "手机号" in txt(p[7]) else "普通IP" if t else None
            )
            require(label, "没有分类依据")
            self.labels[k] = (page, label)
            self.master[k] = ([None] * 11, None, 60)
        m = self.master[k][0]
        m[0] = p[0]
        for j, col in [(5, 1), (3, 4)]:
            if txt(p[j]) != txt(m[col]) and not (not p[j] and m[col] == "待补"):
                if parse_id(m[col]) != parse_id(p[j]):
                    m[col + 1] = m[col + 2] = None
                m[col] = p[j]
                if j == 5:
                    self.mon.add(page)
        if network and t:
            r = self.routes[t]
            addr = r[1]
            inv = self.resource(addr)
            wifi = self.slots[t]["current"][0]
            ap = slotinfo(self.cfg, t)
            m[7] = (
                (wifi + "\n" + ap) if ap else (t.replace("/", " / ") + "\n" + wifi)
            ).strip()
            m[8] = addr + (
                ":" + txt(inv[1]) + "\n账号：" + txt(inv[2]) + "\n密码：" + txt(inv[3])
                if "密码：" in txt(m[8])
                else ""
            )
            m[9] = inv[6]
            previously = p[2]
            if cfg.get("region"):
                p[2] = cfg["region"]
            else:
                p[2] = inv[4]
            extra = [
                x
                for x in lines(m[10])
                if x
                and x not in self.cfg["regions"]
                and x not in (previously, p[2])
                and "故障" not in x
            ]
            m[10] = "\n".join(filter(None, [txt(p[2]), *extra]))
            prefix = f"WiFi：{wifi or '待核实'}；IP：{addr}。\n{t}。"
            retained = "\n".join(
                x
                for x in lines(p[7])
                if not re.search("WiFi|软路由|IP[：:]|原 IP 故障", x, re.I)
            )
            tag = re.search(r"(?<!未)实名|未实名", txt(p[7]))
            p[7] = prefix + (tag[0] + "。" if tag else "") + retained
            self.edits.add("phones")
        if cfg.get("classColumn") and p[6] in ["IP", "蓝V", "手机卡"]:
            self.labels[k] = (page, "普通IP" if p[6] == "IP" else p[6])
        if k in self.olds and m[1:3] != self.olds[k][0][1:3]:
            self.mon.add(page)

    def describe(self, t, msg):
        wi, ma = self.slots[t]["current"]
        self.routes[t][7] = f"WiFi：{wi or '未核实'}；MAC：{ma or '未核实'}。\n{msg}"
        self.edits.add("routes")

    def reserve(self, t, action, addr, k="", old="", source="", color="待操作"):
        require(t not in self.pending, "已有未完成任务 " + t)
        self.pending[t] = dict(
            action=action,
            ip=addr,
            phone=k,
            old=old,
            source=source,
            color=color,
            before={
                str(user): self.before.get(user)
                for user, rec in self.links().items()
                if rec[1] == t
            },
            priorNote=self.routes[t][7],
        )
        self.todo.put(
            "route:" + t,
            f"{t} {action} {k}，请核实 {addr} 后回告。",
            "等待回告",
            managed=True,
            slot=t,
            ip=addr,
        )
        self.describe(t, f"{k} {action}，待核实。")

    def settle(self, t):
        task = self.pending.pop(t, None)
        if not task:
            return
        addr = task["ip"]
        r = self.routes[t]
        require(r[1] == addr, "目标已变化，请先核对")
        if task["action"] == "核对":
            r[7] = task.get("priorNote")
            self.edits.add("routes")
            self.todo.finish("route:" + t, "已核实")
            self.marks.cleared.update(self.peers(t))
            self.changed(t + " 已核对", False)
            return
        inv = self.resource(addr)
        require(inv[7] not in RED, "风险 IP 不能消色")
        inv[7] = "使用中" if self.peers(t) else "备用"
        if task["action"] == "换IP":
            self.release_ip(
                task["old"], t + " 换线，旧 IP 已撤下。", task.get("keep", False)
            )
        if self.peers(t):
            inv[0] = (
                addr
                + "\n"
                + "、".join(dict.fromkeys(self.phones[k][8] for k in self.peers(t)))
            )
            inv[8] = (
                t
                + "，当前手机 "
                + "、".join(self.phones[k][0] for k in self.peers(t))
                + "。"
            )
        self.edits.add("inventory")
        r[6] = "使用中" if self.peers(t) else "已配置"
        self.describe(t, task["action"] + "已核对。")
        self.todo.finish("route:" + t, "已核实")
        for k in self.peers(t):
            self.marks.cleared.add(k)
            self.dirty(k)
            for ident, lnk in self.links().items():
                if lnk[0] == k:
                    self.charge(
                        k, t, addr, *json.loads(ident), task["before"].get(ident)
                    )
        if task["phone"]:
            self.marks.cleared.add(task["phone"])
        self.changed(t + task["action"] + "已核对", False)

    def setpair(self, t, o):
        if change_pair(self.slots[t], o.get("wifi"), o.get("mac"), self.stamp):
            self.edits.add("routes")
            self.describe(t, "已核对无线配置。")
            self.changed(t + " 无线资料已更新")
            for k in self.peers(t):
                self.sync(k, True)

    def fields(self, cmd, o):
        for e in entries(o) or [o]:
            k = self.account(e)
            p = self.phones[k]
            m = self.master[k][0]
            fields = e["fields"]
            if isinstance(fields, str):
                fields = json.loads(fields)
            require(isinstance(fields, dict) and fields, "缺少字段")
            for field, value in fields.items():
                require(
                    value == None
                    or isinstance(value, str)
                    and not value.startswith("="),
                    "资料只接受文本",
                )
                value = txt(value) or None
                if cmd == "update-master-fields":
                    require(field in FIELDS, "不支持的总表字段")
                    j = FIELDS[field]
                    v = dated(m[j], value, field)
                    if m[j] == v:
                        continue
                    m[j] = v
                    self.main.add(self.labels[k][0])
                    if j == 2:
                        self.mon.add(self.labels[k][0])
                else:
                    require(field in PHONE[1:8], "请通过专用命令修改编号或业务")
                    j = PHONE.index(field)
                    if txt(p[j]) == txt(value):
                        continue
                    if j == 6 and self.rules[p[8]].get("classColumn") and value:
                        require(
                            value in ("IP", "蓝V", "手机卡"), "实际抖音状态写业务总表"
                        )
                    p[j] = value
                    self.dirty(k)
                    self.sync(k)
                    if j in [4, 6] and not (
                        j == 6 and self.rules[p[8]].get("classColumn")
                    ):
                        ix = 2 if j == 6 else 5
                        m[ix] = dated(m[ix], value, field)
                    if j == 7 and "手机号" in txt(value) and not self.routeof(k):
                        m[8] = "\n".join(
                            x for x in lines(value) if x.startswith(("手机号", "卡主"))
                        ).replace("手机号：", "")
                        self.labels[k] = (self.pages[p[8]], "手机卡")
                self.changed(p[8] + k + " 更新" + field)

    def add_ips(self, o):
        platform = o.get("platform", "小红书").replace("专用", "")
        require(platform in PL, "库存平台错误")
        raw = (
            Path(o["entries-file"]).read_text("utf-8-sig")
            if o.get("entries-file")
            else o["entries"]
        )
        added = []
        for line in raw.splitlines():
            if not line.strip():
                continue
            parts = list(map(txt, line.split("|")))
            require(len(parts) in (5, 6) and all(parts[:5]), "IP资料不全")
            addr, port, user, password, expiry = parts[:5]
            reg = parts[5] if len(parts) == 6 else o.get("region", "待核实")
            require(
                "." in addr and port.isdigit() and 0 < int(port) < 65536,
                "地址或端口格式错误",
            )
            require(addr not in self.ipdata["blocked"], "已停用 IP 不可重新分配")
            if addr in self.inv:
                require(
                    self.inv[addr][1:4] == [port, user, password]
                    and self.inv[addr][6] == dt(expiry)
                    and self.group[addr] == platform,
                    "重复IP资料不一致",
                )
                continue
            self.inv[addr] = [
                addr + "\n" + (o.get("business") or "未分配"),
                port,
                user,
                password,
                reg,
                self.region(reg),
                dt(expiry),
                "备用" if reg != "待核实" else "待核实",
                None,
            ]
            self.group[addr] = platform
            self.ipdata["ips"].setdefault(addr, {})
            added.append(addr)
        if added:
            self.edits.add("inventory")
            self.changed(f"新增{len(added)}条{platform}线路")

    def release_ip(self, addr, reason, available=True):
        if addr not in self.inv or any(self.peers(t) for t in self.owners(addr)):
            return
        item = self.inv[addr]
        if item[7] in RED:
            return
        item[7] = (
            "备用"
            if available and isinstance(item[6], datetime) and item[6] > self.now
            else "待核实"
        )
        item[8] = reason
        self.edits.add("inventory")

    def unbind(self, k, reason):
        t = self.routeof(k)
        if not t:
            return
        require(t not in self.pending, "存在待办，请先取消或核实")
        r = self.routes[t]
        old = r[1]
        peers = [y for y in self.peers(t) if y != k]
        r[3:6] = [self.phones[y][0] for y in peers] + [None] * (3 - len(peers))
        self.edits.add("routes")
        if reason == "封禁":
            require(
                not peers or self.o.get("confirm-shared"),
                "封禁线路仍有共用手机，请先确认影响范围",
            )
            if old and old not in self.ipdata["blocked"]:
                self.ipdata["blocked"].append(old)
            if old in self.inv:
                self.inv[old][7:] = ["停用", k + " 封禁下号，停用原 IP。"]
                self.edits.add("inventory")
            r[6] = "停用"
            self.describe(t, k + " 封禁下号，保留历史标记。")
            self.todo.put(
                "risk:" + t,
                t + f" {k} 封禁，集中核查保留配置。",
                "集中处理",
                managed=True,
                slot=t,
            )
        elif peers:
            self.describe(t, k + " 已解绑，其余手机继续使用。")
            if old in self.inv and self.inv[old][7] == "使用中":
                self.inv[old][8] = (
                    t
                    + "，当前手机 "
                    + "、".join(self.phones[y][0] for y in peers)
                    + "。"
                )
                self.edits.add("inventory")
        else:
            self.release_ip(old, f"{k} {reason}，{t} 待统一释放。")
            if r[6] not in RED:
                r[6] = "待释放"
                self.release(t, k)
            self.describe(t, f"{k} {reason}，待统一释放。")

    def offboard(self, o, reason):
        require(reason in ["掉线", "封禁", "消耗", "下号"], "需要明确下号原因")
        k = canon(o.get("phone"))
        if k not in self.phones:
            require(
                any(
                    e[0] == "下号" and e[1] == k and e[2] == reason
                    for e in self.logins.get("removed", [])
                ),
                "没有对应手机",
            )
            return
        self.account(o)
        p = self.phones[k]
        part = o.get("platform")
        t = self.routeof(k)
        if o.get("router"):
            require(t == slotkey(self.cfg, o), "下号槽位不匹配")
        if part:
            require(part in PL, "未知平台")
            j = 3 if part == "小红书" else 5
            if not p[j]:
                return
            if (
                p[8]
                and (p[8] in self.rules)
                and (
                    p[5 if j == 3 else 3]
                    or not o.get("whole-phone")
                    and reason != "封禁"
                )
            ):
                if reason == "封禁" and t:
                    r = self.routes[t]
                    addr = r[1]
                    require(o.get("confirm-shared"), "封禁影响保留的网络，请先核实共用")
                    self.ipdata["blocked"].append(addr)
                    self.inv[addr][7] = "停用"
                    r[6] = "停用"
                    self.edits.update(["inventory", "routes"])
                    self.todo.put(
                        "risk:" + t,
                        t + " 封禁关联线路仍有绑定，待核查。",
                        "集中处理",
                        managed=True,
                        slot=t,
                    )
                p[j] = None
                if j != 5 or not self.rules[p[8]].get("classColumn"):
                    p[j + 1] = None
                self.dirty(k)
                self.sync(k)
                self.changed(k + " 仅移除" + part)
                return
        self.unbind(k, reason)
        self.dirty(k)
        self.logins.setdefault("removed", []).append(
            ["下号", k, reason, self.stamp, p[8], parse_id(p[3]), parse_id(p[5])]
        )
        self.mon.add(self.labels[k][0]) if p[5] else None
        del self.phones[k], self.master[k], self.labels[k]
        self.changed(p[8] + k + " " + reason + "下号" + ("，原槽 " + t if t else ""))

    def onboard(self, o, move=False):
        k = canon(o.get("phone"))
        require(k, "缺少手机编号")
        t = slotkey(self.cfg, o, "to-" if move else "")
        r = self.routes[t]
        old = self.routeof(k)
        p = self.phones.get(k)
        biz = o.get("business") or (p[8] if p else None)
        require(biz in self.rules and (not p or p[8] == biz), "业务不匹配")
        addr = o.get("ip") or r[1]
        require(addr and (not r[1] or addr == r[1]), "当前IP与指定IP不同")
        require(not old or move or old == t, "已有绑定，请使用迁槽")
        if old == t:
            if o.get("confirm") and t in self.pending and self.pending[t]["phone"] == k:
                self.settle(t)
            if o.get("fields"):
                self.fields("update-phone-fields", o)
            return
        if move:
            require(old, "没有原槽位")
        require(
            r[6] not in RED | {"待释放", "关闭", "待核实"} and t not in self.pending,
            "目标槽不可用或已有待办",
        )
        peers = self.peers(t)
        require(
            not peers
            or o.get("share")
            and len(peers) < self.cfg["capacity"]
            and all(self.phones[peer][8] == biz for peer in peers),
            "已有占用，请明确共用及容量",
        )
        same_ip = move and old and self.routes[old][1] == addr
        if same_ip:
            require(
                o.get("source-cleared")
                and self.peers(old) == [k]
                and self.owners(addr) == [old]
                and not peers,
                "原槽需确认撤下且不能有其他手机",
            )
            item = self.available(addr, old, True)
        else:
            item = self.available(addr, t, bool(peers))
        require(self.group[addr] == self.rules[biz]["platform"], "IP平台与业务不匹配")
        prior_phone = deepcopy(p)
        prior_master = deepcopy(self.master[k][0]) if p else None
        self.setpair(t, o)
        prev_addr = r[1]
        created = not p
        if not p:
            p = [txt(o["phone"])] + [None] * 7 + [biz]
            self.phones[k] = p
        if move:
            self.unbind(k, "迁槽")
            if same_ip:
                self.release_done(old, bool(o.get("wifi-closed")))
                self.inv[addr][7] = "使用中"
        if self.rules[biz].get("classColumn") and not p[6]:
            p[6] = "IP"
        r[1:3] = [addr, item[4]]
        r[3 + len(peers)] = p[0]
        r[6] = "使用中" if peers else "已配置"
        self.dirty(k)
        self.sync(k, True)
        self.reserve(t, "迁槽" if move else "上号", addr, k, source=old or "")
        self.pending[t].update(
            old=prev_addr,
            created=created,
            priorPhone=prior_phone,
            priorMaster=(
                [
                    prior_master[7],
                    first(prior_master[8]),
                    txt(prior_master[9]),
                    prior_master[10],
                ]
                if prior_master
                else None
            ),
        )
        self.changed(f"{biz}{k} 登记到 {t}")
        if o.get("fields"):
            self.fields("update-phone-fields", o)
        if o.get("confirm"):
            self.settle(t)

    def replace(self, t, addr, o):
        r = self.routes[t]
        old = r[1]
        if old == addr:
            if (
                o.get("confirm")
                and t in self.pending
                and self.pending[t]["action"] == "换IP"
            ):
                self.settle(t)
            return
        require(
            r[6] not in ("停用", "关闭", "待释放") and t not in self.pending,
            "槽位停用、关闭或有未完成任务",
        )
        item = self.resource(addr)
        sources = self.owners(addr)
        if sources:
            src = slotkey(self.cfg, o, "from-") if o.get("from-router") else None
            require(
                sources == [src]
                and o.get("source-cleared")
                and not self.peers(src)
                and src not in self.pending
                and self.routes[src][6] not in RED,
                "新IP已配置，需核准原槽已撤下且无共用",
            )
            s = self.routes[src]
            s[1:3] = [None, None]
            s[6] = (
                "待释放"
                if "release:" + src in self.todo.tasks and not o.get("wifi-closed")
                else ("关闭" if o.get("wifi-closed") else "空闲")
            )
            if s[6] == "待释放":
                self.release(src, self.todo.tasks["release:" + src].get("phone", ""))
            else:
                self.todo.finish("release:" + src, "原代理已撤下")
            self.describe(src, "代理已迁至 " + t + "。")
        self.available(addr, t)
        require(
            old not in self.inv or self.group[old] == self.group[addr], "库存平台不匹配"
        )
        if old in self.inv and self.inv[old][5] != item[5]:
            require(o.get("allow-region-change"), "换线涉及地区变化，需确认")
        r[1:3] = [addr, item[4]]
        r[6] = "已配置"
        for k in self.peers(t):
            self.sync(k, True)
        self.reserve(t, "换IP", addr, old=old, color="待核实")
        self.pending[t]["keep"] = bool(o.get("keep-ip"))
        self.changed(f"{t} 由 {old or '空槽'} 换为 {addr}")
        if o.get("confirm"):
            self.settle(t)

    def fault(self, addr, reason, status="故障"):
        item = self.resource(addr)
        require(item[7] != "停用" or status == "停用", "停用资源不能自动降级")
        if item[7] == status:
            return
        err_if_secret(reason)
        item[7:] = [status, reason]
        self.edits.add("inventory")
        self.changed(addr + " " + status)
        if status == "停用":
            self.ipdata["blocked"].append(addr)
        for t in self.owners(addr):
            r = self.routes[t]
            r[6] = status
            self.describe(t, reason)
            for k in self.peers(t):
                self.phones[k][7] = (
                    txt(self.phones[k][7]) + "\n原 IP " + status + "，需换 IP。"
                )
                self.dirty(k)
                self.master[k][0][10] = (
                    txt(self.master[k][0][10]) + "\n原 IP " + status + "，需换 IP。"
                )

    def repair(self, addr):
        item = self.resource(addr)
        require(item[7] == "故障", "仅可结清已修复故障")
        owners = self.owners(addr)
        item[7:] = [
            "使用中" if any(self.peers(t) for t in owners) else "备用",
            "故障修复，已复核。",
        ]
        self.edits.add("inventory")
        for t in owners:
            r = self.routes[t]
            require(r[6] != "停用", "停用不能随故障清除")
            r[6] = "使用中" if self.peers(t) else "已配置"
            self.describe(t, "故障已修复。")
            for k in self.peers(t):
                self.dirty(k)
                for row, i in [(self.phones[k], 7), (self.master[k][0], 10)]:
                    row[i] = txt(row[i]).replace("原 IP 故障，需换 IP。", "").strip()
        self.changed(addr + " 故障已复核修复", False)

    def sync_backend(self, o, compare=False):
        records = entries(o) or []
        for rid in self.cfg["routers"]:
            file = o.get("backend-route" + rid)
            if not file:
                continue
            file = Path(file)
            if file.suffix.lower() == ".xlsx":
                vals = list(load_workbook(file, data_only=True).active.values)
            else:
                vals = list(csv.reader(file.read_text("utf-8-sig").splitlines()))
            header = next(
                (i for i, r in enumerate(vals) if "ID" in r and "代理IP" in r), None
            )
            require(header != None, "后台文件缺少 ID 或代理IP")
            for row in vals[header + 1 :]:
                a = dict(zip(vals[header], row))
                if not a.get("ID"):
                    continue
                if "代理IP" not in a:
                    raise ValueError("后台导出的代理列不完整")
                records.append(
                    dict(
                        router=rid,
                        name=a["ID"],
                        ip=a["代理IP"],
                        wifi=a.get("SSID"),
                        mac=a.get("MAC Address", a.get("MAC")),
                    )
                )
        require(records and isinstance(records, list), "请提供已确认来源的后台导出")
        seen = set()
        snap = {}
        for e in records:
            t = slotkey(self.cfg, e)
            require(t not in seen, "后台槽位重复 " + t)
            seen.add(t)
            snap[t] = e
        # Resolve released sources before new destinations regardless of export order.
        targets = Counter(
            txt(x.get("ip"))
            for x in snap.values()
            if txt(x.get("ip")) not in ("", "1.1.1.1")
        )
        for t, e in sorted(
            snap.items(),
            key=lambda pair: (
                0 if "ip" in pair[1] and txt(pair[1]["ip"]) in ("", "1.1.1.1") else 1
            ),
        ):
            r = self.routes[t]
            old = r[1]
            addr = txt(e.get("ip", old)) or None
            if "enabled" in e:
                require(isinstance(e["enabled"], bool), "开关必须为布尔值")
            if addr == "1.1.1.1":
                addr = None
            wi, ma = self.slots[t]["current"]
            pair = [
                e.get("wifi") if e.get("wifi") != None else wi,
                e.get("mac") if e.get("mac") != None else ma,
            ]
            if old != addr or pair != [wi, ma]:
                self.changes.append(
                    {"slot": t, "old": old, "new": addr, "无线变化": pair != [wi, ma]}
                )
            if compare:
                continue
            if addr and old != addr and targets[addr] > 1:
                self.warnings.append(t + " 后台同一地址对应多个位置，保留原值")
                continue
            if "tested" in e:
                require(isinstance(e["tested"], bool), "检测字段应为布尔值")
            if (
                e.get("tested")
                and e.get("region")
                and addr == old
                and addr in self.inv
                and self.inv[addr][7] == "待核实"
                and r[6] not in RED
            ):
                self.inv[addr][4:8] = [
                    e["region"],
                    self.region(e["region"]),
                    self.inv[addr][6],
                    "使用中" if self.peers(t) else "备用",
                ]
                r[2] = e["region"]
                r[6] = "使用中" if self.peers(t) else "已配置"
                self.edits.update(["inventory", "routes"])
                self.changed(t + " 已核实出口和地区")
                self.describe(t, "已核实出口。")
                for k in self.peers(t):
                    self.sync(k, True)
            if e.get("tested") and addr in self.inv and e.get("region"):
                if self.region(e["region"]) != self.region(self.inv[addr][4]):
                    self.warnings.append(t + " 出口与库存地区不一致")
                    continue
            if (
                r[6] == "故障"
                and old != addr
                and self.peers(t)
                and addr in self.inv
                and e.get("tested")
                and e.get("region")
            ):
                if self.owners(addr) or self.inv[addr][7] != "备用":
                    self.warnings.append(t + " 新地址冲突")
                    continue
                self.replace(t, addr, dict(o, confirm=True))
                self.setpair(t, e)
                continue
            if r[6] in RED:
                if old != addr or pair != [wi, ma]:
                    self.warnings.append(t + " 风险记录单独核实，保留标记")
                continue
            if r[6] == "待释放" and pair != [wi, ma]:
                self.warnings.append(t + " 无线配置变化，暂停清理")
                continue
            if t in self.pending and self.pending[t]["ip"] != addr:
                self.warnings.append(t + " 与待办预期不符")
                continue
            if (
                old != addr
                and self.peers(t)
                and not (e.get("tested") and e.get("region"))
            ):
                self.warnings.append(t + " 新配置待核实出口，未改账号绑定")
                continue
            if old != addr:
                if addr and any(
                    addr in (v.get("ip"), v.get("old")) for v in self.pending.values()
                ):
                    self.warnings.append(t + " 目标已有待办")
                    continue
                if (
                    addr
                    and (
                        addr not in self.inv
                        or self.inv[addr][7] in RED
                        or set(self.owners(addr)) - {t}
                        or addr in self.ipdata["blocked"]
                        or self.inv[addr][7] == "使用中"
                    )
                    or (not addr and self.peers(t))
                    or (r[6] == "待释放" and addr)
                ):
                    self.warnings.append(t + " 占用、库存或待办冲突，保留原记录")
                    continue
                if self.peers(t) and (
                    self.inv[addr][7] != "备用"
                    or not self.inv[addr][6]
                    or self.inv[addr][6] <= self.now
                    or self.group[addr] != self.group.get(old)
                    or self.inv[addr][5] != self.inv[old][5]
                    and not o.get("allow-region-change")
                ):
                    self.warnings.append(t + " 平台、地区或有效期待确认")
                    continue
                r[1] = addr
                r[2] = self.inv[addr][4] if addr else None
                self.edits.add("routes")
                self.changed(t + " 同步后台配置")
                if self.peers(t):
                    self.inv[addr][7] = "使用中"
                    self.inv[addr][0] = addr + "\n" + self.phones[self.peers(t)[0]][8]
                    self.inv[addr][8] = (
                        t + "，当前手机 " + "、".join(self.peers(t)) + "。"
                    )
                    self.edits.add("inventory")
                    self.release_ip(old, t + " 已换线，复用前核实。", False)
                    for k in self.peers(t):
                        self.sync(k, True)
                elif r[6] != "待释放":
                    r[6] = "已配置" if addr else "空闲"
                self.describe(t, "已按后台配置核对。")
            self.setpair(t, e)
            if (
                t in self.pending
                and "ip" in e
                and self.pending[t]["action"] not in ("上号", "迁槽")
            ):
                if self.pending[t]["action"] == "换IP" and not (
                    e.get("tested") and e.get("region")
                ):
                    self.warnings.append(t + " 配置一致，待核实新线出口")
                else:
                    self.settle(t)
            if "release:" + t in self.todo.tasks and not addr and "ip" in e:
                if e.get("enabled") is False:
                    self.release_done(t, True)
                elif not self.todo.tasks["release:" + t].get("cleared"):
                    self.release_done(t, False)
            elif "enabled" in e and not self.peers(t) and r[6] not in RED:
                status = ("已配置" if addr else "空闲") if e["enabled"] else "关闭"
                if r[6] != status and r[6] != "待释放":
                    r[6] = status
                    self.edits.add("routes")
                    self.changed(t + " 无线状态核实")

    def release_done(self, t, closed):
        key = "release:" + t
        r = self.routes[t]
        if key not in self.todo.tasks:
            return
        task = self.todo.tasks[key]
        require(
            not self.peers(t)
            and t not in self.pending
            and r[6] == "待释放"
            and not (r[1] and r[1] != task["ip"]),
            "原槽已重新分配，禁止清理",
        )
        if not closed and task.get("cleared"):
            return
        require(
            self.slots[t]["current"] == [task.get("wifi"), task.get("mac")],
            "待释放槽位无线配置已变化，请核实",
        )
        addr = task.get("ip")
        r[1:3] = [None, None]
        r[6] = "关闭" if closed else "待释放"
        if addr in self.inv and self.inv[addr][7] == "备用" and not self.owners(addr):
            self.inv[addr][8] = (
                txt(self.inv[addr][8]).split("。")[0].split("，")[0]
                + "。原槽代理已撤下。"
            )
            self.edits.add("inventory")
        if closed:
            self.todo.finish(key, "已撤代理并关闭 WiFi")
            self.describe(t, "后台已释放，保留历史。")
        else:
            self.release(t, task.get("phone", ""))
            self.describe(t, "代理已撤，等待确认无线关闭。")
        self.changed(t + " 已核实释放进度", False)

    def execute(self, cmd, o):
        if cmd in ("update-phone-fields", "update-master-fields"):
            self.fields(cmd, o)
        elif cmd == "add-ips-to-inventory":
            self.add_ips(o)
        elif cmd in ("add-account", "move-slot"):
            self.onboard(o, cmd == "move-slot")
        elif cmd in ("offboard-account", "ban-account", "logout-account"):
            self.offboard(
                o,
                {"ban-account": "封禁", "logout-account": "掉线"}.get(
                    cmd, o.get("reason", "下号" if o.get("platform") else "")
                ),
            )
        elif cmd == "replace-ip":
            self.replace(slotkey(self.cfg, o), txt(o["new-ip"]), o)
        elif cmd in ("fault-ip", "flag-ip"):
            self.fault(
                o["ip"],
                o.get("reason", "待检查线路"),
                "待核实" if o.get("level") == "黄" else "故障",
            )
        elif cmd == "sync-backend":
            self.sync_backend(o)
        elif cmd == "sync-tasks":
            pass
        elif cmd == "confirm-risk-retired":
            t = slotkey(self.cfg, o)
            r = self.routes[t]
            require(
                o.get("confirm")
                and o.get("proxy-cleared")
                and o.get("wifi-closed")
                and r[6] == "停用"
                and not self.peers(t),
                "需核对原槽已清空、已关闭且无共用",
            )
            if r[1] or "risk:" + t in self.todo.tasks:
                self.network.setdefault("retired", []).append(
                    [self.stamp, t, r[1], *self.slots[t]["current"]]
                )
                r[1:3] = [None, None]
                self.describe(t, "原代理已撤下，无线已关闭。保留停用历史。")
                self.todo.finish("risk:" + t, "已关闭")
                self.changed(t + " 退役核对完成", False)
        elif cmd == "change-phone-id":
            k = self.account(o)
            number = txt(o["new-phone"])
            key = canon(number)
            require(key and key not in self.phones, "编号冲突")
            t = self.routeof(k)
            if t:
                require(t not in self.pending, "槽位仍在处理")
                r = self.routes[t]
                r[3:6] = [number if canon(x) == k else x for x in r[3:6]]
                self.describe(t, f"{k} 改为 {number}。")
                if r[1] in self.inv:
                    self.inv[r[1]][8] = re.sub(
                        r"(?<![a-zA-Z0-9])" + re.escape(k) + r"(?![a-zA-Z0-9])",
                        number,
                        txt(self.inv[r[1]][8]),
                    )
                    self.edits.add("inventory")
            self.dirty(k)
            row = self.phones.pop(k)
            row[0] = number
            self.phones[key] = row
            self.labels[key] = self.labels.pop(k)
            self.master[key] = self.master.pop(k)
            self.master[key][0][0] = number
            if row[5]:
                self.mon.add(self.labels[key][0])
            self.changed(k + " 改为 " + number)
        elif cmd == "remove-ip":
            addr = o["ip"]
            require(o.get("confirm"), "出库需要用户明确指令")
            require(
                not any(self.peers(t) for t in self.owners(addr))
                and not any(
                    addr in (v.get("old"), v.get("ip")) for v in self.pending.values()
                ),
                "有使用或预留，暂不能出库",
            )
            if addr not in self.inv:
                return
            self.ipdata.setdefault("removed", []).append(
                [self.stamp, addr, self.inv[addr][7]]
            )
            del self.inv[addr], self.group[addr]
            self.edits.add("inventory")
            self.changed(addr + " 已出库")
        elif cmd == "confirm-release":
            require(o.get("confirm") and o.get("proxy-cleared"), "需要实际撤代理回告")
            self.release_done(slotkey(self.cfg, o), o.get("wifi-closed"))
        elif cmd in (
            "complete-backend-task",
            "confirm-route-change",
            "resolve-alert",
            "set-backend-status",
            "settle-colors",
        ):
            require(o.get("confirm"), "需要用户明确回告或已核实的对应结果")
            if cmd == "settle-colors":
                require(
                    o.get("all")
                    and all(x["action"] == "核对" for x in self.pending.values()),
                    "蓝待后台或其他待办需按项结清",
                )
                for target in list(self.pending):
                    self.settle(target)
                return
            t = (
                slotkey(self.cfg, o)
                if o.get("router")
                else self.routeof(canon(o.get("phone")))
            )
            if o.get("repaired"):
                addr = o.get("ip") or self.routes[t][1]
                if self.resource(addr)[7] == "故障":
                    self.repair(addr)
                else:
                    require(self.resource(addr)[7] != "停用", "不能清除停用风险")
                return
            require(t, "未找到对应槽位")
            if t in self.pending and o.get("phone"):
                require(
                    canon(o["phone"]) in self.peers(t)
                    and self.pending[t]["phone"] in ("", canon(o["phone"])),
                    "手机不匹配",
                )
            self.settle(t)
        elif cmd == "cancel-add-task":
            k = self.account(o)
            t = self.routeof(k)
            v = self.pending.get(t, {})
            require(
                o.get("confirm") and v.get("phone") == k and v.get("action") == "上号",
                "仅允许取消明确的预登记",
            )
            self.pending.pop(t)
            self.todo.finish("route:" + t, "已取消")
            r = self.routes[t]
            self.dirty(k)
            r[3:6] = [None if canon(x) == k else x for x in r[3:6]]
            r[1] = v["old"] or None
            r[6] = "使用中" if self.peers(t) else "已配置" if r[1] else "空闲"
            self.describe(t, "预登记已取消。")
            if v.get("created"):
                if self.phones[k][5]:
                    self.mon.add(self.labels[k][0])
                del self.phones[k], self.master[k], self.labels[k]
            else:
                self.marks.cleared.add(k)
                self.phones[k] = v["priorPhone"]
                m = self.master[k][0]
                m[7:] = v["priorMaster"]
                m[9] = dt(m[9]) if m[9] else None
                self.sync(k)
            self.changed(k + " 取消预登记")
        elif cmd == "stage-ips-to-empty-names":
            raw = (
                Path(o["entries-file"]).read_text("utf-8-sig")
                if "entries-file" in o
                else o["entries"]
            )
            addresses = [v.split("|")[0].strip() for v in raw.splitlines() if v]
            self.add_ips(o)
            locs = (
                o.get("targets", "").replace("-Name", "/Name").split(",")
                if o.get("targets")
                else [
                    k
                    for k, r in self.routes.items()
                    if not r[1] and not self.peers(k) and r[6] == "空闲"
                ][: len(addresses)]
            )
            require(len(addresses) == len(locs), "目标数量错误")
            for t, addr in zip(locs, addresses):
                r = self.routes[t]
                require(
                    not r[1] and not self.peers(t) and r[6] == "空闲", "目标位置非空"
                )
                item = self.available(addr)
                r[1:3] = [addr, item[4]]
                r[6] = "已配置"
                self.reserve(t, "预配置", addr)
            self.changed("预配置 " + ",".join(locs))
        elif cmd == "supplier-replace":
            addr = o["ip"]
            raw = (
                Path(o["entries-file"]).read_text("utf-8-sig")
                if "entries-file" in o
                else o["entries"]
            )
            require(len(raw.strip().splitlines()) == 1, "一次替换一条")
            new = raw.split("|")[0].strip()
            if (
                addr not in self.inv
                and new in self.inv
                and [addr, new] in self.ipdata.get("replaced", [])
            ):
                return
            item = self.resource(addr)
            require(
                new not in self.inv
                and not any(self.peers(t) for t in self.owners(addr))
                and addr not in [v["ip"] for v in self.pending.values()],
                "原 IP 仍有占用、预留或新 IP 已存在",
            )
            self.add_ips({**o, "platform": self.group[addr]})
            self.ipdata.setdefault("replaced", []).append([addr, new])
            del self.inv[addr], self.group[addr]
            self.inv[new][8] = "供应商换发，未绑定手机。"
            self.changed(f"供应商换发 {addr} → {new}")
        elif cmd == "extend-expiry":
            require(o.get("ip") or o.get("all"), "指定 IP 或明确全部")
            require(
                o.get("request-id") or o.get("until"),
                "相对顺延需提供唯一批次 request-id，避免二次续费",
            )
            for addr in list(self.inv) if o.get("all") else [o["ip"]]:
                r = self.resource(addr)
                prev = r[6]
                end = (
                    dt(o["until"])
                    if o.get("until")
                    else prev + timedelta(days=int(o.get("days", 0)))
                )
                if o.get("months"):
                    total = prev.year * 12 + prev.month - 1 + int(o["months"])
                    yr, month = divmod(total, 12)
                    end = prev.replace(
                        year=yr,
                        month=month + 1,
                        day=min(prev.day, calendar.monthrange(yr, month + 1)[1]),
                    )
                if prev == end:
                    continue
                require(not prev or end > prev, "新到期日应晚于当前日期")
                r[6] = end
                self.edits.add("inventory")
                self.changed(addr + " 续费至 " + str(end.date()))
                for t in self.owners(addr):
                    for k in self.peers(t):
                        self.master[k][0][9] = end
                        self.main.add(self.labels[k][0])
        elif cmd == "sync-phone-regions":
            for k, v in self.phones.items():
                t = self.routeof(k)
                if (
                    t
                    and not self.rules[v[8]].get("region")
                    and v[2] != self.routes[t][2]
                ):
                    self.sync(k, True)
                    self.changed(k + " 同步地区")
        elif cmd in ("task", "mark-route-row"):
            if cmd == "mark-route-row":
                t = slotkey(self.cfg, o)
                require(
                    self.routes[t][6] not in RED | {"待释放"},
                    "不能覆盖风险或待释放标记",
                )
                self.reserve(t, "核对", self.routes[t][1])
                self.changed(t + " 标记待核对", False)
                return
            key = "manual:" + o["id"]
            require(re.fullmatch(r"[\w.-]+", o["id"]), "任务 ID 错误")
            self.todo.put(key, o["text"], o.get("kind", "等待回告"))
        elif cmd == "close-task":
            key = o["id"]
            require(o.get("confirm"), "需要完成回告")
            require(
                not self.todo.tasks.get(key, {}).get("managed"), "请按对应业务动作核销"
            )
            self.todo.finish(key, "用户回告")
        elif cmd == "set-ip-count":
            raise ValueError("按平台和 ID 自动去重，不允许手填次数")
        elif cmd not in ("migrate-layout", "archive-current"):
            raise ValueError("未知命令 " + cmd)

    def finalize(self):
        z = self.store
        self.todo.refresh(self.inv, self.now, self.cfg["expiryDays"])
        self.logins["bindings"] = self.links()
        self.logins["config"] = sha(dump(self.cfg).encode())
        self.problems = self.inspect()
        if z.initial:
            self.main.update(self.book[MASTER].sheetnames)
            self.edits.update(LABEL)
            self.changed("启用新版台账，平台次数从零开始，保留原业务资料和历史标记")
        for addr in self.inv:
            k = "duplicate:" + addr
            if len(self.owners(addr)) > 1:
                self.todo.put(
                    k,
                    addr
                    + " 见于 "
                    + "、".join(self.owners(addr))
                    + "，集中清理时核实多余配置。",
                    "集中处理",
                    managed=True,
                    ip=addr,
                )
            else:
                self.todo.finish(k, "已核实重复配置解除")
        if self.todo.changed:
            self.edits.add("phones")
        if self.edits or self.notes:
            for addr, r in self.inv.items():
                if all(r[1:4]) and "库存端口和代理凭据待补" in txt(r[8]):
                    r[8] = (
                        txt(r[8]).replace("库存端口和代理凭据待补。", "").strip()
                        or None
                    )
                    self.edits.add("inventory")
        for t, (k, addr, mark) in self.getmarks().items():
            self.rmarks[t] = mark
            if k:
                self.marks[k] = mark
            if addr:
                self.imarks[addr] = mark
            if not k:
                for peer in self.peers(t):
                    self.marks[peer] = mark
        if self.was_marks != self.getmarks():
            self.edits.update(LABEL)
        for k in LABEL:
            if z.parts[k] != self.parts[k]:
                self.edits.add(k)
        if self.main:
            self.edits.add(MASTER)
        if self.mon:
            self.edits.add(MONITOR)
        if self.edits and not self.notes:
            self.changed("同步待办及到期提醒", False)

    def public(self):
        return dict(
            ok=True,
            counts={
                "phones": len(self.phones),
                "slots": len(self.routes),
                "IPs": len(self.inv),
                "status": dict(Counter(v[7] for v in self.inv.values())),
            },
            warnings=self.problems + self.warnings,
            tasks=self.todo.public(),
            mode="full" if self.full else "fast",
            sourceVersion=self.store.src.name,
        )

    def query(self, cmd, o):
        out = self.public()
        if cmd == "audit":
            out["historySince"] = self.logins["since"]
            out["tasksPendingWrite"] = self.todo.changed
        if cmd == "audit" and self.full:
            out["expiryPhones"] = {
                k: [self.peers(t) for t in self.owners(k) if self.peers(t)]
                for k, item in self.inv.items()
                if item[7] == "使用中"
                and isinstance(item[6], datetime)
                and (item[6].date() - self.now.date()).days
                <= self.cfg["expiryDays"][-1]
            }
        if cmd == "query-phone":
            k = self.account(o)
            r = self.phones[k]
            t = self.routeof(k)
            out.update(
                phone=r[0],
                business=r[8],
                accounts={"小红书": r[3], "抖音": r[5]},
                route={
                    "slot": t,
                    "wifi": self.slots[t]["current"][0],
                    "ip": self.routes[t][1],
                }
                if t
                else None,
            )
        if cmd == "history":
            if o.get("ip"):
                out["history"] = self.ipdata["ips"].get(o["ip"])
            elif o.get("wifi"):
                out["history"] = self.network["wifi"].get(o["wifi"])
            elif o.get("mac"):
                out["history"] = self.network["mac"].get(o["mac"].upper())
            else:
                out["history"] = self.slots[slotkey(self.cfg, o)]
        if cmd == "history":
            address = o.get("ip")
            slot = slotkey(self.cfg, o) if o.get("router") else None

            def relevant(row):
                return bool(
                    row
                    and (
                        (address and row[2] == address)
                        or (slot and row[1] == slot)
                        or (o.get("wifi") and row[4] == o["wifi"])
                        or (o.get("mac") and row[5] == o["mac"].upper())
                    )
                )

            out["events"] = [
                e for e in self.logins["events"] if relevant(e[-1]) or relevant(e[-2])
            ]
            out["since"] = self.logins["since"]
        if cmd == "recommend-add-account":
            b = o.get("business")
            require(b in self.rules, "需明确业务")
            out.update(spareIps=[], configured=[], free=[])
            for addr, r in self.inv.items():
                if (
                    r[7] != "备用"
                    or self.group[addr] != self.rules[b]["platform"]
                    or (o.get("region") and o["region"] not in txt(r[4]))
                ):
                    continue
                loc = self.owners(addr)
                if len(loc) > 1:
                    continue
                try:
                    self.available(addr, loc[0] if loc else None)
                except ValueError:
                    continue
                dest = "configured" if loc else "spareIps"
                out[dest].append(
                    dict(ip=addr, region=r[4], expiry=str(r[6]), slots=loc)
                )
            out["free"] = [
                t
                for t, r in self.routes.items()
                if not r[1] and r[6] == "空闲" and not self.peers(t)
            ]
        if cmd == "compare-backend":
            self.sync_backend(o, True)
            out.update(differences=self.changes)
        return out

    def prepare(self, stage, version):
        folder = stage / version
        folder.mkdir()
        out = paths(folder)
        z = self.store
        for key, f in out.items():
            if key not in self.edits:
                shutil.copyfile(z.files[key], f)
                continue
            w = self.book[key]
            if key == "routes":
                cache = route_format(
                    w,
                    self.routes,
                    {k: counter(h["groups"][h["gen"]]) for k, h in self.slots.items()},
                    self.rmarks,
                )
            if key == "phones":
                cache = phones_format(w, self.phones, self.pages, self.marks)
            if key == "inventory":
                cache = inventory_format(
                    w,
                    self.inv,
                    self.group,
                    {a: counter(h) for a, h in self.ipdata["ips"].items()},
                    self.imarks,
                    self.cfg,
                )
            save_book(w, f, self.parts[key], cache)
        if MASTER in self.edits:
            w = self.book[MASTER]
            master_format(w, self.master, self.labels, self.seeds, self.main)
            save_book(w, stage / MASTER)
        if MONITOR in self.edits:
            if MONITOR in self.book:
                grow_monitor(
                    z.files[MONITOR], self.book[MONITOR], stage / MONITOR, stage
                )
            records = {}
            for page in self.mon:
                items = []
                for k, (v, _, _) in self.master.items():
                    if self.labels[k][0] != page or not v[1]:
                        continue
                    state = txt(v[2])
                    m = re.search(r"(\d{4}-\d\d-\d\d)", state)
                    entry = dict(
                        phone=txt(v[0]), identity=txt(v[0]) + "号手机\n" + txt(v[1])
                    )
                    if k not in self.olds or v[1:3] != self.olds[k][0][1:3]:
                        entry.update(
                            status=state.split("/")[0],
                            date=to_excel(dt(m[1])) if m else None,
                            dateProvided=True,
                        )
                    items.append(entry)
                records[page] = items
            if records:
                payloadfile = stage / "monitor.json"
                payloadfile.write_text(dump(records), "utf8")
                subprocess.run(
                    [
                        sys.executable,
                        "-B",
                        "-X",
                        "utf8",
                        HOME / "scripts/monitor-sync.py",
                        z.files[MONITOR],
                        stage / MONITOR,
                        payloadfile,
                    ],
                    check=True,
                    capture_output=True,
                )
        if self.todo.md() != z.todo or not z.hash[TODO]:
            (stage / TODO).write_text(self.todo.md(), "utf8")
            self.edits.add(TODO)
        prior = (
            re.sub(r"<!-- ledger-v2 [^>]+-->", "", z.log)
            .removeprefix("# 操作记录")
            .strip()
        )
        if z.initial and self.o.get("import-notes"):
            notes = []
            for folder in sorted(z.root.iterdir(), reverse=True):
                md = folder / "本次操作.md"
                if re.fullmatch(PAT, folder.name) and md.is_file():
                    body = md.read_text("utf8").strip()
                    err_if_secret(body)
                    notes.append("### " + folder.name + "\n" + body)
            if notes:
                prior = (
                    "## 旧归档操作摘要（只供查阅，不计入新版次数）\n\n"
                    + "\n\n".join(notes)
                    + "\n"
                    + prior
                )
        title = (
            "、".join(self.notes[:3])
            + ("等共" + str(len(self.notes)) + "项" if len(self.notes) > 3 else "")
            + "。"
        )
        err_if_secret(title)
        log = f"# 操作记录\n<!-- ledger-v2 {version} {sha(dump(self.parts).encode())} -->\n\n## {self.stamp.replace('T', ' ')} ｜ {version}\n{title}\n"
        (stage / LOG).write_text(log + ("\n" + prior + "\n" if prior else ""), "utf8")
        self.edits.add(LOG)
        return out

    def verify(self, out, where):
        z = self.store

        def file(label):
            return (where / label) if label in self.edits else z.files[label]

        require(file(TODO).read_text("utf8") == self.todo.md(), "待办内容不一致")
        require(
            sha(dump(self.parts).encode()) in file(LOG).read_text("utf8"),
            "操作记录缺失",
        )
        for k, path in out.items():
            require(payload(path) == self.parts[k], "历史与任务保存失败")
            if k not in self.edits:
                require(digest(path) == z.hash[k], "未变表复制异常")
        if where == z.root:
            require(
                all(digest(f) == self.checked[k] for k, f in out.items())
                and all(
                    digest(file(n)) == self.checked[n] for n in self.edits - set(LABEL)
                ),
                "发布后文件发生变化",
            )
            return
        self.checked = {
            **{k: digest(f) for k, f in out.items()},
            **{n: digest(file(n)) for n in self.edits - set(LABEL)},
        }
        w = {
            k: load_workbook(f) for k, f in out.items() if self.full or k in self.edits
        }
        if "inventory" in w:
            found = {}
            for platform, r in iprows(w["inventory"].active):
                key = first(r[0])
                require(
                    key not in found
                    and platform == self.group[key]
                    and lines(r[0])[-1] == display(counter(self.ipdata["ips"][key])),
                    "库存或累计校验失败",
                )
                r[0] = "\n".join(lines(r[0])[:2])
                require(r == self.inv[key], "库存字段校验失败 " + key)
                found[key] = r
            require(len(found) == len(self.inv), "库存数量不一致")
        if "routes" in w:
            seen = set()
            for s in w["routes"]:
                for row in list(s.values)[7:]:
                    t = s.title + "/" + first(row[0])
                    h = self.slots[t]
                    require(
                        row[0]
                        == self.routes[t][0]
                        + "\n"
                        + display(counter(h["groups"][h["gen"]]))
                        and list(row[1:]) == self.routes[t][1:],
                        "槽位回读错误 " + t,
                    )
                    seen.add(t)
            require(len(seen) == len(self.routes), "路由容量异常")
        if "phones" in w:
            actual = {
                canon(r[0]): list(r) for s in w["phones"] for r in list(s.values)[7:]
            }
            require(actual == self.phones, "手机表回读不一致")
        if self.full or self.main:
            master = load_workbook(file(MASTER))
            actual = {
                canon(r[0]): r
                for s in master
                for r in list(s.values)[5:]
                if txt(r[0]).split(" · ")[0] not in G
            }
            require(actual.keys() == self.phones.keys(), "总表手机清单与三表不一致")
            for k, r in actual.items():
                require(list(r) == self.master[k][0], "总表回读不一致 " + k)
                for j, i in [(1, 5), (4, 3)]:
                    require(
                        txt(r[j]) == txt(self.phones[k][i])
                        or (r[j] == "待补" and not self.phones[k][i]),
                        "总表账号不一致 " + k,
                    )
        if MONITOR in self.edits:
            with (
                zipfile.ZipFile(file(MONITOR)) as z1,
                zipfile.ZipFile(z.files[MONITOR]) as z2,
            ):
                require(
                    {
                        n: z1.getinfo(n).CRC
                        for n in z1.namelist()
                        if n.startswith("xl/media/")
                    }
                    == {
                        n: z2.getinfo(n).CRC
                        for n in z2.namelist()
                        if n.startswith("xl/media/")
                    },
                    "截图校验失败",
                )
            with closing(
                load_workbook(file(MONITOR), read_only=True)
            ) as checked_monitor:
                for s in checked_monitor:
                    if s.title in self.mon:
                        for n, r in enumerate(list(s.values)[5:], 6):
                            require(
                                "TODAY()" in str(r[5]) and f"E{n}" in str(r[2]),
                                "监看公式错误",
                            )

    def run(self):
        z = self.store
        cmd = self.cmd
        o = self.o
        if self.full:
            self.check_views()
        if cmd in READ:
            return self.query(cmd, o)
        if (
            not z.initial
            and cmd == "migrate-layout"
            and self.logins["config"] != sha(dump(self.cfg).encode())
        ):
            self.changed("更新用户业务配置")
            self.edits.update(LABEL)
            self.main.update(self.pages.values())
        request = o.get("request-id")
        signature = sha(
            dump(
                [
                    cmd,
                    {
                        k: v
                        for k, v in o.items()
                        if k not in ("dry-run", "root", "entries-file")
                    },
                    digest(Path(o["entries-file"])) if "entries-file" in o else "",
                ]
            ).encode()
        )
        if request in self.logins["requests"]:
            require(
                self.logins["requests"][request] == signature, "同批次 ID 的请求不同"
            )
            return dict(self.public(), noChange=True)
        steps = entries(o) if cmd == "batch" else [{"command": cmd, "options": o}]
        require(steps and isinstance(steps, list), "缺少批量条目")
        for step in steps:
            sub = step.get("options", {})
            kind = step["command"]
            if kind == "extend-expiry" and request:
                sub = {**sub, "request-id": request}
            previous_notes = len(self.notes)
            self.execute(kind, sub)
            self.count_changes()
            if (
                kind
                in (
                    "offboard-account",
                    "logout-account",
                    "ban-account",
                    "add-account",
                    "replace-ip",
                    "move-slot",
                    "supplier-replace",
                    "confirm-release",
                    "sync-backend",
                    "fault-ip",
                )
                and len(self.notes) > previous_notes
            ):
                self.network["events"].append([self.stamp, kind, self.notes[-1]])
        if request and self.notes:
            self.logins["requests"][request] = signature
        self.finalize()
        self.check_views()
        info = self.public()
        info.update(changes=self.notes, backendDiff=self.changes)
        if not self.edits:
            return dict(info, noChange=True)
        inplace = not self.real
        version = z.version(inplace)
        stage = Path(tempfile.mkdtemp(prefix=".ledger-pending-", dir=z.root))
        try:
            out = self.prepare(stage, version)
            self.verify(out, stage)
            if not o.get("dry-run"):
                z.publish(stage, version, self.edits, self.verify)
            return dict(
                info,
                inPlace=inplace,
                dryRun=bool(o.get("dry-run")),
                outputDir=str(z.root / version),
                outputVersion=version,
                outputPaths={k: str(f) for k, f in paths(z.root / version).items()},
                updated=sorted(self.edits),
            )
        finally:
            if not z.lock.exists() or stage.name not in z.lock.read_text("utf8"):
                shutil.rmtree(stage)


def grow_monitor(src, wb, out, stage):
    # Reuse old styles, drawings, media and relationships unchanged. Clone a blank view only.
    with (
        zipfile.ZipFile(src) as z,
        zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as target,
    ):
        book = X.fromstring(z.read("xl/workbook.xml"))
        rels = X.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        ct = X.fromstring(z.read("[Content_Types].xml"))
        sheets = book.find("{*}sheets")
        titles = [e.get("name") for e in sheets]
        require(
            any(sh.max_row == 6 and sh.title in titles for sh in wb) or len(titles) > 0,
            "缺少监看页",
        )
        blank = next(
            (i for i, name in enumerate(titles, 1) if wb[name].max_row == 6), 1
        )
        for idx, page in enumerate(wb.sheetnames, 1):
            if page in titles:
                continue
            template = X.fromstring(z.read(f"xl/worksheets/sheet{blank}.xml"))
            sd = template.find("{*}sheetData")
            for e in list(template):
                if X.QName(e).localname in (
                    "drawing",
                    "legacyDrawing",
                    "hyperlinks",
                    "tableParts",
                    "controls",
                ):
                    template.remove(e)
            for r in list(sd):
                n = int(r.get("r"))
                if n > 6:
                    sd.remove(r)
                    continue
                for c in r.findall("{*}c"):
                    col = c.get("r")[0]
                    ns = "{" + X.QName(c).namespace + "}"
                    if n == 6 and col not in "CF" or c.get("r") in ["A1", "A2"]:
                        for e in list(c):
                            c.remove(e)
                        c.attrib.pop("t", None)
                        if n != 6:
                            c.set("t", "inlineStr")
                            X.SubElement(X.SubElement(c, ns + "is"), ns + "t").text = (
                                "账号监看表｜" + page if n == 1 else "0条登记"
                            )
            for cf in template.findall("{*}conditionalFormatting"):
                if cf.get("sqref", "")[0] in "CF":
                    cf.set("sqref", cf.get("sqref")[0] + "6")
            dim = template.find("{*}dimension")
            if dim is not None:
                dim.set("ref", "A1:F6")
            name = f"xl/worksheets/sheet{idx}.xml"
            rid = "rIdLedgerSheet" + str(idx)
            rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            require(name not in z.namelist(), "工作表编号冲突")
            X.SubElement(
                sheets,
                sheets[0].tag,
                name=page,
                sheetId=str(max(int(x.get("sheetId")) for x in sheets) + 1),
                attrib={rel: rid},
            )
            X.SubElement(
                rels,
                rels[0].tag,
                Id=rid,
                Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                Target=f"worksheets/sheet{idx}.xml",
            )
            X.SubElement(
                ct,
                "{" + X.QName(ct).namespace + "}Override",
                PartName="/" + name,
                ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            )
            target.writestr(name, X.tostring(template, encoding="utf-8"))
        replace = {
            "xl/workbook.xml": book,
            "xl/_rels/workbook.xml.rels": rels,
            "[Content_Types].xml": ct,
        }
        for item in z.infolist():
            target.writestr(
                item,
                X.tostring(replace[item.filename], encoding="utf-8")
                if item.filename in replace
                else z.read(item),
            )


def clone_template(src, dst):
    for row in src:
        for c in row:
            if isinstance(c, MergedCell):
                continue
            other = dst[c.coordinate]
            other.value = c.value
            for key in (
                "font",
                "fill",
                "alignment",
                "border",
                "number_format",
                "protection",
            ):
                setattr(other, key, copy(getattr(c, key)))
    for m in src.merged_cells.ranges:
        dst.merge_cells(str(m))
    for k, dim in src.row_dimensions.items():
        dst.row_dimensions[k].height = dim.height
    for k, dim in src.column_dimensions.items():
        d = dst.column_dimensions[k]
        d.width = dim.width
        d.min = dim.min
        d.max = dim.max
        d.hidden = dim.hidden
    dst.sheet_properties = deepcopy(src.sheet_properties)
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    dst.conditional_formatting = deepcopy(src.conditional_formatting)


def initialize(root, cfg):
    require(root.parent.is_dir(), "初始化目录的父目录必须存在")
    with tempfile.TemporaryDirectory(dir=root.parent) as wd:
        blank = Path(wd) / "init"
        blank.mkdir()
        src = blank / "20000101_000000"
        src.mkdir()
        for kind, f in paths(src).items():
            w = load_workbook(TEMPLATES / (LABEL[kind] + ".xlsx"))
            if kind == "routes":
                wanted = ["软路由" + rid for rid in cfg["routers"]]
                for page in wanted:
                    if page not in w.sheetnames:
                        clone_template(w.worksheets[0], w.create_sheet(page))
                    sh = w[page]
                    sh["A1"] = "软路由台账｜" + page
                    size = cfg["routers"][page[3:]]["slots"]
                    clear(sh, 8)
                    for j in range(1, size + 1):
                        newrow(
                            sh,
                            7 + j,
                            [f"Name{j}", None, None, None, None, None, "空闲", None],
                            h=52,
                        )
                for page in list(w.sheetnames):
                    if page not in wanted:
                        del w[page]
            if kind == "phones":
                custom_pages(w, cfg, kind)
            w.save(f)
        for name in [MASTER, MONITOR]:
            w = load_workbook(TEMPLATES / name)
            custom_pages(w, cfg, name)
            w.save(blank / name)
        out = Ledger(blank, cfg, "migrate-layout", {}).run()
        shutil.rmtree(src)
        require(not root.exists() or not any(root.iterdir()), "初始化目录已变化")
        if root.exists():
            root.rmdir()
        os.rename(blank, root)
        out["outputDir"] = str(root / out["outputVersion"])
        out["outputPaths"] = {
            k: str(v) for k, v in paths(Path(out["outputDir"])).items()
        }
        return out


def custom_pages(w, cfg, kind):
    pages = list(dict.fromkeys(v["page"] for v in cfg["businesses"].values()))
    require(pages, "业务配置为空")
    for page in pages:
        if page not in w.sheetnames:
            clone_template(w.worksheets[0], w.create_sheet(page))
        s = w[page]
        s["A1"] = (
            ("手机账号对应表" if kind == "phones" else Path(kind).stem) + "｜" + page
        )
        if kind == "phones":
            s["D4"] = page
        if kind == MASTER:
            s["A2"] = page + "0台　普通IP0台　蓝V0台　手机卡0台"
    for key in list(w.sheetnames):
        if key not in pages:
            del w[key]


def main(argv):
    cmd = argv[0] if argv else "help"
    o = {}
    i = 1
    while i < len(argv):
        key = argv[i]
        require(key.startswith("--"), "参数应以 -- 开头")
        i += 1
        k, eq, val = key[2:].partition("=")
        if not eq:
            val = True
            if i < len(argv) and not argv[i].startswith("--"):
                val = argv[i]
                i += 1
        o[k] = val
    if cmd == "help":
        return dict(
            ok=True,
            usage="--root 目录 [--config 文件] [--dry-run] [--full]。详见 references/fast-workflow.md",
            commands=sorted(READ)
            + (
                "init migrate-layout sync-tasks confirm-risk-retired change-phone-id remove-ip batch add-account offboard-account move-slot replace-ip confirm-release update-phone-fields update-master-fields add-ips-to-inventory stage-ips-to-empty-names supplier-replace extend-expiry sync-backend complete-backend-task cancel-add-task fault-ip task close-task settle-colors"
            ).split(),
        )
    cfg = loadcfg(o)
    root = Path(o.get("root", cfg["root"])).expanduser().resolve()
    if cmd == "init":
        require(not root.exists() or not any(root.iterdir()), "只在空目录初始化")
        require(not o.get("dry-run"), "初始化请使用空白隔离目录")
        return initialize(root, cfg)
    require(root.is_dir(), "目录不存在")
    require(o.get("source", "latest") == "latest", "仅允许从最新完整归档运行")
    return Ledger(root, cfg, cmd, o).run()


if __name__ == "__main__":
    start = time.monotonic()
    try:
        result = main(sys.argv[1:] or json.load(sys.stdin))
        result["timing"] = {"totalMs": round((time.monotonic() - start) * 1000)}
        print(dump(result))
    except Exception as e:
        if os.environ.get("LEDGER_DEBUG") == "1":
            traceback.print_exc()
        print(
            dump(
                dict(
                    ok=False,
                    error=str(e)
                    if isinstance(e, ValueError)
                    else type(e).__name__ + "，请检查工作簿格式、输入和写锁",
                )
            )
        )
        sys.exit(1)
