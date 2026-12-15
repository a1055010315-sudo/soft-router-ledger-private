from layout import *


def parse_id(name):
    seg = lines(name)
    if len(seg) < 2:
        return ""
    val = re.sub(
        r"^(?:(?:抖音号|小红书号)\s*[：:]?\s*|ID\s*[：:]\s*)", "", seg[-1], flags=re.I
    ).strip()
    return val if re.fullmatch("[A-Za-z0-9_.-]+", val) else ""


def wireless(note):
    name = re.search(r"(?:WiFi[：:]\s*|原用\s+)([^\n；;。，“,（]+)", txt(note), re.I)
    mac = re.search(r"\b(?:[0-9A-F]{2}:){5}[0-9A-F]{2}\b", txt(note), re.I)
    return [name[1].strip() if name else "", mac[0].upper() if mac else ""]


def init_slot(wifi, mac):
    return {
        "current": [wifi, mac],
        "origin": [wifi, mac],
        "gen": 0,
        "pairs": {dump([wifi, mac]): 0} if wifi and mac else {},
        "groups": [{}],
        "history": [],
    }


def change_pair(h, wifi, mac, when):
    before = h["current"]
    wi, ma = before
    wifi = txt(wifi) if wifi is not None else wi
    mac = txt(mac).replace("-", ":").upper() if mac is not None else ma
    require(
        not mac or re.fullmatch(r"(?:[A-F0-9]{2}:){5}[A-F0-9]{2}", mac), "MAC 格式错误"
    )
    if [wifi, mac] == before:
        return False
    h["history"].append([when, *before, h["gen"]])
    h["current"] = [wifi, mac]
    ow, om = h["origin"]
    pair = dump(h["current"])
    if wifi and mac:
        if pair in h["pairs"] and h["pairs"][pair] != h["gen"]:
            h["gen"] = h["pairs"][pair]
            h["origin"] = [wifi, mac]
        elif ow and om and wifi != ow and mac != om and pair not in h["pairs"]:
            h["gen"] = len(h["groups"])
            h["groups"].append({})
            h["origin"] = [wifi, mac]
        elif not ow or not om:
            h["origin"] = [wifi, mac]
        h["pairs"][pair] = h["gen"]
    return True


def add_seen(reg, platform, aid):
    key = reg.setdefault(platform, [])
    if aid in key:
        return False
    key.append(aid)
    return True


def counter(reg):
    return [len(reg.get(x, [])) for x in ("抖音", "小红书")]


def err_if_secret(s):
    require(
        not re.search(r"(?:密码|password|proxy-user)\s*[:：=]|\|\d+\|[^|]+\|", s, re.I),
        "记录不能含密码或代理串",
    )


class Marks(dict):
    def __init__(self):
        super().__init__()
        self.cleared = set()


class Tasks:
    marker = "<!-- ledger-tasks -->"
    end = "<!-- /ledger-tasks -->"

    def __init__(self, body, state, init):
        self.tasks = state.setdefault("tasks", {})
        self.closed = state.setdefault("closed", [])
        self.original = body
        self.prefix = ""
        self.suffix = ""
        self.changed = False
        if init:
            self.prefix = "# 待办\n\n"
            self.suffix = "\n\n## 启用前记录\n" + body.removeprefix("# 待办").lstrip()
            for row in body.splitlines():
                if row.startswith("- [ ] "):
                    line = row[6:]
                    name = "legacy-" + sha(line.encode())[:10]
                    if "统一" in line and "释放" in line:
                        name = "cleanup"
                    self.put(
                        name,
                        line,
                        (
                            "暂缓"
                            if "暂缓" in line
                            else "集中处理" if name == "cleanup" else "等待回告"
                        ),
                    )
            self.suffix = re.sub(r"(?m)^- \[ \] ", "- （已转入上方待办）", self.suffix)
        else:
            require(
                body.count(self.marker) == body.count(self.end) == 1,
                "待办.md 内部标识缺失，请先恢复或核对",
            )
            self.prefix, section = body.split(self.marker)
            section, self.suffix = section.split(self.end)
            found = set()
            for line in section.splitlines():
                if not line.startswith("- ["):
                    continue
                match = re.fullmatch(
                    r"- \[([ xX])\] 【(.+?)】(.*?) <!-- (.+?) -->", line
                )
                require(match, "待办行格式不一致，请先核对")
                tick, kind, label, k = match.groups()
                require(k not in found and k in self.tasks, "待办编号重复或失配")
                found.add(k)
                v = self.tasks[k]
                if tick.strip():
                    require(not v.get("managed"), "实际操作须通过相应回告结清：" + k)
                    self.finish(k, "用户在待办勾选")
                    continue
                if label != v["text"] or kind != v["kind"]:
                    require(not v.get("managed"), "任务内容与表格不一致：" + k)
                    err_if_secret(label)
                    v.update(text=label, kind=kind)
                    self.changed = True
            require(not set(self.tasks) - found, "待办条目缺失，禁止静默删除")

    def put(self, k, text, kind="等待回告", **kw):
        err_if_secret(text)
        v = {"kind": kind, "text": text.replace("\n", " "), **kw}
        if self.tasks.get(k) != v:
            self.tasks[k] = v
            self.changed = True

    def finish(self, k, why):
        if k in self.tasks:
            self.closed.append(dict(self.tasks.pop(k), id=k, result=why))
            self.changed = True

    def refresh(self, inv, now, days):
        active = set()
        dates = {}
        for addr, r in inv.items():
            if r[7] == "故障":
                k = "fault:" + addr
                self.put(
                    k,
                    f"{addr} 线路故障，核实修复或换发结果，原到期日 {txt(r[6])[:10]}。",
                    "供应商处理",
                    managed=True,
                    ip=addr,
                )
                active.add(k)
            if r[7] in ("使用中", "备用") and isinstance(r[6], datetime):
                gap = (r[6].date() - now.date()).days
                if gap <= days[2]:
                    g = dates.setdefault(str(r[6].date()), {"使用中": [], "备用": []})
                    g[r[7]].append(addr)
        for date, g in dates.items():
            k = "expiry:" + date
            active.add(k)
            gap = (datetime.fromisoformat(date).date() - now.date()).days
            level = (
                "已到期"
                if any(inv[a][6] <= now for addrs in g.values() for a in addrs)
                else (
                    "优先续费"
                    if gap <= days[0]
                    else "续费提醒" if gap <= days[1] else "近期到期"
                )
            )
            self.put(
                k,
                f"{date} 到期，使用中 {len(g['使用中'])} 条，备用 {len(g['备用'])} 条。确认续费范围。",
                level,
                managed=True,
                items=g,
            )
        for k in list(self.tasks):
            if k.startswith(("expiry:", "fault:")) and k not in active:
                self.finish(k, "状态已变更")

    def md(self):
        rows = [self.marker, "## 当前事项", ""]
        for k, v in sorted(
            self.tasks.items(), key=lambda kv: (kv[1]["kind"] == "暂缓", kv[0])
        ):
            rows.append(f"- [ ] 【{v['kind']}】{v['text']} <!-- {k} -->")
        if not self.tasks:
            rows.append("暂无待办。")
        return self.prefix + "\n".join([*rows, self.end]) + self.suffix

    def public(self):
        return [{"id": k, **v} for k, v in self.tasks.items() if v["kind"] != "暂缓"]
