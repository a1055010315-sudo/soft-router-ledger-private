"""Durable per-workbook state and an atomic local publication with a recovery journal."""

import os, sys, hashlib, json, re, shutil, uuid, tempfile, zipfile, time
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
from lxml import etree as X

HOME = Path(__file__).resolve().parents[1]
TEMPLATES = HOME / "assets/templates"
LABEL = {"inventory": "IP库存表", "routes": "软路由台账", "phones": "手机账号对应表"}
LOG = "操作记录.md"
TODO = "待办.md"
MASTER = "业务总表.xlsx"
MONITOR = "账号监看表.xlsx"
PAT = r"\d{8}_\d{4}(?:\d{2})?(?:-\d{3})?"
META = "customXml/soft-router-state.xml"


def require(ok, msg):
    if not ok:
        raise ValueError(msg)


def dump(v):
    return json.dumps(v, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def sha(b):
    return hashlib.sha256(b).hexdigest()


def digest(p):
    return sha(p.read_bytes()) if p.is_file() else None


def loadcfg(o):
    cfg = json.loads((HOME / "config/default.json").read_text("utf8"))
    if o.get("config"):
        cfg.update(json.loads(Path(o["config"]).read_text("utf-8-sig")))
    for rid, r in cfg["routers"].items():
        occupied = set()
        require(rid.isdigit() and 0 < r["slots"] <= 1000, "路由配置错误")
        for ap, (lo, hi) in r.get("aps", {}).items():
            ids = set(range(lo, hi + 1))
            require(
                1 <= lo <= hi <= r["slots"] and not ids & occupied, "AP 映射重叠或越界"
            )
            occupied.update(ids)
    require(
        1 <= cfg["capacity"] <= 3 and len(cfg["regions"]) <= 7,
        "容量或地区分区数量超出当前底表",
    )
    return cfg


def newest(root):
    versions = [
        v
        for folder in [root, root / "归档"]
        if folder.exists()
        for v in folder.iterdir()
        if v.is_dir() and re.fullmatch(PAT, v.name)
    ]
    require(versions, "没有完整时间归档，请先初始化")
    src = max(versions, key=lambda v: v.name)
    require(sum(v.name == src.name for v in versions) == 1, "同名归档冲突")
    return src


def paths(a):
    return {k: a / (n + "_" + a.name + ".xlsx") for k, n in LABEL.items()}


def payload(src):
    with zipfile.ZipFile(src) as z:
        if META not in z.namelist():
            legacy = "customXml/soft-router-active-tasks.xml"
            if legacy in z.namelist():
                require(
                    not json.loads(X.fromstring(z.read(legacy)).text),
                    "旧版有活动任务，需按实际状态迁移后再初始化",
                )
            return None
        node = X.fromstring(z.read(META))
        require(
            sha(node.text.encode()) == node.get("digest"), "内部记录校验失败，禁止重置"
        )
        return json.loads(node.text)


def pack(p, obj, caches):
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    text = dump(obj)
    meta = X.Element("{urn:ledger:state:v2}ledger", digest=sha(text.encode()))
    meta.text = text

    def xml(t):
        return X.tostring(t, encoding="UTF-8", xml_declaration=True)

    temp = p.with_suffix(".part")
    with (
        zipfile.ZipFile(p) as z,
        zipfile.ZipFile(temp, "w", compression=zipfile.ZIP_DEFLATED) as out,
    ):
        for info in z.infolist():
            n = info.filename
            raw = z.read(n)
            if n == META:
                continue
            if obj is not None and n in ["[Content_Types].xml", "_rels/.rels"]:
                tree = X.fromstring(raw)
                pre = "{" + X.QName(tree).namespace + "}"
                if n.startswith("["):
                    X.SubElement(
                        tree,
                        pre + "Override",
                        PartName="/" + META,
                        ContentType="application/xml",
                    )
                else:
                    X.SubElement(
                        tree,
                        pre + "Relationship",
                        Id="ledgerStateV2",
                        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
                        Target=META,
                    )
                raw = xml(tree)
            if n in caches:
                tree = X.fromstring(raw)
                for c in tree.findall(".//{*}c"):
                    if c.get("r") in caches[n] and c.find("{*}f") is not None:
                        v = c.find("{*}v")
                        if v is None:
                            v = X.SubElement(c, "{" + ns + "}v")
                        value = caches[n][c.get("r")]
                        if isinstance(value, str):
                            c.set("t", "str")
                        v.text = str(value)
                raw = xml(tree)
            out.writestr(info, raw)
        if obj is not None:
            out.writestr(META, xml(meta))
    os.replace(temp, p)


def replace_file(src, target):
    tmp = target.with_name(".ledger-" + uuid.uuid4().hex + ".tmp")
    try:
        shutil.copyfile(src, tmp)
        os.replace(tmp, target)
    finally:
        tmp.unlink(missing_ok=True)


class Store:
    def __init__(self, root, cfg):
        self.root = root
        self.lock = root / ".ledger-write.lock"
        require(not self.lock.exists(), "存在写锁，先检查未完成的发布，禁止覆盖")
        self.now = datetime.now(ZoneInfo(cfg["timezone"])).replace(
            tzinfo=None, microsecond=0
        )
        self.src = newest(root)
        self.files = paths(self.src)
        require(
            all(f.is_file() for f in self.files.values()),
            "最新归档缺少完整三表，禁止回退",
        )
        self.files.update({n: root / n for n in (LOG, TODO, MASTER, MONITOR)})
        self.hash = {k: digest(f) for k, f in self.files.items()}
        for n in (MASTER, MONITOR):
            require(self.hash[n], "缺少根目录" + n)
        self.log = (root / LOG).read_text("utf8") if self.hash[LOG] else ""
        head = re.search(r"<!-- ledger-v2 ([^ ]+) ([a-f0-9]+) -->", self.log)
        require(
            not head or head[1] == self.src.name,
            "最新归档已丢失或选错目录，请找回最后成功版本",
        )
        self.parts = {k: payload(self.files[k]) for k in LABEL}
        self.initial = not any(self.parts.values())
        require(self.initial == (not head), "操作记录或工作簿历史缺失，禁止从零重建")
        if not self.initial:
            require(
                all(self.parts.values()) and sha(dump(self.parts).encode()) == head[2],
                "三表历史缺失或不一致，请恢复完整最新版本",
            )
            require(
                all(
                    v.get("kind") == k and v.get("schema") == 2
                    for k, v in self.parts.items()
                ),
                "内部版本错误",
            )
        self.todo = (root / TODO).read_text("utf8") if self.hash[TODO] else "# 待办\n"

    def version(self, inplace):
        if inplace:
            return self.src.name
        base = self.now.strftime("%Y%m%d_%H%M%S")
        require(base >= self.src.name.split("-")[0], "当前时间早于最新归档")
        for i in range(1000):
            name = base + (f"-{i:03}" if i else "")
            if name > self.src.name and not (self.root / name).exists():
                return name
        raise ValueError("版本号冲突")

    def check(self):
        require(newest(self.root) == self.src, "有更新版本，停止发布")
        for k, f in self.files.items():
            require(
                not f.with_name("~$" + f.name).exists() and digest(f) == self.hash[k],
                "源文件变化或正被编辑：" + f.name,
            )

    def publish(self, stage, version, edited, verify):
        target = self.root / version
        inplace = self.src == target
        newpaths = paths(target)
        root = self.root
        saved = []
        published = False
        keep = False
        with self.lock.open("x", encoding="utf8") as lock:
            lock.write(
                dump(
                    {
                        "pid": os.getpid(),
                        "stage": stage.name,
                        "version": version,
                        "source": self.src.name,
                    }
                )
            )
        try:
            self.check()
            back = stage / "rollback"
            back.mkdir()
            for k in edited:
                if k in LABEL and not inplace:
                    continue
                f = self.files[k]
                if self.hash[k]:
                    shutil.copyfile(f, back / f.name)
            self.check()
            if not inplace:
                os.rename(stage / version, target)
                published = True
            for k in sorted(edited):
                if k in LABEL and not inplace:
                    continue
                f = self.files[k]
                require(digest(f) == self.hash[k], "保存前源文件有变化")
                replace_file(
                    stage / version / f.name if k in LABEL else stage / f.name, f
                )
                saved.append(k)
            verify(newpaths, root)
        except BaseException:
            try:
                for k in reversed(saved):
                    f = self.files[k]
                    if self.hash[k]:
                        replace_file(back / f.name, f)
                    else:
                        f.unlink(missing_ok=True)
                if published:
                    os.rename(target, stage / version)
            except BaseException:
                keep = True
                raise RuntimeError("自动恢复失败，保留写锁和临时恢复目录")
            raise
        finally:
            if not keep:
                self.lock.unlink(missing_ok=True)
