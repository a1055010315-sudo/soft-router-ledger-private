"""Patch monitor cells and image anchors without re-encoding user screenshots."""

import sys, json, zipfile, copy, os, re, posixpath
from pathlib import Path
import xml.etree.ElementTree as E
from importlib.util import spec_from_file_location, module_from_spec

src = Path(sys.argv[1])
out = Path(sys.argv[2])
records = json.load(open(sys.argv[3]))
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
q = lambda x: "{" + ns + "}" + x
rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
pr = "http://schemas.openxmlformats.org/package/2006/relationships"
E.register_namespace("", ns)
with zipfile.ZipFile(src) as z:
    infos = z.infolist()
    data = {i.filename: z.read(i.filename) for i in infos}
shared = []
if "xl/sharedStrings.xml" in data:
    shared = ["".join(n.itertext()) for n in E.fromstring(data["xl/sharedStrings.xml"])]


def value(c):
    if c is None:
        return ""
    if c.get("t") == "inlineStr":
        return "".join(c.find(q("is")).itertext())
    v = c.find(q("v"))
    t = v.text if v is not None and v.text else ""
    return shared[int(t)] if c.get("t") == "s" else t


def setcell(row, col, n, v, formula=False):
    c = next((c for c in row if re.sub(r"\d", "", c.get("r", "")) == col), None)
    if c is None:
        c = E.SubElement(row, q("c"))
    c.set("r", col + str(n))
    for x in list(c):
        c.remove(x)
    c.attrib.pop("t", None)
    if formula:
        E.SubElement(c, q("f")).text = v
    elif isinstance(v, (int, float)):
        E.SubElement(c, q("v")).text = str(v)
    elif v not in ("", None):
        c.set("t", "inlineStr")
        E.SubElement(E.SubElement(c, q("is")), q("t")).text = str(v)


def phone(identity):
    return str(identity).split("\n")[0].removesuffix("号手机").strip().upper()


def account_id(identity):
    lines = str(identity).strip().split("\n")
    return lines[-1].strip() if len(lines) > 2 else ""


rels = E.fromstring(data["xl/_rels/workbook.xml.rels"])
targets = {
    x.get("Id"): posixpath.normpath("xl/" + x.get("Target").lstrip("/"))
    if not x.get("Target").startswith("/")
    else x.get("Target").lstrip("/")
    for x in rels
}
book = E.fromstring(data["xl/workbook.xml"])
changed = False
for s in book.find(q("sheets")):
    name = s.get("name")
    path = targets[s.get("{" + rel + "}id")]
    if name not in records:
        continue
    tree = E.fromstring(data[path])
    sheetdata = tree.find(q("sheetData"))
    rows = list(sheetdata)
    existing = {}
    for r in rows:
        n = int(r.get("r"))
        a = next((c for c in r if c.get("r") == "A" + str(n)), None)
        identity = value(a)
        if n >= 6 and identity and identity != "暂无账号":
            existing[phone(identity)] = (r, identity)
    incoming = records[name]
    by_id = {
        account_id(identity): (row, identity)
        for row, identity in existing.values()
        if account_id(identity)
    }
    signature = [
        (x["phone"].upper(), x["identity"], str(x.get("date", "")), x.get("status", ""))
        for x in incoming
    ]
    # Always refresh formula references, but retain unprovided values and every screenshot.
    prototype = copy.deepcopy(next((r for r in rows if int(r.get("r")) >= 6), rows[-1]))
    for r in rows:
        if int(r.get("r")) >= 6:
            sheetdata.remove(r)
    old_to_new = {}
    used = set()
    for n, entry in enumerate(incoming, 6):
        key = entry["phone"].upper()
        prior = by_id.get(account_id(entry["identity"])) or existing.get(key)
        r = copy.deepcopy(prior[0] if prior else prototype)
        r.set("r", str(n))
        for c in r:
            c.set("r", re.sub(r"\d", "", c.get("r")) + str(n))
        if prior and account_id(prior[1]) == account_id(entry["identity"]):
            old_to_new[int(prior[0].get("r")) - 1] = n - 1
        else:
            for col in "ABCDEF":
                setcell(r, col, n, "")
        setcell(r, "A", n, entry["identity"])
        if entry.get("date") is not None or entry.get("dateProvided"):
            setcell(r, "E", n, entry.get("date"))
        if "status" in entry:
            setcell(r, "D", n, entry["status"])
        setcell(r, "F", n, f'IF(OR(A{n}="",E{n}=""),"",TODAY()-INT(E{n}))', True)
        setcell(
            r,
            "C",
            n,
            f'IF(A{n}="","",IF(E{n}="","日期待补",IF(F{n}<0,"日期异常",IF(F{n}>=7,"优先更新",IF(F{n}>=3,"建议更新","暂不需更新")))))',
            True,
        )
        cells = sorted(
            list(r),
            key=lambda c: (
                len(re.sub(r"\d", "", c.get("r", ""))),
                re.sub(r"\d", "", c.get("r", "")),
            ),
        )
        for c in list(r):
            r.remove(c)
        for c in cells:
            r.append(c)
        sheetdata.append(r)
    if not incoming:
        r = copy.deepcopy(prototype)
        r.set("r", "6")
        for col in "ABCDEF":
            setcell(r, col, 6, "")
        setcell(r, "F", 6, 'IF(OR(A6="",E6=""),"",TODAY()-INT(E6))', True)
        setcell(
            r,
            "C",
            6,
            'IF(A6="","",IF(E6="","日期待补",IF(F6<0,"日期异常",IF(F6>=7,"优先更新",IF(F6>=3,"建议更新","暂不需更新")))))',
            True,
        )
        sheetdata.append(r)
    r2 = next(r for r in sheetdata if r.get("r") == "2")
    setcell(
        r2,
        "A",
        2,
        f"{len(incoming)}条登记　最近发布日来源：业务总表　主页图：用户提供照片",
    )
    dim = tree.find(q("dimension"))
    if dim is not None:
        dim.set("ref", "A1:F" + str(max(6, 5 + len(incoming))))
    # Screenshots keep their exact ZIP bytes. Only their anchors move or disappear with the account.
    relpath = posixpath.dirname(path) + "/_rels/" + posixpath.basename(path) + ".rels"
    if relpath in data:
        sr = E.fromstring(data[relpath])
        for x in sr:
            if not x.get("Type", "").endswith("/drawing"):
                continue
            drawing = (
                posixpath.normpath(posixpath.dirname(path) + "/" + x.get("Target"))
                if not x.get("Target").startswith("/")
                else x.get("Target").lstrip("/")
            )
            dt = E.fromstring(data[drawing])
            dn = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
            for anchor in list(dt):
                fr = anchor.find(dn + "from")
                rr = fr.find(dn + "row") if fr is not None else None
                if rr is None:
                    continue
                oldrow = int(rr.text)
                if oldrow < 5:
                    continue
                if oldrow not in old_to_new:
                    dt.remove(anchor)
                    continue
                delta = old_to_new[oldrow] - oldrow
                for tag in ("from", "to"):
                    ar = anchor.find(dn + tag)
                    rn = ar.find(dn + "row") if ar is not None else None
                    if rn is not None:
                        rn.text = str(int(rn.text) + delta)
            data[drawing] = E.tostring(dt, encoding="utf-8", xml_declaration=True)
    data[path] = E.tostring(tree, encoding="utf-8", xml_declaration=True)
    changed = True
calc = book.find(q("calcPr"))
if calc is None:
    calc = E.SubElement(book, q("calcPr"))
calc.set("calcMode", "auto")
calc.set("fullCalcOnLoad", "1")
data["xl/workbook.xml"] = E.tostring(book, encoding="utf-8", xml_declaration=True)
with zipfile.ZipFile(out, "w") as z:
    for info in infos:
        z.writestr(info, data[info.filename])
spec = spec_from_file_location(
    "ledger_xlsx_format", Path(__file__).with_name("xlsx-format.py")
)
format_module = module_from_spec(spec)
spec.loader.exec_module(format_module)
format_module.repair(out, "monitor")
