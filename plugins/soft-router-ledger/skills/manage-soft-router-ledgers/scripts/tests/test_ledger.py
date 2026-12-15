import unittest, sys, tempfile, shutil, json, os, zipfile
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import ledger as L
from openpyxl import load_workbook
from datetime import timedelta, datetime


class Flow(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name) / "台账"
        self.cfg = L.loadcfg({})
        self.call("init")
        self.ip = "192.0.2.1"
        self.other = "192.0.2.2"
        self.key = "软路由3/Name31"
        self.slot = {"router": 3, "name": "Name1", "ap": "AP2"}
        self.add = {
            "phone": "04",
            "business": "家居",
            "ip": self.ip,
            **self.slot,
            "wifi": "Demo",
            "mac": "02:00:00:00:00:01",
            "fields": {"小红书账号": "演示\n00007"},
        }

    def call(self, cmd, **o):
        argv = [cmd, "--root", str(self.root)]
        for k, v in o.items():
            argv.append("--" + k.replace("_", "-"))
            if v is not True:
                argv.append(
                    v if isinstance(v, str) else json.dumps(v, ensure_ascii=False)
                )
        return L.main(argv)

    def files(self):
        return L.paths(L.newest(self.root))

    def versions(self):
        return sorted(self.root.glob("20*"))

    def read(self, kind, sheet):
        return load_workbook(
            self.files()[kind] if kind in L.LABEL else self.root / kind
        )[sheet]

    def reg(self, kind):
        return L.payload(self.files()[kind])

    def rows(self):
        return {
            r[0].splitlines()[0]: r
            for r in self.read("inventory", "IP库存").values
            if r[7] in L.CATS
        }

    def seed(self):
        return self.call(
            "batch",
            entries=[
                {
                    "command": "add-ips-to-inventory",
                    "options": {
                        "entries": "\n".join(
                            ip + "|8888|sample|000test|2099-01-31 17:08:09|武汉"
                            for ip in (self.ip, self.other)
                        )
                    },
                },
                {"command": "add-account", "options": self.add},
            ],
        )

    def done(self):
        return self.call("complete-backend-task", phone="04", confirm=True)

    def test_count(self):
        self.seed()
        self.assertEqual(len(self.versions()), 2)
        self.assertEqual(len(list(self.versions()[-1].iterdir())), 3)
        self.assertIn("抖0｜红0", self.rows()[self.ip][0])
        self.assertEqual(self.read("routes", "软路由3")["D38"].value, "04")
        self.assertIsNone(self.read("routes", "软路由3")["D8"].value)
        self.assertTrue(self.done()["inPlace"])
        self.assertTrue(self.done()["noChange"])
        self.assertEqual(len(self.versions()), 2)
        self.assertIn("抖0｜红1", self.rows()[self.ip][0])
        self.assertEqual(self.rows()[self.ip][3], "000test")
        self.assertNotIn("000test", (self.root / L.LOG).read_text())
        self.call(
            "update-phone-fields", phone="04", fields={"抖音账号": "另一平台\n00007"}
        )
        self.assertIn("抖1｜红1", self.rows()[self.ip][0])
        self.call("update-phone-fields", phone="04", fields={"抖音账号": "改名\n00007"})
        self.assertIn("抖1｜红1", self.rows()[self.ip][0])
        self.call("offboard-account", phone="04", platform="抖音")
        self.assertTrue(self.call("query-phone", phone="04")["accounts"]["小红书"])
        self.assertIn("抖1｜红1", self.rows()[self.ip][0])
        self.assertIn("小红书", self.read(L.MONITOR, "家居")["A6"].value)
        self.assertEqual(self.read(L.MONITOR, "家居").max_row, 6)
        self.call(
            "update-phone-fields", phone="04", fields={"小红书账号": "新账号\n002"}
        )
        self.assertIn("抖1｜红2", self.rows()[self.ip][0])
        self.assertIn("抖1｜红2", self.read("routes", "软路由3")["A38"].value)

    def test_release(self):
        self.seed()
        self.done()
        self.call("offboard-account", phone="04", reason="掉线", keep_ip=True)
        self.assertEqual(self.rows()[self.ip][7], "备用")
        self.assertEqual(self.read("routes", "软路由3")["G38"].value, "待释放")
        self.assertIn("Demo", (self.root / L.TODO).read_text())
        self.assertIn("02:00:00:00:00:01", (self.root / L.TODO).read_text())
        self.assertEqual(self.read("phones", "家居").max_row, 7)
        n = len(self.versions())
        self.call("confirm-release", **self.slot, confirm=True, proxy_cleared=True)
        self.assertIn(self.ip, (self.root / L.TODO).read_text())
        self.assertTrue(
            self.call("confirm-release", **self.slot, confirm=True, proxy_cleared=True)[
                "noChange"
            ]
        )
        self.call(
            "confirm-release",
            **self.slot,
            confirm=True,
            proxy_cleared=True,
            wifi_closed=True,
        )
        self.assertNotIn("待统一释放", self.rows()[self.ip][8])
        self.assertEqual(self.read("routes", "软路由3")["G38"].value, "关闭")
        self.assertEqual(n, len(self.versions()))

    def test_replace(self):
        self.seed()
        self.done()
        self.call("replace-ip", **self.slot, new_ip=self.other, keep_ip=True)
        self.assertEqual(self.rows()[self.ip][7], "使用中")
        self.assertNotIn(
            self.ip,
            [
                r["ip"]
                for r in self.call("recommend-add-account", business="家居")["spareIps"]
            ],
        )
        self.call("complete-backend-task", **self.slot, confirm=True)
        self.assertEqual(self.rows()[self.ip][7], "备用")
        self.assertEqual(self.rows()[self.other][7], "使用中")
        self.assertIn("抖0｜红1", self.rows()[self.other][0])
        self.assertIn("抖0｜红1", self.read("routes", "软路由3")["A38"].value)

    def test_ban_swap(self):
        self.seed()
        self.done()
        self.call("offboard-account", phone="04", reason="封禁")
        self.assertEqual(self.rows()[self.ip][7], "停用")
        self.assertEqual(
            self.read("routes", "软路由3")["A38"].fill.fgColor.rgb, "FF7F1D1D"
        )
        self.call(
            "supplier-replace",
            ip=self.ip,
            entries="192.0.2.5|8888|sample|000test|2099-01-01 16:12:32|上海",
        )
        self.assertNotIn(self.ip, self.rows())
        self.assertEqual(len(self.rows()), 2)
        self.assertIn(self.ip, self.reg("inventory")["blocked"])
        self.assertEqual(self.read("routes", "软路由3")["G38"].value, "停用")

    def test_pair(self):
        self.seed()
        self.done()
        self.call("offboard-account", phone="04", reason="掉线")
        self.call(
            "confirm-release",
            **self.slot,
            confirm=True,
            proxy_cleared=True,
            wifi_closed=True,
        )

        def sync(**o):
            self.call("sync-backend", entries=[dict(self.slot, **o)])

        def check(n):
            self.assertTrue(
                self.read("routes", "软路由3")["A38"].value.endswith("红" + str(n))
            )

        sync(wifi="Demo2")
        check(1)
        sync(mac="02:00:00:00:00:02")
        check(0)
        sync(wifi="Demo", mac="02:00:00:00:00:01")
        check(1)

    def test_move(self):
        self.seed()
        self.done()
        self.call(
            "stage-ips-to-empty-names",
            entries=self.other + "|8888|sample|000test|2099-01-31 17:08:09|武汉",
            targets="软路由3-Name32",
        )
        self.call("complete-backend-task", router=3, name="Name32", confirm=True)
        self.call(
            "move-slot",
            phone="04",
            to_router=3,
            to_ap="AP2",
            to_name="Name2",
            confirm=True,
        )
        self.assertEqual(self.read("routes", "软路由3")["D39"].value, "04")
        self.assertIn("红1", self.rows()[self.other][0])

    def test_reuse(self):
        self.seed()
        self.done()
        self.call("offboard-account", phone="04", reason="掉线")
        self.call(
            "add-account",
            phone="4",
            business="家居",
            ip=self.other,
            router=1,
            name=5,
            fields={"小红书账号": "新\n2"},
            confirm=True,
        )
        with self.assertRaises(ValueError):
            self.call("replace-ip", router=1, name=5, new_ip=self.ip)
        self.call(
            "replace-ip",
            router=1,
            name=5,
            new_ip=self.ip,
            from_router=3,
            from_name=31,
            source_cleared=True,
            confirm=True,
        )
        self.assertIn("红2", self.rows()[self.ip][0])
        self.assertEqual(self.read("routes", "软路由3")["G38"].value, "待释放")
        self.assertEqual(self.read("routes", "软路由1")["B12"].value, self.ip)

    def test_restart(self):
        self.seed()
        self.done()
        self.call("task", id="a", text="核对手机")
        self.call("task", id="b", text="暂缓检查", kind="暂缓")
        self.call("task", id="c", text="核对资料")
        self.call("close-task", id="manual:a", confirm=True)
        self.assertEqual([v["id"] for v in self.call("audit")["tasks"]], ["manual:c"])
        for folder in self.versions()[:-1]:
            shutil.rmtree(folder)
        self.call("audit")
        self.assertIn("红1", self.rows()[self.ip][0])
        self.assertIn("核对资料", (self.root / L.TODO).read_text())
        self.assertEqual(len(self.versions()), 1)
        self.call("update-phone-fields", phone="04", fields={"设备型号": "Demo"})
        shutil.rmtree(self.versions()[-1])
        self.assertRaises(ValueError, self.call, "audit")

    def test_conflict(self):
        self.seed()
        self.done()
        n = len(self.versions())
        self.call(
            "update-phone-fields", phone="04", fields={"设备型号": "13"}, dry_run=True
        )
        self.assertEqual(n, len(self.versions()))
        self.assertRaises(
            ValueError,
            self.call,
            "add-account",
            **dict(self.add, phone="4", name="Name2", ip=self.other, confirm=True),
        )
        self.assertEqual(n, len(self.versions()))
        self.call(
            "add-account",
            **dict(
                self.add,
                phone="4",
                name="Name2",
                ip=self.other,
                confirm=True,
                fields={"小红书账号": "新\n008"},
            ),
        )
        self.assertEqual(self.call("query-phone", phone="4")["phone"], "4")
        self.assertEqual(self.call("query-phone", phone="04")["phone"], "04")

    def test_rollback(self):
        self.seed()
        self.done()
        snap = {p: L.digest(p) for p in self.root.rglob("*") if p.is_file()}
        with patch.object(
            L.Ledger,
            "verify",
            autospec=True,
            side_effect=[None, RuntimeError("injected")],
        ):
            with self.assertRaises(RuntimeError):
                self.call(
                    "update-phone-fields",
                    phone="04",
                    fields={"小红书账号": "回滚\n1234"},
                )
        self.assertEqual(
            snap, {p: L.digest(p) for p in self.root.rglob("*") if p.is_file()}
        )
        self.assertFalse(any(f.name.startswith(".ledger") for f in self.root.iterdir()))

    def test_backend(self):
        self.seed()
        self.done()
        fields = [
            dict(self.slot, ip=self.other, wifi="另一名称", tested=True, region="武汉")
        ]
        self.assertTrue(self.call("compare-backend", entries=fields)["differences"])
        self.assertEqual(self.rows()[self.other][7], "备用")
        self.call("sync-backend", entries=fields)
        self.assertTrue(self.call("sync-backend", entries=fields)["noChange"])
        self.assertEqual(self.rows()[self.other][7], "使用中")
        self.assertIn("红1", self.rows()[self.other][0])
        self.assertIn("红1", self.read("routes", "软路由3")["A38"].value)

    def test_fault(self):
        self.seed()
        self.done()
        self.call("fault-ip", ip=self.ip, reason="已确认故障")
        self.assertEqual(
            self.read("inventory", "IP库存")["A13"].fill.fgColor.rgb, "FFDC2626"
        )
        self.call("complete-backend-task", **self.slot, confirm=True, repaired=True)
        self.assertEqual(self.rows()[self.ip][7], "使用中")

    def test_renew(self):
        self.seed()
        self.done()
        opts = dict(ip=self.ip, request_id="test1", days=30)
        self.call("extend-expiry", **opts)
        self.assertTrue(self.call("extend-expiry", **opts)["noChange"])
        self.assertEqual(str(self.rows()[self.ip][6]), "2099-03-02 17:08:09")
        self.assertEqual(
            self.read(L.MASTER, "家居")["J11"].value, self.rows()[self.ip][6]
        )

    def test_custom(self):
        cfg = self.tmp.name + "/cfg.json"
        c = self.cfg
        c["routers"]["4"] = {"slots": 5}
        c["businesses"]["门店"] = {"page": "门店", "platform": "抖音"}
        Path(cfg).write_text(json.dumps(c))
        self.call("migrate-layout", config=cfg)
        self.assertEqual(self.read("routes", "软路由4").max_row, 12)
        self.assertEqual(self.read(L.MONITOR, "门店").max_row, 6)
        self.assertEqual(self.call("audit", config=cfg)["counts"]["slots"], 185)

    def test_share(self):
        self.seed()
        self.done()
        self.call(
            "add-account",
            **dict(
                self.add,
                phone="4",
                share=True,
                fields={"小红书账号": "演示二\n00008"},
                confirm=True,
            ),
        )
        self.call("offboard-account", phone="04", reason="消耗")
        self.assertEqual(self.rows()[self.ip][7], "使用中")
        self.assertEqual(self.read("routes", "软路由3")["D38"].value, "4")
        self.assertIn("红2", self.rows()[self.ip][0])
        self.assertTrue(
            self.call("offboard-account", phone="04", reason="消耗")["noChange"]
        )

    def test_cancel(self):
        self.seed()
        self.call("cancel-add-task", phone="04", confirm=True)
        self.assertEqual(self.read("phones", "家居").max_row, 7)
        self.assertIn("红0", self.rows()[self.ip][0])
        self.assertIn(
            self.ip,
            [
                r["ip"]
                for r in self.call("recommend-add-account", business="家居")["spareIps"]
            ],
        )

    def test_edit_md(self):
        self.call("task", id="t", text="查看设备")
        f = self.root / L.TODO
        f.write_text(f.read_text().replace("- [ ]", "- [x]"))
        self.call("sync-tasks")
        self.assertEqual(self.call("list-alerts")["tasks"], [])
        self.assertEqual(len(self.versions()), 1)

    def test_account_migration(self):
        self.seed()
        self.done()
        self.call("offboard-account", phone="04", reason="掉线")
        self.call(
            "confirm-release",
            **self.slot,
            confirm=True,
            proxy_cleared=True,
            wifi_closed=True,
        )
        self.call("remove-ip", ip=self.ip, confirm=True)
        self.assertNotIn(self.ip, self.rows())
        self.call(
            "add-ips-to-inventory",
            entries=self.ip + "|8888|a|test|2099-01-17 16:00:00|武汉",
        )
        self.assertIn("红1", self.rows()[self.ip][0])
        self.assertEqual(len(self.rows()), 2)

    def test_backend_settle(self):
        self.seed()
        self.done()
        self.call("replace-ip", **self.slot, new_ip=self.other)
        n = len(self.versions())
        self.call("sync-backend", entries=[dict(self.slot, ip=self.other)])
        self.assertTrue(self.reg("phones")["pending"])
        self.call(
            "sync-backend",
            entries=[dict(self.slot, ip=self.other, tested=True, region="武汉")],
        )
        self.assertFalse(self.reg("phones")["pending"])
        self.assertEqual(n, len(self.versions()))
        self.assertEqual(self.rows()[self.other][7], "使用中")

    def test_partial(self):
        self.seed()
        self.call(
            "add-account",
            phone="B2",
            business="家居",
            router=2,
            name=4,
            ip=self.other,
            fields={"小红书账号": "乙\n00008"},
        )
        self.done()
        self.assertEqual(list(self.reg("phones")["pending"]), ["软路由2/Name4"])
        self.assertIn("红0", self.rows()[self.other][0])
        self.assertIn("红1", self.rows()[self.ip][0])
        self.assertEqual(self.read("phones", "家居")["A9"].fill.fgColor.rgb, "FFDDEBF7")

    def test_source_lock(self):
        self.seed()
        self.done()
        lock = self.root / ".ledger-write.lock"
        lock.write_text("blocked")
        self.assertRaises(ValueError, self.call, "audit")
        self.assertEqual(lock.read_text(), "blocked")
        lock.unlink()
        l = L.Ledger(self.root, self.cfg, "task", dict(id="check", text="测试"))
        f = self.root / L.TODO
        f.write_text(f.read_text() + "\n")
        self.assertRaises(ValueError, l.run)
        self.assertFalse(lock.exists())

    def test_file_damage(self):
        self.seed()
        self.done()
        f = self.files()["inventory"]
        b = load_workbook(f)
        b.save(f)
        self.assertRaises(ValueError, self.call, "audit")

    def test_transfer_same_ip(self):
        self.seed()
        self.done()
        self.call(
            "move-slot",
            phone="04",
            ip=self.ip,
            to_router=1,
            to_name=5,
            source_cleared=True,
            confirm=True,
        )
        self.assertIn("红1", self.rows()[self.ip][0])
        self.assertIn("红1", self.read("routes", "软路由1")["A12"].value)
        self.assertIsNone(self.read("routes", "软路由3")["B38"].value)

    def test_rename_and_paint(self):
        self.seed()
        self.done()
        self.call("change-phone-id", phone="04", new_phone="XX")
        self.assertEqual(self.read("routes", "软路由3")["D38"].value, "XX")
        self.assertIn("红1", self.rows()[self.ip][0])
        self.call("mark-route-row", **self.slot)
        self.assertEqual(self.read("phones", "家居")["A8"].fill.fgColor.rgb, "FFDDEBF7")
        self.call("settle-colors", all=True, confirm=True)
        self.assertNotEqual(
            self.read("phones", "家居")["A8"].fill.fgColor.rgb, "FFDDEBF7"
        )

    def test_expiry(self):
        self.seed()
        self.done()
        ip = "192.0.2.7"
        self.call(
            "add-ips-to-inventory",
            entries=ip + "|1111|u|example|2020-01-01 10:00:00|武汉",
        )
        self.assertTrue(any(i["kind"] == "已到期" for i in self.call("audit")["tasks"]))
        self.assertNotIn(
            ip,
            [
                x["ip"]
                for x in self.call("recommend-add-account", business="家居")["spareIps"]
            ],
        )
        self.assertEqual(self.rows()[ip][7], "备用")


if __name__ == "__main__":
    unittest.main(verbosity=2)
