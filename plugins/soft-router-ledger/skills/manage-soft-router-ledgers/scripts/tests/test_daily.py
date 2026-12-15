import unittest, sys, tempfile, shutil, json, zipfile
from pathlib import Path
from datetime import date, timedelta
import test_ledger as core
from PIL import Image
from openpyxl import load_workbook

L = core.L


class DailyTests(unittest.TestCase):
    def setUp(self):
        f = self.f = core.Flow()
        self.addCleanup(f.doCleanups)
        f.setUp()
        self.root = f.root
        self.call = f.call
        f.seed()
        f.done()

    def monitor(self, **fields):
        return self.call(
            "update-monitor", phone="04", platform="小红书", id="00007", fields=fields
        )

    def cell(self, name, pos):
        return self.f.read(name, "家居")[pos].value

    def edit(self, name, pos, val):
        path = self.root / name
        wb = load_workbook(path)
        wb["家居"][pos] = val
        wb.save(path)

    def test_partial(self):
        before = [L.digest(k) for k in self.f.files().values()]
        r = self.monitor(
            阅读量=[0, 2, None, 4, 6], 评论=[0, None, 2], 粉丝=0, 最近发布="2025-02-04"
        )
        self.assertTrue(r["inPlace"])
        self.assertEqual(before, [L.digest(k) for k in self.f.files().values()])
        self.assertIn("均值 3", self.cell(L.MONITOR, "D6"))
        self.assertIn("均 1", self.cell(L.MONITOR, "E6"))
        self.assertEqual(self.cell(L.MASTER, "F11"), "/2025-02-04")
        self.assertTrue(self.monitor(粉丝=0)["noChange"])
        self.assertTrue(self.call("audit")["ok"])

    def test_tag_and_network(self):
        self.call("update-phone-fields", phone="04", fields={"实名状态": "实名"})
        self.call(
            "replace-ip", router="3", name="Name31", new_ip=self.f.other, confirm=True
        )
        self.assertEqual(self.cell("phones", "E8"), "实名")
        self.assertTrue(self.cell(L.MASTER, "E11").endswith("\n实名"))
        self.assertTrue(self.cell(L.MONITOR, "A6").endswith("\n实名"))
        self.assertEqual(self.cell(L.MASTER, "E5"), 1)
        self.assertNotIn("密码", self.cell(L.MASTER, "I11"))
        self.assertEqual(self.cell(L.MASTER, "I11"), self.f.other + "\n武汉")

    def test_image_and_rename(self):
        path = self.root / "p.png"
        Image.new("RGB", (30, 45), "blue").save(path)
        self.monitor(主页截图=str(path), 粉丝=45, 实名状态="实名")
        self.call("change-phone-id", phone="04", new_phone="T01")
        self.assertEqual(self.cell(L.MONITOR, "C6"), 45)
        self.assertEqual(len(self.f.read(L.MONITOR, "家居")._images), 1)
        self.call(
            "update-phone-fields", phone="T01", fields={"小红书账号": "新号\n00008"}
        )
        self.assertEqual(self.cell("phones", "E8"), "待确认")
        self.assertIsNone(self.cell(L.MONITOR, "C6"))
        self.assertEqual(len(self.f.read(L.MONITOR, "家居")._images), 0)

    def test_manual(self):
        self.edit(L.MASTER, "E11", "演示\n00007\n实名")
        self.assertFalse(self.call("audit")["ok"])
        r = self.call("sync-views")
        self.assertFalse(r["inPlace"])
        self.assertEqual(self.cell("phones", "E8"), "实名")
        self.assertTrue(self.call("audit")["ok"])
        self.assertTrue(self.call("sync-views")["noChange"])

    def test_conflicting_views(self):
        self.edit(L.MASTER, "E11", "演示\n00007\n实名")
        self.edit(L.MONITOR, "A6", "04｜小红书\n演示\n00007\n未实名")
        self.edit(L.MONITOR, "H6", L.datetime(2025, 10, 1))
        r = self.call("sync-views")
        self.assertEqual(len(r["conflicts"]), 1)
        self.assertEqual(self.cell(L.MASTER, "F11"), "/2025-10-01")
        self.assertTrue(self.cell(L.MONITOR, "A6").endswith("未实名"))
        self.assertEqual(self.cell("phones", "E8"), "待确认")
        self.assertFalse(self.call("audit")["ok"])
        self.call("sync-views", resolve={"04 小红书 实名": "监看"})
        self.assertTrue(self.call("audit")["ok"])
        self.assertEqual(self.cell("phones", "E8"), "未实名")

    def test_status_date(self):
        self.monitor(状态="限流", 最近发布="2025-10-11", 违规情况="等待复核")
        self.monitor(阅读量=[100, 30], 流量异常=True)
        self.assertEqual(self.cell("phones", "F8"), "限流")
        self.assertEqual(self.cell(L.MASTER, "F11"), "限流/2025-10-11")
        self.assertEqual(self.cell(L.MONITOR, "F6"), "限流")
        self.assertEqual(self.call("monitor-summary")["monitor"]["家居"]["待评估"], 1)
        self.assertRaises(ValueError, self.monitor, 状态="正常")

    def test_two_platforms(self):
        self.call(
            "update-phone-fields", phone="04", fields={"抖音账号": "另一个\n00007"}
        )
        self.monitor(粉丝=188)
        self.assertIn("抖音", self.cell(L.MONITOR, "A6"))
        self.assertIsNone(self.cell(L.MONITOR, "C6"))
        self.assertEqual(self.cell(L.MONITOR, "C7"), 188)
        self.call("offboard-account", phone="04", platform="抖音")
        self.assertEqual(self.cell(L.MONITOR, "C6"), 188)

    def test_ads(self):
        n = len(self.f.versions())
        self.call(
            "update-master-fields",
            phone="04",
            fields={"小红书是否推流/推流日期": "是/2025-01-01"},
        )
        self.assertEqual(n, len(self.f.versions()))
        self.assertIn("推流 1", self.cell(L.MASTER, "A3"))
        self.assertTrue(self.call("audit")["ok"])

    def test_mixed(self):
        n = len(self.f.versions())
        self.call(
            "batch",
            entries=[
                dict(
                    command="update-monitor",
                    options=dict(
                        phone="04", platform="小红书", id="00007", fields={"粉丝": 68}
                    ),
                ),
                dict(
                    command="update-phone-fields",
                    options=dict(phone="04", fields={"实名状态": "未实名"}),
                ),
            ],
        )
        self.assertEqual(n + 1, len(self.f.versions()))
        self.assertEqual(self.cell("phones", "E8"), "未实名")
        self.assertEqual(self.cell(L.MONITOR, "C6"), 68)

    def test_wrong_account_and_too_many(self):
        self.assertRaises(
            ValueError,
            self.call,
            "update-monitor",
            phone="04",
            platform="小红书",
            id="123",
            fields={"粉丝": 12},
        )
        self.assertRaises(ValueError, self.monitor, 点赞=[1] * 6)
        self.assertTrue(self.call("audit")["ok"])

    def test_time(self):
        for n, v in [
            (-1, "日期异常"),
            (0, "暂不需更新"),
            (2, "暂不需更新"),
            (3, "建议更新"),
            (6, "建议更新"),
            (7, "优先更新"),
        ]:
            self.assertEqual(
                L.judge(
                    "", str(date.today() - timedelta(days=n)), date.today(), [3, 7]
                ),
                v,
            )
        self.assertEqual(L.judge("封禁", "", date.today(), [3, 7]), "下号处理")

    def test_manual_phone(self):
        path = self.f.files()["phones"]
        doc = load_workbook(path)
        meta = L.payload(path)
        doc["家居"]["E8"] = "实名"
        L.save_book(doc, path, meta)
        self.assertFalse(self.call("audit")["ok"])
        self.call("sync-views")
        self.assertTrue(self.cell(L.MASTER, "E11").endswith("实名"))
        self.assertEqual(self.cell(L.MASTER, "E5"), 1)

    def test_formula_guard(self):
        self.edit(L.MONITOR, "I6", "=0")
        self.assertRaises(ValueError, self.call, "audit")

    def test_fault_protection(self):
        self.monitor(状态="违规")
        self.monitor(粉丝=67)
        self.assertEqual(self.cell("phones", "F8"), "违规")
        self.assertRaises(
            ValueError,
            self.call,
            "update-master-fields",
            phone="04",
            fields={"小红书状态": "正常"},
        )

    def test_daily_limit(self):
        cfg = self.f.cfg
        cfg["monitorDays"]["家居"] = [2, 5]
        cfg["lowTraffic"] = {"家居": 100}
        p = self.root / "my.json"
        p.write_text(json.dumps(cfg))
        self.call("migrate-layout", config=str(p))
        self.assertIn(">=5", self.cell(L.MONITOR, "J6"))
        r = self.call(
            "update-monitor",
            config=str(p),
            phone="04",
            platform="小红书",
            id="00007",
            fields={"阅读量": [5, 8, 13, 22, 45]},
        )
        self.assertEqual(r["monitor"]["家居"]["流量异常"], 1)
        self.assertNotEqual(self.cell(L.MONITOR, "F6"), "限流")

    def test_notes(self):
        self.call(
            "update-phone-fields",
            phone="04",
            fields={
                "实名状态": "实名",
                "备注": "WiFi：Demo；IP：192.0.2.1。\n软路由3/Name31，已上号。实名栏：示例。",
            },
        )
        self.call(
            "replace-ip", router="3", name="Name31", new_ip=self.f.other, confirm=True
        )
        self.assertEqual(self.cell("phones", "I8").count("实名"), 1)
        self.assertIn("实名栏：示例", self.cell("phones", "I8"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
