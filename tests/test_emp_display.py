"""員工姓名顯示設定測試。執行：venv/bin/python -m unittest discover -s tests"""
import sys
import unittest
from datetime import date
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import server  # noqa: E402


class EmpDisplayTest(unittest.TestCase):
    def label(self, cfg, code="SA2498", cn="洪琨智", en="Justin"):
        with server.emp_display_override(cfg):
            return server.emp_label(code, cn, en)

    def test_default_is_english(self):
        self.assertEqual(self.label({}), "SA2498 Justin")
        self.assertEqual(self.label({"fields": []}), "SA2498 Justin")
        self.assertEqual(self.label({"fields": ["bogus"]}), "SA2498 Justin")

    def test_fixed_order_cn_en_alias(self):
        cfg = {"fields": ["alias", "en", "cn"], "aliases": {"SA2498": "阿智"}}
        self.assertEqual(self.label(cfg), "SA2498 洪琨智 Justin 阿智")

    def test_alias_only_and_fallbacks(self):
        cfg = {"fields": ["alias"], "aliases": {"SA2498": "阿智"}}
        self.assertEqual(self.label(cfg), "SA2498 阿智")
        # 沒設別名 → 退回中文名
        self.assertEqual(self.label(cfg, code="SA3011", cn="蘇悅", en="Yue"), "SA3011 蘇悅")
        # 沒英文名 → 退回中文名；都沒有 → 只有代碼
        self.assertEqual(self.label({"fields": ["en"]}, en=""), "SA2498 洪琨智")
        self.assertEqual(self.label({"fields": ["en"]}, cn="", en=""), "SA2498")
        self.assertEqual(self.label({"fields": ["en"]}, cn="SA2498", en="nan"), "SA2498")

    def test_dedupe_case_insensitive(self):
        cfg = {"fields": ["en", "alias"], "aliases": {"SA2498": "justin"}}
        self.assertEqual(self.label(cfg), "SA2498 Justin")

    def test_override_restored(self):
        with server.emp_display_override({"fields": ["cn"]}):
            pass
        self.assertIsNone(server._DISPLAY_OVERRIDE)

    def test_employees_from_sales(self):
        df = pd.DataFrame({
            "單據日期": pd.to_datetime(["2026-12-01", "2026-12-02", "2026-12-03"]),
            "員工代碼": ["SA2498", "SA3011", "SA1092"],
            "員工名稱": ["洪琨智", "蘇悅", "SA1092"],
            "員工英文名": ["Justin", "", ""],
            "NET": [100.0, 200.0, 300.0],
            "數量": [1, 1, 1],
        })
        with server.emp_display_override({"fields": ["en"]}):
            emps = server.employees_from_sales(df, date(2026, 12, 1), date(2026, 12, 31), [("SA1092", "王彥翔")])
        self.assertEqual(emps, [("SA1092", "SA1092 王彥翔"), ("SA2498", "SA2498 Justin"), ("SA3011", "SA3011 蘇悅")])


if __name__ == "__main__":
    unittest.main()
