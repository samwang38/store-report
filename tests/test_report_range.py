"""提前出／自訂區間測試。執行：venv/bin/python -m unittest discover -s tests"""
import sys
import unittest
from datetime import date
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import mycoach_client  # noqa: E402
import report_worker  # noqa: E402
import server  # noqa: E402


class WeekHelpersTest(unittest.TestCase):
    def test_this_week_start(self):
        self.assertEqual(server.this_week_start(date(2026, 12, 12)), date(2026, 12, 6))   # 週六
        self.assertEqual(server.this_week_start(date(2026, 12, 6)), date(2026, 12, 6))    # 週日當天
        self.assertEqual(server.this_week_start(date(2026, 12, 7)), date(2026, 12, 6))    # 週一

    def test_is_full_week(self):
        self.assertTrue(server.is_full_week(date(2026, 11, 29), date(2026, 12, 5)))
        self.assertFalse(server.is_full_week(date(2026, 12, 6), date(2026, 12, 11)))     # 週日～週五
        self.assertFalse(server.is_full_week(date(2026, 12, 1), date(2026, 12, 7)))      # 7 天但不是週日起

    def test_partial_week_keeps_full_prev_week(self):
        d = server.compute_periods(date(2026, 12, 6), date(2026, 12, 11))
        self.assertEqual((d["prev_wk_start"], d["prev_wk_end"]), (date(2026, 11, 29), date(2026, 12, 5)))
        self.assertEqual((d["mo_start"], d["mo_end"]), (date(2026, 12, 1), date(2026, 12, 11)))


class JobRangeTest(unittest.TestCase):
    def test_full_week_without_range(self):
        self.assertEqual(report_worker.job_range("2026-12-05"), (date(2026, 11, 29), date(2026, 12, 5), True))

    def test_range_overrides(self):
        self.assertEqual(report_worker.job_range("2026-12-12", "2026-12-06", "2026-12-11"),
                         (date(2026, 12, 6), date(2026, 12, 11), False))

    def test_build_files_payload_uses_range(self):
        seen = {}

        def fake_build(payload, log=None):
            seen.update(payload)
            return [], {"sourceMeta": {}}
        with mock.patch.object(server, "build_report_excel", fake_build), \
                mock.patch.object(mycoach_client, "load_shop_session", return_value=None):
            report_worker.build_files("004", "2026-12-12", None, 8, range_start="2026-12-06", range_end="2026-12-11")
        self.assertEqual((seen["weekStart"], seen["weekEnd"]), ("2026-12-06", "2026-12-11"))
        with mock.patch.object(server, "build_report_excel", fake_build), \
                mock.patch.object(mycoach_client, "load_shop_session", return_value=None):
            report_worker.build_files("004", "2026-12-05", None, 8)
        self.assertEqual((seen["weekStart"], seen["weekEnd"]), ("2026-11-29", "2026-12-05"))


class BuildAndSendTest(unittest.TestCase):
    def run_send(self, **kw):
        files = [("門市報表.xlsx", b"a"), ("門市分析.xlsx", b"b")]
        meta = {"sourceMeta": {}}
        with mock.patch.object(report_worker, "build_files", return_value=(files, meta)), \
                mock.patch.object(report_worker, "upload_analysis", return_value="https://x/analysis") as up, \
                mock.patch.object(report_worker, "send_mail") as sm:
            report_worker.build_and_send({}, "004", "士林", kw.pop("week_end"), None, 8, "a@b", **kw)
        return up, sm.call_args

    def test_full_week_uploads_snapshot(self):
        up, call = self.run_send(week_end="2026-12-05")
        up.assert_called_once()
        subject, body = call.args[2], call.args[3]
        self.assertEqual(subject, "【週報】士林 11/29–12/05")
        self.assertIn("2026/11/29（日）到 2026/12/05（六）", body)
        self.assertEqual(len(call.kwargs["attachments"]), 1)

    def test_early_skips_snapshot_and_attaches_analysis(self):
        up, call = self.run_send(week_end="2026-12-12", range_start="2026-12-06", range_end="2026-12-11")
        up.assert_not_called()
        subject, body = call.args[2], call.args[3]
        self.assertEqual(subject, "【週報・提前版】士林 12/06–12/11")
        self.assertIn("2026/12/06（日）到 2026/12/11（五）", body)
        self.assertIn("算到 12/11", body)
        self.assertEqual(len(call.kwargs["attachments"]), 2)


if __name__ == "__main__":
    unittest.main()
