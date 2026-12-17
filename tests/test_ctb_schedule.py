from __future__ import annotations

import datetime as dt
import unittest

from buyer_reports.ctb_models import Period
from buyer_reports.ctb import _flexible_eta_schedule
from buyer_reports.ctb_schedule import avtc_eta_lead_days, avtc_eta_schedule_for_template_rows


def _periods() -> list[Period]:
    """建立跨年連續五週的測試週期，供各排程案例共用。"""
    starts = [
        dt.date(2026, 12, 12),
        dt.date(2026, 12, 19),
        dt.date(2026, 12, 26),
        dt.date(2027, 1, 2),
        dt.date(2027, 1, 9),
    ]
    return [
        Period(
            label=str(start),
            start=start,
            header1="",
            header2="",
            header3="",
            header4="",
            source_col=index + 1,
        )
        for index, start in enumerate(starts)
    ]


class AvtcEtaScheduleTests(unittest.TestCase):
    def test_avtc_category_aliases(self) -> None:
        """確認 AVTC 料件類別別名會對應正確的 ETA 提前天數。"""
        self.assertEqual(avtc_eta_lead_days("PD2"), 28)
        self.assertEqual(avtc_eta_lead_days("PD2&SET"), 28)
        self.assertEqual(avtc_eta_lead_days("SET/AV BAR"), 14)
        self.assertEqual(avtc_eta_lead_days("JIT"), 7)
        self.assertIsNone(avtc_eta_lead_days("呆料"))

    def test_first_negative_balance_is_back_scheduled_to_set(self) -> None:
        """確認首次出現負 Balance 時，SET 料件會依提前天數回排 ETA。"""
        schedules = avtc_eta_schedule_for_template_rows(
            _periods(),
            [(204, "03204000320I", "SET")],
            demand=[0, 0, 0, 0, 2005],
            other=[0, 0, 0, 0, 0],
            initial_sum_cols=(17, 20),
            period_start_col=17,
        )

        self.assertEqual(schedules[204], [0, 0, 2005, 0, 0])

    def test_rechecks_later_negative_balances_after_each_eta(self) -> None:
        """確認排入第一筆 ETA 後會重算 Balance，並處理後續週期的新短缺。"""
        schedules = avtc_eta_schedule_for_template_rows(
            _periods(),
            [(204, "03204000320I", "SET")],
            demand=[0, 150, 0, 150, 0],
            other=[0, 0, 0, 0, 0],
            over_shortage=100,
            initial_sum_cols=(100, 100),
            period_start_col=17,
        )

        # The first ETA resolves the shortage in period 2.  Recalculating
        # Balance then exposes another shortage in period 4, which gets a
        # second ETA in the same row.
        self.assertEqual(schedules[204], [50, 150, 0, 0, 0])

    def test_balance_without_negative_value_leaves_eta_blank(self) -> None:
        """確認所有週期的 Balance 都未轉負時，不會安排 ETA。"""
        schedules = avtc_eta_schedule_for_template_rows(
            _periods(),
            [(204, "03204000320I", "SET")],
            demand=[0, 0, 0, 0, 10],
            other=[0, 0, 0, 0, 0],
            over_shortage=20,
            initial_sum_cols=(17, 20),
            period_start_col=17,
        )

        self.assertEqual(schedules[204], [0, 0, 0, 0, 0])

    def test_flexible_schedule_uses_previous_other_like_ctb_balance_formula(self) -> None:
        """確認彈性版型的 Balance 會把前一週 Other 納入下一週計算。"""
        periods = _periods()
        schedules = _flexible_eta_schedule(
            periods,
            demand=[0, 0, 0, 0, 0],
            other=[-100, 0, 0, 0, 0],
            initial_balance=50,
            category="SET",
            eta_rows=[204],
        )

        # The first shortage occurs in the second period because the first
        # period's Other value carries into the next Balance formula.
        self.assertEqual(schedules[204], [50, 0, 0, 0, 0])

    def test_flexible_schedule_rechecks_later_negative_balances(self) -> None:
        """確認彈性版型排入 ETA 後會重新檢查基準 Balance 中的後續短缺。"""
        schedules = _flexible_eta_schedule(
            _periods(),
            demand=[0, 0, 0, 0, 0],
            other=[0, 0, 0, 0, 0],
            initial_balance=0,
            category="SET",
            eta_rows=[204],
            baseline_balances=[100, -50, -50, -200, -200],
        )

        self.assertEqual(schedules[204], [50, 150, 0, 0, 0])


if __name__ == "__main__":
    unittest.main()
