from __future__ import annotations

import datetime as dt
import unittest

from buyer_reports.ctb_models import Period
from buyer_reports.ctb_schedule import avtc_eta_lead_days, avtc_eta_schedule_for_template_rows


def _periods() -> list[Period]:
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
        self.assertEqual(avtc_eta_lead_days("PD2"), 28)
        self.assertEqual(avtc_eta_lead_days("PD2&SET"), 28)
        self.assertEqual(avtc_eta_lead_days("SET/AV BAR"), 14)
        self.assertEqual(avtc_eta_lead_days("JIT"), 7)
        self.assertIsNone(avtc_eta_lead_days("呆料"))

    def test_first_negative_balance_is_back_scheduled_to_set(self) -> None:
        schedules = avtc_eta_schedule_for_template_rows(
            _periods(),
            [(204, "03204000320I", "SET")],
            demand=[0, 0, 0, 0, 2005],
            other=[0, 0, 0, 0, 0],
            initial_sum_cols=(17, 20),
            period_start_col=17,
        )

        self.assertEqual(schedules[204], [0, 0, 2005, 0, 0])

    def test_balance_without_negative_value_leaves_eta_blank(self) -> None:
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


if __name__ == "__main__":
    unittest.main()
