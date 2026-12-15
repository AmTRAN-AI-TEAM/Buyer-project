from __future__ import annotations

import unittest

from buyer_reports.raken_components.models import (
    RakenAllocation,
    RakenChildSpec,
    RakenDemandEntry,
    RakenDetail,
    RakenGroup,
)


class RakenValueModelTests(unittest.TestCase):
    def test_value_models_preserve_source_and_allocation_metadata(self) -> None:
        group = RakenGroup(4, "PARENT", "MODEL", "remark", "2", "ORG", "CTRL", "10", 0.25)
        detail = RakenDetail(5, "CHILD", 2.0, "MODEL", "remark", "ORG", "CTRL", "10", 0.25, "2")
        allocation = RakenAllocation(6, "CHILD", 0.75)
        child = RakenChildSpec("CHILD", 2.0, 7, "MODEL", "remark", "ORG", "CTRL", "10", 0.75, "2")
        demand = RakenDemandEntry(8, "PARENT", "CHILD", "MODEL", "VC-1", "2", 2.0)

        self.assertEqual((group.source_row, group.part, group.allocation), (4, "PARENT", 0.25))
        self.assertEqual((detail.source_row, detail.use, detail.use_value), (5, 2.0, "2"))
        self.assertEqual((allocation.part, allocation.allocation), ("CHILD", 0.75))
        self.assertEqual((child.source_row, child.control_pn, child.allocation), (7, "CTRL", 0.75))
        self.assertEqual((demand.parent, demand.vendor, demand.use), ("PARENT", "VC-1", 2.0))


if __name__ == "__main__":
    unittest.main()
