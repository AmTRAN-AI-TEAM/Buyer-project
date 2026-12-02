from __future__ import annotations

import unittest

from buyer_reports.ctb import (
    _append_ctb_negative_dxf,
    _append_ctb_negative_formatting,
    _patch_ctb_eta_sheet_xml,
    _patch_ctb_sheet_name,
    _patch_ctb_worksheet_formula_references,
    _set_workbook_recalculation,
)


class CtbXmlPatchTests(unittest.TestCase):
    def test_sheet_patch_preserves_markup_compatibility_namespaces(self) -> None:
        source = b'''<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
           mc:Ignorable="x14ac"
           xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="n"><v>2</v></c>
      <c r="B1" s="1"><f>A1*2</f><v>4</v></c>
    </row>
  </sheetData>
</worksheet>'''

        patched = _patch_ctb_eta_sheet_xml(
            source,
            {(1, 1): 7, (1, 3): None},
            {(1, 2): 14},
        )

        self.assertIn(b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"', patched)
        self.assertIn(b'mc:Ignorable="x14ac"', patched)
        self.assertIn(b'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"', patched)
        self.assertNotIn(b"ns0:", patched)
        self.assertIn(b'<c r="A1" s="1"><v>7</v></c>', patched)
        self.assertIn(b'<c r="B1" s="1"><f>A1*2</f><v>14</v></c>', patched)
        self.assertIn(b'<c r="C1"></c>', patched)

    def test_workbook_recalculation_patch_preserves_alternate_content(self) -> None:
        source = b'''<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
          mc:Ignorable="x15"
          xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">
  <mc:AlternateContent>
    <mc:Choice Requires="x15"><x15:futureFeature/></mc:Choice>
  </mc:AlternateContent>
  <calcPr calcId="1"/>
</workbook>'''

        patched = _set_workbook_recalculation(source)

        self.assertIn(b'mc:Ignorable="x15"', patched)
        self.assertIn(b'Requires="x15"', patched)
        self.assertIn(b'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"', patched)
        self.assertIn(b'calcId="1"', patched)
        self.assertIn(b'calcMode="auto"', patched)
        self.assertIn(b'fullCalcOnLoad="1"', patched)
        self.assertIn(b'forceFullCalc="1"', patched)
        self.assertNotIn(b"ns0:", patched)

    def test_workbook_recalculation_patch_adds_missing_calc_pr(self) -> None:
        source = (
            b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            b"<sheets/></workbook>"
        )

        patched = _set_workbook_recalculation(source)

        self.assertIn(
            b'<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>',
            patched,
        )

    def test_package_formula_patch_rewrites_embedded_and_removes_external_links(self) -> None:
        source = b'''<worksheet>
  <sheetData><row r="1">
    <c r="A1"><f>VLOOKUP(A1,[1]BOM1!B:H,7,0)</f><v>1</v></c>
    <c r="B1"><f>VLOOKUP(A1,[2]Missing!A:B,2,0)</f><v>1</v></c>
    <c r="C1"><f>'CTB-\xe6\x8e\x92\xe7\xa8\x8b'!Q9</f><v>1</v></c>
  </row></sheetData></worksheet>'''

        patched = _patch_ctb_worksheet_formula_references(
            source,
            {"BOM1", "CTB-排程"},
            {"CTB-排程": "CTB"},
        )

        self.assertIn(b"'BOM1'!B:H", patched)
        self.assertIn(b"'CTB'!Q9", patched)
        self.assertIn(b'<c r="B1"></c>', patched)
        self.assertNotIn(b"[1]", patched)
        self.assertNotIn(b"[2]", patched)

    def test_package_sheet_name_and_negative_formatting_patch(self) -> None:
        workbook = b'''<workbook><sheets>
          <sheet name="CTB-\xe6\x8e\x92\xe7\xa8\x8b" r:id="rId1"/>
        </sheets><definedNames>
          <definedName>'CTB-\xe6\x8e\x92\xe7\xa8\x8b'!$A$1:$Q$9</definedName>
        </definedNames></workbook>'''
        renamed = _patch_ctb_sheet_name(workbook, {"CTB-排程": "CTB"})
        self.assertIn(b'name="CTB"', renamed)
        self.assertIn(b"'CTB'!$A$1:$Q$9", renamed)
        self.assertNotIn("CTB-排程".encode(), renamed)

        styles, dxf_id = _append_ctb_negative_dxf(
            b'<styleSheet><dxfs count="1"><dxf/></dxfs></styleSheet>'
        )
        sheet = b"<worksheet><sheetData/><pageMargins/></worksheet>"
        sheet = _append_ctb_negative_formatting(
            sheet,
            [9],
            [(17, object()), (18, object())],
            dxf_id,
        )
        self.assertEqual(dxf_id, 1)
        self.assertIn(b'rgb="FFFF0000"', styles)
        self.assertEqual(sheet.count(b"<conditionalFormatting"), 2)
        self.assertIn(b'sqref="Q9:R9"', sheet)


if __name__ == "__main__":
    unittest.main()
