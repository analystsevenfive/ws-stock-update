import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook  # noqa: E402

import reader  # noqa: E402

SAMPLE = ROOT / "tests" / "demo BK.csv"
CODES = ["BB", "BK", "PK", "SM"]


def make_xlsx(path: Path, recorder=999999, lines=None):
    """จำลอง layout แบบในภาพ Excel: ชื่อหัวข้ออยู่คอลัมน์ A, ค่าอยู่ B:F ที่ merge ไว้"""
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "หมายเหตุ"
    ws["B1"] = "ทดสอบ"
    ws.merge_cells("B1:F1")
    ws["A2"] = "รหัสผู้บันทึก"
    ws["B2"] = recorder  # Excel เก็บเป็นตัวเลข → 0 ข้างหน้าหาย
    ws.merge_cells("B2:F2")
    ws.append(["รหัสสินค้า", "ที่เก็บ", "ผลต่อคลัง", "จำนวน", "ต้นทุน / หน่วย"])
    for line in lines or [["DEMO-A", "TEST", "ลด", 1, 1200.50],
                          ["DEMO-B", "TEST", "เพิ่ม", 1, 200.25]]:
        ws.append(line)
    ws.append([])
    wb.save(path)


class ReaderTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def write_csv(self, text, encoding="utf-8-sig"):
        p = self.dir / "ปรับสต็อค BK 9.12.2026.csv"
        p.write_bytes(text.encode(encoding))
        return p

    def assert_sample_doc(self, doc):
        self.assertTrue(doc.ok, doc.errors)
        self.assertEqual(doc.remark, "ทดสอบ")
        self.assertEqual(doc.recorder, "0999999")
        self.assertEqual([(l.product, l.location, l.effect) for l in doc.lines],
                         [("DEMO-A", "TEST", "ลด"), ("DEMO-B", "TEST", "เพิ่ม")])
        self.assertEqual(doc.lines[0].cost, Decimal("1200.50"))
        self.assertEqual(doc.total_amount, Decimal("1400.75"))
        # ค่าที่ WINSpeed แสดงจริงในช่องรวม เมื่อกรอกไฟล์ตัวอย่าง (ทดลอง 2026-12-14)
        self.assertEqual(doc.net_qty, Decimal("0"))
        self.assertEqual(doc.net_amount, Decimal("-1000.25"))

    def test_sample_csv(self):
        self.assert_sample_doc(reader.parse(SAMPLE, recorder_width=7, branch_codes=CODES))

    def test_xlsx_excel_layout(self):
        p = self.dir / "ปรับสต็อค BK 9.12.2026.xlsx"
        make_xlsx(p)
        self.assert_sample_doc(reader.parse(p, recorder_width=7, branch_codes=CODES))

    def test_cp874_csv(self):
        text = SAMPLE.read_bytes().decode("utf-8-sig")
        self.assert_sample_doc(reader.parse(self.write_csv(text, "cp874"), recorder_width=7, branch_codes=CODES))

    def test_line_errors_report_row(self):
        p = self.dir / "ปรับสต็อค BK 9.12.2026.xlsx"
        make_xlsx(p, lines=[["A1", "TEST", "ไม่มีผล", 1, 10],
                            ["", "TEST", "เพิ่ม", 0, -5],
                            ["A3", "", "ลด", "abc", 1]])
        doc = reader.parse(p, recorder_width=7, branch_codes=CODES)
        self.assertFalse(doc.ok)
        joined = "\n".join(doc.errors)
        self.assertIn("แถว 4: ผลต่อคลัง", joined)
        self.assertIn("แถว 5: รหัสสินค้าว่าง", joined)
        self.assertIn("แถว 5: จำนวน", joined)
        self.assertIn("แถว 5: ต้นทุน", joined)
        self.assertIn("แถว 6: ที่เก็บว่าง", joined)
        self.assertIn("แถว 6: จำนวน", joined)

    def test_no_lines(self):
        p = self.dir / "ปรับสต็อค BK 9.12.2026.xlsx"
        make_xlsx(p, lines=[[]])
        doc = reader.parse(p, recorder_width=7, branch_codes=CODES)
        self.assertIn("ไม่มีรายการสินค้า", doc.errors)

    def test_missing_header_and_recorder(self):
        doc = reader.parse(self.write_csv("หมายเหตุ,abc\nfoo,bar\n"), recorder_width=7, branch_codes=CODES)
        joined = "\n".join(doc.errors)
        self.assertIn("รหัสผู้บันทึก", joined)
        self.assertIn("หัวตาราง", joined)

    def test_bad_recorder(self):
        p = self.dir / "ปรับสต็อค BK 9.12.2026.xlsx"
        make_xlsx(p, recorder="ABC")
        doc = reader.parse(p, recorder_width=7, branch_codes=CODES)
        self.assertTrue(any("ต้องเป็นตัวเลข" in e for e in doc.errors))

    def test_branch_from_filename(self):
        f = lambda name: reader.branch_from_filename(Path(name), CODES)
        self.assertEqual(f("ปรับสต็อค BK 8.12.2026.csv"), ("BK", None))
        self.assertEqual(f("ปรับสต็อค_sm_8.12.2026.xlsx"), ("SM", None))
        self.assertEqual(f("ปรับสต็อคPK8.12.2026.csv")[0], "PK")
        self.assertIsNotNone(f("ปรับสต็อค 8.12.2026.csv")[1])        # ไม่มีรหัส
        self.assertIsNotNone(f("ปรับสต็อค BK PK 8.12.2026.csv")[1])  # มี 2 รหัส
        self.assertIsNotNone(f("ปรับสต็อค BKK 8.12.2026.csv")[1])    # ต้องตรงทั้งคำ

    def test_sample_branch(self):
        self.assertEqual(reader.parse(SAMPLE, recorder_width=7, branch_codes=CODES).branch, "BK")

    def test_unsupported_file(self):
        p = self.dir / "ปรับสต็อค BK.txt"
        p.write_text("x")
        self.assertFalse(reader.parse(p).ok)


if __name__ == "__main__":
    unittest.main()
