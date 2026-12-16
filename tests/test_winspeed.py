import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import winspeed  # noqa: E402


class GridScrollingTest(unittest.TestCase):
    def make_ws(self):
        ws = object.__new__(winspeed.WinSpeed)
        ws._last_grid_row = 0
        ws.actions = []
        ws.click_in = lambda form, point: ws.actions.append(("click", point))
        ws.keys = lambda keys, pause=0: ws.actions.append(("keys", keys))
        return ws

    def test_first_fifteen_rows_use_distinct_positions(self):
        ws = self.make_ws()
        ys = self.positions(ws, 15)
        self.assertEqual(ys[0], winspeed.GRID_ROW1_Y)
        self.assertEqual(ys[-1], winspeed.GRID_ROW1_Y + winspeed.GRID_ROW_H * 14)
        self.assertFalse(ws.actions)

    def test_rows_after_fifteen_scroll_and_use_bottom_slot(self):
        ws = self.make_ws()
        ys = self.positions(ws, 20)
        bottom = winspeed.GRID_ROW1_Y + winspeed.GRID_ROW_H * 14
        self.assertEqual(ys[14:], [bottom] * 6)
        self.assertEqual(ws.actions.count(("keys", "{DOWN}")), 5)
        self.assertEqual(ws.actions.count(("click", (winspeed.X_PRODUCT, bottom))), 5)

    def positions(self, ws, count):
        ys = []
        for n in range(1, count + 1):
            ys.append(ws._row_y(object(), n))
            ws._last_grid_row = n
        return ys

    def test_scroll_stuck_does_not_overwrite(self):
        from types import SimpleNamespace
        ws = self.make_ws()
        ws.form = object
        ws._last_grid_row = 15
        ws.focused = lambda: (None, "PREVIOUS")
        ws.type_text = lambda *args: self.fail("overwrite")
        with self.assertRaisesRegex(winspeed.WinSpeedError, "ไม่ว่าง"):
            ws.fill_line(16, SimpleNamespace(row=19, product="NEW"))
        self.assertEqual(ws._last_grid_row, 15)

    def test_rejects_non_sequential_rows(self):
        ws = self.make_ws()
        with self.assertRaisesRegex(winspeed.WinSpeedError, "ตามลำดับ"):
            ws._row_y(object(), 2)

    def test_rejects_zero_row(self):
        with self.assertRaises(winspeed.WinSpeedError):
            winspeed.WinSpeed._visible_row(0)


if __name__ == "__main__":
    unittest.main()
