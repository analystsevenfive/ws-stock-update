import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import winspeed  # noqa: E402


class SaveButtonTest(unittest.TestCase):
    def test_requires_unique_button_on_original_form(self):
        from unittest.mock import Mock
        ws = Mock()
        ws.current_title.return_value = "<Bangkok (HQ)>"
        ws._windows.return_value = []
        form = ws.form.return_value
        form.handle = 42
        btn = Mock()
        btn.window_text.return_value = "Save"
        btn.control_id.return_value = 1002
        form.descendants.return_value = [btn]
        from unittest.mock import patch
        from types import SimpleNamespace
        item = btn.parent.return_value
        item.class_name.return_value = "FNUDO380"
        item.rectangle.return_value = SimpleNamespace(left=65, right=121, top=541, bottom=563)
        form.rectangle.return_value = SimpleNamespace(left=0, right=979, top=0, bottom=569)
        with patch.object(winspeed.ctypes.windll.user32, "GetForegroundWindow", return_value=42):
            self.assertIs(winspeed.WinSpeed.save_button(ws, 42, "Bangkok"), item)
        for handle, branch, buttons in [(43, "Bangkok", [btn]), (42, "Other", [btn]),
                                        (42, "Bangkok", [btn, btn]), (42, "Bangkok", [])]:
            form.descendants.return_value = buttons
            with self.assertRaises(winspeed.WinSpeedError):
                winspeed.WinSpeed.save_button(ws, handle, branch)


class SaveTest(unittest.TestCase):
    def setUp(self):
        from unittest.mock import Mock, patch
        self.doc = Mock(branch="BK", lines=[], net_qty=1, net_amount=10)
        self.ws = Mock()
        self.ws.totals.return_value = (1, 10)
        self.ws.fill_header.return_value = "123"
        self.btn = self.ws.save_button.return_value
        for patcher in [patch.object(winspeed, "WinSpeed", return_value=self.ws),
                        patch.object(winspeed.reader, "load_config", return_value=self.config()),
                        patch.object(winspeed.time, "sleep")]:
            patcher.start()
            self.addCleanup(patcher.stop)

    @staticmethod
    def config():
        import configparser
        cfg = configparser.ConfigParser()
        cfg.optionxform = str
        cfg["branches"] = {"BK": "Bangkok"}
        return cfg

    def test_timeout_never_closes_or_retries(self):
        self.btn.click_input.side_effect = TimeoutError()
        result = winspeed.process(self.doc, True)
        self.assertTrue(result.pending)
        self.assertFalse(result.saved)
        self.btn.click_input.assert_called_once_with()
        self.ws.close_form_no_save.assert_not_called()

    def test_negative_stock_rejection(self):
        from unittest.mock import Mock
        box = self.ws.window.return_value
        box.class_name.return_value = "#32770"
        msg, ok = Mock(), Mock()
        msg.window_text.return_value = "รหัสสินค้า [X] เมื่อทำรายการติดลบ 1 ยกเลิกการบันทึก !!!"
        ok.window_text.return_value = "OK"
        box.children.return_value = [msg, ok]
        result = winspeed.process(self.doc, True)
        self.assertFalse(result.ok or result.pending or result.saved)
        self.assertIn("ติดลบ", result.message)
        ok.click.assert_called_once_with()
        self.btn.click_input.assert_called_once_with()

    def test_click_is_not_confirmation(self):
        result = winspeed.process(self.doc, True)
        self.assertTrue(result.pending)
        self.assertFalse(result.saved)
        self.assertEqual(result.doc_no, "123")
        self.btn.click_input.assert_called_once_with()

    def test_mismatch_blocks_save(self):
        self.ws.totals.return_value = (2, 10)
        self.assertFalse(winspeed.process(self.doc, True).ok)
        self.ws.save_button.assert_not_called()

    def test_default_never_saves(self):
        self.assertTrue(winspeed.process(self.doc).ok)
        self.ws.save_button.assert_not_called()


class GridScrollingTest(unittest.TestCase):
    def make_ws(self):
        ws = object.__new__(winspeed.WinSpeed)
        ws._last_grid_row = 0
        ws.actions = []
        ws.focused = lambda: (None, "PREVIOUS")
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
        self.assertEqual(ws.actions.count(("click", (952, bottom + 1))), 5)
        self.assertEqual(ws.actions.count(("click", (winspeed.X_PRODUCT, bottom))), 5)

    def test_already_scrolled(self):
        ws = self.make_ws()
        ws.focused = lambda: (None, "")
        ws._last_grid_row = 15
        y = ws._row_y(object(), 16)
        self.assertEqual(ws.actions, [("click", (winspeed.X_PRODUCT, y))])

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
