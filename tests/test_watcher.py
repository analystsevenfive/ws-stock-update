import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import watcher  # noqa: E402


class WatcherTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        root = Path(self.tmp.name)
        self.settings = {
            "inbox": root / "inbox",
            "done": root / "done",
            "review": root / "review",
            "error": root / "error",
            "log": root / "logs",
            "allow_save": False,
            "settle_seconds": 0.1,
        }
        for value in self.settings.values():
            if isinstance(value, Path):
                value.mkdir(parents=True, exist_ok=True)

    def tearDown(self):
        self.tmp.cleanup()

    def copy_sample(self, name="ปรับสต็อค BK test.csv"):
        target = self.settings["inbox"] / name
        target.write_bytes((ROOT / "tests" / "demo BK.csv").read_bytes())
        return target

    def test_dry_run_success_moves_to_review(self):
        source = self.copy_sample()
        calls = []

        def runner(doc, allow_save, shots):
            calls.append((doc.branch, allow_save, shots))
            return SimpleNamespace(ok=True, saved=False, doc_no="00045", message="ok", screenshot="")

        moved = watcher.process_one(source, self.settings, runner)
        self.assertEqual(moved.parent, self.settings["review"])
        self.assertFalse(source.exists())
        self.assertEqual(calls[0][0:2], ("BK", False))

    def test_pending_save_blocks_next_file(self):
        self.settings["allow_save"] = True
        result = SimpleNamespace(pending=True, doc_no="123", message="pending", screenshot="")
        moved = watcher.process_one(self.copy_sample(), self.settings, lambda *a: result)
        self.assertEqual(moved.parent, self.settings["review"])
        marker = self.settings["log"] / "save-pending.txt"
        self.assertIn("123", marker.read_text("utf8"))
        other = self.copy_sample()
        self.assertIsNone(watcher.process_one(other, self.settings, self.fail))
        self.assertTrue(other.exists())

    def test_crash_leaves_reservation(self):
        self.settings["allow_save"] = True
        def crash(*args):
            raise TimeoutError()
        with self.assertRaises(TimeoutError):
            watcher.process_one(self.copy_sample(), self.settings, crash)
        self.assertTrue((self.settings["log"] / "save-pending.txt").exists())

    def test_saved_success_moves_to_done(self):
        source = self.copy_sample()
        self.settings["allow_save"] = True
        runner = lambda *args: SimpleNamespace(ok=True, saved=True, doc_no="1", message="ok", screenshot="")
        self.assertEqual(watcher.process_one(source, self.settings, runner).parent, self.settings["done"])

    def test_invalid_file_moves_to_error_without_runner(self):
        source = self.settings["inbox"] / "bad BK.csv"
        source.write_text("bad,data", encoding="utf-8")

        def should_not_run(*args):
            self.fail("runner must not be called for invalid input")

        self.assertEqual(watcher.process_one(source, self.settings, should_not_run).parent,
                         self.settings["error"])

    def test_winspeed_failure_moves_to_error(self):
        source = self.copy_sample()
        runner = lambda *args: SimpleNamespace(ok=False, saved=False, doc_no="", message="failed", screenshot="")
        self.assertEqual(watcher.process_one(source, self.settings, runner).parent,
                         self.settings["error"])

    def test_duplicate_name_is_not_overwritten(self):
        source = self.copy_sample()
        (self.settings["review"] / source.name).write_text("existing", encoding="utf-8")
        runner = lambda *args: SimpleNamespace(ok=True, saved=False, doc_no="", message="ok", screenshot="")
        moved = watcher.process_one(source, self.settings, runner)
        self.assertNotEqual(moved.name, source.name)
        self.assertEqual((self.settings["review"] / source.name).read_text(encoding="utf-8"), "existing")

    def test_ignores_temporary_and_unsupported_files(self):
        for name in ("~$temp.xlsx", "note.txt"):
            path = self.settings["inbox"] / name
            path.write_text("x")
            self.assertFalse(watcher.is_input_file(path))


if __name__ == "__main__":
    unittest.main()
