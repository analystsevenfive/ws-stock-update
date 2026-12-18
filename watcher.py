"""Watch an inbox and process WINSpeed stock-adjustment files one at a time.

Dry-run successes are moved to ``review``.  Only results explicitly marked as
saved are moved to ``done``; invalid or failed files are moved to ``error``.
"""
from __future__ import annotations

import argparse
import logging
import shutil
import sys
import threading
import time
from pathlib import Path
from typing import Callable, Protocol

import reader

SUPPORTED_SUFFIXES = {".csv", ".xlsx", ".xlsm"}


class ProcessResult(Protocol):
    ok: bool
    saved: bool
    doc_no: str
    message: str
    screenshot: str


Runner = Callable[[reader.StockDocument, bool, Path], ProcessResult]


def _path(cfg, key: str, fallback: str) -> Path:
    value = Path(cfg.get("paths", key, fallback=fallback))
    return value if value.is_absolute() else reader.BASE_DIR / value


def load_settings():
    cfg = reader.load_config()
    return {
        "inbox": _path(cfg, "inbox", "inbox"),
        "done": _path(cfg, "done", "done"),
        "review": _path(cfg, "review", "review"),
        "error": _path(cfg, "error", "error"),
        "log": _path(cfg, "log", "logs"),
        "allow_save": cfg.getboolean("automation", "allow_save", fallback=False),
        "settle_seconds": max(0.1, cfg.getfloat("automation", "settle_seconds", fallback=2.0)),
    }


def configure_logging(log_dir: Path) -> None:
    log_dir.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[
            logging.FileHandler(log_dir / "ws-stock-update.log", encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
        force=True,
    )


def is_input_file(path: Path) -> bool:
    return path.is_file() and not path.name.startswith("~$") and path.suffix.lower() in SUPPORTED_SUFFIXES


def wait_until_stable(path: Path, settle_seconds: float, timeout: float = 120.0) -> bool:
    """Return after size and mtime remain unchanged for ``settle_seconds``."""
    deadline = time.monotonic() + timeout
    previous = None
    stable_since = time.monotonic()
    while time.monotonic() < deadline:
        try:
            current = (path.stat().st_size, path.stat().st_mtime_ns)
            with path.open("rb"):
                pass
        except (FileNotFoundError, PermissionError, OSError):
            current = None
        now = time.monotonic()
        if current is not None and current == previous:
            if now - stable_since >= settle_seconds:
                return True
        else:
            previous = current
            stable_since = now
        time.sleep(min(0.5, settle_seconds))
    return False


def unique_destination(directory: Path, name: str) -> Path:
    target = directory / name
    if not target.exists():
        return target
    stamp = time.strftime("%Y%m%d_%H%M%S")
    source = Path(name)
    candidate = directory / f"{source.stem}_{stamp}{source.suffix}"
    number = 2
    while candidate.exists():
        candidate = directory / f"{source.stem}_{stamp}_{number}{source.suffix}"
        number += 1
    return candidate


def move_file(path: Path, directory: Path) -> Path:
    directory.mkdir(parents=True, exist_ok=True)
    return Path(shutil.move(str(path), str(unique_destination(directory, path.name))))


def default_runner(doc: reader.StockDocument, allow_save: bool, shots_dir: Path):
    import winspeed
    return winspeed.process(doc, allow_save=allow_save, shots_dir=shots_dir)


def process_one(path: Path, settings: dict, runner: Runner = default_runner) -> Path | None:
    if not is_input_file(path):
        return None
    logging.info("เริ่มประมวลผล %s", path.name)
    doc = reader.parse(path)
    if not doc.ok:
        logging.error("ข้อมูลไม่ถูกต้อง %s: %s", path.name, " | ".join(doc.errors))
        return move_file(path, settings["error"])

    marker = settings["log"] / "save-pending.txt"
    live = settings["allow_save"]
    if marker.exists():
        logging.error("มีรายการรอตรวจสอบ ดู %s", marker)
        return None
    if live:
        # Reserve before invoking WINSpeed so a crash cannot trigger an automatic retry.
        try:
            with marker.open("x", encoding="utf-8") as f:
                f.write(f"{path.name}  {doc.branch}  {doc.net_qty}  {doc.net_amount}\n")
        except FileExistsError:
            return None
    result = runner(doc, live, settings["log"] / "shots")
    if getattr(result, "pending", False):
        with marker.open("a", encoding="utf-8") as f:
            f.write(f"{result.doc_no}  {result.message}  {result.screenshot}\n")
        logging.warning("%s %s %s", path.name, result.doc_no, result.message)
        return move_file(path, settings["review"])
    if live and not result.saved:
        marker.unlink()
    if not result.ok:
        logging.error("WINSpeed ล้มเหลว %s: %s", path.name, result.message)
        return move_file(path, settings["error"])

    destination = settings["done"] if result.saved else settings["review"]
    moved = move_file(path, destination)
    if live and result.saved:
        marker.unlink()
    logging.info(
        "%s %s เลขเอกสาร=%s: %s",
        "บันทึกสำเร็จ" if result.saved else "ทดลองผ่าน รอตรวจสอบ",
        moved.name,
        result.doc_no or "-",
        result.message,
    )
    return moved


class InboxWorker:
    def __init__(self, settings: dict, runner: Runner = default_runner):
        self.settings = settings
        self.runner = runner
        self._lock = threading.Lock()

    def scan(self) -> None:
        """Process a snapshot serially; the lock prevents overlapping scans."""
        if not self._lock.acquire(blocking=False):
            return
        try:
            for path in sorted(self.settings["inbox"].iterdir(), key=lambda p: p.name.casefold()):
                if not is_input_file(path):
                    continue
                if not wait_until_stable(path, self.settings["settle_seconds"]):
                    logging.error("ไฟล์ยังเขียนไม่เสร็จหรือเปิดอ่านไม่ได้: %s", path.name)
                    continue
                try:
                    process_one(path, self.settings, self.runner)
                except Exception:
                    logging.exception("เกิดข้อผิดพลาดที่ไม่คาดคิด: %s", path.name)
                    if path.exists():
                        move_file(path, self.settings["error"])
        finally:
            self._lock.release()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="เฝ้าโฟลเดอร์และกรอกเอกสารปรับสต็อกเข้า WINSpeed")
    parser.add_argument("--once", action="store_true", help="ประมวลผลไฟล์ปัจจุบันแล้วจบ")
    args = parser.parse_args(argv)
    settings = load_settings()
    for key in ("inbox", "done", "review", "error", "log"):
        settings[key].mkdir(parents=True, exist_ok=True)
    configure_logging(settings["log"])
    marker = settings["log"] / "save-pending.txt"
    if marker.exists():
        logging.error("ต้องตรวจผลบันทึกก่อน ดู %s", marker)
        return 2
    if settings["allow_save"]:
        files = [p for p in settings["inbox"].iterdir() if is_input_file(p)]
        if not args.once or len(files) != 1:
            parser.error("เมื่อเปิด Save ต้องใช้ --once และมีไฟล์เดียวใน inbox")
        path = files[0]
        if not wait_until_stable(path, settings["settle_seconds"]):
            logging.error("ไฟล์ยังไม่พร้อม %s", path)
            return 1
        moved = process_one(path, settings)
        return 2 if marker.exists() else (0 if moved and moved.parent == settings["done"] else 1)
    worker = InboxWorker(settings)
    if args.once:
        worker.scan()
        return 0

    from watchdog.events import FileSystemEventHandler
    from watchdog.observers import Observer

    class Handler(FileSystemEventHandler):
        def on_created(self, event):
            if not event.is_directory:
                threading.Thread(target=worker.scan, daemon=True).start()

        def on_moved(self, event):
            if not event.is_directory:
                threading.Thread(target=worker.scan, daemon=True).start()

    worker.scan()
    observer = Observer()
    observer.schedule(Handler(), str(settings["inbox"]), recursive=False)
    observer.start()
    logging.info("กำลังเฝ้าโฟลเดอร์ %s (allow_save=%s)", settings["inbox"], settings["allow_save"])
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observer.stop()
    observer.join()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
