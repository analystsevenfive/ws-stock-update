"""Windows installer and console launcher for the frozen application."""
import os
import shutil
import sys
import traceback
from pathlib import Path

import reader
import watcher

APP = "WSStockUpdate.exe"
TITLE = "WS Stock Update"


def shortcut(folder, name, target):
    import pythoncom
    from win32com.shell import shell
    link = pythoncom.CoCreateInstance(shell.CLSID_ShellLink, None,
                                      pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IShellLink)
    link.SetPath(str(target))
    link.SetWorkingDirectory(str(target.parent))
    link.QueryInterface(pythoncom.IID_IPersistFile).Save(str(folder / (name + ".lnk")), 0)


def install(root, desktop):
    root.mkdir(parents=True, exist_ok=True)
    target = root / APP
    staged = root / "WSStockUpdate.new"
    shutil.copyfile(sys.executable, staged)
    staged.replace(target)
    config = root / "config.ini"
    if not config.exists():
        shutil.copyfile(Path(__file__).with_name("defaults.ini"), config)
    for folder in ("inbox", "review", "done", "logs", "error"):
        (root / folder).mkdir(exist_ok=True)
    shortcut(desktop, TITLE, target)
    shortcut(desktop, TITLE + " - Files", root)
    print("ติดตั้งสำเร็จ เปิด WS Stock Update บน Desktop\n", root)


def check():
    import winspeed
    import win32clipboard
    from PIL import ImageGrab
    from openpyxl import load_workbook
    from watchdog.observers import Observer
    from pywinauto import Desktop
    Desktop(backend="uia")
    Desktop(backend="win32")
    cfg = reader.load_config()
    settings = watcher.load_settings()
    print("โฟลเดอร์รับไฟล์", settings["inbox"])
    print("สาขา", ", ".join(cfg["branches"]))
    print("allow_save =", settings["allow_save"])
    exe = Path(cfg["winspeed"]["exe"])
    print("WINSpeed", exe, "OK" if exe.is_file() else "ไม่พบ กรุณาแก้ config.ini")
    return 0 if exe.is_file() else 2


def menu():
    import msvcrt
    with (reader.BASE_DIR / "desktop.lock").open("a+b") as lock:
        try:
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            print("มีโปรแกรมเปิดอยู่แล้ว")
            return 1
        while True:
            print("\nWS Stock Update")
            settings = watcher.load_settings()
            live = settings["allow_save"]
            print("โหมดบันทึกจริง" if live else "โหมดทดลอง ไม่บันทึก")
            print("1 ตรวจเครื่อง   2 เปิด inbox   3 เปิด config.ini")
            print("4 ทำงานหนึ่งรอบ   5 เฝ้าไฟล์แบบทดลอง   0 ออก")
            choice = input("> ").strip()
            if choice == "0":
                return 0
            if choice == "1":
                check()
            elif choice == "2":
                os.startfile(settings["inbox"])
            elif choice == "3":
                os.startfile(reader.BASE_DIR / "config.ini")
            elif choice in ("4", "5"):
                if live and choice == "5":
                    print("กรุณาตั้ง allow_save = false ก่อนเฝ้าไฟล์")
                    continue
                if check():
                    continue
                print("ตรวจฐานข้อมูลและสาขาใน WINSpeed ก่อนเริ่ม ห้ามใช้เมาส์หรือแป้นพิมพ์ระหว่างกรอก")
                if live and input("บันทึกสต็อกจริง พิมพ์ SAVE เพื่อยืนยัน > ") != "SAVE":
                    continue
                if not live and input("เริ่มทดลอง พิมพ์ Y > ").upper() != "Y":
                    continue
                if watcher.load_settings() != settings:
                    print("การตั้งค่าเปลี่ยน กรุณาเลือกใหม่")
                    continue
                code = watcher.main(["--once"] if choice == "4" else [])
                if code == 2:
                    print("ตรวจผลใน WINSpeed และ logs ก่อนทำต่อ ห้ามส่งซ้ำ")


def main():
    if sys.argv[1:] == ["--check"]:
        return check()
    if not getattr(sys, "frozen", False):
        raise RuntimeError("Build with build_setup.py first")
    if Path(sys.executable).name.lower() == APP.lower():
        return menu()
    if len(sys.argv) == 3 and sys.argv[1] == "--test-install":
        root = Path(sys.argv[2]).resolve()
        install(root, root)
        return 0
    from win32com.shell import shell, shellcon
    desktop = Path(shell.SHGetFolderPath(0, shellcon.CSIDL_DESKTOPDIRECTORY, None, 0))
    root = Path(os.environ["LOCALAPPDATA"]) / "WSStockUpdate"
    print("ติดตั้ง WS Stock Update และสร้างทางลัดบน Desktop", root)
    if input("ปิดโปรแกรมรุ่นเดิมก่อน พิมพ์ Y เพื่อติดตั้ง > ").upper() == "Y":
        install(root, desktop)
        input("กด Enter เพื่อปิด")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc()
        if len(sys.argv) == 1:
            input("กด Enter เพื่อปิด")
        sys.exit(1)
