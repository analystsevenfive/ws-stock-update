"""กรอกเอกสาร "ปรับปรุงเพิ่มลดสินค้า" ใน WINSpeed ด้วย UI automation — ขั้นที่ 4-9 ใน plan.md

ใช้งาน:  python winspeed.py <ไฟล์>            → โหมดทดลอง: กรอกครบ ตรวจยอด แล้วปิดแบบ "ไม่บันทึก"
         (ทดลอง Save ผ่าน watcher เท่านั้น ต้องตรวจผลใน WINSpeed)

ข้อสำคัญ (ดูรายละเอียดใน plan.md ข้อ 2b):
- ส่วนหัวและตารางเป็น DataWindow ของ PowerBuilder → คลิกตามพิกัดเทียบกับหน้าต่างฟอร์ม แล้วอ่านค่าจากช่องที่ focus
- ภาษาไทยต้อง paste ผ่าน clipboard แบบ CF_TEXT cp874
- กล่อง "ต้องการบันทึกหรือไม่?" มี Yes เป็นค่าเริ่มต้น → ห้ามกด Enter, กด &No ตรง ๆ
"""
from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from pywinauto import Desktop, mouse
from pywinauto.controls.hwndwrapper import HwndWrapper
from pywinauto.keyboard import send_keys

import reader

PROCESS = "erp.exe"
FORM_TITLE = "ปรับปรุงเพิ่มลดสินค้า"
FORM_SIZE = (979, 569)          # ขนาดหน้าต่างฟอร์มตอนสำรวจ — พิกัดด้านล่างอิงขนาดนี้

# พิกัดเทียบกับมุมซ้ายบนของหน้าต่างฟอร์ม (วัดจากการทดลอง 2026-12-14)
P_DOCNO_BTN = (225, 69)          # ปุ่ม 🏃 รันเลขเอกสาร
P_REMARK = (475, 113)            # หมายเหตุ บรรทัด 1
P_RECORDER = (145, 158)          # รหัสผู้บันทึก
GRID_ROW1_Y, GRID_ROW_H, GRID_VISIBLE_ROWS = 206, 17, 15
X_PRODUCT, X_EFFECT, X_LOCATION, X_LOC_DROP, X_QTY, X_COST = 103, 498, 635, 677, 728, 813
P_CLOSE = (445, 552)             # ปุ่ม Close บน toolbar ของฟอร์ม

# หน้าต่าง Find ที่เก็บ: แถวผลลัพธ์แรก (เทียบกับหน้าต่าง Find)
FIND_ROW1 = (120, 83)
FIND_ROW_H = 18
FIND_MAX_TRIES = 10

# หน้าต่าง Select Branch: แถวแรก (เทียบกับหน้าต่าง)
BRANCH_ROW1 = (60, 37)
BRANCH_ROW_H = 18

EFFECT_DOWNS = {"เพิ่ม": 1, "ลด": 2}   # จาก "ไม่มีผล" กดลูกศรลงกี่ครั้ง


class WinSpeedError(Exception):
    pass


# ---------------------------------------------------------------- low level

class _GUITHREADINFO(ctypes.Structure):
    _fields_ = [("cbSize", wt.DWORD), ("flags", wt.DWORD), ("hwndActive", wt.HWND),
                ("hwndFocus", wt.HWND), ("hwndCapture", wt.HWND), ("hwndMenuOwner", wt.HWND),
                ("hwndMoveSize", wt.HWND), ("hwndCaret", wt.HWND), ("rcCaret", wt.RECT)]


def _esc_keys(text: str) -> str:
    """escape อักขระพิเศษของ send_keys"""
    return "".join("{%s}" % c if c in "+^%~(){}[]" else c for c in text)


def _set_clipboard_thai(text: str):
    import win32clipboard as cb
    cb.OpenClipboard()
    try:
        cb.EmptyClipboard()
        cb.SetClipboardData(cb.CF_TEXT, text.encode("cp874") + b"\0")
        cb.SetClipboardData(cb.CF_LOCALE, (0x041E).to_bytes(4, "little"))
        cb.SetClipboardData(cb.CF_UNICODETEXT, text)
    finally:
        cb.CloseClipboard()


def _wait(cond, timeout=8.0, interval=0.2):
    end = time.time() + timeout
    while time.time() < end:
        v = cond()
        if v:
            return v
        time.sleep(interval)
    return None


def _dec(text: str) -> Decimal | None:
    try:
        return Decimal(text.replace(",", "").strip())
    except Exception:
        return None


# ---------------------------------------------------------------- WinSpeed

@dataclass
class Result:
    ok: bool
    doc_no: str = ""
    message: str = ""
    saved: bool = False
    screenshot: str = ""
    pending: bool = False


def _pids() -> list[int]:
    out = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {PROCESS}", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True).stdout
    return [int(l.split('","')[1]) for l in out.splitlines() if l.startswith('"')]


class WinSpeed:
    def __init__(self, shots_dir: Path | None = None, exe: str | None = None):
        self.w32 = Desktop(backend="win32")
        self.uia = Desktop(backend="uia")
        self.shots_dir = shots_dir
        self.exe = exe
        self.pid = 0
        self._last_grid_row = 0
        self.attach()

    def attach(self) -> bool:
        """จับ process erp.exe ที่เปิดอยู่ — คืน False ถ้าไม่ได้เปิด"""
        pids = _pids()
        if len(pids) > 1:
            raise WinSpeedError(f"เปิด WINSpeed อยู่ {len(pids)} โปรแกรม ให้เหลือโปรแกรมเดียว")
        self.pid = pids[0] if pids else 0
        return bool(self.pid)

    # ---- windows
    def _windows(self):
        if not self.pid:
            return []
        return [w for w in self.w32.windows(process=self.pid, visible_only=True)
                if w.rectangle().width() > 50]

    def main(self):
        w = _wait(lambda: next((w for w in self._windows() if w.class_name() == "FNWND380"
                                and w.window_text().startswith("Prosoft WINSpeed")), None), 5)
        if not w:
            raise WinSpeedError("ไม่พบหน้าต่างหลัก WINSpeed (ยังไม่ได้ login?)")
        return w

    def window(self, title: str, timeout=0.0):
        f = lambda: next((w for w in self._windows() if w.window_text() == title), None)
        return _wait(f, timeout) if timeout else f()

    def form(self):
        w = self.window(FORM_TITLE)
        if not w:
            raise WinSpeedError("หน้าจอปรับปรุงเพิ่มลดสินค้าไม่ได้เปิดอยู่")
        return w

    def front(self):
        m = self.main()
        fg = ctypes.windll.user32.GetForegroundWindow()
        if fg not in [w.handle for w in self.w32.windows(process=self.pid)]:
            m.set_focus()
            time.sleep(0.4)

    def focused(self):
        """(class, text) ของ control ที่ focus อยู่ใน WINSpeed"""
        u = ctypes.windll.user32
        tid = u.GetWindowThreadProcessId(self.main().handle, None)
        gi = _GUITHREADINFO(cbSize=ctypes.sizeof(_GUITHREADINFO))
        u.GetGUIThreadInfo(tid, ctypes.byref(gi))
        if not gi.hwndFocus:
            return "", ""
        c = HwndWrapper(gi.hwndFocus)
        return c.class_name(), c.window_text()

    def focused_hwnd(self) -> int:
        u = ctypes.windll.user32
        tid = u.GetWindowThreadProcessId(self.main().handle, None)
        gi = _GUITHREADINFO(cbSize=ctypes.sizeof(_GUITHREADINFO))
        u.GetGUIThreadInfo(tid, ctypes.byref(gi))
        return gi.hwndFocus or 0

    def screenshot(self, name: str) -> str:
        if not self.shots_dir:
            return ""
        from PIL import ImageGrab
        self.shots_dir.mkdir(parents=True, exist_ok=True)
        r = self.main().rectangle()
        p = self.shots_dir / f"{datetime.now():%Y%m%d_%H%M%S}_{name}.png"
        ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom), all_screens=True).save(p)
        return str(p)

    # ---- input
    def click_in(self, win, xy, double=False, pause=0.5):
        self.front()
        r = win.rectangle()
        (mouse.double_click if double else mouse.click)(coords=(r.left + xy[0], r.top + xy[1]))
        time.sleep(pause)

    def keys(self, k: str, pause=0.4):
        send_keys(k, with_spaces=True, pause=0.03)
        time.sleep(pause)

    def type_text(self, text: str, verify: bool = True):
        """แทนที่ข้อความในช่องที่ focus — ภาษาไทยใช้ clipboard; ลองซ้ำถ้าค่ายังไม่เข้า"""
        for _ in range(3):
            if text.isascii():
                self.keys("{HOME}+{END}" + _esc_keys(text))
            else:
                # Ctrl+V จาก send_keys ไม่ติดในช่อง DataWindow → ส่ง EM_SETSEL + WM_PASTE ไปที่ช่องโดยตรง
                _set_clipboard_thai(text)
                time.sleep(0.2)
                h = self.focused_hwnd()
                if h:
                    u = ctypes.windll.user32
                    u.SendMessageW(h, 0x00B1, 0, -1)   # EM_SETSEL ทั้งหมด
                    u.SendMessageW(h, 0x0302, 0, 0)    # WM_PASTE
                    time.sleep(0.5)
            if not verify or self.focused()[1] == text:
                return
            time.sleep(0.5)

    # ---- branch
    def current_title(self) -> str:
        return self.main().window_text()

    def _branch_dialog(self):
        return next((w for w in self._windows() if w.class_name() == "FNWNS380"
                     and w.window_text() == "" and w.rectangle().width() > 400
                     and any(c.class_name() == "pbdw80" for c in w.children())), None)

    def _login_dialog(self):
        return next((w for w in self._windows() if w.class_name() == "FNWNS380"
                     and w.rectangle().width() > 400
                     and any(c.window_text() == "User Name" for c in w.children())), None)

    def _main_or_none(self):
        return next((w for w in self._windows() if w.class_name() == "FNWND380"
                     and w.window_text().startswith("Prosoft WINSpeed")), None)

    def exit_app(self):
        """ปิด WINSpeed (ปิดฟอร์มแบบไม่บันทึกก่อน) แล้วตอบ Yes ที่ 'ท่านต้องการออกจากระบบ ใช่หรือไม่ ?'"""
        if not self.pid:
            return
        if self.window(FORM_TITLE):
            self.close_form_no_save()
        m = self._main_or_none()
        if m:
            ctypes.windll.user32.PostMessageW(m.handle, 0x0010, 0, 0)  # WM_CLOSE (ไม่รอ)
            box = _wait(lambda: next((w for w in self._windows() if w.class_name() == "#32770"), None), 8)
            if box:
                texts = [c.window_text() for c in box.children()]
                if not any("ออกจากระบบ" in t for t in texts):
                    raise WinSpeedError(f"กล่องข้อความไม่คาดคิดตอนปิดโปรแกรม: {texts}")
                next(c for c in box.children() if c.window_text() == "&Yes").click()
        if not _wait(lambda: not _pids(), 30, 0.5):
            raise WinSpeedError("ปิด WINSpeed ไม่สำเร็จ")
        self.pid = 0

    def launch_and_login(self):
        """เปิด WINSpeed แล้วกด LOGIN (ใช้รหัสผ่านที่ Remember Password จำไว้) จนถึงหน้าต่าง Select Branch"""
        if not self.exe:
            raise WinSpeedError("ไม่ได้ตั้ง path ของ erp.exe ใน config.ini [winspeed] exe")
        exe = Path(self.exe)
        subprocess.Popen([str(exe)], cwd=str(exe.parent))
        if not _wait(self.attach, 30, 0.5):
            raise WinSpeedError("เปิด WINSpeed ไม่ขึ้น")
        dlg = _wait(self._login_dialog, 60, 0.5)
        if not dlg:
            raise WinSpeedError("ไม่พบหน้าต่าง Login ของ WINSpeed")
        time.sleep(1)
        kids = dlg.children()
        pwd_label = next(c for c in kids if c.class_name() == "Button" and c.window_text() == "Password")
        lr = pwd_label.rectangle()
        pwd = min((c for c in kids if c.class_name() == "Edit" and c.rectangle().top >= lr.bottom - 2
                   and abs(c.rectangle().left - lr.left) < 5), key=lambda c: c.rectangle().top)
        if ctypes.windll.user32.SendMessageW(pwd.handle, 0x000E, 0, 0) == 0:  # WM_GETTEXTLENGTH
            raise WinSpeedError("หน้า Login ไม่มีรหัสผ่านที่จำไว้ (ต้องติ๊ก Remember Password และ login เองครั้งหนึ่ง)")
        login = min((c for c in kids if c.class_name() == "Button" and c.window_text() == ""
                     and 20 < c.rectangle().height() < 30 and c.rectangle().width() < 100),
                    key=lambda c: c.rectangle().left)
        login.click_input()
        if not _wait(self._branch_dialog, 90, 1.0):
            raise WinSpeedError("login แล้วไม่พบหน้าต่าง Select Branch")
        time.sleep(1)

    def select_branch(self, code: str, name: str, codes: list[str]):
        """ให้ WINSpeed อยู่ที่สาขา code — ถ้าเป็นสาขาอื่น: ออกจากโปรแกรม เปิดใหม่ แล้วเลือกสาขา"""
        if self.pid and not self._branch_dialog() and not self._login_dialog():
            m = self._main_or_none()
            if m and f"<{name}" in m.window_text():
                return
            self.exit_app()
        if not self.pid:
            self.launch_and_login()
        elif self._login_dialog():
            raise WinSpeedError("WINSpeed ค้างที่หน้า Login (ปิดโปรแกรมแล้วให้ระบบเปิดใหม่ หรือ login เอง)")
        dlg = self._branch_dialog()
        if not dlg:
            raise WinSpeedError(f"ไม่พบหน้าต่าง Select Branch สำหรับสาขา {code}")
        idx = sorted(codes).index(code)
        self.click_in(dlg, (BRANCH_ROW1[0], BRANCH_ROW1[1] + BRANCH_ROW_H * idx))
        btns = sorted([c for c in dlg.children() if c.class_name() == "Button"
                       and c.rectangle().height() < 40], key=lambda c: c.rectangle().left)
        btns[0].click()  # OK
        if not _wait(lambda: f"<{name}" in self.current_title(), 10):
            raise WinSpeedError(f"เลือกสาขา {code} ไม่สำเร็จ (title: {self.current_title()!r})")

    # ---- form
    def open_form(self):
        if self.window(FORM_TITLE):
            self.close_form_no_save()
        self.front()
        main_uia = self.uia.window(handle=self.main().handle)
        main_uia.child_window(title="IC Data Entry", control_type="TreeItem").wrapper_object().click_input()
        time.sleep(1)
        main_uia.child_window(title=FORM_TITLE, control_type="ListItem").wrapper_object().double_click_input()
        f = self.window(FORM_TITLE, timeout=15)
        if not f:
            raise WinSpeedError("เปิดหน้าจอปรับปรุงเพิ่มลดสินค้าไม่ขึ้น")
        r = f.rectangle()
        if (r.width(), r.height()) not in (FORM_SIZE, (975, 567)):
            raise WinSpeedError(f"ขนาดหน้าจอฟอร์ม {r.width()}x{r.height()} ไม่ตรงกับที่วัดไว้ {FORM_SIZE}")
        self._last_grid_row = 0
        time.sleep(1)

    def save_button(self, handle, branch):
        form = self.form()
        if form.handle != handle or f"<{branch}" not in self.current_title():
            raise WinSpeedError("ฟอร์มหรือสาขาเปลี่ยนก่อนบันทึก")
        if not form.is_enabled() or any(w.class_name() == "#32770" for w in self._windows()):
            raise WinSpeedError("ฟอร์มไม่พร้อมหรือมีกล่องข้อความค้าง")
        buttons = [b for b in form.descendants(class_name="Button")
                   if b.window_text() == "Save" and b.control_id() == 1002
                   and b.is_visible()]
        if len(buttons) != 1:
            raise WinSpeedError("ไม่พบปุ่ม Save ที่พร้อมใช้งานเพียงปุ่มเดียว")
        # PowerBuilder renders Save as a disabled caption inside a clickable toolbar item.
        item = buttons[0].parent()
        r, fr = item.rectangle(), form.rectangle()
        if (item.class_name() != "FNUDO380" or not item.is_enabled() or not item.is_visible()
                or not (fr.left <= r.left < r.right <= fr.right and fr.top <= r.top < r.bottom <= fr.bottom)):
            raise WinSpeedError("ปุ่ม Save อยู่นอกฟอร์มหรือไม่พร้อมใช้งาน")
        form.set_focus()
        if ctypes.windll.user32.GetForegroundWindow() != form.handle:
            raise WinSpeedError("ฟอร์มปรับสต็อกไม่ได้อยู่ด้านหน้า")
        return item

    def close_form_no_save(self):
        f = self.window(FORM_TITLE)
        if not f:
            return
        # ปิด popup Find ที่อาจค้างอยู่ก่อน
        for t in ("Find ที่เก็บ", "Find รหัสสินค้า"):
            self._close_find(t)
        self.click_in(f, P_CLOSE, pause=1.0)
        box = _wait(lambda: next((w for w in self._windows() if w.class_name() == "#32770"), None), 4)
        if box:
            texts = [c.window_text() for c in box.children()]
            if "ต้องการบันทึกหรือไม่?" not in texts:
                raise WinSpeedError(f"กล่องข้อความไม่คาดคิดตอนปิดฟอร์ม: {texts}")
            no = next(c for c in box.children() if c.window_text() == "&No")
            no.click()
        if not _wait(lambda: not self.window(FORM_TITLE), 8):
            raise WinSpeedError("ปิดหน้าจอฟอร์มไม่สำเร็จ")

    def _close_find(self, title: str):
        w = self.window(title)
        if not w:
            return
        btn = next((c for c in w.descendants() if c.class_name() == "Button"
                    and c.window_text() == "Close" and c.is_visible()), None)
        if btn:
            btn.click_input()
            _wait(lambda: not self.window(title), 5)

    # ---- header
    def fill_header(self, remark: str, recorder: str) -> str:
        f = self.form()
        self.click_in(f, P_DOCNO_BTN, pause=1.0)
        _, doc_no = self.focused()
        if not doc_no.strip():
            raise WinSpeedError("รันเลขที่เอกสารไม่ได้")

        self.click_in(f, P_REMARK)
        self.type_text(remark)
        _, got = self.focused()
        if got != remark:
            raise WinSpeedError(f"กรอกหมายเหตุไม่ตรง: {got!r}")

        self.click_in(f, P_RECORDER)
        self.type_text(recorder)
        _, got = self.focused()
        if got != recorder:
            raise WinSpeedError(f"กรอกรหัสผู้บันทึกไม่ตรง: {got!r}")
        self.keys("{TAB}", pause=1.0)
        return doc_no.strip()

    # ---- lines
    @staticmethod
    def _visible_row(n: int) -> int:
        if n < 1:
            raise WinSpeedError(f"ลำดับรายการไม่ถูกต้อง: {n}")
        return min(n, GRID_VISIBLE_ROWS)

    def _row_y(self, f, n: int) -> int:
        """เลื่อน DataWindow ทีละแถวเมื่อรายการพ้นขอบล่างของตาราง"""
        if n != self._last_grid_row + 1:
            raise WinSpeedError(
                f"ต้องกรอกรายการตามลำดับ (ล่าสุด {self._last_grid_row}, ได้รับ {n})"
            )
        if n > GRID_VISIBLE_ROWS:
            bottom_y = GRID_ROW1_Y + GRID_ROW_H * (GRID_VISIBLE_ROWS - 1)
            self.click_in(f, (X_PRODUCT, bottom_y))
            # Tab may already have exposed the next blank row.
            if self.focused()[1].strip():
                self.click_in(f, (952, bottom_y + 1))
        return GRID_ROW1_Y + GRID_ROW_H * (self._visible_row(n) - 1)

    def fill_line(self, n: int, line: reader.StockLine):
        f = self.form()
        y = self._row_y(f, n)
        where = f"รายการที่ {n} (แถว {line.row} ในไฟล์)"

        # รหัสสินค้า
        self.click_in(f, (X_PRODUCT, y))
        if n >= GRID_VISIBLE_ROWS and self.focused()[1].strip():
            raise WinSpeedError(f"{where}: ช่องรหัสสินค้าไม่ว่าง หยุดเพื่อป้องกันการกรอกทับ")
        self.type_text(line.product)
        self.keys("{TAB}", pause=1.2)
        if self.window("Find รหัสสินค้า"):
            self._close_find("Find รหัสสินค้า")
            raise WinSpeedError(f"{where}: ไม่พบรหัสสินค้า {line.product} ใน WINSpeed")
        self.click_in(f, (X_PRODUCT, y))
        _, got = self.focused()
        if got.strip() != line.product:
            raise WinSpeedError(f"{where}: รหัสสินค้าในตาราง {got!r} ไม่ตรงกับไฟล์ {line.product!r}")

        # ผลต่อคลัง
        self.click_in(f, (X_EFFECT, y))
        _, got = self.focused()
        if got != "ไม่มีผล":
            self.keys("{UP}{UP}{UP}")
        self.keys("{DOWN}" * EFFECT_DOWNS[line.effect])
        _, got = self.focused()
        if got != line.effect:
            raise WinSpeedError(f"{where}: เลือกผลต่อคลังได้ {got!r} ไม่ใช่ {line.effect!r}")

        # ที่เก็บ
        self._pick_location(f, y, line.location, where)

        # จำนวน → Tab → ต้นทุน
        self.click_in(f, (X_QTY, y))
        self.type_text(str(line.qty), verify=False)
        self.keys("{TAB}")
        self.type_text(str(line.cost), verify=False)
        self.keys("{TAB}", pause=0.8)
        self.click_in(f, (X_QTY, y))
        if _dec(self.focused()[1]) != line.qty:
            raise WinSpeedError(f"{where}: จำนวนในตาราง {self.focused()[1]!r} ไม่ตรงกับไฟล์ {line.qty}")
        self.click_in(f, (X_COST, y))
        if _dec(self.focused()[1]) != line.cost:
            raise WinSpeedError(f"{where}: ต้นทุนในตาราง {self.focused()[1]!r} ไม่ตรงกับไฟล์ {line.cost}")
        self._last_grid_row = n

    def _pick_location(self, f, y: int, code: str, where: str):
        last = None
        for k in range(FIND_MAX_TRIES):
            self.click_in(f, (X_LOCATION, y))
            self.click_in(f, (X_LOC_DROP, y + 1))
            dlg = self.window("Find ที่เก็บ", timeout=8)
            if not dlg:
                raise WinSpeedError(f"{where}: หน้าต่าง Find ที่เก็บไม่ขึ้น")
            # หน้าต่างนี้โหลดที่เก็บทั้งหมดตอนเปิด → รอจนตัวเลือกใน Search by พร้อม
            def ready():
                v = [c for c in dlg.descendants() if c.is_visible()]
                cb = next((c for c in v if c.class_name() == "ComboBox"), None)
                return (v, cb) if cb and "รหัสที่เก็บ" in cb.texts() else None
            got_ready = _wait(ready, 15, 0.3)
            if not got_ready:
                raise WinSpeedError(f"{where}: หน้าต่าง Find ที่เก็บโหลดไม่เสร็จ")
            vis, combo = got_ready
            combo.select("รหัสที่เก็บ")
            time.sleep(0.3)
            if combo.selected_text() != "รหัสที่เก็บ":
                raise WinSpeedError(f"{where}: เลือก Search by = รหัสที่เก็บ ไม่ได้")
            cr = combo.rectangle()
            edit = next(c for c in vis if c.class_name() == "Edit"
                        and abs(c.rectangle().top - cr.top) < 8 and c.rectangle().left > cr.right)
            edit.set_edit_text(code)
            search = next(c for c in vis if c.class_name() == "Button" and c.window_text() == ""
                          and abs(c.rectangle().top - cr.top) < 8)
            search.click_input()
            time.sleep(1.5)
            self.click_in(dlg, (FIND_ROW1[0], FIND_ROW1[1] + FIND_ROW_H * k))
            sel = next(c for c in dlg.descendants() if c.class_name() == "Button"
                       and c.window_text() == "Select" and c.is_visible())
            sel.click_input()
            _wait(lambda: not self.window("Find ที่เก็บ"), 5)
            time.sleep(0.5)
            self.click_in(f, (X_LOCATION, y))
            _, got = self.focused()
            got = got.strip()
            if got.casefold() == code.casefold():
                return
            if got == last:   # เลื่อนลงแล้วค่าไม่เปลี่ยน = หมดแถว
                break
            last = got
        raise WinSpeedError(f"{where}: ไม่พบที่เก็บ {code} ที่ตรงพอดี (ได้ {last!r})")

    # ---- totals
    def totals(self) -> tuple[Decimal | None, Decimal | None]:
        form = self.uia.window(handle=self.main().handle) \
            .child_window(title=FORM_TITLE, control_type="Window")
        q = form.child_window(auto_id="1004", control_type="Edit").wrapper_object().get_value()
        a = form.child_window(auto_id="1003", control_type="Edit").wrapper_object().get_value()
        return _dec(q), _dec(a)


# ---------------------------------------------------------------- runner

def process(doc: reader.StockDocument, allow_save: bool = False,
            shots_dir: Path | None = None) -> Result:
    """กรอกเอกสาร 1 ใบ คืน Result — หลังเริ่ม Save ให้ผู้ใช้ตรวจผลเอง"""
    cfg = reader.load_config()
    branches = dict(cfg["branches"])
    ws = WinSpeed(shots_dir, exe=cfg.get("winspeed", "exe", fallback=None))
    doc_no = ""
    try:
        ws.select_branch(doc.branch, branches[doc.branch], list(branches))
        ws.open_form()
        handle = ws.form().handle
        doc_no = ws.fill_header(doc.remark, doc.recorder)
        for i, line in enumerate(doc.lines, 1):
            ws.fill_line(i, line)
        q, a = ws.totals()
        if q != doc.net_qty or a != doc.net_amount:
            raise WinSpeedError(f"ยอดรวมไม่ตรง: WINSpeed {q} / {a}  ไฟล์ {doc.net_qty} / {doc.net_amount}")
        shot = ws.screenshot("filled")
        if not allow_save:
            ws.close_form_no_save()
            return Result(True, doc_no, "โหมดทดลอง: กรอกและตรวจครบ ปิดแบบไม่บันทึก", False, shot)
        button = ws.save_button(handle, branches[doc.branch])
        # A click can reach WINSpeed even if the automation call times out.
        try:
            button.click_input()
            time.sleep(2)
            box = ws.window("สินค้าติดลบ")
            if box and box.class_name() == "#32770":
                msg = next((c.window_text() for c in box.children()
                            if "ยกเลิกการบันทึก" in c.window_text()), "")
                if msg:
                    shot = ws.screenshot("save_rejected")
                    next(c for c in box.children() if c.window_text() == "OK").click()
                    ws.close_form_no_save()
                    return Result(False, doc_no, msg, False, shot)
            shot = ws.screenshot("save_pending")
            message = "ส่งคำสั่ง Save แล้ว"
        except Exception as exc:
            message = f"ผล Save ไม่แน่นอน ({exc})"
        return Result(False, doc_no, message + " ตรวจเอกสารใน WINSpeed ก่อนทำต่อ", False, shot, True)
    except Exception as e:
        shot = ""
        try:
            shot = ws.screenshot("error")
        except Exception:
            pass
        try:
            ws.close_form_no_save()
        except Exception as e2:
            e = WinSpeedError(f"{e} | ปิดฟอร์มไม่สำเร็จ: {e2}")
        return Result(False, doc_no, str(e), False, shot)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        print("ใช้: python winspeed.py <ไฟล์ .csv/.xlsx>   (โหมดทดลอง ไม่บันทึก)")
        sys.exit(2)
    d = reader.parse(sys.argv[1])
    print(reader.preview(d))
    if not d.ok:
        sys.exit(1)
    res = process(d, allow_save=False, shots_dir=reader.BASE_DIR / "logs" / "shots")
    print(res)
    sys.exit(0 if res.ok else 1)
