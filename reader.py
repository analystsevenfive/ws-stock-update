"""อ่านและตรวจสอบไฟล์ปรับปรุงเพิ่มลดสินค้า (.csv / .xlsx) — ขั้นที่ 2-3 ใน plan.md

ใช้งานเดี่ยว:  python reader.py <ไฟล์>   → แสดง preview, exit code 1 ถ้ามี error
"""
from __future__ import annotations

import configparser
import csv
import re
import sys
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

BASE_DIR = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent

EFFECTS = {"เพิ่ม", "ลด"}

# สระบน/ล่าง และวรรณยุกต์ไทย: ตัดทิ้งตอนเทียบชื่อหัวข้อ
# เพื่อให้ "รัหสผุ้บันทึก" (พิมพ์ผิดในไฟล์จริง) ยังตรงกับ "รหัสผู้บันทึก"
_THAI_MARKS = re.compile("[ัิ-ฺ็-๎]")
_SPACES = re.compile(r"\s+")


def norm_label(text: str) -> str:
    return _THAI_MARKS.sub("", _SPACES.sub("", text or ""))


LABEL_REMARK = norm_label("หมายเหตุ")
LABEL_RECORDER = norm_label("รหัสผู้บันทึก")

COLUMNS = {  # key → ชื่อหัวคอลัมน์ในไฟล์
    "product": "รหัสสินค้า",
    "location": "ที่เก็บ",
    "effect": "ผลต่อคลัง",
    "qty": "จำนวน",
    "cost": "ต้นทุน/หน่วย",
}
_COLUMN_KEYS = {norm_label(v): k for k, v in COLUMNS.items()}


@dataclass
class StockLine:
    row: int           # เลขแถวในไฟล์ (นับจาก 1) ไว้แจ้ง error
    product: str
    location: str
    effect: str        # "เพิ่ม" | "ลด"
    qty: Decimal
    cost: Decimal

    @property
    def amount(self) -> Decimal:
        return (self.qty * self.cost).quantize(Decimal("0.01"), ROUND_HALF_UP)


@dataclass
class StockDocument:
    source: Path
    branch: str = ""   # รหัสสาขาจากชื่อไฟล์ เช่น BK
    remark: str = ""
    recorder: str = ""
    lines: list[StockLine] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors

    @property
    def total_qty(self) -> Decimal:
        return sum((l.qty for l in self.lines), Decimal(0))

    @property
    def total_amount(self) -> Decimal:
        return sum((l.amount for l in self.lines), Decimal(0))

    # ยอดสุทธิแบบเดียวกับช่อง "รวม" ของ WINSpeed: รายการ "ลด" เป็นค่าลบ
    @property
    def net_qty(self) -> Decimal:
        return sum((l.qty if l.effect == "เพิ่ม" else -l.qty for l in self.lines), Decimal(0))

    @property
    def net_amount(self) -> Decimal:
        return sum((l.amount if l.effect == "เพิ่ม" else -l.amount for l in self.lines), Decimal(0))


def load_config() -> configparser.ConfigParser:
    cfg = configparser.ConfigParser()
    cfg.optionxform = str  # คงตัวพิมพ์ใหญ่ของรหัสสาขา
    cfg.read(BASE_DIR / "config.ini", encoding="utf-8")
    return cfg


def branch_from_filename(path: Path, codes: list[str]) -> tuple[str, str | None]:
    """หารหัสสาขาจากชื่อไฟล์ → (รหัส, error)  เทียบเป็นคำภาษาอังกฤษทั้งคำ ไม่สนตัวพิมพ์"""
    words = {w.upper() for w in re.findall(r"[A-Za-z]+", path.stem)}
    found = sorted(c for c in codes if c.upper() in words)
    if len(found) == 1:
        return found[0], None
    if not found:
        return "", f'ไม่พบรหัสสาขาในชื่อไฟล์ (ต้องมีหนึ่งใน: {", ".join(codes)})'
    return "", f'ชื่อไฟล์มีรหัสสาขามากกว่า 1 ตัว: {", ".join(found)}'


# ---------- อ่านไฟล์เป็นตาราง string ----------

def _cell_str(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _read_csv(path: Path) -> list[list[str]]:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp874"):  # Excel ไทยอาจ save CSV เป็น cp874
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("อ่าน encoding ของไฟล์ไม่ได้ (ต้องเป็น UTF-8 หรือ TIS-620/cp874)")
    return [[c.strip() for c in row] for row in csv.reader(text.splitlines())]


def _read_xlsx(path: Path) -> list[list[str]]:
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        return [[_cell_str(v) for v in row] for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def read_rows(path: Path) -> list[list[str]]:
    ext = path.suffix.lower()
    if ext == ".csv":
        return _read_csv(path)
    if ext in (".xlsx", ".xlsm"):
        return _read_xlsx(path)
    raise ValueError(f"ไม่รองรับไฟล์ชนิด {ext}")


# ---------- แปลงตัวเลข ----------

def _to_decimal(text: str) -> Decimal | None:
    try:
        return Decimal(text.replace(",", "").strip())
    except (InvalidOperation, AttributeError):
        return None


# ---------- parse + validate ----------

def _value_beside_label(row: list[str], label_idx: int) -> str:
    """ค่าแรกที่ไม่ว่างในแถวเดียวกับชื่อหัวข้อ (ไม่สนว่าอยู่ซ้ายหรือขวา)"""
    for i, cell in enumerate(row):
        if i != label_idx and cell:
            return cell
    return ""


def parse(path: str | Path, recorder_width: int | None = None,
          branch_codes: list[str] | None = None) -> StockDocument:
    path = Path(path)
    doc = StockDocument(source=path)
    if recorder_width is None or branch_codes is None:
        cfg = load_config()
        if recorder_width is None:
            recorder_width = cfg.getint("rules", "recorder_width", fallback=7)
        if branch_codes is None:
            branch_codes = list(cfg["branches"]) if cfg.has_section("branches") else []

    doc.branch, err = branch_from_filename(path, branch_codes)
    if err:
        doc.errors.append(err)

    try:
        rows = read_rows(path)
    except Exception as e:  # ไฟล์เสีย / encoding / ชนิดไฟล์
        doc.errors.append(f"อ่านไฟล์ไม่ได้: {e}")
        return doc

    remark = recorder = None
    header_idx = None
    col_map: dict[str, int] = {}

    for r, row in enumerate(rows):
        for c, cell in enumerate(row):
            key = norm_label(cell)
            if key == LABEL_REMARK and remark is None:
                remark = _value_beside_label(row, c)
            elif key == LABEL_RECORDER and recorder is None:
                recorder = _value_beside_label(row, c)
        if header_idx is None:
            found = {_COLUMN_KEYS[norm_label(c)]: i for i, c in enumerate(row)
                     if norm_label(c) in _COLUMN_KEYS}
            if "product" in found:
                header_idx, col_map = r, found
                break

    # --- ส่วนหัว ---
    if remark is None:
        doc.errors.append('ไม่พบหัวข้อ "หมายเหตุ"')
    else:
        doc.remark = remark
    if not recorder:
        doc.errors.append('ไม่พบค่า "รหัสผู้บันทึก"')
    elif not recorder.isdigit():
        doc.errors.append(f'รหัสผู้บันทึก "{recorder}" ต้องเป็นตัวเลข')
    else:
        doc.recorder = recorder.zfill(recorder_width)

    # --- ตาราง ---
    if header_idx is None:
        doc.errors.append('ไม่พบแถวหัวตาราง (คอลัมน์ "รหัสสินค้า")')
        return doc
    missing = [COLUMNS[k] for k in COLUMNS if k not in col_map]
    if missing:
        doc.errors.append("ไม่พบคอลัมน์: " + ", ".join(missing))
        return doc

    for r in range(header_idx + 1, len(rows)):
        row = rows[r]
        get = lambda k: row[col_map[k]].strip() if col_map[k] < len(row) else ""
        vals = {k: get(k) for k in COLUMNS}
        if not any(vals.values()):
            continue  # แถวว่าง
        n = r + 1
        errs = []
        if not vals["product"]:
            errs.append("รหัสสินค้าว่าง")
        if not vals["location"]:
            errs.append("ที่เก็บว่าง")
        if vals["effect"] not in EFFECTS:
            errs.append(f'ผลต่อคลัง "{vals["effect"]}" ต้องเป็น เพิ่ม หรือ ลด')
        qty = _to_decimal(vals["qty"])
        if qty is None or qty <= 0:
            errs.append(f'จำนวน "{vals["qty"]}" ต้องเป็นตัวเลขมากกว่า 0')
        cost = _to_decimal(vals["cost"])
        if cost is None or cost < 0:
            errs.append(f'ต้นทุน/หน่วย "{vals["cost"]}" ต้องเป็นตัวเลขไม่ติดลบ')
        if errs:
            doc.errors.extend(f"แถว {n}: {e}" for e in errs)
            continue
        doc.lines.append(StockLine(n, vals["product"], vals["location"],
                                   vals["effect"], qty, cost))

    if not doc.lines and not any(e.startswith("แถว") for e in doc.errors):
        doc.errors.append("ไม่มีรายการสินค้า")
    return doc


def preview(doc: StockDocument) -> str:
    out = [f"ไฟล์        : {doc.source.name}",
           f"สาขา        : {doc.branch}",
           f"หมายเหตุ    : {doc.remark}",
           f"ผู้บันทึก    : {doc.recorder}",
           "",
           f"{'แถว':>4}  {'รหัสสินค้า':<16} {'ที่เก็บ':<8} {'ผล':<5} {'จำนวน':>8} {'ต้นทุน/หน่วย':>14} {'จำนวนเงิน':>14}"]
    for l in doc.lines:
        out.append(f"{l.row:>4}  {l.product:<16} {l.location:<8} {l.effect:<5} "
                   f"{l.qty:>8,} {l.cost:>14,.2f} {l.amount:>14,.2f}")
    out.append(f"รวม {len(doc.lines)} รายการ  จำนวน {doc.total_qty:,}  เงิน {doc.total_amount:,.2f}")
    out.append(f"ยอดสุทธิ (ต้องตรงกับช่องรวมใน WINSpeed)  จำนวน {doc.net_qty:,}  เงิน {doc.net_amount:,.2f}")
    if doc.errors:
        out += ["", "ERROR:"] + [f"  - {e}" for e in doc.errors]
    return "\n".join(out)


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        print("ใช้: python reader.py <ไฟล์ .csv/.xlsx>")
        sys.exit(2)
    d = parse(sys.argv[1])
    print(preview(d))
    sys.exit(0 if d.ok else 1)
