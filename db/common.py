"""Hàm dùng chung cho nạp / kiểm tra dữ liệu giá DV y tế."""
import datetime as _dt
import os
import re
from decimal import Decimal
from pathlib import Path

import pymysql

ROOT = Path(__file__).resolve().parent.parent          # thư mục "Giá DV Y tế"
MAU_DIR = ROOT / "2. Giá các BV trực thuộc BYT" / "2. Giá các BV trực thuộc BYT"
MAU_III_IV_DIR = MAU_DIR / "Giá rà soát mục III-IV"
MAU_V_DIR = MAU_DIR / "Giá rà soát mục V"

MAX_COL = 60          # số cột tối đa đọc mỗi sheet (đã kiểm tra: không có dữ liệu ngoài cột 40)


def connect():
    return pymysql.connect(
        host=os.environ.get("GIADVYT_HOST", "127.0.0.1"),
        port=int(os.environ.get("GIADVYT_PORT", "3308")),
        user=os.environ.get("GIADVYT_USER", "giadvyt"),
        password=os.environ.get("GIADVYT_PASSWORD", "giadvyt_2026"),
        database=os.environ.get("GIADVYT_DB", "gia_dvyt"),
        charset="utf8mb4",
        autocommit=False,
    )


def col_letter(idx0: int) -> str:
    s, n = "", idx0 + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(letter: str) -> int:
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def to_text(v):
    """Chuyển giá trị ô thành chuỗi NGUYÊN VĂN để lưu cột text.
    Chuỗi giữ nguyên tuyệt đối; số nguyên dạng float -> '12345'."""
    if v is None:
        return None
    if isinstance(v, str):
        return v
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        return v.isoformat()
    return str(v)


def raw_cell(v):
    if isinstance(v, str):
        return {"t": "s", "v": v}
    if isinstance(v, bool):
        return {"t": "b", "v": v}
    if isinstance(v, (int, float)):
        return {"t": "n", "v": v}
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        return {"t": "d", "v": v.isoformat()}
    return {"t": "s", "v": str(v)}


_VN_INT = re.compile(r"\d{1,3}(?:\.\d{3})+|\d+")
_VN_DEC = re.compile(r"(\d{1,3}(?:\.\d{3})+|\d+),(\d+)")


def parse_price(v):
    """Trả về Decimal hoặc None. Chuỗi kiểu VN: '1.058.000' -> 1058000; '12,5' -> 12.5."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(repr(v)) if isinstance(v, float) else Decimal(v)
    s = v.strip()
    if _VN_INT.fullmatch(s):
        return Decimal(s.replace(".", ""))
    m = _VN_DEC.fullmatch(s)
    if m:
        return Decimal(m.group(1).replace(".", "") + "." + m.group(2))
    return None


def is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


# ---------------------------------------------------------------------------
# Bỏ ký tự xuống dòng do trích xuất PDF (chỉ áp dụng cho file trích từ PDF).
# Chữ và ký hiệu được giữ nguyên tuyệt đối; chỉ khoảng trắng quanh chỗ xuống dòng thay đổi.
# ---------------------------------------------------------------------------
_NL = re.compile(r"[^\S\r\n]*(?:\r\n|\r|\n)(?:[^\S\r\n]*(?:\r\n|\r|\n))*[^\S\r\n]*")


def _no_ws(s: str) -> str:
    return re.sub(r"\s+", "", s)


def clean_pdf_text(s):
    """Tên / ghi chú: xuống dòng -> 1 dấu cách; nối liền nếu dòng trên kết thúc bằng '-' hoặc '/'
    sát chữ (vd 'L5-\\nS1' -> 'L5-S1'). Khoảng trắng sát chỗ xuống dòng bị gộp."""
    if s is None or ("\n" not in s and "\r" not in s):
        return s
    out, pos = [], 0
    for m in _NL.finditer(s):
        out.append(s[pos:m.start()])
        prev = s[m.start() - 1] if m.start() > 0 else ""
        prev2 = s[m.start() - 2] if m.start() > 1 else ""
        joined = prev in "-/" and prev != "" and prev2 != "" and not prev2.isspace()
        at_edge = m.start() == 0 or m.end() == len(s)
        out.append("" if joined or at_edge else " ")
        pos = m.end()
    out.append(s[pos:])
    r = "".join(out)
    assert _no_ws(r) == _no_ws(s)          # bảo đảm không mất / thêm chữ, ký hiệu
    return r


def clean_pdf_code(s):
    """Mã / STT / số trang: bỏ hẳn xuống dòng và khoảng trắng sát nó ('..._\\nBS' -> '..._BS')."""
    if s is None or ("\n" not in s and "\r" not in s):
        return s
    r = _NL.sub("", s)
    assert _no_ws(r) == _no_ws(s)
    return r


def norm_header(v) -> str:
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""
