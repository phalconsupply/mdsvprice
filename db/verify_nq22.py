"""Kiểm tra dữ liệu NQ22 đã nạp.
1) du_lieu_goc khớp từng ô với Excel (giá trị tính sẵn + công thức), đọc lại độc lập.
2) Trường chữ trong nq22_gia: chữ và ký hiệu giống hệt ô Excel tương ứng (chỉ khác khoảng trắng / xuống dòng).
3) Số dịch vụ ghi ở tiêu đề mục "(n dịch vụ)" so với số dịch vụ đã nạp.
4) Ô giá lỗi (#N/A, #REF!...) ở cột giá được dùng.
"""
import collections
import json
import re

import openpyxl
from openpyxl.utils import get_column_letter

from common import connect
from load_nq22 import NQ22_FILE, ERR_VALUES


def nows(s):
    return re.sub(r"\s+", "", s) if s is not None else None


def main():
    conn = connect()
    cur = conn.cursor()
    wb_v = openpyxl.load_workbook(NQ22_FILE, read_only=True, data_only=True)
    wb_f = openpyxl.load_workbook(NQ22_FILE, read_only=True, data_only=False)
    cur.execute("SELECT s.id, s.ten_sheet FROM nguon_sheet s JOIN nguon_file f ON f.id=s.file_id "
                "WHERE f.loai='MAU_NQ22' ORDER BY s.thu_tu")
    err = 0
    n_cells = n_fields = 0
    for sid, name in cur.fetchall():
        excel = {}
        for row in wb_v[name].iter_rows(max_col=60):
            for c in row:
                if getattr(c, "value", None) is not None:
                    excel.setdefault(c.row, {})[get_column_letter(c.column)] = c.value
        forms = {}
        for row in wb_f[name].iter_rows(max_col=60):
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    forms.setdefault(c.row, {})[get_column_letter(c.column)] = c.value
        cur.execute("SELECT dong, o FROM du_lieu_goc WHERE sheet_id=%s", (sid,))
        db = {d: json.loads(o) for d, o in cur.fetchall()}
        for r in set(excel) | set(forms) | set(db):
            ex = excel.get(r, {})
            cells = db.get(r, {})
            for col in set(ex) | set(cells) | set(forms.get(r, {})):
                n_cells += 1
                cv = cells.get(col, {})
                v = ex.get(col)
                if hasattr(v, "isoformat"):
                    v = v.isoformat()
                if cv.get("v") != v or cv.get("f") != forms.get(r, {}).get(col):
                    print(f"  !! {name} {col}{r}: DB={cv} Excel={v!r} f={forms.get(r, {}).get(col)}")
                    err += 1
        # 2) trường chữ phải trùng (bỏ khoảng trắng) với một ô của dòng
        cur.execute("SELECT dong, stt, ma_tuong_duong, ten_dich_vu, ten_tt23, ten_phe_duyet, muc_gia_goc, "
                    "muc_gia2_goc, loai_dong FROM nq22_gia WHERE sheet_id=%s", (sid,))
        for rec in cur.fetchall():
            d, loai = rec[0], rec[-1]
            vals = {nows(f"{x.day}.{x.month}" if hasattr(x, "day") else str(x)) for x in excel.get(d, {}).values()}
            for v in rec[1:-1]:
                if v is None or loai == "GHI_CHU":
                    continue
                n_fields += 1
                if nows(v) not in vals:
                    # ô gộp: giá trị ở ô gốc của vùng gộp (cùng dòng) -> đã có trong vals; ngoại lệ: STT nhóm "A." rút gọn
                    if loai == "NHOM" and any(x.startswith(nows(v)) for x in vals if x):
                        continue
                    print(f"  !! {name} dòng {d}: '{str(v)[:60]}' không trùng ô nào của dòng"); err += 1
    # 3) số dịch vụ khai
    print("\nSố dịch vụ khai ở tiêu đề mục:")
    cur.execute("""SELECT m.phu_luc, m.so_muc, m.so_dv_khai, COUNT(g.id) FROM nq22_muc m
                   LEFT JOIN nq22_gia g ON g.muc_id=m.id AND g.loai_dong='DICH_VU'
                   WHERE m.so_dv_khai IS NOT NULL GROUP BY m.id ORDER BY m.id""")
    lech = 0
    for pl, sm, khai, thuc in cur.fetchall():
        flag = "" if khai == thuc else "  <-- LỆCH"
        lech += bool(flag)
        print(f"  {pl:11s} mục {sm:4s} khai {khai:5d}  thực tế {thuc:5d}{flag}")
    # 4) ô giá lỗi
    cur.execute("SELECT phu_luc, dong, gia_cot, loi_o, ma_tuong_duong, ten_phe_duyet FROM nq22_gia WHERE loi_o IS NOT NULL")
    print("\nÔ giá lỗi ở cột giá được dùng:")
    for r in cur.fetchall():
        print("  ", r)
    print(f"\nÔ đã so: {n_cells}, trường chữ đã so: {n_fields}, lỗi: {err}, mục lệch số khai: {lech}")
    print("KẾT QUẢ:", "KHỚP 100%" if err == 0 else "CÓ LỖI")


if __name__ == "__main__":
    main()
