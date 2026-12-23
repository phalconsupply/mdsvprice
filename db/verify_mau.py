"""Kiểm tra dữ liệu mẫu trong DB khớp TỪNG KÝ TỰ với file Excel gốc.

1) Mọi dòng du_lieu_goc == dòng đọc lại từ Excel (kiểu + giá trị từng ô).
2) Mọi cột text của mau_gia == giá trị ô gốc (so sánh chuỗi Python tuyệt đối);
   riêng file trích PDF (VD, 108, BM): == giá trị ô gốc sau khi bỏ xuống dòng, chữ/ký hiệu
   trùng tuyệt đối, và không còn ký tự xuống dòng nào (BVNDTW: áp dụng cho cột Ghi chú).
3) Không có ô dữ liệu nào nằm ngoài vùng cột đã đọc.
4) (BVNDTW) Ô công thức ở cột đã ánh xạ đều có giá trị đã tính sẵn.
"""
import json
import sys

import openpyxl

import re

from common import (MAX_COL, ROOT, clean_pdf_code, clean_pdf_text, col_index, col_letter, connect,
                    raw_cell, to_text)

PDF_SOURCES = {"VD", "108", "BM"}
nows = lambda s: re.sub(r"\s+", "", s)
from load_mau import NDTW_SPEC, MUC_V_SPEC


def main():
    conn = connect()
    cur = conn.cursor()
    cur.execute("SELECT id, ma_co_so, duong_dan FROM nguon_file WHERE loai IN ('MAU_III_IV','MAU_V') ORDER BY id")
    files = cur.fetchall()
    total_err = 0
    for file_id, ma, rel in files:
        path = ROOT / rel
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        cur.execute("SELECT id, thu_tu, ten_sheet FROM nguon_sheet WHERE file_id=%s ORDER BY thu_tu", (file_id,))
        n_rows = n_cells = n_fields = err = 0
        for sheet_id, thu_tu, ten_sheet in cur.fetchall():
            ws = wb.worksheets[thu_tu - 1]
            assert ws.title == ten_sheet
            excel = {}
            for r_idx, row in enumerate(ws.iter_rows(max_col=MAX_COL, values_only=True), start=1):
                cells = {col_letter(i): raw_cell(c) for i, c in enumerate(row) if c is not None}
                if cells:
                    excel[r_idx] = (cells, row)
            # 3) ngoài vùng cột
            extra = sum(1 for row in ws.iter_rows(min_col=MAX_COL + 1, max_col=MAX_COL + 200, values_only=True)
                        for c in row if c is not None)
            if extra:
                print(f"  !! {ma}/{ten_sheet}: {extra} ô ngoài cột {MAX_COL}"); err += 1
            # 1) bản sao nguyên trạng
            cur.execute("SELECT dong, o FROM du_lieu_goc WHERE sheet_id=%s", (sheet_id,))
            db = {d: json.loads(o) for d, o in cur.fetchall()}
            if set(db) != set(excel):
                print(f"  !! {ma}/{ten_sheet}: tập dòng khác nhau DB={len(db)} Excel={len(excel)}"); err += 1
            for d, cells in db.items():
                n_rows += 1
                n_cells += len(cells)
                if d in excel and cells != excel[d][0]:
                    print(f"  !! {ma}/{ten_sheet} dòng {d}: du_lieu_goc khác Excel"); err += 1
            # 2) cột text của mau_gia
            cur.execute("SELECT dong, stt, ma_dvkt, ma_qd7603, ten_dich_vu, ten_tt23, ten_phe_duyet, "
                        "muc_gia_goc, ghi_chu, chuong FROM mau_gia WHERE sheet_id=%s", (sheet_id,))
            for rec in cur.fetchall():
                d = rec[0]
                row_vals = [c["v"] for c in excel[d][0].values()]
                for v_col, v in zip(("stt", "ma_dvkt", "ma_qd7603", "ten_dich_vu", "ten_tt23",
                                     "ten_phe_duyet", "muc_gia_goc", "ghi_chu", "chuong"), rec[1:]):
                    if v is None:
                        continue
                    n_fields += 1
                    # giá trị DB phải trùng y hệt một ô trong dòng Excel tương ứng
                    # (file PDF: trùng sau khi bỏ xuống dòng; chữ + ký hiệu phải giống hệt)
                    cands = [to_text(x) for x in row_vals]
                    if ma in PDF_SOURCES or (ma == "NDTW" and v_col == "ghi_chu"):
                        if "\n" in v or "\r" in v:
                            print(f"  !! {ma}/{ten_sheet} dòng {d}: còn xuống dòng"); err += 1
                        cands += [clean_pdf_text(c) for c in cands] + [clean_pdf_code(c) for c in cands]
                    hit = [c for c in cands if c == v]
                    if not hit or nows(hit[0]) != nows(v):
                        print(f"  !! {ma}/{ten_sheet} dòng {d}: '{v[:60]}' không trùng ô nào"); err += 1
        wb.close()
        print(f"{ma:8s} dòng gốc={n_rows:6d}  ô={n_cells:7d}  trường mau_gia={n_fields:6d}  lỗi={err}")
        total_err += err

    # 4) BVNDTW / mục V: công thức chưa có giá trị tính sẵn
    for ma, spec in (("NDTW", NDTW_SPEC), ("BM_PACS", MUC_V_SPEC)):
        cur.execute("SELECT duong_dan FROM nguon_file WHERE ma_co_so=%s", (ma,))
        path = ROOT / cur.fetchone()[0]
        wf = openpyxl.load_workbook(path, read_only=True, data_only=False)
        wv = openpyxl.load_workbook(path, read_only=True, data_only=True)
        missing = formulas = 0
        for title, (hdr, _, fields) in spec.items():
            cols = sorted(col_index(c) for c, _ in fields.values())
            mc = max(cols) + 1
            for rf, rv in zip(wf[title].iter_rows(min_row=hdr + 1, max_col=mc, values_only=True),
                              wv[title].iter_rows(min_row=hdr + 1, max_col=mc, values_only=True)):
                for i in cols:
                    if isinstance(rf[i], str) and rf[i].startswith("="):
                        formulas += 1
                        if rv[i] is None:
                            missing += 1
        print(f"{ma}: ô công thức ở cột ánh xạ={formulas}, thiếu giá trị tính sẵn={missing}")
        total_err += missing
    print("\nKẾT QUẢ:", "KHỚP 100%" if total_err == 0 else f"{total_err} LỖI")
    return total_err


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(1 if main() else 0)
