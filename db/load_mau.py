"""Nạp DANH MỤC GIÁ MẪU (các BV trực thuộc Bộ Y tế) vào MySQL.

Quy tắc: mọi CHỮ và KÝ HIỆU của mã, tên, mức giá, ghi chú được giữ nguyên văn như trong
file Excel mẫu (không sửa chính tả, không sửa dấu ngoặc...).
Riêng file trích từ PDF (VD, 108, BM): ký tự xuống dòng do ngắt dòng PDF được bỏ
(xem common.clean_pdf_text / clean_pdf_code). File BVNDTW: bỏ xuống dòng trong cột Ghi chú. Bảng du_lieu_goc vẫn giữ bản gốc có xuống dòng.

Chạy:  python load_mau.py          (xoá dữ liệu mẫu cũ rồi nạp lại toàn bộ)
"""
import hashlib
import json
import re
import sys
from pathlib import Path

import openpyxl

from common import (MAU_III_IV_DIR, MAU_V_DIR, MAX_COL, ROOT, clean_pdf_code, clean_pdf_text,
                    col_index, col_letter, connect, is_blank, norm_header, parse_price, raw_cell,
                    to_text)


def text_fn(pdf):
    return (lambda v: clean_pdf_text(to_text(v))) if pdf else to_text


def code_fn(pdf):
    return (lambda v: clean_pdf_code(to_text(v))) if pdf else to_text

# ---------------------------------------------------------------------------
# Khai báo nguồn
# ---------------------------------------------------------------------------
PDF_FILES = [  # file trích xuất từ PDF quyết định: ánh xạ cột theo tiêu đề
    ("VD", "Bệnh viện Hữu Nghị Việt Đức",
     "Giá rà soát mục III-IV_1475_BV_Huu_Nghi_Viet_Duc_Phu_luc_01-05.xlsx"),
    ("108", "Bệnh viện Trung ương Quân đội 108",
     "Giá rà soát mục III-IV_1516_BV_Quan_doi_108_Phu_luc_01-05.xlsx"),
    ("BM", "Bệnh viện Bạch Mai",
     "Giá rà soát mục III-IV_1519_BV_Bach_Mai_Phu_luc_01-04.xlsx"),
]
NDTW_FILE = ("NDTW", "BVNDTW – Phụ lục phê duyệt giá BVNTTW bản in QĐ",
             "Giá rà soát mục III-IV_BVNDTW Phụ lục phê duyệt giá BVNTTW bản in QĐ.xlsx")
MUC_V_FILE = ("BM_PACS", "Bệnh viện Bạch Mai – Giá DVKT CĐHA không in phim (PACS) 2025",
              "Giá rà soát mục V_DVKT không in phim 2025 (313 Bạch Mai)).xlsx")

GROUP_MARK_RE = re.compile(r"^(?:[A-Z]|[IVX]+)\.?$")   # ký hiệu nhóm: A, B, I, II...

PHU_LUC_MUC = {"01": "I", "02": "II", "03": "III", "04": "IV", "05": "PL05"}

# BVNDTW: ánh xạ cột cố định (đã kiểm tra tiêu đề); (header_row, phu_luc, {field: (col, header_expected)})
NDTW_SPEC = {
    "PL1": (8, "01", {"stt": ("A", "STT"), "ten_dich_vu": ("B", "Danh mục dịch vụ"),
                      "gia": ("I", "Mức giá")}),
    "PL2": (7, "02", {"stt": ("A", "Số TT"), "ten_dich_vu": ("B", "Các loại dịch vụ"),
                      "gia": ("J", "Mức giá")}),
    "PL3": (7, "03", {"stt": ("B", "STT 9200"), "ma_qd7603": ("C", "Mã tương đương - QĐ 7603"),
                      "chuong": ("F", "Tên chương theo TT 23/2024"),
                      "ma_dvkt": ("D", "Mã DVKT dùng chung (MA_DICH_VU) - 2010"),
                      "ten_tt23": ("H", "Tên dịch vụ kỹ thuật theo Thông tư 23/2024/TT-BYT"),
                      "ten_phe_duyet": ("I", "Tên dịch vụ phê duyệt giá"),
                      "gia": ("Y", "Mức giá"), "ghi_chu": ("AD", "Ghi chú")}),
    "PL4": (8, "04", {"stt": ("A", "STT"), "ma_qd7603": ("B", "Mã tương đương"),
                      "ma_dvkt": ("C", "Mã DVKT dùng chung (MA_DICH_VU)"),
                      "ten_tt23": ("F", "Tên kỹ thuật theo TT23/2024"),
                      "ten_phe_duyet": ("G", "Tên dịch vụ phê duyệt giá"),
                      "gia": ("W", "Mức giá"), "ghi_chu": ("AB", "Ghi chú")}),
    "Pl5": (8, "05", {"stt": ("A", "STT"), "ma_dvkt": ("B", "Mã DVKT dùng chung (MA_DICH_VU)"),
                      "ten_tt23": ("C", "Tên dịch vụ kỹ thuật theo Thông tư 23/2024/TT-BYT"),
                      "ten_phe_duyet": ("D", "Tên dịch vụ phê duyệt giá"),
                      "gia": ("O", "Mức giá"), "ghi_chu": ("Q", "Ghi chú")}),
}
MUC_V_SPEC = {
    "PL kèm QĐ": (5, "V", {"stt": ("A", "STT"), "nhom_kt": ("B", "Tên nhóm kĩ thuật"),
                           "ten_tt23": ("C", "Tên dịch vụ kỹ thuật theo Thông tư 23/2024/TT-BYT"),
                           "ten_phe_duyet": ("D", "Tên dịch vụ phê duyệt giá"),
                           "ma_dvkt": ("E", "Mã tương đương"),
                           "gia": ("P", "Mức giá"), "ghi_chu": ("Q", "Ghi chú")}),
}

FIELDS = ["stt", "ma_dvkt", "ma_qd7603", "ten_dich_vu", "ten_tt23", "ten_phe_duyet",
          "gia", "ghi_chu", "trang_pdf", "trang_in", "dong_bang"]


def sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def read_rows(ws):
    """Danh sách (số dòng, tuple giá trị) – đọc tối đa MAX_COL cột."""
    out = []
    for r_idx, row in enumerate(ws.iter_rows(max_col=MAX_COL, values_only=True), start=1):
        out.append((r_idx, row))
    return out


def get(row, idx):
    return row[idx] if idx is not None and idx < len(row) else None


class Loader:
    def __init__(self, conn):
        self.conn = conn
        self.cur = conn.cursor()
        self.stats = []

    # ---------------- nguồn ----------------
    def add_file(self, loai, ma, ten, path: Path):
        rel = str(path.relative_to(ROOT)).replace("\\", "/")
        self.cur.execute(
            "INSERT INTO nguon_file(loai,ma_co_so,ten_co_so,ten_file,duong_dan,sha256,kich_thuoc)"
            " VALUES(%s,%s,%s,%s,%s,%s,%s)",
            (loai, ma, ten, path.name, rel, sha256(path), path.stat().st_size))
        return self.cur.lastrowid

    def add_sheet(self, file_id, thu_tu, ws_title, vai_tro, rows, phu_luc=None, muc=None,
                  tieu_de=None, dong_tieu_de=None):
        used = [i for _, r in rows for i, c in enumerate(r) if c is not None]
        self.cur.execute(
            "INSERT INTO nguon_sheet(file_id,thu_tu,ten_sheet,vai_tro,phu_luc,muc,tieu_de,dong_tieu_de,so_cot)"
            " VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s)",
            (file_id, thu_tu, ws_title, vai_tro, phu_luc, muc, tieu_de, dong_tieu_de,
             (max(used) + 1) if used else 0))
        sheet_id = self.cur.lastrowid
        # bản sao nguyên trạng
        batch = []
        for r_idx, row in rows:
            cells = {col_letter(i): raw_cell(c) for i, c in enumerate(row) if c is not None}
            if cells:
                batch.append((sheet_id, r_idx, json.dumps(cells, ensure_ascii=False)))
        for i in range(0, len(batch), 2000):
            self.cur.executemany("INSERT INTO du_lieu_goc(sheet_id,dong,o) VALUES(%s,%s,%s)",
                                 batch[i:i + 2000])
        self.cur.execute("UPDATE nguon_sheet SET so_dong_goc=%s WHERE id=%s", (len(batch), sheet_id))
        return sheet_id

    # ---------------- bảng giá ----------------
    def insert_items(self, file_id, sheet_id, ma_co_so, phu_luc, muc, items, pdf=False, clean_note=False):
        T, C = text_fn(pdf), code_fn(pdf)
        N = text_fn(pdf or clean_note)          # ghi chú: BVNDTW cũng bỏ xuống dòng (người dùng yêu cầu)
        sql = ("INSERT INTO mau_gia(file_id,sheet_id,dong,ma_co_so,phu_luc,muc,loai_dong,stt,nhom,"
               "nhom_ma,nhom_ma_suy_ra,nhom_dong,chuong,"
               "ma_dvkt,ma_qd7603,ten_dich_vu,ten_tt23,ten_phe_duyet,muc_gia_goc,muc_gia,ghi_chu,"
               "trang_pdf,trang_in,dong_bang) VALUES(" + ",".join(["%s"] * 24) + ")")
        data = []
        for it in items:
            data.append((file_id, sheet_id, it["dong"], ma_co_so, phu_luc, muc, it["loai"],
                         C(it.get("stt")), T(it.get("nhom")),
                         it.get("nhom_ma"), int(bool(it.get("nhom_ma_suy_ra"))), it.get("nhom_dong"),
                         T(it.get("chuong")),
                         C(it.get("ma_dvkt")), C(it.get("ma_qd7603")),
                         T(it.get("ten_dich_vu")), T(it.get("ten_tt23")),
                         T(it.get("ten_phe_duyet")),
                         T(it.get("gia")), parse_price(it.get("gia")),
                         N(it.get("ghi_chu")), C(it.get("trang_pdf")),
                         C(it.get("trang_in")), C(it.get("dong_bang"))))
        for i in range(0, len(data), 2000):
            self.cur.executemany(sql, data[i:i + 2000])
        n_dv = sum(1 for it in items if it["loai"] == "DICH_VU")
        n_gia = sum(1 for it in items if it["loai"] == "DICH_VU" and parse_price(it.get("gia")) is not None)
        self.stats.append((ma_co_so, phu_luc, muc, n_dv, n_gia, len(items) - n_dv))

    @staticmethod
    def classify(rows, start, colmap, skip_legend=False, carry_nhom_field=None):
        """Duyệt các dòng dữ liệu -> danh sách item (DICH_VU / NHOM) kèm cấu trúc nhóm.

        Dòng tiêu đề nhóm (NHOM): không có mã DVKT và
          - không có giá, hoặc
          - ô ký hiệu nhóm (STT, hoặc cột "Mã tương đương" ở BVNDTW PL3) là một chữ cái/số La Mã
            và ô giá trống hoặc bằng 0 (BVNDTW PL3 dòng "B": công thức giá ra 0).
        Dòng không giá có STT là số nhưng không có dòng con (vd "5" mà dòng sau không phải "5.x")
        là dịch vụ, không phải nhóm (BVNDTW PL2 "Ngày giường điều trị ban ngày").
        """
        items = []
        content = ["ma_dvkt", "ma_qd7603", "ten_dich_vu", "ten_tt23", "ten_phe_duyet", "gia", "ghi_chu"]
        for r_idx, row in rows:
            if r_idx <= start:
                continue
            it = {f: get(row, idx) for f, idx in colmap.items()}
            if all(is_blank(it.get(f)) for f in content + ([carry_nhom_field] if carry_nhom_field else [])):
                continue                                   # dòng trống / chỉ có số trang / chữ ký
            gia = it.get("gia")
            if isinstance(gia, str) and norm_header(gia) == "Mức giá":
                continue                                   # tiêu đề cột lặp lại ở mỗi trang PDF
            if skip_legend and isinstance(gia, str) and gia.strip().startswith("(") and gia.strip().endswith(")"):
                continue                                   # dòng chú giải công thức (1),(2)...
            co_ma = not is_blank(it.get("ma_dvkt"))
            marker = it.get("stt") if not is_blank(it.get("stt")) else it.get("ma_qd7603")
            la_ky_hieu = isinstance(marker, str) and bool(GROUP_MARK_RE.match(marker.strip()))
            gia0 = is_blank(gia) or parse_price(gia) == 0
            if carry_nhom_field or co_ma or (not is_blank(gia) and not (la_ky_hieu and gia0)):
                it["loai"] = "DICH_VU"
            else:
                it["loai"] = "NHOM"
                if is_blank(it.get("stt")) and not is_blank(it.get("ma_qd7603")):
                    it["stt"] = it["ma_qd7603"]            # BVNDTW PL3: ký hiệu nhóm A/B nằm ở cột C
                    it["ma_qd7603"] = None
            it["dong"] = r_idx
            items.append(it)

        # Dòng "nhóm" có STT số mà không có dòng con -> dịch vụ (chưa có giá dạng số)
        for i, it in enumerate(items):
            if it["loai"] != "NHOM" or carry_nhom_field:
                continue
            stt = to_text(it.get("stt"))
            if stt and stt.strip().isdigit():
                nxt = next((x for x in items[i + 1:]), None)
                nxt_stt = to_text(nxt.get("stt")) if nxt else None
                if not (nxt_stt and nxt_stt.strip().startswith(stt.strip() + ".")):
                    it["loai"] = "DICH_VU"

        # Gán cấu trúc nhóm
        nhom = nhom_ma = nhom_dong = None
        prev_ma = None
        for it in items:
            if carry_nhom_field:                           # mục V: "Tên nhóm kĩ thuật" ghi ở dòng đầu nhóm
                if not is_blank(it.get(carry_nhom_field)):
                    nhom, nhom_dong = to_text(it[carry_nhom_field]), it["dong"]
                it["nhom"], it["nhom_dong"] = nhom, nhom_dong
                continue
            if it["loai"] == "NHOM":
                ma = to_text(it.get("stt"))
                ma = ma.strip().rstrip(".") if ma else None
                suy_ra = False
                if not ma and prev_ma and len(prev_ma) == 1 and prev_ma.isalpha():
                    ma, suy_ra = chr(ord(prev_ma) + 1), True   # BM PL03: tiêu đề nhóm B không ghi "B"
                nhom = to_text(it.get("ten_tt23") or it.get("ten_dich_vu"))
                nhom_ma, nhom_dong, prev_ma = ma, it["dong"], ma
                it["nhom_ma_suy_ra"] = suy_ra
            elif nhom_ma and nhom_ma.isdigit():            # nhóm đánh số (3, 4): chỉ chứa dòng 3.x, 4.x
                stt = to_text(it.get("stt"))
                if not (stt and stt.strip().startswith(nhom_ma + ".")):
                    nhom = nhom_ma = nhom_dong = None      # vd "5": ngang cấp nhóm "4", không thuộc nhóm
            it["nhom"], it["nhom_ma"], it["nhom_dong"] = nhom, nhom_ma, nhom_dong
        return items

    # ---------------- file trích từ PDF ----------------
    def load_pdf_file(self, ma, ten, fname):
        path = MAU_III_IV_DIR / fname
        print(f"-> {fname}")
        file_id = self.add_file("MAU_III_IV", ma, ten, path)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        notes_sheets = []
        for thu_tu, ws in enumerate(wb.worksheets, start=1):
            rows = read_rows(ws)
            title = ws.title
            tieu_de = to_text(get(rows[1][1], 1)) if len(rows) > 1 else None
            hdr = next((r for r, row in rows[:12] if get(row, 1) in ("STT", "Số TT", "Phụ lục")), None)
            if title.startswith("Phụ lục"):
                pl = title.split()[-1]
                muc = PHU_LUC_MUC[pl]
                sid = self.add_sheet(file_id, thu_tu, title, "BANG_GIA", rows, pl, muc, tieu_de, hdr)
                hrow = rows[hdr - 1][1]
                above = rows[hdr - 2][1]
                colmap = {}
                for i, h in enumerate(hrow):
                    h = norm_header(h)
                    if h in ("STT", "Số TT"): colmap["stt"] = i
                    elif h in ("Danh mục dịch vụ", "Các loại dịch vụ"): colmap["ten_dich_vu"] = i
                    elif h.startswith("Mã DVKT"): colmap["ma_dvkt"] = i
                    elif h.startswith(("Tên dịch vụ kỹ thuật theo", "Tên kỹ thuật theo")): colmap["ten_tt23"] = i
                    elif h == "Tên dịch vụ phê duyệt giá": colmap["ten_phe_duyet"] = i
                    elif h == "Mức giá": colmap["gia"] = i
                    elif h == "Ghi chú": colmap["ghi_chu"] = i
                for i, h in enumerate(above):
                    h = norm_header(h)
                    if h == "Trang PDF": colmap["trang_pdf"] = i
                    elif h == "Trang in": colmap["trang_in"] = i
                    elif h == "Dòng bảng": colmap["dong_bang"] = i
                assert "gia" in colmap and "stt" in colmap, (fname, title, colmap)
                items = self.classify(rows, hdr, colmap)
                self.insert_items(file_id, sid, ma, pl, muc, items, pdf=True)
            elif title in ("Cần đối chiếu", "lỗi"):
                sid = self.add_sheet(file_id, thu_tu, title, "GHI_CHU_DOI_CHIEU", rows, tieu_de=tieu_de,
                                     dong_tieu_de=hdr)
                notes_sheets.append((sid, rows, hdr))
            else:
                self.add_sheet(file_id, thu_tu, title, "TRA_CUU", rows, tieu_de=tieu_de, dong_tieu_de=hdr)
        wb.close()
        for sid, rows, hdr in notes_sheets:
            self.load_notes(file_id, sid, rows, hdr)

    def load_notes(self, file_id, sheet_id, rows, hdr):
        hrow = rows[hdr - 1][1]
        cm = {}
        for i, h in enumerate(hrow):
            h = norm_header(h)
            key = {"Phụ lục": "phu_luc", "Trang PDF": "trang_pdf", "Trang in": "trang_in",
                   "Ô Excel": "o_excel", "STT": "stt", "STT gốc": "stt", "Loại ghi chú": "loai_ghi_chu",
                   "Nội dung trong PDF": "noi_dung", "Nội dung giữ nguyên": "noi_dung",
                   "Điểm cần đối chiếu": "diem_can_doi_chieu"}.get(h)
            if key:
                cm[key] = i
        data = []
        for r_idx, row in rows:
            if r_idx <= hdr:
                continue
            # "Nội dung trong PDF" là trích dẫn PDF -> bỏ xuống dòng; cột mã/số -> bỏ xuống dòng;
            # "Điểm cần đối chiếu", "Loại ghi chú", "Phụ lục" là lời người lập file -> giữ nguyên
            v = {k: (clean_pdf_text(to_text(get(row, i))) if k == "noi_dung" else
                     clean_pdf_code(to_text(get(row, i))) if k in ("o_excel", "stt", "trang_pdf", "trang_in") else
                     to_text(get(row, i)))
                 for k, i in cm.items()}
            if all(is_blank(x) for x in v.values()):
                continue
            data.append((file_id, sheet_id, r_idx, v.get("phu_luc"), v.get("trang_pdf"), v.get("trang_in"),
                         v.get("o_excel"), v.get("stt"), v.get("loai_ghi_chu"), v.get("noi_dung"),
                         v.get("diem_can_doi_chieu")))
        self.cur.executemany(
            "INSERT INTO mau_ghi_chu(file_id,sheet_id,dong,phu_luc,trang_pdf,trang_in,o_excel,stt,"
            "loai_ghi_chu,noi_dung,diem_can_doi_chieu) VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)", data)
        # liên kết tới dòng mau_gia: Phụ lục (= tên sheet) + số dòng trong địa chỉ ô
        self.cur.execute("""
            UPDATE mau_ghi_chu g
            JOIN nguon_sheet s ON s.file_id = g.file_id AND s.ten_sheet = g.phu_luc
            JOIN mau_gia m     ON m.sheet_id = s.id
                              AND m.dong = CAST(REGEXP_REPLACE(g.o_excel, '^[A-Z]+', '') AS UNSIGNED)
            SET g.mau_gia_id = m.id
            WHERE g.sheet_id = %s""", (sheet_id,))

    # ---------------- file ánh xạ cột cố định ----------------
    def load_fixed_file(self, loai, ma, ten, path, spec, skip_legend, clean_note=False):
        print(f"-> {path.name}")
        file_id = self.add_file(loai, ma, ten, path)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for thu_tu, ws in enumerate(wb.worksheets, start=1):
            rows = read_rows(ws)
            title = ws.title
            if title not in spec:
                self.add_sheet(file_id, thu_tu, title, "THAM_KHAO", rows)
                continue
            hdr, pl, fields = spec[title]
            muc = PHU_LUC_MUC.get(pl, pl)
            hrow = rows[hdr - 1][1]
            colmap = {}
            for f, (letter, expected) in fields.items():
                idx = col_index(letter)
                actual = norm_header(get(hrow, idx))
                if actual != expected:
                    raise SystemExit(f"Sai tiêu đề cột {path.name}/{title}!{letter}{hdr}: "
                                     f"'{actual}' != '{expected}'")
                colmap[f] = idx
            tieu_de = next((to_text(get(row, 0)) for r, row in rows[:6]
                            if isinstance(get(row, 0), str) and "GIÁ" in get(row, 0)), None)
            sid = self.add_sheet(file_id, thu_tu, title, "BANG_GIA", rows,
                                 pl if pl != "V" else None, muc, tieu_de, hdr)
            carry = "nhom_kt" if "nhom_kt" in colmap else None
            items = self.classify(rows, hdr, colmap, skip_legend=skip_legend, carry_nhom_field=carry)
            self.insert_items(file_id, sid, ma, pl, muc, items, clean_note=clean_note)
        wb.close()


def main():
    conn = connect()
    ld = Loader(conn)
    try:
        ld.cur.execute("DELETE FROM nguon_file WHERE loai IN ('MAU_III_IV','MAU_V')")
        for ma, ten, fname in PDF_FILES:
            ld.load_pdf_file(ma, ten, fname)
        ma, ten, fname = NDTW_FILE
        ld.load_fixed_file("MAU_III_IV", ma, ten, MAU_III_IV_DIR / fname, NDTW_SPEC, skip_legend=True,
                         clean_note=True)
        ma, ten, fname = MUC_V_FILE
        ld.load_fixed_file("MAU_V", ma, ten, MAU_V_DIR / fname, MUC_V_SPEC, skip_legend=False)
        conn.commit()
    except BaseException:
        conn.rollback()
        raise
    print("\nCơ sở | PL | Mục | Dịch vụ | Có giá số | Dòng nhóm")
    for s in ld.stats:
        print(" | ".join(str(x) for x in s))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
