"""Nạp file giá do các đơn vị xây dựng (Excel/Giá các đơn vị xây dựng/*.xlsx) vào don_vi, don_vi_gia.

Dữ liệu đơn vị được lưu NGUYÊN VĂN (không bỏ xuống dòng / khoảng trắng); việc chuẩn hoá chỉ
thực hiện lúc đối chiếu.

Chạy:  python load_don_vi.py                 (đợt 1: "Excel/Giá các đơn vị xây dựng")
       python load_don_vi.py --dot 2         (đợt 2: "File excel đơn vị đợt 2")
       python load_don_vi.py --dot N --thu-muc "<thư mục>"
Mỗi lần chạy chỉ xoá rồi nạp lại dữ liệu của đúng đợt đó; các đợt khác giữ nguyên.
"""
import re
import sys

import openpyxl

from common import ROOT, connect, is_blank, parse_price, to_text
from load_mau import Loader, read_rows, get

DON_VI_DIR = ROOT / "Excel" / "Giá các đơn vị xây dựng"
THU_MUC_DOT = {1: DON_VI_DIR, 2: ROOT / "File excel đơn vị đợt 2"}
FNAME_RE = re.compile(r"^(\d{3})_Phu_luc_([IVXLC]+) - (.+)\.xlsx$")
SEC_RE = re.compile(r"^(I|II|III|IV|V|VI|VII|VIII|IX|X)\.\s")
GROUP_RE = re.compile(r"^[A-H]\.\s")


def parse_unit_rows(rows):
    """-> danh sách item theo mục. Cột: A STT | B mã (mục I-II: tên) | C tên TT23 | D tên phê duyệt | E giá | F ghi chú"""
    items, muc, nhom, in_table = [], None, None, False
    nhom_ma = nhom_dong = None
    for r_idx, row in rows:
        a = get(row, 0)
        if isinstance(a, str) and SEC_RE.match(a):
            muc, nhom, in_table = a.split(".")[0], None, False
            nhom_ma = nhom_dong = None
            items.append({"dong": r_idx, "muc": muc, "loai": "MUC", "tieu_de": a})
            continue
        if muc is None:
            continue
        if a == "STT":
            in_table = True
            continue
        if not in_table or all(is_blank(get(row, i)) for i in range(6)):
            continue
        if all(is_blank(get(row, i)) for i in range(1, 6)) and isinstance(a, str) and not a.strip().isdigit():
            if GROUP_RE.match(a):                      # "A. Danh mục ...": tiêu đề nhóm
                nhom, nhom_ma, nhom_dong = a, a[:1], r_idx
                items.append({"dong": r_idx, "muc": muc, "loai": "NHOM", "stt": a[:1], "nhom": a,
                              "nhom_ma": nhom_ma, "nhom_dong": nhom_dong})
            else:                                      # "Ghi chú: ..." – dòng chú thích, lưu như NHOM không STT
                items.append({"dong": r_idx, "muc": muc, "loai": "NHOM", "stt": None, "nhom": a})
            continue
        if is_blank(a) and all(is_blank(get(row, i)) for i in range(1, 5)):
            continue                                   # dòng "Đơn vị: Đồng"
        it = {"dong": r_idx, "muc": muc, "loai": "DICH_VU", "stt": a, "nhom": nhom,
              "nhom_ma": nhom_ma, "nhom_dong": nhom_dong,
              "gia": get(row, 4), "ghi_chu": get(row, 5)}
        if muc in ("I", "II"):
            it["ten_dich_vu"] = get(row, 1)
        else:
            it["ma"] = get(row, 1)
            it["ten_tt23"] = get(row, 2)
            it["ten_phe_duyet"] = get(row, 3)
        items.append(it)
    return items


def arg(name, default=None):
    return sys.argv[sys.argv.index(name) + 1] if name in sys.argv else default


def main():
    dot = int(arg("--dot", 1))
    folder = arg("--thu-muc")
    folder = ROOT / folder if folder else THU_MUC_DOT[dot]
    print(f"Đợt {dot}: {folder}")
    conn = connect()
    ld = Loader(conn)
    cur = ld.cur
    files = sorted(p for p in folder.glob("*.xlsx") if not p.name.startswith("~$"))
    try:
        cur.execute("DELETE FROM don_vi WHERE dot=%s", (dot,))
        cur.execute("DELETE FROM nguon_file WHERE loai='DON_VI' AND dot=%s", (dot,))
        summary = []
        for path in files:
            m = FNAME_RE.match(path.name)
            if not m:
                raise SystemExit(f"Tên file không đúng mẫu: {path.name}")
            stt, pl, ten = m.groups()
            file_id = ld.add_file("DON_VI", stt, ten, path)
            cur.execute("UPDATE nguon_file SET dot=%s WHERE id=%s", (dot, file_id))
            cur.execute("INSERT INTO don_vi(dot,so_thu_tu,phu_luc_so,ten_don_vi,file_id) VALUES(%s,%s,%s,%s,%s)",
                        (dot, stt, pl, ten, file_id))
            dv_id = cur.lastrowid
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.worksheets[0]
            rows = read_rows(ws)
            sid = ld.add_sheet(file_id, 1, ws.title, "BANG_GIA", rows, tieu_de=to_text(get(rows[1][1], 0)))
            wb.close()
            items = parse_unit_rows(rows)
            cur.executemany("INSERT INTO don_vi_muc(don_vi_id,sheet_id,dong,muc,tieu_de) VALUES(%s,%s,%s,%s,%s)",
                            [(dv_id, sid, it["dong"], it["muc"], to_text(it["tieu_de"]))
                             for it in items if it["loai"] == "MUC"])
            items = [it for it in items if it["loai"] != "MUC"]
            data = [(dv_id, sid, it["dong"], it["muc"], it["loai"], to_text(it.get("stt")), to_text(it.get("nhom")),
                     it.get("nhom_ma"), it.get("nhom_dong"),
                     to_text(it.get("ma")), to_text(it.get("ten_dich_vu")), to_text(it.get("ten_tt23")),
                     to_text(it.get("ten_phe_duyet")), to_text(it.get("gia")), parse_price(it.get("gia")),
                     to_text(it.get("ghi_chu"))) for it in items]
            for i in range(0, len(data), 2000):
                cur.executemany(
                    "INSERT INTO don_vi_gia(don_vi_id,sheet_id,dong,muc,loai_dong,stt,nhom,nhom_ma,nhom_dong,"
                    "ma_tuong_duong,ten_dich_vu,ten_tt23,ten_phe_duyet,muc_gia_goc,muc_gia,ghi_chu)"
                    " VALUES(" + ",".join(["%s"] * 16) + ")", data[i:i + 2000])
            cnt = {k: sum(1 for it in items if it["muc"] == k and it["loai"] == "DICH_VU")
                   for k in ("I", "II", "III", "IV", "V")}
            summary.append((stt, ten, cnt))
            print(f"{stt} {ten[:55]:55s} " + " ".join(f"{k}={v}" for k, v in cnt.items()), flush=True)
        conn.commit()
    except BaseException:
        conn.rollback()
        raise
    tot = {k: sum(s[2][k] for s in summary) for k in ("I", "II", "III", "IV", "V")}
    print(f"\nĐợt {dot}: đã nạp {len(summary)} đơn vị. Tổng dòng dịch vụ: {tot}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
