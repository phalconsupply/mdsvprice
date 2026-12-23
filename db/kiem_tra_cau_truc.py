"""Kiểm tra toàn vẹn chương / mục / nhóm của dữ liệu đã nạp.

Cấu trúc được kiểm tra
  Mẫu   : Phụ lục (= mục I, II, III, IV, PL05; file PACS = mục V)
          -> nhóm (A/B ở PL01, PL03; 3/4 ở PL02; mục V: "Tên nhóm kĩ thuật")
          -> dịch vụ (STT liên tục); BVNDTW PL3 có thêm "Tên chương theo TT 23/2024".
  Đơn vị: mục I..V (dòng "III. ...") -> nhóm A/B ở mục III ("A. ... (n dịch vụ)") -> dịch vụ.

Chạy:  python kiem_tra_cau_truc.py      (ghi báo cáo Excel vào ..\\Ket_qua_doi_chieu)
"""
import collections
import datetime as dt
import re

from openpyxl import Workbook

from common import ROOT, connect
from doi_chieu import K, write_sheet

OUT_DIR = ROOT / "Ket_qua_doi_chieu"
MUC_ORDER = ["I", "II", "III", "IV", "V"]


def stt_breaks(rows):
    """rows: [(dong, stt)] theo thứ tự dòng; chỉ xét STT cấp 1 dạng số. -> [(dòng, STT mong đợi, STT thực tế)]"""
    out, expect = [], 1
    seen = collections.Counter()
    for dong, stt in rows:
        s = (stt or "").strip()
        if not s.isdigit():
            continue
        n = int(s)
        seen[n] += 1
        if n != expect:
            out.append((dong, expect, s))
        expect = n + 1
    dups = [n for n, c in seen.items() if c > 1]
    return out, dups


def item_key(ma, tt23, pd, ten):
    km = K(ma)
    return ("MA", km) if km else ("TEN", K(tt23 or ten), K(pd))


def main():
    conn = connect()
    cur = conn.cursor()
    loi = []          # (Phạm vi, Nguồn/Đơn vị, Mục, Dòng, Loại lỗi, Chi tiết)
    sheets = {}

    # ================================================================ MẪU
    cur.execute("""SELECT m.ma_co_so, m.muc, m.sheet_id, s.ten_sheet, m.dong, m.loai_dong, m.stt, m.nhom,
                          m.nhom_ma, m.nhom_ma_suy_ra, m.nhom_dong, m.chuong, m.ma_dvkt, m.ten_dich_vu,
                          m.ten_tt23, m.ten_phe_duyet
                   FROM mau_gia m JOIN nguon_sheet s ON s.id=m.sheet_id ORDER BY m.sheet_id, m.dong""")
    M = collections.namedtuple("M", "src muc sid sheet dong loai stt nhom nhom_ma suy_ra nhom_dong chuong "
                                    "ma ten tt23 pd")
    mau = [M(*r) for r in cur.fetchall()]
    by_sheet = collections.defaultdict(list)
    for r in mau:
        by_sheet[(r.src, r.muc, r.sheet)].append(r)

    cau_truc = []     # (Nguồn, Sheet, Mục, Nhóm, Dòng tiêu đề, Tiêu đề nhóm, Số dịch vụ, STT đầu, STT cuối, Ghi chú)
    for (src, muc, sheet), rows in by_sheet.items():
        dv = [r for r in rows if r.loai == "DICH_VU"]
        heads = [r for r in rows if r.loai == "NHOM"]
        # --- các nhóm
        groups = collections.OrderedDict()
        for r in dv:
            groups.setdefault((r.nhom_ma, r.nhom_dong, r.nhom), []).append(r)
        for h in heads:
            if (h.nhom_ma, h.dong, h.nhom) not in groups:
                groups[(h.nhom_ma, h.dong, h.nhom)] = []
        for (ma, d, ten), lst in groups.items():
            note = []
            if muc != "V":
                hd = next((h for h in heads if h.dong == d), None)
                if hd is not None and hd.suy_ra:
                    note.append("File mẫu không ghi ký hiệu nhóm – suy ra theo thứ tự")
            if not lst:
                note.append("Tiêu đề nhóm không có dịch vụ nào")
                loi.append(("Mẫu", src, muc, d, "Nhóm rỗng", ten))
            cau_truc.append((src, sheet, muc, ma or "", d or "", ten or "(không thuộc nhóm)", len(lst),
                             lst[0].stt if lst else "", lst[-1].stt if lst else "", "; ".join(note)))
        # --- STT (tính cả tiêu đề nhóm đánh số 3, 4 ở PL02). BVNDTW PL4/Pl5: cột STT không phải số thứ tự
        # liên tục (nhiều dòng cùng STT) -> chỉ ghi nhận, không tính lỗi.
        if src == "NDTW" and muc in ("IV", "PL05"):
            loi.append(("Mẫu (ghi nhận)", src, muc, "", "Cột STT không đánh số liên tục (đặc thù file)",
                        f"{len(dv)} dịch vụ, {len({r.stt for r in dv})} giá trị STT khác nhau"))
            br, dups = [], []
        else:
            br, dups = stt_breaks([(r.dong, r.stt) for r in rows])
        for dong, exp, got in br:
            loi.append(("Mẫu", src, muc, dong, "STT không liên tục", f"mong đợi {exp}, gặp {got}"))
        for n in dups:
            loi.append(("Mẫu", src, muc, "", "STT trùng", str(n)))
        # STT con (3.1, 3.2...) phải thuộc đúng nhóm số
        for r in dv:
            s = (r.stt or "").strip()
            if "." in s and s.split(".")[0].isdigit() and r.nhom_ma != s.split(".")[0]:
                loi.append(("Mẫu", src, muc, r.dong, "STT con nằm ngoài nhóm cha", f"STT {s}, nhóm {r.nhom_ma}"))
        # --- mục V: nhóm kĩ thuật phải liền khối
        if muc == "V":
            seen_names, prev = {}, None
            for r in dv:
                if r.nhom != prev and r.nhom in seen_names:
                    loi.append(("Mẫu", src, muc, r.dong, "Nhóm kĩ thuật không liền khối",
                                f"'{r.nhom}' đã có ở dòng {seen_names[r.nhom]}; dịch vụ STT {r.stt} "
                                f"'{r.tt23}' nằm tách sau nhóm '{prev}'"))
                seen_names.setdefault(r.nhom, r.nhom_dong)
                prev = r.nhom
        # --- BVNDTW PL3: chương TT23 khớp tiền tố mã
        if src == "NDTW" and muc == "III":
            for r in dv:
                if not r.chuong:
                    loi.append(("Mẫu", src, muc, r.dong, "Thiếu tên chương", r.tt23))
                    continue
                m = re.match(r"\s*(\d+)\.", r.chuong)
                code = re.match(r"\s*(\d+)\.", r.ma or "")
                if m and code and int(m.group(1)) != int(code.group(1)):
                    loi.append(("Mẫu", src, muc, r.dong, "Chương khác tiền tố mã",
                                f"chương '{r.chuong}', mã {r.ma}"))

    # --- so khớp nhóm giữa các nguồn mẫu (cùng mục)
    grp_of = collections.defaultdict(lambda: collections.defaultdict(set))   # (muc,key) -> src -> {nhom_ma}
    srcs_of_muc = collections.defaultdict(set)
    for r in mau:
        if r.loai != "DICH_VU" or r.muc == "V":
            continue
        srcs_of_muc[r.muc].add(r.src)
        grp_of[(r.muc, item_key(r.ma, r.tt23, r.pd, r.ten))][r.src].add(r.nhom_ma or "")
    lech_nhom_mau = []
    for (muc, key), d in grp_of.items():
        allg = set().union(*d.values())
        if len(allg) > 1:
            lech_nhom_mau.append((muc, key[1] if key[0] == "MA" else "", "" if key[0] == "MA" else key[1],
                                  " | ".join(f"{s}: {','.join(sorted(g)) or '-'}" for s, g in sorted(d.items()))))
            loi.append(("Mẫu", ",".join(sorted(d)), muc, "", "Cùng dịch vụ nhưng khác nhóm giữa các nguồn",
                        lech_nhom_mau[-1][3]))

    # Số dịch vụ theo (mục, nhóm) của từng nguồn
    cnt = collections.Counter((r.muc, r.nhom_ma or "", r.src) for r in mau if r.loai == "DICH_VU")
    src_list = ["VD", "108", "BM", "NDTW", "BM_PACS"]
    keys = sorted({(m, g) for m, g, _ in cnt}, key=lambda x: (["I", "II", "III", "IV", "PL05", "V"].index(x[0]), x[1]))
    so_luong = [(m, g, *[cnt.get((m, g, s), "") for s in src_list]) for m, g in keys]

    # ================================================================ ĐƠN VỊ
    cur.execute("SELECT id, so_thu_tu, ten_don_vi FROM don_vi ORDER BY so_thu_tu")
    dvs = cur.fetchall()
    cur.execute("SELECT don_vi_id, dong, muc, tieu_de FROM don_vi_muc ORDER BY don_vi_id, dong")
    muc_rows = collections.defaultdict(list)
    for dv_id, dong, muc, td in cur.fetchall():
        muc_rows[dv_id].append((dong, muc, td))
    cur.execute("""SELECT don_vi_id, muc, dong, loai_dong, stt, nhom, nhom_ma, nhom_dong,
                          ma_tuong_duong, ten_dich_vu, ten_tt23, ten_phe_duyet
                   FROM don_vi_gia ORDER BY don_vi_id, dong""")
    G = collections.namedtuple("G", "dv muc dong loai stt nhom nhom_ma nhom_dong ma ten tt23 pd")
    gia = collections.defaultdict(list)
    for r in cur.fetchall():
        gia[r[0]].append(G(*r))

    # nhóm mẫu theo khoá dịch vụ (mục III)
    mau_grp = collections.defaultdict(set)
    for r in mau:
        if r.loai == "DICH_VU" and r.muc == "III":
            mau_grp[item_key(r.ma, r.tt23, r.pd, r.ten)].add(r.nhom_ma or "")

    tong_dv, nhom_dv, lech_nhom_dv = [], [], []
    tieu_de_muc = collections.Counter()
    for dv_id, so, ten in dvs:
        prefix = ("Đơn vị", f"{so} {ten}")
        mucs = [m for _, m, _ in muc_rows[dv_id]]
        for _, m, td in muc_rows[dv_id]:
            tieu_de_muc[(m, re.sub(r"\s+", " ", td).strip())] += 1
        notes = []
        thieu = [m for m in MUC_ORDER if m not in mucs]
        if thieu:                                   # mục IV, V không bắt buộc (trạm y tế...): chỉ ghi nhận
            notes.append("Không có mục " + ", ".join(thieu))
            bb = [m for m in thieu if m in ("I", "II", "III")]
            if bb:
                loi.append((*prefix, ",".join(bb), "", "Thiếu mục I/II/III", ""))
        trung = [m for m, c in collections.Counter(mucs).items() if c > 1]
        if trung:
            notes.append("Mục lặp " + ", ".join(trung))
            loi.append((*prefix, ",".join(trung), "", "Mục xuất hiện nhiều lần", ""))
        thu_tu = [m for m in mucs if m in MUC_ORDER]
        if thu_tu != sorted(thu_tu, key=MUC_ORDER.index):
            notes.append("Thứ tự mục: " + " → ".join(mucs))
            loi.append((*prefix, "", "", "Thứ tự mục sai", " → ".join(mucs)))
        rows = gia[dv_id]
        counts = {m: sum(1 for r in rows if r.muc == m and r.loai == "DICH_VU") for m in MUC_ORDER}
        # --- nhóm
        heads = [r for r in rows if r.loai == "NHOM" and r.nhom_ma]
        for h in heads:
            if h.muc == "I":                        # mục I: nhóm A/B hợp lệ, không khai số dịch vụ
                continue
            n = sum(1 for r in rows if r.loai == "DICH_VU" and r.nhom_dong == h.dong)
            mt = re.search(r"\(([\d.,]+)\s*dịch vụ\)", h.nhom or "")
            khai = int(re.sub(r"[.,]", "", mt.group(1))) if mt else None
            ok = khai is None or khai == n
            nhom_dv.append((so, ten, h.muc, h.nhom_ma, h.dong, h.nhom, khai if khai is not None else "", n,
                            "" if ok else "Số dịch vụ khai ≠ thực tế"))
            if not ok:
                loi.append((*prefix, h.muc, h.dong, "Số dịch vụ khai ở tiêu đề nhóm ≠ thực tế",
                            f"nhóm {h.nhom_ma}: khai {khai}, thực tế {n}"))
            if h.muc not in ("I", "III"):
                loi.append((*prefix, h.muc, h.dong, "Có tiêu đề nhóm A/B ngoài mục I, III", h.nhom))
            if n == 0:
                loi.append((*prefix, h.muc, h.dong, "Nhóm rỗng", h.nhom))
        ma_nhom = [h.nhom_ma for h in heads if h.muc == "III"]
        if ma_nhom != sorted(ma_nhom) or len(set(ma_nhom)) != len(ma_nhom):
            loi.append((*prefix, "III", "", "Thứ tự / lặp nhóm A, B", " → ".join(ma_nhom)))
        n_ngoai = sum(1 for r in rows if r.muc == "III" and r.loai == "DICH_VU" and not r.nhom_ma)
        if n_ngoai and heads:
            loi.append((*prefix, "III", "", "Dịch vụ mục III nằm ngoài nhóm A/B", f"{n_ngoai} dòng"))
        # --- STT liên tục trong từng mục
        for m in MUC_ORDER:
            br, dups = stt_breaks([(r.dong, r.stt) for r in rows if r.muc == m and r.loai == "DICH_VU"])
            for dong, exp, got in br[:20]:
                loi.append((*prefix, m, dong, "STT không liên tục", f"mong đợi {exp}, gặp {got}"))
            if len(br) > 20:
                loi.append((*prefix, m, "", "STT không liên tục", f"… và {len(br) - 20} chỗ khác"))
            if dups:
                loi.append((*prefix, m, "", "STT trùng", ", ".join(map(str, sorted(dups)[:30]))))
        # --- nhóm A/B của đơn vị so với nhóm của mẫu
        n_lech = 0
        for r in rows:
            if r.muc != "III" or r.loai != "DICH_VU" or not r.nhom_ma:
                continue
            g = mau_grp.get(item_key(r.ma, r.tt23, r.pd, r.ten))
            if g and r.nhom_ma not in g:
                n_lech += 1
                lech_nhom_dv.append((so, ten, r.dong, r.stt, r.ma or "", r.tt23, r.pd, r.nhom_ma,
                                     ",".join(sorted(g))))
        if n_lech:
            loi.append((*prefix, "III", "", "Dịch vụ đặt khác nhóm A/B so với mẫu", f"{n_lech} dòng"))
        tong_dv.append((so, ten, " → ".join(mucs), *[counts[m] for m in MUC_ORDER],
                        " → ".join(ma_nhom), n_lech, "; ".join(notes)))

    # ================================================================ XUẤT
    OUT_DIR.mkdir(exist_ok=True)
    path = OUT_DIR / f"Kiem_tra_cau_truc_{dt.datetime.now():%Y%m%d_%H%M}.xlsx"
    wb = Workbook()
    wb.remove(wb.active)
    loai_cnt = collections.Counter((x[0], x[4]) for x in loi)
    write_sheet(wb, "Tóm tắt", ["Phạm vi", "Loại lỗi", "Số lỗi"],
                [(a, b, c) for (a, b), c in sorted(loai_cnt.items())], [12, 60, 10])
    write_sheet(wb, "Lỗi cấu trúc", ["Phạm vi", "Nguồn / Đơn vị", "Mục", "Dòng", "Loại lỗi", "Chi tiết"], loi,
                [10, 45, 8, 8, 45, 90])
    write_sheet(wb, "Mẫu - nhóm", ["Nguồn", "Sheet", "Mục", "Ký hiệu nhóm", "Dòng tiêu đề", "Tiêu đề nhóm",
                                   "Số dịch vụ", "STT đầu", "STT cuối", "Ghi chú"], cau_truc,
                [10, 14, 7, 10, 10, 70, 10, 9, 9, 50])
    write_sheet(wb, "Mẫu - số DV theo nhóm", ["Mục", "Nhóm", *src_list], so_luong, [8, 8, 10, 10, 10, 10, 10])
    write_sheet(wb, "Mẫu - lệch nhóm", ["Mục", "Mã", "Tên (khoá)", "Nhóm theo nguồn"], lech_nhom_mau,
                [8, 18, 60, 50])
    write_sheet(wb, "Đơn vị - tổng", ["STT ĐV", "Đơn vị", "Thứ tự mục", *[f"Mục {m}" for m in MUC_ORDER],
                                      "Nhóm mục III", "DV lệch nhóm A/B", "Ghi chú"], tong_dv,
                [7, 45, 25, 8, 8, 8, 8, 8, 12, 10, 40])
    write_sheet(wb, "Đơn vị - nhóm", ["STT ĐV", "Đơn vị", "Mục", "Nhóm", "Dòng", "Tiêu đề nhóm",
                                      "Số DV khai", "Số DV thực tế", "Kết quả"], nhom_dv,
                [7, 40, 6, 6, 7, 80, 10, 10, 25])
    write_sheet(wb, "Đơn vị - lệch nhóm", ["STT ĐV", "Đơn vị", "Dòng", "STT", "Mã", "Tên TT23", "Tên phê duyệt",
                                           "Nhóm đơn vị", "Nhóm mẫu"], lech_nhom_dv,
                [7, 40, 7, 7, 16, 50, 50, 8, 8])
    write_sheet(wb, "Đơn vị - tiêu đề mục", ["Mục", "Tiêu đề (gộp khoảng trắng)", "Số đơn vị"],
                [(m, t, c) for (m, t), c in sorted(tieu_de_muc.items(), key=lambda x: (MUC_ORDER.index(x[0][0])
                 if x[0][0] in MUC_ORDER else 9, -x[1]))], [6, 110, 10])
    wb.save(path)

    print("=== Tóm tắt lỗi cấu trúc ===")
    for (a, b), c in sorted(loai_cnt.items()):
        print(f"  [{a}] {b}: {c}")
    print("\n=== Mẫu: số dịch vụ theo mục / nhóm ===")
    print("  Mục  Nhóm " + " ".join(f"{s:>8s}" for s in src_list))
    for row in so_luong:
        print(f"  {row[0]:4s} {row[1]:4s} " + " ".join(f"{str(x):>8s}" for x in row[2:]))
    print("\nBáo cáo:", path)
    return loi


if __name__ == "__main__":
    main()
