"""Đối chiếu giá đơn vị xây dựng theo QUY TẮC DÒ GIÁ MỚI (2026-12-23).

"Nguồn Bộ" = các file giá của bệnh viện thuộc Bộ đã nạp (bảng mau_gia: VD 1475, 108 1516, BM 1519,
BVNDTW, Bạch Mai PACS QĐ 313). File "Danh mục DVKT giá_phê duyệt giá của Bộ.xlsx" KHÔNG dùng.
Nghị quyết 22 (bảng nq22_gia) là nguồn tra tiếp khi nguồn Bộ không có.

1. Ghép
   - Mục III có mã : BVNDTW PL3 cột "Mã tương đương - QĐ 7603" (không dùng "Mã DVKT dùng chung").
   - Mục III không mã (III.B): tên với nhóm B của nguồn Bộ, không có thì Nghị quyết 22.
   - Mục IV          : PL4 của 4 BV, cột mã đuôi _GT.
   - Mục V           : mã theo QĐ 313; tên khớp QĐ 313 hoặc PL05 của QĐ 1475 (VD), 1516 (108).
   - Mục I, II       : tên với PL01, PL02 của 4 BV, không có thì Nghị quyết 22.
   - Một mã nhiều dòng: khớp một dòng bất kỳ cùng mã là đúng.
   - Không có ở nguồn Bộ -> tra Nghị quyết 22 rồi mới kết luận.
2. Phần ghi thêm hợp lệ: chữ trong [ ] có trong tên phê duyệt của nguồn (khớp nguyên văn); mã _GT ở mục IV;
   đuôi [không in phim] ở mục V; tên phòng khám trong ngoặc ở mục I, II.
3. So tên: bỏ qua khoảng trắng / xuống dòng và dạng mã Unicode; chữ và ký hiệu phải giống hệt.
4. Giá: cơ sở (BV, TTYT, PK) <= giá trần các BV thuộc Bộ; trạm y tế <= 70% giá trần đó;
   Bộ không có giá -> <= giá cao nhất NQ22 + 4%. Trạm: vượt dưới 100đ coi là làm tròn.
5. Lỗi: mã/tên không có ở nguồn nào, giá vượt, hoặc ghi trùng trong cùng mục.

Chạy:  python doi_chieu.py [--dot N] [--khong-xuat-excel]
       Mặc định đối chiếu đợt mới nhất đã nạp; chỉ kết quả của đợt đó bị thay. Từ đợt 2, báo cáo có thêm phần
       so với đợt trước (lỗi đã khắc phục / lỗi mới phát sinh / lỗi còn tồn).
"""
import collections
import datetime as dt
import difflib
import re
import sys
import unicodedata as ud
from decimal import Decimal

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from common import ROOT, connect

NHAN = {
    "KHOP": "Khớp nguồn Bộ",
    "KHOP_NQ22": "Khớp Nghị quyết 22",
    "SAI_TEN_TT23": "Sai tên DVKT theo TT 23/2024",
    "SAI_TEN_PHE_DUYET": "Sai tên dịch vụ phê duyệt giá",
    "SAI_CA_HAI_TEN": "Sai cả tên TT23 và tên phê duyệt",
    "SAI_TEN": "Sai tên dịch vụ (mục I, II)",
    "MA_KHONG_CO": "Mã không có ở nguồn nào",
    "THIEU_MA": "Thiếu mã tương đương",
    "KHONG_CO_TRONG_MAU": "Dịch vụ (không mã) không có ở nguồn nào",
    "DONG_NHOM": "Dòng tiêu đề nhóm (không xét)",
}
LOI_DM = {"SAI_TEN_TT23", "SAI_TEN_PHE_DUYET", "SAI_CA_HAI_TEN", "SAI_TEN", "MA_KHONG_CO", "THIEU_MA",
          "KHONG_CO_TRONG_MAU"}
NHAN_GIA = {"KHONG_VUOT": "Không vượt", "LAM_TRON": "Trạm vượt < 100đ (làm tròn)", "VUOT": "Vượt trần",
            "KHONG_XAC_DINH": "Không xác định được trần", "KHONG_CO_GIA": "Đơn vị không ghi giá số"}
NHAN_TRAN = {"BYT": "Trần Bộ", "BYT_70": "70% trần Bộ", "NQ22_4": "Giá cao nhất NQ22 + 4%"}
SRC_NAME = {"VD": "VD (QĐ 1475)", "108": "108 (QĐ 1516)", "BM": "BM (QĐ 1519)", "NDTW": "BVNDTW",
            "BM_PACS": "QĐ 313 (PACS)"}
NQ22_LOAI = {"I": ("KHAM", "DVKT_TRAM"), "II": ("GIUONG",), "III": ("DVKT", "DVKT_TRAM"),
             "IV": ("VO_CAM", "VO_CAM_TRAM"), "V": ("DVKT", "DVKT_TRAM")}
HE_SO_TRAM = Decimal("0.7")
HE_SO_NQ22 = Decimal("1.04")
LAM_TRON = Decimal("100")


# ---------------------------------------------------------------- tiện ích chuỗi (dùng chung)
def K(s):      # khoá so sánh: NFC + bỏ mọi khoảng trắng
    return re.sub(r"\s+", "", ud.normalize("NFC", s)) if s else ""


def show(s):   # để hiển thị: NFC + gộp khoảng trắng
    return re.sub(r"\s+", " ", ud.normalize("NFC", s)).strip() if s else ""


def diff_desc(u, s, maxops=3):
    """Mô tả ngắn chỗ khác nhau: …ngữ cảnh[phần của đơn vị→phần của mẫu]ngữ cảnh…"""
    a, b = show(u), show(s)
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    parts = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal" or (a[i1:i2].strip() == "" and b[j1:j2].strip() == ""):
            continue
        parts.append(f"…{a[max(0, i1 - 12):i1]}[{a[i1:i2]}→{b[j1:j2]}]{a[i2:i2 + 12]}…")
        if len(parts) >= maxops:
            parts.append("…")
            break
    return "; ".join(parts)


KIP = K("[không in phim]")
CLINIC_RE = re.compile(r"\s*\((?:[^()]*(?:phòng khám|PKĐK|trạm y tế)[^()]*)\)\s*$", re.I)


def ten_variants(muc, tt, pd):
    """Các dạng tên được chấp nhận -> [(K_tt23, K_pd, ghi chú phần ghi thêm)]"""
    out = [(K(tt), K(pd), None)]
    if muc == "V" and (KIP in K(tt) or KIP in K(pd)):
        out.append((K(tt).replace(KIP, ""), K(pd).replace(KIP, ""), "đuôi [không in phim]"))
    return out


def ten1_variants(ten):
    """Mục I, II (một cột tên): bỏ tên phòng khám trong ngoặc ở cuối, bỏ dấu ':' ';' cuối."""
    out = [(K(ten), None)]
    s = show(ten)
    t2 = CLINIC_RE.sub("", s)
    if t2 != s:
        out.append((K(t2), "tên phòng khám trong ngoặc"))
    for k, note in list(out):
        k2 = k.rstrip(":;")
        if k2 != k:
            out.append((k2, note))
    return out


# ---------------------------------------------------------------- dữ liệu nguồn
class Mau:
    __slots__ = ("id", "src", "muc", "dong", "nhom", "ma", "qd", "tt", "pd", "ten", "gia")

    def __init__(self, *a):
        for k, v in zip(self.__slots__, a):
            setattr(self, k, v)

    def ref(self):
        return f"{SRC_NAME.get(self.src, self.src)} {('PL' + self.muc) if self.muc in ('I', 'II', 'III', 'IV') else self.muc} dòng {self.dong}"


class NQ:
    __slots__ = ("id", "pl", "dong", "loai", "ma", "ma_suy_ra", "ten", "tt", "pd", "gia", "gia2", "loi")

    def __init__(self, *a):
        for k, v in zip(self.__slots__, a):
            setattr(self, k, v)

    def gia_max(self):
        ps = [p for p in (self.gia, self.gia2) if p is not None]
        return max(ps) if ps else None

    def ref(self):
        return f"NQ22 {self.pl} dòng {self.dong}"


def load_sources(cur):
    cur.execute("""SELECT id, ma_co_so, muc, dong, nhom_ma, REGEXP_REPLACE(ma_dvkt,'[[:space:]]',''),
                          REGEXP_REPLACE(ma_qd7603,'[[:space:]]',''), ten_tt23, ten_phe_duyet, ten_dich_vu, muc_gia
                   FROM mau_gia WHERE loai_dong='DICH_VU'""")
    mau = [Mau(*r) for r in cur.fetchall()]
    S = collections.defaultdict(lambda: collections.defaultdict(list))
    # trần Bộ mục III: cao nhất các BV cùng mã dùng chung + cùng tên phê duyệt
    tran3 = collections.defaultdict(list)
    for m in mau:
        if m.muc == "III" and m.gia is not None:
            tran3[(K(m.ma), K(m.pd))].append(m.gia)
    by_dvkt3 = collections.defaultdict(list)
    for m in mau:
        if m.muc == "III" and m.ma:
            by_dvkt3[K(m.ma)].append(m)
    for m in mau:
        if m.muc == "III" and m.src == "NDTW" and m.qd:
            S["III"][("MA", K(m.qd))].append(m)
            # cùng dịch vụ ở các BV khác thuộc Bộ (ghép qua mã dùng chung) -> tên cũng được chấp nhận
            S["III"][("MA", K(m.qd))].extend(x for x in by_dvkt3[K(m.ma)] if x.src != "NDTW")
        elif m.muc == "III" and not m.ma and m.nhom == "B":
            S["III"][("TEN", K(m.tt), K(m.pd))].append(m)
        elif m.muc == "IV" and m.ma:
            S["IV"][("MA", K(m.ma))].append(m)
        elif m.muc == "V" and m.ma:
            S["V"][("MA", K(m.ma))].append(m)
        elif m.muc == "PL05" and m.src in ("VD", "108") and m.ma:
            S["V_TEN"][("MA", K(m.ma))].append(m)
        elif m.muc in ("I", "II") and m.ten:
            S[m.muc][("TEN1", K(m.ten))].append(m)
    cur.execute("""SELECT id, phu_luc, dong, loai_muc, ma_chuan, ma_suy_ra, ten_dich_vu, ten_tt23, ten_phe_duyet,
                          muc_gia, muc_gia2, loi_o FROM nq22_gia WHERE loai_dong='DICH_VU'""")
    nq = [NQ(*r) for r in cur.fetchall()]
    N_ma = collections.defaultdict(list)
    N_ten = collections.defaultdict(list)
    N_ten1 = collections.defaultdict(list)
    for n in nq:
        code = n.ma_suy_ra or n.ma
        if code:
            N_ma[K(code)].append(n)
        if n.tt or n.pd:
            N_ten[(n.loai, K(n.tt), K(n.pd))].append(n)
        if n.ten:
            N_ten1[(n.loai, K(n.ten))].append(n)
    N_one = collections.defaultdict(list)          # (loai, "TT"/"PD", K(tên)) -> dòng NQ22
    for n in nq:
        if n.tt:
            N_one[(n.loai, "TT", K(n.tt))].append(n)
        if n.pd:
            N_one[(n.loai, "PD", K(n.pd))].append(n)
    for key, lst in S["III"].items():
        if key[0] == "TEN":
            for m in lst:
                N_one[("BO_B", "TT", K(m.tt))].append(m)
                N_one[("BO_B", "PD", K(m.pd))].append(m)
    S["_one"] = N_one
    return S, tran3, N_ma, N_ten, N_ten1


# ---------------------------------------------------------------- so khớp
def match_two(muc, cands, tt, pd):
    """cands: dòng nguồn có tt, pd. -> (khớp: [(dòng, ghi chú)], loại sai, dòng gần nhất)"""
    hits = []
    for kt, kp, note in ten_variants(muc, tt, pd):
        hits = [(c, note) for c in cands if K(c.tt) == kt and K(c.pd) == kp]
        if hits:
            return hits, None, None
    kt, kp = K(tt), K(pd)
    same_pd = [c for c in cands if K(c.pd) == kp or K(c.pd) == kp.replace(KIP, "")]
    same_tt = [c for c in cands if K(c.tt) == kt or K(c.tt) == kt.replace(KIP, "")]
    if same_pd:
        return [], "SAI_TEN_TT23", same_pd[0]
    if same_tt:
        best = max(same_tt, key=lambda c: difflib.SequenceMatcher(None, kp, K(c.pd), autojunk=False).ratio())
        return [], "SAI_TEN_PHE_DUYET", best
    best = max(cands, key=lambda c: difflib.SequenceMatcher(None, kt + kp, K(c.tt) + K(c.pd), autojunk=False).ratio())
    return [], "SAI_CA_HAI_TEN", best


def describe(kind, tt, pd, c):
    if c is None:
        return ""
    if kind == "SAI_TEN_TT23":
        return f"Tên TT23: {diff_desc(tt, c.tt)} | mẫu: {show(c.tt)} ({c.ref()})"
    if kind == "SAI_TEN_PHE_DUYET":
        return f"Tên phê duyệt: {diff_desc(pd, c.pd)} | mẫu: {show(c.pd)} ({c.ref()})"
    return (f"Tên TT23: {diff_desc(tt, c.tt) or 'khớp'}; Tên phê duyệt: {diff_desc(pd, c.pd) or 'khớp'}"
            f" | mẫu gần nhất: {show(c.tt)} / {show(c.pd)} ({c.ref()})")


def nq22_by_code(N_ma, code, muc, tt, pd):
    rows = N_ma.get(K(code), [])
    if not rows:
        return [], None
    ok = [n for n in rows if n.loai in NQ22_LOAI[muc]] or rows
    for kt, kp, note in ten_variants(muc, tt, pd):
        hit = [n for n in ok if K(n.tt) == kt and K(n.pd) == kp]
        if hit:
            return hit, note
    return [], ok


def nq22_by_name(N_ten, muc, tt, pd):
    for kt, kp, note in ten_variants(muc, tt, pd):
        hit = [n for loai in NQ22_LOAI[muc] for n in N_ten.get((loai, kt, kp), [])]
        if hit:
            return hit, note
    return [], None


def nq22_by_name1(N_ten1, muc, ten):
    for k, note in ten1_variants(ten):
        hit = [n for loai in NQ22_LOAI[muc] for n in N_ten1.get((loai, k), [])]
        if hit:
            return hit, note
    return [], None


def nq22_ceiling(rows):
    """-> (giá cao nhất, ghi chú ô lỗi)"""
    ps = [n.gia_max() for n in rows if n.gia_max() is not None]
    loi = [f"{n.ref()} ô giá {n.loi}" for n in rows if n.loi]
    return (max(ps) if ps else None), ("; ".join(loi) if loi else None)


def main():
    conn = connect()
    cur = conn.cursor()
    ddl = (ROOT / "db" / "sql" / "04_doi_chieu.sql").read_text(encoding="utf-8")
    cur.execute(ddl)                                   # CREATE TABLE IF NOT EXISTS
    cur.execute("SELECT MAX(dot) FROM don_vi")
    dot = int(sys.argv[sys.argv.index("--dot") + 1]) if "--dot" in sys.argv else cur.fetchone()[0]
    print(f"Đối chiếu đợt {dot}")
    cur.execute("DELETE d FROM doi_chieu d JOIN don_vi u ON u.id=d.don_vi_id WHERE u.dot=%s", (dot,))
    S, tran3, N_ma, N_ten, N_ten1 = load_sources(cur)

    cur.execute("SELECT id, so_thu_tu, ten_don_vi FROM don_vi WHERE dot=%s", (dot,))
    dv_info = {r[0]: (r[1], r[2]) for r in cur.fetchall()}
    cur.execute("""SELECT g.id, g.don_vi_id, g.muc, g.dong, g.stt, REGEXP_REPLACE(COALESCE(g.ma_tuong_duong,''),'[[:space:]]',''),
                          g.ten_dich_vu, g.ten_tt23, g.ten_phe_duyet, g.muc_gia_goc, g.muc_gia, g.nhom_ma
                   FROM don_vi_gia g JOIN don_vi u ON u.id=g.don_vi_id
                   WHERE g.loai_dong='DICH_VU' AND u.dot=%s ORDER BY g.don_vi_id, g.dong""", (dot,))
    G = collections.namedtuple("G", "id dv muc dong stt ma ten tt pd gia_goc gia nhom")
    rows = [G(*r) for r in cur.fetchall()]

    # dòng tiêu đề nhóm trong mục I, II (vd "2" "Ngày giường bệnh Nội khoa:" rồi "2.1", "2.2")
    nhom_ids = set()
    by_dv_muc = collections.defaultdict(list)
    for g in rows:
        by_dv_muc[(g.dv, g.muc)].append(g)
    for lst in by_dv_muc.values():
        for i, g in enumerate(lst):
            s = (g.stt or "").strip()
            if g.gia is None and s and i + 1 < len(lst) and (lst[i + 1].stt or "").strip().startswith(s + "."):
                nhom_ids.add(g.id)
            elif g.muc in ("I", "II") and g.gia_goc is None and show(g.ten).endswith((":", ";")):
                nhom_ids.add(g.id)
    # trùng lặp trong cùng mục
    dup = collections.defaultdict(list)
    for g in rows:
        if g.id not in nhom_ids:
            dup[(g.dv, g.muc, K(g.ma), K(g.tt or g.ten), K(g.pd))].append(g)
    dup_of = {}
    for lst in dup.values():
        if len(lst) > 1:
            for g in lst:
                dup_of[g.id] = [x.dong for x in lst if x.id != g.id]

    out = []
    for g in rows:
        so, ten_dv = dv_info[g.dv]
        loai_dv = "TRAM" if ten_dv.strip().lower().startswith("trạm") else "CO_SO"
        note, bo_sung, nguon, mau_id, nq_id = [], None, None, None, None
        tran_bo = None          # giá trần Bộ (trước hệ số)
        nq_rows = None          # dòng NQ22 làm trần (+4%)
        bo_khong_gia = False
        if g.id in nhom_ids:
            out.append((g, loai_dv, "DONG_NHOM", None, None, None, None, None, None, None, None, "KHONG_XAC_DINH", 0, ""))
            continue

        if g.muc in ("I", "II"):
            # -------- mục I, II: một cột tên
            hit, nb = [], None
            for k, n_ in ten1_variants(g.ten):
                hit = S[g.muc].get(("TEN1", k), [])
                if hit:
                    nb = n_
                    break
            if hit:
                kq, bo_sung, nguon, mau_id = "KHOP", nb, "; ".join(h.ref() for h in hit[:3]), hit[0].id
                ps = [h.gia for h in hit if h.gia is not None]
                tran_bo = max(ps) if ps else None
                bo_khong_gia = not ps
            else:
                nh, nb = nq22_by_name1(N_ten1, g.muc, g.ten)
                if nh:
                    kq, bo_sung, nguon, nq_id, nq_rows = "KHOP_NQ22", nb, "; ".join(n.ref() for n in nh[:3]), nh[0].id, nh
                else:
                    kq = "SAI_TEN"
                    pool = {show(m.ten): m for lst in S[g.muc].values() for m in lst}
                    near = difflib.get_close_matches(show(g.ten), list(pool), n=1, cutoff=0.5)
                    note.append("Không có trong PL0" + ("1" if g.muc == "I" else "2") + " của các BV thuộc Bộ và NQ22"
                                + (f" | gần nhất: {near[0]} ({pool[near[0]].ref()})" if near else ""))
        elif g.ma:
            # -------- có mã
            cands = S[g.muc].get(("MA", K(g.ma)), [])
            ten_pool = cands + (S["V_TEN"].get(("MA", K(g.ma)), []) if g.muc == "V" else [])
            if cands:
                hits, kind, near = match_two(g.muc, ten_pool, g.tt, g.pd)
                if hits:
                    kq = "KHOP"
                    bo_sung = next((n_ for _, n_ in hits if n_), None)
                    in_bo = [h for h, _ in hits if h in cands and h.gia is not None]
                    if g.muc == "V" and not in_bo:
                        bo_sung = ((bo_sung + "; ") if bo_sung else "") + "tên theo PL05 QĐ 1475/1516"
                        in_bo = [c for c in cands if c.gia is not None]
                    if g.muc == "III":
                        ps = [max([h.gia] + tran3.get((K(h.ma), K(h.pd)), [])) for h in in_bo]
                    else:
                        ps = [h.gia for h in in_bo]
                    tran_bo = max(ps) if ps else None
                    bo_khong_gia = not ps
                    nguon = "; ".join(sorted({h.ref() for h, _ in hits})[:3])
                    mau_id = hits[0][0].id
                else:
                    nh, rest = nq22_by_code(N_ma, g.ma, g.muc, g.tt, g.pd)
                    if nh:
                        kq, bo_sung, nguon, nq_id = "KHOP_NQ22", rest, "; ".join(n.ref() for n in nh[:3]), nh[0].id
                        ps = [c.gia for c in cands if c.gia is not None]
                        tran_bo = max(ps) if ps else None          # mã có ở nguồn Bộ -> trần Bộ của mã
                        bo_khong_gia = not ps
                        note.append("Tên không có ở nguồn Bộ (cùng mã), có trong NQ22")
                    else:
                        kq, mau_id = kind, near.id if near else None
                        note.append(describe(kind, g.tt, g.pd, near))
                        ps = [c.gia for c in cands if c.gia is not None]
                        tran_bo = max(ps) if ps else None
            else:
                nh, rest = nq22_by_code(N_ma, g.ma, g.muc, g.tt, g.pd)
                if nh:
                    kq, bo_sung, nguon, nq_id, nq_rows = "KHOP_NQ22", rest, "; ".join(n.ref() for n in nh[:3]), nh[0].id, nh
                elif rest:
                    _, kind, near = match_two(g.muc, rest, g.tt, g.pd)
                    kq, nq_id = kind, near.id
                    note.append("Mã không có ở nguồn Bộ; " + describe(kind, g.tt, g.pd, near))
                else:
                    kq = "MA_KHONG_CO"
                    other = [m for mm in ("III", "IV", "V") if mm != g.muc for m in S[mm].get(("MA", K(g.ma)), [])]
                    note.append("Mã không có ở nguồn Bộ (mục " + g.muc + ") và NQ22"
                                + (f"; mã có ở mục {other[0].muc} của nguồn Bộ ({other[0].ref()})" if other else ""))
        else:
            # -------- không mã (III.B ...)
            cands = S["III"] if g.muc == "III" else {}
            hit = []
            for kt, kp, n_ in ten_variants(g.muc, g.tt, g.pd):
                hit = cands.get(("TEN", kt, kp), [])
                if hit:
                    bo_sung = n_
                    break
            if hit:
                kq, nguon, mau_id = "KHOP", "; ".join(h.ref() for h in hit[:3]), hit[0].id
                ps = [h.gia for h in hit if h.gia is not None]
                tran_bo = max(ps) if ps else None
                bo_khong_gia = not ps
            else:
                nh, n_ = nq22_by_name(N_ten, g.muc, g.tt, g.pd)
                if nh:
                    kq, bo_sung, nguon, nq_id, nq_rows = "KHOP_NQ22", n_, "; ".join(n.ref() for n in nh[:3]), nh[0].id, nh
                    coded = sorted({n.ma_suy_ra or n.ma for n in nh if (n.ma_suy_ra or n.ma)})
                    if coded:
                        note.append("NQ22 ghi dịch vụ này kèm mã " + ", ".join(coded[:3]))
                else:
                    with_code = [m for lst in S[g.muc].values() for m in lst if K(m.tt) == K(g.tt) and K(m.pd) == K(g.pd)] \
                        if g.muc in ("III", "IV", "V") else []
                    if with_code:
                        kq, mau_id = "THIEU_MA", with_code[0].id
                        note.append(f"Nguồn Bộ có dịch vụ cùng tên kèm mã {with_code[0].qd or with_code[0].ma} ({with_code[0].ref()})")
                    else:
                        N_one = S["_one"]
                        loais = list(NQ22_LOAI[g.muc]) + (["BO_B"] if g.muc == "III" else [])
                        part = {id(x): x for lo in loais for key in (("TT", K(g.tt)), ("PD", K(g.pd)))
                                for x in N_one.get((lo, *key), [])}
                        if part:
                            _, kind, near = match_two(g.muc, list(part.values()), g.tt, g.pd)
                            kq = kind
                            if isinstance(near, NQ):
                                nq_id = near.id
                            else:
                                mau_id = near.id
                            note.append("Không mã; " + describe(kind, g.tt, g.pd, near))
                        else:
                            kq = "KHONG_CO_TRONG_MAU"
                            pool = {show(n.pd): n for lst in N_ten.values() for n in lst if n.loai in NQ22_LOAI[g.muc]}
                            near = difflib.get_close_matches(show(g.pd), list(pool), n=1, cutoff=0.6)
                            note.append("Không có ở nhóm B nguồn Bộ và NQ22"
                                        + (f" | gần nhất NQ22: {near[0]} ({pool[near[0]].ref()})" if near else ""))

        # -------- giá
        if bo_khong_gia and nq_rows is None:
            # Bộ không có giá -> giá cao nhất NQ22 cùng dịch vụ + 4%
            nh = []
            if g.ma:
                nh, _ = nq22_by_code(N_ma, g.ma, g.muc, g.tt, g.pd)
            elif g.muc in ("I", "II"):
                nh, _ = nq22_by_name1(N_ten1, g.muc, g.ten)
            else:
                nh, _ = nq22_by_name(N_ten, g.muc, g.tt, g.pd)
            if nh:
                nq_rows = nh
                note.append("Nguồn Bộ không có giá – dùng NQ22 + 4%")
            else:
                note.append("Nguồn Bộ không có giá, NQ22 không có dịch vụ này")
        gia_tran_goc = co_so = gia_tran = None
        if tran_bo is not None and nq_rows is None:
            gia_tran_goc = tran_bo
            if loai_dv == "TRAM":
                co_so, gia_tran = "BYT_70", (tran_bo * HE_SO_TRAM).quantize(Decimal("0.01"))
            else:
                co_so, gia_tran = "BYT", tran_bo
        elif nq_rows is not None:
            mx, loi = nq22_ceiling(nq_rows)
            if loi:
                note.append("Ô giá lỗi trong NQ22: " + loi)
            if mx is not None:
                gia_tran_goc, co_so, gia_tran = mx, "NQ22_4", (mx * HE_SO_NQ22).quantize(Decimal("0.01"))
        if g.gia is None:
            kq_gia, chenh = "KHONG_CO_GIA", None
        elif gia_tran is None:
            kq_gia, chenh = "KHONG_XAC_DINH", None
        else:
            chenh = g.gia - gia_tran
            if chenh <= 0:
                kq_gia = "KHONG_VUOT"
            elif loai_dv == "TRAM" and chenh < LAM_TRON:
                kq_gia = "LAM_TRON"
            else:
                kq_gia = "VUOT"
        trung = 1 if g.id in dup_of else 0
        if trung:
            note.append("Ghi trùng với dòng " + ", ".join(map(str, dup_of[g.id][:5])))
        co_loi = int(kq in LOI_DM or kq_gia == "VUOT" or trung)
        out.append((g, loai_dv, kq, nguon, bo_sung, mau_id, nq_id, gia_tran_goc, co_so, gia_tran, chenh, kq_gia,
                    co_loi, " || ".join(x for x in note if x)))

    data = [(g.id, g.dv, g.muc, loai_dv, kq, (nguon or "")[:255] or None, (bo_sung or "")[:255] or None, mau_id,
             nq_id, g.gia, gtg, cs, gt, ch, kg, 1 if g.id in dup_of else 0, cl, ct or None)
            for g, loai_dv, kq, nguon, bo_sung, mau_id, nq_id, gtg, cs, gt, ch, kg, cl, ct in out]
    for i in range(0, len(data), 5000):
        cur.executemany(
            "INSERT INTO doi_chieu(don_vi_gia_id,don_vi_id,muc,loai_don_vi,ket_qua,nguon_khop,bo_sung_hop_le,"
            "mau_gia_id,nq22_gia_id,gia_don_vi,gia_tran_goc,co_so_tran,gia_tran,chenh_lech,ket_qua_gia,trung_lap,"
            "co_loi,chi_tiet) VALUES(" + ",".join(["%s"] * 18) + ")", data[i:i + 5000])
    conn.commit()

    print(f"Đã đối chiếu {len(out)} dòng dịch vụ (mục I–V) của {len(dv_info)} đơn vị.")
    c = collections.Counter((r[0].muc, r[2]) for r in out)
    for muc in ("I", "II", "III", "IV", "V"):
        print(f"  Mục {muc}: " + ", ".join(f"{NHAN[k]}={c[(muc, k)]}" for k in NHAN if c[(muc, k)]))
    cg = collections.Counter(r[11] for r in out)
    print("  Giá: " + ", ".join(f"{NHAN_GIA[k]}={cg[k]}" for k in NHAN_GIA if cg[k]))
    print(f"  Dòng ghi trùng: {sum(1 for r in out if r[0].id in dup_of)}")
    print(f"  Tổng dòng có lỗi: {sum(r[12] for r in out)}")
    if "--khong-xuat-excel" in sys.argv:
        return
    print("\nBáo cáo:", export_excel(cur, dot))


# ====================================================================== Excel
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(bold=True, color="FFFFFF")
WRAP = Alignment(wrap_text=True, vertical="top")


def write_sheet(wb, title, headers, rows, widths, money_cols=(), pct_cols=()):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font = HDR_FILL, HDR_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for r in rows:
        ws.append(list(r))
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    n = ws.max_row
    for col in money_cols:
        for r in range(2, n + 1):
            ws.cell(row=r, column=col).number_format = "#,##0"
    for col in pct_cols:
        for r in range(2, n + 1):
            ws.cell(row=r, column=col).number_format = "0.0%"
    for r in range(2, n + 1):
        for c in range(1, len(headers) + 1):
            if widths[c - 1] >= 30:
                ws.cell(row=r, column=c).alignment = WRAP
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(n, 1)}"
    return ws


QUY_TAC = [
    ("Nguồn Bộ", "Các file giá BV thuộc Bộ đã nạp: VD (QĐ 1475), 108 (QĐ 1516), BM (QĐ 1519), BVNDTW, Bạch Mai PACS (QĐ 313). "
                 "Không dùng file 'Danh mục DVKT giá_phê duyệt giá của Bộ'."),
    ("Nguồn tra tiếp", "Nghị quyết 22 (44 phụ lục). Chỉ dùng khi nguồn Bộ không có mã / tên, hoặc Bộ không có giá."),
    ("Mã", "So theo cột 'Mã tương đương'. Một mã nhiều dòng: khớp một dòng bất kỳ là đúng."),
    ("Mục I, II", "Tên so với PL01, PL02 của 4 BV; không có thì NQ22. Tên phòng khám trong ngoặc ở cuối là hợp lệ."),
    ("Mục III có mã", "BVNDTW PL3, cột 'Mã tương đương - QĐ 7603' (C), tên TT23 (H), tên phê duyệt (I), giá (Y). "
                      "Trần = giá cao nhất của các BV thuộc Bộ cho cùng dịch vụ."),
    ("Mục III không mã", "Tên so với nhóm B (không thuộc BHYT) của nguồn Bộ; không có thì NQ22."),
    ("Mục IV", "PL4 của 4 BV, cột mã có đuôi _GT, tên, giá."),
    ("Mục V", "Mã và giá theo QĐ 313; tên khớp QĐ 313 hoặc PL05 của QĐ 1475, 1516 (không lấy giá PL05). "
              "Đuôi [không in phim] hợp lệ."),
    ("Ghi thêm trong [ ]", "Hợp lệ nếu có trong tên phê duyệt giá của nguồn (so khớp nguyên văn cả phần trong ngoặc)."),
    ("So tên", "Bỏ qua khoảng trắng, xuống dòng và dạng mã Unicode của chữ có dấu; chữ và ký hiệu phải giống hệt."),
    ("Giá – cơ sở", "Bệnh viện, TTYT, phòng khám: không vượt giá trần của các BV thuộc Bộ."),
    ("Giá – trạm", "Trạm y tế: không vượt 70% giá trần của các BV thuộc Bộ; vượt dưới 100đ coi là làm tròn."),
    ("Giá – NQ22", "Bộ không có giá (hoặc dịch vụ chỉ có ở NQ22): không vượt giá cao nhất NQ22 + 4%."),
    ("Ô lỗi NQ22", "Ô giá lỗi (#N/A, #REF!) giữ nguyên, không dùng làm trần; dòng đơn vị dẫn chiếu tới ô đó được ghi chú."),
    ("Kết luận lỗi", "Chỉ khi: mã/tên không có ở nguồn nào; giá vượt mức; hoặc dịch vụ ghi trùng trong cùng mục."),
]


LOI_SQL = "('SAI_TEN_TT23','SAI_TEN_PHE_DUYET','SAI_CA_HAI_TEN','SAI_TEN','MA_KHONG_CO','THIEU_MA','KHONG_CO_TRONG_MAU')"


def loi_cua_dot(cur, dot):
    """-> {(so_thu_tu, khoá dịch vụ, loại lỗi): [dòng chi tiết...]} của một đợt."""
    cur.execute(f"""SELECT u.so_thu_tu, u.ten_don_vi, g.muc, g.dong, g.ma_tuong_duong, COALESCE(g.ten_tt23, g.ten_dich_vu),
                           g.ten_phe_duyet, g.muc_gia, d.ket_qua, d.ket_qua_gia, d.trung_lap, d.gia_tran, d.chi_tiet
                    FROM doi_chieu d JOIN don_vi_gia g ON g.id=d.don_vi_gia_id JOIN don_vi u ON u.id=d.don_vi_id
                    WHERE u.dot=%s AND d.co_loi=1""", (dot,))
    out = collections.defaultdict(list)
    for r in cur.fetchall():
        key = (r[2], K(r[4]), K(r[5]), K(r[6]))
        labels = ([r[8]] if r[8] in LOI_DM else []) + (["VUOT"] if r[9] == "VUOT" else []) + (["TRUNG"] if r[10] else [])
        for lb in labels:
            out[(r[0], key, lb)].append(r)
    return out


NHAN_LOI = dict(NHAN, VUOT="Giá vượt trần", TRUNG="Ghi trùng")


def so_sanh_dot(cur, dot):
    """So lỗi đợt `dot` với đợt trước: theo từng đơn vị, dịch vụ (mục + mã + 2 tên) và loại lỗi."""
    prev, cur_ = loi_cua_dot(cur, dot - 1), loi_cua_dot(cur, dot)
    tong = collections.defaultdict(lambda: [0, 0, 0, 0, None])     # cũ, mới, đã sửa, phát sinh
    sua, moi = [], []
    for k in set(prev) | set(cur_):
        a, b = prev.get(k, []), cur_.get(k, [])
        t = tong[k[0]]
        t[0] += len(a)
        t[1] += len(b)
        t[4] = (b or a)[0][1]
        if len(a) > len(b):
            t[2] += len(a) - len(b)
            for r in a[len(b):]:
                sua.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], NHAN_LOI[k[2]], r[12]))
        elif len(b) > len(a):
            t[3] += len(b) - len(a)
            for r in b[len(a):]:
                moi.append((r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], NHAN_LOI[k[2]], r[12]))
    cur.execute("SELECT u2.so_thu_tu, u2.ten_don_vi, f1.sha256 = f2.sha256 FROM don_vi u2 "
                "JOIN nguon_file f2 ON f2.id=u2.file_id LEFT JOIN don_vi u1 ON u1.so_thu_tu=u2.so_thu_tu AND u1.dot=%s "
                "LEFT JOIN nguon_file f1 ON f1.id=u1.file_id WHERE u2.dot=%s ORDER BY u2.so_thu_tu", (dot - 1, dot))
    bang = []
    for so, ten, giong in cur.fetchall():
        t = tong.get(so, [0, 0, 0, 0, None])
        bang.append((so, ten, "Không đổi" if giong else "Có điều chỉnh", t[0], t[1], t[2], t[3], t[1] - t[3]))
    key = lambda r: (r[0], r[3])
    return bang, sorted(sua, key=key), sorted(moi, key=key)


def export_excel(cur, dot):
    out_dir = ROOT / "Ket_qua_doi_chieu"
    out_dir.mkdir(exist_ok=True)
    path = out_dir / f"Doi_chieu_gia_don_vi_dot{dot}_{dt.datetime.now():%Y%m%d_%H%M}.xlsx"
    wb = Workbook()
    wb.remove(wb.active)
    write_sheet(wb, "Quy tắc", ["Nội dung", "Quy tắc áp dụng"], QUY_TAC, [22, 130])

    cur.execute("""SELECT u.so_thu_tu, u.ten_don_vi, MAX(d.loai_don_vi), COUNT(*),
                          SUM(d.ket_qua='KHOP'), SUM(d.ket_qua='KHOP_NQ22'),
                          SUM(d.ket_qua IN ('SAI_TEN_TT23','SAI_TEN_PHE_DUYET','SAI_CA_HAI_TEN','SAI_TEN')),
                          SUM(d.ket_qua IN ('MA_KHONG_CO','THIEU_MA','KHONG_CO_TRONG_MAU')),
                          SUM(d.ket_qua_gia='VUOT'), SUM(IF(d.ket_qua_gia='VUOT', d.chenh_lech, 0)),
                          SUM(d.ket_qua_gia='LAM_TRON'), SUM(d.trung_lap), SUM(d.co_loi)
                   FROM doi_chieu d JOIN don_vi u ON u.id=d.don_vi_id
                   WHERE u.dot=%s GROUP BY u.id ORDER BY u.so_thu_tu""", (dot,))
    rows = [(r[0], r[1], "Trạm y tế" if r[2] == "TRAM" else "Cơ sở", *r[3:]) for r in cur.fetchall()]
    write_sheet(wb, "Tổng hợp", ["STT", "Đơn vị", "Loại", "Số dòng", "Khớp nguồn Bộ", "Khớp NQ22", "Sai tên",
                                 "Mã/tên không có", "Vượt giá", "Tổng tiền vượt", "Trạm vượt <100đ", "Ghi trùng",
                                 "Dòng có lỗi"], rows,
                [6, 48, 10, 9, 10, 9, 8, 10, 9, 12, 10, 9, 9], money_cols=(10,))

    base = """SELECT u.so_thu_tu, u.ten_don_vi, g.muc, g.dong, g.stt, g.ma_tuong_duong,
                     COALESCE(g.ten_tt23, g.ten_dich_vu), g.ten_phe_duyet, d.ket_qua, d.nguon_khop, d.bo_sung_hop_le,
                     d.gia_don_vi, d.gia_tran_goc, d.co_so_tran, d.gia_tran, d.chenh_lech, d.ket_qua_gia, d.trung_lap,
                     d.chi_tiet
              FROM doi_chieu d JOIN don_vi_gia g ON g.id=d.don_vi_gia_id JOIN don_vi u ON u.id=d.don_vi_id
              WHERE u.dot=%s AND """
    hdr = ["STT ĐV", "Đơn vị", "Mục", "Dòng", "STT", "Mã tương đương", "Tên TT23 / Tên dịch vụ", "Tên phê duyệt giá",
           "Kết quả", "Nguồn khớp", "Phần ghi thêm hợp lệ", "Giá đơn vị", "Giá trần gốc", "Cơ sở trần", "Mức không được vượt",
           "Chênh lệch", "Kết quả giá", "Trùng", "Chi tiết"]
    wid = [6, 30, 5, 7, 7, 16, 45, 45, 18, 30, 18, 11, 11, 12, 12, 10, 16, 6, 80]

    def fmt(r):
        r = list(r)
        r[8] = NHAN.get(r[8], r[8])
        r[13] = NHAN_TRAN.get(r[13], r[13])
        r[16] = NHAN_GIA.get(r[16], r[16])
        r[17] = "Có" if r[17] else ""
        return r

    for title, where in [
        ("Lỗi danh mục", "d.ket_qua IN " + LOI_SQL),
        ("Giá vượt trần", "d.ket_qua_gia='VUOT'"),
        ("Ghi trùng", "d.trung_lap=1"),
        ("Khớp qua NQ22", "d.ket_qua='KHOP_NQ22'"),
        ("Trạm làm tròn", "d.ket_qua_gia='LAM_TRON'"),
        ("Không xác định trần", "d.ket_qua_gia='KHONG_XAC_DINH' AND d.ket_qua<>'DONG_NHOM'"),
    ]:
        cur.execute(base + where + " ORDER BY u.so_thu_tu, g.dong", (dot,))
        write_sheet(wb, title, hdr, [fmt(r) for r in cur.fetchall()], wid, money_cols=(12, 13, 15, 16))

    # lỗi theo dịch vụ (gộp các đơn vị)
    cur.execute("""SELECT g.muc, d.ket_qua, g.ma_tuong_duong, COALESCE(g.ten_tt23, g.ten_dich_vu), g.ten_phe_duyet,
                          COUNT(*), COUNT(DISTINCT d.don_vi_id),
                          GROUP_CONCAT(DISTINCT u.so_thu_tu ORDER BY u.so_thu_tu SEPARATOR ', '), MAX(d.chi_tiet)
                   FROM doi_chieu d JOIN don_vi_gia g ON g.id=d.don_vi_gia_id JOIN don_vi u ON u.id=d.don_vi_id
                   WHERE u.dot=%s AND d.ket_qua IN """ + LOI_SQL + """
                   GROUP BY 1,2,3,4,5 ORDER BY COUNT(*) DESC""", (dot,))
    write_sheet(wb, "Lỗi theo dịch vụ", ["Mục", "Kết quả", "Mã", "Tên TT23 / Tên dịch vụ", "Tên phê duyệt", "Số dòng",
                                         "Số đơn vị", "STT các đơn vị", "Chi tiết (một dòng)"],
                [(r[0], NHAN[r[1]], *r[2:]) for r in cur.fetchall()], [5, 22, 16, 45, 45, 8, 8, 30, 80])
    # nguồn: ô lỗi NQ22, mã dạng số
    cur.execute("SELECT phu_luc, dong, gia_cot, loi_o, ma_tuong_duong, ten_phe_duyet FROM nq22_gia WHERE loi_o IS NOT NULL")
    write_sheet(wb, "Ô lỗi NQ22", ["Phụ lục", "Dòng", "Cột giá", "Giá trị ô", "Mã", "Tên phê duyệt"],
                cur.fetchall(), [10, 8, 8, 10, 16, 60])
    cur.execute("SELECT COUNT(*) FROM doi_chieu d JOIN don_vi u ON u.id=d.don_vi_id WHERE u.dot=%s", (dot - 1,))
    if dot > 1 and cur.fetchone()[0]:
        bang, sua, moi = so_sanh_dot(cur, dot)
        hd = ["STT ĐV", "Đơn vị", "Mục", "Dòng", "Mã", "Tên TT23 / Tên dịch vụ",
              "Tên phê duyệt", "Giá đơn vị", "Loại lỗi", "Chi tiết"]
        w = [6, 32, 5, 8, 16, 45, 45, 11, 22, 80]
        ws = write_sheet(wb, f"So với đợt {dot - 1}", ["STT", "Đơn vị", "File đợt này", f"Lỗi đợt {dot - 1}",
                                                       f"Lỗi đợt {dot}", "Đã khắc phục", "Phát sinh mới", "Còn tồn"],
                         bang, [6, 50, 14, 10, 10, 11, 11, 9])
        wb.move_sheet(ws, offset=-(len(wb.sheetnames) - 2))
        write_sheet(wb, "Lỗi đã khắc phục", [*hd[:3], f"Dòng (đợt {dot - 1})", *hd[4:]], sua, w, money_cols=(8,))
        write_sheet(wb, "Lỗi mới phát sinh", [*hd[:3], f"Dòng (đợt {dot})", *hd[4:]], moi, w, money_cols=(8,))
    wb.save(path)
    return path


if __name__ == "__main__":
    main()
