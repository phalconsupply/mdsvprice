"""Nạp "Phụ lục Nghị quyết 22 giá dịch vụ.xlsx" (44 phụ lục, mỗi phụ lục một đơn vị).

Nguyên tắc
- du_lieu_goc: mọi ô có dữ liệu (kể cả cột ẩn), giá trị tính sẵn + công thức ("f"), ô lỗi t="e".
- nguon_sheet.thuoc_tinh: cột ẩn, vùng gộp ô, tiêu đề.
- nq22_gia: chỉ lấy giá trị ĐANG HIỂN THỊ: bỏ cột ẩn; ô gộp lấy giá trị ô gốc tại cột hiển thị đầu tiên
  của vùng gộp. Chữ giữ nguyên, chỉ bỏ xuống dòng / khoảng trắng thừa.
- Mục được phân loại theo tiêu đề (số La Mã không cố định nghĩa giữa các phụ lục).
- PL XXXIX có hai cột "Mức giá" hiển thị (Z, AA): dùng cột AA (theo yêu cầu người dùng).

Chạy:  python load_nq22.py
"""
import json
import re
import sys

import openpyxl
from openpyxl.utils import get_column_letter

from common import ROOT, connect, is_blank, parse_price, to_text
from load_mau import Loader

NQ22_FILE = ROOT / "2. Giá các BV trực thuộc BYT" / "Phụ lục Nghị quyết 22 giá dịch vụ.xlsx"
MAX_COL = 60
ERR_VALUES = {"#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!"}
SEC_RE = re.compile(r"^\s*(X|IX|VIII|VII|VI|V|IV|III|II|I)\.\s*\S")
HDR_STT = {"STT", "Số TT", "TT"}
CODE_RE = re.compile(r"^\s*\d{1,2}\.\w{2,6}\.\d{3,4}")
GROUP_RE = re.compile(r"^(?:[A-H]|[IVX]+)$")
STT_RE = re.compile(r"\d+(?:\.\d+)*\.?|[A-Za-z]{1,4}\d*")     # STT hợp lệ: 1, 2.1, 12a...
GROUP_TEXT_RE = re.compile(r"^([A-H])\.\s")
COUNT_RE = re.compile(r"\(\s*([\d.]+)\s*dịch vụ\s*\)", re.I)
PRICE_COL_OVERRIDE = {"PL XXXIX": "AA"}     # người dùng chốt: dùng cột AA
IGNORE_COLS = {"PL XXXIX": ["Z"]}            # cột "Mức giá" Z hiển thị nhưng không dùng (kể cả bảng không có tiêu đề Z)


def clean(v):
    """Chữ: bỏ xuống dòng / khoảng trắng thừa (gộp mọi khoảng trắng thành 1 dấu cách, cắt hai đầu)."""
    if v is None:
        return None
    s = to_text(v)
    s = re.sub(r"\s+", " ", s).strip()
    return s or None


def clean_code(v):
    if v is None:
        return None
    s = re.sub(r"\s+", "", to_text(v))
    return s or None


def norm(v):
    return re.sub(r"\s+", " ", to_text(v)).strip() if v is not None else ""


def loai_muc(title):
    t = title.upper()
    tram = "TRẠM" in t
    if "VÔ CẢM" in t:
        return "VO_CAM_TRAM" if tram else "VO_CAM"
    if "GIƯỜNG" in t:
        return "GIUONG"
    if "KỸ THUẬT" in t or "XÉT NGHIỆM" in t:
        return "DVKT_TRAM" if tram else "DVKT"
    if "KHÁM" in t:
        return "KHAM"
    return "KHAC"


class SheetView:
    """Giá trị hiển thị của một sheet."""

    def __init__(self, ws_v, ws_f, ws_ro=None):
        """ws_v: sheet mở đầy đủ (lấy cột ẩn, vùng gộp); ws_f: sheet công thức; ws_ro: sheet read_only
        (giữ cả giá trị nằm dưới vùng gộp và định dạng số)."""
        self.ws_v, self.ws_f = ws_v, ws_f
        self.hidden = set()
        for key, d in ws_v.column_dimensions.items():
            if d.hidden:
                lo, hi = d.min or openpyxl.utils.column_index_from_string(key), d.max or openpyxl.utils.column_index_from_string(key)
                self.hidden.update(range(lo, hi + 1))           # chỉ số cột 1-based
        self.merge_of = {}
        self.merges = []
        for m in ws_v.merged_cells.ranges:
            vis = [c for c in range(m.min_col, m.max_col + 1) if c not in self.hidden]
            info = (m.min_row, m.min_col, m.max_row, m.max_col, vis[0] if vis else None)
            self.merges.append((str(m), info))
            for r in range(m.min_row, m.max_row + 1):
                for c in range(m.min_col, m.max_col + 1):
                    self.merge_of[(r, c)] = info
        self.vals = {}
        self.fmts = {}
        self.forms = {}
        self.max_row = 0
        for (r, c), cell in ws_v._cells.items():              # dò dữ liệu ngoài phạm vi cột đọc
            if c > MAX_COL and cell.value is not None:
                raise SystemExit(f"{ws_v.title}: có dữ liệu ngoài cột {MAX_COL}: {cell.coordinate}")
        for row in (ws_ro or ws_v).iter_rows(max_col=MAX_COL):
            for c in row:
                if getattr(c, "value", None) is not None:
                    if hasattr(c.value, "isoformat"):
                        self.fmts[(c.row, c.column)] = c.number_format
                    self.vals[(c.row, c.column)] = c.value
                    self.max_row = max(self.max_row, c.row)
        for row in ws_f.iter_rows(max_col=MAX_COL):
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    self.forms[(c.row, c.column)] = c.value
                    self.max_row = max(self.max_row, c.row)

    def text_of(self, r, c, v):
        """Ngày tháng hiển thị theo định dạng ô (vd STT '3.1' bị Excel lưu thành ngày, định dạng d\\.m)."""
        if hasattr(v, "isoformat"):
            fmt = (self.fmts.get((r, c)) or "").replace("\\", "")
            if fmt in ("d.m", "dd.mm", "d.mm", "dd.m"):
                return f"{v.day}.{v.month}"
        return v

    def shown(self, r, c):
        """Giá trị hiển thị tại ô (r, c) (c 1-based) theo quy ước 'cột hiển thị đầu tiên của vùng gộp'."""
        if c in self.hidden:
            return None
        m = self.merge_of.get((r, c))
        if m:
            r0, c0, _, _, fv = m
            return self.text_of(r0, c0, self.vals.get((r0, c0))) if (r == r0 and c == fv) else None
        return self.text_of(r, c, self.vals.get((r, c)))

    def visible_cells(self, r):
        out = {}
        for c in range(1, MAX_COL + 1):
            v = self.shown(r, c)
            if not is_blank(v):
                out[c] = v
        return out

    def merge_bottom(self, r):
        return max([i[2] for _, i in self.merges if i[0] == r] + [r])

    def raw_rows(self):
        rows = {}
        for (r, c), v in self.vals.items():
            cell = ({"t": "e", "v": v} if isinstance(v, str) and v in ERR_VALUES else
                    {"t": "s", "v": v} if isinstance(v, str) else
                    {"t": "b", "v": v} if isinstance(v, bool) else
                    {"t": "n", "v": v} if isinstance(v, (int, float)) else
                    {"t": "d", "v": v.isoformat()} if hasattr(v, "isoformat") else {"t": "s", "v": str(v)})
            rows.setdefault(r, {})[get_column_letter(c)] = cell
        for (r, c), f in self.forms.items():
            rows.setdefault(r, {}).setdefault(get_column_letter(c), {"t": "n", "v": None})["f"] = f
        return rows


def is_header_row(cells):
    texts = [norm(v) for v in cells.values() if isinstance(v, str)]
    if isinstance(cells.get(1), str) and norm(cells[1]) in HDR_STT:
        return True
    has_price = any(t.startswith("Mức giá") for t in texts)
    has_name = any(t in ("Mã tương đương", "Danh mục dịch vụ", "Các loại dịch vụ") or t.startswith("Tên dịch vụ")
                   for t in texts)
    return has_price and has_name


def map_header(view, r, sheet):
    """-> (colmap, prices, unknown)"""
    colmap, prices, unknown = {"stt": 1}, [], []
    for c in range(2, MAX_COL + 1):
        h = view.shown(r, c)
        if is_blank(h):
            continue
        hn = norm(h)
        if hn in ("Danh mục dịch vụ", "Các loại dịch vụ"):
            colmap.setdefault("ten_dv", c)
        elif hn == "Mã tương đương":
            colmap.setdefault("ma", c)
        elif hn.startswith("Tên dịch vụ kỹ thuật theo") or hn.startswith("Tên kỹ thuật theo"):
            colmap.setdefault("tt23", c)
        elif hn.startswith("Tên dịch vụ phê duyệt giá") or hn.startswith("Tên dịch vụ giá") or hn == "Tên kỹ thuật":
            colmap.setdefault("pd", c)
        elif hn.startswith("Mức giá"):
            prices.append((c, hn))
        elif hn.startswith("Ghi chú"):
            colmap.setdefault("ghi_chu", c)
        else:
            unknown.append((get_column_letter(c), hn))
    if not prices:
        raise SystemExit(f"{sheet} dòng {r}: không thấy cột 'Mức giá' hiển thị")
    bo_qua = []
    if sheet in PRICE_COL_OVERRIDE and len(prices) > 1:
        want = openpyxl.utils.column_index_from_string(PRICE_COL_OVERRIDE[sheet])
        bo_qua = [p[0] for p in prices if p[0] != want]
        prices = [p for p in prices if p[0] == want]
    elif len(prices) > 1 and len({p[1] for p in prices}) < len(prices):
        raise SystemExit(f"{sheet} dòng {r}: nhiều cột 'Mức giá' trùng nhãn {prices} – cần chỉ định cột")
    colmap["_bo_qua"] = bo_qua
    return colmap, prices[:2], unknown


def parse_sheet(view, sheet):
    """-> (sections, items, warnings). Mỗi mục gồm một hoặc nhiều bảng con (mỗi dòng tiêu đề cột 'STT' mở một bảng)."""
    sections, warns = [], []
    sec = None
    for r in range(1, view.max_row + 1):
        cells = view.visible_cells(r)
        if not cells:
            continue
        a = cells.get(1)
        others = {c: v for c, v in cells.items() if c != 1}
        don_vi_only = all(isinstance(v, str) and norm(v).startswith("Đơn vị") for v in others.values())
        if isinstance(a, str) and SEC_RE.match(a) and don_vi_only:
            t = clean(a)
            m = COUNT_RE.search(t)
            sec = {"dong": r, "so_muc": SEC_RE.match(a).group(1), "tieu_de": t, "loai": loai_muc(t),
                   "khai": int(m.group(1).replace(".", "")) if m else None, "blocks": [], "pre": []}
            sections.append(sec)
            continue
        if sec is None:
            continue                                          # tiêu đề phụ lục (lưu ở thuoc_tinh)
        if is_header_row(cells):
            colmap, prices, unknown = map_header(view, r, sheet)
            if unknown:
                warns.append((sheet, r, "Cột hiển thị chưa ánh xạ ở dòng tiêu đề", str(unknown)))
            if sec["blocks"]:
                warns.append((sheet, r, "Mục có thêm dòng tiêu đề cột (bảng con)", sec["tieu_de"][:80]))
            bo_qua = colmap.pop("_bo_qua")
            if bo_qua:
                warns.append((sheet, r, "Bỏ qua cột giá hiển thị theo chỉ định (dùng cột "
                              f"{PRICE_COL_OVERRIDE[sheet]})", ",".join(get_column_letter(c) for c in bo_qua)))
            sec["blocks"].append({"hdr": r, "colmap": colmap, "prices": prices, "bo_qua": bo_qua,
                                  "skip_to": view.merge_bottom(r), "rows": []})
            continue
        if not sec["blocks"]:
            stt0 = clean(a)
            prev = next((b for s0 in reversed(sections[:-1]) for b in reversed(s0["blocks"])), None)
            if stt0 and re.fullmatch(r"\d+", stt0) and prev is not None:
                warns.append((sheet, r, "Mục không có dòng tiêu đề cột – dùng tiêu đề cột của bảng trước (dòng "
                              f"{prev['hdr']})", sec["tieu_de"][:80]))
                sec["blocks"].append({"hdr": None, "colmap": prev["colmap"], "prices": prev["prices"],
                                      "skip_to": 0, "rows": [], "ke_thua": prev["hdr"]})
            else:
                sec["pre"].append((r, cells))                 # vd "Đơn vị: Đồng"
                continue
        blk = sec["blocks"][-1]
        if r <= blk["skip_to"]:
            continue
        blk["rows"].append((r, cells))
        continue
        blk = sec["blocks"][-1]
        if r <= blk["skip_to"]:
            continue                                          # phần dưới của tiêu đề cột 2 dòng
        blk["rows"].append((r, cells))

    items = []
    for s in sections:
        for r, cells in s["pre"]:
            items.append({"sec": s, "blk": None, "dong": r, "loai": "GHI_CHU", "stt": None,
                          "ghi_chu": " | ".join(clean(v) for v in cells.values())})
        if not s["blocks"]:
            warns.append((sheet, s["dong"], "Mục không có bảng giá", s["tieu_de"]))
        for blk in s["blocks"]:
            items.extend(parse_block(view, sheet, s, blk, warns))
    items.sort(key=lambda it: it["dong"])
    return sections, assign_groups(items), warns


def parse_block(view, sheet, s, blk, warns):
    cm, prices, items = blk["colmap"], blk["prices"], []
    used_cols = (set(cm.values()) | {p[0] for p in prices} | set(blk.get("bo_qua", ()))
                 | {openpyxl.utils.column_index_from_string(x) for x in IGNORE_COLS.get(sheet, [])})
    parsed = []
    for r, cells in blk["rows"]:
        f = {k: view.shown(r, c) for k, c in cm.items()}
        pv = view.shown(r, prices[0][0])
        p2 = view.shown(r, prices[1][0]) if len(prices) > 1 else None
        extra = {get_column_letter(c): v for c, v in cells.items() if c not in used_cols}
        parsed.append((r, cells, f, pv, p2, extra))
    for i, (r, cells, f, pv, p2, extra) in enumerate(parsed):
        stt = clean(f.get("stt"))
        ma_raw = f.get("ma")
        texts = [f.get(k) for k in ("ten_dv", "tt23", "pd", "ma")]
        name = next((clean(t) for t in texts if not is_blank(t)), None)
        has_price = not is_blank(pv) or not is_blank(p2)
        is_code = isinstance(ma_raw, str) and bool(CODE_RE.match(ma_raw))
        ma_suy_ra = None
        if isinstance(ma_raw, (int, float)) and not isinstance(ma_raw, bool) and float(ma_raw).is_integer() \
                and 9 <= len(str(int(ma_raw))) <= 10:
            d = str(int(ma_raw))
            ma_suy_ra, is_code = f"{d[:-8].zfill(2)}.{d[-8:-4]}.{d[-4:]}", True
        it = {"sec": s, "blk": blk, "dong": r, "stt": stt}
        if extra:
            warns.append((sheet, r, "Ô hiển thị ngoài các cột đã ánh xạ",
                          str({k: str(v)[:60] for k, v in extra.items()})))
        if not has_price and not is_code and stt and GROUP_RE.match(stt):
            it.update(loai="NHOM", nhom_ma=stt, ten=name)
        elif not has_price and not is_code and stt and GROUP_TEXT_RE.match(stt) and not name:
            it.update(loai="NHOM", nhom_ma=stt[0], ten=stt, stt=stt[0])
        elif (not has_price and not is_code and stt and re.fullmatch(r"\d+", stt)
              and i + 1 < len(parsed) and (clean(parsed[i + 1][2].get("stt")) or "").startswith(stt + ".")):
            it.update(loai="NHOM", nhom_ma=stt, ten=name)
        elif (stt and STT_RE.fullmatch(stt)) or has_price or is_code:
            it.update(loai="DICH_VU", ma=clean_code(ma_raw) if ma_raw is not None else None,
                      ten_dv=clean(f.get("ten_dv")), tt23=clean(f.get("tt23")), pd=clean(f.get("pd")),
                      gc=clean(f.get("ghi_chu")), pv=pv, p2=p2, ma_suy_ra=ma_suy_ra)
            if ma_suy_ra:
                warns.append((sheet, r, "Mã lưu dạng số – đã khôi phục để đối chiếu", f"{to_text(ma_raw)} -> {ma_suy_ra}"))
            if ma_raw is not None and not is_code and not is_blank(ma_raw):
                warns.append((sheet, r, "Cột mã không đúng dạng mã", to_text(ma_raw)))
        else:
            it.update(loai="GHI_CHU", stt=None, ghi_chu=" | ".join(clean(v) for v in cells.values()))
        items.append(it)
    return items


def assign_groups(items):
    cur_sec, nhom = None, (None, None, None)
    for it in items:
        if it["sec"] is not cur_sec:
            cur_sec, nhom = it["sec"], (None, None, None)
        if it["loai"] == "NHOM":
            nhom = (it["nhom_ma"], it.get("ten"), it["dong"])
        elif it["loai"] == "DICH_VU" and nhom[0] and nhom[0].isdigit():
            if not (it["stt"] or "").startswith(nhom[0] + "."):
                nhom = (None, None, None)
        it["nhom"] = nhom
    return items


def price_fields(v):
    if is_blank(v):
        return None, None, None
    if isinstance(v, str) and v.strip() in ERR_VALUES:
        return v, None, v.strip()
    return clean(v), parse_price(v), None


def main():
    conn = connect()
    ld = Loader(conn)
    cur = ld.cur
    print("Đọc file (2 lần: giá trị và công thức)...", flush=True)
    wb_v = openpyxl.load_workbook(NQ22_FILE, data_only=True)
    wb_f = openpyxl.load_workbook(NQ22_FILE, read_only=True, data_only=False)
    wb_ro = openpyxl.load_workbook(NQ22_FILE, read_only=True, data_only=True)
    all_warns = []
    try:
        cur.execute("DELETE FROM nguon_file WHERE loai='MAU_NQ22'")
        file_id = ld.add_file("MAU_NQ22", "NQ22", "Phụ lục Nghị quyết 22 giá dịch vụ (HĐND tỉnh)", NQ22_FILE)
        for thu_tu, ws in enumerate(wb_v.worksheets, start=1):
            view = SheetView(ws, wb_f[ws.title], wb_ro[ws.title])
            title_rows = {r: clean(view.vals.get((r, 1))) for r in range(1, 4)}
            tieu_de = title_rows.get(2)
            don_vi = re.sub(r"^GIÁ DỊCH VỤ KHÁM BỆNH\s*,\s*CHỮA BỆNH\s*(ÁP DỤNG TẠI|CỦA)\s*", "", tieu_de or "").strip()
            thuoc_tinh = {"cot_an": sorted(get_column_letter(c) for c in view.hidden),
                          "vung_gop": [m for m, _ in view.merges], "tieu_de": title_rows,
                          "don_vi_ap_dung": don_vi}
            cur.execute("INSERT INTO nguon_sheet(file_id,thu_tu,ten_sheet,vai_tro,phu_luc,muc,tieu_de,so_cot,thuoc_tinh)"
                        " VALUES(%s,%s,%s,'BANG_GIA',%s,NULL,%s,%s,%s)",
                        (file_id, thu_tu, ws.title, ws.title.replace("PL ", ""), tieu_de,
                         max((c for _, c in view.vals), default=0), json.dumps(thuoc_tinh, ensure_ascii=False)))
            sid = cur.lastrowid
            raw = view.raw_rows()
            batch = [(sid, r, json.dumps(cells, ensure_ascii=False)) for r, cells in sorted(raw.items())]
            for i in range(0, len(batch), 2000):
                cur.executemany("INSERT INTO du_lieu_goc(sheet_id,dong,o) VALUES(%s,%s,%s)", batch[i:i + 2000])
            cur.execute("UPDATE nguon_sheet SET so_dong_goc=%s WHERE id=%s", (len(batch), sid))

            sections, items, warns = parse_sheet(view, ws.title)
            all_warns += warns
            sec_id = {}
            for s in sections:
                b0 = s["blocks"][0] if s["blocks"] else {"colmap": {}, "prices": [], "hdr": None}
                cot = {k: get_column_letter(c) for k, c in b0["colmap"].items()}
                if b0["prices"]:
                    cot["gia"] = get_column_letter(b0["prices"][0][0])
                    if len(b0["prices"]) > 1:
                        cot["gia2"] = get_column_letter(b0["prices"][1][0])
                cur.execute("INSERT INTO nq22_muc(file_id,sheet_id,phu_luc,dong,so_muc,tieu_de,loai_muc,so_dv_khai,"
                            "dong_tieu_de_cot,cot) VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                            (file_id, sid, ws.title, s["dong"], s["so_muc"], s["tieu_de"], s["loai"], s["khai"],
                             b0["hdr"], json.dumps(cot, ensure_ascii=False)))
                sec_id[id(s)] = cur.lastrowid
            data = []
            for it in items:
                s = it["sec"]
                g, gg, ge = price_fields(it.get("pv"))
                g2, gg2, _ = price_fields(it.get("p2"))
                prices = (it["blk"] or {}).get("prices") or []
                ten_dv = it.get("ten_dv") if it["loai"] == "DICH_VU" else (it.get("ten") if it["loai"] == "NHOM" else None)
                data.append((file_id, sid, sec_id[id(s)], it["dong"], ws.title, don_vi, s["so_muc"], s["loai"],
                             it["loai"], it.get("stt"), it["nhom"][0], it["nhom"][1], it["nhom"][2],
                             it.get("ma"), it.get("ma_suy_ra"), ten_dv, it.get("tt23"), it.get("pd"),
                             get_column_letter(prices[0][0]) if prices and it["loai"] == "DICH_VU" else None,
                             g, gg, ge,
                             get_column_letter(prices[1][0]) if len(prices) > 1 and it["loai"] == "DICH_VU" else None,
                             prices[1][1] if len(prices) > 1 and it["loai"] == "DICH_VU" else None, g2, gg2,
                             it.get("gc") if it["loai"] == "DICH_VU" else it.get("ghi_chu")))
            cur.executemany(
                "INSERT INTO nq22_gia(file_id,sheet_id,muc_id,dong,phu_luc,don_vi_ap_dung,so_muc,loai_muc,loai_dong,"
                "stt,nhom_ma,nhom,nhom_dong,ma_tuong_duong,ma_suy_ra,ten_dich_vu,ten_tt23,ten_phe_duyet,gia_cot,muc_gia_goc,"
                "muc_gia,loi_o,gia2_cot,gia2_nhan,muc_gia2_goc,muc_gia2,ghi_chu) VALUES(" + ",".join(["%s"] * 27) + ")",
                data)
            n_dv = sum(1 for it in items if it["loai"] == "DICH_VU")
            print(f"{ws.title:11s} mục={len(sections)} dịch vụ={n_dv:5d} cảnh báo={len(warns):3d}  {don_vi[:60]}", flush=True)
        conn.commit()
    except BaseException:
        conn.rollback()
        raise
    print(f"\nTổng cảnh báo: {len(all_warns)}")
    import collections
    by = collections.defaultdict(list)
    for w in all_warns:
        by[w[2]].append(w)
    for k, v in by.items():
        print(f"  [{len(v):5d}] {k}")
        for w in v[:6]:
            print(f"           {w[0]} dòng {w[1]}: {str(w[3])[:150]}")
    with open(ROOT / "db" / "nq22_canh_bao.tsv", "w", encoding="utf-8") as fh:
        fh.write("Phụ lục\tDòng\tLoại\tChi tiết\n")
        for w in all_warns:
            fh.write("\t".join(str(x).replace("\t", " ").replace("\n", " ") for x in w) + "\n")


if __name__ == "__main__":
    sys.exit(main())
