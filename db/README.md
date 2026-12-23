# CSDL Giá dịch vụ y tế

MySQL 8.4 chạy trong Docker, cổng `127.0.0.1:3308`. CSDL tên `gia_dvyt`.

| | |
|---|---|
| Người dùng ứng dụng | `giadvyt` / `giadvyt_2026` |
| Quản trị (root) | `root` / `root_giadvyt` |
| Collation | `utf8mb4_0900_bin` (so sánh chính xác từng ký tự) |

Đổi mật khẩu bằng biến môi trường `MYSQL_ROOT_PASSWORD`, `MYSQL_USER`, `MYSQL_PASSWORD` trước khi chạy lần đầu. Script Python đọc `GIADVYT_HOST/PORT/USER/PASSWORD/DB`.

## Vận hành

```bash
cd db
docker compose up -d          # khởi động (lần đầu tự tạo bảng từ sql/01_schema.sql)
pip install --user pymysql openpyxl
python load_mau.py            # xoá dữ liệu mẫu cũ rồi nạp lại toàn bộ giá mẫu (~1 phút)
python verify_mau.py          # đọc lại Excel và so từng ký tự với DB
docker compose down           # dừng (dữ liệu giữ trong volume gia-dvyt_gia_dvyt_data)
```

Sao lưu: `docker exec gia-dvyt-mysql mysqldump -uroot -proot_giadvyt --default-character-set=utf8mb4 gia_dvyt > gia_dvyt.sql`

## Cách lưu dữ liệu mẫu

- Mọi **chữ và ký hiệu** của mã, tên TT23, tên phê duyệt giá, mức giá, ghi chú được giữ **nguyên văn** như file mẫu. Không sửa, kể cả khi thấy lỗi chính tả (vd "Jonhson"), dấu ngoặc thiếu, hay giá `##########`.
- **Xuống dòng do trích PDF** (chỉ file VD, 108, BM) được bỏ trong `mau_gia` và trong `mau_ghi_chu.noi_dung`:
  - Mã, STT, số trang: bỏ hẳn (`…_\nBS` → `…_BS`).
  - Tên, ghi chú: thay bằng một dấu cách. Nếu dòng trên kết thúc bằng `-` hoặc `/` sát chữ thì nối liền (`L5-\nS1` → `L5-S1`). Khoảng trắng sát chỗ xuống dòng được gộp.
  - Quy tắc này đã được kiểm chứng với file BVNDTW (vốn không có xuống dòng): khớp 99,78% trường. Phần còn lại chỉ lệch một dấu cách.
  - Script luôn kiểm tra để bảo đảm không mất và không thêm chữ hay ký hiệu nào.
  - File BVNDTW: bỏ xuống dòng trong cột Ghi chú theo cùng quy tắc (1.855 ô, đều nằm trước câu "Thanh toán bằng mức giá…"). File mục V vốn không có xuống dòng.
- `muc_gia_goc` là giá đúng như hiển thị (vd `"61.000"`). `muc_gia` là giá dạng số và để NULL nếu ô giá không phải số.
- Các cột `*_chuan` là cột sinh tự động, chỉ dùng để tra cứu và ghép dòng: mã bỏ khoảng trắng và xuống dòng, tên gộp khoảng trắng. Chúng không thay thế dữ liệu gốc.
- `du_lieu_goc` giữ bản sao mọi ô của mọi sheet: kiểu và giá trị, gồm cả số thực đầy đủ chữ số.

## Bảng

| Bảng | Nội dung |
|---|---|
| `nguon_file`, `nguon_sheet` | File và sheet nguồn (có mã băm sha256) |
| `du_lieu_goc` | Bản sao nguyên trạng từng dòng Excel (JSON dạng văn bản) |
| `mau_gia` | Danh mục giá mẫu đã cấu trúc hoá. Mỗi dòng dịch vụ hoặc dòng nhóm là một bản ghi |
| `mau_ghi_chu` | Các điểm "Cần đối chiếu" hoặc "lỗi" ghi trong file mẫu, có liên kết tới dòng `mau_gia` |
| `don_vi`, `don_vi_gia`, `don_vi_muc` | Giá do đơn vị xây dựng (163 file), tiêu đề các mục của từng file |
| `nq22_muc`, `nq22_gia` | Nghị quyết 22 |
| `doi_chieu` | Kết quả đối chiếu theo [QUY_TAC.md](../QUY_TAC.md) |
| `v_mau_dich_vu` | View: các dòng dịch vụ của giá mẫu |
| `v_mau_gia_theo_ma` | View: theo mục và mã, cho số nguồn, giá thấp nhất và giá cao nhất |

## Nguồn mẫu → mục trong file đơn vị

| ma_co_so | File | Sheet → mục |
|---|---|---|
| VD | 1475 BV Hữu Nghị Việt Đức | Phụ lục 01→I, 02→II, **03→III**, **04→IV**, 05→PL05 (CĐHA, tham khảo) |
| 108 | 1516 BV Quân đội 108 | như trên |
| BM | 1519 BV Bạch Mai | Phụ lục 01–04 |
| NDTW | BVNDTW (bản in QĐ) | PL1→I, PL2→II, **PL3→III**, **PL4→IV**, Pl5→PL05 |
| BM_PACS | 313 Bạch Mai – DVKT không in phim 2025 | sheet "PL kèm QĐ" → **V** (sheet "PL1. DVKT IN PHIM" chỉ lưu bản sao gốc) |

Khi đối chiếu, cột "Mã tương đương" của đơn vị được so với cột `ma_qd7603` của BVNDTW PL3 (mục III), cột mã `_GT` của PL4 (mục IV) và cột Mã tương đương của QĐ 313 (mục V). Xem [QUY_TAC.md](../QUY_TAC.md).

## Nghị quyết 22 (nguồn tra tiếp)

```bash
python load_nq22.py     # nạp "2. Giá các BV trực thuộc BYT/Phụ lục Nghị quyết 22 giá dịch vụ.xlsx" (~3 phút)
python verify_nq22.py   # đọc lại Excel độc lập, so từng ô + số dịch vụ khai ở tiêu đề mục
```

- 44 phụ lục (PL I … PL XLIV), mỗi phụ lục một đơn vị. Bảng `nq22_muc` (các mục), `nq22_gia` (từng dòng).
- `du_lieu_goc` giữ mọi ô kể cả cột ẩn, kèm công thức (`"f"`) và ô lỗi (`"t":"e"`). `nguon_sheet.thuoc_tinh` ghi cột ẩn, vùng gộp ô, tiêu đề.
- `nq22_gia` chỉ lấy **giá trị đang hiển thị**: bỏ cột ẩn (cột giá từng trạm, cột tính toán); ô gộp lấy ở cột hiển thị đầu tiên.
- Mục được phân loại theo tiêu đề (`loai_muc`: KHAM, GIUONG, DVKT, VO_CAM, DVKT_TRAM, VO_CAM_TRAM) vì số La Mã không cố định nghĩa giữa các phụ lục.
- PL XXXIX có hai cột "Mức giá" hiển thị (Z, AA): dùng **AA**.
- 3 ô giá lỗi giữ nguyên (`loi_o`): PL III E487 `#N/A`, PL XXIX E1804 và E2035 `#REF!`. Dòng đơn vị dẫn chiếu tới đó được ghi chú.
- 2.070 ô mã lưu dạng số (vd `103030001`, chủ yếu PL XLII): giữ nguyên ở `ma_tuong_duong`, mã khôi phục `01.0303.0001` ở `ma_suy_ra` để đối chiếu.
- Cảnh báo khi nạp được ghi ở `db/nq22_canh_bao.tsv`.

## Đối chiếu giá đơn vị

```bash
python load_don_vi.py --dot 1   # đợt 1: "Excel/Giá các đơn vị xây dựng"
python load_don_vi.py --dot 2   # đợt 2: "File excel đơn vị đợt 2"  (hoặc --dot N --thu-muc "<thư mục>")
python doi_chieu.py --dot 2     # -> bảng doi_chieu + Ket_qua_doi_chieu/Doi_chieu_gia_don_vi_dot2_<thời điểm>.xlsx
```

- Mỗi đợt nạp riêng (`don_vi.dot`, `nguon_file.dot`). Nạp lại một đợt chỉ thay dữ liệu của đợt đó.
- `doi_chieu.py` mặc định đối chiếu đợt mới nhất. Từ đợt 2, báo cáo có thêm các sheet "So với đợt N-1", "Lỗi đã khắc phục" và "Lỗi mới phát sinh". Hai đợt được ghép theo đơn vị, mục, mã, hai tên và loại lỗi.

"Nguồn Bộ" là các file giá BV thuộc Bộ đã nạp (VD, 108, BM, BVNDTW, Bạch Mai PACS QĐ 313). File "Danh mục DVKT giá_phê duyệt giá của Bộ.xlsx" **không** dùng. Nghị quyết 22 là nguồn tra tiếp.

| Mục | Mã và tên so với | Giá trần |
|---|---|---|
| I, II | Tên trong PL01, PL02 của 4 BV, không có thì NQ22. Tên phòng khám trong ngoặc ở cuối là hợp lệ | Giá cao nhất của Bộ |
| III có mã | BVNDTW PL3, cột "Mã tương đương - QĐ 7603". Tên của VD, 108, BM cho cùng dịch vụ cũng được chấp nhận | Giá cao nhất của 4 BV |
| III không mã | Nhóm B của nguồn Bộ, không có thì NQ22 | |
| IV | PL4 của 4 BV, mã đuôi `_GT` | |
| V | Mã và giá theo QĐ 313; tên theo QĐ 313 hoặc PL05 của QĐ 1475, 1516. Đuôi `[không in phim]` hợp lệ | Giá QĐ 313 |
| Không có ở nguồn Bộ | Nghị quyết 22 (theo mã, rồi theo tên) | Giá cao nhất NQ22 + 4% |

- Một mã có nhiều dòng thì khớp một dòng bất kỳ là đúng. Chữ trong `[ ]` hợp lệ khi có trong tên phê duyệt của nguồn.
- So tên bỏ qua khoảng trắng, xuống dòng và dạng mã Unicode. Chữ và ký hiệu phải giống hệt.
- Trần giá: bệnh viện, TTYT, phòng khám không vượt trần Bộ. Trạm y tế (tên đơn vị bắt đầu bằng "Trạm") không vượt 70% trần Bộ; nếu vượt dưới 100đ thì coi là làm tròn (`LAM_TRON`). Mức làm tròn này chỉ áp dụng cho trạm.
- Kết luận lỗi (`co_loi = 1`) chỉ khi: mã/tên không có ở nguồn nào, giá vượt, hoặc dịch vụ ghi trùng trong cùng mục (cùng mã và hai tên).
- Báo cáo gồm các sheet: Quy tắc, Tổng hợp, Lỗi danh mục, Giá vượt trần, Ghi trùng, Khớp qua NQ22, Trạm làm tròn, Không xác định trần, Lỗi theo dịch vụ, Ô lỗi NQ22.
