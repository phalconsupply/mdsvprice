# Rà soát giá dịch vụ y tế

Đây là công cụ nạp và đối chiếu giá dịch vụ khám chữa bệnh do các đơn vị xây dựng với các nguồn mẫu sau:
- giá của các bệnh viện thuộc Bộ Y tế (QĐ 1475, 1516, 1519, BVNDTW, QĐ 313 PACS);
- Nghị quyết 22 của HĐND tỉnh.

| Nội dung | Vị trí |
|---|---|
| Hướng dẫn vận hành, mô tả bảng dữ liệu | [db/README.md](db/README.md) |
| Quy tắc rà soát (bản mới nhất) | [QUY_TAC.md](QUY_TAC.md) |
| CSDL (Docker MySQL 8.4) | [db/docker-compose.yml](db/docker-compose.yml), [db/sql/](db/sql/) |
| Nạp dữ liệu | `db/load_mau.py`, `db/load_nq22.py`, `db/load_don_vi.py` |
| Kiểm tra | `db/verify_mau.py`, `db/verify_nq22.py`, `db/kiem_tra_cau_truc.py` |
| Đối chiếu | `db/doi_chieu.py` |

File dữ liệu nguồn (Excel) và kết quả đối chiếu không có trong repo. Để chạy, đặt các thư mục dữ liệu đúng đường dẫn mô tả trong `db/common.py`, `db/load_nq22.py` và `db/load_don_vi.py`.
