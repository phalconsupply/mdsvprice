# Quy tắc rà soát giá dịch vụ y tế

Phần cài đặt các quy tắc nằm ở [db/doi_chieu.py](db/doi_chieu.py). Hướng dẫn vận hành xem [db/README.md](db/README.md).

## 1. Giữ nguyên văn dữ liệu mẫu

- Danh mục giá mẫu được giữ **đúng từng ký tự**. Không tự sửa nội dung, kể cả khi thấy lỗi chính tả (vd "Jonhson"), dấu ngoặc thiếu, hay giá `##########`.
- Ngoại lệ là ký tự xuống dòng và khoảng trắng vô nghĩa (file trích từ PDF, ô Excel), những ký tự này không cần giữ. Chữ và ký hiệu phải được bảo toàn.
  - Với mã: bỏ hẳn xuống dòng.
  - Với tên và ghi chú: thay xuống dòng bằng một dấu cách. Nếu dòng trên kết thúc bằng `-` hoặc `/` sát chữ thì nối liền.
- Dữ liệu được lưu nguyên văn (collation `utf8mb4_0900_bin`). Phần chuẩn hoá chỉ nằm ở cột phụ dùng để ghép dòng, không ghi đè dữ liệu gốc.
- File đơn vị phải giữ nguyên **Mã tương đương**, **Tên DVKT theo TT 23/2024/TT-BYT** và **Tên dịch vụ phê duyệt giá**. Đơn vị chỉ được điền **Mức giá** và **Ghi chú**, và giá không được vượt trần.

## 2. Quy tắc dò giá (áp dụng từ 23/12/2026)

So theo từng mục, mỗi mục có nguồn mẫu riêng. Không so nguyên văn từng dòng với một file duy nhất.

**Nguồn Bộ** là các file giá của bệnh viện thuộc Bộ đã nạp:
- Việt Đức (QĐ 1475);
- Quân đội 108 (QĐ 1516);
- Bạch Mai (QĐ 1519);
- BVNDTW;
- Bạch Mai PACS (QĐ 313).

File "Danh mục DVKT giá_phê duyệt giá của Bộ.xlsx" **không** được dùng.

**Nguồn tra tiếp** là Nghị quyết 22, chỉ dùng khi nguồn Bộ không có mã, không có tên hoặc không có giá.

### 2.1 Trước khi so
- So bằng cột **"Mã tương đương"**, không dùng cột "Mã DVKT dùng chung".
- Một mã có thể có nhiều dòng (ví dụ 18.0296.0066 có dòng máy 0.2-1.5T và dòng máy từ 3T). Khớp một trong các dòng đó là đúng.
- Khi so tên, bỏ qua khoảng trắng, xuống dòng và dạng mã Unicode (dựng sẵn / tổ hợp). Chữ và ký hiệu phải giống hệt.

### 2.2 Mỗi mục so với đâu

| Mục | Mã và tên | Trần giá |
|---|---|---|
| I, II | Tên trong PL01, PL02 của các BV; không có thì tra NQ22 | Giá cao nhất của Bộ |
| III.A (có mã) | BVNDTW PL3: cột Mã tương đương (QĐ 7603), tên TT23, tên phê duyệt. Tên của Việt Đức, 108, Bạch Mai cho cùng dịch vụ cũng được chấp nhận | Giá cao nhất của các BV thuộc Bộ |
| III.B (không mã) | Tên trong nhóm B của nguồn Bộ; không có thì tra NQ22 | |
| IV (gây tê) | PL4, cột mã có đuôi `_GT`, tên, giá | |
| V (không in phim, PACS) | Mã và giá theo QĐ 313. Tên khớp QĐ 313 hoặc PL05 của QĐ 1475, 1516 là được. Không lấy giá ở PL05 | Giá QĐ 313 |
| Mã không có ở nguồn Bộ | Tra NQ22 rồi mới kết luận | Giá cao nhất NQ22 + 4% |

### 2.3 Phần ghi thêm được coi là hợp lệ
- Chữ trong ngoặc vuông, như `[số hóa 1 phim]`, `[chiều dài ≤ 15cm]`, `[Máu]`, nếu có trong cột tên phê duyệt giá của nguồn.
- Đuôi `_GT` ở mục IV (mã gây tê).
- Đuôi `[không in phim]` ở mục V.
- Tên phòng khám trong ngoặc ở mục I, II (chỉ nơi áp dụng giá).
- Chỉ khi không tìm thấy ở mọi nguồn trên thì mới ghi là sai.

### 2.4 So giá
- Bệnh viện, trung tâm y tế, phòng khám: không vượt giá trần của các bệnh viện thuộc Bộ đã nạp.
- Trạm y tế: không vượt **70%** giá trần đó.
- Dịch vụ Bộ không có giá: không vượt giá cao nhất tại Nghị quyết 22 cộng 4% chi phí quản lý.
- Chênh dưới 100 đồng được coi là do làm tròn. Mức này **chỉ áp dụng cho trạm y tế**.

### 2.5 Nghị quyết 22
- Chỉ lấy giá trị đang hiển thị. Cột ẩn (giá từng trạm, cột tính toán) chỉ lưu trong bản gốc.
- Mục được phân loại theo tiêu đề, vì số La Mã của mục không cố định nghĩa giữa các phụ lục.
- PL XXXIX có hai cột "Mức giá" hiển thị (Z, AA): dùng cột **AA**.
- Ô giá lỗi (`#N/A`, `#REF!`) được giữ nguyên. Dòng đơn vị dẫn chiếu tới ô đó được ghi chú lỗi.
- Mã lưu dạng số (vd `103030001`) được giữ nguyên, kèm mã khôi phục `01.0303.0001` dùng để đối chiếu.

### 2.6 Kết luận
Chỉ báo lỗi khi:
- mã hoặc tên không có ở nguồn nào;
- giá vượt mức ở mục 2.4;
- một dịch vụ bị ghi trùng trong cùng mục (cùng mã và hai tên).

### 2.7 Theo đợt nộp
- Mỗi đợt nộp của đơn vị được lưu riêng.
- Từ đợt 2, báo cáo so với đợt trước theo đơn vị, mục, mã, hai tên và loại lỗi, chia thành: lỗi đã khắc phục, lỗi mới phát sinh, lỗi còn tồn.
