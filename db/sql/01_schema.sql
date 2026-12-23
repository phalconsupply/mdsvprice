-- =====================================================================
-- CSDL GIÁ DỊCH VỤ Y TẾ  (MySQL 8.4)
--   * Collation mặc định utf8mb4_0900_bin: so sánh CHÍNH XÁC từng ký tự
--     (phân biệt hoa/thường, dấu, khoảng trắng cuối chuỗi).
--   * Các cột *_goc / ten_* / ma_* lưu NGUYÊN VĂN như trong file Excel mẫu,
--     tuyệt đối không sửa (kể cả lỗi chính tả, xuống dòng, dấu ngoặc lệch).
--   * Các cột *_chuan là cột SINH TỰ ĐỘNG (generated) chỉ phục vụ tra cứu /
--     đối chiếu; không thay thế dữ liệu gốc.
-- =====================================================================
CREATE DATABASE IF NOT EXISTS gia_dvyt
  CHARACTER SET utf8mb4 COLLATE utf8mb4_0900_bin;
USE gia_dvyt;

-- ---------------------------------------------------------------------
-- 1. Nguồn dữ liệu
-- ---------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS nguon_file (
  id            INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  loai          ENUM('MAU_III_IV','MAU_V','DON_VI') NOT NULL
                COMMENT 'MAU_III_IV: giá mẫu rà soát mục III-IV; MAU_V: giá mẫu rà soát mục V; DON_VI: file đơn vị gửi lên',
  dot           TINYINT UNSIGNED NULL COMMENT 'Đợt nộp (file đơn vị)',
  ma_co_so      VARCHAR(20)  NOT NULL COMMENT 'Mã ngắn cơ sở: BM, VD, 108, NDTW, BM_PACS, hoặc STT đơn vị',
  ten_co_so     VARCHAR(500) NOT NULL,
  ten_file      VARCHAR(500) NOT NULL,
  duong_dan     VARCHAR(1000) NOT NULL COMMENT 'Đường dẫn tương đối tính từ thư mục dự án',
  sha256        CHAR(64)     NOT NULL,
  kich_thuoc    BIGINT UNSIGNED NOT NULL,
  nap_luc       DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP,
  ghi_chu       TEXT NULL,
  UNIQUE KEY uq_file (loai, dot, sha256)
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS nguon_sheet (
  id            INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  file_id       INT UNSIGNED NOT NULL,
  thu_tu        SMALLINT UNSIGNED NOT NULL COMMENT 'Thứ tự sheet trong file (1..n)',
  ten_sheet     VARCHAR(255) NOT NULL,
  vai_tro       ENUM('BANG_GIA','GHI_CHU_DOI_CHIEU','TRA_CUU','THAM_KHAO') NOT NULL,
  phu_luc       VARCHAR(10)  NULL COMMENT 'Phụ lục gốc: 01..05',
  muc           VARCHAR(10)  NULL COMMENT 'Mục tương ứng trong file đơn vị: I, II, III, IV, V; PL05 = CĐHA (tham khảo)',
  tieu_de       TEXT NULL,
  dong_tieu_de  INT UNSIGNED NULL COMMENT 'Số dòng Excel chứa tiêu đề cột',
  so_dong_goc   INT UNSIGNED NOT NULL DEFAULT 0 COMMENT 'Số dòng có dữ liệu đã lưu ở du_lieu_goc',
  so_cot        SMALLINT UNSIGNED NULL,
  UNIQUE KEY uq_sheet (file_id, thu_tu),
  CONSTRAINT fk_sheet_file FOREIGN KEY (file_id) REFERENCES nguon_file(id) ON DELETE CASCADE
) ENGINE=InnoDB;

-- Bản sao NGUYÊN TRẠNG mọi dòng có dữ liệu của mọi sheet (lưu trữ đối chứng)
-- o = {"A": {"t": "s|n|b|d", "v": <giá trị>}, ...}
-- Dùng LONGTEXT (không dùng kiểu JSON) vì kiểu JSON của MySQL làm tròn số thực
-- (vd 2024.3400000000001 -> 2024.34). Văn bản JSON được giữ nguyên từng ký tự.
CREATE TABLE IF NOT EXISTS du_lieu_goc (
  id            BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  sheet_id      INT UNSIGNED NOT NULL,
  dong          INT UNSIGNED NOT NULL COMMENT 'Số dòng Excel',
  o             LONGTEXT NOT NULL CHECK (JSON_VALID(o)),
  UNIQUE KEY uq_dong (sheet_id, dong),
  CONSTRAINT fk_goc_sheet FOREIGN KEY (sheet_id) REFERENCES nguon_sheet(id) ON DELETE CASCADE
) ENGINE=InnoDB;

-- ---------------------------------------------------------------------
-- 2. Danh mục giá mẫu (các BV trực thuộc Bộ Y tế)
-- ---------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS mau_gia (
  id              BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  file_id         INT UNSIGNED NOT NULL,
  sheet_id        INT UNSIGNED NOT NULL,
  dong            INT UNSIGNED NOT NULL COMMENT 'Số dòng Excel trong file mẫu',
  ma_co_so        VARCHAR(20)  NOT NULL,
  phu_luc         VARCHAR(10)  NOT NULL,
  muc             VARCHAR(10)  NOT NULL COMMENT 'I, II, III, IV, V, PL05',
  loai_dong       ENUM('DICH_VU','NHOM') NOT NULL COMMENT 'NHOM = dòng tiêu đề nhóm (A, B, I, II, ...)',
  stt             VARCHAR(50)  NULL,
  nhom            TEXT NULL COMMENT 'Tiêu đề nhóm gần nhất phía trên (A/B ...), nguyên văn; mục V: "Tên nhóm kĩ thuật"',
  nhom_ma         VARCHAR(10)  NULL COMMENT 'Ký hiệu nhóm (A, B, I, II, 3, 4...) của tiêu đề nhóm chứa dòng (dòng NHOM: của chính nó)',
  nhom_ma_suy_ra  TINYINT(1)   NOT NULL DEFAULT 0 COMMENT '1 = file mẫu không ghi ký hiệu nhóm, ký hiệu được suy theo thứ tự (A -> B)',
  nhom_dong       INT UNSIGNED NULL COMMENT 'Số dòng Excel của tiêu đề nhóm chứa dòng',
  chuong          VARCHAR(255) NULL COMMENT 'Tên chương theo TT23/2024 – chỉ file BVNDTW PL3 (cột F), nguyên văn',
  ma_dvkt         VARCHAR(100) NULL COMMENT 'Mã DVKT dùng chung = "Mã tương đương" trong file đơn vị (mục V: cột "Mã tương đương")',
  ma_qd7603       VARCHAR(100) NULL COMMENT 'Chỉ file BVNDTW: "Mã tương đương - QĐ 7603" (PL3) / "Mã tương đương" (PL4)',
  ten_dich_vu     TEXT NULL COMMENT 'Phụ lục 01/02: "Danh mục dịch vụ" / "Các loại dịch vụ"',
  ten_tt23        TEXT NULL COMMENT 'Tên dịch vụ kỹ thuật theo Thông tư 23/2024/TT-BYT',
  ten_phe_duyet   TEXT NULL COMMENT 'Tên dịch vụ phê duyệt giá',
  muc_gia_goc     VARCHAR(500) NULL COMMENT 'Mức giá đúng như hiển thị trong file mẫu (vd "61.000")',
  muc_gia         DECIMAL(18,2) NULL COMMENT 'Mức giá dạng số (đồng) – NULL nếu ô giá không phải số',
  ghi_chu         TEXT NULL,
  trang_pdf       VARCHAR(30) NULL,
  trang_in        VARCHAR(30) NULL,
  dong_bang       VARCHAR(30) NULL,
  -- Cột chuẩn hoá phục vụ đối chiếu (bỏ khoảng trắng/xuống dòng trong mã; gộp khoảng trắng trong tên)
  ma_dvkt_chuan       VARCHAR(100) GENERATED ALWAYS AS (REGEXP_REPLACE(ma_dvkt, '[[:space:]]', '')) STORED,
  ten_tt23_chuan      TEXT GENERATED ALWAYS AS (TRIM(REGEXP_REPLACE(ten_tt23, '[[:space:]]+', ' '))) STORED,
  ten_phe_duyet_chuan TEXT GENERATED ALWAYS AS (TRIM(REGEXP_REPLACE(ten_phe_duyet, '[[:space:]]+', ' '))) STORED,
  ten_dich_vu_chuan   TEXT GENERATED ALWAYS AS (TRIM(REGEXP_REPLACE(ten_dich_vu, '[[:space:]]+', ' '))) STORED,
  UNIQUE KEY uq_mau_dong (sheet_id, dong),
  KEY ix_mau_ma (muc, ma_dvkt_chuan),
  KEY ix_mau_ma2 (ma_dvkt_chuan),
  KEY ix_mau_coso (ma_co_so, muc),
  CONSTRAINT fk_mau_file  FOREIGN KEY (file_id)  REFERENCES nguon_file(id)  ON DELETE CASCADE,
  CONSTRAINT fk_mau_sheet FOREIGN KEY (sheet_id) REFERENCES nguon_sheet(id) ON DELETE CASCADE
) ENGINE=InnoDB;

-- Các điểm "cần đối chiếu"/"lỗi" do người trích xuất ghi lại trong file mẫu
CREATE TABLE IF NOT EXISTS mau_ghi_chu (
  id                 BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  file_id            INT UNSIGNED NOT NULL,
  sheet_id           INT UNSIGNED NOT NULL,
  dong               INT UNSIGNED NOT NULL,
  phu_luc            VARCHAR(50) NULL,
  trang_pdf          VARCHAR(30) NULL,
  trang_in           VARCHAR(30) NULL,
  o_excel            VARCHAR(20) NULL,
  stt                VARCHAR(50) NULL,
  loai_ghi_chu       VARCHAR(100) NULL,
  noi_dung           TEXT NULL,
  diem_can_doi_chieu TEXT NULL,
  mau_gia_id         BIGINT UNSIGNED NULL COMMENT 'Dòng mau_gia tương ứng (theo phụ lục + số dòng của ô Excel)',
  UNIQUE KEY uq_gc (sheet_id, dong),
  CONSTRAINT fk_gc_file  FOREIGN KEY (file_id)  REFERENCES nguon_file(id)  ON DELETE CASCADE,
  CONSTRAINT fk_gc_sheet FOREIGN KEY (sheet_id) REFERENCES nguon_sheet(id) ON DELETE CASCADE,
  CONSTRAINT fk_gc_mau   FOREIGN KEY (mau_gia_id) REFERENCES mau_gia(id)  ON DELETE SET NULL
) ENGINE=InnoDB;

-- ---------------------------------------------------------------------
-- 3. Giá đơn vị xây dựng (CHƯA NẠP – dùng cho bước đối chiếu tiếp theo)
-- ---------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS don_vi (
  id            INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  dot           TINYINT UNSIGNED NOT NULL DEFAULT 1 COMMENT 'Đợt nộp: 1, 2, ...',
  so_thu_tu     VARCHAR(10)  NOT NULL COMMENT 'Tiền tố file: 001..163',
  phu_luc_so    VARCHAR(20)  NOT NULL COMMENT 'Phụ lục I, II, ... CLXIII',
  ten_don_vi    VARCHAR(500) NOT NULL,
  file_id       INT UNSIGNED NULL,
  UNIQUE KEY uq_dv (dot, so_thu_tu),
  CONSTRAINT fk_dv_file FOREIGN KEY (file_id) REFERENCES nguon_file(id) ON DELETE SET NULL
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS don_vi_gia (
  id              BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  don_vi_id       INT UNSIGNED NOT NULL,
  sheet_id        INT UNSIGNED NOT NULL,
  dong            INT UNSIGNED NOT NULL,
  muc             VARCHAR(10)  NOT NULL COMMENT 'I..V (và mục khác nếu có)',
  loai_dong       ENUM('DICH_VU','NHOM') NOT NULL,
  stt             VARCHAR(50)  NULL,
  nhom            TEXT NULL,
  nhom_ma         VARCHAR(10)  NULL COMMENT 'Ký hiệu nhóm A/B của tiêu đề nhóm chứa dòng',
  nhom_dong       INT UNSIGNED NULL COMMENT 'Số dòng Excel của tiêu đề nhóm chứa dòng',
  ma_tuong_duong  VARCHAR(100) NULL,
  ten_dich_vu     TEXT NULL,
  ten_tt23        TEXT NULL,
  ten_phe_duyet   TEXT NULL,
  muc_gia_goc     VARCHAR(500) NULL,
  muc_gia         DECIMAL(18,2) NULL,
  ghi_chu         TEXT NULL,
  ma_tuong_duong_chuan VARCHAR(100) GENERATED ALWAYS AS (REGEXP_REPLACE(ma_tuong_duong, '[[:space:]]', '')) STORED,
  UNIQUE KEY uq_dvg (sheet_id, dong),
  KEY ix_dvg_ma (muc, ma_tuong_duong_chuan),
  CONSTRAINT fk_dvg_dv    FOREIGN KEY (don_vi_id) REFERENCES don_vi(id)      ON DELETE CASCADE,
  CONSTRAINT fk_dvg_sheet FOREIGN KEY (sheet_id)  REFERENCES nguon_sheet(id) ON DELETE CASCADE
) ENGINE=InnoDB;

-- Tiêu đề các mục (I. ..., II. ...) trong file đơn vị, nguyên văn
CREATE TABLE IF NOT EXISTS don_vi_muc (
  id          INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  don_vi_id   INT UNSIGNED NOT NULL,
  sheet_id    INT UNSIGNED NOT NULL,
  dong        INT UNSIGNED NOT NULL,
  muc         VARCHAR(10)  NOT NULL,
  tieu_de     TEXT NOT NULL,
  UNIQUE KEY uq_dvm (sheet_id, dong),
  CONSTRAINT fk_dvm_dv    FOREIGN KEY (don_vi_id) REFERENCES don_vi(id)      ON DELETE CASCADE,
  CONSTRAINT fk_dvm_sheet FOREIGN KEY (sheet_id)  REFERENCES nguon_sheet(id) ON DELETE CASCADE
) ENGINE=InnoDB;

-- ---------------------------------------------------------------------
-- 4. View tra cứu
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW v_mau_dich_vu AS
SELECT m.id, m.ma_co_so, f.ten_co_so, m.phu_luc, m.muc, m.stt, m.nhom,
       m.ma_dvkt, m.ma_qd7603, m.ten_dich_vu, m.ten_tt23, m.ten_phe_duyet,
       m.muc_gia_goc, m.muc_gia, m.ghi_chu, s.ten_sheet, m.dong, m.trang_pdf
FROM mau_gia m
JOIN nguon_file f  ON f.id = m.file_id
JOIN nguon_sheet s ON s.id = m.sheet_id
WHERE m.loai_dong = 'DICH_VU';

-- Tổng hợp giá mẫu theo mã (mục III, IV, V, PL05): số nguồn, giá thấp nhất / cao nhất
CREATE OR REPLACE VIEW v_mau_gia_theo_ma AS
SELECT m.muc, m.ma_dvkt_chuan,
       COUNT(*)                          AS so_dong,
       COUNT(DISTINCT m.ma_co_so)        AS so_co_so,
       MIN(m.muc_gia)                    AS gia_thap_nhat,
       MAX(m.muc_gia)                    AS gia_cao_nhat,
       COUNT(DISTINCT m.muc_gia)         AS so_muc_gia_khac_nhau,
       GROUP_CONCAT(DISTINCT CONCAT(m.ma_co_so, ':', COALESCE(m.muc_gia_goc, 'NULL'))
                    ORDER BY m.ma_co_so SEPARATOR ' | ') AS chi_tiet
FROM mau_gia m
WHERE m.loai_dong = 'DICH_VU' AND m.ma_dvkt_chuan IS NOT NULL AND m.ma_dvkt_chuan <> ''
GROUP BY m.muc, m.ma_dvkt_chuan;
