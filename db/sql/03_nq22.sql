-- =====================================================================
-- Nghị quyết 22 (HĐND tỉnh): giá dịch vụ của từng đơn vị trong tỉnh – nguồn mẫu dự phòng.
-- Bản gốc từng ô (kể cả cột ẩn, công thức, ô lỗi) nằm ở du_lieu_goc; thuộc tính sheet
-- (cột ẩn, vùng gộp ô, tiêu đề) ở nguon_sheet.thuoc_tinh.
-- =====================================================================
ALTER TABLE nguon_file MODIFY loai ENUM('MAU_III_IV','MAU_V','DON_VI','MAU_NQ22') NOT NULL;

SET @c := (SELECT COUNT(*) FROM information_schema.columns
           WHERE table_schema = DATABASE() AND table_name = 'nguon_sheet' AND column_name = 'thuoc_tinh');
SET @s := IF(@c = 0, 'ALTER TABLE nguon_sheet ADD COLUMN thuoc_tinh LONGTEXT NULL CHECK (thuoc_tinh IS NULL OR JSON_VALID(thuoc_tinh)) COMMENT ''JSON: cột ẩn, vùng gộp ô, tiêu đề đơn vị áp dụng''', 'SELECT 1');
PREPARE st FROM @s; EXECUTE st; DEALLOCATE PREPARE st;

-- Các mục (I., II., ...) của từng phụ lục NQ22
CREATE TABLE IF NOT EXISTS nq22_muc (
  id             INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  file_id        INT UNSIGNED NOT NULL,
  sheet_id       INT UNSIGNED NOT NULL,
  phu_luc        VARCHAR(20)  NOT NULL COMMENT 'Tên sheet: PL I .. PL XLIV',
  dong           INT UNSIGNED NOT NULL COMMENT 'Dòng tiêu đề mục',
  so_muc         VARCHAR(10)  NOT NULL COMMENT 'Số La Mã như trong file',
  tieu_de        TEXT NOT NULL COMMENT 'Tiêu đề mục (bỏ xuống dòng / khoảng trắng thừa)',
  loai_muc       ENUM('KHAM','GIUONG','DVKT','VO_CAM','DVKT_TRAM','VO_CAM_TRAM','KHAC') NOT NULL
                 COMMENT 'Phân loại theo nội dung tiêu đề (số La Mã không cố định nghĩa giữa các phụ lục)',
  so_dv_khai     INT UNSIGNED NULL COMMENT 'Số dịch vụ ghi trong tiêu đề "(n dịch vụ)"',
  dong_tieu_de_cot INT UNSIGNED NULL COMMENT 'Dòng tiêu đề cột (STT ...)',
  cot            TEXT NULL COMMENT 'JSON: trường -> cột Excel đang hiển thị được dùng',
  UNIQUE KEY uq_nq22_muc (sheet_id, dong),
  CONSTRAINT fk_nqm_file  FOREIGN KEY (file_id)  REFERENCES nguon_file(id)  ON DELETE CASCADE,
  CONSTRAINT fk_nqm_sheet FOREIGN KEY (sheet_id) REFERENCES nguon_sheet(id) ON DELETE CASCADE
) ENGINE=InnoDB;

CREATE TABLE IF NOT EXISTS nq22_gia (
  id              BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  file_id         INT UNSIGNED NOT NULL,
  sheet_id        INT UNSIGNED NOT NULL,
  muc_id          INT UNSIGNED NOT NULL,
  dong            INT UNSIGNED NOT NULL,
  phu_luc         VARCHAR(20)  NOT NULL,
  don_vi_ap_dung  VARCHAR(500) NULL COMMENT 'Đơn vị trong tiêu đề phụ lục',
  so_muc          VARCHAR(10)  NOT NULL,
  loai_muc        VARCHAR(20)  NOT NULL,
  loai_dong       ENUM('DICH_VU','NHOM','GHI_CHU') NOT NULL,
  stt             VARCHAR(50)  NULL,
  nhom_ma         VARCHAR(10)  NULL,
  nhom            TEXT NULL,
  nhom_dong       INT UNSIGNED NULL,
  ma_tuong_duong  VARCHAR(100) NULL,
  ten_dich_vu     TEXT NULL COMMENT 'Mục khám / giường: "Danh mục dịch vụ"',
  ten_tt23        TEXT NULL,
  ten_phe_duyet   TEXT NULL,
  gia_cot         VARCHAR(5)   NULL COMMENT 'Cột giá hiển thị đã lấy',
  muc_gia_goc     VARCHAR(500) NULL,
  muc_gia         DECIMAL(18,2) NULL,
  loi_o           VARCHAR(20)  NULL COMMENT 'Ô giá lỗi trong file (#N/A, #REF!...) – giữ nguyên',
  gia2_cot        VARCHAR(5)   NULL,
  gia2_nhan       VARCHAR(255) NULL COMMENT 'Nhãn cột giá thứ hai (vd "Mức giá Phòng khám đa khoa khu vực")',
  muc_gia2_goc    VARCHAR(500) NULL,
  muc_gia2        DECIMAL(18,2) NULL,
  ghi_chu         TEXT NULL,
  ma_chuan        VARCHAR(100) GENERATED ALWAYS AS (REGEXP_REPLACE(ma_tuong_duong, '[[:space:]]', '')) STORED,
  ma_suy_ra       VARCHAR(100) NULL COMMENT 'Mã khôi phục khi file lưu mã dạng số (vd 103030001 -> 01.0303.0001); dùng để đối chiếu',
  UNIQUE KEY uq_nq22 (sheet_id, dong),
  KEY ix_nq22_ma (ma_chuan),
  KEY ix_nq22_loai (loai_muc),
  CONSTRAINT fk_nq_file  FOREIGN KEY (file_id)  REFERENCES nguon_file(id)  ON DELETE CASCADE,
  CONSTRAINT fk_nq_sheet FOREIGN KEY (sheet_id) REFERENCES nguon_sheet(id) ON DELETE CASCADE,
  CONSTRAINT fk_nq_muc   FOREIGN KEY (muc_id)   REFERENCES nq22_muc(id)    ON DELETE CASCADE
) ENGINE=InnoDB;
