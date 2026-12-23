-- Kết quả đối chiếu giá đơn vị xây dựng theo QUY TẮC DÒ GIÁ MỚI (mỗi mục một nguồn mẫu riêng).
-- Bảng này được doi_chieu.py tạo lại mỗi lần chạy; file này chỉ để khởi tạo CSDL mới.
CREATE TABLE IF NOT EXISTS doi_chieu (
  id              BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  don_vi_gia_id   BIGINT UNSIGNED NOT NULL,
  don_vi_id       INT UNSIGNED NOT NULL,
  muc             VARCHAR(10) NOT NULL,
  loai_don_vi     ENUM('CO_SO','TRAM') NOT NULL COMMENT 'TRAM = trạm y tế (trần 70%); CO_SO = bệnh viện, TTYT, phòng khám',
  ket_qua         ENUM('KHOP',               -- mã + tên khớp nguồn của Bộ (giá các BV thuộc Bộ đã nạp)
                       'KHOP_NQ22',          -- không có ở nguồn Bộ, khớp Nghị quyết 22
                       'SAI_TEN_TT23',
                       'SAI_TEN_PHE_DUYET',
                       'SAI_CA_HAI_TEN',
                       'SAI_TEN',            -- mục I, II (một cột tên)
                       'MA_KHONG_CO',        -- mã không có ở nguồn Bộ lẫn NQ22
                       'THIEU_MA',           -- để trống mã nhưng tên có trong nguồn kèm mã
                       'KHONG_CO_TRONG_MAU', -- không mã, tên không có ở nguồn nào
                       'DONG_NHOM'           -- dòng tiêu đề nhóm (vd "Ngày giường bệnh Nội khoa:") – không xét
                      ) NOT NULL,
  nguon_khop      VARCHAR(255) NULL COMMENT 'Nguồn và dòng mẫu đã khớp',
  bo_sung_hop_le  VARCHAR(255) NULL COMMENT 'Phần ghi thêm được chấp nhận theo quy tắc ([không in phim], tên phòng khám...)',
  mau_gia_id      BIGINT UNSIGNED NULL,
  nq22_gia_id     BIGINT UNSIGNED NULL,
  gia_don_vi      DECIMAL(18,2) NULL,
  gia_tran_goc    DECIMAL(18,2) NULL COMMENT 'Giá trần của Bộ (cao nhất các BV thuộc Bộ) hoặc giá cao nhất NQ22',
  co_so_tran      ENUM('BYT','BYT_70','NQ22_4') NULL COMMENT 'BYT: trần Bộ; BYT_70: 70% trần Bộ (trạm); NQ22_4: giá cao nhất NQ22 + 4%',
  gia_tran        DECIMAL(18,2) NULL COMMENT 'Mức không được vượt',
  chenh_lech      DECIMAL(18,2) NULL COMMENT 'gia_don_vi - gia_tran',
  ket_qua_gia     ENUM('KHONG_VUOT','LAM_TRON','VUOT','KHONG_XAC_DINH','KHONG_CO_GIA') NOT NULL
                  COMMENT 'LAM_TRON: trạm vượt < 100đ (chấp nhận); KHONG_XAC_DINH: không có trần; KHONG_CO_GIA: đơn vị không ghi giá số',
  trung_lap       TINYINT(1) NOT NULL DEFAULT 0 COMMENT 'Dịch vụ ghi trùng trong cùng mục của đơn vị',
  co_loi          TINYINT(1) NOT NULL DEFAULT 0 COMMENT 'Sai danh mục, vượt giá hoặc trùng',
  chi_tiet        TEXT NULL,
  UNIQUE KEY uq_dc (don_vi_gia_id),
  KEY ix_dc_dv (don_vi_id, muc, ket_qua),
  KEY ix_dc_loi (co_loi),
  CONSTRAINT fk_dc_dvg FOREIGN KEY (don_vi_gia_id) REFERENCES don_vi_gia(id) ON DELETE CASCADE,
  CONSTRAINT fk_dc_dv  FOREIGN KEY (don_vi_id)     REFERENCES don_vi(id)     ON DELETE CASCADE,
  CONSTRAINT fk_dc_mau FOREIGN KEY (mau_gia_id)    REFERENCES mau_gia(id)    ON DELETE SET NULL,
  CONSTRAINT fk_dc_nq  FOREIGN KEY (nq22_gia_id)   REFERENCES nq22_gia(id)   ON DELETE SET NULL
) ENGINE=InnoDB;
