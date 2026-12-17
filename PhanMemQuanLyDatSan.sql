--PHẦN MỀM QUẢN LÝ LỊCH ĐẶT SÂN, VẬN HÀNH & KINH DOANH NỘI BỘ
-- CỤM SÂN BÓNG ĐÁ CỎ NHÂN TẠO THÀNH CÔNG (03 SÂN 7 NGƯỜI)
-- File 3/3
-- Nội dung : 08 Views, 08 Functions, 16 Stored Procedures và 12 Triggers
--            triển khai đầy đủ 09 Quy tắc nghiệp vụ (QT01-QT09), công thức
--            tính doanh thu/công suất (G_SD, T_LD) và 12 Use Cases (UC-01..UC-12).
-- Thứ tự chạy: Chạy sau 01_cau_truc_csdl.sql và 02_du_lieu_mau.sql

USE quan_ly_san_bong_thanh_cong;

-- Dọn dẹp đối tượng cũ nếu chạy lại file
DROP VIEW IF EXISTS vw_so_do_lich_san;
DROP VIEW IF EXISTS vw_tong_hop_don_dat_san;
DROP VIEW IF EXISTS vw_doanh_thu_va_lap_day_theo_ngay;
DROP VIEW IF EXISTS vw_doanh_thu_theo_san_khung_gio;
DROP VIEW IF EXISTS vw_canh_bao_ton_kho;
DROP VIEW IF EXISTS vw_don_cho_coc_qua_han;
DROP VIEW IF EXISTS vw_nhat_ky_kiem_soat_that_thoat;
DROP VIEW IF EXISTS vw_doi_soat_ban_giao_ca;

DROP FUNCTION IF EXISTS fn_lay_tham_so_so;
DROP FUNCTION IF EXISTS fn_lay_tham_so_gio;
DROP FUNCTION IF EXISTS fn_tinh_tien_san;
DROP FUNCTION IF EXISTS fn_tinh_giam_gia;
DROP FUNCTION IF EXISTS fn_tinh_coc_toi_thieu;
DROP FUNCTION IF EXISTS fn_tinh_tien_hoan_coc;
DROP FUNCTION IF EXISTS fn_kiem_tra_san_trong;
DROP FUNCTION IF EXISTS fn_ty_le_lap_day_ngay;

DROP PROCEDURE IF EXISTS sp_dang_nhap;
DROP PROCEDURE IF EXISTS sp_cau_hinh_bang_gia;
DROP PROCEDURE IF EXISTS sp_dat_san_le;
DROP PROCEDURE IF EXISTS sp_dat_lich_co_dinh_thang;
DROP PROCEDURE IF EXISTS sp_doi_san_hoac_gio;
DROP PROCEDURE IF EXISTS sp_huy_don_dat_san;
DROP PROCEDURE IF EXISTS sp_giai_phong_don_qua_han_coc;
DROP PROCEDURE IF EXISTS sp_bat_dau_tran_dau;
DROP PROCEDURE IF EXISTS sp_xac_nhan_thanh_toan;
DROP PROCEDURE IF EXISTS sp_them_dich_vu_don;
DROP PROCEDURE IF EXISTS sp_kiem_dem_tra_do;
DROP PROCEDURE IF EXISTS sp_nhap_kho_dich_vu;
DROP PROCEDURE IF EXISTS sp_ghi_nhan_bao_tri_su_co;
DROP PROCEDURE IF EXISTS sp_lap_phieu_ban_giao_ca;
DROP PROCEDURE IF EXISTS sp_bao_cao_doanh_thu_cong_suat;
DROP PROCEDURE IF EXISTS sp_tra_cuu_nhat_ky;

DROP TRIGGER IF EXISTS trg_dondatsan_before_insert;
DROP TRIGGER IF EXISTS trg_dondatsan_before_update;
DROP TRIGGER IF EXISTS trg_chitietdichvu_before_insert;
DROP TRIGGER IF EXISTS trg_chitietdichvu_after_insert;
DROP TRIGGER IF EXISTS trg_chitietdichvu_after_update;
DROP TRIGGER IF EXISTS trg_chitietdichvu_after_delete;
DROP TRIGGER IF EXISTS trg_thanhtoan_before_insert;
DROP TRIGGER IF EXISTS trg_thanhtoan_after_insert;
DROP TRIGGER IF EXISTS trg_thanhtoan_before_update;
DROP TRIGGER IF EXISTS trg_thanhtoan_before_delete;
DROP TRIGGER IF EXISTS trg_nhatky_before_update;
DROP TRIGGER IF EXISTS trg_nhatky_before_delete;

-- ============================================================================
-- PHẦN 1: FUNCTIONS (HÀM ĐỌC THAM SỐ & TÍNH TOÁN NGHIỆP VỤ)
-- ============================================================================
DELIMITER //

CREATE FUNCTION fn_lay_tham_so_so(
    p_ma_quy_tac VARCHAR(50),
    p_mac_dinh   DECIMAL(12,2)
) RETURNS DECIMAL(12,2)
READS SQL DATA
BEGIN
    DECLARE v_val DECIMAL(12,2);
    SELECT CAST(gia_tri AS DECIMAL(12,2))
      INTO v_val
      FROM CauHinhQuyTac
     WHERE ma_quy_tac = p_ma_quy_tac
       AND ngay_hieu_luc <= CURDATE()
     LIMIT 1;
    RETURN COALESCE(v_val, p_mac_dinh);
END //

CREATE FUNCTION fn_lay_tham_so_gio(
    p_ma_quy_tac VARCHAR(50),
    p_mac_dinh   TIME
) RETURNS TIME
READS SQL DATA
BEGIN
    DECLARE v_val TIME;
    SELECT CAST(gia_tri AS TIME)
      INTO v_val
      FROM CauHinhQuyTac
     WHERE ma_quy_tac = p_ma_quy_tac
       AND ngay_hieu_luc <= CURDATE()
     LIMIT 1;
    RETURN COALESCE(v_val, p_mac_dinh);
END //

-- Tính tiền thuê sân theo các bước nhảy 30 phút dựa vào BangGia tại ngày đá
CREATE FUNCTION fn_tinh_tien_san(
    p_gio_bat_dau TIME,
    p_gio_ket_thuc TIME,
    p_ngay_da DATE
) RETURNS DECIMAL(12,0)
READS SQL DATA
BEGIN
    DECLARE v_cur          TIME;
    DECLARE v_next         TIME;
    DECLARE v_tong         DECIMAL(12,2) DEFAULT 0;
    DECLARE v_don_gia      DECIMAL(12,0);
    DECLARE v_chuan_phut   INT;
    DECLARE v_loai_ngay    VARCHAR(20);

    IF p_gio_bat_dau IS NULL OR p_gio_ket_thuc IS NULL OR p_gio_bat_dau >= p_gio_ket_thuc THEN
        RETURN 0;
    END IF;

    -- DAYOFWEEK: 1 = Chủ Nhật, 7 = Thứ Bảy
    SET v_loai_ngay = IF(DAYOFWEEK(p_ngay_da) IN (1, 7), 'CUOI_TUAN', 'NGAY_THUONG');
    SET v_cur = p_gio_bat_dau;

    WHILE v_cur < p_gio_ket_thuc DO
        SET v_next = ADDTIME(v_cur, '00:30:00');
        IF v_next > p_gio_ket_thuc THEN
            SET v_next = p_gio_ket_thuc;
        END IF;

        SET v_don_gia = NULL;
        SET v_chuan_phut = 90;

        SELECT bg.don_gia, bg.thoi_luong_chuan_phut
          INTO v_don_gia, v_chuan_phut
          FROM BangGia bg
         WHERE bg.trang_thai = TRUE
           AND bg.ngay_hieu_luc <= p_ngay_da
           AND bg.loai_ngay IN (v_loai_ngay, 'TAT_CA')
           AND bg.gio_bat_dau <= v_cur
           AND bg.gio_ket_thuc >= v_next
         ORDER BY (bg.loai_ngay = 'TAT_CA') ASC, bg.ngay_hieu_luc DESC, bg.ma_gia DESC
         LIMIT 1;

        IF v_don_gia IS NOT NULL AND v_chuan_phut > 0 THEN
            SET v_tong = v_tong + (v_don_gia * (TIME_TO_SEC(TIMEDIFF(v_next, v_cur)) / 60.0) / v_chuan_phut);
        END IF;

        SET v_cur = v_next;
    END WHILE;

    RETURN ROUND(v_tong, 0);
END //

-- Tính chiết khấu / giảm giá: Cố định tháng (10%) hoặc Sinh viên khung trưa - chiều (20%)
CREATE FUNCTION fn_tinh_giam_gia(
    p_gio_bat_dau TIME,
    p_gio_ket_thuc TIME,
    p_loai_dat     VARCHAR(20),
    p_la_sinh_vien BOOLEAN,
    p_tien_san     DECIMAL(12,0)
) RETURNS DECIMAL(12,0)
READS SQL DATA
BEGIN
    DECLARE v_pct_cd DECIMAL(12,2);
    DECLARE v_pct_sv DECIMAL(12,2);

    IF p_tien_san <= 0 THEN
        RETURN 0;
    END IF;

    IF p_loai_dat = 'CO_DINH_THANG' THEN
        SET v_pct_cd = fn_lay_tham_so_so('GIAM_GIA_CO_DINH_THANG_PCT', 10);
        RETURN ROUND(p_tien_san * v_pct_cd / 100.0, 0);
    END IF;

    IF p_la_sinh_vien = TRUE AND p_gio_bat_dau >= '11:30:00' AND p_gio_ket_thuc <= '16:30:00' THEN
        SET v_pct_sv = fn_lay_tham_so_so('GIAM_GIA_SINH_VIEN_TRUA_PCT', 20);
        RETURN ROUND(p_tien_san * v_pct_sv / 100.0, 0);
    END IF;

    RETURN 0;
END //

-- Tính mức tiền cọc tối thiểu theo khung giờ & quy tắc (Mục 2)
CREATE FUNCTION fn_tinh_coc_toi_thieu(
    p_ngay_da     DATE,
    p_gio_bat_dau TIME,
    p_gio_ket_thuc TIME,
    p_tien_san    DECIMAL(12,0),
    p_giam_gia    DECIMAL(12,0)
) RETURNS DECIMAL(12,0)
READS SQL DATA
BEGIN
    DECLARE v_coc_khung DECIMAL(12,0) DEFAULT 0;
    DECLARE v_ty_le_coc DECIMAL(12,2);
    DECLARE v_sau_giam  DECIMAL(12,0);

    SET v_sau_giam = GREATEST(0, COALESCE(p_tien_san, 0) - COALESCE(p_giam_gia, 0));
    SET v_ty_le_coc = fn_lay_tham_so_so('TY_LE_COC_MAC_DINH_PCT', 50);

    SELECT COALESCE(MAX(bg.coc_toi_thieu), 0)
      INTO v_coc_khung
      FROM BangGia bg
     WHERE bg.trang_thai = TRUE
       AND bg.ngay_hieu_luc <= p_ngay_da
       AND bg.gio_bat_dau < p_gio_ket_thuc
       AND bg.gio_ket_thuc > p_gio_bat_dau;

    RETURN GREATEST(v_coc_khung, ROUND(v_sau_giam * v_ty_le_coc / 100.0, 0));
END //

-- Tính số tiền cọc được hoàn lại khi hủy đơn theo QT04 & QT05
CREATE FUNCTION fn_tinh_tien_hoan_coc(
    p_ma_don            VARCHAR(25),
    p_thoi_diem_huy     DATETIME,
    p_bat_kha_khang     BOOLEAN
) RETURNS DECIMAL(12,0)
READS SQL DATA
BEGIN
    DECLARE v_da_coc       DECIMAL(12,0) DEFAULT 0;
    DECLARE v_gio_da       DATETIME;
    DECLARE v_so_gio_truoc DECIMAL(10,2);
    DECLARE v_moc_100      DECIMAL(12,2);
    DECLARE v_moc_50       DECIMAL(12,2);

    SELECT d.da_coc, TIMESTAMP(d.ngay_da, d.gio_bat_dau)
      INTO v_da_coc, v_gio_da
      FROM DonDatSan d
     WHERE d.ma_don = p_ma_don;

    IF v_da_coc IS NULL OR v_da_coc <= 0 THEN
        RETURN 0;
    END IF;

    -- QT05: Mưa ngập sân, sấm sét, mất điện/hỏng đèn -> hoàn 100% cọc
    IF p_bat_kha_khang = TRUE THEN
        RETURN v_da_coc;
    END IF;

    SET v_moc_100 = fn_lay_tham_so_so('HUY_HOAN_100_GIO', 12);
    SET v_moc_50  = fn_lay_tham_so_so('HUY_BAO_LUU_50_GIO', 4);
    SET v_so_gio_truoc = TIMESTAMPDIFF(MINUTE, p_thoi_diem_huy, v_gio_da) / 60.0;

    IF v_so_gio_truoc >= v_moc_100 THEN
        RETURN v_da_coc;
    ELSEIF v_so_gio_truoc >= v_moc_50 THEN
        RETURN ROUND(v_da_coc * 0.5, 0);
    END IF;

    RETURN 0;
END //

-- Kiểm tra sân còn trống tuyệt đối (không trùng đơn hoạt động, không vướng bảo trì/sự cố)
CREATE FUNCTION fn_kiem_tra_san_trong(
    p_ma_san        INT,
    p_ngay_da       DATE,
    p_gio_bat_dau   TIME,
    p_gio_ket_thuc  TIME,
    p_ma_don_bo_qua VARCHAR(25)
) RETURNS BOOLEAN
READS SQL DATA
BEGIN
    DECLARE v_tt_san    VARCHAR(20);
    DECLARE v_trung_don INT DEFAULT 0;
    DECLARE v_trung_bt  INT DEFAULT 0;
    DECLARE v_tu_dt     DATETIME;
    DECLARE v_den_dt    DATETIME;

    SELECT trang_thai INTO v_tt_san FROM SanBong WHERE ma_san = p_ma_san;
    IF v_tt_san IS NULL OR v_tt_san <> 'HOAT_DONG' THEN
        RETURN FALSE;
    END IF;

    SELECT COUNT(*)
      INTO v_trung_don
      FROM DonDatSan d
     WHERE d.ma_san = p_ma_san
       AND d.ngay_da = p_ngay_da
       AND (p_ma_don_bo_qua IS NULL OR d.ma_don <> p_ma_don_bo_qua)
       AND d.trang_thai NOT IN ('DA_HUY', 'KHONG_DEN')
       AND NOT (d.trang_thai = 'CHO_COC_GIU_CHO' AND d.han_giu_cho IS NOT NULL AND d.han_giu_cho < NOW())
       AND d.gio_bat_dau < p_gio_ket_thuc
       AND d.gio_ket_thuc > p_gio_bat_dau;

    IF v_trung_don > 0 THEN
        RETURN FALSE;
    END IF;

    SET v_tu_dt  = TIMESTAMP(p_ngay_da, p_gio_bat_dau);
    SET v_den_dt = TIMESTAMP(p_ngay_da, p_gio_ket_thuc);

    SELECT COUNT(*)
      INTO v_trung_bt
      FROM BaoTriSuCo b
     WHERE b.ma_san = p_ma_san
       AND b.trang_thai IN ('CHO_XU_LY', 'DANG_XU_LY')
       AND b.tu_thoi_diem < v_den_dt
       AND b.den_thoi_diem > v_tu_dt;

    IF v_trung_bt > 0 THEN
        RETURN FALSE;
    END IF;

    RETURN TRUE;
END //

-- Tính tỷ lệ lấp đầy cụm 03 sân theo ngày: T_LD (%) = (Tổng G_SD / 52.5 giờ) * 100
CREATE FUNCTION fn_ty_le_lap_day_ngay(
    p_ngay DATE
) RETURNS DECIMAL(5,2)
READS SQL DATA
BEGIN
    DECLARE v_gio_sd    DECIMAL(10,2) DEFAULT 0;
    DECLARE v_cong_suat DECIMAL(10,2);

    SET v_cong_suat = fn_lay_tham_so_so('CONG_SUAT_KHA_DUNG_GIO_NGAY', 52.5);

    SELECT COALESCE(SUM(TIME_TO_SEC(TIMEDIFF(gio_ket_thuc, gio_bat_dau)) / 3600.0), 0)
      INTO v_gio_sd
      FROM DonDatSan
     WHERE ngay_da = p_ngay
       AND trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH');

    IF v_cong_suat <= 0 THEN
        RETURN 0;
    END IF;

    RETURN ROUND((v_gio_sd / v_cong_suat) * 100.0, 2);
END //

DELIMITER ;

-- ============================================================================
-- PHẦN 2: VIEWS (TRUY VẤN TIMELINE SÂN, TỒN KHO, CHỐT CA, BÁO CÁO, NHẬT KÝ)
-- ============================================================================

-- 1. Sơ đồ lịch sân trực quan 7 trạng thái (UC-03, F03)
CREATE VIEW vw_so_do_lich_san AS
SELECT
    'DAT_SAN' AS nguon_du_lieu,
    d.ma_don AS ma_su_kien,
    d.ma_san,
    s.ten_san,
    d.ngay_da,
    d.gio_bat_dau,
    d.gio_ket_thuc,
    ROUND(TIME_TO_SEC(TIMEDIFF(d.gio_ket_thuc, d.gio_bat_dau)) / 3600.0, 2) AS gio_su_dung,
    d.ten_doi_khach AS tieu_de,
    d.sdt_lien_he,
    d.loai_dat AS phan_loai,
    d.ma_chuoi_co_dinh,
    d.trang_thai,
    CASE d.trang_thai
        WHEN 'CHO_COC_GIU_CHO' THEN 'Vàng - Chờ cọc / Giữ chỗ'
        WHEN 'DA_XAC_NHAN'     THEN 'Xanh dương - Đã xác nhận'
        WHEN 'DANG_THI_DAU'    THEN 'Xanh lá - Đang thi đấu'
        WHEN 'HOAN_THANH'      THEN 'Xám đậm - Hoàn thành'
        WHEN 'DA_HUY'          THEN 'Đỏ nhạt - Đã hủy'
        WHEN 'KHONG_DEN'       THEN 'Cam - Không đến (No-show)'
        WHEN 'BAO_TRI'         THEN 'Đỏ sẫm - Bảo trì / Sự cố'
    END AS nhan_mau_trang_thai,
    d.tong_tien,
    d.da_coc,
    d.con_lai,
    d.han_giu_cho,
    CASE
        WHEN d.trang_thai = 'CHO_COC_GIU_CHO' AND d.han_giu_cho IS NOT NULL AND d.han_giu_cho < NOW()
        THEN TRUE ELSE FALSE
    END AS qua_han_giu_cho,
    nd.ho_ten AS nguoi_phu_trach,
    d.ghi_chu
FROM DonDatSan d
JOIN SanBong s   ON s.ma_san = d.ma_san
JOIN NguoiDung nd ON nd.ma_nd = d.nguoi_tao

UNION ALL

SELECT
    'BAO_TRI_SU_CO' AS nguon_du_lieu,
    CONCAT('BT-', b.ma_phieu) AS ma_su_kien,
    b.ma_san,
    s.ten_san,
    DATE(b.tu_thoi_diem) AS ngay_da,
    TIME(b.tu_thoi_diem) AS gio_bat_dau,
    TIME(b.den_thoi_diem) AS gio_ket_thuc,
    ROUND(TIMESTAMPDIFF(MINUTE, b.tu_thoi_diem, b.den_thoi_diem) / 60.0, 2) AS gio_su_dung,
    CONCAT('Khóa sân: ', b.loai_su_co) AS tieu_de,
    NULL AS sdt_lien_he,
    b.loai_su_co AS phan_loai,
    NULL AS ma_chuoi_co_dinh,
    'BAO_TRI' AS trang_thai,
    'Đỏ sẫm - Bảo trì / Sự cố' AS nhan_mau_trang_thai,
    b.chi_phi AS tong_tien,
    0 AS da_coc,
    0 AS con_lai,
    NULL AS han_giu_cho,
    FALSE AS qua_han_giu_cho,
    nd.ho_ten AS nguoi_phu_trach,
    b.mo_ta AS ghi_chu
FROM BaoTriSuCo b
JOIN SanBong s   ON s.ma_san = b.ma_san
JOIN NguoiDung nd ON nd.ma_nd = b.nguoi_tao
WHERE b.trang_thai IN ('CHO_XU_LY', 'DANG_XU_LY', 'HOAN_THANH');

-- 2. Tổng hợp chi tiết đơn đặt sân kèm công nợ & trạng thái trả đồ
CREATE VIEW vw_tong_hop_don_dat_san AS
SELECT
    d.ma_don,
    s.ten_san,
    COALESCE(bg.ten_khung_gio, 'Linh hoạt theo giờ') AS khung_gia_chinh,
    d.ten_doi_khach,
    d.sdt_lien_he,
    d.loai_dat,
    d.ma_chuoi_co_dinh,
    d.ngay_da,
    d.gio_bat_dau,
    d.gio_ket_thuc,
    ROUND(TIME_TO_SEC(TIMEDIFF(d.gio_ket_thuc, d.gio_bat_dau)) / 60.0, 0) AS thoi_luong_phut,
    d.la_sinh_vien,
    d.tien_san,
    d.giam_gia,
    d.tien_dich_vu,
    COALESCE(ct.tong_tien_den_bu, 0) AS tien_den_bu_dung_cu,
    d.tong_tien,
    d.da_coc,
    d.con_lai,
    d.trang_thai,
    COALESCE(ct.so_dong_dich_vu, 0) AS so_dong_dich_vu,
    COALESCE(ct.so_dung_cu_chua_tra, 0) AS so_dung_cu_chua_tra,
    nd.ho_ten AS nhan_vien_tao,
    d.thoi_diem_tao,
    d.ghi_chu
FROM DonDatSan d
JOIN SanBong s    ON s.ma_san = d.ma_san
LEFT JOIN BangGia bg ON bg.ma_gia = d.ma_gia
JOIN NguoiDung nd ON nd.ma_nd = d.nguoi_tao
LEFT JOIN (
    SELECT
        ma_don,
        COUNT(*) AS so_dong_dich_vu,
        SUM(tien_den_bu) AS tong_tien_den_bu,
        SUM(CASE WHEN trang_thai_tra_do = 'CHUA_TRA' THEN 1 ELSE 0 END) AS so_dung_cu_chua_tra
    FROM ChiTietDichVu
    GROUP BY ma_don
) ct ON ct.ma_don = d.ma_don;

-- 3. Báo cáo doanh thu & tỷ lệ lấp đầy theo ngày (UC-11, F11)
CREATE VIEW vw_doanh_thu_va_lap_day_theo_ngay AS
SELECT
    ngay_bao_cao.ngay,
    COALESCE(don_agg.so_luot_thi_dau, 0) AS so_luot_thi_dau,
    COALESCE(don_agg.so_luot_khong_den, 0) AS so_luot_khong_den,
    COALESCE(don_agg.so_luot_da_huy, 0) AS so_luot_da_huy,
    COALESCE(don_agg.doanh_thu_tien_san, 0) AS doanh_thu_tien_san,
    COALESCE(don_agg.doanh_thu_dich_vu, 0) AS doanh_thu_dich_vu,
    COALESCE(don_agg.doanh_thu_giu_coc, 0) AS doanh_thu_giu_coc,
    COALESCE(don_agg.doanh_thu_tien_san, 0)
      + COALESCE(don_agg.doanh_thu_dich_vu, 0)
      + COALESCE(don_agg.doanh_thu_giu_coc, 0) AS tong_doanh_thu_don,
    COALESCE(tt_agg.thuc_thu_tien_mat, 0) AS thuc_thu_tien_mat,
    COALESCE(tt_agg.thuc_thu_chuyen_khoan, 0) AS thuc_thu_chuyen_khoan,
    COALESCE(tt_agg.tong_hoan_coc, 0) AS tong_hoan_coc,
    COALESCE(don_agg.tong_gio_su_dung, 0.00) AS tong_gio_su_dung_G_SD,
    COALESCE(cs.cong_suat_ngay, 52.50) AS cong_suat_kha_dung_gio,
    ROUND((COALESCE(don_agg.tong_gio_su_dung, 0.00) / COALESCE(cs.cong_suat_ngay, 52.50)) * 100.0, 2) AS ty_le_lap_day_T_LD_pct
FROM (
    SELECT ngay_da AS ngay FROM DonDatSan
    UNION
    SELECT DATE(thoi_diem) AS ngay FROM ThanhToan
) ngay_bao_cao
LEFT JOIN (
    SELECT
        ngay_da AS ngay,
        SUM(CASE WHEN trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN 1 ELSE 0 END) AS so_luot_thi_dau,
        SUM(CASE WHEN trang_thai = 'KHONG_DEN' THEN 1 ELSE 0 END) AS so_luot_khong_den,
        SUM(CASE WHEN trang_thai = 'DA_HUY' THEN 1 ELSE 0 END) AS so_luot_da_huy,
        SUM(CASE WHEN trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN GREATEST(0, tien_san - giam_gia) ELSE 0 END) AS doanh_thu_tien_san,
        SUM(CASE WHEN trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN tien_dich_vu ELSE 0 END) AS doanh_thu_dich_vu,
        SUM(CASE WHEN trang_thai IN ('KHONG_DEN', 'DA_HUY') THEN da_coc ELSE 0 END) AS doanh_thu_giu_coc,
        ROUND(SUM(CASE WHEN trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH')
                       THEN TIME_TO_SEC(TIMEDIFF(gio_ket_thuc, gio_bat_dau)) / 3600.0 ELSE 0 END), 2) AS tong_gio_su_dung
    FROM DonDatSan
    GROUP BY ngay_da
) don_agg ON don_agg.ngay = ngay_bao_cao.ngay
LEFT JOIN (
    SELECT
        DATE(thoi_diem) AS ngay,
        SUM(CASE WHEN loai_gd IN ('THU_COC', 'TAT_TOAN') AND phuong_thuc = 'TIEN_MAT' THEN so_tien
                 WHEN loai_gd = 'HOAN_COC' AND phuong_thuc = 'TIEN_MAT' THEN -so_tien ELSE 0 END) AS thuc_thu_tien_mat,
        SUM(CASE WHEN loai_gd IN ('THU_COC', 'TAT_TOAN') AND phuong_thuc = 'CHUYEN_KHOAN_QR' THEN so_tien
                 WHEN loai_gd = 'HOAN_COC' AND phuong_thuc = 'CHUYEN_KHOAN_QR' THEN -so_tien ELSE 0 END) AS thuc_thu_chuyen_khoan,
        SUM(CASE WHEN loai_gd = 'HOAN_COC' THEN so_tien ELSE 0 END) AS tong_hoan_coc
    FROM ThanhToan
    GROUP BY DATE(thoi_diem)
) tt_agg ON tt_agg.ngay = ngay_bao_cao.ngay
CROSS JOIN (
    SELECT COALESCE(MAX(CAST(gia_tri AS DECIMAL(10,2))), 52.50) AS cong_suat_ngay
    FROM CauHinhQuyTac
    WHERE ma_quy_tac = 'CONG_SUAT_KHA_DUNG_GIO_NGAY'
) cs;

-- 4. Doanh thu và công suất theo từng Sân & Khung giờ (UC-11)
CREATE VIEW vw_doanh_thu_theo_san_khung_gio AS
SELECT
    s.ma_san,
    s.ten_san,
    bg.ma_gia,
    bg.ten_khung_gio,
    COUNT(d.ma_don) AS so_tran_thuc_te,
    ROUND(COALESCE(SUM(TIME_TO_SEC(TIMEDIFF(d.gio_ket_thuc, d.gio_bat_dau)) / 3600.0), 0), 2) AS tong_gio_su_dung,
    COALESCE(SUM(GREATEST(0, d.tien_san - d.giam_gia)), 0) AS doanh_thu_san,
    COALESCE(SUM(d.tien_dich_vu), 0) AS doanh_thu_dich_vu,
    COALESCE(SUM(d.tong_tien), 0) AS tong_doanh_thu
FROM SanBong s
CROSS JOIN BangGia bg
LEFT JOIN DonDatSan d
       ON d.ma_san = s.ma_san
      AND d.ma_gia = bg.ma_gia
      AND d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH')
GROUP BY s.ma_san, s.ten_san, bg.ma_gia, bg.ten_khung_gio;

-- 5. Cảnh báo tồn kho căng tin & dụng cụ (UC-08, F08)
CREATE VIEW vw_canh_bao_ton_kho AS
SELECT
    ma_dv,
    ten_dv,
    don_vi_tinh,
    loai_dv,
    don_gia,
    don_gia_den_bu,
    so_luong_ton,
    dinh_muc_canh_bao,
    CASE
        WHEN so_luong_ton = 0 THEN 'HET_HANG'
        WHEN so_luong_ton <= dinh_muc_canh_bao THEN 'SAP_HET_HANG'
        ELSE 'BINH_THUONG'
    END AS muc_canh_bao
FROM DichVu
WHERE loai_dv IN ('CHO_THUE', 'BAN_DUT')
  AND trang_thai = TRUE;

-- 6. Danh sách đơn giữ chỗ tạm quá hạn 120 phút chưa cọc (UC-03, QT02)
CREATE VIEW vw_don_cho_coc_qua_han AS
SELECT
    d.ma_don,
    s.ten_san,
    d.ten_doi_khach,
    d.sdt_lien_he,
    d.ngay_da,
    d.gio_bat_dau,
    d.gio_ket_thuc,
    d.tong_tien,
    d.thoi_diem_tao,
    d.han_giu_cho,
    TIMESTAMPDIFF(MINUTE, d.han_giu_cho, NOW()) AS so_phut_qua_han
FROM DonDatSan d
JOIN SanBong s ON s.ma_san = d.ma_san
WHERE d.trang_thai = 'CHO_COC_GIU_CHO'
  AND d.han_giu_cho IS NOT NULL
  AND d.han_giu_cho < NOW();

-- 7. Nhật ký thao tác kiểm soát thất thoát (UC-12, F12, QT09)
CREATE VIEW vw_nhat_ky_kiem_soat_that_thoat AS
SELECT
    nk.ma_log,
    nk.thoi_diem,
    nd.ma_nd,
    nd.ho_ten AS nguoi_thuc_hien,
    nd.vai_tro,
    nk.hanh_dong,
    nk.doi_tuong,
    nk.ma_doi_tuong,
    nk.du_lieu_cu,
    nk.du_lieu_moi,
    nk.ly_do
FROM NhatKyThaoTac nk
JOIN NguoiDung nd ON nd.ma_nd = nk.ma_nd
ORDER BY nk.thoi_diem DESC, nk.ma_log DESC;

-- 8. Đối soát phiếu bàn giao ca trực (UC-10, F10)
CREATE VIEW vw_doi_soat_ban_giao_ca AS
SELECT
    bgc.ma_ca,
    bgc.ngay_truc,
    bgc.ca_truc,
    giao.ho_ten AS nhan_vien_giao,
    nhan.ho_ten AS nhan_vien_nhan,
    bgc.tong_thu_tien_mat,
    bgc.tong_hoan_coc_tien_mat,
    (bgc.tong_thu_tien_mat - bgc.tong_hoan_coc_tien_mat) AS tien_mat_he_thong_rong,
    bgc.tien_mat_thuc_kiem,
    bgc.chenh_lech,
    CASE
        WHEN bgc.chenh_lech = 0 THEN 'KHOP'
        WHEN bgc.chenh_lech > 0 THEN 'THUA_TIEN_KET'
        ELSE 'THIEU_TIEN_KET'
    END AS ket_qua_doi_soat,
    bgc.tong_thu_chuyen_khoan,
    bgc.tong_hoan_coc_ck,
    bgc.ton_bong_con,
    bgc.ton_bib_con,
    bgc.trang_thai,
    bgc.thoi_diem_chot,
    bgc.ghi_chu
FROM BanGiaoCa bgc
JOIN NguoiDung giao ON giao.ma_nd = bgc.nv_giao
LEFT JOIN NguoiDung nhan ON nhan.ma_nd = bgc.nv_nhan;

-- ============================================================================
-- PHẦN 3: TRIGGERS (TOÀN VẸN NGHIỆP VỤ, TỒN KHO, KHÓA CA & NHẬT KÝ BẤT BIẾN)
-- ============================================================================
DELIMITER //

-- 1. Kiểm tra quy tắc QT01, chống trùng lịch và tính tự động trước khi INSERT DonDatSan
CREATE TRIGGER trg_dondatsan_before_insert
BEFORE INSERT ON DonDatSan
FOR EACH ROW
BEGIN
    DECLARE v_mo_cua         TIME;
    DECLARE v_dong_cua       TIME;
    DECLARE v_toi_thieu      INT;
    DECLARE v_buoc_nhay      INT;
    DECLARE v_cao_diem_tu    TIME;
    DECLARE v_cao_diem_den   TIME;
    DECLARE v_ca_chuan       INT;
    DECLARE v_giu_cho_phut   INT;
    DECLARE v_thoi_luong     INT;
    DECLARE v_loai_ngay      VARCHAR(20);

    SET v_mo_cua       = fn_lay_tham_so_gio('GIO_MO_CUA', '06:00:00');
    SET v_dong_cua     = fn_lay_tham_so_gio('GIO_DONG_CUA', '23:30:00');
    SET v_toi_thieu    = CAST(fn_lay_tham_so_so('THOI_LUONG_TOI_THIEU_PHUT', 60) AS SIGNED);
    SET v_buoc_nhay    = CAST(fn_lay_tham_so_so('BUOC_NHAY_PHUT', 30) AS SIGNED);
    SET v_cao_diem_tu  = fn_lay_tham_so_gio('CAO_DIEM_BAT_DAU', '17:30:00');
    SET v_cao_diem_den = fn_lay_tham_so_gio('CAO_DIEM_KET_THUC', '22:00:00');
    SET v_ca_chuan     = CAST(fn_lay_tham_so_so('CA_CHUAN_PHUT', 90) AS SIGNED);
    SET v_giu_cho_phut = CAST(fn_lay_tham_so_so('GIU_CHO_TAM_PHUT', 120) AS SIGNED);

    IF NEW.gio_bat_dau < v_mo_cua OR NEW.gio_ket_thuc > v_dong_cua OR NEW.gio_bat_dau >= NEW.gio_ket_thuc THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'QT01: Gio dat san phai nam trong khung mo cua (06:00 - 23:30)!';
    END IF;

    SET v_thoi_luong = TIMESTAMPDIFF(MINUTE, TIMESTAMP(NEW.ngay_da, NEW.gio_bat_dau), TIMESTAMP(NEW.ngay_da, NEW.gio_ket_thuc));
    IF v_thoi_luong < v_toi_thieu OR MOD(v_thoi_luong, v_buoc_nhay) <> 0 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'QT01: Thoi luong dat toi thieu 60 phut va theo buoc nhay 30 phut!';
    END IF;

    -- QT01: Khung 17:30 - 22:00 chia cứng theo ca chuẩn 90 phút
    IF NEW.gio_bat_dau < v_cao_diem_den AND NEW.gio_ket_thuc > v_cao_diem_tu THEN
        IF NEW.gio_bat_dau < v_cao_diem_tu
           OR NEW.gio_ket_thuc > v_cao_diem_den
           OR MOD(TIMESTAMPDIFF(MINUTE, TIMESTAMP(NEW.ngay_da, v_cao_diem_tu), TIMESTAMP(NEW.ngay_da, NEW.gio_bat_dau)), v_ca_chuan) <> 0
           OR MOD(v_thoi_luong, v_ca_chuan) <> 0 THEN
            SIGNAL SQLSTATE '45000'
                SET MESSAGE_TEXT = 'QT01: Khung gio vang (17:30-22:00) chia cung 03 ca chuan 90 phut!';
        END IF;
    END IF;

    IF NEW.trang_thai NOT IN ('DA_HUY', 'KHONG_DEN') THEN
        IF fn_kiem_tra_san_trong(NEW.ma_san, NEW.ngay_da, NEW.gio_bat_dau, NEW.gio_ket_thuc, NULL) = FALSE THEN
            SIGNAL SQLSTATE '45000'
                SET MESSAGE_TEXT = 'Trung lich dat san hoac san dang trong thoi gian bao tri/su co!';
        END IF;
    END IF;

    IF NEW.ma_gia IS NULL THEN
        SET v_loai_ngay = IF(DAYOFWEEK(NEW.ngay_da) IN (1, 7), 'CUOI_TUAN', 'NGAY_THUONG');
        SELECT bg.ma_gia
          INTO NEW.ma_gia
          FROM BangGia bg
         WHERE bg.trang_thai = TRUE
           AND bg.ngay_hieu_luc <= NEW.ngay_da
           AND bg.loai_ngay IN (v_loai_ngay, 'TAT_CA')
           AND bg.gio_bat_dau < NEW.gio_ket_thuc
           AND bg.gio_ket_thuc > NEW.gio_bat_dau
         ORDER BY bg.don_gia DESC, (bg.loai_ngay = 'TAT_CA') ASC, bg.ngay_hieu_luc DESC
         LIMIT 1;
    END IF;

    IF COALESCE(NEW.tien_san, 0) = 0 THEN
        SET NEW.tien_san = fn_tinh_tien_san(NEW.gio_bat_dau, NEW.gio_ket_thuc, NEW.ngay_da);
    END IF;

    IF COALESCE(NEW.giam_gia, 0) = 0 AND (NEW.loai_dat = 'CO_DINH_THANG' OR NEW.la_sinh_vien = TRUE) THEN
        SET NEW.giam_gia = fn_tinh_giam_gia(NEW.gio_bat_dau, NEW.gio_ket_thuc, NEW.loai_dat, NEW.la_sinh_vien, NEW.tien_san);
    END IF;
    SET NEW.giam_gia = COALESCE(NEW.giam_gia, 0);

    SET NEW.tong_tien = GREATEST(0, NEW.tien_san - NEW.giam_gia + COALESCE(NEW.tien_dich_vu, 0));

    IF NEW.trang_thai IN ('DA_HUY', 'KHONG_DEN') THEN
        SET NEW.con_lai = 0;
        SET NEW.han_giu_cho = NULL;
    ELSE
        SET NEW.con_lai = GREATEST(0, NEW.tong_tien - COALESCE(NEW.da_coc, 0));
        IF NEW.trang_thai = 'CHO_COC_GIU_CHO' AND NEW.han_giu_cho IS NULL THEN
            SET NEW.han_giu_cho = DATE_ADD(NOW(), INTERVAL v_giu_cho_phut MINUTE);
        END IF;
    END IF;
END //

-- 2. Kiểm tra trùng lịch khi đổi sân/giờ & đồng bộ tổng tiền/còn lại khi UPDATE DonDatSan
CREATE TRIGGER trg_dondatsan_before_update
BEFORE UPDATE ON DonDatSan
FOR EACH ROW
BEGIN
    DECLARE v_mo_cua         TIME;
    DECLARE v_dong_cua       TIME;
    DECLARE v_toi_thieu      INT;
    DECLARE v_buoc_nhay      INT;
    DECLARE v_cao_diem_tu    TIME;
    DECLARE v_cao_diem_den   TIME;
    DECLARE v_ca_chuan       INT;
    DECLARE v_thoi_luong     INT;
    DECLARE v_da_tat_toan    DECIMAL(12,0) DEFAULT 0;

    IF NEW.ma_san <> OLD.ma_san
       OR NEW.ngay_da <> OLD.ngay_da
       OR NEW.gio_bat_dau <> OLD.gio_bat_dau
       OR NEW.gio_ket_thuc <> OLD.gio_ket_thuc
       OR (OLD.trang_thai IN ('DA_HUY', 'KHONG_DEN') AND NEW.trang_thai NOT IN ('DA_HUY', 'KHONG_DEN')) THEN

        SET v_mo_cua       = fn_lay_tham_so_gio('GIO_MO_CUA', '06:00:00');
        SET v_dong_cua     = fn_lay_tham_so_gio('GIO_DONG_CUA', '23:30:00');
        SET v_toi_thieu    = CAST(fn_lay_tham_so_so('THOI_LUONG_TOI_THIEU_PHUT', 60) AS SIGNED);
        SET v_buoc_nhay    = CAST(fn_lay_tham_so_so('BUOC_NHAY_PHUT', 30) AS SIGNED);
        SET v_cao_diem_tu  = fn_lay_tham_so_gio('CAO_DIEM_BAT_DAU', '17:30:00');
        SET v_cao_diem_den = fn_lay_tham_so_gio('CAO_DIEM_KET_THUC', '22:00:00');
        SET v_ca_chuan     = CAST(fn_lay_tham_so_so('CA_CHUAN_PHUT', 90) AS SIGNED);

        IF NEW.gio_bat_dau < v_mo_cua OR NEW.gio_ket_thuc > v_dong_cua OR NEW.gio_bat_dau >= NEW.gio_ket_thuc THEN
            SIGNAL SQLSTATE '45000'
                SET MESSAGE_TEXT = 'QT01: Khung gio moi nam ngoai gio mo cua (06:00 - 23:30)!';
        END IF;

        SET v_thoi_luong = TIMESTAMPDIFF(MINUTE, TIMESTAMP(NEW.ngay_da, NEW.gio_bat_dau), TIMESTAMP(NEW.ngay_da, NEW.gio_ket_thuc));
        IF v_thoi_luong < v_toi_thieu OR MOD(v_thoi_luong, v_buoc_nhay) <> 0 THEN
            SIGNAL SQLSTATE '45000'
                SET MESSAGE_TEXT = 'QT01: Thoi luong moi phai toi thieu 60 phut va theo buoc nhay 30 phut!';
        END IF;

        IF NEW.gio_bat_dau < v_cao_diem_den AND NEW.gio_ket_thuc > v_cao_diem_tu THEN
            IF NEW.gio_bat_dau < v_cao_diem_tu
               OR NEW.gio_ket_thuc > v_cao_diem_den
               OR MOD(TIMESTAMPDIFF(MINUTE, TIMESTAMP(NEW.ngay_da, v_cao_diem_tu), TIMESTAMP(NEW.ngay_da, NEW.gio_bat_dau)), v_ca_chuan) <> 0
               OR MOD(v_thoi_luong, v_ca_chuan) <> 0 THEN
                SIGNAL SQLSTATE '45000'
                    SET MESSAGE_TEXT = 'QT01: Khung gio vang (17:30-22:00) chia cung 03 ca chuan 90 phut!';
            END IF;
        END IF;

        IF NEW.trang_thai NOT IN ('DA_HUY', 'KHONG_DEN') THEN
            IF fn_kiem_tra_san_trong(NEW.ma_san, NEW.ngay_da, NEW.gio_bat_dau, NEW.gio_ket_thuc, OLD.ma_don) = FALSE THEN
                SIGNAL SQLSTATE '45000'
                    SET MESSAGE_TEXT = 'Khung gio hoac san moi da co lich dat / dang bao tri!';
            END IF;
        END IF;
    END IF;

    SET NEW.tong_tien = GREATEST(0, NEW.tien_san - NEW.giam_gia + NEW.tien_dich_vu);

    IF NEW.trang_thai IN ('DA_HUY', 'KHONG_DEN') THEN
        SET NEW.con_lai = 0;
        SET NEW.han_giu_cho = NULL;
    ELSE
        SELECT COALESCE(SUM(so_tien), 0)
          INTO v_da_tat_toan
          FROM ThanhToan
         WHERE ma_don = NEW.ma_don
           AND loai_gd = 'TAT_TOAN';

        SET NEW.con_lai = GREATEST(0, NEW.tong_tien - NEW.da_coc - v_da_tat_toan);
        IF NEW.trang_thai <> 'CHO_COC_GIU_CHO' THEN
            SET NEW.han_giu_cho = NULL;
        END IF;
    END IF;
END //

-- 3. Kiểm tra tồn kho & tự động tính thành tiền trước khi thêm ChiTietDichVu (UC-07)
CREATE TRIGGER trg_chitietdichvu_before_insert
BEFORE INSERT ON ChiTietDichVu
FOR EACH ROW
BEGIN
    DECLARE v_loai_dv  VARCHAR(20);
    DECLARE v_don_gia  DECIMAL(12,0);
    DECLARE v_ton_kho  INT;
    DECLARE v_tt_don   VARCHAR(30);

    SELECT trang_thai INTO v_tt_don FROM DonDatSan WHERE ma_don = NEW.ma_don;
    IF v_tt_don IN ('DA_HUY', 'KHONG_DEN') THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Khong the them dich vu vao don da huy hoac khong den!';
    END IF;

    IF NEW.ma_ct IS NULL OR TRIM(NEW.ma_ct) = '' THEN
        SET NEW.ma_ct = CONCAT('CTDV-', DATE_FORMAT(NOW(), '%y%m%d%H%i%s'), '-', RIGHT(UUID_SHORT(), 6));
    END IF;

    SELECT loai_dv, don_gia, so_luong_ton
      INTO v_loai_dv, v_don_gia, v_ton_kho
      FROM DichVu
     WHERE ma_dv = NEW.ma_dv
       AND trang_thai = TRUE;

    IF v_loai_dv IS NULL THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Dich vu khong ton tai hoac da ngung kinh doanh!';
    END IF;

    IF v_loai_dv IN ('BAN_DUT', 'CHO_THUE') AND v_ton_kho < NEW.so_luong THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'UC-07: So luong ton kho khong du de xuat ban/cho thue!';
    END IF;

    IF COALESCE(NEW.don_gia_ban, 0) = 0 THEN
        SET NEW.don_gia_ban = v_don_gia;
    END IF;

    SET NEW.thanh_tien = NEW.so_luong * NEW.don_gia_ban + COALESCE(NEW.tien_den_bu, 0);

    IF v_loai_dv = 'CHO_THUE' AND NEW.trang_thai_tra_do = 'KHONG_AP_DUNG' THEN
        SET NEW.trang_thai_tra_do = 'CHUA_TRA';
    ELSEIF v_loai_dv <> 'CHO_THUE' THEN
        SET NEW.trang_thai_tra_do = 'KHONG_AP_DUNG';
    END IF;
END //

-- 4. Trừ tồn kho và cộng dồn tien_dich_vu vào DonDatSan sau khi thêm ChiTietDichVu
CREATE TRIGGER trg_chitietdichvu_after_insert
AFTER INSERT ON ChiTietDichVu
FOR EACH ROW
BEGIN
    DECLARE v_tong_dv DECIMAL(12,0) DEFAULT 0;

    UPDATE DichVu
       SET so_luong_ton = so_luong_ton - NEW.so_luong
     WHERE ma_dv = NEW.ma_dv
       AND loai_dv IN ('BAN_DUT', 'CHO_THUE');

    SELECT COALESCE(SUM(thanh_tien), 0)
      INTO v_tong_dv
      FROM ChiTietDichVu
     WHERE ma_don = NEW.ma_don;

    UPDATE DonDatSan
       SET tien_dich_vu = v_tong_dv
     WHERE ma_don = NEW.ma_don;
END //

-- 5. Hoàn trả tồn kho dụng cụ thuê khi kiểm đếm cuối trận & cập nhật lại DonDatSan
CREATE TRIGGER trg_chitietdichvu_after_update
AFTER UPDATE ON ChiTietDichVu
FOR EACH ROW
BEGIN
    DECLARE v_tong_dv DECIMAL(12,0) DEFAULT 0;

    IF OLD.trang_thai_tra_do = 'CHUA_TRA'
       AND NEW.trang_thai_tra_do IN ('DA_TRA_DU', 'THIEU_DEN_BU')
       AND NEW.so_luong_da_tra > 0 THEN
        UPDATE DichVu
           SET so_luong_ton = so_luong_ton + NEW.so_luong_da_tra
         WHERE ma_dv = NEW.ma_dv
           AND loai_dv = 'CHO_THUE';
    END IF;

    SELECT COALESCE(SUM(thanh_tien), 0)
      INTO v_tong_dv
      FROM ChiTietDichVu
     WHERE ma_don = NEW.ma_don;

    UPDATE DonDatSan
       SET tien_dich_vu = v_tong_dv
     WHERE ma_don = NEW.ma_don;
END //

-- 6. Khôi phục tồn kho & đồng bộ DonDatSan khi xóa dòng ChiTietDichVu
CREATE TRIGGER trg_chitietdichvu_after_delete
AFTER DELETE ON ChiTietDichVu
FOR EACH ROW
BEGIN
    DECLARE v_tong_dv DECIMAL(12,0) DEFAULT 0;

    IF OLD.trang_thai_tra_do IN ('KHONG_AP_DUNG', 'CHUA_TRA') THEN
        UPDATE DichVu
           SET so_luong_ton = so_luong_ton + OLD.so_luong
         WHERE ma_dv = OLD.ma_dv
           AND loai_dv IN ('BAN_DUT', 'CHO_THUE');
    END IF;

    SELECT COALESCE(SUM(thanh_tien), 0)
      INTO v_tong_dv
      FROM ChiTietDichVu
     WHERE ma_don = OLD.ma_don;

    UPDATE DonDatSan
       SET tien_dich_vu = v_tong_dv
     WHERE ma_don = OLD.ma_don;
END //

-- 7. Kiểm tra ca trực chưa chốt & hợp lệ số tiền trước khi thêm ThanhToan
CREATE TRIGGER trg_thanhtoan_before_insert
BEFORE INSERT ON ThanhToan
FOR EACH ROW
BEGIN
    DECLARE v_ngay_ca    DATE;
    DECLARE v_ca_truc    VARCHAR(10);
    DECLARE v_da_chot    INT DEFAULT 0;
    DECLARE v_da_coc_ht  DECIMAL(12,0) DEFAULT 0;

    IF NEW.ma_gd IS NULL OR TRIM(NEW.ma_gd) = '' THEN
        SET NEW.ma_gd = CONCAT('GD-', DATE_FORMAT(NOW(), '%y%m%d%H%i%s'), '-', RIGHT(UUID_SHORT(), 6));
    END IF;

    SET v_ngay_ca = DATE(NEW.thoi_diem);
    SET v_ca_truc = IF(TIME(NEW.thoi_diem) < '14:30:00', 'SANG', 'TOI');

    SELECT COUNT(*)
      INTO v_da_chot
      FROM BanGiaoCa
     WHERE ngay_truc = v_ngay_ca
       AND ca_truc = v_ca_truc;

    IF v_da_chot > 0 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Ca truc da chot ban giao, khong duoc phep ghi nhan giao dich moi vao ca nay!';
    END IF;

    IF NEW.loai_gd = 'HOAN_COC' THEN
        SELECT da_coc INTO v_da_coc_ht FROM DonDatSan WHERE ma_don = NEW.ma_don;
        IF NEW.so_tien > COALESCE(v_da_coc_ht, 0) THEN
            SIGNAL SQLSTATE '45000'
                SET MESSAGE_TEXT = 'So tien hoan coc khong duoc vuot qua so tien da coc cua don!';
        END IF;
    END IF;
END //

-- 8. Tự động cập nhật da_coc, con_lai và trạng thái đơn sau khi ThanhToan (UC-06)
CREATE TRIGGER trg_thanhtoan_after_insert
AFTER INSERT ON ThanhToan
FOR EACH ROW
BEGIN
    DECLARE v_ngay_da       DATE;
    DECLARE v_gio_bd        TIME;
    DECLARE v_gio_kt        TIME;
    DECLARE v_tien_san      DECIMAL(12,0);
    DECLARE v_giam_gia      DECIMAL(12,0);
    DECLARE v_tong_tien     DECIMAL(12,0);
    DECLARE v_da_coc        DECIMAL(12,0);
    DECLARE v_tt_hien_tai   VARCHAR(30);
    DECLARE v_coc_toi_thieu DECIMAL(12,0);
    DECLARE v_da_tat_toan   DECIMAL(12,0) DEFAULT 0;

    SELECT ngay_da, gio_bat_dau, gio_ket_thuc, tien_san, giam_gia, tong_tien, da_coc, trang_thai
      INTO v_ngay_da, v_gio_bd, v_gio_kt, v_tien_san, v_giam_gia, v_tong_tien, v_da_coc, v_tt_hien_tai
      FROM DonDatSan
     WHERE ma_don = NEW.ma_don;

    IF NEW.loai_gd = 'THU_COC' THEN
        SET v_da_coc = v_da_coc + NEW.so_tien;
        SET v_coc_toi_thieu = fn_tinh_coc_toi_thieu(v_ngay_da, v_gio_bd, v_gio_kt, v_tien_san, v_giam_gia);

        UPDATE DonDatSan
           SET da_coc = v_da_coc,
               trang_thai = IF(v_tt_hien_tai = 'CHO_COC_GIU_CHO' AND v_da_coc >= v_coc_toi_thieu, 'DA_XAC_NHAN', v_tt_hien_tai)
         WHERE ma_don = NEW.ma_don;

    ELSEIF NEW.loai_gd = 'HOAN_COC' THEN
        UPDATE DonDatSan
           SET da_coc = GREATEST(0, v_da_coc - NEW.so_tien)
         WHERE ma_don = NEW.ma_don;

    ELSEIF NEW.loai_gd = 'TAT_TOAN' THEN
        SELECT COALESCE(SUM(so_tien), 0)
          INTO v_da_tat_toan
          FROM ThanhToan
         WHERE ma_don = NEW.ma_don
           AND loai_gd = 'TAT_TOAN';

        UPDATE DonDatSan
           SET trang_thai = IF(
                                v_tt_hien_tai IN ('CHO_COC_GIU_CHO', 'DA_XAC_NHAN', 'DANG_THI_DAU')
                                AND (v_da_coc + v_da_tat_toan) >= v_tong_tien,
                                'HOAN_THANH',
                                v_tt_hien_tai
                            )
         WHERE ma_don = NEW.ma_don;
    END IF;
END //

-- 9 & 10. Khóa sửa/xóa giao dịch tài chính đã ghi nhận (đảm bảo minh bạch tài chính & ca đã chốt)
CREATE TRIGGER trg_thanhtoan_before_update
BEFORE UPDATE ON ThanhToan
FOR EACH ROW
BEGIN
    SIGNAL SQLSTATE '45000'
        SET MESSAGE_TEXT = 'Giao dich thanh toan khong duoc phep sua truc tiep (hay lap giao dich HOAN_COC / dieu chinh)!';
END //

CREATE TRIGGER trg_thanhtoan_before_delete
BEFORE DELETE ON ThanhToan
FOR EACH ROW
BEGIN
    SIGNAL SQLSTATE '45000'
        SET MESSAGE_TEXT = 'Khong duoc phep xoa giao dich thanh toan da ghi nhan!';
END //

-- 11 & 12. Nhật ký thao tác bất biến (Mục 9.2 & UC-12)
CREATE TRIGGER trg_nhatky_before_update
BEFORE UPDATE ON NhatKyThaoTac
FOR EACH ROW
BEGIN
    SIGNAL SQLSTATE '45000'
        SET MESSAGE_TEXT = 'NhatKyThaoTac la du lieu bat bien, khong duoc phep chinh sua!';
END //

CREATE TRIGGER trg_nhatky_before_delete
BEFORE DELETE ON NhatKyThaoTac
FOR EACH ROW
BEGIN
    SIGNAL SQLSTATE '45000'
        SET MESSAGE_TEXT = 'NhatKyThaoTac la du lieu bat bien, khong duoc phep xoa!';
END //

DELIMITER ;

-- ============================================================================
-- PHẦN 4: STORED PROCEDURES (THỦ TỤC LƯU TRỮ CHO UC-01 ĐẾN UC-12)
-- ============================================================================
DELIMITER //

-- UC-01: Đăng nhập & kiểm tra khóa tạm thời
CREATE PROCEDURE sp_dang_nhap(
    IN p_ten_dang_nhap VARCHAR(50),
    IN p_mat_khau_tho  VARCHAR(100)
)
BEGIN
    DECLARE v_ma_nd       INT;
    DECLARE v_ho_ten      VARCHAR(100);
    DECLARE v_hash        VARCHAR(255);
    DECLARE v_vai_tro     VARCHAR(10);
    DECLARE v_trang_thai  BOOLEAN;
    DECLARE v_so_lan_sai  INT;
    DECLARE v_khoa_den    DATETIME;

    SELECT ma_nd, ho_ten, mat_khau_hash, vai_tro, trang_thai, so_lan_dang_nhap_sai, khoa_den
      INTO v_ma_nd, v_ho_ten, v_hash, v_vai_tro, v_trang_thai, v_so_lan_sai, v_khoa_den
      FROM NguoiDung
     WHERE ten_dang_nhap = p_ten_dang_nhap;

    IF v_ma_nd IS NULL THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Ten dang nhap hoac mat khau khong chinh xac!';
    END IF;

    IF v_trang_thai = FALSE THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Tai khoan da ngung hoat dong, vui long lien he Quan ly!';
    END IF;

    IF v_khoa_den IS NOT NULL AND v_khoa_den > NOW() THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Tai khoan dang bi khoa tam thoi do nhap sai nhieu lan!';
    END IF;

    IF v_hash <> SHA2(p_mat_khau_tho, 256) THEN
        SET v_so_lan_sai = v_so_lan_sai + 1;
        UPDATE NguoiDung
           SET so_lan_dang_nhap_sai = v_so_lan_sai,
               khoa_den = IF(v_so_lan_sai >= 5, DATE_ADD(NOW(), INTERVAL 15 MINUTE), NULL)
         WHERE ma_nd = v_ma_nd;

        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Ten dang nhap hoac mat khau khong chinh xac!';
    END IF;

    UPDATE NguoiDung
       SET so_lan_dang_nhap_sai = 0,
           khoa_den = NULL
     WHERE ma_nd = v_ma_nd;

    SELECT v_ma_nd AS ma_nd, v_ho_ten AS ho_ten, p_ten_dang_nhap AS ten_dang_nhap, v_vai_tro AS vai_tro;
END //

-- UC-02: Cấu hình khung giờ & bảng giá linh hoạt (chỉ Quản lý QL)
CREATE PROCEDURE sp_cau_hinh_bang_gia(
    IN p_ma_nd_ql              INT,
    IN p_ten_khung_gio         VARCHAR(100),
    IN p_gio_bat_dau           TIME,
    IN p_gio_ket_thuc          TIME,
    IN p_loai_ngay             VARCHAR(20),
    IN p_don_gia               DECIMAL(12,0),
    IN p_thoi_luong_chuan_phut INT,
    IN p_coc_toi_thieu         DECIMAL(12,0),
    IN p_la_gio_cao_diem       BOOLEAN,
    IN p_bat_den               BOOLEAN,
    IN p_ngay_hieu_luc         DATE,
    IN p_ly_do                 TEXT
)
BEGIN
    DECLARE v_vai_tro VARCHAR(10);
    DECLARE v_chong_lan INT DEFAULT 0;
    DECLARE v_ma_gia_moi INT;

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    SELECT vai_tro INTO v_vai_tro FROM NguoiDung WHERE ma_nd = p_ma_nd_ql AND trang_thai = TRUE;
    IF v_vai_tro IS NULL OR v_vai_tro <> 'QL' THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'UC-02: Chi Chu san / Quan ly (QL) moi duoc cau hinh bang gia!';
    END IF;

    IF p_ly_do IS NULL OR TRIM(p_ly_do) = '' THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'QT09: Bat buoc nhap ly do khi thay doi bang gia!';
    END IF;

    SELECT COUNT(*)
      INTO v_chong_lan
      FROM BangGia
     WHERE trang_thai = TRUE
       AND loai_ngay = p_loai_ngay
       AND ngay_hieu_luc = p_ngay_hieu_luc
       AND gio_bat_dau < p_gio_ket_thuc
       AND gio_ket_thuc > p_gio_bat_dau;

    IF v_chong_lan > 0 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'UC-02: Khung gio trung/chong lan tren cung loai ngay va ngay hieu luc!';
    END IF;

    START TRANSACTION;
        INSERT INTO BangGia (
            ten_khung_gio, gio_bat_dau, gio_ket_thuc, loai_ngay,
            don_gia, thoi_luong_chuan_phut, coc_toi_thieu,
            la_gio_cao_diem, bat_den, ngay_hieu_luc, trang_thai
        ) VALUES (
            p_ten_khung_gio, p_gio_bat_dau, p_gio_ket_thuc, p_loai_ngay,
            p_don_gia, p_thoi_luong_chuan_phut, p_coc_toi_thieu,
            p_la_gio_cao_diem, p_bat_den, p_ngay_hieu_luc, TRUE
        );
        SET v_ma_gia_moi = LAST_INSERT_ID();

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_ma_nd_ql, 'BangGia', CAST(v_ma_gia_moi AS CHAR), 'SUA_GIA', NULL,
            JSON_OBJECT(
                'ten_khung_gio', p_ten_khung_gio,
                'gio_bat_dau', TIME_FORMAT(p_gio_bat_dau, '%H:%i'),
                'gio_ket_thuc', TIME_FORMAT(p_gio_ket_thuc, '%H:%i'),
                'don_gia', p_don_gia,
                'ngay_hieu_luc', DATE_FORMAT(p_ngay_hieu_luc, '%Y-%m-%d')
            ),
            p_ly_do
        );
    COMMIT;

    SELECT v_ma_gia_moi AS ma_gia_moi, 'Cau hinh bang gia thanh cong' AS thong_bao;
END //

-- UC-04: Tạo đơn đặt sân lẻ với Transaction Lock chống trùng lịch tuyệt đối
CREATE PROCEDURE sp_dat_san_le(
    IN p_ma_san            INT,
    IN p_nguoi_tao         INT,
    IN p_ten_doi_khach     VARCHAR(120),
    IN p_sdt_lien_he       VARCHAR(15),
    IN p_loai_dat          VARCHAR(20),
    IN p_ngay_da           DATE,
    IN p_gio_bat_dau       TIME,
    IN p_gio_ket_thuc      TIME,
    IN p_la_sinh_vien      BOOLEAN,
    IN p_so_tien_coc_ngay  DECIMAL(12,0),
    IN p_phuong_thuc_coc   VARCHAR(20),
    IN p_ma_tham_chieu_nh  VARCHAR(80),
    IN p_ghi_chu           TEXT
)
BEGIN
    DECLARE v_lock_name  VARCHAR(100);
    DECLARE v_lock_ok    INT DEFAULT 0;
    DECLARE v_lock_rel   INT DEFAULT 0;
    DECLARE v_ma_don     VARCHAR(25);
    DECLARE v_tien_san   DECIMAL(12,0);
    DECLARE v_giam_gia   DECIMAL(12,0);
    DECLARE v_coc_yc     DECIMAL(12,0);
    DECLARE v_trang_thai VARCHAR(30);
    DECLARE v_dummy      INT;

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        IF v_lock_name IS NOT NULL THEN
            SELECT RELEASE_LOCK(v_lock_name) INTO v_lock_rel;
        END IF;
        RESIGNAL;
    END;

    SET v_lock_name = CONCAT('lock_san_', p_ma_san, '_', DATE_FORMAT(p_ngay_da, '%Y%m%d'));
    SELECT GET_LOCK(v_lock_name, 5) INTO v_lock_ok;

    IF v_lock_ok <> 1 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'San dang co giao dich khac xu ly, vui long thu lai sau giay lat!';
    END IF;

    START TRANSACTION;
        -- Khóa dòng sân và các đơn cùng ngày trên sân đó ở mức CSDL
        SELECT ma_san INTO v_dummy FROM SanBong WHERE ma_san = p_ma_san FOR UPDATE;
        SELECT COUNT(*) INTO v_dummy FROM DonDatSan WHERE ma_san = p_ma_san AND ngay_da = p_ngay_da FOR UPDATE;

        SET v_tien_san = fn_tinh_tien_san(p_gio_bat_dau, p_gio_ket_thuc, p_ngay_da);
        SET v_giam_gia = fn_tinh_giam_gia(p_gio_bat_dau, p_gio_ket_thuc, p_loai_dat, p_la_sinh_vien, v_tien_san);
        SET v_coc_yc   = fn_tinh_coc_toi_thieu(p_ngay_da, p_gio_bat_dau, p_gio_ket_thuc, v_tien_san, v_giam_gia);
        SET v_ma_don   = CONCAT('DDS-', DATE_FORMAT(p_ngay_da, '%Y%m%d'), '-', RIGHT(UUID_SHORT(), 6));
        SET v_trang_thai = 'CHO_COC_GIU_CHO';

        INSERT INTO DonDatSan (
            ma_don, ma_san, nguoi_tao, ten_doi_khach, sdt_lien_he,
            loai_dat, ngay_da, gio_bat_dau, gio_ket_thuc, la_sinh_vien,
            tien_san, giam_gia, tien_dich_vu, da_coc, trang_thai, ghi_chu
        ) VALUES (
            v_ma_don, p_ma_san, p_nguoi_tao, p_ten_doi_khach, p_sdt_lien_he,
            COALESCE(p_loai_dat, 'LE'), p_ngay_da, p_gio_bat_dau, p_gio_ket_thuc, COALESCE(p_la_sinh_vien, FALSE),
            v_tien_san, v_giam_gia, 0, 0, v_trang_thai, p_ghi_chu
        );

        IF COALESCE(p_so_tien_coc_ngay, 0) > 0 THEN
            INSERT INTO ThanhToan (
                ma_gd, ma_don, nguoi_thu, loai_gd, so_tien, phuong_thuc, ma_tham_chieu_nh, noi_dung_qr, ghi_chu
            ) VALUES (
                CONCAT('GD-', DATE_FORMAT(NOW(), '%y%m%d%H%i%s'), '-', RIGHT(UUID_SHORT(), 6)),
                v_ma_don, p_nguoi_tao, 'THU_COC', p_so_tien_coc_ngay,
                COALESCE(p_phuong_thuc_coc, 'TIEN_MAT'), p_ma_tham_chieu_nh,
                IF(p_phuong_thuc_coc = 'CHUYEN_KHOAN_QR', CONCAT('COC SAN ', v_ma_don), NULL),
                'Thu coc ngay khi tao don dat san'
            );
        END IF;

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nguoi_tao, 'DonDatSan', v_ma_don, 'TAO', NULL,
            JSON_OBJECT(
                'ma_san', p_ma_san,
                'ngay_da', DATE_FORMAT(p_ngay_da, '%Y-%m-%d'),
                'gio', CONCAT(TIME_FORMAT(p_gio_bat_dau, '%H:%i'), '-', TIME_FORMAT(p_gio_ket_thuc, '%H:%i')),
                'tien_san', v_tien_san,
                'giam_gia', v_giam_gia,
                'coc_yeu_cau', v_coc_yc,
                'da_coc_ngay', COALESCE(p_so_tien_coc_ngay, 0)
            ),
            'Tao don dat san moi tai quay'
        );
    COMMIT;

    SELECT RELEASE_LOCK(v_lock_name) INTO v_lock_rel;

    SELECT * FROM vw_tong_hop_don_dat_san WHERE ma_don = v_ma_don;
END //

-- UC-04 & QT03: Đặt lịch cố định theo tháng (tự động sinh chuỗi 4-5 tuần, giảm 10% tiền sân)
CREATE PROCEDURE sp_dat_lich_co_dinh_thang(
    IN p_ma_san            INT,
    IN p_nguoi_tao         INT,
    IN p_ten_doi_khach     VARCHAR(120),
    IN p_sdt_lien_he       VARCHAR(15),
    IN p_ngay_bat_dau      DATE,
    IN p_so_tuan           INT,
    IN p_gio_bat_dau       TIME,
    IN p_gio_ket_thuc      TIME,
    IN p_thu_coc_2_ca      BOOLEAN,
    IN p_phuong_thuc_coc   VARCHAR(20),
    IN p_ma_tham_chieu_nh  VARCHAR(80),
    IN p_ghi_chu           TEXT
)
BEGIN
    DECLARE v_lock_name     VARCHAR(100);
    DECLARE v_lock_ok       INT DEFAULT 0;
    DECLARE v_lock_rel      INT DEFAULT 0;
    DECLARE v_i             INT DEFAULT 0;
    DECLARE v_ngay_tuan     DATE;
    DECLARE v_ma_chuoi      VARCHAR(25);
    DECLARE v_ma_don        VARCHAR(25);
    DECLARE v_tien_san      DECIMAL(12,0);
    DECLARE v_giam_gia      DECIMAL(12,0);
    DECLARE v_gia_sau_giam  DECIMAL(12,0);
    DECLARE v_so_ca_coc     INT;
    DECLARE v_dummy         INT;

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        IF v_lock_name IS NOT NULL THEN
            SELECT RELEASE_LOCK(v_lock_name) INTO v_lock_rel;
        END IF;
        RESIGNAL;
    END;

    IF p_so_tuan < 4 OR p_so_tuan > 5 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'Lich co dinh theo thang phai sinh chuoi tu 4 den 5 tuan!';
    END IF;

    SET v_so_ca_coc = CAST(fn_lay_tham_so_so('SO_CA_COC_CO_DINH_THANG', 2) AS SIGNED);
    SET v_lock_name = CONCAT('lock_san_', p_ma_san, '_chuoi');
    SELECT GET_LOCK(v_lock_name, 5) INTO v_lock_ok;

    IF v_lock_ok <> 1 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'He thong dang khoa giao dich tren san nay, vui long thu lai!';
    END IF;

    START TRANSACTION;
        SELECT ma_san INTO v_dummy FROM SanBong WHERE ma_san = p_ma_san FOR UPDATE;
        SET v_ma_chuoi = CONCAT('CD-', DATE_FORMAT(p_ngay_bat_dau, '%Y%m'), '-', RIGHT(UUID_SHORT(), 5));

        WHILE v_i < p_so_tuan DO
            SET v_ngay_tuan = DATE_ADD(p_ngay_bat_dau, INTERVAL (v_i * 7) DAY);
            SET v_tien_san  = fn_tinh_tien_san(p_gio_bat_dau, p_gio_ket_thuc, v_ngay_tuan);
            SET v_giam_gia  = fn_tinh_giam_gia(p_gio_bat_dau, p_gio_ket_thuc, 'CO_DINH_THANG', FALSE, v_tien_san);
            SET v_gia_sau_giam = GREATEST(0, v_tien_san - v_giam_gia);
            SET v_ma_don = CONCAT('DDS-', DATE_FORMAT(v_ngay_tuan, '%Y%m%d'), '-', RIGHT(UUID_SHORT(), 6));

            INSERT INTO DonDatSan (
                ma_don, ma_san, nguoi_tao, ten_doi_khach, sdt_lien_he,
                loai_dat, ma_chuoi_co_dinh, ngay_da, gio_bat_dau, gio_ket_thuc, la_sinh_vien,
                tien_san, giam_gia, tien_dich_vu, da_coc, trang_thai, ghi_chu
            ) VALUES (
                v_ma_don, p_ma_san, p_nguoi_tao, p_ten_doi_khach, p_sdt_lien_he,
                'CO_DINH_THANG', v_ma_chuoi, v_ngay_tuan, p_gio_bat_dau, p_gio_ket_thuc, FALSE,
                v_tien_san, v_giam_gia, 0, 0,
                IF(p_thu_coc_2_ca = TRUE, 'DA_XAC_NHAN', 'CHO_COC_GIU_CHO'),
                CONCAT('Tuan ', v_i + 1, '/', p_so_tuan, ' - Chuoi ', v_ma_chuoi, COALESCE(CONCAT(' | ', p_ghi_chu), ''))
            );

            -- QT03: Thu cọc trước tương đương 02 ca sân đầu tháng cho 2 buổi đầu
            IF p_thu_coc_2_ca = TRUE AND v_i < v_so_ca_coc AND v_gia_sau_giam > 0 THEN
                INSERT INTO ThanhToan (
                    ma_gd, ma_don, nguoi_thu, loai_gd, so_tien, phuong_thuc, ma_tham_chieu_nh, noi_dung_qr, ghi_chu
                ) VALUES (
                    CONCAT('GD-', DATE_FORMAT(NOW(), '%y%m%d%H%i%s'), '-', RIGHT(UUID_SHORT(), 6)),
                    v_ma_don, p_nguoi_tao, 'THU_COC', v_gia_sau_giam,
                    COALESCE(p_phuong_thuc_coc, 'CHUYEN_KHOAN_QR'),
                    IF(p_ma_tham_chieu_nh IS NOT NULL, CONCAT(p_ma_tham_chieu_nh, '-', v_i + 1), NULL),
                    CONCAT('COC CD ', v_ma_chuoi, ' BUOI ', v_i + 1),
                    CONCAT('QT03: Thu coc ca ', v_i + 1, '/', v_so_ca_coc, ' dau thang')
                );
            END IF;

            SET v_i = v_i + 1;
        END WHILE;

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nguoi_tao, 'DonDatSan', v_ma_chuoi, 'TAO', NULL,
            JSON_OBJECT(
                'ma_chuoi_co_dinh', v_ma_chuoi,
                'ma_san', p_ma_san,
                'so_tuan', p_so_tuan,
                'ngay_bat_dau', DATE_FORMAT(p_ngay_bat_dau, '%Y-%m-%d'),
                'thu_coc_2_ca', p_thu_coc_2_ca
            ),
            'Tao chuoi lich dat co dinh theo thang'
        );
    COMMIT;

    SELECT RELEASE_LOCK(v_lock_name) INTO v_lock_rel;

    SELECT * FROM vw_tong_hop_don_dat_san WHERE ma_chuoi_co_dinh = v_ma_chuoi ORDER BY ngay_da;
END //

-- UC-05 & QT09: Đổi sân / Dời giờ (bắt buộc nhập lý do, ghi nhật ký dữ liệu cũ/mới)
CREATE PROCEDURE sp_doi_san_hoac_gio(
    IN p_ma_don           VARCHAR(25),
    IN p_nguoi_thuc_hien  INT,
    IN p_ma_san_moi       INT,
    IN p_ngay_da_moi      DATE,
    IN p_gio_bat_dau_moi  TIME,
    IN p_gio_ket_thuc_moi TIME,
    IN p_ly_do            TEXT
)
BEGIN
    DECLARE v_lock_name    VARCHAR(100);
    DECLARE v_lock_ok      INT DEFAULT 0;
    DECLARE v_lock_rel     INT DEFAULT 0;
    DECLARE v_cu_san       INT;
    DECLARE v_cu_ngay      DATE;
    DECLARE v_cu_bd        TIME;
    DECLARE v_cu_kt        TIME;
    DECLARE v_cu_tien_san  DECIMAL(12,0);
    DECLARE v_cu_giam_gia  DECIMAL(12,0);
    DECLARE v_loai_dat     VARCHAR(20);
    DECLARE v_la_sv        BOOLEAN;
    DECLARE v_trang_thai   VARCHAR(30);
    DECLARE v_moi_tien_san DECIMAL(12,0);
    DECLARE v_moi_giam_gia DECIMAL(12,0);
    DECLARE v_gio_truoc    DECIMAL(10,2);
    DECLARE v_moc_co_dinh  DECIMAL(12,2);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        IF v_lock_name IS NOT NULL THEN
            SELECT RELEASE_LOCK(v_lock_name) INTO v_lock_rel;
        END IF;
        RESIGNAL;
    END;

    IF p_ly_do IS NULL OR TRIM(p_ly_do) = '' THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'QT09: Bat buoc nhap ly do khi doi san hoac doi khung gio!';
    END IF;

    SET v_lock_name = CONCAT('lock_san_', p_ma_san_moi, '_', DATE_FORMAT(p_ngay_da_moi, '%Y%m%d'));
    SELECT GET_LOCK(v_lock_name, 5) INTO v_lock_ok;

    IF v_lock_ok <> 1 THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'San dich dang co giao dich khac xu ly, vui long thu lai!';
    END IF;

    START TRANSACTION;
        SELECT ma_san, ngay_da, gio_bat_dau, gio_ket_thuc, tien_san, giam_gia, loai_dat, la_sinh_vien, trang_thai
          INTO v_cu_san, v_cu_ngay, v_cu_bd, v_cu_kt, v_cu_tien_san, v_cu_giam_gia, v_loai_dat, v_la_sv, v_trang_thai
          FROM DonDatSan
         WHERE ma_don = p_ma_don
         FOR UPDATE;

        IF v_cu_san IS NULL THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Khong tim thay don dat san!';
        END IF;

        IF v_trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH', 'DA_HUY', 'KHONG_DEN') THEN
            SIGNAL SQLSTATE '45000'
                SET MESSAGE_TEXT = 'Chi duoc doi san/doi gio cho don o trang thai Cho coc hoac Da xac nhan!';
        END IF;

        -- QT03: Lịch cố định tháng nếu dời buổi phải báo trước tối thiểu 24h (trừ trường hợp đổi sân giữ nguyên ngày/giờ)
        IF v_loai_dat = 'CO_DINH_THANG' AND (p_ngay_da_moi <> v_cu_ngay OR p_gio_bat_dau_moi <> v_cu_bd) THEN
            SET v_moc_co_dinh = fn_lay_tham_so_so('BAO_NGHI_CO_DINH_TOI_THIEU_GIO', 24);
            SET v_gio_truoc = TIMESTAMPDIFF(MINUTE, NOW(), TIMESTAMP(v_cu_ngay, v_cu_bd)) / 60.0;
            IF v_gio_truoc < v_moc_co_dinh THEN
                SIGNAL SQLSTATE '45000'
                    SET MESSAGE_TEXT = 'QT03: Doi buoi lich co dinh thang phai bao truoc toi thieu 24 gio!';
            END IF;
        END IF;

        SET v_moi_tien_san = fn_tinh_tien_san(p_gio_bat_dau_moi, p_gio_ket_thuc_moi, p_ngay_da_moi);
        SET v_moi_giam_gia = fn_tinh_giam_gia(p_gio_bat_dau_moi, p_gio_ket_thuc_moi, v_loai_dat, v_la_sv, v_moi_tien_san);

        UPDATE DonDatSan
           SET ma_san = p_ma_san_moi,
               ngay_da = p_ngay_da_moi,
               gio_bat_dau = p_gio_bat_dau_moi,
               gio_ket_thuc = p_gio_ket_thuc_moi,
               ma_gia = NULL,
               tien_san = v_moi_tien_san,
               giam_gia = v_moi_giam_gia
         WHERE ma_don = p_ma_don;

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nguoi_thuc_hien, 'DonDatSan', p_ma_don, 'DOI_SAN_GIO',
            JSON_OBJECT(
                'ma_san', v_cu_san,
                'ngay_da', DATE_FORMAT(v_cu_ngay, '%Y-%m-%d'),
                'gio_bat_dau', TIME_FORMAT(v_cu_bd, '%H:%i:%s'),
                'gio_ket_thuc', TIME_FORMAT(v_cu_kt, '%H:%i:%s'),
                'tien_san', v_cu_tien_san
            ),
            JSON_OBJECT(
                'ma_san', p_ma_san_moi,
                'ngay_da', DATE_FORMAT(p_ngay_da_moi, '%Y-%m-%d'),
                'gio_bat_dau', TIME_FORMAT(p_gio_bat_dau_moi, '%H:%i:%s'),
                'gio_ket_thuc', TIME_FORMAT(p_gio_ket_thuc_moi, '%H:%i:%s'),
                'tien_san', v_moi_tien_san
            ),
            p_ly_do
        );
    COMMIT;

    SELECT RELEASE_LOCK(v_lock_name) INTO v_lock_rel;

    SELECT * FROM vw_tong_hop_don_dat_san WHERE ma_don = p_ma_don;
END //

-- UC-05, QT04, QT05, QT09: Hủy đơn hoặc Đánh dấu Không đến (No-show)
CREATE PROCEDURE sp_huy_don_dat_san(
    IN p_ma_don             VARCHAR(25),
    IN p_nguoi_thuc_hien    INT,
    IN p_kieu_huy           VARCHAR(20), -- 'KHACH_HUY', 'NO_SHOW', 'BAT_KHA_KHANG'
    IN p_phuong_thuc_hoan   VARCHAR(20),
    IN p_ma_tham_chieu_hoan VARCHAR(80),
    IN p_ly_do              TEXT
)
BEGIN
    DECLARE v_tt_cu        VARCHAR(30);
    DECLARE v_da_coc       DECIMAL(12,0);
    DECLARE v_tien_hoan    DECIMAL(12,0) DEFAULT 0;
    DECLARE v_tt_moi       VARCHAR(30);
    DECLARE v_ngay_da      DATE;
    DECLARE v_gio_bd       TIME;
    DECLARE v_no_show_phut INT;

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    IF p_ly_do IS NULL OR TRIM(p_ly_do) = '' THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'QT09: Bat buoc nhap ly do khi huy don hoac danh dau No-show!';
    END IF;

    START TRANSACTION;
        SELECT trang_thai, da_coc, ngay_da, gio_bat_dau
          INTO v_tt_cu, v_da_coc, v_ngay_da, v_gio_bd
          FROM DonDatSan
         WHERE ma_don = p_ma_don
         FOR UPDATE;

        IF v_tt_cu IS NULL THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Khong tim thay don dat san!';
        END IF;

        IF v_tt_cu IN ('HOAN_THANH', 'DA_HUY', 'KHONG_DEN') THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Don da o trang thai ket thuc/huy!';
        END IF;

        IF p_kieu_huy = 'NO_SHOW' THEN
            SET v_no_show_phut = CAST(fn_lay_tham_so_so('NO_SHOW_QUA_GIO_PHUT', 20) AS SIGNED);
            IF NOW() < DATE_ADD(TIMESTAMP(v_ngay_da, v_gio_bd), INTERVAL v_no_show_phut MINUTE) THEN
                SIGNAL SQLSTATE '45000'
                    SET MESSAGE_TEXT = 'Chua qua 20 phut sau gio bong lan, chua the danh dau Khong den (No-show)!';
            END IF;
            SET v_tt_moi = 'KHONG_DEN';
            SET v_tien_hoan = 0;
        ELSE
            SET v_tt_moi = 'DA_HUY';
            SET v_tien_hoan = fn_tinh_tien_hoan_coc(p_ma_don, NOW(), (p_kieu_huy = 'BAT_KHA_KHANG'));
        END IF;

        UPDATE DonDatSan
           SET trang_thai = v_tt_moi,
               ghi_chu = CONCAT(COALESCE(CONCAT(ghi_chu, ' | '), ''), p_ly_do)
         WHERE ma_don = p_ma_don;

        IF v_tien_hoan > 0 THEN
            INSERT INTO ThanhToan (
                ma_gd, ma_don, nguoi_thu, loai_gd, so_tien, phuong_thuc, ma_tham_chieu_nh, noi_dung_qr, ghi_chu
            ) VALUES (
                CONCAT('GD-', DATE_FORMAT(NOW(), '%y%m%d%H%i%s'), '-', RIGHT(UUID_SHORT(), 6)),
                p_ma_don, p_nguoi_thuc_hien, 'HOAN_COC', v_tien_hoan,
                COALESCE(p_phuong_thuc_hoan, 'CHUYEN_KHOAN_QR'), p_ma_tham_chieu_hoan,
                CONCAT('HOAN COC ', p_ma_don), p_ly_do
            );
        END IF;

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nguoi_thuc_hien, 'DonDatSan', p_ma_don, 'HUY_DON',
            JSON_OBJECT('trang_thai', v_tt_cu, 'da_coc', v_da_coc),
            JSON_OBJECT('trang_thai', v_tt_moi, 'kieu_huy', p_kieu_huy, 'tien_hoan_coc', v_tien_hoan, 'coc_giu_lai', v_da_coc - v_tien_hoan),
            p_ly_do
        );
    COMMIT;

    SELECT p_ma_don AS ma_don, v_tt_moi AS trang_thai_moi, v_da_coc AS coc_ban_dau,
           v_tien_hoan AS so_tien_hoan_coc, (v_da_coc - v_tien_hoan) AS coc_giu_lai;
END //

-- UC-03 & QT02: Tự động giải phóng các đơn giữ chỗ quá hạn 120 phút chưa cọc
CREATE PROCEDURE sp_giai_phong_don_qua_han_coc(
    IN p_nguoi_thuc_hien INT
)
BEGIN
    DECLARE v_so_don INT DEFAULT 0;

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    START TRANSACTION;
        SELECT COUNT(*)
          INTO v_so_don
          FROM DonDatSan
         WHERE trang_thai = 'CHO_COC_GIU_CHO'
           AND han_giu_cho IS NOT NULL
           AND han_giu_cho < NOW();

        IF v_so_don > 0 THEN
            INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
            SELECT
                p_nguoi_thuc_hien, 'DonDatSan', ma_don, 'HUY_DON',
                JSON_OBJECT('trang_thai', 'CHO_COC_GIU_CHO', 'han_giu_cho', DATE_FORMAT(han_giu_cho, '%Y-%m-%d %H:%i:%s')),
                JSON_OBJECT('trang_thai', 'DA_HUY'),
                'QT02: Giai phong khung gio do don giu cho tam qua han 120 phut chua nop coc'
            FROM DonDatSan
            WHERE trang_thai = 'CHO_COC_GIU_CHO'
              AND han_giu_cho IS NOT NULL
              AND han_giu_cho < NOW();

            UPDATE DonDatSan
               SET trang_thai = 'DA_HUY',
                   ghi_chu = CONCAT(COALESCE(CONCAT(ghi_chu, ' | '), ''), 'Hủy tự động do quá hạn giữ chỗ 120 phút (QT02)')
             WHERE trang_thai = 'CHO_COC_GIU_CHO'
               AND han_giu_cho IS NOT NULL
               AND han_giu_cho < NOW();
        END IF;
    COMMIT;

    SELECT v_so_don AS so_don_da_giai_phong;
END //

-- Quy trình Bước 4: Nhận sân giao bóng/áo bib & chuyển trạng thái Đang thi đấu
CREATE PROCEDURE sp_bat_dau_tran_dau(
    IN p_ma_don          VARCHAR(25),
    IN p_nguoi_thuc_hien INT
)
BEGIN
    DECLARE v_tt VARCHAR(30);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    SELECT trang_thai INTO v_tt FROM DonDatSan WHERE ma_don = p_ma_don;
    IF v_tt IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Khong tim thay don dat san!';
    END IF;
    IF v_tt NOT IN ('CHO_COC_GIU_CHO', 'DA_XAC_NHAN') THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Trang thai don khong hop le de nhan san thi dau!';
    END IF;

    START TRANSACTION;
        UPDATE DonDatSan
           SET trang_thai = 'DANG_THI_DAU'
         WHERE ma_don = p_ma_don;

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nguoi_thuc_hien, 'DonDatSan', p_ma_don, 'CAP_NHAT',
            JSON_OBJECT('trang_thai', v_tt),
            JSON_OBJECT('trang_thai', 'DANG_THI_DAU'),
            'Khach nhan san, bat den pha va bat dau thi dau'
        );
    COMMIT;

    SELECT * FROM vw_tong_hop_don_dat_san WHERE ma_don = p_ma_don;
END //

-- UC-06: Tạo mã QR động & Xác nhận Thu cọc / Tất toán cuối trận
CREATE PROCEDURE sp_xac_nhan_thanh_toan(
    IN p_ma_don           VARCHAR(25),
    IN p_nguoi_thu        INT,
    IN p_loai_gd          VARCHAR(20), -- 'THU_COC' hoặc 'TAT_TOAN'
    IN p_so_tien          DECIMAL(12,0),
    IN p_phuong_thuc      VARCHAR(20), -- 'TIEN_MAT' hoặc 'CHUYEN_KHOAN_QR'
    IN p_ma_tham_chieu_nh VARCHAR(80),
    IN p_ghi_chu          VARCHAR(255)
)
BEGIN
    DECLARE v_ma_gd     VARCHAR(30);
    DECLARE v_noi_dung  VARCHAR(255);
    DECLARE v_con_lai   DECIMAL(12,0);
    DECLARE v_tt        VARCHAR(30);
    DECLARE v_hanh_dong VARCHAR(20);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    IF p_loai_gd NOT IN ('THU_COC', 'TAT_TOAN') THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Loai giao dich thu tien chi chap nhan THU_COC hoac TAT_TOAN!';
    END IF;

    IF p_phuong_thuc = 'CHUYEN_KHOAN_QR' AND (p_ma_tham_chieu_nh IS NULL OR TRIM(p_ma_tham_chieu_nh) = '') THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'UC-06: Chuyen khoan QR bat buoc nhap ma tham chieu ngan hang!';
    END IF;

    START TRANSACTION;
        SELECT con_lai, trang_thai INTO v_con_lai, v_tt FROM DonDatSan WHERE ma_don = p_ma_don FOR UPDATE;
        IF v_tt IS NULL THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Khong tim thay don dat san!';
        END IF;
        IF v_tt IN ('DA_HUY', 'KHONG_DEN') THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Khong the thu tien cho don da huy hoac No-show!';
        END IF;
        IF p_so_tien > (v_con_lai + 1000000) THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'UC-06: So tien thu vuot qua sai lech bat thuong so voi cong no con lai!';
        END IF;

        SET v_ma_gd = CONCAT('GD-', DATE_FORMAT(NOW(), '%y%m%d%H%i%s'), '-', RIGHT(UUID_SHORT(), 6));
        SET v_noi_dung = IF(p_phuong_thuc = 'CHUYEN_KHOAN_QR', CONCAT('VIETQR|SANTHANHCONG|', p_loai_gd, '|', p_ma_don, '|', p_so_tien), NULL);

        INSERT INTO ThanhToan (
            ma_gd, ma_don, nguoi_thu, loai_gd, so_tien, phuong_thuc, ma_tham_chieu_nh, noi_dung_qr, ghi_chu
        ) VALUES (
            v_ma_gd, p_ma_don, p_nguoi_thu, p_loai_gd, p_so_tien, p_phuong_thuc, p_ma_tham_chieu_nh, v_noi_dung, p_ghi_chu
        );

        SET v_hanh_dong = IF(p_loai_gd = 'THU_COC', 'XAC_NHAN_COC', 'TAT_TOAN');
        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nguoi_thu, 'DonDatSan', p_ma_don, v_hanh_dong,
            JSON_OBJECT('con_lai_truoc_thu', v_con_lai),
            JSON_OBJECT('ma_gd', v_ma_gd, 'so_tien', p_so_tien, 'phuong_thuc', p_phuong_thuc, 'ma_tham_chieu', p_ma_tham_chieu_nh),
            COALESCE(p_ghi_chu, CONCAT('Xac nhan ', p_loai_gd))
        );
    COMMIT;

    SELECT v_ma_gd AS ma_gd, v_noi_dung AS noi_dung_qr, d.da_coc, d.con_lai, d.trang_thai
      FROM DonDatSan d
     WHERE d.ma_don = p_ma_don;
END //

-- UC-07: Thêm dịch vụ / dụng cụ thi đấu / nước uống vào đơn đặt sân
CREATE PROCEDURE sp_them_dich_vu_don(
    IN p_ma_don   VARCHAR(25),
    IN p_ma_dv    INT,
    IN p_so_luong INT,
    IN p_ghi_chu  VARCHAR(255)
)
BEGIN
    DECLARE v_ma_ct VARCHAR(30);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    START TRANSACTION;
        SET v_ma_ct = CONCAT('CTDV-', DATE_FORMAT(NOW(), '%y%m%d%H%i%s'), '-', RIGHT(UUID_SHORT(), 6));

        INSERT INTO ChiTietDichVu (ma_ct, ma_don, ma_dv, so_luong, don_gia_ban, thanh_tien, ghi_chu)
        VALUES (v_ma_ct, p_ma_don, p_ma_dv, p_so_luong, 0, 0, p_ghi_chu);
    COMMIT;

    SELECT ct.*, dv.ten_dv, dv.so_luong_ton, d.tien_dich_vu, d.tong_tien, d.con_lai
      FROM ChiTietDichVu ct
      JOIN DichVu dv ON dv.ma_dv = ct.ma_dv
      JOIN DonDatSan d ON d.ma_don = ct.ma_don
     WHERE ct.ma_ct = v_ma_ct;
END //

-- UC-07 & QT08: Kiểm đếm trả dụng cụ thuê cuối trận & tự động tính tiền đền bù
CREATE PROCEDURE sp_kiem_dem_tra_do(
    IN p_ma_ct             VARCHAR(30),
    IN p_nguoi_kiem_dem    INT,
    IN p_so_luong_da_tra   INT,
    IN p_so_luong_mat      INT,
    IN p_ghi_chu           VARCHAR(255)
)
BEGIN
    DECLARE v_ma_don        VARCHAR(25);
    DECLARE v_ma_dv         INT;
    DECLARE v_so_luong      INT;
    DECLARE v_don_gia_ban   DECIMAL(12,0);
    DECLARE v_don_gia_bu    DECIMAL(12,0);
    DECLARE v_tt_cu         VARCHAR(20);
    DECLARE v_tien_bu       DECIMAL(12,0) DEFAULT 0;
    DECLARE v_tt_moi        VARCHAR(20);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    START TRANSACTION;
        SELECT ct.ma_don, ct.ma_dv, ct.so_luong, ct.don_gia_ban, ct.trang_thai_tra_do, dv.don_gia_den_bu
          INTO v_ma_don, v_ma_dv, v_so_luong, v_don_gia_ban, v_tt_cu, v_don_gia_bu
          FROM ChiTietDichVu ct
          JOIN DichVu dv ON dv.ma_dv = ct.ma_dv
         WHERE ct.ma_ct = p_ma_ct
         FOR UPDATE;

        IF v_ma_don IS NULL THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Khong tim thay dong chi tiet dich vu!';
        END IF;

        IF v_tt_cu <> 'CHUA_TRA' THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Dung cu nay da duoc kiem dem hoac khong phai do cho thue!';
        END IF;

        IF COALESCE(p_so_luong_da_tra, v_so_luong) < 0 OR COALESCE(p_so_luong_da_tra, v_so_luong) > v_so_luong OR COALESCE(p_so_luong_mat, 0) < 0 THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'So luong tra va so luong mat khong hop le!';
        END IF;

        SET v_tien_bu = COALESCE(p_so_luong_mat, 0) * v_don_gia_bu;
        SET v_tt_moi  = IF(COALESCE(p_so_luong_mat, 0) > 0, 'THIEU_DEN_BU', 'DA_TRA_DU');

        UPDATE ChiTietDichVu
           SET so_luong_da_tra = COALESCE(p_so_luong_da_tra, v_so_luong),
               so_luong_mat = COALESCE(p_so_luong_mat, 0),
               tien_den_bu = v_tien_bu,
               thanh_tien = v_so_luong * v_don_gia_ban + v_tien_bu,
               trang_thai_tra_do = v_tt_moi,
               ghi_chu = COALESCE(p_ghi_chu, ghi_chu)
         WHERE ma_ct = p_ma_ct;

        IF v_tien_bu > 0 THEN
            INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
            VALUES (
                p_nguoi_kiem_dem, 'ChiTietDichVu', p_ma_ct, 'CAP_NHAT',
                JSON_OBJECT('trang_thai_tra_do', v_tt_cu, 'tien_den_bu', 0),
                JSON_OBJECT('trang_thai_tra_do', v_tt_moi, 'so_luong_mat', p_so_luong_mat, 'tien_den_bu', v_tien_bu),
                COALESCE(p_ghi_chu, 'QT08: Phat hien mat/thieu dung cu thue cuoi tran')
            );
        END IF;
    COMMIT;

    SELECT ct.ma_ct, ct.ma_don, ct.trang_thai_tra_do, ct.tien_den_bu, ct.thanh_tien, d.tong_tien, d.con_lai
      FROM ChiTietDichVu ct
      JOIN DonDatSan d ON d.ma_don = ct.ma_don
     WHERE ct.ma_ct = p_ma_ct;
END //

-- UC-08: Nhập kho căng tin / dụng cụ & ghi nhận biến động kho
CREATE PROCEDURE sp_nhap_kho_dich_vu(
    IN p_ma_nd         INT,
    IN p_ma_dv         INT,
    IN p_so_luong_nhap INT,
    IN p_ly_do         TEXT
)
BEGIN
    DECLARE v_ton_cu INT;
    DECLARE v_ten_dv VARCHAR(100);
    DECLARE v_loai   VARCHAR(20);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    IF p_so_luong_nhap <= 0 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'So luong nhap kho phai lon hon 0!';
    END IF;

    START TRANSACTION;
        SELECT ten_dv, loai_dv, so_luong_ton
          INTO v_ten_dv, v_loai, v_ton_cu
          FROM DichVu
         WHERE ma_dv = p_ma_dv
         FOR UPDATE;

        IF v_ten_dv IS NULL OR v_loai = 'DICH_VU' THEN
            SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Mat hang khong ton tai hoac khong quan ly ton kho!';
        END IF;

        UPDATE DichVu
           SET so_luong_ton = so_luong_ton + p_so_luong_nhap
         WHERE ma_dv = p_ma_dv;

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_ma_nd, 'DichVu', CAST(p_ma_dv AS CHAR), 'NHAP_KHO',
            JSON_OBJECT('ten_dv', v_ten_dv, 'so_luong_ton', v_ton_cu),
            JSON_OBJECT('ten_dv', v_ten_dv, 'so_luong_ton', v_ton_cu + p_so_luong_nhap, 'nhap_them', p_so_luong_nhap),
            COALESCE(p_ly_do, 'Nhap kho bo sung')
        );
    COMMIT;

    SELECT * FROM vw_canh_bao_ton_kho WHERE ma_dv = p_ma_dv;
END //

-- UC-09: Lập phiếu bảo trì / sự cố khóa lịch sân & cảnh báo các đơn bị ảnh hưởng
CREATE PROCEDURE sp_ghi_nhan_bao_tri_su_co(
    IN p_ma_san        INT,
    IN p_nguoi_tao     INT,
    IN p_loai_su_co    VARCHAR(20), -- 'BAO_DUONG', 'SUA_CHUA', 'THOI_TIET'
    IN p_tu_thoi_diem  DATETIME,
    IN p_den_thoi_diem DATETIME,
    IN p_chi_phi       DECIMAL(12,0),
    IN p_mo_ta         TEXT
)
BEGIN
    DECLARE v_ma_phieu INT;

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    START TRANSACTION;
        INSERT INTO BaoTriSuCo (
            ma_san, nguoi_tao, loai_su_co, tu_thoi_diem, den_thoi_diem, chi_phi, mo_ta, trang_thai
        ) VALUES (
            p_ma_san, p_nguoi_tao, p_loai_su_co, p_tu_thoi_diem, p_den_thoi_diem, COALESCE(p_chi_phi, 0), p_mo_ta,
            IF(NOW() BETWEEN p_tu_thoi_diem AND p_den_thoi_diem, 'DANG_XU_LY', 'CHO_XU_LY')
        );
        SET v_ma_phieu = LAST_INSERT_ID();

        IF NOW() BETWEEN p_tu_thoi_diem AND p_den_thoi_diem THEN
            UPDATE SanBong SET trang_thai = 'BAO_TRI' WHERE ma_san = p_ma_san;
        END IF;

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nguoi_tao, 'BaoTriSuCo', CAST(v_ma_phieu AS CHAR), 'BAO_TRI', NULL,
            JSON_OBJECT(
                'ma_san', p_ma_san,
                'loai_su_co', p_loai_su_co,
                'tu', DATE_FORMAT(p_tu_thoi_diem, '%Y-%m-%d %H:%i:%s'),
                'den', DATE_FORMAT(p_den_thoi_diem, '%Y-%m-%d %H:%i:%s'),
                'chi_phi', COALESCE(p_chi_phi, 0)
            ),
            COALESCE(p_mo_ta, 'Lap phieu bao tri / su co san')
        );
    COMMIT;

    -- UC-09 Luồng thay thế: Trả về danh sách các đơn đặt sân bị trùng với khung giờ bảo trì để xử lý dời/hoàn cọc QT05
    SELECT
        v_ma_phieu AS ma_phieu_bao_tri,
        d.ma_don,
        d.ten_doi_khach,
        d.sdt_lien_he,
        d.ngay_da,
        d.gio_bat_dau,
        d.gio_ket_thuc,
        d.da_coc,
        d.trang_thai
    FROM DonDatSan d
    WHERE d.ma_san = p_ma_san
      AND d.trang_thai NOT IN ('DA_HUY', 'KHONG_DEN', 'HOAN_THANH')
      AND TIMESTAMP(d.ngay_da, d.gio_bat_dau) < p_den_thoi_diem
      AND TIMESTAMP(d.ngay_da, d.gio_ket_thuc) > p_tu_thoi_diem;
END //

-- UC-10: Lập phiếu bàn giao ca trực / Chốt ca
CREATE PROCEDURE sp_lap_phieu_ban_giao_ca(
    IN p_ngay_truc          DATE,
    IN p_ca_truc            VARCHAR(10), -- 'SANG' hoặc 'TOI'
    IN p_nv_giao            INT,
    IN p_nv_nhan            INT,
    IN p_tien_mat_thuc_kiem DECIMAL(12,0),
    IN p_ghi_chu            TEXT
)
BEGIN
    DECLARE v_tu_dt         DATETIME;
    DECLARE v_den_dt        DATETIME;
    DECLARE v_thu_tm        DECIMAL(12,0) DEFAULT 0;
    DECLARE v_thu_ck        DECIMAL(12,0) DEFAULT 0;
    DECLARE v_hoan_tm       DECIMAL(12,0) DEFAULT 0;
    DECLARE v_hoan_ck       DECIMAL(12,0) DEFAULT 0;
    DECLARE v_chenh_lech    DECIMAL(12,0) DEFAULT 0;
    DECLARE v_chua_tra      INT DEFAULT 0;
    DECLARE v_ton_bong      INT DEFAULT 0;
    DECLARE v_ton_bib       INT DEFAULT 0;
    DECLARE v_ma_ca         VARCHAR(25);

    DECLARE EXIT HANDLER FOR SQLEXCEPTION
    BEGIN
        ROLLBACK;
        RESIGNAL;
    END;

    IF p_ca_truc = 'SANG' THEN
        SET v_tu_dt  = TIMESTAMP(p_ngay_truc, '00:00:00');
        SET v_den_dt = TIMESTAMP(p_ngay_truc, '14:29:59');
    ELSEIF p_ca_truc = 'TOI' THEN
        SET v_tu_dt  = TIMESTAMP(p_ngay_truc, '14:30:00');
        SET v_den_dt = TIMESTAMP(p_ngay_truc, '23:59:59');
    ELSE
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Ca truc chi chap nhan SANG hoac TOI!';
    END IF;

    SELECT
        COALESCE(SUM(CASE WHEN loai_gd IN ('THU_COC', 'TAT_TOAN') AND phuong_thuc = 'TIEN_MAT' THEN so_tien ELSE 0 END), 0),
        COALESCE(SUM(CASE WHEN loai_gd IN ('THU_COC', 'TAT_TOAN') AND phuong_thuc = 'CHUYEN_KHOAN_QR' THEN so_tien ELSE 0 END), 0),
        COALESCE(SUM(CASE WHEN loai_gd = 'HOAN_COC' AND phuong_thuc = 'TIEN_MAT' THEN so_tien ELSE 0 END), 0),
        COALESCE(SUM(CASE WHEN loai_gd = 'HOAN_COC' AND phuong_thuc = 'CHUYEN_KHOAN_QR' THEN so_tien ELSE 0 END), 0)
      INTO v_thu_tm, v_thu_ck, v_hoan_tm, v_hoan_ck
      FROM ThanhToan
     WHERE thoi_diem BETWEEN v_tu_dt AND v_den_dt;

    SET v_chenh_lech = p_tien_mat_thuc_kiem - (v_thu_tm - v_hoan_tm);

    -- UC-10 Luồng thay thế: Nếu lệch tiền két bắt buộc giải trình rõ ràng
    IF v_chenh_lech <> 0 AND (p_ghi_chu IS NULL OR TRIM(p_ghi_chu) = '') THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'UC-10: Co chenh lech tien mat trong ket, bat buoc nhap ghi chu giai trinh truoc khi chot ca!';
    END IF;

    SELECT COUNT(*)
      INTO v_chua_tra
      FROM ChiTietDichVu ct
      JOIN DonDatSan d ON d.ma_don = ct.ma_don
     WHERE d.ngay_da = p_ngay_truc
       AND ct.trang_thai_tra_do = 'CHUA_TRA';

    SELECT COALESCE(MAX(CASE WHEN ma_dv = 1 THEN so_luong_ton END), 0),
           COALESCE(MAX(CASE WHEN ma_dv = 2 THEN so_luong_ton END), 0)
      INTO v_ton_bong, v_ton_bib
      FROM DichVu
     WHERE ma_dv IN (1, 2);

    SET v_ma_ca = CONCAT('CA-', DATE_FORMAT(p_ngay_truc, '%Y%m%d'), '-', p_ca_truc);

    START TRANSACTION;
        INSERT INTO BanGiaoCa (
            ma_ca, nv_giao, nv_nhan, ngay_truc, ca_truc,
            tong_thu_tien_mat, tong_thu_chuyen_khoan, tong_hoan_coc_tien_mat, tong_hoan_coc_ck,
            tien_mat_thuc_kiem, chenh_lech, ton_bong_con, ton_bib_con, trang_thai, ghi_chu
        ) VALUES (
            v_ma_ca, p_nv_giao, p_nv_nhan, p_ngay_truc, p_ca_truc,
            v_thu_tm, v_thu_ck, v_hoan_tm, v_hoan_ck,
            p_tien_mat_thuc_kiem, v_chenh_lech, v_ton_bong, v_ton_bib, 'DA_CHOT',
            IF(v_chua_tra > 0, CONCAT(COALESCE(CONCAT(p_ghi_chu, ' | '), ''), 'Cảnh báo: Còn ', v_chua_tra, ' dòng dụng cụ thuê chưa trả'), p_ghi_chu)
        );

        INSERT INTO NhatKyThaoTac (ma_nd, doi_tuong, ma_doi_tuong, hanh_dong, du_lieu_cu, du_lieu_moi, ly_do)
        VALUES (
            p_nv_giao, 'BanGiaoCa', v_ma_ca, 'CHOT_CA', NULL,
            JSON_OBJECT(
                'thu_tm', v_thu_tm,
                'thu_ck', v_thu_ck,
                'thuc_kiem', p_tien_mat_thuc_kiem,
                'chenh_lech', v_chenh_lech,
                'do_chua_tra', v_chua_tra
            ),
            COALESCE(p_ghi_chu, CONCAT('Chot ', p_ca_truc, ' ngay ', DATE_FORMAT(p_ngay_truc, '%d/%m/%Y')))
        );
    COMMIT;

    SELECT *, v_chua_tra AS so_dung_cu_chua_tra FROM vw_doi_soat_ban_giao_ca WHERE ma_ca = v_ma_ca;
END //

-- UC-11: Báo cáo thống kê doanh thu, giờ sử dụng (G_SD) & tỷ lệ lấp đầy (T_LD)
CREATE PROCEDURE sp_bao_cao_doanh_thu_cong_suat(
    IN p_tu_ngay  DATE,
    IN p_den_ngay DATE,
    IN p_ma_san   INT -- NULL: Toàn cụm 03 sân
)
BEGIN
    DECLARE v_so_ngay          INT;
    DECLARE v_cong_suat_ngay   DECIMAL(10,2);
    DECLARE v_cong_suat_ky     DECIMAL(10,2);

    SET v_so_ngay = DATEDIFF(p_den_ngay, p_tu_ngay) + 1;
    IF v_so_ngay <= 0 THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Khoang ngay bao cao khong hop le!';
    END IF;

    SET v_cong_suat_ngay = fn_lay_tham_so_so('CONG_SUAT_KHA_DUNG_GIO_NGAY', 52.5);
    IF p_ma_san IS NOT NULL THEN
        SET v_cong_suat_ngay = ROUND(v_cong_suat_ngay / 3.0, 2);
    END IF;
    SET v_cong_suat_ky = v_cong_suat_ngay * v_so_ngay;

    -- Kết quả 1: Tổng hợp KPI trong kỳ
    SELECT
        p_tu_ngay AS tu_ngay,
        p_den_ngay AS den_ngay,
        COALESCE(CAST(p_ma_san AS CHAR), 'TOAN_CUM_3_SAN') AS pham_vi_san,
        COUNT(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN 1 END) AS so_luot_thi_dau,
        COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN GREATEST(0, d.tien_san - d.giam_gia) ELSE 0 END), 0) AS doanh_thu_tien_san,
        COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN d.tien_dich_vu ELSE 0 END), 0) AS doanh_thu_dich_vu,
        COALESCE(SUM(CASE WHEN d.trang_thai IN ('KHONG_DEN', 'DA_HUY') THEN d.da_coc ELSE 0 END), 0) AS doanh_thu_giu_coc,
        COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN d.tong_tien
                          WHEN d.trang_thai IN ('KHONG_DEN', 'DA_HUY') THEN d.da_coc ELSE 0 END), 0) AS tong_doanh_thu,
        ROUND(COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH')
                                THEN TIME_TO_SEC(TIMEDIFF(d.gio_ket_thuc, d.gio_bat_dau)) / 3600.0 ELSE 0 END), 0), 2) AS tong_gio_su_dung_G_SD,
        v_cong_suat_ky AS cong_suat_kha_dung_gio,
        ROUND((COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH')
                                 THEN TIME_TO_SEC(TIMEDIFF(d.gio_ket_thuc, d.gio_bat_dau)) / 3600.0 ELSE 0 END), 0) / v_cong_suat_ky) * 100.0, 2) AS ty_le_lap_day_T_LD_pct
    FROM DonDatSan d
    WHERE d.ngay_da BETWEEN p_tu_ngay AND p_den_ngay
      AND (p_ma_san IS NULL OR d.ma_san = p_ma_san);

    -- Kết quả 2: Chi tiết theo từng ngày trong kỳ (lọc theo sân nếu có truyền p_ma_san)
    SELECT
        d.ngay_da AS ngay,
        COUNT(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN 1 END) AS so_luot_thi_dau,
        COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN GREATEST(0, d.tien_san - d.giam_gia) ELSE 0 END), 0) AS doanh_thu_tien_san,
        COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH') THEN d.tien_dich_vu ELSE 0 END), 0) AS doanh_thu_dich_vu,
        COALESCE(SUM(CASE WHEN d.trang_thai IN ('KHONG_DEN', 'DA_HUY') THEN d.da_coc ELSE 0 END), 0) AS doanh_thu_giu_coc,
        ROUND(COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH')
                                THEN TIME_TO_SEC(TIMEDIFF(d.gio_ket_thuc, d.gio_bat_dau)) / 3600.0 ELSE 0 END), 0), 2) AS tong_gio_su_dung_G_SD,
        v_cong_suat_ngay AS cong_suat_kha_dung_ngay,
        ROUND((COALESCE(SUM(CASE WHEN d.trang_thai IN ('DANG_THI_DAU', 'HOAN_THANH')
                                 THEN TIME_TO_SEC(TIMEDIFF(d.gio_ket_thuc, d.gio_bat_dau)) / 3600.0 ELSE 0 END), 0) / v_cong_suat_ngay) * 100.0, 2) AS ty_le_lap_day_T_LD_pct
    FROM DonDatSan d
    WHERE d.ngay_da BETWEEN p_tu_ngay AND p_den_ngay
      AND (p_ma_san IS NULL OR d.ma_san = p_ma_san)
    GROUP BY d.ngay_da
    ORDER BY d.ngay_da;
END //

-- UC-12: Tra cứu nhật ký thao tác kiểm soát thất thoát (chặn quyền NV)
CREATE PROCEDURE sp_tra_cuu_nhat_ky(
    IN p_ma_nd_xem     INT,
    IN p_ma_nd_loc     INT,
    IN p_hanh_dong_loc VARCHAR(30),
    IN p_ma_doi_tuong  VARCHAR(50),
    IN p_tu_ngay       DATETIME,
    IN p_den_ngay      DATETIME
)
BEGIN
    DECLARE v_vai_tro VARCHAR(10);

    SELECT vai_tro INTO v_vai_tro FROM NguoiDung WHERE ma_nd = p_ma_nd_xem AND trang_thai = TRUE;
    IF v_vai_tro IS NULL OR v_vai_tro NOT IN ('QL', 'KT') THEN
        SIGNAL SQLSTATE '45000'
            SET MESSAGE_TEXT = 'UC-12: Nhan vien truc san khong co quyen truy cap nhat ky kiem soat!';
    END IF;

    SELECT *
      FROM vw_nhat_ky_kiem_soat_that_thoat
     WHERE (p_ma_nd_loc IS NULL OR ma_nd = p_ma_nd_loc)
       AND (p_hanh_dong_loc IS NULL OR hanh_dong = p_hanh_dong_loc)
       AND (p_ma_doi_tuong IS NULL OR ma_doi_tuong = p_ma_doi_tuong)
       AND (p_tu_ngay IS NULL OR thoi_diem >= p_tu_ngay)
       AND (p_den_ngay IS NULL OR thoi_diem <= p_den_ngay)
       AND (v_vai_tro = 'QL' OR hanh_dong IN ('XAC_NHAN_COC', 'TAT_TOAN', 'HUY_DON', 'GIAM_GIA', 'SUA_GIA', 'CHOT_CA'));
END //

DELIMITER ;
