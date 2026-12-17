/* =====================================================================
   ĐỀ TÀI : HỆ THỐNG QUẢN LÝ THƯ VIỆN SỐ & MƯỢN TRẢ SÁCH
   HỌC PHẦN: HỆ QUẢN TRỊ CƠ SỞ DỮ LIỆU (SQL Server)
   TRƯỞNG NHÓM (MSSV): 140124005
   CÁCH CHẠY: Mở bằng SSMS, bấm Execute (F5) một lần từ trên xuống dưới.

   THAM SỐ HÓA THEO MSSV (mọi đối tượng đều có hậu tố _140124005):
     - Số sách mượn tối đa cùng lúc : 5 cuốn  (fn_GioiHanMuon_140124005)
     - Mức phạt mỗi ngày trả trễ     : 2.000 VNĐ (fn_MucPhatMoiNgay_140124005)

   MỤC LỤC
     PHẦN 1. Tạo Database
     PHẦN 2. Tạo Bảng + Ràng buộc (PK, FK-CASCADE, CHECK, UNIQUE, DEFAULT)
     PHẦN 3. Functions
     PHẦN 4. Views
     PHẦN 5. Stored Procedures
     PHẦN 6. Triggers
     PHẦN 7. Dữ liệu mẫu (DML)
     PHẦN 8. Truy vấn nâng cao (JOIN, Subquery)
     PHẦN 9. Index + Execution Plan
     PHẦN 10. Phân quyền
     PHẦN 11. Kiểm thử SP / Trigger
     PHẦN 12. Backup / Restore
   ===================================================================== */

SET QUOTED_IDENTIFIER ON;
SET ANSI_NULLS ON;
GO

/* =====================================================================
   PHẦN 1. TẠO DATABASE
   ===================================================================== */
USE master;
GO
IF DB_ID(N'ThuVienSo_140124005') IS NOT NULL
BEGIN
    ALTER DATABASE ThuVienSo_140124005 SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    DROP DATABASE ThuVienSo_140124005;
END
GO
CREATE DATABASE ThuVienSo_140124005;
GO
USE ThuVienSo_140124005;
GO

/* =====================================================================
   PHẦN 2. TẠO BẢNG VÀ RÀNG BUỘC TOÀN VẸN
   ===================================================================== */

-- 2.1 Thể loại sách
CREATE TABLE dbo.TheLoai (
    MaTheLoai   INT IDENTITY(1,1) NOT NULL,
    TenTheLoai  NVARCHAR(100)     NOT NULL,
    CONSTRAINT PK_TheLoai PRIMARY KEY (MaTheLoai),
    CONSTRAINT UQ_TheLoai_Ten UNIQUE (TenTheLoai)
);
GO

-- 2.2 Tác giả
CREATE TABLE dbo.TacGia (
    MaTacGia    INT IDENTITY(1,1) NOT NULL,
    TenTacGia   NVARCHAR(100)     NOT NULL,
    QuocTich    NVARCHAR(50)      NOT NULL
        CONSTRAINT DF_TacGia_QuocTich DEFAULT N'Việt Nam',
    CONSTRAINT PK_TacGia PRIMARY KEY (MaTacGia)
);
GO

-- 2.3 Sách
CREATE TABLE dbo.Sach (
    MaSach      VARCHAR(10)    NOT NULL,
    TenSach     NVARCHAR(200)  NOT NULL,
    MaTheLoai   INT            NOT NULL,
    NamXuatBan  INT            NOT NULL,
    SoLuongTong INT            NOT NULL CONSTRAINT DF_Sach_SoLuongTong DEFAULT 1,
    SoLuongCon  INT            NOT NULL CONSTRAINT DF_Sach_SoLuongCon  DEFAULT 1,
    GiaBia      DECIMAL(12,0)  NOT NULL CONSTRAINT DF_Sach_GiaBia      DEFAULT 0,
    CONSTRAINT PK_Sach PRIMARY KEY (MaSach),
    CONSTRAINT FK_Sach_TheLoai FOREIGN KEY (MaTheLoai)
        REFERENCES dbo.TheLoai(MaTheLoai) ON UPDATE CASCADE ON DELETE NO ACTION,
    CONSTRAINT CK_Sach_NamXB   CHECK (NamXuatBan BETWEEN 1900 AND 2100),
    CONSTRAINT CK_Sach_SoLuong CHECK (SoLuongTong >= 0 AND SoLuongCon BETWEEN 0 AND SoLuongTong),
    CONSTRAINT CK_Sach_GiaBia  CHECK (GiaBia >= 0)
);
GO

-- 2.4 Sách - Tác giả (quan hệ nhiều-nhiều)
CREATE TABLE dbo.SachTacGia (
    MaSach    VARCHAR(10) NOT NULL,
    MaTacGia  INT         NOT NULL,
    CONSTRAINT PK_SachTacGia PRIMARY KEY (MaSach, MaTacGia),
    CONSTRAINT FK_STG_Sach   FOREIGN KEY (MaSach)
        REFERENCES dbo.Sach(MaSach)     ON UPDATE CASCADE ON DELETE CASCADE,
    CONSTRAINT FK_STG_TacGia FOREIGN KEY (MaTacGia)
        REFERENCES dbo.TacGia(MaTacGia) ON UPDATE CASCADE ON DELETE CASCADE
);
GO

-- 2.5 Sinh viên
CREATE TABLE dbo.SinhVien (
    MaSV         VARCHAR(10)    NOT NULL,
    HoTen        NVARCHAR(100)  NOT NULL,
    NgaySinh     DATE           NOT NULL,
    Email        VARCHAR(100)   NOT NULL,
    SoDienThoai  VARCHAR(11)    NOT NULL,
    TrangThai    NVARCHAR(20)   NOT NULL CONSTRAINT DF_SV_TrangThai DEFAULT N'Hoạt động',
    CONSTRAINT PK_SinhVien PRIMARY KEY (MaSV),
    CONSTRAINT UQ_SinhVien_Email UNIQUE (Email),
    CONSTRAINT CK_SV_Email     CHECK (Email LIKE '%_@_%._%'),
    CONSTRAINT CK_SV_SDT       CHECK (SoDienThoai LIKE '0%' AND LEN(SoDienThoai) BETWEEN 10 AND 11),
    CONSTRAINT CK_SV_NgaySinh  CHECK (NgaySinh <= CAST(GETDATE() AS DATE)),
    CONSTRAINT CK_SV_TrangThai CHECK (TrangThai IN (N'Hoạt động', N'Khóa'))
);
GO

-- 2.6 Phiếu mượn
CREATE TABLE dbo.PhieuMuon (
    MaPhieu   INT IDENTITY(1,1) NOT NULL,
    MaSV      VARCHAR(10)       NOT NULL,
    NgayMuon  DATE              NOT NULL CONSTRAINT DF_PM_NgayMuon DEFAULT CAST(GETDATE() AS DATE),
    HanTra    DATE              NOT NULL,
    CONSTRAINT PK_PhieuMuon PRIMARY KEY (MaPhieu),
    CONSTRAINT FK_PM_SinhVien FOREIGN KEY (MaSV)
        REFERENCES dbo.SinhVien(MaSV) ON UPDATE CASCADE ON DELETE NO ACTION,
    CONSTRAINT CK_PM_HanTra CHECK (HanTra >= NgayMuon)
);
GO

-- 2.7 Chi tiết phiếu mượn (NgayTra = NULL nghĩa là chưa trả)
CREATE TABLE dbo.ChiTietPhieuMuon (
    MaPhieu   INT           NOT NULL,
    MaSach    VARCHAR(10)   NOT NULL,
    NgayTra   DATE          NULL,
    TienPhat  DECIMAL(12,0) NOT NULL CONSTRAINT DF_CT_TienPhat DEFAULT 0,
    CONSTRAINT PK_ChiTietPhieuMuon PRIMARY KEY (MaPhieu, MaSach),
    CONSTRAINT FK_CT_PhieuMuon FOREIGN KEY (MaPhieu)
        REFERENCES dbo.PhieuMuon(MaPhieu) ON UPDATE CASCADE ON DELETE CASCADE,
    CONSTRAINT FK_CT_Sach FOREIGN KEY (MaSach)
        REFERENCES dbo.Sach(MaSach) ON UPDATE CASCADE ON DELETE NO ACTION,
    CONSTRAINT CK_CT_TienPhat CHECK (TienPhat >= 0)
);
GO

/* =====================================================================
   PHẦN 3. USER-DEFINED FUNCTIONS
   ===================================================================== */

-- 3.1 Số sách tối đa được mượn cùng lúc (tham số hóa)
CREATE FUNCTION dbo.fn_GioiHanMuon_140124005()
RETURNS INT
AS
BEGIN
    RETURN 5;
END
GO

-- 3.2 Mức phạt mỗi ngày trả trễ (tham số hóa)
CREATE FUNCTION dbo.fn_MucPhatMoiNgay_140124005()
RETURNS DECIMAL(12,0)
AS
BEGIN
    RETURN 2000;
END
GO

-- 3.3 Tính tiền phạt = số ngày trễ x mức phạt/ngày
CREATE FUNCTION dbo.fn_TinhTienPhat_140124005 (@HanTra DATE, @NgayTra DATE)
RETURNS DECIMAL(12,0)
AS
BEGIN
    RETURN (CASE
                WHEN @NgayTra > @HanTra
                    THEN DATEDIFF(DAY, @HanTra, @NgayTra) * dbo.fn_MucPhatMoiNgay_140124005()
                ELSE 0
            END);
END
GO

-- 3.4 Đếm số sách sinh viên đang mượn (chưa trả)
CREATE FUNCTION dbo.fn_SoSachDangMuon_140124005 (@MaSV VARCHAR(10))
RETURNS INT
AS
BEGIN
    RETURN (SELECT COUNT(*)
            FROM dbo.ChiTietPhieuMuon ct
            JOIN dbo.PhieuMuon pm ON pm.MaPhieu = ct.MaPhieu
            WHERE pm.MaSV = @MaSV AND ct.NgayTra IS NULL);
END
GO

/* =====================================================================
   PHẦN 4. VIEWS
   ===================================================================== */

-- 4.1 Top 10 sách được mượn nhiều nhất
CREATE VIEW dbo.vw_SachMuonNhieuNhat_140124005
AS
SELECT TOP (10)
       s.MaSach, s.TenSach, tl.TenTheLoai, COUNT(*) AS SoLanMuon
FROM dbo.ChiTietPhieuMuon ct
JOIN dbo.Sach s     ON s.MaSach = ct.MaSach
JOIN dbo.TheLoai tl ON tl.MaTheLoai = s.MaTheLoai
GROUP BY s.MaSach, s.TenSach, tl.TenTheLoai
ORDER BY COUNT(*) DESC;
GO

-- 4.2 View bảo mật: che một phần email và số điện thoại của sinh viên
CREATE VIEW dbo.vw_SinhVien_BaoMat_140124005
AS
SELECT MaSV, HoTen, TrangThai,
       LEFT(Email, 2) + '***' + SUBSTRING(Email, CHARINDEX('@', Email), 100) AS EmailAn,
       LEFT(SoDienThoai, 3) + '****' + RIGHT(SoDienThoai, 3)                 AS SDTAn
FROM dbo.SinhVien;
GO

-- 4.3 Danh sách sách đang được mượn (chưa trả) kèm số ngày quá hạn
CREATE VIEW dbo.vw_SachDangMuon_140124005
AS
SELECT sv.MaSV, sv.HoTen, s.MaSach, s.TenSach, pm.MaPhieu, pm.NgayMuon, pm.HanTra,
       CASE WHEN CAST(GETDATE() AS DATE) > pm.HanTra
            THEN DATEDIFF(DAY, pm.HanTra, CAST(GETDATE() AS DATE)) ELSE 0 END AS SoNgayQuaHan
FROM dbo.ChiTietPhieuMuon ct
JOIN dbo.PhieuMuon pm ON pm.MaPhieu = ct.MaPhieu
JOIN dbo.SinhVien sv  ON sv.MaSV = pm.MaSV
JOIN dbo.Sach s       ON s.MaSach = ct.MaSach
WHERE ct.NgayTra IS NULL;
GO

/* =====================================================================
   PHẦN 5. STORED PROCEDURES
   ===================================================================== */

-- 5.1 Mượn sách (Transaction + TRY/CATCH + tham số OUTPUT)
CREATE PROCEDURE dbo.sp_MuonSach_140124005
    @MaSV        VARCHAR(10),
    @MaSach      VARCHAR(10),
    @SoNgayMuon  INT = 14,
    @MaPhieu     INT           OUTPUT,
    @ThongBao    NVARCHAR(300) OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    SET @MaPhieu  = NULL;
    SET @ThongBao = N'';

    BEGIN TRY
        IF @SoNgayMuon NOT BETWEEN 1 AND 30
        BEGIN
            SET @ThongBao = N'Số ngày mượn phải từ 1 đến 30.';
            RETURN;
        END

        IF NOT EXISTS (SELECT 1 FROM dbo.SinhVien WHERE MaSV = @MaSV AND TrangThai = N'Hoạt động')
        BEGIN
            SET @ThongBao = N'Sinh viên không tồn tại hoặc đang bị khóa thẻ.';
            RETURN;
        END

        IF NOT EXISTS (SELECT 1 FROM dbo.Sach WHERE MaSach = @MaSach)
        BEGIN
            SET @ThongBao = N'Mã sách không tồn tại.';
            RETURN;
        END

        IF (SELECT SoLuongCon FROM dbo.Sach WHERE MaSach = @MaSach) <= 0
        BEGIN
            SET @ThongBao = N'Sách đã được mượn hết.';
            RETURN;
        END

        BEGIN TRANSACTION;
            INSERT INTO dbo.PhieuMuon (MaSV, NgayMuon, HanTra)
            VALUES (@MaSV, CAST(GETDATE() AS DATE),
                    DATEADD(DAY, @SoNgayMuon, CAST(GETDATE() AS DATE)));

            SET @MaPhieu = SCOPE_IDENTITY();

            -- Trigger sẽ kiểm tra giới hạn 5 cuốn và trừ tồn kho
            INSERT INTO dbo.ChiTietPhieuMuon (MaPhieu, MaSach)
            VALUES (@MaPhieu, @MaSach);
        COMMIT TRANSACTION;

        SET @ThongBao = N'Mượn sách thành công. Mã phiếu: ' + CAST(@MaPhieu AS NVARCHAR(10));
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        SET @MaPhieu  = NULL;
        SET @ThongBao = N'Lỗi: ' + ERROR_MESSAGE();
    END CATCH
END
GO

-- 5.2 Trả sách và tính tiền phạt
CREATE PROCEDURE dbo.sp_TraSach_140124005
    @MaPhieu   INT,
    @MaSach    VARCHAR(10),
    @NgayTra   DATE = NULL,              -- NULL = trả hôm nay
    @TienPhat  DECIMAL(12,0) OUTPUT,
    @ThongBao  NVARCHAR(300) OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;
    SET @TienPhat = 0;
    SET @ThongBao = N'';
    IF @NgayTra IS NULL SET @NgayTra = CAST(GETDATE() AS DATE);

    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.ChiTietPhieuMuon
                       WHERE MaPhieu = @MaPhieu AND MaSach = @MaSach AND NgayTra IS NULL)
        BEGIN
            SET @ThongBao = N'Không tìm thấy sách đang mượn trong phiếu này (hoặc đã trả rồi).';
            RETURN;
        END

        IF @NgayTra < (SELECT NgayMuon FROM dbo.PhieuMuon WHERE MaPhieu = @MaPhieu)
        BEGIN
            SET @ThongBao = N'Ngày trả không được nhỏ hơn ngày mượn.';
            RETURN;
        END

        BEGIN TRANSACTION;
            UPDATE ct
            SET ct.NgayTra  = @NgayTra,
                ct.TienPhat = dbo.fn_TinhTienPhat_140124005(pm.HanTra, @NgayTra)
            FROM dbo.ChiTietPhieuMuon ct
            JOIN dbo.PhieuMuon pm ON pm.MaPhieu = ct.MaPhieu
            WHERE ct.MaPhieu = @MaPhieu AND ct.MaSach = @MaSach;
            -- Trigger trg_TraSach sẽ cộng lại tồn kho
        COMMIT TRANSACTION;

        SELECT @TienPhat = TienPhat
        FROM dbo.ChiTietPhieuMuon
        WHERE MaPhieu = @MaPhieu AND MaSach = @MaSach;

        SET @ThongBao = N'Trả sách thành công. Tiền phạt: ' + CAST(@TienPhat AS NVARCHAR(20)) + N' VNĐ';
    END TRY
    BEGIN CATCH
        IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
        SET @TienPhat = 0;
        SET @ThongBao = N'Lỗi: ' + ERROR_MESSAGE();
    END CATCH
END
GO

-- 5.3 Tính tổng tiền phạt (tạm tính đến hôm nay nếu chưa trả) của một phiếu mượn
CREATE PROCEDURE dbo.sp_TinhTienPhat_140124005
    @MaPhieu       INT,
    @TongTienPhat  DECIMAL(12,0) OUTPUT,
    @ThongBao      NVARCHAR(300) OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET @TongTienPhat = 0;
    SET @ThongBao = N'';

    BEGIN TRY
        IF NOT EXISTS (SELECT 1 FROM dbo.PhieuMuon WHERE MaPhieu = @MaPhieu)
        BEGIN
            SET @ThongBao = N'Phiếu mượn không tồn tại.';
            RETURN;
        END

        SELECT @TongTienPhat = ISNULL(SUM(
                   dbo.fn_TinhTienPhat_140124005(pm.HanTra, ISNULL(ct.NgayTra, CAST(GETDATE() AS DATE)))
               ), 0)
        FROM dbo.ChiTietPhieuMuon ct
        JOIN dbo.PhieuMuon pm ON pm.MaPhieu = ct.MaPhieu
        WHERE ct.MaPhieu = @MaPhieu;

        SET @ThongBao = N'Tổng tiền phạt của phiếu ' + CAST(@MaPhieu AS NVARCHAR(10))
                      + N': ' + CAST(@TongTienPhat AS NVARCHAR(20)) + N' VNĐ';
    END TRY
    BEGIN CATCH
        SET @TongTienPhat = 0;
        SET @ThongBao = N'Lỗi: ' + ERROR_MESSAGE();
    END CATCH
END
GO

-- 5.4 Thống kê sách đang bị trả quá hạn
CREATE PROCEDURE dbo.sp_ThongKeQuaHan_140124005
AS
BEGIN
    SET NOCOUNT ON;
    SELECT v.MaSV, v.HoTen, v.TenSach, v.HanTra, v.SoNgayQuaHan,
           dbo.fn_TinhTienPhat_140124005(v.HanTra, CAST(GETDATE() AS DATE)) AS TienPhatTamTinh
    FROM dbo.vw_SachDangMuon_140124005 v
    WHERE v.SoNgayQuaHan > 0
    ORDER BY v.SoNgayQuaHan DESC;
END
GO

/* =====================================================================
   PHẦN 6. TRIGGERS
   ===================================================================== */

-- 6.1 Khi thêm chi tiết mượn: chặn nếu vượt 5 cuốn, đồng thời trừ tồn kho
CREATE TRIGGER dbo.trg_GioiHanMuon_140124005
ON dbo.ChiTietPhieuMuon
AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;

    IF EXISTS (
        SELECT 1
        FROM dbo.ChiTietPhieuMuon ct
        JOIN dbo.PhieuMuon pm ON pm.MaPhieu = ct.MaPhieu
        WHERE ct.NgayTra IS NULL
          AND pm.MaSV IN (SELECT pm2.MaSV
                          FROM inserted i
                          JOIN dbo.PhieuMuon pm2 ON pm2.MaPhieu = i.MaPhieu)
        GROUP BY pm.MaSV
        HAVING COUNT(*) > dbo.fn_GioiHanMuon_140124005()
    )
    BEGIN
        DECLARE @msg NVARCHAR(200) =
            CONCAT(N'Sinh viên không được mượn quá ', dbo.fn_GioiHanMuon_140124005(), N' cuốn sách cùng lúc.');
        ROLLBACK TRANSACTION;
        THROW 50001, @msg, 1;
    END

    -- Trừ tồn kho cho các sách vừa được mượn (chưa trả)
    UPDATE s
    SET s.SoLuongCon = s.SoLuongCon - x.SoLuong
    FROM dbo.Sach s
    JOIN (SELECT MaSach, COUNT(*) AS SoLuong
          FROM inserted
          WHERE NgayTra IS NULL
          GROUP BY MaSach) x ON x.MaSach = s.MaSach;
END
GO

-- 6.2 Khi cập nhật ngày trả: cộng lại tồn kho
CREATE TRIGGER dbo.trg_TraSach_140124005
ON dbo.ChiTietPhieuMuon
AFTER UPDATE
AS
BEGIN
    SET NOCOUNT ON;

    IF UPDATE(NgayTra)
    BEGIN
        UPDATE s
        SET s.SoLuongCon = s.SoLuongCon + x.SoLuong
        FROM dbo.Sach s
        JOIN (SELECT i.MaSach, COUNT(*) AS SoLuong
              FROM inserted i
              JOIN deleted d ON d.MaPhieu = i.MaPhieu AND d.MaSach = i.MaSach
              WHERE d.NgayTra IS NULL AND i.NgayTra IS NOT NULL
              GROUP BY i.MaSach) x ON x.MaSach = s.MaSach;
    END
END
GO

/* =====================================================================
   PHẦN 7. DỮ LIỆU MẪU (DML)
   (Chèn sau khi tạo Trigger nên tồn kho được tự động cập nhật)
   ===================================================================== */

INSERT INTO dbo.TheLoai (TenTheLoai) VALUES
    (N'Công nghệ thông tin'), (N'Văn học'), (N'Kinh tế'),
    (N'Khoa học'), (N'Kỹ năng sống');

INSERT INTO dbo.TacGia (TenTacGia, QuocTich) VALUES
    (N'Nguyễn Văn Ba', DEFAULT),
    (N'Tô Hoài', DEFAULT),
    (N'Ngô Tất Tố', DEFAULT),
    (N'N. Gregory Mankiw', N'Mỹ'),
    (N'Stephen Hawking', N'Anh'),
    (N'Dale Carnegie', N'Mỹ'),
    (N'Paulo Coelho', N'Brazil'),
    (N'Philip Kotler', N'Mỹ');

-- SoLuongCon ban đầu = SoLuongTong
INSERT INTO dbo.Sach (MaSach, TenSach, MaTheLoai, NamXuatBan, SoLuongTong, SoLuongCon, GiaBia) VALUES
    ('S001', N'Hệ quản trị cơ sở dữ liệu SQL Server', 1, 2020, 3, 3, 120000),
    ('S002', N'Lập trình C# căn bản',                 1, 2019, 3, 3, 110000),
    ('S003', N'Cấu trúc dữ liệu và giải thuật',       1, 2018, 3, 3, 135000),
    ('S004', N'Dế Mèn phiêu lưu ký',                  2, 2015, 3, 3,  60000),
    ('S005', N'Tắt đèn',                              2, 2014, 3, 3,  55000),
    ('S006', N'Nguyên lý kinh tế vi mô',              3, 2021, 3, 3, 150000),
    ('S007', N'Marketing căn bản',                    3, 2017, 3, 3, 140000),
    ('S008', N'Lược sử thời gian',                    4, 2016, 3, 3, 130000),
    ('S009', N'Đắc nhân tâm',                         5, 2013, 3, 3,  90000),
    ('S010', N'Nhà giả kim',                          2, 2012, 2, 2,  80000);

INSERT INTO dbo.SachTacGia (MaSach, MaTacGia) VALUES
    ('S001',1), ('S002',1), ('S003',1), ('S004',2), ('S005',3),
    ('S006',4), ('S007',8), ('S008',5), ('S009',6), ('S010',7);

INSERT INTO dbo.SinhVien (MaSV, HoTen, NgaySinh, Email, SoDienThoai, TrangThai) VALUES
    ('140124005', N'Nguyễn Văn An',  '2004-03-15', 'an.nv@tvu.edu.vn',   '0901234567', DEFAULT),
    ('140124006', N'Trần Thị Bình',  '2004-07-21', 'binh.tt@tvu.edu.vn', '0912345678', DEFAULT),
    ('140124007', N'Lê Hoàng Cường', '2003-11-02', 'cuong.lh@tvu.edu.vn','0923456789', DEFAULT),
    ('140124008', N'Phạm Minh Dũng', '2004-01-30', 'dung.pm@tvu.edu.vn', '0934567890', DEFAULT),
    ('140124009', N'Võ Thị Em',      '2004-09-09', 'em.vt@tvu.edu.vn',   '0945678901', DEFAULT),
    ('140124010', N'Huỳnh Gia Phát', '2003-05-18', 'phat.hg@tvu.edu.vn', '0956789012', N'Khóa');

-- Phiếu mượn mẫu (MaPhieu = 1..4)
INSERT INTO dbo.PhieuMuon (MaSV, NgayMuon, HanTra) VALUES
    ('140124005', CAST(DATEADD(DAY,-30,GETDATE()) AS DATE), CAST(DATEADD(DAY,-16,GETDATE()) AS DATE)),
    ('140124006', CAST(DATEADD(DAY, -5,GETDATE()) AS DATE), CAST(DATEADD(DAY,  9,GETDATE()) AS DATE)),
    ('140124007', CAST(DATEADD(DAY,-20,GETDATE()) AS DATE), CAST(DATEADD(DAY, -6,GETDATE()) AS DATE)),
    ('140124008', CAST(DATEADD(DAY, -3,GETDATE()) AS DATE), CAST(DATEADD(DAY, 11,GETDATE()) AS DATE));

INSERT INTO dbo.ChiTietPhieuMuon (MaPhieu, MaSach, NgayTra, TienPhat) VALUES
    (1, 'S001', CAST(DATEADD(DAY,-10,GETDATE()) AS DATE), 12000),  -- đã trả trễ 6 ngày
    (1, 'S002', NULL, 0),                                           -- chưa trả, đã quá hạn
    (2, 'S003', NULL, 0),
    (2, 'S004', NULL, 0),
    (3, 'S005', CAST(DATEADD(DAY,-8,GETDATE()) AS DATE), 0),        -- đã trả đúng hạn
    (4, 'S001', NULL, 0),
    (4, 'S006', NULL, 0),
    (4, 'S007', NULL, 0),
    (4, 'S008', NULL, 0);                                           -- SV 140124008 đang mượn 4 cuốn
GO

/* =====================================================================
   PHẦN 8. TRUY VẤN DML NÂNG CAO (JOIN, SUBQUERY)
   ===================================================================== */

-- 8.1 JOIN nhiều bảng: sách kèm thể loại và tác giả
SELECT s.MaSach, s.TenSach, tl.TenTheLoai, tg.TenTacGia, s.SoLuongCon
FROM dbo.Sach s
JOIN dbo.TheLoai tl   ON tl.MaTheLoai = s.MaTheLoai
JOIN dbo.SachTacGia x ON x.MaSach = s.MaSach
JOIN dbo.TacGia tg    ON tg.MaTacGia = x.MaTacGia
ORDER BY s.MaSach;

-- 8.2 Subquery: sinh viên chưa từng mượn sách
SELECT MaSV, HoTen
FROM dbo.SinhVien sv
WHERE NOT EXISTS (SELECT 1 FROM dbo.PhieuMuon pm WHERE pm.MaSV = sv.MaSV);

-- 8.3 Subquery: sinh viên đang mượn nhiều sách nhất
SELECT sv.MaSV, sv.HoTen, dbo.fn_SoSachDangMuon_140124005(sv.MaSV) AS SoSachDangMuon
FROM dbo.SinhVien sv
WHERE dbo.fn_SoSachDangMuon_140124005(sv.MaSV) =
      (SELECT MAX(dbo.fn_SoSachDangMuon_140124005(MaSV)) FROM dbo.SinhVien);

-- 8.4 GROUP BY + HAVING: thể loại có tổng lượt mượn >= 2
SELECT tl.TenTheLoai, COUNT(*) AS TongLuotMuon
FROM dbo.ChiTietPhieuMuon ct
JOIN dbo.Sach s     ON s.MaSach = ct.MaSach
JOIN dbo.TheLoai tl ON tl.MaTheLoai = s.MaTheLoai
GROUP BY tl.TenTheLoai
HAVING COUNT(*) >= 2;

-- 8.5 Xem các View
SELECT * FROM dbo.vw_SachMuonNhieuNhat_140124005;
SELECT * FROM dbo.vw_SinhVien_BaoMat_140124005;
SELECT * FROM dbo.vw_SachDangMuon_140124005;
GO

/* =====================================================================
   PHẦN 9. INDEX VÀ PHÂN TÍCH EXECUTION PLAN
   (Clustered Index đã được tạo tự động bởi các PRIMARY KEY)
   ===================================================================== */

-- Non-clustered Index cho các cột hay dùng để tìm kiếm / JOIN
CREATE NONCLUSTERED INDEX IX_Sach_TenSach       ON dbo.Sach(TenSach);
CREATE NONCLUSTERED INDEX IX_Sach_MaTheLoai     ON dbo.Sach(MaTheLoai);
CREATE NONCLUSTERED INDEX IX_PhieuMuon_MaSV     ON dbo.PhieuMuon(MaSV) INCLUDE (NgayMuon, HanTra);
CREATE NONCLUSTERED INDEX IX_ChiTiet_MaSach     ON dbo.ChiTietPhieuMuon(MaSach);
CREATE NONCLUSTERED INDEX IX_ChiTiet_NgayTra    ON dbo.ChiTietPhieuMuon(NgayTra) INCLUDE (MaPhieu, MaSach);
GO

/* Cách xem Execution Plan: trong SSMS bấm Ctrl+M (Include Actual Execution Plan)
   rồi chạy truy vấn mẫu dưới đây. Plan phải dùng "Index Seek" trên IX_Sach_TenSach. */
SET STATISTICS IO ON;
SET STATISTICS TIME ON;
SELECT MaSach, TenSach FROM dbo.Sach WHERE TenSach = N'Đắc nhân tâm';
SET STATISTICS IO OFF;
SET STATISTICS TIME OFF;
GO

/* =====================================================================
   PHẦN 10. PHÂN QUYỀN (LOGIN / USER / ROLE)
   ===================================================================== */
BEGIN TRY
    IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = N'lg_ThuThu_140124005')
        CREATE LOGIN lg_ThuThu_140124005 WITH PASSWORD = N'ThuThu@140124005', CHECK_POLICY = OFF;
    IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = N'lg_SinhVien_140124005')
        CREATE LOGIN lg_SinhVien_140124005 WITH PASSWORD = N'SinhVien@140124005', CHECK_POLICY = OFF;

    CREATE USER usr_ThuThu_140124005   FOR LOGIN lg_ThuThu_140124005;
    CREATE USER usr_SinhVien_140124005 FOR LOGIN lg_SinhVien_140124005;

    CREATE ROLE rl_ThuThu_140124005;
    CREATE ROLE rl_SinhVien_140124005;
    ALTER ROLE rl_ThuThu_140124005   ADD MEMBER usr_ThuThu_140124005;
    ALTER ROLE rl_SinhVien_140124005 ADD MEMBER usr_SinhVien_140124005;

    -- Thủ thư: đọc/ghi dữ liệu và chạy toàn bộ thủ tục
    GRANT SELECT, INSERT, UPDATE ON SCHEMA::dbo TO rl_ThuThu_140124005;
    GRANT EXECUTE ON SCHEMA::dbo TO rl_ThuThu_140124005;

    -- Sinh viên: chỉ xem qua View, cấm đọc trực tiếp bảng SinhVien
    GRANT SELECT ON dbo.vw_SachMuonNhieuNhat_140124005 TO rl_SinhVien_140124005;
    GRANT SELECT ON dbo.vw_SinhVien_BaoMat_140124005   TO rl_SinhVien_140124005;
    DENY  SELECT ON dbo.SinhVien                       TO rl_SinhVien_140124005;
END TRY
BEGIN CATCH
    PRINT N'Bỏ qua phần phân quyền (cần quyền sysadmin): ' + ERROR_MESSAGE();
END CATCH
GO

/* =====================================================================
   PHẦN 11. KIỂM THỬ STORED PROCEDURE VÀ TRIGGER
   ===================================================================== */
DECLARE @MaPhieu INT, @TB NVARCHAR(300), @Tien DECIMAL(12,0);

-- Test 1: mượn sách thành công
EXEC dbo.sp_MuonSach_140124005 @MaSV = '140124005', @MaSach = 'S003',
     @MaPhieu = @MaPhieu OUTPUT, @ThongBao = @TB OUTPUT;
SELECT N'Test 1 - Mượn thành công' AS TinhHuong, @MaPhieu AS MaPhieu, @TB AS ThongBao;

-- Test 2: SV 140124008 đang mượn 4 cuốn, mượn cuốn thứ 5 -> thành công
EXEC dbo.sp_MuonSach_140124005 @MaSV = '140124008', @MaSach = 'S009',
     @MaPhieu = @MaPhieu OUTPUT, @ThongBao = @TB OUTPUT;
SELECT N'Test 2 - Cuốn thứ 5' AS TinhHuong, @MaPhieu AS MaPhieu, @TB AS ThongBao;

-- Test 3: mượn cuốn thứ 6 -> Trigger chặn
EXEC dbo.sp_MuonSach_140124005 @MaSV = '140124008', @MaSach = 'S010',
     @MaPhieu = @MaPhieu OUTPUT, @ThongBao = @TB OUTPUT;
SELECT N'Test 3 - Cuốn thứ 6 (bị chặn)' AS TinhHuong, @MaPhieu AS MaPhieu, @TB AS ThongBao;

-- Test 4: sinh viên bị khóa thẻ
EXEC dbo.sp_MuonSach_140124005 @MaSV = '140124010', @MaSach = 'S010',
     @MaPhieu = @MaPhieu OUTPUT, @ThongBao = @TB OUTPUT;
SELECT N'Test 4 - Thẻ bị khóa' AS TinhHuong, @MaPhieu AS MaPhieu, @TB AS ThongBao;

-- Test 5: tính tiền phạt tạm tính cho phiếu 1 (đang trễ)
EXEC dbo.sp_TinhTienPhat_140124005 @MaPhieu = 1,
     @TongTienPhat = @Tien OUTPUT, @ThongBao = @TB OUTPUT;
SELECT N'Test 5 - Tiền phạt phiếu 1' AS TinhHuong, @Tien AS TongTienPhat, @TB AS ThongBao;

-- Test 6: trả sách quá hạn -> có tiền phạt, tồn kho được cộng lại
EXEC dbo.sp_TraSach_140124005 @MaPhieu = 1, @MaSach = 'S002',
     @NgayTra = NULL, @TienPhat = @Tien OUTPUT, @ThongBao = @TB OUTPUT;
SELECT N'Test 6 - Trả sách trễ' AS TinhHuong, @Tien AS TienPhat, @TB AS ThongBao;

-- Test 7: trả lại cuốn đã trả -> báo lỗi
EXEC dbo.sp_TraSach_140124005 @MaPhieu = 1, @MaSach = 'S002',
     @NgayTra = NULL, @TienPhat = @Tien OUTPUT, @ThongBao = @TB OUTPUT;
SELECT N'Test 7 - Trả lần 2' AS TinhHuong, @Tien AS TienPhat, @TB AS ThongBao;

-- Thống kê quá hạn và kiểm tra tồn kho sau các thao tác
EXEC dbo.sp_ThongKeQuaHan_140124005;
SELECT MaSach, TenSach, SoLuongTong, SoLuongCon FROM dbo.Sach ORDER BY MaSach;
GO

/* =====================================================================
   PHẦN 12. BACKUP / RESTORE
   Thư mục đích phải tồn tại (ví dụ C:\Backup). Nếu chưa có, lệnh sẽ báo
   thông tin bên dưới mà KHÔNG làm dừng script.
   ===================================================================== */
BEGIN TRY
    BACKUP DATABASE ThuVienSo_140124005
    TO DISK = N'C:\Backup\ThuVienSo_140124005_Full.bak'
    WITH INIT, NAME = N'Full Backup ThuVienSo_140124005', STATS = 10;
    PRINT N'Backup thành công.';
END TRY
BEGIN CATCH
    PRINT N'Chưa backup được (hãy tạo thư mục C:\Backup): ' + ERROR_MESSAGE();
END CATCH
GO

/* Kịch bản RESTORE (chạy thủ công khi cần phục hồi, đang để dạng chú thích):

USE master;
ALTER DATABASE ThuVienSo_140124005 SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
RESTORE DATABASE ThuVienSo_140124005
FROM DISK = N'C:\Backup\ThuVienSo_140124005_Full.bak'
WITH REPLACE, RECOVERY;
ALTER DATABASE ThuVienSo_140124005 SET MULTI_USER;
*/
PRINT N'=== HOÀN TẤT KỊCH BẢN ThuVienSo_140124005 ===';
GO
