-- CSDL GIA LAP de chay thu hp-mcp-misa. KHONG phai cau truc that cua MISA SME (MISA khong cong bo cau truc).
-- Ten bang dat hau to _GiaLap cho ro.
IF DB_ID('HPMISA_GiaLap') IS NOT NULL
BEGIN
    ALTER DATABASE HPMISA_GiaLap SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    DROP DATABASE HPMISA_GiaLap;
END
GO
CREATE DATABASE HPMISA_GiaLap;
GO
USE HPMISA_GiaLap;
GO
CREATE TABLE dbo.DoiTuong_GiaLap (
    DoiTuongID uniqueidentifier NOT NULL PRIMARY KEY DEFAULT NEWID(),
    MaDoiTuong nvarchar(50) NOT NULL,
    TenDoiTuong nvarchar(255) NOT NULL,
    MaSoThue nvarchar(20) NULL
);
CREATE TABLE dbo.ChungTu_GiaLap (
    ChungTuID int IDENTITY(1,1) PRIMARY KEY,
    SoChungTu nvarchar(20) NOT NULL,
    NgayChungTu datetime NOT NULL,
    DoiTuongID uniqueidentifier NULL REFERENCES dbo.DoiTuong_GiaLap(DoiTuongID),
    DienGiai nvarchar(500) NULL,
    TaiKhoanNo nvarchar(20) NOT NULL,
    TaiKhoanCo nvarchar(20) NOT NULL,
    SoTien decimal(18,4) NOT NULL,
    DinhKem varbinary(max) NULL
);
GO
DECLARE @a uniqueidentifier = NEWID(), @b uniqueidentifier = NEWID();
INSERT dbo.DoiTuong_GiaLap (DoiTuongID, MaDoiTuong, TenDoiTuong, MaSoThue) VALUES
 (@a, N'KH001', N'Công ty TNHH Xây dựng Phúc Thịnh (giả lập)', N'0100000001'),
 (@b, N'NCC001', N'Cửa hàng VLXD Hưng Phát (giả lập)', NULL);
INSERT dbo.ChungTu_GiaLap (SoChungTu, NgayChungTu, DoiTuongID, DienGiai, TaiKhoanNo, TaiKhoanCo, SoTien, DinhKem) VALUES
 (N'BH0001', '2026-11-03', @a, N'Bán hàng thiết kế nhà phố', N'131', N'511', 25000000.1234, 0x0102),
 (N'MH0001', '2026-11-05', @b, N'Mua xi măng, thép', N'152', N'331', 18750000, NULL),
 (N'PT0001', '2026-11-20', @a, N'Thu tiền khách hàng', N'1111', N'131', 12500000.5, NULL);
GO
