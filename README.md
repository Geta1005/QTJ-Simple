# QTJ_Simple – Phần mềm quản lý kho và khách hàng (Microsoft Access)

Ứng dụng quản lý cửa hàng trang sức bạc xây dựng trên **Microsoft Access Desktop** với giao diện tối giản (trắng – xanh lam, cửa sổ ứng dụng rời).

## Cấu trúc cơ sở dữ liệu
- **4 bảng dữ liệu:**
  - `SanPham` (Mã, tên, số lượng, giá bán, loại bạc, khối lượng, loại trang sức, size, xuất xứ [`Việt Nam`, `Trung Quốc`, `Thái Lan`])
  - `KhachHang` (Mã, tên, số điện thoại, địa chỉ, tổng hóa đơn đã mua, sản phẩm đã mua, ngày đăng ký)
  - `DonHang` (Mã, khách hàng, ngày lập, giảm giá, tổng tiền, trạng thái)
  - `ChiTietDonHang` (Mã, mã đơn, mã sản phẩm, số lượng, đơn giá, giảm giá)
- **3 quan hệ** (`Enforce Referential Integrity`; bật `Cascade Update` cho `SanPham.MaSanPham`).
- **1 truy vấn:** `qryLocDonTheoTuan` (lọc đơn hàng trong 7 ngày gần nhất).
- **1 báo cáo:** `rptTongHopDoanhThu` (đã xuất mẫu tại `rptTongHopDoanhThu.pdf`).
- **3 biểu mẫu chính:** `frmThemDonHang` (+ `sfrmChiTietDonHang`), `frmQuanLyTonKho`, `frmTimKiemDon` (+ `sfrmDanhSachDon`), kèm `frmKhachHang`.
- **1 module VBA:** `modSimple` và **1 macro:** `AutoExec`.

## Tệp chính
- `QTJ_Simple.accdb`: Bản có sẵn dữ liệu mẫu.
- `QTJ_Simple_Empty.accdb`: Bản sạch (chỉ giữ cấu trúc và `"Khách lẻ"`).
- `build_simple.py`: Script Python tự động tái tạo và kiểm thử dự án.
- `rptTongHopDoanhThu.pdf`: Bản xuất PDF của báo cáo tổng hợp doanh thu.

## Hướng dẫn mở
1. Mở `QTJ_Simple.accdb` bằng **Microsoft Access**.
2. Bấm **Enable Content** trên thanh cảnh báo bảo mật (nếu xuất hiện) để chạy Macro/VBA.
3. Bấm **Thiết kế** trên thanh điều hướng (hoặc giữ **Shift** khi mở file) để xem Table, Relationship, Query, Form, Report và VBA.

## Ảnh chụp giao diện
![Thêm đơn hàng](Screenshots/01_ThemDonHang.png)
![Quản lý tồn kho](Screenshots/02_QuanLyTonKho.png)
![Tìm kiếm đơn](Screenshots/03_TimKiemDon.png)
![Khách hàng](Screenshots/04_KhachHang.png)
