# ZeraSalon — Nền Tảng Quản Lý Salon Tóc & Spa Chuyên Nghiệp

Phiên bản thương mại **100% Tiếng Việt**, bao gồm **2 ứng dụng đồng bộ thời gian thực**:
1. **Trang Quản trị Chủ Salon & Thu ngân (`index.html`)**
2. **App dành riêng cho Nhân viên (`nhanvien.html`)**

---

## Cách khởi chạy nhanh trên Windows
- **Cách 1 (Khuyên dùng)**: Nhấp đúp file **`Chay-ZeraSalon.bat`** — tự động bật máy chủ cục bộ tại `http://localhost:4173` và mở trình duyệt.
- **Cách 2 (Mở trực tiếp)**: Mở trực tiếp file `index.html` (Quản trị) hoặc `nhanvien.html` (Nhân viên) bằng Chrome / Edge.

---

## Tài khoản dùng thử (Mã salon: `demo`)
| Vai trò | Tên đăng nhập | Mật khẩu | Ứng dụng truy cập |
| :--- | :---: | :---: | :--- |
| **Chủ Salon (Admin)** | `admin` | `123456` | `index.html` (Toàn quyền) |
| **Thu ngân / Lễ tân** | `letan` | `1234` | `index.html` (Đặt lịch, POS, Kho, Khách, Đánh giá) |
| **Thợ chính** *(Nguyễn Minh Tuấn)* | `thochinh` | `1234` | `nhanvien.html` (Xem lương, hoa hồng, lịch, đánh giá) |
| **Thợ phụ** *(Phạm Ngọc Hân)* | `thophu` | `1234` | `nhanvien.html` (Xem lương, hoa hồng, lịch, đánh giá) |

> **Lưu ý cho Chủ Salon mới**: Bấm tab **Đăng ký Chủ Salon mới** trên màn hình đăng nhập để tạo không gian dữ liệu **trắng sạch hoàn toàn** và tách biệt tuyệt đối cho salon của bạn.

---

## Danh sách tệp trong gói sản phẩm
- `index.html` — Giao diện Quản trị Chủ Salon & Thu ngân
- `nhanvien.html` — Giao diện App Nhân viên (tối ưu điện thoại & máy tính)
- `styles.css` — Giao diện thương hiệu Xanh Lá Cây Ngọc Lục Bảo
- `data.js` — Cấu trúc dữ liệu mẫu (`demo`) & dữ liệu trắng sạch cho salon mới
- `security.js` — Bảo mật đa Chủ Salon (Multi-Tenant), băm mật khẩu SHA-256 + Salt, phân quyền 4 vai trò, Khóa màn hình, Nhật ký bảo mật
- `app.js` — Toàn bộ nghiệp vụ Quản lý Salon, POS đa hóa đơn song song, Thẻ trả trước & Thẻ buổi, Bảng lương tháng, Xuất Excel (`.xlsx`)
- `staff-app.js` — Ứng dụng Nhân viên (Lương tháng, Hoa hồng chi tiết theo từng ngày / từng dịch vụ & sản phẩm, Lịch hẹn ẩn SĐT khách, Đánh giá)
- `Chay-ZeraSalon.bat` — File khởi chạy nhanh 1 click trên Windows
