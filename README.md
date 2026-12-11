# OfficeTab_App

<img width="1746" height="255" alt="image" src="https://github.com/user-attachments/assets/176aa4fc-4433-475c-957a-c7bb5b2225fb" />

Thanh Tab Bar siêu nhẹ dành cho **Microsoft Word, Excel, PowerPoint** (Office 2019+ & Microsoft 365), viết bằng **Rust + Win32 API thuần**.

### Điểm nổi bật
- **Không phải Add-in:** Chạy độc lập bên ngoài, không can thiệp vào tiến trình Office nên **không gây treo hay lỗi Office**.
- **Siêu nhẹ:** Dung lượng chỉ ~126 KB, tiêu tốn **< 10 MB RAM** khi hoạt động, nếu sử dụng kiểu thông thường mở 1 vài tab thì dưới 2MB.
- **2 chế độ vị trí (click phải thanh tab để chọn):**
  - Ngang mép trên thanh Title Office.
  - Nằm trên cùng và tự động đẩy khung cửa sổ Office xuống.
- **Giao diện Sáng / Tối tự động:** Đồng bộ theo theme hệ thống Windows, tab đang làm việc có đường gạch dưới màu đỏ nổi bật.
- **Quản lý Tab thông minh:** Giữ nguyên thứ tự tab, hỗ trợ **kéo-thả (Drag & Drop)** đổi vị trí, tự thu ngắn khi mở nhiều file kèm **tooltip đa dòng** hiển thị tên & đường dẫn đầy đủ.
- **Tiện ích mở rộng:** Chế độ **trong suốt 50%** (tự hiện rõ khi rà chuột), nút **Giải phóng RAM** cho Word/Excel/PowerPoint, chuyển đổi **Tiếng Việt / Tiếng Anh**, và tùy chọn **Chạy khi khởi động**.
