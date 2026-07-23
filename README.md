# HenryVuong - Excel Analytics Hub

> **Công cụ Web App tổng hợp, phân tích dữ liệu & xuất báo cáo Excel thông minh tích hợp Google Gemini AI & Gmail Authentication.**

![Excel Analytics Hub](https://img.shields.io/badge/Status-Active-emerald)
![License](https://img.shields.io/badge/License-MIT-blue)
![Python](https://img.shields.io/badge/Python-3.10+-3776AB?logo=python&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-ES6+-F7DF1E?logo=javascript&logoColor=black)

---

## 🌟 Tính Năng Nổi Bật (Key Features)

1. **📁 Khu Vực Tải File Kép**:
   - **Tải lên nhiều file dữ liệu nguồn**: Đọc và tự động gộp tất cả dữ liệu từ các file Excel (`.xlsx`, `.xls`, `.csv`) và nhiều Sheet khác nhau.
   - **Tải lên 1 file báo cáo mẫu (Demo)**: Nhận diện cấu trúc các cột và mẫu báo cáo mục tiêu.

2. **🤖 🤖 Ô Nhập Yêu Cầu Tích Hợp Google Gemini AI**:
   - Nhập yêu cầu bằng lời (Ví dụ: *"Tổng hợp doanh thu theo từng tháng và sản phẩm, chỉ lấy các đơn hàng Completed"*).
   - Tự động chuyển đổi câu lệnh thành quy tắc lọc/nhóm dữ liệu chuẩn bằng **Google Gemini AI REST API** (`gemini-1.5-flash` / `gemini-2.0-flash`).
   - Tích hợp đăng nhập tài khoản **Gmail (Google Sign-In)** và quản lý **Gemini API Key**.

3. **🔍 Khu Vực Hiển Thị Kết Quả & Kiểm Tra Thủ Công (Manual Inspection Workspace)**:
   - **Rule Inspector Tab**: Xem và thêm/sửa/xóa bộ lọc điều kiện, cột phân nhóm (Group By) và công thức tính tổng hợp (SUM, AVG, COUNT).
   - **Interactive Data Grid Tab**: Bảng spreadsheet xem trước dữ liệu, cho phép **bấm đúp chuột để chỉnh sửa trực tiếp giá trị** bất kỳ trước khi xuất file.
   - **Visual Charts Tab**: Trực quan hóa dữ liệu tự động bằng biểu đồ cột & hình tròn (Chart.js).
   - **Raw Data Tab**: Xem lại dữ liệu thô ban đầu của từng file nguồn.

4. **📥 Xuất File Excel (.xlsx) Hoàn Chỉnh**:
   - Tải file báo cáo tổng hợp chuẩn Excel chỉ với 1 click kèm hiệu ứng pháo hoa.
   - Xuất đầy đủ Sheet Tổng hợp, Sheet Dữ liệu đã lọc, và Sheet Nhật ký quy tắc.

---

## 🚀 Hướng Dẫn Cài Đặt & Chạy Ứng Dụng

### 1. Yêu cầu hệ thống
- Đã cài đặt **Python 3.8+** (không cần cài thêm npm/node dependencies phức tạp).

### 2. Khởi chạy máy chủ cục bộ
Chạy lệnh sau tại thư mục dự án:

```bash
python server.py
```

Ứng dụng sẽ tự động mở trình duyệt web tại địa chỉ: **`http://localhost:8000`**

---

## 🛠️ Cấu Trúc Dự Án

```
├── index.html       # Cấu trúc giao diện HTML5 chuẩn Dashboard
├── styles.css       # Hệ thống CSS Dark Theme Glassmorphism
├── app.js           # Xử lý đọc Excel (SheetJS), Gemini API, Rule Inspector, Interactive Grid
├── server.py        # Máy chủ HTTP local bằng Python
├── README.md        # Tài liệu hướng dẫn sử dụng
└── .gitignore       # Cấu hình bỏ qua file tạm
```

---

## 👤 Tác Giả & Bản Quyền

**HenryVuong - Excel Analytics Hub &copy; 2026**
