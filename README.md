# Hướng Dẫn Sử Dụng Công Cụ Mass Upload Shopee & TikTok Shop

Dự án này là một công cụ web-based giúp bạn tự động xử lý (parse), chuẩn hóa, chỉnh sửa hàng loạt và xuất file đăng tải sản phẩm hàng loạt (mass upload) cho cả **Shopee** và **TikTok Shop** từ dữ liệu sản phẩm cào (scraped product excel).

---

## 🛠 Yêu Cầu Hệ Thống

Hãy đảm bảo máy tính của bạn đã cài đặt Python 3.8+ và các thư viện cần thiết.

Bạn có thể cài đặt toàn bộ các thư viện phụ thuộc bằng lệnh sau:
```bash
pip install fastapi uvicorn pandas openpyxl beautifulsoup4
```

---

## 📂 Cấu Trúc Dự Án

```text
parse sp/
│
├── data/
│   └── scraped_product_20260709135424295.xlsx  # Dữ liệu sản phẩm thô cào về
│
├── shoppe-demo/
│   └── Shopee_mass_upload_2026-07-09_basic_template.xlsx  # Bản mẫu Shopee gốc
│
├── tiktok-demo/
│   └── Tiktoksellercenter_batchupload_20260709_template.xlsx # Bản mẫu TikTok gốc
│
├── result/
│   ├── Shopee_mass_upload_output.xlsx          # Kết quả xuất file Shopee
│   └── Tiktoksellercenter_batchupload_output.xlsx     # Kết quả xuất file TikTok
│
├── parser_engine.py      # Bộ máy xử lý logic (xử lý chữ, gom nhóm phân loại, xuất Excel)
├── server.py             # Server FastAPI cung cấp API và giao diện Web
├── index.html            # Giao diện Web tối ưu hóa (Glassmorphic Dark Mode UI)
└── README.md             # Hướng dẫn sử dụng này
```

---

## 🚀 Hướng Dẫn Chạy Ứng Dụng

1. **Khởi động Server**: Mở Terminal/PowerShell tại thư mục dự án và chạy lệnh:
   ```bash
   python server.py
   ```
2. **Truy cập Giao Diện Web**: Mở trình duyệt web của bạn và truy cập địa chỉ:
   ```text
   http://127.0.0.1:8000/
   ```
3. **Các thao tác trên Giao diện Web**:
   - **Xem Danh Sách**: Phía bên trái hiển thị danh sách 21 sản phẩm đã được gom nhóm tự động từ 821 dòng phân loại. Các sản phẩm thiếu thông tin quan trọng sẽ có nhãn màu vàng `Thiếu tin`.
   - **Tìm Kiếm**: Dùng ô tìm kiếm để tìm sản phẩm nhanh theo tên hoặc SKU.
   - **Chỉnh Sửa Đơn Lẻ**: Nhấp vào sản phẩm để sửa Tên, Mô Tả (đã lọc HTML), SKU Gốc, Cân nặng, Kích thước đóng gói, kích hoạt Đơn vị vận chuyển Shopee hoặc sửa giá cả/tồn kho của từng phân loại.
   - **Chỉnh Sửa Hàng Loạt (Bulk Edit)**: Tick chọn nhiều sản phẩm cùng lúc ở cột bên trái. Bảng **Sửa hàng loạt** sẽ hiện ra ở giữa màn hình. Bạn có thể thay đổi Ngành hàng, Thương hiệu, Cân nặng, kích thước, số lượng tồn kho hoặc gán tiền tố SKU (ví dụ: `BJ-MALL`) cho toàn bộ sản phẩm đã chọn chỉ với một cú nhấp chuột.
   - **Xuất Dữ Liệu**: Bấm nút **Xuất file Excel** ở góc trên cùng bên phải. Hệ thống sẽ tự động điền các thông tin đã chỉnh sửa vào bản mẫu gốc (giữ nguyên cấu trúc, validation dropdown, định dạng màu sắc) và xuất ra thư mục `result/`. Bạn có thể tải trực tiếp các file Excel thành phẩm từ cửa sổ popup kết quả.

---

## ⚙ Nguyên Lý Hoạt Động & Quy Tắc Mapping

### 1. Gom nhóm sản phẩm (Grouping)
Dữ liệu thô chứa nhiều dòng cho các phân loại khác nhau của cùng một sản phẩm. Công cụ tự động nhóm các dòng có cùng `Tên sản phẩm` hoặc `Liên kết nguồn sản phẩm` thành 1 sản phẩm cha với danh sách các phiên bản con (`variations`).

### 2. Chuẩn hóa dữ liệu (Cleaning)
- **Mô tả**: Tự động chuyển đổi và làm sạch mã HTML của `Mô tả dài` thành văn bản thuần (plain text) thân thiện với định dạng của sàn thương mại điện tử.
- **Giá trị phân loại**: Tự động lọc các ký tự thừa (Ví dụ: `---851----ĐỎ MẬN-` -> `ĐỎ MẬN`, `--S---` -> `S`).
- **Hình ảnh**: Tự động ánh xạ 9 hình ảnh sản phẩm chính và hình ảnh riêng cho từng phân loại màu sắc tương ứng.

### 3. Tự động sinh mã SKU gợi ý
Hệ thống tự động phát hiện mã số sản phẩm trong tên gốc (Ví dụ: `BYJANE - 851` -> `BJ-851`) và tự động sinh mã SKU cho từng biến thể theo công thức:
`[SKU_GỐC]-[MÀU_KHÔNG_DẤU]-[SIZE]` (Ví dụ: `BJ-851-DOMAN-S`).

### 4. Đơn vị đo lường vận chuyển
- **Shopee**: Trọng lượng được chuyển đổi sang Đơn vị **Kilogram (kg)** (Ví dụ: 200g -> 0.2kg).
- **TikTok Shop**: Giữ nguyên trọng lượng đơn vị **Gram (g)**.
