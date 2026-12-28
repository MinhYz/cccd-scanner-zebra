# Ứng dụng Quét QR CCCD — Zebra DS9308 (Web GUI)

Ứng dụng giao diện web nội bộ (**100% offline**) tự động lắng nghe máy quét **Zebra DS9308** qua chế độ **USB CDC (COM ảo)**, hỗ trợ **chuyển tiếp phím sang Web/App khác thay Zebra Com2Key Utility**, quét thử bằng **Camera** (`zxing-cpp + OpenCV`), và tự điền thông tin vào file mẫu Word (`Phiếu chốt giá sản phẩm.DOCX`).

## 1. Cấu trúc thư mục

```text
cccd-scanner-zebra/
├── scanner_gui.py                # Ứng dụng chính (Web GUI + backend gộp gọn)
├── ui/
│   └── index.html                # Giao diện 4 tab (Quét CCCD, Lịch sử, Cấu hình, Cổng COM)
├── config.json                   # Cấu hình cổng COM, mẫu Word, Com2Key, tự chạy...
├── requirements.txt              # Thư viện Python cần cài
├── Phiếu chốt giá sản phẩm.DOCX  # File mẫu Word
├── drivers/                      # Bộ cài Zebra USB CDC Driver (.exe)
└── output/                       # Tool tự tạo: mỗi CCCD 1 thư mục riêng & lich_su_quet.csv
    └── <so_cccd>_<ho_ten>/
        └── <so_cccd>_<ho_ten>.docx
```

## 2. Cài đặt thư viện

```bash
pip install -r requirements.txt
```

*(Tùy chọn để test quét QR bằng Camera trên Mac/Windows: `pip install opencv-python zxing-cpp`.)*

## 3. Chạy ứng dụng

```bash
python scanner_gui.py
```

Trình duyệt sẽ tự mở giao diện gồm 4 tab:
- **Quét CCCD:** Tự bật lắng nghe Zebra DS9308 (cập nhật đếm chờ `(1)`, `(2)`, `(3)` tại chỗ), hiển thị trạng thái **Com2Key** (chuyển tiếp phím), bật/tắt Camera xem trực tiếp, hiển thị thẻ khách vừa quét kèm nút **Copy CCCD**, **Mở file Word**, **Mở thư mục**.
- **Lịch sử phiếu:** Tra cứu theo tên hoặc số CCCD, nút **Mở file Excel (CSV)**, mở nhanh từng phiếu Word.
- **Cấu hình:** Chỉnh trực tiếp `config.json` + bảng **13 từ khóa mẫu (`{{ ... }}`)** có nút Copy 1 chạm để sửa file Word mới.
- **Cổng COM & Driver:** Xem danh sách cổng COM/Serial (VID/PID), kiểm tra/cài driver Zebra trên Windows.

*(Thêm `--no-browser` nếu không muốn tự mở trình duyệt. Nút **Tắt ứng dụng** ở đáy sidebar sẽ dừng gọn cả máy quét, camera và server.)*

## 4. Đóng gói `.exe` bằng PyInstaller (Windows)

```bash
pip install pyinstaller
pyinstaller --onefile --noconsole --name ToolQuetCCCD --add-data "ui;ui" scanner_gui.py
```

Đặt cạnh file `dist/ToolQuetCCCD.exe`:
- `Phiếu chốt giá sản phẩm.DOCX`
- `config.json`
- `drivers/` (nếu cần bộ cài driver Zebra dự phòng)
