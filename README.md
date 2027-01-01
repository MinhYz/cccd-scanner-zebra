# Quét QR CCCD Studio — Zebra DS9308

<p align="center">
  <img src="assets/app_icon.png" alt="Quét QR CCCD Studio Logo" width="112" />
</p>

Ứng dụng Desktop (**100% offline**, CustomTkinter, giao diện Adaptive Light/Dark) tự động lắng nghe máy quét **Zebra DS9308** qua **USB CDC (COM ảo)**, hỗ trợ **4 chế độ quét thông minh** cho **TivaCloud** và **Phiếu Word**, quét thử bằng **Camera** (`zxing-cpp` + CLAHE + `2× INTER_CUBIC`), tự giải nén/cài đặt **Zebra USB CDC Driver**, và tự điền thông tin vào file mẫu Word (`.DOCX`).

## 1. Cấu trúc thư mục

```text
cccd-scanner-zebra/
├── scanner_tk.py                          # Giao diện Desktop CustomTkinter (6 tab, Light/Dark)
├── scanner_core.py                        # Backend (USB CDC, Com2Key, Camera QR, Word, CSV, driver)
├── config.json                            # Cấu hình cổng COM, mẫu Word, giao diện, welcome, driver URL
├── requirements.txt                       # Thư viện Python cần cài
├── build_windows.bat                      # Script đóng gói .exe 1 chạm trên Windows
├── assets/
│   ├── app_icon.png                       # Logo 512×512
│   └── app_icon.ico                       # Icon đa kích thước cho Windows (.exe / taskbar)
├── .github/workflows/build-windows.yml    # GitHub Actions tự build ToolQuetCCCD.exe
├── drivers/                               # Đặt bộ cài Zebra Driver (.exe/.msi/.inf/.zip) tại máy cục bộ
└── output/                                # Tool tự tạo: mỗi CCCD 1 thư mục riêng & lich_su_quet.csv
```

> **Lưu ý bảo mật:** File mẫu Word (`*.docx` / `*.DOCX`), thư mục `output/` và bộ cài nhị phân trong `drivers/` được loại trừ khỏi GitHub (`.gitignore`). Bạn tự đặt file mẫu Word của riêng mình cạnh app/exe và chọn lại trong tab **Cấu hình** (`Chọn file DOCX`).

## 2. Tính năng nổi bật (6 tab)

1. **Quét CCCD (`⌘/Ctrl+1`)**: Hero card hiển thị thông tin thẻ CCCD vừa quét, 4 chế độ quét nhanh, test chuỗi QR thủ công, camera quét QR mật độ cao (CLAHE + cắt phóng `2× INTER_CUBIC`), nhật ký hoạt động thời gian thực.
2. **Lịch sử phiếu (`⌘/Ctrl+2`)**: tìm kiếm, mở file Word/thư mục, copy số CCCD, xuất lại, xóa lẻ hoặc xóa toàn bộ lịch sử & `output/`.
3. **Cấu hình (`⌘/Ctrl+3`)**: chọn cổng COM/baud, nút **Chọn file DOCX**, thư mục output, chống quét đúp, từ khóa TivaCloud, link tải driver Zebra trực tiếp (tùy chọn), công tắc bật/tắt **Welcome**, lưu tự động giao diện **Sáng/Tối** vào `config.json`, bảng 13 từ khóa tự vừa khung.
4. **Cổng COM & Driver (`⌘/Ctrl+4`)**: quét cổng Serial không chặn UI, cảnh báo và nút 1 chạm **Tắt Zebra Com2Key**, tự giải nén `.zip` & cài driver Zebra (kèm nút **Trang tải Driver**).
5. **Kiểm tra & Lỗi (`⌘/Ctrl+5`)**: Self-Check môi trường & console traceback.
6. **Giới thiệu (`⌘/Ctrl+6`)**: Hero banner chuyển động thích ứng Sáng/Tối, xem lại màn hình Welcome, mở nhanh thư mục ứng dụng.

### 4 chế độ quét thông minh
- **Tự động** *(mặc định)*: đang ở cửa sổ có từ khóa TivaCloud (`web_window_keywords`) → chỉ gõ chuyển tiếp sang Web; cửa sổ khác → chỉ xuất file Word.
- **Chỉ Word**: chỉ xuất file Word khi quét QR CCCD.
- **Chỉ Tiva**: chỉ gõ chuyển tiếp sang Web/App đang mở.
- **Cả hai**: vừa gõ chuyển tiếp, vừa xuất file Word.

> **Lưu ý Zebra Com2Key Utility:** trên Windows mỗi cổng COM chỉ mở được bởi 1 phần mềm. Nếu quên tắt Com2Key ngoài, app sẽ cảnh báo kèm nút **Tắt Zebra Com2Key** rồi tự kết nối lại.

## 3. Cài đặt & chạy từ mã nguồn

```bash
pip install -r requirements.txt
# Tùy chọn để quét QR bằng Camera:
pip install opencv-python zxing-cpp
python scanner_tk.py
```

Tùy chọn dòng lệnh: `--no-autostart`, `--no-welcome`, `--smoke-test`.

## 4. Đóng gói `.exe` cho Windows

- **Cách 1 (tự động trên GitHub Actions):** mỗi lần push lên `main`, workflow **Build Windows EXE** tự đóng gói `ToolQuetCCCD.exe` (có gắn logo `assets/app_icon.ico`). Vào tab **Actions** trên GitHub → chọn lần chạy mới nhất → tải artifact **`ToolQuetCCCD-Windows`**.
- **Cách 2 (chạy trên máy Windows):** chạy file `build_windows.bat` để xuất `dist\ToolQuetCCCD.exe`.

Đặt cạnh `ToolQuetCCCD.exe`:
- File mẫu `.DOCX` của bạn
- `config.json`
- Thư mục `drivers/` (nếu muốn đính kèm sẵn bộ cài Zebra Driver cục bộ)
