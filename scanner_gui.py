"""
Ứng dụng Web GUI quét QR CCCD/Căn cước (Zebra DS9308 USB CDC + Camera test)
và tự động xuất phiếu Word vào thư mục riêng từng khách hàng.

Bản hợp nhất duy nhất (không phụ thuộc CLI / Tkinter), 100% offline.
"""

from __future__ import annotations

import argparse
from collections import deque
import csv
import ctypes
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import re
import socket
import struct
import subprocess
import sys
import threading
import time
from typing import Any, Callable
from urllib.parse import urlparse
import webbrowser

# Thư viện tùy chọn để dễ test hoặc chạy tối giản trên Windows
try:
    import serial
    import serial.tools.list_ports
except ImportError:  # pragma: no cover
    serial = None  # type: ignore[assignment]

try:
    from docxtpl import DocxTemplate
except ImportError:  # pragma: no cover
    DocxTemplate = None  # type: ignore[assignment]

try:
    import cv2
except ImportError:  # pragma: no cover
    cv2 = None  # type: ignore[assignment]

try:
    import zxingcpp
except ImportError:  # pragma: no cover
    zxingcpp = None  # type: ignore[assignment]

# ---------------------------------------------------------------------------
# Hằng số & cấu hình mặc định
# ---------------------------------------------------------------------------
ZEBRA_VID = 0x05E0  # Zebra / Symbol Technologies USB Vendor ID
BAUD_RATE = 9600
DEBOUNCE_SECONDS = 4.0
IDLE_FLUSH_SECONDS = 0.25
RECONNECT_INTERVAL_SECONDS = 2.0

TEMPLATE_FILE = "Phiếu chốt giá sản phẩm.DOCX"
CONFIG_FILE = "config.json"
OUTPUT_DIR_NAME = "output"
DRIVERS_DIR_NAME = "drivers"
ASSETS_DIR_NAME = "assets"
CSV_LOG_NAME = "lich_su_quet.csv"
RECOMMENDED_TEMPLATE_VARS = ("ho_ten", "so_cccd", "dia_chi", "ngay_hien_tai")

MODE_BARCODE_CANDIDATES = (
    "ds9308_usb_cdc_host.png",
    "ds9308_usb_cdc_host.jpg",
    "ds9308_usb_cdc_host.jpeg",
    "ds9308_usb_cdc_host.pdf",
)

DEFAULT_CONFIG: dict[str, Any] = {
    "com_port": None,
    "baud_rate": BAUD_RATE,
    "template_file": TEMPLATE_FILE,
    "output_dir": OUTPUT_DIR_NAME,
    "auto_open_word": True,
    "debounce_seconds": DEBOUNCE_SECONDS,
    "forward_to_keyboard": True,
    "forward_press_enter": True,
    "auto_start_scanner": True,
    "sound_on_scan": True,
}

# ---------------------------------------------------------------------------
# Đường dẫn, hệ điều hành & cấu hình
# ---------------------------------------------------------------------------


def is_windows() -> bool:
    return sys.platform == "win32"


def get_app_dir() -> Path:
    """Trả về thư mục chứa file .exe (PyInstaller) hoặc chứa scanner_gui.py."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def get_ui_dir() -> Path:
    """Trả về thư mục chứa ui/index.html (hỗ trợ cả khi đóng gói PyInstaller)."""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidate = Path(meipass) / "ui"
        if candidate.is_dir():
            return candidate
    return get_app_dir() / "ui"


def resolve_app_path(app_dir: Path, raw_path: str) -> Path:
    path = Path(raw_path)
    return path if path.is_absolute() else app_dir / path


def load_config(app_dir: Path | None = None) -> dict[str, Any]:
    """Đọc config.json (nếu có) và trộn với cấu hình mặc định."""
    base_dir = app_dir or get_app_dir()
    config = dict(DEFAULT_CONFIG)
    cfg_path = base_dir / CONFIG_FILE
    if cfg_path.is_file():
        try:
            with cfg_path.open("r", encoding="utf-8-sig") as f:
                user_cfg = json.load(f)
            if isinstance(user_cfg, dict):
                for key in DEFAULT_CONFIG:
                    if key in user_cfg:
                        config[key] = user_cfg[key]
        except (OSError, json.JSONDecodeError) as exc:
            print(f"[WARN] Không đọc được {cfg_path.name}: {exc}. Dùng mặc định.")
    return config


def save_config(config: dict[str, Any], app_dir: Path | None = None) -> Path:
    """Lưu cấu hình ra file config.json (UTF-8, dễ đọc/sửa tay)."""
    base_dir = app_dir or get_app_dir()
    cfg_path = base_dir / CONFIG_FILE
    data = {key: config.get(key, default) for key, default in DEFAULT_CONFIG.items()}
    with cfg_path.open("w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
        f.write("\n")
    return cfg_path


def open_file_default(path: Path) -> None:
    """Mở file hoặc thư mục bằng ứng dụng mặc định của hệ điều hành."""
    if is_windows():
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def reveal_in_file_manager(path: Path) -> None:
    """Mở Explorer/Finder và chọn sẵn file."""
    target = path if path.is_dir() else path.parent
    if is_windows():
        if path.is_file():
            subprocess.Popen(["explorer", "/select,", str(path)])
        else:
            open_file_default(target)
    elif sys.platform == "darwin":
        if path.is_file():
            subprocess.Popen(["open", "-R", str(path)])
        else:
            subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


# ---------------------------------------------------------------------------
# Kiểm tra & tự động cài Zebra USB CDC Driver (Windows)
# ---------------------------------------------------------------------------


def is_admin() -> bool:
    if not is_windows():
        return False
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def relaunch_as_admin() -> bool:
    if not is_windows():
        return False
    try:
        if getattr(sys, "frozen", False):
            executable = sys.executable
            params = " ".join(f'"{arg}"' for arg in sys.argv[1:])
        else:
            executable = sys.executable
            script = str(Path(__file__).resolve())
            args = [script, *sys.argv[1:]]
            params = " ".join(f'"{arg}"' for arg in args)
        rc = ctypes.windll.shell32.ShellExecuteW(
            None, "runas", executable, params, str(get_app_dir()), 1
        )
        return int(rc) > 32
    except Exception:
        return False


def is_zebra_cdc_driver_installed() -> bool:
    if not is_windows():
        return True
    try:
        result = subprocess.run(
            ["pnputil", "/enum-drivers"],
            capture_output=True,
            text=True,
            errors="replace",
            timeout=15,
            check=False,
        )
        output = (result.stdout or "") + "\n" + (result.stderr or "")
        for block in re.split(r"\r?\n\r?\n", output):
            low = block.lower()
            has_vendor = ("zebra" in low) or ("symbol" in low)
            has_cdc = ("cdc" in low) or ("ports" in low) or ("serial" in low)
            if has_vendor and has_cdc:
                return True
        return False
    except Exception:
        return False


def find_driver_installer(app_dir: Path | None = None) -> Path | None:
    base_dir = app_dir or get_app_dir()
    drivers_dir = base_dir / DRIVERS_DIR_NAME
    if not drivers_dir.is_dir():
        return None
    candidates = [
        p
        for p in sorted(drivers_dir.iterdir())
        if p.is_file() and p.suffix.lower() in (".exe", ".msi")
    ]
    if not candidates:
        return None
    for p in candidates:
        low = p.name.lower()
        if "zebra" in low or "cdc" in low:
            return p
    return candidates[0]


def install_driver_gui(app_dir: Path) -> tuple[bool, str]:
    """Chạy thẳng bộ cài driver Zebra với quyền Admin (không mở trùng app)."""
    if not is_windows():
        return False, "Chỉ hỗ trợ cài driver trên Windows."
    installer = find_driver_installer(app_dir)
    if installer is None:
        return False, "Chưa thấy bộ cài driver (.exe/.msi) trong thư mục drivers/."

    if installer.suffix.lower() == ".msi":
        exe = "msiexec.exe"
        params = f'/i "{installer}" /qn /norestart'
        cmd = ["msiexec", "/i", str(installer), "/qn", "/norestart"]
    else:
        exe = str(installer)
        params = '/s /v"/qn /norestart"'
        cmd = [str(installer), "/s", '/v"/qn /norestart"']

    if not is_admin():
        try:
            rc = ctypes.windll.shell32.ShellExecuteW(
                None, "runas", exe, params, str(installer.parent), 1
            )
            if int(rc) > 32:
                return True, f"Đã mở bộ cài {installer.name} với quyền Administrator (xác nhận UAC)."
            return False, "Bạn đã hủy quyền Administrator hoặc không thể khởi chạy bộ cài."
        except Exception as exc:
            return False, f"Không thể yêu cầu quyền Administrator: {exc}"

    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            errors="replace",
            timeout=180,
            check=False,
        )
        if result.returncode in (0, 3010):
            return True, "Đã cài đặt Zebra USB CDC Driver thành công."
        return False, f"Cài đặt thất bại (mã lỗi {result.returncode})."
    except Exception as exc:
        return False, f"Lỗi khi cài đặt driver: {exc}"


# ---------------------------------------------------------------------------
# Dò cổng COM Zebra DS9308 & tài nguyên mã vạch
# ---------------------------------------------------------------------------


def find_zebra_com_port(preferred_port: str | None = None) -> str | None:
    if serial is None:
        return None
    ports = list(serial.tools.list_ports.comports())
    if preferred_port:
        pref = preferred_port.strip().upper()
        for port in ports:
            if port.device.upper() == pref:
                return port.device
    for port in ports:
        if port.vid == ZEBRA_VID:
            return port.device
    for port in ports:
        desc = f"{port.description or ''} {port.manufacturer or ''} {port.product or ''}".lower()
        if "zebra" in desc or "symbol" in desc:
            return port.device
    return None


def is_zebra_connected_non_cdc() -> tuple[bool, list[str]]:
    if not is_windows():
        return False, []
    ps_command = (
        "Get-PnpDevice -PresentOnly | "
        "Where-Object { $_.InstanceId -like '*VID_05E0*' } | "
        "Select-Object -ExpandProperty Class"
    )
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_command],
            capture_output=True,
            text=True,
            errors="replace",
            timeout=10,
            check=False,
        )
        classes = sorted(
            {line.strip() for line in (result.stdout or "").splitlines() if line.strip()}
        )
        if not classes:
            return False, []
        has_ports = any(c.lower() == "ports" for c in classes)
        return (not has_ports), classes
    except Exception:
        return False, []


def find_mode_barcode_asset(app_dir: Path) -> Path | None:
    assets_dir = app_dir / ASSETS_DIR_NAME
    if not assets_dir.is_dir():
        return None
    for name in MODE_BARCODE_CANDIDATES:
        candidate = assets_dir / name
        if candidate.is_file():
            return candidate
    return None


def list_serial_ports_info() -> list[dict[str, Any]]:
    if serial is None:
        return []
    items: list[dict[str, Any]] = []
    for port in serial.tools.list_ports.comports():
        desc = port.description or ""
        mfg = port.manufacturer or ""
        prod = port.product or ""
        low = f"{desc} {mfg} {prod}".lower()
        is_zebra = port.vid == ZEBRA_VID or "zebra" in low or "symbol" in low
        items.append(
            {
                "device": port.device,
                "vid": f"0x{port.vid:04X}" if port.vid is not None else "N/A",
                "pid": f"0x{port.pid:04X}" if port.pid is not None else "N/A",
                "description": desc,
                "is_zebra": is_zebra,
            }
        )
    return items


# ---------------------------------------------------------------------------
# Gõ chuyển tiếp sang Web / App khác (thay thế Zebra Com2Key Utility)
# ---------------------------------------------------------------------------


def send_text_as_keystrokes(text: str, press_enter: bool = True) -> bool:
    """
    Gửi chuỗi ký tự Unicode trực tiếp vào cửa sổ/ô nhập liệu đang focus
    bằng Windows SendInput (KEYEVENTF_UNICODE) để không bị Unikey/EVKey làm lỗi dấu.
    """
    if not is_windows() or not text:
        return False
    try:
        from ctypes import wintypes

        input_keyboard = 1
        keyeventf_keyup = 0x0002
        keyeventf_unicode = 0x0004
        vk_return = 0x0D
        ulong_ptr = ctypes.c_uint64 if ctypes.sizeof(ctypes.c_void_p) == 8 else ctypes.c_uint32

        class MOUSEINPUT(ctypes.Structure):
            _fields_ = [
                ("dx", wintypes.LONG),
                ("dy", wintypes.LONG),
                ("mouseData", wintypes.DWORD),
                ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD),
                ("dwExtraInfo", ulong_ptr),
            ]

        class KEYBDINPUT(ctypes.Structure):
            _fields_ = [
                ("wVk", wintypes.WORD),
                ("wScan", wintypes.WORD),
                ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD),
                ("dwExtraInfo", ulong_ptr),
            ]

        class HARDWAREINPUT(ctypes.Structure):
            _fields_ = [
                ("uMsg", wintypes.DWORD),
                ("wParamL", wintypes.WORD),
                ("wParamH", wintypes.WORD),
            ]

        class _INPUT_UNION(ctypes.Union):
            _fields_ = [
                ("mi", MOUSEINPUT),
                ("ki", KEYBDINPUT),
                ("hi", HARDWAREINPUT),
            ]

        class INPUT(ctypes.Structure):
            _anonymous_ = ("u",)
            _fields_ = [
                ("type", wintypes.DWORD),
                ("u", _INPUT_UNION),
            ]

        utf16 = text.encode("utf-16-le")
        code_units = struct.unpack(f"<{len(utf16) // 2}H", utf16)

        text_events: list[INPUT] = []
        for unit in code_units:
            down = INPUT(type=input_keyboard)
            down.ki = KEYBDINPUT(wVk=0, wScan=unit, dwFlags=keyeventf_unicode, time=0, dwExtraInfo=0)
            up = INPUT(type=input_keyboard)
            up.ki = KEYBDINPUT(
                wVk=0, wScan=unit, dwFlags=keyeventf_unicode | keyeventf_keyup, time=0, dwExtraInfo=0
            )
            text_events.append(down)
            text_events.append(up)

        if not text_events and not press_enter:
            return False

        user32 = ctypes.windll.user32
        user32.SendInput.argtypes = [wintypes.UINT, ctypes.POINTER(INPUT), ctypes.c_int]
        user32.SendInput.restype = wintypes.UINT

        input_size = ctypes.sizeof(INPUT)
        # Gửi cụm nhỏ 32 event + nghỉ 5ms để Chrome/Edge không rớt ký tự tiếng Việt dài
        chunk_size = 32
        sent_total = 0
        for i in range(0, len(text_events), chunk_size):
            chunk = text_events[i : i + chunk_size]
            arr = (INPUT * len(chunk))(*chunk)
            sent_total += int(user32.SendInput(len(chunk), arr, input_size))
            if i + chunk_size < len(text_events):
                time.sleep(0.005)

        expected_total = len(text_events)
        if press_enter:
            time.sleep(0.02)
            enter_down = INPUT(type=input_keyboard)
            enter_down.ki = KEYBDINPUT(wVk=vk_return, wScan=0, dwFlags=0, time=0, dwExtraInfo=0)
            enter_up = INPUT(type=input_keyboard)
            enter_up.ki = KEYBDINPUT(
                wVk=vk_return, wScan=0, dwFlags=keyeventf_keyup, time=0, dwExtraInfo=0
            )
            enter_arr = (INPUT * 2)(enter_down, enter_up)
            sent_total += int(user32.SendInput(2, enter_arr, input_size))
            expected_total += 2

        return sent_total == expected_total
    except Exception as exc:
        print(f"[WARN] Không gửi được phím chuyển tiếp (SendInput): {exc}")
        return False


# ---------------------------------------------------------------------------
# Đọc Serial, giải mã QR Camera & phân tích CCCD
# ---------------------------------------------------------------------------


def clean_raw_text(raw_text: str) -> str:
    return raw_text.replace("\ufeff", "").replace("\x00", "").strip()


def read_scan(ser: Any, idle_flush_seconds: float = IDLE_FLUSH_SECONDS) -> str | None:
    """Đọc trọn 1 lần quét: kết thúc khi gặp CR/LF hoặc im lặng quá idle_flush_seconds."""
    buf = bytearray()
    last_rx_time: float | None = None

    while True:
        waiting = getattr(ser, "in_waiting", 0) or 0
        chunk = ser.read(waiting if waiting > 0 else 1)
        if chunk:
            now = time.monotonic()
            for b in chunk:
                if b in (0x0A, 0x0D):
                    if buf:
                        text = clean_raw_text(buf.decode("utf-8", errors="replace"))
                        return text or None
                    continue
                buf.append(b)
            last_rx_time = now
        else:
            if buf and last_rx_time is not None:
                if (time.monotonic() - last_rx_time) >= idle_flush_seconds:
                    text = clean_raw_text(buf.decode("utf-8", errors="replace"))
                    return text or None
            else:
                return None


def _extract_zxing_result(
    results: list[Any],
    scale: float = 1.0,
    offset_x: int = 0,
    offset_y: int = 0,
) -> tuple[str, list[tuple[int, int]] | None] | None:
    for res in results:
        pos = res.position
        pts = [
            (int(pos.top_left.x / scale) + offset_x, int(pos.top_left.y / scale) + offset_y),
            (int(pos.top_right.x / scale) + offset_x, int(pos.top_right.y / scale) + offset_y),
            (int(pos.bottom_right.x / scale) + offset_x, int(pos.bottom_right.y / scale) + offset_y),
            (int(pos.bottom_left.x / scale) + offset_x, int(pos.bottom_left.y / scale) + offset_y),
        ]
        raw_bytes = getattr(res, "bytes", b"")
        if raw_bytes:
            try:
                text = raw_bytes.decode("utf-8")
            except UnicodeDecodeError:
                text = res.text or raw_bytes.decode("utf-8", errors="replace")
        else:
            text = res.text or ""
        text = clean_raw_text(text)
        if text:
            return text, pts
    return None


def decode_qr_from_frame(
    frame: Any,
    cv_detector: Any | None = None,
) -> tuple[str, list[tuple[int, int]] | None]:
    """Giải mã QR CCCD mật độ cao: ưu tiên zxing-cpp + CLAHE + crop, fallback OpenCV."""
    gray = None
    if zxingcpp is not None:
        qr_fmt = zxingcpp.BarcodeFormat.QRCode
        found = _extract_zxing_result(
            zxingcpp.read_barcodes(frame, formats=qr_fmt, try_rotate=True, try_downscale=True)
        )
        if found is not None:
            return found

        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY) if len(frame.shape) == 3 else frame
        clahe_img = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(gray)
        found = _extract_zxing_result(
            zxingcpp.read_barcodes(clahe_img, formats=qr_fmt, try_rotate=True, try_downscale=True)
        )
        if found is not None:
            return found

        h, w = clahe_img.shape[:2]
        x1, y1 = int(w * 0.2), int(h * 0.2)
        x2, y2 = int(w * 0.8), int(h * 0.8)
        crop = clahe_img[y1:y2, x1:x2]
        if crop.size > 0:
            enlarged = cv2.resize(crop, None, fx=1.5, fy=1.5, interpolation=cv2.INTER_CUBIC)
            found = _extract_zxing_result(
                zxingcpp.read_barcodes(enlarged, formats=qr_fmt, try_rotate=True, try_downscale=True),
                scale=1.5,
                offset_x=x1,
                offset_y=y1,
            )
            if found is not None:
                return found

    detector = cv_detector or cv2.QRCodeDetector()
    raw_text, points, _ = detector.detectAndDecode(frame)
    pts_list: list[tuple[int, int]] | None = None
    if points is not None and len(points) > 0:
        pts_list = [(int(p[0]), int(p[1])) for p in points[0]]
    if raw_text:
        return clean_raw_text(raw_text), pts_list

    if pts_list:
        h, w = frame.shape[:2]
        xs = [p[0] for p in pts_list]
        ys = [p[1] for p in pts_list]
        pad = 24
        x1, y1 = max(0, min(xs) - pad), max(0, min(ys) - pad)
        x2, y2 = min(w, max(xs) + pad), min(h, max(ys) + pad)
        if x2 > x1 and y2 > y1:
            if gray is None:
                gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY) if len(frame.shape) == 3 else frame
            enlarged = cv2.resize(gray[y1:y2, x1:x2], None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
            if zxingcpp is not None:
                found = _extract_zxing_result(
                    zxingcpp.read_barcodes(
                        enlarged,
                        formats=zxingcpp.BarcodeFormat.QRCode,
                        try_rotate=True,
                        try_downscale=True,
                    ),
                    scale=2.0,
                    offset_x=x1,
                    offset_y=y1,
                )
                if found is not None:
                    return found
            _, thresh = cv2.threshold(enlarged, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            for candidate in (enlarged, thresh):
                decoded, _, _ = detector.detectAndDecode(candidate)
                if decoded:
                    return clean_raw_text(decoded), pts_list

    return "", pts_list


def format_date(date_str: str) -> str:
    cleaned = clean_raw_text(date_str)
    if len(cleaned) == 8 and cleaned.isdigit():
        return f"{cleaned[0:2]}/{cleaned[2:4]}/{cleaned[4:8]}"
    if len(cleaned) == 4 and cleaned.isdigit():
        return cleaned
    return cleaned


def clean_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/*?:"<>|]', "", name)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned or "KhachHang"


def parse_cccd_qr(raw_data: str, now: datetime | None = None) -> dict[str, str] | None:
    cleaned = clean_raw_text(raw_data)
    # Loại bỏ tiền tố AIM Symbology ID (vd ]Q1, ]Q3) nếu máy quét Zebra có bật
    cleaned = re.sub(r"^\]Q\d", "", cleaned).strip()
    if not cleaned:
        return None
    parts = [p.strip() for p in cleaned.split("|")]
    if len(parts) < 7:
        return None

    current = now or datetime.now()
    gioi_tinh = parts[4]
    gt_low = gioi_tinh.lower()
    if gt_low == "nam":
        danh_xung = "Ông"
    elif gt_low in ("nữ", "nu"):
        danh_xung = "Bà"
    else:
        danh_xung = "Ông/Bà"

    return {
        "so_cccd": parts[0],
        "so_cmnd_cu": parts[1],
        "ho_ten": parts[2],
        "ngay_sinh": format_date(parts[3]),
        "gioi_tinh": gioi_tinh,
        "danh_xung": danh_xung,
        "dia_chi": parts[5],
        "ngay_cap": format_date(parts[6]),
        "ngay_het_han": format_date(parts[7]) if len(parts) >= 8 else "",
        "ngay_hien_tai": current.strftime("%d/%m/%Y"),
        "ngay_ky": current.strftime("%d"),
        "thang_ky": current.strftime("%m"),
        "nam_ky": current.strftime("%Y"),
    }


# ---------------------------------------------------------------------------
# Xuất file Word & log CSV
# ---------------------------------------------------------------------------


def get_unique_output_path(output_dir: Path, base_name: str, ext: str = ".docx") -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    suffix = ext if ext.startswith(".") else f".{ext}"
    candidate = output_dir / f"{base_name}{suffix}"
    if not candidate.exists():
        return candidate
    counter = 1
    while True:
        candidate = output_dir / f"{base_name}_{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def _date_to_compact(date_str: str) -> str:
    """Chuyển DD/MM/YYYY về DDMMYYYY để ghép lại chuỗi QR khi xuất lại phiếu."""
    cleaned = clean_raw_text(date_str)
    m = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", cleaned)
    if m:
        return f"{m.group(1)}{m.group(2)}{m.group(3)}"
    return cleaned


def build_qr_payload_from_record(record: dict[str, Any]) -> str:
    """Ghép lại chuỗi QR CCCD chuẩn từ dữ liệu lịch sử hoặc last_scan.context."""
    fields = [
        str(record.get("so_cccd") or "").strip(),
        str(record.get("so_cmnd_cu") or "").strip(),
        str(record.get("ho_ten") or "").strip(),
        _date_to_compact(str(record.get("ngay_sinh") or "")),
        str(record.get("gioi_tinh") or "").strip(),
        str(record.get("dia_chi") or "").strip(),
        _date_to_compact(str(record.get("ngay_cap") or "")),
    ]
    exp = _date_to_compact(str(record.get("ngay_het_han") or ""))
    if exp:
        fields.append(exp)
    return "|".join(fields)


def inspect_template_file(template_path: Path) -> dict[str, Any]:
    """Kiểm tra các từ khóa {{ ... }} đang có trong file mẫu Word (.docx)."""
    if not template_path.is_file():
        return {
            "exists": False,
            "found_vars": [],
            "missing_recommended": list(RECOMMENDED_TEMPLATE_VARS),
            "error": f"Không tìm thấy file mẫu: {template_path.name}",
        }
    try:
        from docx import Document

        doc = Document(str(template_path))
        chunks: list[str] = [p.text for p in doc.paragraphs]
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    chunks.append(cell.text)
        for sec in doc.sections:
            chunks.extend(p.text for p in sec.header.paragraphs)
            chunks.extend(p.text for p in sec.footer.paragraphs)

        full_text = "\n".join(chunks)
        found = sorted(set(re.findall(r"\{\{\s*([a-zA-Z0-9_]+)\s*\}\}", full_text)))
        missing = [v for v in RECOMMENDED_TEMPLATE_VARS if v not in found]
        return {
            "exists": True,
            "found_vars": found,
            "missing_recommended": missing,
            "error": None,
        }
    except Exception as exc:
        return {
            "exists": True,
            "found_vars": [],
            "missing_recommended": list(RECOMMENDED_TEMPLATE_VARS),
            "error": f"Không đọc được file mẫu: {exc}",
        }


def log_scan_csv(output_dir: Path, context: dict[str, str], output_file: Path) -> tuple[bool, str | None]:
    output_dir.mkdir(parents=True, exist_ok=True)
    csv_path = output_dir / CSV_LOG_NAME
    file_exists = csv_path.exists()
    headers = [
        "thoi_gian_quet",
        "so_cccd",
        "so_cmnd_cu",
        "ho_ten",
        "ngay_sinh",
        "gioi_tinh",
        "dia_chi",
        "ngay_cap",
        "ngay_het_han",
        "file_hop_dong",
    ]
    try:
        rel_path = output_file.relative_to(output_dir).as_posix()
    except ValueError:
        rel_path = output_file.name

    row = {
        "thoi_gian_quet": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "so_cccd": context.get("so_cccd", ""),
        "so_cmnd_cu": context.get("so_cmnd_cu", ""),
        "ho_ten": context.get("ho_ten", ""),
        "ngay_sinh": context.get("ngay_sinh", ""),
        "gioi_tinh": context.get("gioi_tinh", ""),
        "dia_chi": context.get("dia_chi", ""),
        "ngay_cap": context.get("ngay_cap", ""),
        "ngay_het_han": context.get("ngay_het_han", ""),
        "file_hop_dong": rel_path,
    }
    try:
        with csv_path.open("a", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=headers)
            if not file_exists:
                writer.writeheader()
            writer.writerow(row)
        return True, None
    except PermissionError:
        return False, f"Không ghi được {CSV_LOG_NAME} (file đang mở trong Excel — phiếu Word vẫn đã xuất)."
    except OSError as exc:
        return False, f"Lỗi ghi log CSV: {exc}"


def create_contract(
    raw_data: str,
    template_path: Path,
    output_dir: Path,
    auto_open_word: bool = True,
    write_csv: bool = True,
) -> Path | None:
    if DocxTemplate is None:
        raise RuntimeError("Chưa cài thư viện 'docxtpl'. Chạy: pip install -r requirements.txt")

    context = parse_cccd_qr(raw_data)
    if context is None or not template_path.is_file():
        return None

    doc = DocxTemplate(str(template_path))
    doc.render(context)

    safe_name = clean_filename(context["ho_ten"])
    safe_cccd = clean_filename(context["so_cccd"])
    base_name = f"{safe_cccd}_{safe_name}"
    contract_dir = output_dir / base_name
    contract_dir.mkdir(parents=True, exist_ok=True)

    output_file = get_unique_output_path(contract_dir, base_name, ".docx")
    saved_path: Path | None = None
    attempt_path = output_file
    for idx in range(1, 100):
        try:
            doc.save(str(attempt_path))
            saved_path = attempt_path
            break
        except PermissionError:
            attempt_path = contract_dir / f"{base_name}_{idx}.docx"
            while attempt_path.exists():
                idx += 1
                attempt_path = contract_dir / f"{base_name}_{idx}.docx"

    if saved_path is None:
        return None

    if write_csv:
        log_scan_csv(output_dir, context, saved_path)

    if auto_open_word:
        try:
            open_file_default(saved_path)
        except Exception:
            pass

    return saved_path


def list_docx_files(app_dir: Path) -> list[str]:
    if not app_dir.is_dir():
        return []
    return [
        p.name
        for p in sorted(app_dir.iterdir())
        if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$")
    ]


def read_history_rows(output_dir: Path) -> list[dict[str, str]]:
    csv_path = output_dir / CSV_LOG_NAME
    if not csv_path.is_file():
        return []
    try:
        with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        rows.reverse()
        return rows
    except OSError:
        return []


def compute_stats(output_dir: Path) -> dict[str, int]:
    rows = read_history_rows(output_dir)
    today_prefix = datetime.now().strftime("%Y-%m-%d")
    today_count = sum(1 for r in rows if (r.get("thoi_gian_quet") or "").startswith(today_prefix))
    return {"today": today_count, "total": len(rows)}


# ---------------------------------------------------------------------------
# Trạng thái ứng dụng & Worker Threads
# ---------------------------------------------------------------------------


class AppState:
    """Quản lý trạng thái dùng chung giữa HTTP server, thread máy quét và thread camera."""

    def __init__(self, app_dir: Path) -> None:
        self.app_dir = app_dir
        self.lock = threading.Lock()
        self.config: dict[str, Any] = load_config(app_dir)

        self.scanner_stop_event = threading.Event()
        self.scanner_thread: threading.Thread | None = None
        self.scanner_state: str = "idle"  # idle | waiting | connected | error
        self.scanner_port: str | None = None
        self.scanner_wait_count: int = 0
        self.scanner_message: str = "Chưa bắt đầu lắng nghe."

        self.camera_stop_event = threading.Event()
        self.camera_thread: threading.Thread | None = None
        self.camera_running: bool = False
        self.camera_error: bool = False
        self.camera_message: str = "Camera đang tắt."
        self.latest_jpeg: bytes | None = None
        self.frame_cond = threading.Condition()

        self.last_scan: dict[str, Any] | None = None
        self.last_scan_seq: int = 0
        self.stats_cache_key: tuple[str, int, int, str] | None = None
        self.stats_cache_value: dict[str, int] = {"today": 0, "total": 0}
        self.logs: deque[dict[str, str]] = deque(maxlen=15)
        self.add_log("Ứng dụng đã sẵn sàng.", "info")

    def compute_stats_cached(self, output_dir: Path) -> dict[str, int]:
        """Cache thống kê CSV theo (path, mtime_ns, size, ngày) để không đọc đĩa mỗi 0.9s."""
        csv_path = output_dir / CSV_LOG_NAME
        today_str = datetime.now().strftime("%Y-%m-%d")
        if not csv_path.is_file():
            with self.lock:
                self.stats_cache_key = None
                self.stats_cache_value = {"today": 0, "total": 0}
                return dict(self.stats_cache_value)
        try:
            st = csv_path.stat()
            cache_key = (str(csv_path), st.st_mtime_ns, st.st_size, today_str)
        except OSError:
            return {"today": 0, "total": 0}

        with self.lock:
            if self.stats_cache_key == cache_key:
                return dict(self.stats_cache_value)

        stats = compute_stats(output_dir)
        with self.lock:
            self.stats_cache_key = cache_key
            self.stats_cache_value = dict(stats)
        return stats

    def add_log(self, text: str, level: str = "info") -> None:
        entry = {
            "time": datetime.now().strftime("%H:%M:%S"),
            "text": text,
            "level": level,
        }
        with self.lock:
            self.logs.appendleft(entry)

    def get_paths(self) -> tuple[Path, Path]:
        with self.lock:
            cfg = dict(self.config)
        tpl = resolve_app_path(self.app_dir, str(cfg.get("template_file") or TEMPLATE_FILE))
        out = resolve_app_path(self.app_dir, str(cfg.get("output_dir") or OUTPUT_DIR_NAME))
        return tpl, out

    def get_status(self) -> dict[str, Any]:
        decoder = (
            "zxing-cpp + OpenCV"
            if zxingcpp is not None and cv2 is not None
            else ("OpenCV" if cv2 is not None else "Chưa cài opencv-python")
        )
        _, output_dir = self.get_paths()
        stats = self.compute_stats_cached(output_dir)
        with self.lock:
            return {
                "template_file": self.config.get("template_file") or TEMPLATE_FILE,
                "output_dir": self.config.get("output_dir") or OUTPUT_DIR_NAME,
                "forward_to_keyboard": bool(self.config.get("forward_to_keyboard", True)),
                "forward_press_enter": bool(self.config.get("forward_press_enter", True)),
                "auto_open_word": bool(self.config.get("auto_open_word", True)),
                "auto_start_scanner": bool(self.config.get("auto_start_scanner", True)),
                "sound_on_scan": bool(self.config.get("sound_on_scan", True)),
                "stats": stats,
                "scanner": {
                    "running": self.scanner_thread is not None and self.scanner_thread.is_alive(),
                    "state": self.scanner_state,
                    "port": self.scanner_port,
                    "wait_count": self.scanner_wait_count,
                    "message": self.scanner_message,
                },
                "camera": {
                    "running": self.camera_running,
                    "error": self.camera_error,
                    "message": self.camera_message,
                    "decoder": decoder,
                },
                "last_scan": self.last_scan,
                "logs": list(self.logs),
            }

    def process_qr_payload(self, raw_text: str, source: str) -> Path | None:
        context = parse_cccd_qr(raw_text)
        if context is None:
            self.add_log(f"Dữ liệu không phải QR CCCD ({source}): {raw_text[:40]}", "warn")
            return None

        with self.lock:
            cfg = dict(self.config)
        template_path = resolve_app_path(self.app_dir, str(cfg.get("template_file") or TEMPLATE_FILE))
        output_dir = resolve_app_path(self.app_dir, str(cfg.get("output_dir") or OUTPUT_DIR_NAME))
        auto_open = bool(cfg.get("auto_open_word", True))

        if not template_path.is_file():
            self.add_log(f"Không tìm thấy file mẫu: {template_path.name}", "err")
            return None

        saved = create_contract(
            raw_text,
            template_path=template_path,
            output_dir=output_dir,
            auto_open_word=auto_open,
            write_csv=False,
        )
        if saved is None:
            self.add_log(f"Không thể xuất phiếu cho {context['ho_ten']}", "err")
            return None

        csv_ok, csv_err = log_scan_csv(output_dir, context, saved)
        if not csv_ok and csv_err:
            self.add_log(csv_err, "warn")

        try:
            rel_path = saved.relative_to(output_dir).as_posix()
        except ValueError:
            rel_path = saved.name

        with self.lock:
            self.last_scan_seq += 1
            self.last_scan = {
                "seq": self.last_scan_seq,
                "scanned_at": datetime.now().strftime("%H:%M:%S %d/%m/%Y"),
                "source": source,
                "context": context,
                "file_path": rel_path,
                "file_name": saved.name,
            }
        self.add_log(f"Đã xuất phiếu ({source}): {context['ho_ten']} — {context['so_cccd']}", "ok")
        return saved

    # --- Zebra Scanner Thread ---
    def start_scanner(self) -> tuple[bool, str]:
        if serial is None or DocxTemplate is None:
            return False, "Thiếu thư viện pyserial hoặc docxtpl."
        with self.lock:
            if self.scanner_thread is not None and self.scanner_thread.is_alive():
                return True, "Máy quét đang lắng nghe."
            self.scanner_stop_event.clear()
            self.scanner_state = "waiting"
            self.scanner_wait_count = 0
            self.scanner_port = None
            self.scanner_message = "Đang tìm cổng COM của Zebra DS9308..."
            self.scanner_thread = threading.Thread(target=self._scanner_loop, daemon=True)
            self.scanner_thread.start()
        self.add_log("Đã bật lắng nghe máy quét Zebra DS9308.", "info")
        return True, "OK"

    def stop_scanner(self) -> None:
        self.scanner_stop_event.set()
        thread = self.scanner_thread
        if thread is not None and thread.is_alive():
            thread.join(timeout=2.5)
        with self.lock:
            self.scanner_thread = None
            self.scanner_state = "idle"
            self.scanner_port = None
            self.scanner_wait_count = 0
            self.scanner_message = "Đã dừng lắng nghe."
        self.add_log("Đã dừng lắng nghe máy quét Zebra DS9308.", "info")

    def _scanner_loop(self) -> None:
        last_scan: tuple[str, float] | None = None
        shown_non_cdc = False

        while not self.scanner_stop_event.is_set():
            with self.lock:
                cfg = dict(self.config)
            preferred_port = cfg.get("com_port") or None
            baud_rate = int(cfg.get("baud_rate") or BAUD_RATE)
            debounce_seconds = float(cfg.get("debounce_seconds", DEBOUNCE_SECONDS))
            forward_to_keyboard = bool(cfg.get("forward_to_keyboard", True))
            forward_press_enter = bool(cfg.get("forward_press_enter", True))
            auto_open_word = bool(cfg.get("auto_open_word", True))

            port = find_zebra_com_port(preferred_port)
            if not port:
                non_cdc, classes = is_zebra_connected_non_cdc()
                if non_cdc:
                    with self.lock:
                        self.scanner_state = "waiting"
                        self.scanner_port = None
                        self.scanner_wait_count = 0
                        self.scanner_message = (
                            f"Đã thấy Zebra DS9308 ({', '.join(classes)}) nhưng chưa ở chế độ USB CDC Host."
                        )
                    if not shown_non_cdc:
                        self.add_log(
                            "Zebra DS9308 chưa chuyển sang USB CDC Host — vào tab Cổng COM & Driver.",
                            "warn",
                        )
                        shown_non_cdc = True
                else:
                    shown_non_cdc = False
                    with self.lock:
                        self.scanner_state = "waiting"
                        self.scanner_port = None
                        self.scanner_wait_count += 1
                        self.scanner_message = "Chưa tìm thấy cổng COM của Zebra DS9308..."
                self.scanner_stop_event.wait(RECONNECT_INTERVAL_SECONDS)
                continue

            shown_non_cdc = False
            with self.lock:
                self.scanner_state = "connected"
                self.scanner_port = port
                self.scanner_wait_count = 0
                self.scanner_message = f"Đang lắng nghe {port} (baud {baud_rate})..."
            self.add_log(f"Đã kết nối cổng {port}.", "ok")

            try:
                with serial.Serial(port, baud_rate, timeout=0.05) as ser:
                    while not self.scanner_stop_event.is_set():
                        raw_text = read_scan(ser)
                        if not raw_text:
                            continue

                        now_mono = time.monotonic()
                        ctx = parse_cccd_qr(raw_text)
                        dedup_key = ctx["so_cccd"] if ctx is not None else raw_text
                        if (
                            last_scan is not None
                            and last_scan[0] == dedup_key
                            and (now_mono - last_scan[1]) < debounce_seconds
                        ):
                            continue
                        last_scan = (dedup_key, now_mono)

                        if forward_to_keyboard:
                            if send_text_as_keystrokes(raw_text, press_enter=forward_press_enter):
                                self.add_log("Đã gõ chuyển tiếp dữ liệu sang Web/App đang mở.", "info")
                                if auto_open_word and ctx is not None:
                                    time.sleep(0.2)

                        if ctx is None:
                            self.add_log("Đã nhận mã không phải QR CCCD.", "warn")
                            continue

                        self.process_qr_payload(raw_text, source=f"Zebra {port}")
            except Exception as exc:
                if self.scanner_stop_event.is_set():
                    break
                with self.lock:
                    self.scanner_state = "error"
                    self.scanner_port = None
                    self.scanner_message = f"Mất kết nối {port}: {exc}. Đang thử lại..."
                self.add_log(f"Mất kết nối {port}: {exc}", "err")
                self.scanner_stop_event.wait(RECONNECT_INTERVAL_SECONDS)

        with self.lock:
            self.scanner_state = "idle"
            self.scanner_port = None
            self.scanner_wait_count = 0

    # --- Camera Thread ---
    def start_camera(self) -> tuple[bool, str]:
        if cv2 is None:
            return False, "Chưa cài opencv-python."
        with self.lock:
            if self.camera_thread is not None and self.camera_thread.is_alive():
                return True, "Camera đang chạy."
            self.camera_stop_event.clear()
            self.camera_running = True
            self.camera_error = False
            self.camera_message = "Đang khởi động camera..."
            self.latest_jpeg = None
            self.camera_thread = threading.Thread(target=self._camera_loop, daemon=True)
            self.camera_thread.start()
        self.add_log("Đã bật camera quét thử QR.", "info")
        return True, "OK"

    def stop_camera(self) -> None:
        self.camera_stop_event.set()
        thread = self.camera_thread
        if thread is not None and thread.is_alive():
            thread.join(timeout=3.0)
        with self.frame_cond:
            self.latest_jpeg = None
            self.frame_cond.notify_all()
        with self.lock:
            self.camera_thread = None
            self.camera_running = False
            self.camera_error = False
            self.camera_message = "Camera đang tắt."
        self.add_log("Đã tắt camera.", "info")

    def _camera_loop(self) -> None:
        cap = cv2.VideoCapture(0)
        if not cap.isOpened():
            with self.lock:
                self.camera_running = False
                self.camera_error = True
                self.camera_message = "Không mở được camera (kiểm tra quyền Camera cho Terminal)."
            self.add_log("Không mở được camera.", "err")
            return

        cap.set(cv2.CAP_PROP_FRAME_WIDTH, 1280)
        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 720)
        cap.set(cv2.CAP_PROP_AUTOFOCUS, 1)

        detector = cv2.QRCodeDetector()
        last_scan: tuple[str, float] | None = None
        last_decode_time = 0.0
        cached_pts: list[tuple[int, int]] | None = None
        cached_label: str = ""
        cached_color: tuple[int, int, int] = (0, 200, 255)
        cached_until = 0.0

        with self.lock:
            self.camera_message = "Đưa mã QR CCCD vào khung hình..."

        try:
            while not self.camera_stop_event.is_set():
                ok, frame = cap.read()
                if not ok:
                    time.sleep(0.05)
                    continue

                now_mono = time.monotonic()
                # Chỉ chạy decode mỗi 0.12s (~8 lần/giây) để giảm mạnh tải CPU
                if (now_mono - last_decode_time) >= 0.12:
                    last_decode_time = now_mono
                    raw_text, pts = decode_qr_from_frame(frame, detector)
                    if pts or raw_text:
                        cached_pts = pts
                        cached_until = now_mono + 0.45
                    if raw_text:
                        ctx = parse_cccd_qr(raw_text)
                        if ctx is None:
                            cached_label = "QR khong dung dinh dang CCCD"
                            cached_color = (0, 0, 255)
                        else:
                            with self.lock:
                                debounce_seconds = float(
                                    self.config.get("debounce_seconds", DEBOUNCE_SECONDS)
                                )
                            cccd_id = ctx["so_cccd"]
                            if (
                                last_scan is None
                                or last_scan[0] != cccd_id
                                or (now_mono - last_scan[1]) >= debounce_seconds
                            ):
                                last_scan = (cccd_id, now_mono)
                                self.process_qr_payload(raw_text, source="Camera")
                            cached_label = f"OK: {cccd_id}"
                            cached_color = (0, 200, 0)
                    elif pts:
                        cached_label = "Thay khung QR - giu yen / du sang"
                        cached_color = (0, 200, 255)

                if now_mono <= cached_until:
                    if cached_pts:
                        for i in range(len(cached_pts)):
                            cv2.line(
                                frame,
                                cached_pts[i],
                                cached_pts[(i + 1) % len(cached_pts)],
                                cached_color,
                                3,
                            )
                    if cached_label:
                        cv2.putText(
                            frame,
                            cached_label,
                            (18, 40),
                            cv2.FONT_HERSHEY_SIMPLEX,
                            0.88,
                            cached_color,
                            2,
                        )

                encoded_ok, buffer = cv2.imencode(".jpg", frame, [int(cv2.IMWRITE_JPEG_QUALITY), 80])
                if encoded_ok:
                    with self.frame_cond:
                        self.latest_jpeg = buffer.tobytes()
                        self.frame_cond.notify_all()
                time.sleep(0.03)
        finally:
            cap.release()
            with self.frame_cond:
                self.latest_jpeg = None
                self.frame_cond.notify_all()
            with self.lock:
                self.camera_running = False
                if not self.camera_error:
                    self.camera_message = "Camera đang tắt."


# ---------------------------------------------------------------------------
# HTTP Server & API Endpoints
# ---------------------------------------------------------------------------


def make_handler(
    state: AppState,
    ui_dir: Path,
    shutdown_callback: Callable[[], None] | None = None,
):
    class GuiHandler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            return

        def _send_json(self, payload: dict[str, Any], status: int = HTTPStatus.OK) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def _read_json(self) -> dict[str, Any]:
            length = int(self.headers.get("Content-Length") or 0)
            if length <= 0:
                return {}
            return json.loads(self.rfile.read(length).decode("utf-8"))

        def do_GET(self) -> None:  # noqa: N802
            path = urlparse(self.path).path

            if path in ("/", "/index.html"):
                html_file = ui_dir / "index.html"
                if not html_file.is_file():
                    self._send_json({"error": "Không tìm thấy ui/index.html"}, HTTPStatus.NOT_FOUND)
                    return
                body = html_file.read_bytes()
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return

            if path == "/api/status":
                self._send_json(state.get_status())
                return

            if path == "/api/config":
                with state.lock:
                    cfg = dict(state.config)
                tpl_path, _ = state.get_paths()
                self._send_json(
                    {
                        "config": cfg,
                        "ports": list_serial_ports_info(),
                        "docx_files": list_docx_files(state.app_dir),
                        "template_info": inspect_template_file(tpl_path),
                    }
                )
                return

            if path == "/api/ports":
                with state.lock:
                    preferred = state.config.get("com_port") or None
                detected = find_zebra_com_port(preferred)
                non_cdc, classes = is_zebra_connected_non_cdc()
                installer = find_driver_installer(state.app_dir)
                barcode = find_mode_barcode_asset(state.app_dir)
                self._send_json(
                    {
                        "is_windows": is_windows(),
                        "driver_installed": is_zebra_cdc_driver_installed() if is_windows() else True,
                        "installer_name": installer.name if installer else None,
                        "barcode_asset": barcode.name if barcode else None,
                        "detected_port": detected,
                        "non_cdc": non_cdc,
                        "non_cdc_classes": classes,
                        "ports": list_serial_ports_info(),
                    }
                )
                return

            if path == "/api/history":
                _, output_dir = state.get_paths()
                self._send_json({"rows": read_history_rows(output_dir)})
                return

            if path == "/api/camera/stream":
                self._serve_mjpeg()
                return

            self._send_json({"error": "Không tìm thấy endpoint"}, HTTPStatus.NOT_FOUND)

        def do_POST(self) -> None:  # noqa: N802
            path = urlparse(self.path).path

            try:
                body = self._read_json()
            except (ValueError, UnicodeDecodeError):
                self._send_json({"error": "JSON không hợp lệ."}, HTTPStatus.BAD_REQUEST)
                return

            if path == "/api/scanner/start":
                ok, msg = state.start_scanner()
                self._send_json(
                    {"ok": ok, "message": msg} if ok else {"error": msg},
                    HTTPStatus.OK if ok else HTTPStatus.BAD_REQUEST,
                )
                return

            if path == "/api/scanner/stop":
                state.stop_scanner()
                self._send_json({"ok": True})
                return

            if path == "/api/camera/start":
                ok, msg = state.start_camera()
                self._send_json(
                    {"ok": ok, "message": msg} if ok else {"error": msg},
                    HTTPStatus.OK if ok else HTTPStatus.BAD_REQUEST,
                )
                return

            if path == "/api/camera/stop":
                state.stop_camera()
                self._send_json({"ok": True})
                return

            if path == "/api/manual-scan":
                raw = str(body.get("raw_data") or "").strip()
                if not raw:
                    self._send_json({"error": "Thiếu dữ liệu QR."}, HTTPStatus.BAD_REQUEST)
                    return
                if parse_cccd_qr(raw) is None:
                    self._send_json(
                        {"error": "Chuỗi QR không đúng định dạng CCCD (cần ít nhất 7 trường ngăn bởi '|')."},
                        HTTPStatus.BAD_REQUEST,
                    )
                    return
                saved = state.process_qr_payload(raw, source="Nhập tay")
                if saved is None:
                    self._send_json(
                        {"error": "Không thể xuất file Word (kiểm tra file mẫu trong Cấu hình)."},
                        HTTPStatus.INTERNAL_SERVER_ERROR,
                    )
                    return
                self._send_json({"ok": True, "file_name": saved.name})
                return

            if path == "/api/config":
                try:
                    baud = int(body.get("baud_rate") or BAUD_RATE)
                    if baud <= 0:
                        raise ValueError("Baud rate phải > 0")
                    debounce = float(body.get("debounce_seconds", DEBOUNCE_SECONDS))
                    if debounce < 0:
                        raise ValueError("Thời gian chống quét đúp phải >= 0")
                except (TypeError, ValueError) as exc:
                    self._send_json({"error": f"Thông số không hợp lệ: {exc}"}, HTTPStatus.BAD_REQUEST)
                    return

                new_cfg = {
                    "com_port": (str(body.get("com_port")).strip() or None) if body.get("com_port") else None,
                    "baud_rate": baud,
                    "template_file": str(body.get("template_file") or TEMPLATE_FILE).strip(),
                    "output_dir": str(body.get("output_dir") or OUTPUT_DIR_NAME).strip(),
                    "auto_open_word": bool(body.get("auto_open_word", True)),
                    "debounce_seconds": debounce,
                    "forward_to_keyboard": bool(body.get("forward_to_keyboard", True)),
                    "forward_press_enter": bool(body.get("forward_press_enter", True)),
                    "auto_start_scanner": bool(body.get("auto_start_scanner", True)),
                    "sound_on_scan": bool(body.get("sound_on_scan", True)),
                }
                with state.lock:
                    old_port = state.config.get("com_port")
                    old_baud = int(state.config.get("baud_rate") or BAUD_RATE)
                    was_running = state.scanner_thread is not None and state.scanner_thread.is_alive()
                    state.config = new_cfg
                save_config(new_cfg, state.app_dir)
                restarted = False
                if was_running and (old_port != new_cfg["com_port"] or old_baud != new_cfg["baud_rate"]):
                    state.stop_scanner()
                    state.start_scanner()
                    restarted = True
                    state.add_log("Đã lưu cấu hình & tự khởi động lại kết nối cổng COM.", "ok")
                else:
                    state.add_log("Đã lưu cấu hình mới vào config.json.", "ok")
                tpl_path, _ = state.get_paths()
                self._send_json(
                    {
                        "ok": True,
                        "config": new_cfg,
                        "restarted": restarted,
                        "template_info": inspect_template_file(tpl_path),
                    }
                )
                return

            if path == "/api/config/reset":
                new_cfg = dict(DEFAULT_CONFIG)
                with state.lock:
                    old_port = state.config.get("com_port")
                    old_baud = int(state.config.get("baud_rate") or BAUD_RATE)
                    was_running = state.scanner_thread is not None and state.scanner_thread.is_alive()
                    state.config = new_cfg
                save_config(new_cfg, state.app_dir)
                if was_running and (old_port != new_cfg["com_port"] or old_baud != new_cfg["baud_rate"]):
                    state.stop_scanner()
                    state.start_scanner()
                state.add_log("Đã khôi phục cấu hình mặc định.", "info")
                tpl_path, _ = state.get_paths()
                self._send_json(
                    {
                        "ok": True,
                        "config": new_cfg,
                        "template_info": inspect_template_file(tpl_path),
                    }
                )
                return

            if path == "/api/reexport":
                if body.get("use_last"):
                    with state.lock:
                        record = dict(state.last_scan["context"]) if state.last_scan else None
                else:
                    record = body if isinstance(body, dict) else None
                if not record or not str(record.get("so_cccd") or "").strip():
                    self._send_json({"error": "Không có dữ liệu khách hàng để xuất lại."}, HTTPStatus.BAD_REQUEST)
                    return
                payload = build_qr_payload_from_record(record)
                if parse_cccd_qr(payload) is None:
                    self._send_json({"error": "Dữ liệu không đủ trường để xuất lại phiếu."}, HTTPStatus.BAD_REQUEST)
                    return
                saved = state.process_qr_payload(payload, source="Xuất lại")
                if saved is None:
                    self._send_json(
                        {"error": "Không thể xuất lại file Word (kiểm tra file mẫu trong Cấu hình)."},
                        HTTPStatus.INTERNAL_SERVER_ERROR,
                    )
                    return
                self._send_json({"ok": True, "file_name": saved.name})
                return

            if path == "/api/open":
                raw_target = str(body.get("path") or "").strip()
                reveal = bool(body.get("reveal", False))
                _, output_dir = state.get_paths()
                out_resolved = output_dir.resolve()
                app_resolved = state.app_dir.resolve()

                if raw_target == "__output_dir__":
                    output_dir.mkdir(parents=True, exist_ok=True)
                    open_file_default(output_dir)
                    self._send_json({"ok": True})
                    return

                if raw_target == "__csv_log__":
                    csv_path = output_dir / CSV_LOG_NAME
                    if not csv_path.is_file():
                        self._send_json({"error": "Chưa có file lịch sử lich_su_quet.csv."}, HTTPStatus.NOT_FOUND)
                        return
                    open_file_default(csv_path)
                    self._send_json({"ok": True})
                    return

                if not raw_target:
                    self._send_json({"error": "Thiếu đường dẫn cần mở."}, HTTPStatus.BAD_REQUEST)
                    return

                candidate = Path(raw_target)
                candidate = (output_dir / candidate).resolve() if not candidate.is_absolute() else candidate.resolve()

                in_allowed = candidate.is_relative_to(out_resolved) or candidate.is_relative_to(app_resolved)
                if not in_allowed:
                    self._send_json({"error": "Đường dẫn nằm ngoài thư mục cho phép."}, HTTPStatus.FORBIDDEN)
                    return
                if not candidate.exists():
                    self._send_json({"error": f"Không tìm thấy: {candidate.name}"}, HTTPStatus.NOT_FOUND)
                    return

                try:
                    if reveal:
                        reveal_in_file_manager(candidate)
                    else:
                        open_file_default(candidate)
                except Exception as exc:
                    self._send_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)
                    return
                self._send_json({"ok": True})
                return

            if path == "/api/driver/install":
                ok, msg = install_driver_gui(state.app_dir)
                state.add_log(msg, "ok" if ok else "err")
                self._send_json(
                    {"ok": ok, "message": msg} if ok else {"error": msg},
                    HTTPStatus.OK if ok else HTTPStatus.BAD_REQUEST,
                )
                return

            if path == "/api/assets/barcode":
                asset = find_mode_barcode_asset(state.app_dir)
                if asset is None:
                    self._send_json(
                        {"error": "Chưa có file mã vạch USB CDC Host trong thư mục assets/."},
                        HTTPStatus.NOT_FOUND,
                    )
                    return
                try:
                    open_file_default(asset)
                except Exception as exc:
                    self._send_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)
                    return
                self._send_json({"ok": True, "name": asset.name})
                return

            if path == "/api/shutdown":
                self._send_json({"ok": True, "message": "Đang tắt ứng dụng..."})
                if shutdown_callback is not None:
                    threading.Timer(0.2, shutdown_callback).start()
                return

            self._send_json({"error": "Không tìm thấy endpoint"}, HTTPStatus.NOT_FOUND)

        def _serve_mjpeg(self) -> None:
            self.send_response(HTTPStatus.OK)
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Type", "multipart/x-mixed-replace; boundary=frame")
            self.end_headers()
            last_sent: bytes | None = None
            try:
                while state.camera_running:
                    with state.frame_cond:
                        if state.latest_jpeg is None or state.latest_jpeg is last_sent:
                            state.frame_cond.wait(timeout=0.5)
                        frame = state.latest_jpeg
                    if frame is None or frame is last_sent:
                        continue
                    last_sent = frame
                    self.wfile.write(
                        b"--frame\r\n"
                        b"Content-Type: image/jpeg\r\n"
                        b"Content-Length: " + str(len(frame)).encode("ascii") + b"\r\n\r\n"
                        + frame + b"\r\n"
                    )
                    self.wfile.flush()
            except (BrokenPipeError, ConnectionResetError, OSError):
                return

    return GuiHandler


def find_free_port(preferred: int = 8765) -> int:
    for port in (preferred, *range(preferred + 1, preferred + 30)):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Ứng dụng Web GUI quét CCCD - Zebra DS9308.")
    parser.add_argument("--port", type=int, default=8765, help="Cổng local server (mặc định 8765).")
    parser.add_argument("--no-browser", action="store_true", help="Không tự mở trình duyệt.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    app_dir = get_app_dir()
    ui_dir = get_ui_dir()
    port = find_free_port(args.port)
    url = f"http://127.0.0.1:{port}"

    state = AppState(app_dir)
    server_ref: dict[str, ThreadingHTTPServer] = {}

    def trigger_shutdown() -> None:
        srv = server_ref.get("server")
        if srv is not None:
            srv.shutdown()

    server = ThreadingHTTPServer(("127.0.0.1", port), make_handler(state, ui_dir, trigger_shutdown))
    server_ref["server"] = server

    print("=== GIAO DIỆN QUÉT CCCD - ZEBRA DS9308 ===")
    print(f"[INFO] Đang chạy tại: {url}")
    print("[INFO] Nhấn Ctrl+C hoặc nút 'Tắt ứng dụng' trên giao diện để thoát.")

    if state.config.get("auto_start_scanner", True):
        state.start_scanner()

    if not args.no_browser:
        threading.Timer(0.35, lambda: webbrowser.open(url)).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[THOÁT] Đang dừng máy quét và camera...")
    finally:
        state.stop_scanner()
        state.stop_camera()
        server.server_close()
        print("[THOÁT] Đã đóng ứng dụng.")


if __name__ == "__main__":
    main()
