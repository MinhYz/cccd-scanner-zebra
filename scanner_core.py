"""
Backend lõi (scanner_core.py) cho ứng dụng Desktop quét QR CCCD — Zebra DS9308.

Quản lý USB CDC COM, Com2Key nội bộ (lọc cửa sổ TivaCloud), Camera QR,
xuất phiếu Word (docxtpl), lịch sử CSV, cấu hình & driver Windows.
"""

from __future__ import annotations

from collections import deque
import csv
import ctypes
from datetime import datetime
import json
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import sys
import threading
import time
from typing import Any
import urllib.parse
import urllib.request
import zipfile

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
    import numpy as np
except ImportError:  # pragma: no cover
    cv2 = None  # type: ignore[assignment]
    np = None  # type: ignore[assignment]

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
MAX_SCAN_BYTES = 8192
_CSV_LOCK = threading.Lock()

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
    "scan_mode": "auto",  # auto | word | web | both
    "web_window_keywords": "tiva, tivacloud",
    "theme_mode": "light",  # light | dark
    "show_welcome": True,
    "driver_download_url": "",
}

ZEBRA_DRIVER_PAGE_URL = "https://www.zebra.com/us/en/support-downloads/scanners/general-purpose-scanners/ds9308.html"

# ---------------------------------------------------------------------------
# Đường dẫn, hệ điều hành & cấu hình
# ---------------------------------------------------------------------------


def is_windows() -> bool:
    return sys.platform == "win32"


def get_app_dir() -> Path:
    """Trả về thư mục chứa file .exe (PyInstaller) hoặc chứa scanner_core.py."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resolve_app_path(app_dir: Path, raw_path: str) -> Path:
    path = Path(raw_path)
    return path if path.is_absolute() else app_dir / path


def load_config(app_dir: Path | None = None) -> dict[str, Any]:
    """Đọc config.json (nếu có), trộn với cấu hình mặc định và kiểm tra kiểu an toàn."""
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
    try:
        baud = int(config["baud_rate"])
        config["baud_rate"] = baud if baud > 0 else BAUD_RATE
    except (TypeError, ValueError):
        config["baud_rate"] = BAUD_RATE
    try:
        debounce = float(config["debounce_seconds"])
        config["debounce_seconds"] = debounce if debounce >= 0 else DEBOUNCE_SECONDS
    except (TypeError, ValueError):
        config["debounce_seconds"] = DEBOUNCE_SECONDS
    if str(config.get("scan_mode") or "").lower() not in ("auto", "word", "web", "both"):
        config["scan_mode"] = "auto"
    if str(config.get("theme_mode") or "").lower() not in ("light", "dark"):
        config["theme_mode"] = "light"
    else:
        config["theme_mode"] = str(config["theme_mode"]).lower()
    config["show_welcome"] = bool(config.get("show_welcome", True))
    config["driver_download_url"] = str(config.get("driver_download_url") or "").strip()
    return config


def save_config(config: dict[str, Any], app_dir: Path | None = None) -> Path:
    """Lưu cấu hình nguyên tử (atomic write qua file tạm + os.replace) ra config.json."""
    base_dir = app_dir or get_app_dir()
    cfg_path = base_dir / CONFIG_FILE
    tmp_path = cfg_path.with_suffix(".json.tmp")
    data = {key: config.get(key, default) for key, default in DEFAULT_CONFIG.items()}
    with tmp_path.open("w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
        f.write("\n")
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp_path, cfg_path)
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


def extract_driver_zip(zip_path: Path, dest_dir: Path) -> list[Path]:
    """Giải nén an toàn gói driver .zip (chống zip-slip) và trả về các file .exe/.msi/.inf."""
    dest_root = dest_dir.resolve()
    dest_root.mkdir(parents=True, exist_ok=True)
    extracted: list[Path] = []
    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            member_name = info.filename
            if not member_name or member_name.endswith("/"):
                continue
            target = (dest_root / member_name).resolve()
            if not target.is_relative_to(dest_root):
                raise ValueError(f"Đường dẫn không an toàn trong file zip: {member_name}")
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info, "r") as src, target.open("wb") as dst:
                shutil.copyfileobj(src, dst)
            if target.suffix.lower() in (".exe", ".msi", ".inf"):
                extracted.append(target)
    return extracted


def _pick_best_installer(paths: list[Path]) -> Path | None:
    if not paths:
        return None
    ext_rank = {".exe": 0, ".msi": 1, ".inf": 2}

    def score(p: Path) -> tuple[int, int, str]:
        low = p.name.lower()
        name_rank = 0 if any(k in low for k in ("cdc", "corescanner", "zebra")) else 1
        return (name_rank, ext_rank.get(p.suffix.lower(), 9), low)

    return sorted(paths, key=score)[0]


def _scan_driver_dir(drivers_dir: Path) -> list[Path]:
    results: list[Path] = []
    extracted_root = drivers_dir / "_extracted"
    for root_dir in (drivers_dir, extracted_root):
        if not root_dir.is_dir():
            continue
        iterator = root_dir.rglob("*") if root_dir == extracted_root else root_dir.iterdir()
        for p in sorted(iterator):
            if p.is_file() and p.suffix.lower() in (".exe", ".msi", ".inf"):
                results.append(p)
    return results


def find_driver_installer(app_dir: Path | None = None) -> Path | None:
    base_dir = app_dir or get_app_dir()
    drivers_dir = base_dir / DRIVERS_DIR_NAME
    if not drivers_dir.is_dir():
        return None

    direct = [
        p
        for p in sorted(drivers_dir.iterdir())
        if p.is_file() and p.suffix.lower() in (".exe", ".msi", ".inf")
    ]
    zips = [p for p in sorted(drivers_dir.iterdir()) if p.is_file() and p.suffix.lower() == ".zip"]
    for zp in zips:
        dest = drivers_dir / "_extracted" / zp.stem
        if not direct and not dest.is_dir():
            try:
                extract_driver_zip(zp, dest)
            except (OSError, zipfile.BadZipFile, ValueError):
                continue

    return _pick_best_installer(_scan_driver_dir(drivers_dir))


def _find_iss_response_file(installer: Path, drivers_dir: Path) -> Path | None:
    for folder in (installer.parent, drivers_dir):
        if not folder.is_dir():
            continue
        iss_files = sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".iss")
        if iss_files:
            return iss_files[0]
    return None


def download_driver_package(url: str, app_dir: Path) -> tuple[bool, Path | str]:
    """Tải gói driver Zebra (.exe/.msi/.zip) trực tiếp từ URL về drivers/."""
    clean_url = url.strip()
    if not clean_url:
        return False, "Chưa nhập link tải driver."
    parsed = urllib.parse.urlparse(clean_url)
    if parsed.scheme not in ("http", "https"):
        return False, "Link tải driver phải bắt đầu bằng http:// hoặc https://."

    fname = Path(urllib.parse.unquote(parsed.path)).name or "zebra_driver_package.exe"
    if Path(fname).suffix.lower() not in (".exe", ".msi", ".zip"):
        return False, "Link tải driver phải trỏ tới file .exe, .msi hoặc .zip."

    drivers_dir = app_dir / DRIVERS_DIR_NAME
    drivers_dir.mkdir(parents=True, exist_ok=True)
    target = drivers_dir / fname
    part = target.with_suffix(target.suffix + ".part")

    try:
        req = urllib.request.Request(clean_url, headers={"User-Agent": "Mozilla/5.0 CCCDScanner/1.0"})
        with urllib.request.urlopen(req, timeout=60) as resp, part.open("wb") as out:
            shutil.copyfileobj(resp, out)
        os.replace(part, target)
    except Exception as exc:
        try:
            if part.exists():
                part.unlink()
        except OSError:
            pass
        return False, f"Không tải được driver: {exc}"

    if target.suffix.lower() == ".zip":
        try:
            extracted = extract_driver_zip(target, drivers_dir / "_extracted" / target.stem)
        except Exception as exc:
            return False, f"Đã tải nhưng lỗi giải nén zip: {exc}"
        best = _pick_best_installer(extracted)
        if best is None:
            return False, f"File zip đã tải ({target.name}) không chứa .exe/.msi/.inf."
        return True, best
    return True, target


def install_driver_gui(app_dir: Path, download_url: str = "") -> tuple[bool, str]:
    """Tự giải nén/tải (nếu có URL) và cài driver Zebra với quyền Admin."""
    if not is_windows():
        return False, "Chỉ hỗ trợ cài driver trên Windows."
    installer = find_driver_installer(app_dir)
    if installer is None and download_url.strip():
        ok_dl, dl_res = download_driver_package(download_url.strip(), app_dir)
        if not ok_dl:
            return False, str(dl_res)
        installer = dl_res if isinstance(dl_res, Path) else find_driver_installer(app_dir)
    if installer is None:
        return (
            False,
            "Chưa có bộ cài driver trong drivers/ (hỗ trợ .exe/.msi/.inf/.zip). "
            "Bạn có thể dán link tải trực tiếp trong Cấu hình hoặc bấm 'Trang tải Driver Zebra'.",
        )

    drivers_dir = app_dir / DRIVERS_DIR_NAME
    ext = installer.suffix.lower()
    if ext == ".msi":
        exe = "msiexec.exe"
        params = f'/i "{installer}" /qn /norestart'
        cmd = ["msiexec", "/i", str(installer), "/qn", "/norestart"]
        interactive_cmd = ["msiexec", "/i", str(installer)]
    elif ext == ".inf":
        exe = "pnputil.exe"
        params = f'/add-driver "{installer}" /install'
        cmd = ["pnputil", "/add-driver", str(installer), "/install"]
        interactive_cmd = cmd
    else:
        iss = _find_iss_response_file(installer, drivers_dir)
        if iss is not None:
            params = f'-s -f1"{iss}"'
            cmd = [str(installer), "-s", f'-f1"{iss}"']
        else:
            params = "/s"
            cmd = [str(installer), "/s"]
        exe = str(installer)
        interactive_cmd = [str(installer)]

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
            return True, f"Đã cài đặt {installer.name} thành công."
        if ext == ".exe":
            subprocess.Popen(interactive_cmd, cwd=str(installer.parent))
            return True, (
                f"Cài im lặng trả mã {result.returncode} (thường thiếu file .iss) — "
                f"đã mở trình cài {installer.name} để bạn bấm Next thủ công."
            )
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


def detect_com2key_processes() -> list[str]:
    """Phát hiện tiến trình Zebra Com2Key Utility đang chạy trên Windows (chiếm độc quyền cổng COM)."""
    if not is_windows():
        return []
    try:
        result = subprocess.run(
            ["tasklist", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            errors="replace",
            timeout=5,
            check=False,
        )
        found: list[str] = []
        for row in csv.reader((result.stdout or "").splitlines()):
            if not row:
                continue
            name = row[0].strip()
            if "com2key" in name.lower() and name not in found:
                found.append(name)
        return sorted(found)
    except Exception:
        return []


# ---------------------------------------------------------------------------
# Gõ chuyển tiếp sang Web / App khác (thay thế Zebra Com2Key Utility)
# ---------------------------------------------------------------------------


def kill_com2key_processes() -> tuple[bool, str]:
    """Tắt các tiến trình Zebra Com2Key Utility đang chiếm cổng COM trên Windows."""
    if not is_windows():
        return False, "Chỉ hỗ trợ tắt Zebra Com2Key trên Windows."
    procs = detect_com2key_processes()
    if not procs:
        return True, "Không thấy tiến trình Zebra Com2Key nào đang chạy."
    killed: list[str] = []
    errors: list[str] = []
    for name in procs:
        try:
            res = subprocess.run(
                ["taskkill", "/F", "/IM", name],
                capture_output=True,
                text=True,
                errors="replace",
                timeout=10,
                check=False,
            )
            if res.returncode == 0:
                killed.append(name)
            else:
                errors.append(f"{name} (mã {res.returncode})")
        except Exception as exc:
            errors.append(f"{name}: {exc}")
    if killed and not errors:
        return True, f"Đã tắt: {', '.join(killed)}."
    if killed:
        return False, f"Đã tắt {', '.join(killed)}; lỗi: {', '.join(errors)}."
    return False, f"Không tắt được: {', '.join(errors)}."


def get_foreground_window_title() -> str:
    """Lấy tiêu đề cửa sổ đang focus trên Windows để tự nhận diện tab TivaCloud."""
    if not is_windows():
        return ""
    try:
        user32 = ctypes.windll.user32
        hwnd = user32.GetForegroundWindow()
        if not hwnd:
            return ""
        length = int(user32.GetWindowTextLengthW(hwnd))
        if length <= 0:
            return ""
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        return buf.value.strip()
    except Exception:
        return ""


def resolve_scan_actions(
    scan_mode: str,
    keywords: str,
    fg_title: str,
    forward_enabled: bool = True,
) -> tuple[bool, bool]:
    """Trả về (should_forward_to_web, should_export_word) theo chế độ quét."""
    mode = (scan_mode or "auto").strip().lower()
    if mode == "word":
        return False, True
    if mode == "web":
        return True, False
    if mode == "both":
        return True, True
    # auto: đang đứng ở tab khớp từ khóa TivaCloud -> chỉ gõ sang web, ngược lại chỉ xuất Word
    title_low = (fg_title or "").lower()
    kw_list = [k.strip().lower() for k in (keywords or "").split(",") if k.strip()]
    if forward_enabled and title_low and any(k in title_low for k in kw_list):
        return True, False
    return False, True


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


def read_scan(
    ser: Any,
    idle_flush_seconds: float = IDLE_FLUSH_SECONDS,
    stop_event: threading.Event | None = None,
    max_bytes: int = MAX_SCAN_BYTES,
) -> str | None:
    """Đọc trọn 1 lần quét: kết thúc khi gặp CR/LF, im lặng, stop_event, hoặc chạm max_bytes."""
    buf = bytearray()
    last_rx_time: float | None = None

    while True:
        if stop_event is not None and stop_event.is_set():
            return None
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
                if len(buf) < max_bytes:
                    buf.append(b)
                else:
                    text = clean_raw_text(buf.decode("utf-8", errors="replace"))
                    return text or None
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


def _zxing_decode(
    img: Any,
    scale: float = 1.0,
    offset_x: int = 0,
    offset_y: int = 0,
) -> tuple[str, list[tuple[int, int]] | None] | None:
    if zxingcpp is None:
        return None
    return _extract_zxing_result(
        zxingcpp.read_barcodes(
            img,
            formats=zxingcpp.BarcodeFormat.QRCode,
            try_rotate=True,
            try_downscale=True,
        ),
        scale=scale,
        offset_x=offset_x,
        offset_y=offset_y,
    )


def decode_qr_from_frame(
    frame: Any,
    cv_detector: Any | None = None,
) -> tuple[str, list[tuple[int, int]] | None]:
    """Giải mã QR CCCD mật độ cao (theo pipeline bản web ổn định): zxing-cpp + CLAHE + INTER_CUBIC + fallback OpenCV an toàn."""
    gray = None
    clahe_img = None
    if zxingcpp is not None:
        # Pass 1: zxing-cpp trực tiếp trên frame gốc BGR
        found = _zxing_decode(frame)
        if found is not None:
            return found

        # Pass 2: zxing-cpp trên ảnh xám cân bằng tương phản CLAHE (chống lóa bóng ép plastic CCCD)
        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY) if len(frame.shape) == 3 else frame
        clahe_img = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(gray)
        found = _zxing_decode(clahe_img)
        if found is not None:
            return found

        # Pass 3: phóng to 1.5x (INTER_CUBIC) vùng trung tâm 60% của ảnh CLAHE
        h, w = clahe_img.shape[:2]
        x1, y1 = int(w * 0.2), int(h * 0.2)
        x2, y2 = int(w * 0.8), int(h * 0.8)
        crop = clahe_img[y1:y2, x1:x2]
        if crop.size > 0:
            enlarged = cv2.resize(crop, None, fx=1.5, fy=1.5, interpolation=cv2.INTER_CUBIC)
            found = _zxing_decode(enlarged, scale=1.5, offset_x=x1, offset_y=y1)
            if found is not None:
                return found

    # Pass 4: Fallback OpenCV detectAndDecode trên frame gốc (bọc try/except chống crash OpenCV 5.1.0)
    detector = cv_detector or cv2.QRCodeDetector()
    try:
        raw_text, points, _ = detector.detectAndDecode(frame)
    except Exception:
        raw_text, points = "", None
    pts_list: list[tuple[int, int]] | None = None
    if points is not None and len(points) > 0:
        pts_list = [(int(p[0]), int(p[1])) for p in points[0]]
    if raw_text:
        return clean_raw_text(raw_text), pts_list

    # Pass 5: Cắt vùng bbox quanh pts_list có lề rộng (pad=28), phóng 2x INTER_CUBIC rồi thử zxing-cpp & OpenCV + OTSU
    if pts_list:
        h, w = frame.shape[:2]
        xs = [p[0] for p in pts_list]
        ys = [p[1] for p in pts_list]
        pad = 28
        x1, y1 = max(0, min(xs) - pad), max(0, min(ys) - pad)
        x2, y2 = min(w, max(xs) + pad), min(h, max(ys) + pad)
        if x2 > x1 and y2 > y1:
            if gray is None:
                gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY) if len(frame.shape) == 3 else frame
            if clahe_img is None:
                clahe_img = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(gray)
            for src_img in (clahe_img, gray):
                enlarged = cv2.resize(src_img[y1:y2, x1:x2], None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
                if zxingcpp is not None:
                    found = _zxing_decode(enlarged, scale=2.0, offset_x=x1, offset_y=y1)
                    if found is not None:
                        return found
                _, thresh = cv2.threshold(enlarged, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                for candidate in (enlarged, thresh):
                    try:
                        decoded, _, _ = detector.detectAndDecode(candidate)
                    except Exception:
                        decoded = ""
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
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if len(cleaned) > 80:
        cleaned = cleaned[:80].rstrip(" .")
    return cleaned or "KhachHang"


def parse_cccd_qr(raw_data: str, now: datetime | None = None) -> dict[str, str] | None:
    cleaned = clean_raw_text(raw_data)
    # Loại bỏ tiền tố AIM Symbology ID (vd ]Q1, ]Q3) nếu máy quét Zebra có bật
    cleaned = re.sub(r"^\]Q\d", "", cleaned).strip()
    if not cleaned:
        return None
    parts = [p.strip() for p in cleaned.split("|")]
    if len(parts) < 7 or not parts[0] or not parts[2]:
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
        with _CSV_LOCK:
            output_dir.mkdir(parents=True, exist_ok=True)
            csv_path = output_dir / CSV_LOG_NAME
            file_exists = csv_path.exists()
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


def delete_history_entry(output_dir: Path, target_row: dict[str, str]) -> tuple[bool, str]:
    """Xóa 1 dòng trong lich_su_quet.csv và xóa kèm file Word (+ thư mục khách nếu rỗng)."""
    csv_path = output_dir / CSV_LOG_NAME
    key = (
        str(target_row.get("thoi_gian_quet") or ""),
        str(target_row.get("so_cccd") or ""),
        str(target_row.get("file_hop_dong") or ""),
    )
    rel = key[2].strip()
    out_root = output_dir.resolve()
    candidate: Path | None = None
    if rel:
        candidate = (output_dir / rel).resolve()
        if not candidate.is_relative_to(out_root):
            return False, "Từ chối xóa: đường dẫn file nằm ngoài thư mục output."

    with _CSV_LOCK:
        if csv_path.is_file():
            try:
                with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
                    reader = csv.DictReader(f)
                    fieldnames = list(reader.fieldnames or [])
                    rows = list(reader)
                removed = False
                kept: list[dict[str, str]] = []
                for r in rows:
                    rkey = (
                        str(r.get("thoi_gian_quet") or ""),
                        str(r.get("so_cccd") or ""),
                        str(r.get("file_hop_dong") or ""),
                    )
                    if not removed and rkey == key:
                        removed = True
                        continue
                    kept.append(r)
                if removed and fieldnames:
                    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
                        writer = csv.DictWriter(f, fieldnames=fieldnames)
                        writer.writeheader()
                        writer.writerows(kept)
            except PermissionError:
                return False, f"Không ghi được {CSV_LOG_NAME} (đóng Excel rồi thử lại)."
            except OSError as exc:
                return False, f"Lỗi cập nhật CSV: {exc}"

    if candidate is not None:
        try:
            if candidate.is_file():
                candidate.unlink()
            parent = candidate.parent
            if parent != out_root and parent.is_dir() and not any(parent.iterdir()):
                parent.rmdir()
        except OSError as exc:
            return False, f"Đã xóa dòng lịch sử nhưng không xóa được file ({exc})."

    return True, "Đã xóa phiếu khỏi lịch sử và thư mục output."


def clear_all_history(output_dir: Path) -> tuple[bool, str]:
    """Xóa toàn bộ lich_su_quet.csv và mọi file/thư mục con trong output/ (giữ lại thư mục output)."""
    with _CSV_LOCK:
        if not output_dir.exists():
            return True, "Thư mục output đang trống."
        errors: list[str] = []
        for item in list(output_dir.iterdir()):
            try:
                if item.is_dir():
                    shutil.rmtree(item)
                else:
                    item.unlink()
            except OSError as exc:
                errors.append(f"{item.name}: {exc}")
    if errors:
        return False, "Một số mục không xóa được: " + "; ".join(errors)
    return True, "Đã xóa toàn bộ lịch sử và file trong thư mục output."


# ---------------------------------------------------------------------------
# Trạng thái ứng dụng & Worker Threads
# ---------------------------------------------------------------------------


class AppState:
    """Quản lý trạng thái dùng chung giữa Desktop GUI, thread máy quét và thread camera."""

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
        self.logs: deque[dict[str, str]] = deque(maxlen=50)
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

    def clear_logs(self) -> None:
        with self.lock:
            self.logs.clear()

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
                "scan_mode": str(self.config.get("scan_mode") or "auto"),
                "web_window_keywords": str(self.config.get("web_window_keywords") or "tiva, tivacloud"),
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

        try:
            saved = create_contract(
                raw_text,
                template_path=template_path,
                output_dir=output_dir,
                auto_open_word=auto_open,
                write_csv=False,
            )
        except Exception as exc:
            self.add_log(f"Lỗi xuất Word ({template_path.name}): {exc}", "err")
            return None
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
        last_err_msg: str | None = None

        while not self.scanner_stop_event.is_set():
            with self.lock:
                cfg = dict(self.config)
            preferred_port = cfg.get("com_port") or None
            baud_rate = int(cfg.get("baud_rate") or BAUD_RATE)
            debounce_seconds = float(cfg.get("debounce_seconds", DEBOUNCE_SECONDS))
            forward_to_keyboard = bool(cfg.get("forward_to_keyboard", True))
            forward_press_enter = bool(cfg.get("forward_press_enter", True))
            auto_open_word = bool(cfg.get("auto_open_word", True))
            scan_mode = str(cfg.get("scan_mode") or "auto")
            web_keywords = str(cfg.get("web_window_keywords") or "tiva, tivacloud")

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
            try:
                with serial.Serial(port, baud_rate, timeout=0.05) as ser:
                    last_err_msg = None
                    with self.lock:
                        self.scanner_state = "connected"
                        self.scanner_port = port
                        self.scanner_wait_count = 0
                        self.scanner_message = f"Đang lắng nghe {port} (baud {baud_rate})..."
                    self.add_log(f"Đã kết nối cổng {port}.", "ok")

                    while not self.scanner_stop_event.is_set():
                        raw_text = read_scan(ser, stop_event=self.scanner_stop_event)
                        if not raw_text:
                            continue

                        # Đọc lại config trực tiếp mỗi lần quét để đổi chế độ/tùy chọn có hiệu lực ngay
                        with self.lock:
                            live_cfg = dict(self.config)
                        debounce_seconds = float(live_cfg.get("debounce_seconds", DEBOUNCE_SECONDS))
                        forward_to_keyboard = bool(live_cfg.get("forward_to_keyboard", True))
                        forward_press_enter = bool(live_cfg.get("forward_press_enter", True))
                        auto_open_word = bool(live_cfg.get("auto_open_word", True))
                        scan_mode = str(live_cfg.get("scan_mode") or "auto")
                        web_keywords = str(live_cfg.get("web_window_keywords") or "tiva, tivacloud")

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

                        fg_title = get_foreground_window_title() if scan_mode == "auto" else ""
                        do_forward, do_word = resolve_scan_actions(
                            scan_mode, web_keywords, fg_title, forward_enabled=forward_to_keyboard
                        )
                        if do_forward:
                            if send_text_as_keystrokes(raw_text, press_enter=forward_press_enter):
                                label = f" ({fg_title[:28]})" if fg_title else ""
                                self.add_log(f"Đã gõ chuyển tiếp sang Web/Tiva{label}.", "info")
                                if do_word and auto_open_word and ctx is not None:
                                    time.sleep(0.2)
                            elif is_windows():
                                self.add_log(
                                    "Không gõ chuyển tiếp được (cửa sổ đích có thể đang chạy quyền Admin).",
                                    "warn",
                                )

                        if not do_word:
                            continue
                        if ctx is None:
                            self.add_log("Đã nhận mã không phải QR CCCD.", "warn")
                            continue

                        self.process_qr_payload(raw_text, source=f"Zebra {port}")
            except Exception as exc:
                if self.scanner_stop_event.is_set():
                    break
                err_low = f"{type(exc).__name__} {exc}".lower()
                is_busy = isinstance(exc, PermissionError) or any(
                    tok in err_low
                    for tok in ("access is denied", "permissionerror", "resource busy", "being used")
                )
                if is_busy:
                    msg = (
                        f"Cổng {port} đang bị chiếm (thường do Zebra Com2Key Utility đang bật). "
                        "Hãy TẮT Zebra Com2Key — app đã có sẵn Com2Key nội bộ."
                    )
                else:
                    msg = f"Mất kết nối {port}: {exc}. Đang thử lại..."
                with self.lock:
                    self.scanner_state = "error"
                    self.scanner_port = None
                    self.scanner_message = msg
                if msg != last_err_msg:
                    self.add_log(msg, "err")
                    last_err_msg = msg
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

        # Mở camera trên main thread để macOS AVFoundation bật hộp thoại quyền; Windows ưu tiên DirectShow
        cap: Any = None
        backends = (cv2.CAP_DSHOW, cv2.CAP_ANY) if is_windows() else (cv2.CAP_ANY,)
        for idx in (0, 1):
            for backend in backends:
                candidate = cv2.VideoCapture(idx, backend)
                if candidate.isOpened():
                    cap = candidate
                    break
                candidate.release()
            if cap is not None:
                break

        if cap is None:
            if sys.platform == "darwin":
                msg = (
                    "Không mở được camera trên macOS (bị từ chối quyền Camera).\n"
                    "Vào Cài đặt hệ thống → Quyền riêng tư & Bảo mật → Camera và bật quyền cho Terminal/app, "
                    "hoặc chạy: tccutil reset Camera"
                )
            else:
                msg = "Không mở được camera (kiểm tra quyền Camera hoặc thiết bị webcam)."
            with self.lock:
                self.camera_running = False
                self.camera_error = True
                self.camera_message = msg
            self.add_log("Không mở được camera (kiểm tra quyền Camera).", "err")
            return False, msg

        with self.lock:
            self.camera_stop_event.clear()
            self.camera_running = True
            self.camera_error = False
            self.camera_message = "Đang khởi động camera..."
            self.latest_jpeg = None
            self.camera_thread = threading.Thread(target=self._camera_loop, args=(cap,), daemon=True)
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

    def _camera_loop(self, cap: Any) -> None:
        cap.set(cv2.CAP_PROP_FRAME_WIDTH, 1280)
        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 720)
        cap.set(cv2.CAP_PROP_AUTOFOCUS, 1)

        detector = cv2.QRCodeDetector()
        last_scan: tuple[str, float] | None = None
        last_invalid_log_time = 0.0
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
                # Chỉ chạy decode mỗi 0.14s (~7 lần/giây) để bắt nhanh khoảnh khắc nét mà vẫn nhẹ UI
                if (now_mono - last_decode_time) >= 0.14:
                    last_decode_time = now_mono
                    try:
                        raw_text, pts = decode_qr_from_frame(frame, detector)
                    except Exception:
                        raw_text, pts = "", None
                    if pts or raw_text:
                        cached_pts = pts
                        cached_until = now_mono + 0.45
                    if raw_text:
                        ctx = parse_cccd_qr(raw_text)
                        if ctx is None:
                            cached_label = "QR khong dung dinh dang CCCD"
                            cached_color = (0, 0, 255)
                            if (now_mono - last_invalid_log_time) >= 3.0:
                                last_invalid_log_time = now_mono
                                self.add_log(
                                    f"Camera đọc được QR nhưng không phải CCCD: {raw_text[:45]}",
                                    "warn",
                                )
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
                                try:
                                    self.process_qr_payload(raw_text, source="Camera")
                                except Exception as exc:
                                    self.add_log(f"Lỗi xuất phiếu từ Camera: {exc}", "err")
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

                preview = cv2.resize(frame, (640, 360), interpolation=cv2.INTER_AREA)
                encoded_ok, buffer = cv2.imencode(".jpg", preview, [int(cv2.IMWRITE_JPEG_QUALITY), 70])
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
