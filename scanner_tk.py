"""
Ứng dụng Desktop Studio (CustomTkinter) quét QR CCCD — Zebra DS9308.

Thiết kế Adaptive Studio (Light/Dark parity, phong cách Linear / Win11 Fluent / macOS),
icon nét mảnh supersampled vẽ bằng Pillow (không cần file ngoài, đóng gói PyInstaller gọn),
thẻ CCCD kỹ thuật số dạng hero card + 2 cột cân đối, tối ưu polling diff-based.
"""

from __future__ import annotations

import argparse
from datetime import datetime
import gc
from io import BytesIO
import math
from pathlib import Path
import platform
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import traceback
from typing import Any
import webbrowser

import customtkinter as ctk

from scanner_core import (
    AppState,
    BAUD_RATE,
    CONFIG_FILE,
    CSV_LOG_NAME,
    DEBOUNCE_SECONDS,
    DEFAULT_CONFIG,
    DocxTemplate,
    OUTPUT_DIR_NAME,
    TEMPLATE_FILE,
    ZEBRA_DRIVER_PAGE_URL,
    build_qr_payload_from_record,
    clear_all_history,
    cv2,
    delete_history_entry,
    detect_com2key_processes,
    find_driver_installer,
    find_mode_barcode_asset,
    find_zebra_com_port,
    get_app_dir,
    inspect_template_file,
    install_driver_gui,
    is_windows,
    is_zebra_cdc_driver_installed,
    is_zebra_connected_non_cdc,
    kill_com2key_processes,
    list_docx_files,
    list_serial_ports_info,
    open_file_default,
    parse_cccd_qr,
    read_history_rows,
    resolve_scan_actions,
    reveal_in_file_manager,
    save_config,
    serial,
    zxingcpp,
)

try:
    from PIL import Image, ImageDraw
except ImportError:  # pragma: no cover
    Image = None  # type: ignore[assignment]
    ImageDraw = None  # type: ignore[assignment]

winsound: Any = None
if is_windows():
    try:
        import winsound as _winsound

        winsound = _winsound
    except ImportError:  # pragma: no cover
        winsound = None

# ---------------------------------------------------------------------------
# Adaptive Studio Design Tokens (Indigo-Violet + Obsidian, NO loud green)
# ---------------------------------------------------------------------------
T: dict[str, tuple[str, str]] = {
    "bg_app": ("#F3F4F6", "#0D1117"),
    "bg_sidebar": ("#F9FAFB", "#090D13"),
    "bg_card": ("#FFFFFF", "#161B22"),
    "bg_tile": ("#F8FAFC", "#1F2937"),
    "bg_hero": ("#EEF2FF", "#1E1B4B"),
    "bg_input": ("#FFFFFF", "#0D1117"),
    "bg_subtle": ("#F1F5F9", "#1F2937"),
    "bg_hover": ("#E5E7EB", "#21262D"),
    "border": ("#E5E7EB", "#30363D"),
    "border_strong": ("#D1D5DB", "#484F58"),
    "text": ("#111827", "#F0F6FC"),
    "text_secondary": ("#4B5563", "#9CA3AF"),
    "text_muted": ("#6B7280", "#8B949E"),
    "accent": ("#4F46E5", "#6366F1"),
    "accent_hover": ("#4338CA", "#4F46E5"),
    "accent_soft": ("#EEF2FF", "#1E1B4B"),
    "accent_text": ("#4338CA", "#A5B4FC"),
    "success": ("#4338CA", "#A5B4FC"),
    "success_hover": ("#3730A3", "#818CF8"),
    "danger": ("#DC2626", "#EF4444"),
    "danger_hover": ("#B91C1C", "#DC2626"),
    "warn_text": ("#B45309", "#FBBF24"),
    "console_bg": ("#F8FAFC", "#0D1117"),
    "console_fg": ("#111827", "#E2E8F0"),
}

BADGE_TONES: dict[str, tuple[tuple[str, str], tuple[str, str]]] = {
    "success": (("#E0E7FF", "#1E1B4B"), ("#3730A3", "#A5B4FC")),
    "warn": (("#FEF3C7", "#78350F"), ("#92400E", "#FCD34D")),
    "danger": (("#FEE2E2", "#7F1D1D"), ("#991B1B", "#FCA5A5")),
    "info": (("#E0E7FF", "#1E1B4B"), ("#3730A3", "#A5B4FC")),
    "neutral": (("#F1F5F9", "#21262D"), ("#475569", "#C9D1D9")),
}

PAD = 18
GAP = 12
R_CARD = 14
R_TILE = 10
R_BTN = 8
R_PILL = 12

AUTO_PORT_LABEL = "(Tự động tìm Zebra)"
SAMPLE_QR_PAYLOAD = (
    "079095001234|025123456|NGUYỄN VĂN AN|15081995|Nam|"
    "123 Lê Lợi, Phường Bến Nghé, Quận 1, TP. Hồ Chí Minh|10052021|01022040"
)
BAUD_RATE_CHOICES = ["9600", "19200", "38400", "57600", "115200"]

SCAN_MODE_LABELS: dict[str, str] = {
    "auto": "Tự động",
    "word": "Chỉ Word",
    "web": "Chỉ Tiva",
    "both": "Cả hai",
}
LABEL_TO_SCAN_MODE: dict[str, str] = {v: k for k, v in SCAN_MODE_LABELS.items()}
SCAN_MODE_HINTS: dict[str, str] = {
    "auto": "Đang ở tab TivaCloud → chỉ gõ sang Web (không tạo file Word rác) • Cửa sổ khác → chỉ xuất Word.",
    "word": "Chỉ tạo phiếu Word khi quét QR CCCD, không gõ phím sang cửa sổ khác.",
    "web": "Chỉ gõ chuyển tiếp nguyên chuỗi sang Web/TivaCloud (cả CCCD lẫn mã sản phẩm).",
    "both": "Quét 1 lần → vừa gõ chuyển tiếp sang Web/TivaCloud, vừa xuất file Word.",
}

TEMPLATE_KEYWORDS: list[tuple[str, str, str]] = [
    ("{{ ho_ten }}", "Họ và tên khách hàng", "Nguyễn Văn An"),
    ("{{ danh_xung }}", "Tự chọn Ông (Nam) / Bà (Nữ) / Ông/Bà", "Ông"),
    ("{{ so_cccd }}", "Số CCCD / Căn cước", "079095001234"),
    ("{{ so_cmnd_cu }}", "Số CMND cũ (có thể trống)", "025123456"),
    ("{{ ngay_sinh }}", "Ngày sinh (DD/MM/YYYY)", "15/08/1995"),
    ("{{ gioi_tinh }}", "Giới tính", "Nam"),
    ("{{ dia_chi }}", "Địa chỉ thường trú", "123 Lê Lợi, Q1, TP.HCM"),
    ("{{ ngay_cap }}", "Ngày cấp thẻ", "10/05/2021"),
    ("{{ ngay_het_han }}", "Ngày hết hạn (trường thứ 8)", "01/02/2040"),
    ("{{ ngay_hien_tai }}", "Ngày lập phiếu hôm nay", "28/12/2026"),
    ("{{ ngay_ky }}", "Ngày hôm nay (DD)", "28"),
    ("{{ thang_ky }}", "Tháng hôm nay (MM)", "12"),
    ("{{ nam_ky }}", "Năm hôm nay (YYYY)", "2026"),
]


def font_sans() -> str:
    return "Segoe UI" if is_windows() else ("Helvetica Neue" if sys.platform == "darwin" else "DejaVu Sans")


def font_mono() -> str:
    return "Consolas" if is_windows() else ("Menlo" if sys.platform == "darwin" else "DejaVu Sans Mono")


def mode_color(pair: tuple[str, str], mode: str) -> str:
    return pair[1] if mode == "dark" else pair[0]


def make_initials(name: str) -> str:
    parts = [p for p in (name or "").strip().split() if p]
    if not parts:
        return "CC"
    if len(parts) == 1:
        return parts[0][:2].upper()
    return (parts[0][0] + parts[-1][0]).upper()


def ease_out_cubic(t: float) -> float:
    x = max(0.0, min(1.0, t))
    return 1.0 - (1.0 - x) ** 3


def blend_hex(c1: str, c2: str, t: float) -> str:
    x = max(0.0, min(1.0, t))
    r1, g1, b1 = int(c1[1:3], 16), int(c1[3:5], 16), int(c1[5:7], 16)
    r2, g2, b2 = int(c2[1:3], 16), int(c2[3:5], 16), int(c2[5:7], 16)
    return f"#{int(r1 + (r2 - r1) * x):02x}{int(g1 + (g2 - g1) * x):02x}{int(b1 + (b2 - b1) * x):02x}"


# ---------------------------------------------------------------------------
# Procedural Welcome Motion Overlay (không dùng video, nhẹ CPU, skip 1 chạm)
# ---------------------------------------------------------------------------


class WelcomeOverlay(ctk.CTkFrame):
    """Màn hình chào chuyển động nền kiểu web hiện đại, hiện từng khối staggered rồi trượt mở."""

    BG = "#090D13"

    def __init__(self, master: Any, font_family: str, on_done: Any | None = None) -> None:
        super().__init__(master, fg_color=self.BG, corner_radius=0)
        self._font = font_family
        self._on_done = on_done
        self._start = time.monotonic()
        self._job: str | None = None
        self._dismissing = False
        self._dismiss_start = 0.0
        self._destroyed = False

        self.canvas = tk.Canvas(self, bg=self.BG, highlightthickness=0, bd=0, cursor="hand2")
        self.canvas.pack(fill="both", expand=True)

        # Hạt sáng chuyển động nền (giảm còn 10 để nhẹ và thoáng hơn)
        self._particles = [
            ((i * 0.173 + 0.08) % 1.0, (i * 0.241 + 0.13) % 1.0, 2.0 + (i % 3) * 1.1, 0.015 + (i % 4) * 0.006, i * 1.1)
            for i in range(10)
        ]

        # Retained-mode canvas state: không bao giờ delete("all") mỗi frame
        self._scene_size: tuple[int, int] = (0, 0)
        self._ring_ids: list[tuple[int, float, float, float, float]] = []
        self._particle_ids: list[tuple[int, float, float, float, float, float]] = []
        self._scan_id: int = 0
        self._emblem_rect: int = 0
        self._emblem_lines: list[tuple[int, float, float, float, float]] = []
        self._title_id: int = 0
        self._sub_id: int = 0
        self._pill_items: list[tuple[int, int, float, float]] = []
        self._cta_rect: int = 0
        self._cta_txt: int = 0
        self._hint_id: int = 0
        self._revealed: set[str] = set()

        self.place(relx=0.0, rely=0.0, relwidth=1.0, relheight=1.0)
        self.lift()

        self.canvas.bind("<Button-1>", lambda _e: self.dismiss())
        for seq in ("<Return>", "<space>", "<Escape>"):
            master.bind(seq, self._on_skip_key, add="+")
        self._bound_master = master
        self._tick()

    def _on_skip_key(self, _e: Any) -> None:
        if not self._destroyed and not self._dismissing:
            self.dismiss()

    def _tick(self, elapsed_override: float | None = None) -> None:
        if self._destroyed:
            return
        if self._dismissing:
            p = ease_out_cubic((time.monotonic() - self._dismiss_start) / 0.18)
            self.place(relx=0.0, rely=-p, relwidth=1.0, relheight=1.0)
            if p >= 1.0:
                self._finish()
                return
            self._job = self.after(14, self._tick)
            return

        t = (time.monotonic() - self._start) if elapsed_override is None else elapsed_override
        self.draw_frame(t)
        if elapsed_override is None:
            self._job = self.after(16, self._tick)

    def _build_scene(self, w: int, h: int) -> None:
        c = self.canvas
        c.delete("all")
        self._scene_size = (w, h)
        self._revealed.clear()
        cx, cy = w / 2, h / 2 - 18

        # 1. Nền lưới mảnh tĩnh — vẽ đúng 1 lần duy nhất
        step = 64
        for x in range(0, w + step, step):
            c.create_line(x, 0, x, h, fill="#111622", width=1)
        for y in range(0, h + step, step):
            c.create_line(0, y, w, y, fill="#111622", width=1)

        # 2. Vòng quỹ đạo Indigo/Violet
        self._ring_ids = []
        for base_r, col, dx_amp, dy_amp, spd in (
            (290, "#171834", 46, 22, 0.7),
            (215, "#1E1B4B", 34, 28, -0.9),
            (145, "#252159", 24, 18, 1.15),
        ):
            rid = c.create_oval(cx - base_r, cy - base_r, cx + base_r, cy + base_r, outline=col, width=2)
            self._ring_ids.append((rid, base_r, dx_amp, dy_amp, spd))

        # 3. 10 hạt bụi ánh sáng
        self._particle_ids = []
        for px, py, rad, vy, phase in self._particles:
            x, y = px * w, py * h
            pid = c.create_oval(x - rad, y - rad, x + rad, y + rad, fill=self.BG, outline="")
            self._particle_ids.append((pid, px, py, rad, vy, phase))

        # 4. Tia quét ngang kiểu máy quét QR
        self._scan_id = c.create_line(0, -60, w, -60, fill=blend_hex(self.BG, "#4F46E5", 0.55), width=2)

        # 5. Emblem QR (ẩn ban đầu với màu nền)
        er, bp, bl = 32, 16, 14
        ey0 = cy - 92 + 24
        self._emblem_rect = c.create_rectangle(cx - er, ey0 - er, cx + er, ey0 + er, fill=self.BG, outline=self.BG, width=2)
        self._emblem_lines = []
        for sx, sy, ax, ay in ((-bp, -bp, 1, 1), (bp, -bp, -1, 1), (-bp, bp, 1, -1), (bp, bp, -1, -1)):
            l1 = c.create_line(cx + sx, ey0 + sy, cx + sx + ax * bl, ey0 + sy, fill=self.BG, width=3)
            l2 = c.create_line(cx + sx, ey0 + sy, cx + sx, ey0 + sy + ay * bl, fill=self.BG, width=3)
            self._emblem_lines.append((l1, sx, sy, sx + ax * bl, sy))
            self._emblem_lines.append((l2, sx, sy, sx, sy + ay * bl))
        center_line = c.create_line(cx - bp + 3, ey0, cx + bp - 3, ey0, fill=self.BG, width=3)
        self._emblem_lines.append((center_line, -bp + 3, 0, bp - 3, 0))

        # 6. Title & Subtitle
        self._title_id = c.create_text(
            cx, cy - 16 + 24, text="Quét QR CCCD Studio", font=(self._font, 34, "bold"), fill=self.BG
        )
        self._sub_id = c.create_text(
            cx, cy + 26 + 24, text="Zebra DS9308  •  Tự động TivaCloud & Xuất phiếu Word", font=(self._font, 14), fill=self.BG
        )

        # 7. 3 Feature pills
        pills = ("Tự động nhận diện TivaCloud", "Xuất phiếu Word tức thì", "Chống xung đột Com2Key")
        pill_w, gap_x = 228, 16
        start_x = cx - (pill_w * 3 + gap_x * 2) / 2
        self._pill_items = []
        for i, label in enumerate(pills):
            px0 = start_x + i * (pill_w + gap_x)
            py0 = cy + 68 + 24
            rect_id = c.create_rectangle(px0, py0, px0 + pill_w, py0 + 36, fill=self.BG, outline=self.BG, width=1)
            txt_id = c.create_text(px0 + pill_w / 2, py0 + 18, text=label, font=(self._font, 11, "bold"), fill=self.BG)
            self._pill_items.append((rect_id, txt_id, px0, px0 + pill_w))

        # 8. CTA button & hint
        bw, bh = 216, 44
        bx0, by0 = cx - bw / 2, cy + 132 + 24
        self._cta_rect = c.create_rectangle(bx0, by0, bx0 + bw, by0 + bh, fill=self.BG, outline=self.BG, width=2)
        self._cta_txt = c.create_text(cx, by0 + bh / 2, text="Bắt đầu ngay  →", font=(self._font, 13, "bold"), fill=self.BG)
        self._hint_id = c.create_text(
            cx, by0 + bh + 22, text="Nhấn Enter, Space hoặc click bất kỳ đâu để vào", font=(self._font, 11), fill=self.BG
        )

    def draw_frame(self, t: float) -> None:
        c = self.canvas
        w = max(self.winfo_width(), 900)
        h = max(self.winfo_height(), 600)
        if (w, h) != self._scene_size:
            self._build_scene(w, h)
        cx, cy = w / 2, h / 2 - 18

        # Vòng quỹ đạo Indigo/Violet (chỉ update coords)
        for idx, (rid, base_r, dx_amp, dy_amp, spd) in enumerate(self._ring_ids):
            ox = cx + math.sin(t * spd + idx) * dx_amp
            oy = cy + math.cos(t * spd * 0.8 + idx) * dy_amp
            r = base_r + math.sin(t * 1.4 + idx) * 14
            c.coords(rid, ox - r, oy - r, ox + r, oy + r)

        # Hạt bụi ánh sáng
        for pid, px, py, rad, vy, phase in self._particle_ids:
            x = (px * w + math.sin(t * 0.9 + phase) * 26) % w
            y = ((py - t * vy) % 1.0) * h
            glow = 0.25 + 0.35 * (0.5 + 0.5 * math.sin(t * 2.0 + phase))
            c.coords(pid, x - rad, y - rad, x + rad, y + rad)
            c.itemconfigure(pid, fill=blend_hex(self.BG, "#6366F1", glow))

        # Tia quét ngang
        scan_y = ((t * 155) % (h + 120)) - 60
        c.coords(self._scan_id, 0, scan_y, w, scan_y)

        # Staggered reveal — cập nhật đúng trong lúc fade-in, xong khóa vào _revealed
        def seg(start: float, dur: float) -> tuple[float, float]:
            p = ease_out_cubic((t - start) / dur)
            return p, (1.0 - p) * 24.0

        # Emblem QR (0.00s)
        if "emblem" not in self._revealed and t >= 0.0:
            p, dy = seg(0.0, 0.55)
            ey, er = cy - 92 + dy, 32
            fg_e = blend_hex(self.BG, "#FFFFFF", p)
            c.coords(self._emblem_rect, cx - er, ey - er, cx + er, ey + er)
            c.itemconfigure(self._emblem_rect, fill=blend_hex(self.BG, "#4F46E5", p), outline=blend_hex(self.BG, "#818CF8", p))
            for lid, dx0, dy0, dx1, dy1 in self._emblem_lines:
                c.coords(lid, cx + dx0, ey + dy0, cx + dx1, ey + dy1)
                c.itemconfigure(lid, fill=fg_e)
            if p >= 1.0:
                self._revealed.add("emblem")

        # Title (0.35s)
        if "title" not in self._revealed and t >= 0.35:
            p, dy = seg(0.35, 0.55)
            c.coords(self._title_id, cx, cy - 16 + dy)
            c.itemconfigure(self._title_id, fill=blend_hex(self.BG, "#F8FAFC", p))
            if p >= 1.0:
                self._revealed.add("title")

        # Subtitle (0.70s)
        if "sub" not in self._revealed and t >= 0.70:
            p, dy = seg(0.70, 0.55)
            c.coords(self._sub_id, cx, cy + 26 + dy)
            c.itemconfigure(self._sub_id, fill=blend_hex(self.BG, "#A5B4FC", p))
            if p >= 1.0:
                self._revealed.add("sub")

        # 3 Feature pills staggered (1.05s, 1.30s, 1.55s)
        for i, (rect_id, txt_id, px0, px1) in enumerate(self._pill_items):
            key = f"pill_{i}"
            start = 1.05 + i * 0.25
            if key not in self._revealed and t >= start:
                p, dy = seg(start, 0.50)
                py0 = cy + 68 + dy
                c.coords(rect_id, px0, py0, px1, py0 + 36)
                c.itemconfigure(rect_id, fill=blend_hex(self.BG, "#161B22", p), outline=blend_hex(self.BG, "#312E81", p))
                c.coords(txt_id, (px0 + px1) / 2, py0 + 18)
                c.itemconfigure(txt_id, fill=blend_hex(self.BG, "#E2E8F0", p))
                if p >= 1.0:
                    self._revealed.add(key)

        # CTA button + hint (1.85s)
        if t >= 1.85:
            pulse = 0.5 + 0.5 * math.sin(t * 2.5)
            btn_border = blend_hex("#6366F1", "#A5B4FC", pulse)
            if "cta" not in self._revealed:
                p, dy = seg(1.85, 0.50)
                bw, bh = 216, 44
                bx0, by0 = cx - bw / 2, cy + 132 + dy
                c.coords(self._cta_rect, bx0, by0, bx0 + bw, by0 + bh)
                c.itemconfigure(self._cta_rect, fill=blend_hex(self.BG, "#4F46E5", p), outline=blend_hex(self.BG, btn_border, p))
                c.coords(self._cta_txt, cx, by0 + bh / 2)
                c.itemconfigure(self._cta_txt, fill=blend_hex(self.BG, "#FFFFFF", p))
                c.coords(self._hint_id, cx, by0 + bh + 22)
                c.itemconfigure(self._hint_id, fill=blend_hex(self.BG, "#71717A", p))
                if p >= 1.0:
                    self._revealed.add("cta")
            else:
                c.itemconfigure(self._cta_rect, outline=btn_border)

    def dismiss(self, immediate: bool = False) -> None:
        if self._destroyed:
            return
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
            self._job = None
        if immediate:
            self._finish()
            return
        if not self._dismissing:
            self._dismissing = True
            self._dismiss_start = time.monotonic()
            self._tick()

    def _finish(self) -> None:
        if self._destroyed:
            return
        self._destroyed = True
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
            self._job = None
        self.place_forget()
        self.destroy()
        if self._on_done is not None:
            self._on_done()


class AboutHeroCanvas(ctk.CTkFrame):
    """Banner động retained-mode cho tab Giới thiệu (tự thích ứng Sáng/Tối, 0 CPU khi ẩn)."""

    def __init__(self, master: Any, font_family: str, mode: str = "light") -> None:
        super().__init__(
            master,
            height=220,
            fg_color=T["bg_card"],
            border_color=T["border"],
            border_width=1,
            corner_radius=R_CARD,
        )
        self.pack_propagate(False)
        self._font = font_family
        self._mode = mode
        self._job: str | None = None
        self._start = time.monotonic()
        self._scene_key: tuple[int, int, str] = (0, 0, mode)
        self._revealed: set[str] = set()
        self._particles = [
            ((i * 0.143 + 0.08) % 1.0, (i * 0.271 + 0.12) % 1.0, 2.0 + (i % 3) * 1.0, 0.032 + (i % 3) * 0.014, i * 1.3)
            for i in range(8)
        ]

        self._ring_ids: list[tuple[int, float, float, float, float]] = []
        self._particle_ids: list[tuple[int, float, float, float, float, float]] = []
        self._scan_id = 0
        self._emblem_rect = 0
        self._emblem_lines: list[tuple[int, float, float, float, float]] = []
        self._title_id = 0
        self._sub_id = 0
        self._pill_rect = 0
        self._pill_txt = 0

        pal = self._palette()
        self.canvas = tk.Canvas(self, bg=pal["bg"], highlightthickness=0, bd=0, height=212)
        self.canvas.pack(fill="both", expand=True, padx=4, pady=4)

    def _palette(self) -> dict[str, str]:
        if self._mode == "dark":
            return {
                "bg": "#0B1020",
                "grid": "#141A2E",
                "rings": ("#171834", "#1E1B4B", "#252159"),
                "accent": "#6366F1",
                "accent_hi": "#818CF8",
                "title": "#F8FAFC",
                "sub": "#A5B4FC",
                "pill_bg": "#161B22",
                "pill_border": "#312E81",
                "pill_fg": "#E2E8F0",
            }
        return {
            "bg": "#EEF2FF",
            "grid": "#E0E7FF",
            "rings": ("#E0E7FF", "#C7D2FE", "#A5B4FC"),
            "accent": "#4F46E5",
            "accent_hi": "#6366F1",
            "title": "#111827",
            "sub": "#4338CA",
            "pill_bg": "#FFFFFF",
            "pill_border": "#C7D2FE",
            "pill_fg": "#312E81",
        }

    def _build_scene(self, w: int, h: int) -> None:
        c = self.canvas
        pal = self._palette()
        c.configure(bg=pal["bg"])
        c.delete("all")
        self._scene_key = (w, h, self._mode)
        self._revealed.clear()
        cx, cy = w / 2, h / 2

        step = 48
        for x in range(0, w + step, step):
            c.create_line(x, 0, x, h, fill=pal["grid"], width=1)
        for y in range(0, h + step, step):
            c.create_line(0, y, w, y, fill=pal["grid"], width=1)

        self._ring_ids = []
        for (base_r, dx_amp, dy_amp, spd), col in zip(
            ((165, 36, 16, 0.75), (120, 26, 20, -0.95), (82, 18, 12, 1.2)),
            pal["rings"],
        ):
            rid = c.create_oval(cx - base_r, cy - base_r, cx + base_r, cy + base_r, outline=col, width=2)
            self._ring_ids.append((rid, base_r, dx_amp, dy_amp, spd))

        self._particle_ids = []
        for px, py, rad, vy, phase in self._particles:
            x, y = px * w, py * h
            pid = c.create_oval(x - rad, y - rad, x + rad, y + rad, fill=pal["bg"], outline="")
            self._particle_ids.append((pid, px, py, rad, vy, phase))

        self._scan_id = c.create_line(0, -10, w, -10, fill=blend_hex(pal["bg"], pal["accent"], 0.45), width=2)

        er, bp, bl = 26, 13, 11
        ey = cy - 48 + 16
        self._emblem_rect = c.create_rectangle(cx - er, ey - er, cx + er, ey + er, fill=pal["bg"], outline=pal["bg"], width=2)
        self._emblem_lines = []
        for sx, sy, ax, ay in ((-bp, -bp, 1, 1), (bp, -bp, -1, 1), (-bp, bp, 1, -1), (bp, bp, -1, -1)):
            l1 = c.create_line(cx + sx, ey + sy, cx + sx + ax * bl, ey + sy, fill=pal["bg"], width=2)
            l2 = c.create_line(cx + sx, ey + sy, cx + sx, ey + sy + ay * bl, fill=pal["bg"], width=2)
            self._emblem_lines.append((l1, sx, sy, sx + ax * bl, sy))
            self._emblem_lines.append((l2, sx, sy, sx, sy + ay * bl))
        mid_l = c.create_line(cx - bp + 3, ey, cx + bp - 3, ey, fill=pal["bg"], width=2)
        self._emblem_lines.append((mid_l, -bp + 3, 0, bp - 3, 0))

        self._title_id = c.create_text(cx, cy + 4 + 16, text="Quét QR CCCD Studio", font=(self._font, 24, "bold"), fill=pal["bg"])
        self._sub_id = c.create_text(
            cx, cy + 36 + 16, text="Zebra DS9308  •  Tự động TivaCloud & Xuất phiếu Word", font=(self._font, 12), fill=pal["bg"]
        )
        pw, ph = 288, 28
        py0 = cy + 58 + 16
        self._pill_rect = c.create_rectangle(cx - pw / 2, py0, cx + pw / 2, py0 + ph, fill=pal["bg"], outline=pal["bg"], width=1)
        self._pill_txt = c.create_text(cx, py0 + ph / 2, text="Desktop Studio • Adaptive Light & Dark", font=(self._font, 10, "bold"), fill=pal["bg"])

    def draw_frame(self, t: float) -> None:
        c = self.canvas
        w = max(c.winfo_width(), 640)
        h = max(c.winfo_height(), 200)
        if (w, h, self._mode) != self._scene_key:
            self._build_scene(w, h)
        pal = self._palette()
        cx, cy = w / 2, h / 2

        for idx, (rid, base_r, dx_amp, dy_amp, spd) in enumerate(self._ring_ids):
            ox = cx + math.sin(t * spd + idx) * dx_amp
            oy = cy + math.cos(t * spd * 0.8 + idx) * dy_amp
            r = base_r + math.sin(t * 1.5 + idx) * 10
            c.coords(rid, ox - r, oy - r, ox + r, oy + r)

        for pid, px, py, rad, vy, phase in self._particle_ids:
            x = (px * w + math.sin(t * 0.9 + phase) * 20) % w
            y = ((py - t * vy) % 1.0) * h
            glow = 0.25 + 0.4 * (0.5 + 0.5 * math.sin(t * 2.2 + phase))
            c.coords(pid, x - rad, y - rad, x + rad, y + rad)
            c.itemconfigure(pid, fill=blend_hex(pal["bg"], pal["accent"], glow))

        scan_y = ((t * 95) % (h + 40)) - 20
        c.coords(self._scan_id, 0, scan_y, w, scan_y)

        def seg(start: float, dur: float = 0.36) -> tuple[float, float]:
            p = ease_out_cubic((t - start) / dur)
            return p, (1.0 - p) * 16.0

        if "emblem" not in self._revealed:
            p, dy = seg(0.0, 0.36)
            ey, er = cy - 48 + dy, 26
            fg = blend_hex(pal["bg"], "#FFFFFF", p)
            c.coords(self._emblem_rect, cx - er, ey - er, cx + er, ey + er)
            c.itemconfigure(self._emblem_rect, fill=blend_hex(pal["bg"], pal["accent"], p), outline=blend_hex(pal["bg"], pal["accent_hi"], p))
            for lid, dx0, dy0, dx1, dy1 in self._emblem_lines:
                c.coords(lid, cx + dx0, ey + dy0, cx + dx1, ey + dy1)
                c.itemconfigure(lid, fill=fg)
            if p >= 1.0:
                self._revealed.add("emblem")

        if "title" not in self._revealed and t >= 0.12:
            p, dy = seg(0.12, 0.36)
            c.coords(self._title_id, cx, cy + 4 + dy)
            c.itemconfigure(self._title_id, fill=blend_hex(pal["bg"], pal["title"], p))
            if p >= 1.0:
                self._revealed.add("title")

        if "sub" not in self._revealed and t >= 0.22:
            p, dy = seg(0.22, 0.36)
            c.coords(self._sub_id, cx, cy + 36 + dy)
            c.itemconfigure(self._sub_id, fill=blend_hex(pal["bg"], pal["sub"], p))
            if p >= 1.0:
                self._revealed.add("sub")

        if "pill" not in self._revealed and t >= 0.32:
            p, dy = seg(0.32, 0.35)
            pw, ph = 288, 28
            py0 = cy + 58 + dy
            c.coords(self._pill_rect, cx - pw / 2, py0, cx + pw / 2, py0 + ph)
            c.itemconfigure(self._pill_rect, fill=blend_hex(pal["bg"], pal["pill_bg"], p), outline=blend_hex(pal["bg"], pal["pill_border"], p))
            c.coords(self._pill_txt, cx, py0 + ph / 2)
            c.itemconfigure(self._pill_txt, fill=blend_hex(pal["bg"], pal["pill_fg"], p))
            if p >= 1.0:
                self._revealed.add("pill")

    def _tick(self) -> None:
        self._job = None
        if not self.winfo_exists():
            return
        self.draw_frame(time.monotonic() - self._start)
        self._job = self.after(24, self._tick)

    def start(self, reset_reveal: bool = False) -> None:
        self.stop()
        if reset_reveal:
            self._start = time.monotonic()
            self._revealed.clear()
        self._tick()

    def stop(self) -> None:
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
            self._job = None

    def apply_theme(self, mode: str) -> None:
        if mode == self._mode:
            return
        self._mode = mode
        self._scene_key = (0, 0, mode)
        if self._job is not None or self.winfo_viewable():
            self.draw_frame(max(1.0, time.monotonic() - self._start))


# ---------------------------------------------------------------------------
# Supersampled Vector-Style Icon Bank (Pillow -> CTkImage, 0 file ngoài)
# ---------------------------------------------------------------------------


class IconBank:
    """Sinh icon nét mảnh 4x supersampled trong bộ nhớ cho mọi nút & điều hướng."""

    def __init__(self) -> None:
        self._cache: dict[tuple[str, str, str, int], ctk.CTkImage | None] = {}

    def _render(self, name: str, color: str, size: int) -> Any:
        if Image is None or ImageDraw is None:
            return None
        s = 4
        w = size * s
        img = Image.new("RGBA", (w, w), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        lw = max(2, int(round(1.9 * s)))
        p = int(w * 0.14)
        q = w - p
        m = w // 2

        if name == "brand":
            d.rounded_rectangle([0, 0, w - 1, w - 1], radius=int(w * 0.26), fill=color)
            c = "#FFFFFF"
            bl = int(w * 0.22)
            bp = int(w * 0.22)
            bq = w - bp
            blw = max(3, int(round(2.3 * s)))
            for (x0, y0, dx, dy) in (
                (bp, bp, 1, 1),
                (bq, bp, -1, 1),
                (bp, bq, 1, -1),
                (bq, bq, -1, -1),
            ):
                d.line([(x0, y0), (x0 + dx * bl, y0)], fill=c, width=blw)
                d.line([(x0, y0), (x0, y0 + dy * bl)], fill=c, width=blw)
            d.line([(bp + s * 2, m), (bq - s * 2, m)], fill=c, width=blw)
        elif name == "scan":
            cl = int(w * 0.22)
            for (x0, y0, dx, dy) in ((p, p, 1, 1), (q, p, -1, 1), (p, q, 1, -1), (q, q, -1, -1)):
                d.line([(x0, y0), (x0 + dx * cl, y0)], fill=color, width=lw)
                d.line([(x0, y0), (x0, y0 + dy * cl)], fill=color, width=lw)
            d.line([(p + s * 2, m), (q - s * 2, m)], fill=color, width=lw)
        elif name == "history":
            d.ellipse([p, p, q, q], outline=color, width=lw)
            d.line([(m, m), (m, int(w * 0.30))], fill=color, width=lw)
            d.line([(m, m), (int(w * 0.66), int(w * 0.56))], fill=color, width=lw)
        elif name == "config":
            for y, kx in ((int(w * 0.30), int(w * 0.38)), (m, int(w * 0.64)), (int(w * 0.70), int(w * 0.44))):
                d.line([(p, y), (q, y)], fill=color, width=lw)
                r = int(w * 0.08)
                d.ellipse([kx - r, y - r, kx + r, y + r], fill=color)
        elif name == "ports":
            d.rounded_rectangle([int(w * 0.32), int(w * 0.38), int(w * 0.68), int(w * 0.72)], radius=int(w * 0.08), outline=color, width=lw)
            d.line([(int(w * 0.42), int(w * 0.38)), (int(w * 0.42), int(w * 0.20))], fill=color, width=lw)
            d.line([(int(w * 0.58), int(w * 0.38)), (int(w * 0.58), int(w * 0.20))], fill=color, width=lw)
            d.line([(m, int(w * 0.72)), (m, q)], fill=color, width=lw)
        elif name == "diagnostics":
            pts = [(m, p), (q - s, int(w * 0.28)), (q - s * 2, int(w * 0.58)), (m, q), (p + s * 2, int(w * 0.58)), (p + s, int(w * 0.28))]
            d.polygon(pts, outline=color, width=lw)
            d.line([(int(w * 0.36), m), (int(w * 0.46), int(w * 0.60)), (int(w * 0.65), int(w * 0.40))], fill=color, width=lw)
        elif name == "play":
            d.polygon([(int(w * 0.28), int(w * 0.20)), (int(w * 0.80), m), (int(w * 0.28), int(w * 0.80))], fill=color)
        elif name == "stop":
            d.rounded_rectangle([int(w * 0.25), int(w * 0.25), int(w * 0.75), int(w * 0.75)], radius=int(w * 0.08), fill=color)
        elif name == "power":
            d.arc([p + s, p + s, q - s, q - s], start=310, end=230, fill=color, width=lw)
            d.line([(m, p), (m, m)], fill=color, width=lw)
        elif name == "camera":
            d.rounded_rectangle([p, int(w * 0.30), q, int(w * 0.78)], radius=int(w * 0.10), outline=color, width=lw)
            d.polygon([(int(w * 0.36), int(w * 0.30)), (int(w * 0.42), int(w * 0.20)), (int(w * 0.58), int(w * 0.20)), (int(w * 0.64), int(w * 0.30))], outline=color, width=lw)
            r = int(w * 0.12)
            cy = int(w * 0.54)
            d.ellipse([m - r, cy - r, m + r, cy + r], outline=color, width=lw)
        elif name == "doc":
            d.rounded_rectangle([int(w * 0.22), p, int(w * 0.78), q], radius=int(w * 0.08), outline=color, width=lw)
            d.line([(int(w * 0.34), int(w * 0.40)), (int(w * 0.66), int(w * 0.40))], fill=color, width=lw)
            d.line([(int(w * 0.34), int(w * 0.56)), (int(w * 0.66), int(w * 0.56))], fill=color, width=lw)
            d.line([(int(w * 0.34), int(w * 0.70)), (int(w * 0.56), int(w * 0.70))], fill=color, width=lw)
        elif name == "folder":
            d.rounded_rectangle([p, int(w * 0.32), q, int(w * 0.78)], radius=int(w * 0.08), outline=color, width=lw)
            d.line([(p, int(w * 0.32)), (int(w * 0.40), int(w * 0.22)), (int(w * 0.50), int(w * 0.32))], fill=color, width=lw)
        elif name == "copy":
            d.rounded_rectangle([int(w * 0.34), int(w * 0.34), q, q], radius=int(w * 0.08), outline=color, width=lw)
            d.rounded_rectangle([p, p, int(w * 0.66), int(w * 0.66)], radius=int(w * 0.08), outline=color, width=lw)
        elif name == "refresh":
            d.arc([p + s, p + s, q - s, q - s], start=35, end=310, fill=color, width=lw)
            d.polygon([(int(w * 0.78), int(w * 0.22)), (int(w * 0.80), int(w * 0.44)), (int(w * 0.58), int(w * 0.38))], fill=color)
        elif name == "trash":
            d.line([(p, int(w * 0.28)), (q, int(w * 0.28))], fill=color, width=lw)
            d.rounded_rectangle([int(w * 0.26), int(w * 0.28), int(w * 0.74), q], radius=int(w * 0.08), outline=color, width=lw)
            d.line([(int(w * 0.40), int(w * 0.18)), (int(w * 0.60), int(w * 0.18))], fill=color, width=lw)
            d.line([(int(w * 0.42), int(w * 0.44)), (int(w * 0.42), int(w * 0.70))], fill=color, width=lw)
            d.line([(int(w * 0.58), int(w * 0.44)), (int(w * 0.58), int(w * 0.70))], fill=color, width=lw)
        elif name == "bolt":
            d.polygon([(int(w * 0.56), p), (int(w * 0.24), int(w * 0.56)), (int(w * 0.50), int(w * 0.56)), (int(w * 0.44), q), (int(w * 0.76), int(w * 0.44)), (int(w * 0.50), int(w * 0.44))], fill=color)
        elif name == "id_card":
            d.rounded_rectangle([p, int(w * 0.22), q, int(w * 0.78)], radius=int(w * 0.10), outline=color, width=lw)
            hr = int(w * 0.08)
            hx, hy = int(w * 0.34), int(w * 0.44)
            d.ellipse([hx - hr, hy - hr, hx + hr, hy + hr], outline=color, width=max(1, lw - 1))
            d.arc([int(w * 0.22), int(w * 0.54), int(w * 0.46), int(w * 0.74)], start=180, end=360, fill=color, width=max(1, lw - 1))
            d.line([(int(w * 0.54), int(w * 0.42)), (int(w * 0.78), int(w * 0.42))], fill=color, width=lw)
            d.line([(int(w * 0.54), int(w * 0.58)), (int(w * 0.74), int(w * 0.58))], fill=color, width=lw)
        elif name == "info":
            d.ellipse([p, p, q, q], outline=color, width=lw)
            dr = max(2, int(w * 0.06))
            dy_dot = int(w * 0.31)
            d.ellipse([m - dr, dy_dot - dr, m + dr, dy_dot + dr], fill=color)
            d.line([(m, int(w * 0.46)), (m, int(w * 0.74))], fill=color, width=lw)
        return img.resize((size, size), Image.Resampling.LANCZOS)

    def get(self, name: str, light_color: str, dark_color: str | None = None, size: int = 16) -> ctk.CTkImage | None:
        dk = dark_color or light_color
        key = (name, light_color, dk, size)
        if key not in self._cache:
            li = self._render(name, light_color, size)
            di = li if dk == light_color else self._render(name, dk, size)
            self._cache[key] = ctk.CTkImage(light_image=li, dark_image=di, size=(size, size)) if (li and di) else None
        return self._cache[key]


# ---------------------------------------------------------------------------
# Reusable Studio UI Primitives
# ---------------------------------------------------------------------------


def _pad_label(label: ctk.CTkLabel, pady: int = 3) -> ctk.CTkLabel:
    """Thêm padding nội bộ cho tk.Label của CustomTkinter để macOS Tk 9.1 không cắt dấu/chân chữ."""
    try:
        label._label.configure(pady=pady)
    except (AttributeError, tk.TclError):
        pass
    return label


def _bind_dynamic_wrap(container: Any, label: ctk.CTkLabel, pad_x: int = 16, min_w: int = 240) -> None:
    """Cập nhật wraplength theo chiều rộng thực tế để chữ tiếng Việt không bao giờ bị cắt."""
    _pad_label(label, 3)

    def _on_cfg(event: Any) -> None:
        w = max(min_w, int(event.width) - pad_x)
        try:
            label.configure(wraplength=w)
        except tk.TclError:
            pass

    container.bind("<Configure>", _on_cfg, add="+")


class StatusBadge(ctk.CTkFrame):
    """Nhãn trạng thái capsule với độ tương phản cao ở cả Sáng & Tối."""

    def __init__(self, master: Any, text: str = "", tone: str = "neutral", font: ctk.CTkFont | None = None) -> None:
        bg, fg = BADGE_TONES.get(tone, BADGE_TONES["neutral"])
        super().__init__(master, fg_color=bg, corner_radius=R_PILL, height=0)
        self._label = _pad_label(ctk.CTkLabel(self, text=text, text_color=fg, font=font, height=0), 2)
        self._label.pack(padx=12, pady=2)
        self._state: tuple[str, str] = (text, tone)

    def set(self, text: str, tone: str = "neutral") -> None:
        if self._state == (text, tone):
            return
        self._state = (text, tone)
        bg, fg = BADGE_TONES.get(tone, BADGE_TONES["neutral"])
        self.configure(fg_color=bg)
        self._label.configure(text=text, text_color=fg)


class SectionCard(ctk.CTkFrame):
    """Card bo góc 14px viền mảnh; height=0 chặn bug mặc định 200px của CTkFrame."""

    def __init__(
        self,
        master: Any,
        title: str | None = None,
        subtitle: str | None = None,
        font_title: ctk.CTkFont | None = None,
        font_sub: ctk.CTkFont | None = None,
        pad: int = 16,
        has_header_right: bool = False,
    ) -> None:
        super().__init__(
            master,
            fg_color=T["bg_card"],
            border_color=T["border"],
            border_width=1,
            corner_radius=R_CARD,
            height=0,
        )
        self.header_frame: ctk.CTkFrame | None = None
        self.header_right: ctk.CTkFrame | None = None
        if title:
            hdr = ctk.CTkFrame(self, fg_color="transparent", height=0)
            hdr.pack(fill="x", padx=pad, pady=(pad - 2, 6))
            self.header_frame = hdr
            left = ctk.CTkFrame(hdr, fg_color="transparent", height=0)
            left.pack(side="left", fill="x", expand=True)
            _pad_label(ctk.CTkLabel(left, text=title, font=font_title, text_color=T["text"], anchor="w", height=0), 2).pack(anchor="w")
            if subtitle:
                _pad_label(ctk.CTkLabel(left, text=subtitle, font=font_sub, text_color=T["text_muted"], anchor="w", height=0), 2).pack(anchor="w", pady=(1, 0))
            if has_header_right:
                self.header_right = ctk.CTkFrame(hdr, fg_color="transparent", width=0, height=0)
                self.header_right.pack(side="right", padx=(8, 0))

        self.body = ctk.CTkFrame(self, fg_color="transparent", height=0)
        self.body.pack(fill="both", expand=True, padx=pad, pady=(4 if title else pad, pad))


class StyledTable(ctk.CTkFrame):
    """Bảng ttk.Treeview hiện đại bo góc với CTkScrollbar mượt mà."""

    def __init__(
        self,
        master: Any,
        columns: list[tuple[str, str, int, str]],
        font_family: str,
        style_name: str,
        mode: str = "light",
        fit_width: bool = False,
    ) -> None:
        super().__init__(master, fg_color=T["bg_card"], border_color=T["border"], border_width=1, corner_radius=R_TILE)
        self._font_family = font_family
        self._style_name = style_name
        self._col_specs = columns
        self._fit_width = fit_width

        inner = ctk.CTkFrame(self, fg_color="transparent", height=0)
        inner.pack(fill="both", expand=True, padx=3, pady=3)
        inner.columnconfigure(0, weight=1)
        inner.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            inner,
            columns=[c[0] for c in columns],
            show="headings",
            selectmode="browse",
            style=self._style_name,
        )
        for col_id, heading, width, anchor in columns:
            self.tree.heading(col_id, text=heading, anchor=anchor)
            self.tree.column(
                col_id,
                width=width,
                minwidth=40 if fit_width else max(60, width // 2),
                anchor=anchor,
                stretch=True,
            )

        self.scrollbar = ctk.CTkScrollbar(inner, orientation="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=self.scrollbar.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.scrollbar.grid(row=0, column=1, sticky="ns", padx=(2, 1), pady=2)
        if fit_width:
            self._total_col_w = max(1, sum(c[2] for c in columns))
            self._last_fit_w = 0
            self.tree.bind("<Configure>", self._on_fit_configure, add="+")
        self.apply_theme(mode)

    def _on_fit_configure(self, event: Any) -> None:
        avail = max(240, int(event.width) - 4)
        if abs(avail - self._last_fit_w) < 2:
            return
        self._last_fit_w = avail
        remaining = avail
        last_idx = len(self._col_specs) - 1
        for idx, (col_id, _h, weight, _a) in enumerate(self._col_specs):
            cw = remaining if idx == last_idx else max(40, int(avail * weight / self._total_col_w))
            remaining = max(40, remaining - cw)
            self.tree.column(col_id, width=cw, minwidth=40, stretch=True)

    def apply_theme(self, mode: str) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        bg = mode_color(T["bg_card"], mode)
        alt = "#F8FAFC" if mode == "light" else "#1C2128"
        head_bg = "#F1F5F9" if mode == "light" else "#21262D"
        head_fg = "#374151" if mode == "light" else "#C9D1D9"
        fg = mode_color(T["text"], mode)
        sel_bg = "#E0E7FF" if mode == "light" else "#312E81"
        sel_fg = "#312E81" if mode == "light" else "#E0E7FF"

        style.configure(
            self._style_name,
            background=bg,
            fieldbackground=bg,
            foreground=fg,
            rowheight=34,
            borderwidth=0,
            relief="flat",
            font=(self._font_family, 10),
        )
        style.configure(
            f"{self._style_name}.Heading",
            background=head_bg,
            foreground=head_fg,
            borderwidth=0,
            relief="flat",
            padding=(10, 8),
            font=(self._font_family, 10, "bold"),
        )
        style.map(self._style_name, background=[("selected", sel_bg)], foreground=[("selected", sel_fg)])
        style.layout(self._style_name, [("Treeview.treearea", {"sticky": "nswe"})])

        self.tree.tag_configure("even", background=bg)
        self.tree.tag_configure("odd", background=alt)
        self.tree.tag_configure("OK", foreground=fg)
        self.tree.tag_configure("WARN", foreground="#D97706" if mode == "light" else "#FBBF24")
        self.tree.tag_configure("FAIL", foreground="#DC2626" if mode == "light" else "#F87171")

    def clear(self) -> None:
        for iid in self.tree.get_children():
            self.tree.delete(iid)


# ---------------------------------------------------------------------------
# Main Studio Application
# ---------------------------------------------------------------------------


class CccdScannerTkApp:
    TAB_DEFS = (
        ("scan", "Quét CCCD", "scan"),
        ("history", "Lịch sử phiếu", "history"),
        ("config", "Cấu hình", "config"),
        ("ports", "Cổng COM & Driver", "ports"),
        ("diagnostics", "Kiểm tra & Lỗi", "diagnostics"),
        ("about", "Giới thiệu", "info"),
    )

    def __init__(
        self,
        root: ctk.CTk,
        state: AppState,
        auto_start: bool = True,
        show_welcome: bool = True,
        initial_mode: str = "light",
    ) -> None:
        self.root = root
        self.state = state
        self.mode = "dark" if initial_mode == "dark" else "light"
        self.f = font_sans()
        self.fm = font_mono()
        self.icons = IconBank()

        # Typography scale
        self.f_brand = ctk.CTkFont(family=self.f, size=16, weight="bold")
        self.f_title = ctk.CTkFont(family=self.f, size=22, weight="bold")
        self.f_sub = ctk.CTkFont(family=self.f, size=12)
        self.f_card = ctk.CTkFont(family=self.f, size=14, weight="bold")
        self.f_body = ctk.CTkFont(family=self.f, size=12)
        self.f_body_b = ctk.CTkFont(family=self.f, size=12, weight="bold")
        self.f_sm = ctk.CTkFont(family=self.f, size=11)
        self.f_sm_b = ctk.CTkFont(family=self.f, size=11, weight="bold")
        self.f_xs = ctk.CTkFont(family=self.f, size=10, weight="bold")
        self.f_hero = ctk.CTkFont(family=self.f, size=19, weight="bold")
        self.f_avatar = ctk.CTkFont(family=self.f, size=16, weight="bold")
        self.f_stat = ctk.CTkFont(family=self.f, size=22, weight="bold")
        self.f_cccd = ctk.CTkFont(family=self.fm, size=13, weight="bold")
        self.f_mono = ctk.CTkFont(family=self.fm, size=11)

        self.active_tab = "scan"
        self.tab_frames: dict[str, ctk.CTkFrame] = {}
        self._built_tabs: set[str] = set()
        self.nav_buttons: dict[str, ctk.CTkButton] = {}
        self.cards: list[SectionCard] = []
        self.tables: list[StyledTable] = []

        # Diff caches
        self._error_lock = threading.Lock()
        self._error_entries: list[str] = []
        self._ui_queue: queue.SimpleQueue[Any] = queue.SimpleQueue()
        self._last_error_rendered_count = -1
        self._last_error_badge_count = -1
        self._last_stats: tuple[int, int] | None = None
        self._last_scanner_sig: tuple[Any, ...] | None = None
        self._last_cam_sig: tuple[Any, ...] | None = None
        self._last_log_sig: tuple[tuple[str, str, str], ...] = ()
        self._last_scan_seq_seen = 0
        self._last_jpeg_id = 0
        self._camera_ctk_image: ctk.CTkImage | None = None

        self._history_rows: list[dict[str, str]] = []
        self._history_map: dict[str, dict[str, str]] = {}
        self._status_job: str | None = None
        self._camera_job: str | None = None
        self._toast_job: str | None = None
        self._toast_color_token: Any = T["text_muted"]
        self._tab_anim_job: str | None = None
        self._theme_anim_job: str | None = None
        self._prewarm_job: str | None = None
        self._tab_refresh_job: str | None = None
        self._pending_refresh_tab: str | None = None
        self._tabs_initialized: set[str] = {"scan"}
        self._last_history_stat: tuple[int, int] | None = None
        self._last_history_query: str | None = None
        self._ports_scan_busy = False
        self._driver_installing = False
        self._cfg_scroll: ctk.CTkScrollableFrame | None = None
        self._cfg_form_card: SectionCard | None = None
        self._id_card_icon: ctk.CTkImage | None = self.icons.get("id_card", "#FFFFFF", "#FFFFFF", 24)
        self._about_hero: AboutHeroCanvas | None = None
        self._welcome: WelcomeOverlay | None = None
        self._closing = False
        self._orig_threading_excepthook = threading.excepthook

        self._configure_window()
        self._install_exception_hooks()
        self._build_layout()
        self._bind_shortcuts()
        self.root.after(40, self._snap_nav_pill)

        # Đồng bộ ngay trạng thái ban đầu của Tab 1 mà chưa build Tab 2..5 (tăng tốc khởi động 3-4x)
        mode_key = str(self.state.config.get("scan_mode") or "auto")
        self.var_scan_mode_label.set(SCAN_MODE_LABELS.get(mode_key, SCAN_MODE_LABELS["auto"]))
        self.lbl_mode_hint.configure(text=SCAN_MODE_HINTS.get(mode_key, SCAN_MODE_HINTS["auto"]))
        self.var_cfg_auto_open.set(bool(self.state.config.get("auto_open_word", True)))
        self._set_last_scan_buttons_enabled(False)
        self.switch_tab("scan", animate=False)

        if show_welcome:
            self._welcome = WelcomeOverlay(self.root, self.f, on_done=self._on_welcome_done)

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        if auto_start and self.state.config.get("auto_start_scanner", True):
            ok, msg = self.state.start_scanner()
            if not ok:
                self._record_error(f"[Scanner] {msg}")
        self._schedule_polls()
        if not show_welcome:
            self._prewarm_job = self.root.after(350, self._prewarm_tabs)

    # ------------------------------------------------------------------
    # Window, Hooks, Shortcuts & Theme
    # ------------------------------------------------------------------

    def _configure_window(self) -> None:
        tag = "Windows • Chính" if is_windows() else ("macOS • Xem GUI & lỗi" if sys.platform == "darwin" else sys.platform)
        self.root.title(f"Quét QR CCCD — Zebra DS9308 ({tag})")
        self.root.geometry("1260x800")
        self.root.minsize(1020, 680)
        self.root.configure(fg_color=T["bg_app"])
        self._window_icon_photo: tk.PhotoImage | None = None
        asset_roots: list[Path] = []
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            asset_roots.append(Path(meipass) / "assets")
        asset_roots.append(self.state.app_dir / "assets")
        if is_windows():
            for base in asset_roots:
                ico = base / "app_icon.ico"
                if ico.is_file():
                    try:
                        self.root.iconbitmap(str(ico))
                        break
                    except Exception:
                        pass
        for base in asset_roots:
            png = base / "app_icon.png"
            if png.is_file():
                try:
                    self._window_icon_photo = tk.PhotoImage(file=str(png))
                    self.root.iconphoto(True, self._window_icon_photo)
                    break
                except Exception:
                    pass

    def _install_exception_hooks(self) -> None:
        def on_tk_err(exc_type: Any, exc_value: Any, exc_tb: Any) -> None:
            self._record_error(f"[Tkinter Callback Error]\n{''.join(traceback.format_exception(exc_type, exc_value, exc_tb)).strip()}")
            self.state.add_log(f"Lỗi GUI: {exc_value}", "err")

        def on_thread_err(args: threading.ExceptHookArgs) -> None:
            tname = args.thread.name if args.thread else "unknown"
            tb = "".join(traceback.format_exception(args.exc_type, args.exc_value, args.exc_traceback))
            self._record_error(f"[Background Thread: {tname}]\n{tb.strip()}")
            self.state.add_log(f"Lỗi luồng nền ({tname}): {args.exc_value}", "err")

        self.root.report_callback_exception = on_tk_err
        threading.excepthook = on_thread_err

    def _record_error(self, message: str) -> None:
        with self._error_lock:
            self._error_entries.append(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {message}")

    def _post_ui(self, fn: Any) -> None:
        if self._closing:
            return
        try:
            self.root.after(0, fn)
        except (RuntimeError, tk.TclError):
            self._ui_queue.put(fn)

    def get_error_count(self) -> int:
        with self._error_lock:
            return len(self._error_entries)

    def _bind_shortcuts(self) -> None:
        mod = "Command" if sys.platform == "darwin" else "Control"
        for idx, (key, _lbl, _ico) in enumerate(self.TAB_DEFS, start=1):
            self.root.bind(f"<{mod}-Key-{idx}>", lambda _e, k=key: self.switch_tab(k))
        self.root.bind("<F5>", lambda _e: self._on_refresh_active_tab())
        self.root.bind_all("<MouseWheel>", self._on_config_mousewheel, add="+")
        self.root.bind_all("<Button-4>", lambda _e: self._scroll_config_canvas(-2), add="+")
        self.root.bind_all("<Button-5>", lambda _e: self._scroll_config_canvas(2), add="+")

    def _pointer_over_config_form(self) -> bool:
        if self.active_tab != "config" or self._cfg_form_card is None or self._cfg_scroll is None:
            return False
        if not self._cfg_form_card.winfo_viewable():
            return False
        px, py = self.root.winfo_pointerxy()
        x0 = self._cfg_form_card.winfo_rootx()
        y0 = self._cfg_form_card.winfo_rooty()
        return x0 <= px <= x0 + self._cfg_form_card.winfo_width() and y0 <= py <= y0 + self._cfg_form_card.winfo_height()

    def _scroll_config_canvas(self, units: int) -> None:
        if self._cfg_scroll is None or not self._pointer_over_config_form():
            return
        try:
            self._cfg_scroll._parent_canvas.yview_scroll(units, "units")
        except tk.TclError:
            pass

    def _on_config_mousewheel(self, event: Any) -> None:
        if not self._pointer_over_config_form():
            return
        delta = getattr(event, "delta", 0)
        if not delta:
            return
        units = int(-delta) if sys.platform == "darwin" else int(-delta / 120 or (-1 if delta > 0 else 1))
        if units != 0:
            self._scroll_config_canvas(units)

    def _set_window_alpha(self, alpha: float) -> None:
        try:
            self.root.attributes("-alpha", alpha)
        except tk.TclError:
            pass

    def _apply_theme_now(self, new_mode: str, persist: bool) -> None:
        self.mode = new_mode
        ctk.set_appearance_mode(new_mode)
        for tbl in self.tables:
            tbl.apply_theme(new_mode)
        self._apply_log_tag_colors()
        self.var_theme.set("Tối" if new_mode == "dark" else "Sáng")
        self._update_nav_styles()
        if self._about_hero is not None:
            self._about_hero.apply_theme(new_mode)
        try:
            self.lbl_toast._label.configure(fg=mode_color(self._toast_color_token, new_mode))
        except (AttributeError, tk.TclError):
            pass
        if persist:
            with self.state.lock:
                self.state.config["theme_mode"] = new_mode
                cfg = dict(self.state.config)
            threading.Thread(target=save_config, args=(cfg, self.state.app_dir), daemon=True).start()

    def set_theme_mode(self, label: str, persist: bool = True, animate: bool = True) -> None:
        new_mode = "dark" if label == "Tối" else "light"
        if new_mode == self.mode and self._theme_anim_job is None:
            return
        if self._theme_anim_job is not None:
            try:
                self.root.after_cancel(self._theme_anim_job)
            except tk.TclError:
                pass
            self._theme_anim_job = None
        if not animate or self._closing:
            self._apply_theme_now(new_mode, persist)
            self._set_window_alpha(1.0)
            return

        # GPU-composited alpha cross-dip (~170ms tổng, 0.21ms/frame) giúp đổi Sáng/Tối mượt không sượng
        fade_out_dur, fade_in_dur, min_alpha = 0.06, 0.11, 0.82
        t0 = time.monotonic()

        def _fade_out() -> None:
            if self._closing:
                self._theme_anim_job = None
                self._set_window_alpha(1.0)
                return
            u = min(1.0, (time.monotonic() - t0) / fade_out_dur)
            self._set_window_alpha(1.0 - (1.0 - min_alpha) * ease_out_cubic(u))
            if u < 1.0:
                self._theme_anim_job = self.root.after(14, _fade_out)
                return
            self._apply_theme_now(new_mode, persist)
            try:
                self.root.update_idletasks()
            except tk.TclError:
                pass
            t1 = time.monotonic()

            def _fade_in() -> None:
                if self._closing:
                    self._theme_anim_job = None
                    self._set_window_alpha(1.0)
                    return
                v = min(1.0, (time.monotonic() - t1) / fade_in_dur)
                if v >= 1.0:
                    self._set_window_alpha(1.0)
                    self._theme_anim_job = None
                    return
                self._set_window_alpha(min_alpha + (1.0 - min_alpha) * ease_out_cubic(v))
                self._theme_anim_job = self.root.after(14, _fade_in)

            self._theme_anim_job = self.root.after(14, _fade_in)

        _fade_out()

    def _apply_log_tag_colors(self) -> None:
        if self.mode == "dark":
            colors = {"ok": "#A5B4FC", "warn": "#FBBF24", "err": "#F87171", "info": "#E5E7EB", "time": "#6B7280"}
        else:
            colors = {"ok": "#4338CA", "warn": "#B45309", "err": "#B91C1C", "info": "#1F2937", "time": "#6B7280"}
        for tag, fg in colors.items():
            self.txt_logs.tag_config(tag, foreground=fg)

    # ------------------------------------------------------------------
    # Button & Card Factories (giữ code ngắn gọn, nhất quán)
    # ------------------------------------------------------------------

    def _card(self, parent: Any, **kwargs: Any) -> SectionCard:
        card = SectionCard(parent, **kwargs)
        self.cards.append(card)
        return card

    def _btn(
        self,
        parent: Any,
        text: str,
        command: Any,
        kind: str = "secondary",
        icon: str | None = None,
        height: int = 34,
        width: int | None = None,
        bold: bool = False,
    ) -> ctk.CTkButton:
        styles: dict[str, dict[str, Any]] = {
            "primary": {"fg_color": T["accent"], "hover_color": T["accent_hover"], "text_color": "#FFFFFF", "text_color_disabled": ("#E0E7FF", "#818CF8")},
            "success": {"fg_color": T["accent"], "hover_color": T["accent_hover"], "text_color": "#FFFFFF", "text_color_disabled": ("#E0E7FF", "#818CF8")},
            "danger": {"fg_color": T["danger"], "hover_color": T["danger_hover"], "text_color": "#FFFFFF", "text_color_disabled": ("#FECACA", "#FCA5A5")},
            "danger_outline": {"fg_color": T["bg_card"], "hover_color": ("#FEE2E2", "#7F1D1D"), "text_color": T["danger"], "border_width": 1, "border_color": T["danger"], "text_color_disabled": ("#FCA5A5", "#7F1D1D")},
            "secondary": {"fg_color": T["bg_tile"], "hover_color": T["bg_hover"], "text_color": T["text"], "border_width": 1, "border_color": T["border"], "text_color_disabled": ("#9CA3AF", "#4B5563")},
        }
        cfg = styles[kind]
        img = None
        if icon:
            if kind in ("primary", "success", "danger"):
                ic_color, dk_color = "#FFFFFF", "#FFFFFF"
            elif kind == "danger_outline":
                ic_color, dk_color = "#DC2626", "#F87171"
            else:
                ic_color, dk_color = "#4B5563", "#9CA3AF"
            img = self.icons.get(icon, ic_color, dk_color, 15)
        kwargs: dict[str, Any] = {
            "text": text,
            "command": command,
            "height": height,
            "corner_radius": R_BTN,
            "font": self.f_body_b if (bold or kind in ("primary", "success", "danger")) else self.f_body,
            "image": img,
            "compound": "left",
            **cfg,
        }
        if width is not None:
            kwargs["width"] = width
        return ctk.CTkButton(parent, **kwargs)

    # ------------------------------------------------------------------
    # Shell Layout: Adaptive Light/Dark Sidebar + Content + Status Bar
    # ------------------------------------------------------------------

    def _build_layout(self) -> None:
        self.root.columnconfigure(2, weight=1)
        self.root.rowconfigure(0, weight=1)

        sidebar = ctk.CTkFrame(self.root, width=248, fg_color=T["bg_sidebar"], corner_radius=0)
        sidebar.grid(row=0, column=0, rowspan=2, sticky="ns")
        sidebar.grid_propagate(False)
        sidebar.pack_propagate(False)
        self._sidebar = sidebar

        # Hairline vertical separator (1px)
        ctk.CTkFrame(self.root, width=1, fg_color=T["border"], corner_radius=0).grid(row=0, column=1, rowspan=2, sticky="ns")

        # Bottom section packed FIRST with side="bottom" so theme switch & exit NEVER overlap or clip
        self._btn_exit = self._btn(sidebar, "Tắt ứng dụng", self._on_close, kind="danger_outline", icon="power", height=36)
        self._btn_exit.pack(side="bottom", fill="x", padx=14, pady=(0, 14))

        theme_row = ctk.CTkFrame(sidebar, fg_color="transparent", height=0)
        theme_row.pack(side="bottom", fill="x", padx=16, pady=(0, 10))
        self._theme_row = theme_row
        ctk.CTkLabel(theme_row, text="Giao diện", font=self.f_sm, text_color=T["text_muted"]).pack(side="left")
        self.var_theme = tk.StringVar(value="Tối" if self.mode == "dark" else "Sáng")
        ctk.CTkSegmentedButton(
            theme_row,
            values=["Sáng", "Tối"],
            variable=self.var_theme,
            command=self.set_theme_mode,
            font=self.f_sm_b,
            height=28,
            corner_radius=R_BTN,
            fg_color=T["bg_subtle"],
            selected_color=("#E0E7FF", "#312E81"),
            selected_hover_color=("#C7D2FE", "#3730A3"),
            unselected_color=T["bg_subtle"],
            unselected_hover_color=T["bg_hover"],
            text_color=("#1E1B4B", "#F0F6FC"),
        ).pack(side="right")

        stats_wrap = ctk.CTkFrame(sidebar, fg_color=T["bg_card"], border_color=T["border"], border_width=1, corner_radius=R_CARD, height=0)
        stats_wrap.pack(side="bottom", fill="x", padx=14, pady=(0, 12))
        ctk.CTkLabel(stats_wrap, text="PHIẾU ĐÃ XUẤT", font=self.f_xs, text_color=T["text_muted"]).pack(anchor="w", padx=14, pady=(10, 4))
        st_grid = ctk.CTkFrame(stats_wrap, fg_color="transparent", height=0)
        st_grid.pack(fill="x", padx=12, pady=(0, 12))
        st_grid.columnconfigure((0, 1), weight=1, uniform="kpi")

        for col, title, attr, col_fg in ((0, "Hôm nay", "lbl_stat_today", T["text"]), (1, "Tổng cộng", "lbl_stat_total", T["accent"])):
            tile = ctk.CTkFrame(st_grid, fg_color=T["bg_tile"], corner_radius=R_BTN, height=0)
            tile.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 4, 4 if col == 0 else 0))
            lbl = ctk.CTkLabel(tile, text="0", font=self.f_stat, text_color=col_fg)
            lbl.pack(anchor="w", padx=10, pady=(6, 0))
            ctk.CTkLabel(tile, text=title, font=self.f_xs, text_color=T["text_muted"]).pack(anchor="w", padx=10, pady=(0, 6))
            setattr(self, attr, lbl)

        # Brand block
        brand = ctk.CTkFrame(sidebar, fg_color="transparent", height=0)
        brand.pack(fill="x", padx=18, pady=(20, 12))
        brand_row = ctk.CTkFrame(brand, fg_color="transparent", height=0)
        brand_row.pack(fill="x")
        emblem = self.icons.get("brand", "#4F46E5", "#6366F1", 36)
        ctk.CTkLabel(brand_row, text="" if emblem else "QR", image=emblem, font=self.f_body_b, width=36, height=36).pack(side="left", padx=(0, 10))
        brand_txt = ctk.CTkFrame(brand_row, fg_color="transparent", height=0)
        brand_txt.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(brand_txt, text="Quét QR CCCD", font=self.f_brand, text_color=T["text"], anchor="w").pack(anchor="w")
        ctk.CTkLabel(brand_txt, text="Zebra DS9308 Studio", font=self.f_sm, text_color=T["text_muted"], anchor="w").pack(anchor="w")

        os_tone = "success" if is_windows() else "info"
        os_text = "Windows • Chạy chính" if is_windows() else ("macOS • Xem GUI & lỗi" if sys.platform == "darwin" else sys.platform)
        StatusBadge(brand, os_text, os_tone, self.f_xs).pack(anchor="w", pady=(10, 0))

        ctk.CTkFrame(sidebar, height=1, fg_color=T["border"]).pack(fill="x", padx=16, pady=(2, 10))

        # Navigation (explicit height prevents tk.Canvas default 270px from bloating sidebar)
        ctk.CTkLabel(sidebar, text="ĐIỀU HƯỚNG", font=self.f_xs, text_color=T["text_muted"]).pack(anchor="w", padx=20, pady=(2, 4))
        nav_wrap = ctk.CTkFrame(sidebar, fg_color="transparent", height=0)
        nav_wrap.pack(fill="x", padx=12)
        self._nav_wrap = nav_wrap
        self._nav_rail = tk.Canvas(
            nav_wrap,
            width=6,
            height=len(self.TAB_DEFS) * 42,
            bg=mode_color(T["bg_sidebar"], self.mode),
            highlightthickness=0,
            bd=0,
        )
        self._nav_rail.pack(side="left", fill="y", padx=(0, 4))
        self._nav_pill_id = self._nav_rail.create_line(
            3, 10, 3, 32, fill=mode_color(T["accent"], self.mode), width=3, capstyle=tk.ROUND
        )
        nav_btns = ctk.CTkFrame(nav_wrap, fg_color="transparent", height=0)
        nav_btns.pack(side="left", fill="both", expand=True)
        for key, label, _ico in self.TAB_DEFS:
            btn = ctk.CTkButton(
                nav_btns,
                text=f"  {label}",
                command=lambda k=key: self.switch_tab(k),
                height=38,
                corner_radius=R_TILE,
                anchor="w",
                font=self.f_body_b,
                compound="left",
                fg_color="transparent",
                hover_color=T["bg_hover"],
                text_color=T["text_secondary"],
            )
            btn.pack(fill="x", pady=2)
            self.nav_buttons[key] = btn

        ctk.CTkFrame(sidebar, fg_color="transparent", height=0).pack(fill="both", expand=True)

        # Content stack
        self.content_area = ctk.CTkFrame(self.root, fg_color=T["bg_app"], corner_radius=0)
        self.content_area.grid(row=0, column=2, sticky="nsew")
        self.content_area.rowconfigure(0, weight=1)
        self.content_area.columnconfigure(0, weight=1)

        self.tab_frames["scan"] = self._build_scan_tab(self.content_area)
        self.tab_frames["scan"].grid(row=0, column=0, sticky="nsew")
        self._built_tabs.add("scan")

        # Status Bar
        status_wrap = ctk.CTkFrame(self.root, fg_color=T["bg_card"], corner_radius=0, height=36)
        status_wrap.grid(row=1, column=2, sticky="ew")
        status_wrap.pack_propagate(False)
        ctk.CTkFrame(status_wrap, height=1, fg_color=T["border"], corner_radius=0).pack(fill="x", side="top")
        sb = ctk.CTkFrame(status_wrap, fg_color=T["bg_card"], corner_radius=0, height=0)
        sb.pack(fill="both", expand=True)
        self.lbl_toast = _pad_label(
            ctk.CTkLabel(sb, text="Sẵn sàng.", font=self.f_sm, text_color=T["text_muted"], fg_color=T["bg_card"], height=0),
            3,
        )
        self.lbl_toast.pack(side="left", padx=PAD, pady=4)

    def _update_nav_styles(self, snap_pill: bool = True, keys: tuple[str, ...] | None = None) -> None:
        target_keys = set(keys) if keys is not None else None
        for key, _label, icon_name in self.TAB_DEFS:
            if target_keys is not None and key not in target_keys:
                continue
            btn = self.nav_buttons[key]
            active = key == self.active_tab
            ic = self.icons.get(
                icon_name,
                "#4338CA" if active else "#6B7280",
                "#A5B4FC" if active else "#8B949E",
                16,
            )
            btn.configure(
                image=ic,
                fg_color=T["accent_soft"] if active else "transparent",
                hover_color=T["accent_soft"] if active else T["bg_hover"],
                text_color=T["accent_text"] if active else T["text_secondary"],
            )
        if snap_pill and self._tab_anim_job is None:
            self._snap_nav_pill()

    def _nav_pill_y(self, tab_key: str) -> float:
        btn = self.nav_buttons.get(tab_key)
        if btn is not None and btn.winfo_height() > 1:
            return btn.winfo_y() + (btn.winfo_height() - 22) / 2
        idx = next((i for i, (k, _l, _ic) in enumerate(self.TAB_DEFS) if k == tab_key), 0)
        return idx * 42 + 10

    def _snap_nav_pill(self) -> None:
        if self._closing:
            return
        self._nav_rail.configure(bg=mode_color(T["bg_sidebar"], self.mode))
        self._nav_rail.itemconfigure(self._nav_pill_id, fill=mode_color(T["accent"], self.mode))
        y = self._nav_pill_y(self.active_tab)
        self._nav_rail.coords(self._nav_pill_id, 3, y, 3, y + 22)

    def _apply_toast_direct(self, message: str, color_token: Any) -> None:
        self._toast_color_token = color_token
        try:
            self.lbl_toast._label.configure(text=message, fg=mode_color(color_token, self.mode))
        except (AttributeError, tk.TclError):
            self.lbl_toast.configure(text=message, text_color=color_token)

    def _show_toast(self, message: str, level: str = "info") -> None:
        colors: dict[str, Any] = {
            "ok": T["success"],
            "warn": T["warn_text"],
            "err": T["danger"],
            "info": T["text_muted"],
        }
        self._apply_toast_direct(message, colors.get(level, T["text_muted"]))
        if self._toast_job is not None:
            try:
                self.root.after_cancel(self._toast_job)
            except tk.TclError:
                pass
        self._toast_job = self.root.after(4500, lambda: self._apply_toast_direct("Sẵn sàng.", T["text_muted"]))

    def _ensure_tab_built(self, tab_key: str, run_refresh: bool = True) -> None:
        if tab_key in self._built_tabs:
            return
        builders = {
            "history": self._build_history_tab,
            "config": self._build_config_tab,
            "ports": self._build_ports_tab,
            "diagnostics": self._build_diagnostics_tab,
            "about": self._build_about_tab,
        }
        builder = builders.get(tab_key)
        if builder is None:
            return
        frame = builder(self.content_area)
        frame.grid(row=0, column=0, sticky="nsew")
        self.tab_frames[tab_key] = frame
        self._built_tabs.add(tab_key)
        if not run_refresh:
            return
        if tab_key == "config":
            self._refresh_config_ui()
        elif tab_key == "ports":
            self._refresh_ports_ui()
        elif tab_key == "history":
            self._refresh_history_ui()
        elif tab_key == "diagnostics":
            self._run_diagnostics()
        self._tabs_initialized.add(tab_key)

    def _prewarm_tabs(self, pending: tuple[str, ...] = ("history", "config", "ports", "diagnostics", "about")) -> None:
        self._prewarm_job = None
        if self._closing or not pending:
            return
        key = pending[0]
        if key not in self._built_tabs:
            self._ensure_tab_built(key, run_refresh=False)
            self.tab_frames[self.active_tab].tkraise()
            if self._welcome is not None and not self._welcome._destroyed:
                self._welcome.lift()
        if pending[1:]:
            self._prewarm_job = self.root.after(180, lambda: self._prewarm_tabs(pending[1:]))

    def _on_welcome_done(self) -> None:
        self._welcome = None
        if not self._closing and self._prewarm_job is None:
            self._prewarm_job = self.root.after(250, self._prewarm_tabs)

    def _finish_tab_anim(self) -> None:
        if self._tab_anim_job is not None:
            try:
                self.root.after_cancel(self._tab_anim_job)
            except tk.TclError:
                pass
            self._tab_anim_job = None
        self._snap_nav_pill()
        pending = self._pending_refresh_tab
        self._pending_refresh_tab = None
        if pending is not None and not self._closing:
            if self._tab_refresh_job is not None:
                try:
                    self.root.after_cancel(self._tab_refresh_job)
                except tk.TclError:
                    pass
            self._tab_refresh_job = self.root.after(15, lambda k=pending: self._deferred_refresh_tab(k))

    def _animate_tab_transition(self, y0: float, y1: float, t0: float, duration: float = 0.15) -> None:
        if self._closing:
            return
        u = min(1.0, (time.monotonic() - t0) / duration)
        if u >= 1.0:
            self._finish_tab_anim()
            return
        p = ease_out_cubic(u)

        # Fluent stretch-and-glide indicator bằng canvas coords (0 place, 0 tkraise, 0 repaint content_area!)
        cur_y = y0 + (y1 - y0) * p
        stretch = math.sin(p * math.pi) * min(14.0, abs(y1 - y0) * 0.22)
        top = cur_y - stretch / 2
        bot = top + 22 + stretch
        self._nav_rail.coords(self._nav_pill_id, 3, top, 3, bot)

        self._tab_anim_job = self.root.after(12, lambda: self._animate_tab_transition(y0, y1, t0, duration))

    def _deferred_refresh_tab(self, tab_key: str) -> None:
        self._tab_refresh_job = None
        if self._closing or self.active_tab != tab_key:
            return
        first_open = tab_key not in self._tabs_initialized
        self._tabs_initialized.add(tab_key)
        if tab_key == "history":
            self._refresh_history_ui()
        elif tab_key == "ports":
            self._refresh_ports_ui()
        elif tab_key == "config":
            if first_open:
                self._refresh_config_ui()
            else:
                self._refresh_template_status()
        elif tab_key == "diagnostics":
            if first_open:
                self._run_diagnostics()
            else:
                self._render_error_log()

    def switch_tab(self, tab_key: str, animate: bool = True) -> None:
        valid_keys = {k for k, _lbl, _ico in self.TAB_DEFS}
        if tab_key not in valid_keys:
            return
        prev_tab = self.active_tab
        y0 = self._nav_pill_y(prev_tab)
        already_built = tab_key in self._built_tabs
        self._ensure_tab_built(tab_key)
        self.active_tab = tab_key

        if self._tab_refresh_job is not None:
            try:
                self.root.after_cancel(self._tab_refresh_job)
            except tk.TclError:
                pass
            self._tab_refresh_job = None
        self._pending_refresh_tab = None

        self._finish_tab_anim()
        target = self.tab_frames[tab_key]
        target.tkraise()
        if self._about_hero is not None:
            if tab_key == "about":
                self._about_hero.start(reset_reveal=True)
            else:
                self._about_hero.stop()

        if animate and prev_tab != tab_key and not self._closing:
            self._update_nav_styles(snap_pill=False, keys=(prev_tab, tab_key))
            self._nav_rail.itemconfigure(self._nav_pill_id, fill=mode_color(T["accent"], self.mode))
            if already_built:
                self._pending_refresh_tab = tab_key
            y1 = self._nav_pill_y(tab_key)
            self._animate_tab_transition(y0, y1, time.monotonic(), 0.15)
        else:
            self._update_nav_styles(snap_pill=True, keys=(prev_tab, tab_key) if prev_tab != tab_key else None)
            if already_built and not self._closing:
                self._tab_refresh_job = self.root.after(15, lambda k=tab_key: self._deferred_refresh_tab(k))

    def _on_refresh_active_tab(self) -> None:
        if self.active_tab == "history":
            self._refresh_history_ui(force=True)
            self._show_toast("Đã làm mới lịch sử phiếu.", "info")
        elif self.active_tab == "ports":
            self._refresh_ports_ui()
            self._show_toast("Đã quét lại cổng COM.", "info")
        elif self.active_tab == "diagnostics":
            self._run_diagnostics()
            self._show_toast("Đã chạy lại kiểm tra hệ thống.", "info")
        elif self.active_tab == "config":
            self._refresh_config_ui()
            self._show_toast("Đã làm mới cấu hình.", "info")

    # ------------------------------------------------------------------
    # TAB 1: QUÉT CCCD (2-Column Studio Workspace + Digital CCCD Hero)
    # ------------------------------------------------------------------

    def _build_scan_tab(self, parent: Any) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color=T["bg_app"], corner_radius=0)
        page.columnconfigure(0, weight=56, uniform="ws")
        page.columnconfigure(1, weight=44, uniform="ws")
        page.rowconfigure(2, weight=1)

        # Header row with live scanner pill + Start/Stop + Auto-open Word
        hdr = ctk.CTkFrame(page, fg_color="transparent", height=0)
        hdr.grid(row=0, column=0, columnspan=2, sticky="ew", padx=PAD, pady=(16, 10))
        h_left = ctk.CTkFrame(hdr, fg_color="transparent", height=0)
        h_left.pack(side="left", fill="x", expand=True)
        title_line = ctk.CTkFrame(h_left, fg_color="transparent", height=0)
        title_line.pack(anchor="w")
        ctk.CTkLabel(title_line, text="Quét QR CCCD", font=self.f_title, text_color=T["text"]).pack(side="left", padx=(0, 10))
        self.badge_scanner = StatusBadge(title_line, "Đã dừng", "neutral", self.f_sm_b)
        self.badge_scanner.pack(side="left")
        self.lbl_scanner_msg = ctk.CTkLabel(h_left, text="Chưa bắt đầu lắng nghe.", font=self.f_sm, text_color=T["text_muted"], anchor="w", justify="left", height=0)
        self.lbl_scanner_msg.pack(fill="x", anchor="w", pady=(3, 0))
        _bind_dynamic_wrap(h_left, self.lbl_scanner_msg, pad_x=8, min_w=240)

        h_right = ctk.CTkFrame(hdr, fg_color="transparent", height=0)
        h_right.pack(side="right")
        self.var_cfg_auto_open = tk.BooleanVar(value=True)
        ctk.CTkSwitch(
            h_right,
            text="Tự mở Word",
            variable=self.var_cfg_auto_open,
            command=self._on_quick_auto_open_toggle,
            font=self.f_sm_b,
            text_color=T["text_secondary"],
            progress_color=T["accent"],
        ).pack(side="right", padx=(10, 0))
        self.btn_kill_com2key_scan = self._btn(h_right, "Tắt Com2Key", self._on_kill_com2key, kind="danger", icon="bolt", height=32)
        self.btn_stop_scanner = self._btn(h_right, "Dừng", self._on_stop_scanner, kind="secondary", icon="stop", height=32, width=76)
        self.btn_stop_scanner.pack(side="right", padx=(6, 0))
        self.btn_start_scanner = self._btn(h_right, "Bắt đầu", self._on_start_scanner, kind="primary", icon="play", height=32, width=96)
        self.btn_start_scanner.pack(side="right")

        # Mode Strip Card
        mode_card = self._card(page, pad=10)
        mode_card.grid(row=1, column=0, columnspan=2, sticky="ew", padx=PAD, pady=(0, GAP))
        self.var_scan_mode_label = tk.StringVar(value=SCAN_MODE_LABELS["auto"])
        self.seg_scan_mode = ctk.CTkSegmentedButton(
            mode_card.body,
            values=list(SCAN_MODE_LABELS.values()),
            variable=self.var_scan_mode_label,
            command=self._on_quick_mode_change,
            height=34,
            corner_radius=R_TILE,
            font=self.f_body_b,
            fg_color=T["bg_subtle"],
            selected_color=("#E0E7FF", "#312E81"),
            selected_hover_color=("#C7D2FE", "#3730A3"),
            unselected_color=T["bg_subtle"],
            unselected_hover_color=T["bg_hover"],
            text_color=("#1E1B4B", "#F0F6FC"),
        )
        self.seg_scan_mode.pack(fill="x")
        self.lbl_mode_hint = ctk.CTkLabel(mode_card.body, text=SCAN_MODE_HINTS["auto"], font=self.f_sm, text_color=T["text_muted"], anchor="w", justify="left", height=0)
        self.lbl_mode_hint.pack(fill="x", anchor="w", padx=4, pady=(6, 2))
        _bind_dynamic_wrap(mode_card.body, self.lbl_mode_hint, pad_x=16, min_w=320)

        # Main 2-column workspace
        left_col = ctk.CTkFrame(page, fg_color="transparent", height=0)
        left_col.grid(row=2, column=0, sticky="nsew", padx=(PAD, GAP // 2), pady=(0, PAD))
        left_col.rowconfigure(0, weight=1)
        left_col.columnconfigure(0, weight=1)

        right_col = ctk.CTkFrame(page, fg_color="transparent", height=0)
        right_col.grid(row=2, column=1, sticky="nsew", padx=(GAP // 2, PAD), pady=(0, PAD))
        right_col.rowconfigure(0, weight=5)
        right_col.rowconfigure(1, weight=4, minsize=175)
        right_col.columnconfigure(0, weight=1)

        # LEFT 1: Digital CCCD Identity Hero Card
        hero_card = self._card(left_col, pad=0)
        hero_card.grid(row=0, column=0, sticky="nsew", pady=(0, GAP))
        self._hero_card = hero_card
        hc = hero_card.body

        # Pack action footer FIRST with side="bottom" so it is NEVER clipped on shorter windows
        foot = ctk.CTkFrame(hc, fg_color="transparent", height=0)
        foot.pack(side="bottom", fill="x", padx=14, pady=(8, 12))
        self.btn_open_word = self._btn(foot, "Mở file Word", self._on_open_last_word, kind="primary", icon="doc", height=34)
        self.btn_open_word.pack(side="left", padx=(0, 8))
        self.btn_open_folder = self._btn(foot, "Mở thư mục", self._on_open_last_folder, kind="secondary", icon="folder", height=34)
        self.btn_open_folder.pack(side="left", padx=(0, 8))
        self.btn_reexport = self._btn(foot, "Xuất lại", self._on_reexport_last, kind="secondary", icon="refresh", height=34)
        self.btn_reexport.pack(side="left")
        ctk.CTkFrame(hc, height=1, fg_color=T["border"]).pack(side="bottom", fill="x", padx=14)

        banner = ctk.CTkFrame(hc, fg_color=T["bg_hero"], corner_radius=R_TILE, height=0)
        banner.pack(fill="x", padx=14, pady=(12, 8))
        self.avatar_frame = ctk.CTkFrame(banner, width=44, height=44, corner_radius=12, fg_color=T["accent"])
        self.avatar_frame.pack(side="left", padx=(12, 10), pady=10)
        self.avatar_frame.pack_propagate(False)
        self.lbl_avatar = ctk.CTkLabel(
            self.avatar_frame,
            text="" if self._id_card_icon else "ID",
            image=self._id_card_icon,
            font=self.f_avatar,
            text_color="#FFFFFF",
        )
        self.lbl_avatar.pack(expand=True)

        id_txt = ctk.CTkFrame(banner, fg_color="transparent", height=0)
        id_txt.pack(side="left", fill="x", expand=True, pady=8)
        self.lbl_last_name = ctk.CTkLabel(id_txt, text="Chờ quét thẻ CCCD...", font=self.f_hero, text_color=T["text"], anchor="w")
        self.lbl_last_name.pack(anchor="w")
        self.lbl_last_cccd = ctk.CTkLabel(id_txt, text="—", font=self.f_cccd, text_color=T["accent_text"], anchor="w")
        self.lbl_last_cccd.pack(anchor="w", pady=(1, 0))

        self.btn_copy_cccd = self._btn(banner, "Copy", self._on_copy_last_cccd, kind="secondary", icon="copy", height=30, width=76)
        self.btn_copy_cccd.pack(side="right", padx=12)

        # 2x3 Info Tiles (compact padding so all tiles + footer fit with breathing room)
        tiles_grid = ctk.CTkFrame(hc, fg_color="transparent", height=0)
        tiles_grid.pack(fill="x", padx=14)
        tiles_grid.columnconfigure((0, 1, 2), weight=1, uniform="tile")

        self._last_field_vars: dict[str, tk.StringVar] = {}
        tile_specs = [
            (0, 0, "ngay_sinh", "NGÀY SINH"),
            (0, 1, "gioi_tinh_dx", "GIỚI TÍNH"),
            (0, 2, "so_cmnd_cu", "CMND CŨ"),
            (1, 0, "ngay_cap", "NGÀY CẤP"),
            (1, 1, "ngay_het_han", "HẾT HẠN"),
            (1, 2, "meta", "NGUỒN / LÚC"),
        ]
        for r, c, key, caption in tile_specs:
            tile = ctk.CTkFrame(tiles_grid, fg_color=T["bg_tile"], corner_radius=R_TILE, height=0)
            tile.grid(row=r, column=c, sticky="ew", padx=(0 if c == 0 else 4, 4 if c < 2 else 0), pady=3)
            ctk.CTkLabel(tile, text=caption, font=self.f_xs, text_color=T["text_muted"], anchor="w", height=0).pack(anchor="w", padx=10, pady=(6, 1))
            var = tk.StringVar(value="—")
            self._last_field_vars[key] = var
            _pad_label(ctk.CTkLabel(tile, textvariable=var, font=self.f_sm_b, text_color=T["text"], anchor="w", height=0), 2).pack(anchor="w", padx=10, pady=(0, 7))

        # Full-width Address & Word File tiles
        for key, caption in (("dia_chi", "ĐỊA CHỈ THƯỜNG TRÚ"), ("file_name", "FILE WORD ĐÃ XUẤT")):
            tile = ctk.CTkFrame(hc, fg_color=T["bg_tile"], corner_radius=R_TILE, height=0)
            tile.pack(fill="x", padx=14, pady=3)
            ctk.CTkLabel(tile, text=caption, font=self.f_xs, text_color=T["text_muted"], anchor="w", height=0).pack(anchor="w", padx=10, pady=(6, 1))
            var = tk.StringVar(value="—")
            self._last_field_vars[key] = var
            val_lbl = ctk.CTkLabel(tile, textvariable=var, font=self.f_sm_b, text_color=T["text"], anchor="w", justify="left", height=0)
            val_lbl.pack(fill="x", anchor="w", padx=10, pady=(0, 7))
            _bind_dynamic_wrap(tile, val_lbl, pad_x=24, min_w=220)

        # LEFT 2: Quick Test QR Card
        test_card = self._card(left_col, pad=12)
        test_card.grid(row=1, column=0, sticky="ew")
        ctk.CTkLabel(test_card.body, text="Test nhanh chuỗi QR CCCD", font=self.f_sm_b, text_color=T["text_secondary"]).pack(anchor="w", pady=(0, 6))
        tr = ctk.CTkFrame(test_card.body, fg_color="transparent", height=0)
        tr.pack(fill="x")
        self.var_manual_qr = tk.StringVar()
        ent = ctk.CTkEntry(
            tr,
            textvariable=self.var_manual_qr,
            placeholder_text="Dán chuỗi QR (ít nhất 7 trường ngăn bởi '|') rồi nhấn Enter...",
            height=34,
            corner_radius=R_BTN,
            font=self.f_body,
            fg_color=T["bg_input"],
            border_color=T["border_strong"],
            text_color=T["text"],
        )
        ent.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ent.bind("<Return>", lambda _e: self._on_manual_scan())
        self._btn(tr, "Xuất", self._on_manual_scan, kind="primary", height=34, width=68).pack(side="left", padx=(0, 4))
        self._btn(tr, "Mẫu", self._on_fill_sample_qr, kind="secondary", height=34, width=58).pack(side="left", padx=(0, 4))
        self._btn(tr, "Xóa", lambda: self.var_manual_qr.set(""), kind="secondary", height=34, width=50).pack(side="left")

        # RIGHT 1: Camera Preview Card (decoder đặt dưới tiêu đề để không bao giờ đè lên nút)
        cam_card = self._card(right_col, title="Camera quét thử", font_title=self.f_card, has_header_right=True, pad=14)
        cam_card.grid(row=0, column=0, sticky="nsew", pady=(0, GAP))
        self.btn_stop_cam = self._btn(cam_card.header_right, "Tắt", self._on_stop_camera, kind="secondary", icon="stop", height=28, width=64)
        self.btn_stop_cam.pack(side="right", padx=(6, 0))
        self.btn_start_cam = self._btn(cam_card.header_right, "Bật", self._on_start_camera, kind="primary", icon="camera", height=28, width=68)
        self.btn_start_cam.pack(side="right")

        self.lbl_cam_decoder = _pad_label(
            ctk.CTkLabel(cam_card.body, text="--", font=self.f_xs, text_color=T["text_muted"], anchor="w", height=0),
            2,
        )
        self.lbl_cam_decoder.pack(anchor="w", pady=(0, 6))

        cam_box = ctk.CTkFrame(cam_card.body, fg_color=T["bg_tile"], corner_radius=R_TILE, border_width=1, border_color=T["border"], height=180)
        cam_box.pack(fill="both", expand=True)
        cam_box.pack_propagate(False)
        self.lbl_cam_view = ctk.CTkLabel(
            cam_box,
            text="Camera đang tắt\nNhấn 'Bật' để quét thử QR CCCD",
            font=self.f_body,
            text_color=T["text_muted"],
            justify="center",
        )
        self.lbl_cam_view.pack(fill="both", expand=True)

        # RIGHT 2: Live Activity Feed Card (rộng, cuộn mượt)
        log_card = self._card(right_col, title="Nhật ký hoạt động", font_title=self.f_card, has_header_right=True, pad=12)
        log_card.grid(row=1, column=0, sticky="nsew")
        self._btn(log_card.header_right, "Xóa", self._on_clear_activity_logs, kind="secondary", icon="trash", height=26, width=64).pack(side="right")
        self.txt_logs = ctk.CTkTextbox(
            log_card.body,
            height=130,
            corner_radius=R_TILE,
            border_width=1,
            border_color=T["border"],
            fg_color=T["bg_tile"],
            text_color=T["text"],
            font=self.f_mono,
            wrap="word",
        )
        self.txt_logs.pack(fill="both", expand=True)
        self.txt_logs.configure(state="disabled")
        self._apply_log_tag_colors()

        return page

    # ------------------------------------------------------------------
    # TAB 2: LỊCH SỬ PHIẾU
    # ------------------------------------------------------------------

    def _build_history_tab(self, parent: Any) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color=T["bg_app"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(2, weight=1)

        hdr = ctk.CTkFrame(page, fg_color="transparent", height=0)
        hdr.grid(row=0, column=0, sticky="ew", padx=PAD, pady=(16, 12))
        ctk.CTkLabel(hdr, text="Lịch sử phiếu đã xuất", font=self.f_title, text_color=T["text"]).pack(side="left")
        self.badge_history_count = StatusBadge(hdr, "0 dòng", "neutral", self.f_sm_b)
        self.badge_history_count.pack(side="left", padx=(10, 0))

        tb_card = self._card(page, pad=10)
        tb_card.grid(row=1, column=0, sticky="ew", padx=PAD, pady=(0, GAP))
        self.var_history_search = tk.StringVar()
        self.var_history_search.trace_add("write", lambda *_: self._filter_history_tree())
        ctk.CTkEntry(
            tb_card.body,
            textvariable=self.var_history_search,
            placeholder_text="Tìm theo họ tên hoặc số CCCD...",
            height=34,
            corner_radius=R_BTN,
            font=self.f_body,
            fg_color=T["bg_input"],
            border_color=T["border_strong"],
            text_color=T["text"],
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))
        self._btn(tb_card.body, "Làm mới", self._refresh_history_ui, icon="refresh", height=34).pack(side="left", padx=(0, 6))
        self._btn(tb_card.body, "Thư mục", self._on_open_output_dir, icon="folder", height=34).pack(side="left", padx=(0, 6))
        self._btn(tb_card.body, "Mở Excel (CSV)", self._on_open_csv_log, kind="primary", icon="doc", height=34).pack(side="left")

        table_card = self._card(page, pad=12)
        table_card.grid(row=2, column=0, sticky="nsew", padx=PAD, pady=(0, PAD))
        self.tbl_history = StyledTable(
            table_card.body,
            columns=[
                ("thoi_gian_quet", "Thời gian quét", 155, "w"),
                ("so_cccd", "Số CCCD", 130, "w"),
                ("ho_ten", "Họ và tên", 220, "w"),
                ("ngay_sinh", "Ngày sinh", 100, "w"),
                ("gioi_tinh", "Giới tính", 80, "center"),
                ("file_hop_dong", "File Word", 280, "w"),
            ],
            font_family=self.f,
            style_name="History.Treeview",
            mode=self.mode,
        )
        self.tbl_history.pack(fill="both", expand=True)
        self.tbl_history.tree.bind("<Double-1>", lambda _e: self._on_history_open_word())
        self.tables.append(self.tbl_history)

        act = ctk.CTkFrame(table_card.body, fg_color="transparent", height=0)
        act.pack(fill="x", pady=(10, 0))
        self._btn(act, "Mở Word", self._on_history_open_word, kind="primary", icon="doc", height=32).pack(side="left", padx=(0, 6))
        self._btn(act, "Thư mục", self._on_history_open_folder, icon="folder", height=32).pack(side="left", padx=(0, 6))
        self._btn(act, "Copy CCCD", self._on_history_copy_cccd, icon="copy", height=32).pack(side="left", padx=(0, 6))
        self._btn(act, "Xuất lại", self._on_history_reexport, icon="refresh", height=32).pack(side="left")
        self._btn(act, "Xóa tất cả", self._on_history_clear_all, kind="danger", icon="trash", height=32).pack(side="right")
        self._btn(act, "Xóa phiếu", self._on_history_delete_selected, kind="danger_outline", icon="trash", height=32).pack(side="right", padx=(0, 6))
        return page

    # ------------------------------------------------------------------
    # TAB 3: CẤU HÌNH
    # ------------------------------------------------------------------

    def _build_config_tab(self, parent: Any) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color=T["bg_app"], corner_radius=0)
        page.columnconfigure((0, 1), weight=1, uniform="cfg")
        page.rowconfigure(1, weight=1)

        hdr = ctk.CTkFrame(page, fg_color="transparent", height=0)
        hdr.grid(row=0, column=0, columnspan=2, sticky="ew", padx=PAD, pady=(16, 12))
        ctk.CTkLabel(hdr, text="Cấu hình ứng dụng", font=self.f_title, text_color=T["text"]).pack(anchor="w")
        ctk.CTkLabel(hdr, text=f"Lưu nguyên tử vào {CONFIG_FILE}. Đổi cổng COM / baud sẽ tự kết nối lại.", font=self.f_sub, text_color=T["text_muted"]).pack(anchor="w", pady=(2, 0))

        form_card = self._card(page, title="Thiết lập chung", font_title=self.f_card, pad=14)
        form_card.grid(row=1, column=0, sticky="nsew", padx=(PAD, GAP // 2), pady=(0, PAD))
        scroll = ctk.CTkScrollableFrame(form_card.body, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        self._cfg_form_card = form_card
        self._cfg_scroll = scroll

        self.var_cfg_port = tk.StringVar(value=AUTO_PORT_LABEL)
        self.var_cfg_baud = tk.StringVar(value=str(BAUD_RATE))
        self.var_cfg_template = tk.StringVar(value=TEMPLATE_FILE)
        self.var_cfg_output = tk.StringVar(value=OUTPUT_DIR_NAME)
        self.var_cfg_debounce = tk.StringVar(value=str(DEBOUNCE_SECONDS))
        self.var_cfg_web_keywords = tk.StringVar(value="tiva, tivacloud")
        self.var_cfg_driver_url = tk.StringVar(value="")
        self.var_cfg_forward = tk.BooleanVar(value=True)
        self.var_cfg_enter = tk.BooleanVar(value=True)
        self.var_cfg_autostart = tk.BooleanVar(value=True)
        self.var_cfg_sound = tk.BooleanVar(value=True)
        self.var_cfg_welcome = tk.BooleanVar(value=True)

        combo_kw: dict[str, Any] = {
            "height": 34,
            "corner_radius": R_BTN,
            "font": self.f_body,
            "fg_color": T["bg_input"],
            "border_color": T["border_strong"],
            "text_color": T["text"],
            "button_color": T["border_strong"],
            "button_hover_color": T["accent"],
            "dropdown_fg_color": T["bg_card"],
            "dropdown_hover_color": T["bg_subtle"],
            "dropdown_text_color": T["text"],
        }

        def section(lbl: str, first: bool = False) -> None:
            ctk.CTkLabel(scroll, text=lbl, font=self.f_xs, text_color=T["accent_text"]).pack(anchor="w", pady=(0 if first else 14, 4))

        def field(lbl: str) -> None:
            ctk.CTkLabel(scroll, text=lbl, font=self.f_sm_b, text_color=T["text_secondary"]).pack(anchor="w", pady=(6, 2))

        section("MÁY QUÉT & CỔNG COM", first=True)
        field("Cổng COM")
        self.cmb_cfg_port = ctk.CTkComboBox(scroll, variable=self.var_cfg_port, values=[AUTO_PORT_LABEL], state="readonly", **combo_kw)
        self.cmb_cfg_port.pack(fill="x")
        field("Baud rate")
        self.cmb_cfg_baud = ctk.CTkComboBox(scroll, variable=self.var_cfg_baud, values=BAUD_RATE_CHOICES, **combo_kw)
        self.cmb_cfg_baud.pack(fill="x")

        section("FILE MẪU & LƯU TRỮ")
        field("File mẫu Word (.DOCX)")
        tr = ctk.CTkFrame(scroll, fg_color="transparent", height=0)
        tr.pack(fill="x")
        self.cmb_cfg_template = ctk.CTkComboBox(tr, variable=self.var_cfg_template, values=[TEMPLATE_FILE], command=lambda _v: self._refresh_template_status(), **combo_kw)
        self.cmb_cfg_template.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self._btn(tr, "Chọn file DOCX", self._on_choose_template_file, height=34, width=116).pack(side="right")
        self.lbl_tpl_status = ctk.CTkLabel(scroll, text="Đang kiểm tra...", font=self.f_sm, text_color=T["text_muted"], justify="left", anchor="w", height=0)
        self.lbl_tpl_status.pack(fill="x", anchor="w", pady=(4, 0))
        _bind_dynamic_wrap(scroll, self.lbl_tpl_status, pad_x=24, min_w=240)

        field("Thư mục lưu phiếu (output)")
        orr = ctk.CTkFrame(scroll, fg_color="transparent", height=0)
        orr.pack(fill="x")
        ctk.CTkEntry(orr, textvariable=self.var_cfg_output, height=34, corner_radius=R_BTN, font=self.f_body, fg_color=T["bg_input"], border_color=T["border_strong"], text_color=T["text"]).pack(side="left", fill="x", expand=True, padx=(0, 6))
        self._btn(orr, "Chọn...", self._on_choose_output_dir, height=34, width=78).pack(side="right")

        section("TỰ ĐỘNG HÓA & TIVACLOUD")
        field("Chống quét đúp (giây)")
        ctk.CTkEntry(scroll, textvariable=self.var_cfg_debounce, width=120, height=34, corner_radius=R_BTN, font=self.f_body, fg_color=T["bg_input"], border_color=T["border_strong"], text_color=T["text"]).pack(anchor="w")
        field("Từ khóa cửa sổ Web/TivaCloud (chế độ Tự động)")
        ctk.CTkEntry(scroll, textvariable=self.var_cfg_web_keywords, placeholder_text="tiva, tivacloud", height=34, corner_radius=R_BTN, font=self.f_body, fg_color=T["bg_input"], border_color=T["border_strong"], text_color=T["text"]).pack(fill="x")
        field("Link tải Driver Zebra trực tiếp (tùy chọn, hỗ trợ .exe/.msi/.zip)")
        ctk.CTkEntry(scroll, textvariable=self.var_cfg_driver_url, placeholder_text="https://.../Zebra_CoreScanner_Driver.zip", height=34, corner_radius=R_BTN, font=self.f_body, fg_color=T["bg_input"], border_color=T["border_strong"], text_color=T["text"]).pack(fill="x")

        for text, var in (
            ("Tự mở file Word sau khi xuất phiếu", self.var_cfg_auto_open),
            ("Cho phép gõ chuyển tiếp Com2Key (Windows)", self.var_cfg_forward),
            ("Nhấn Enter sau khi gõ chuyển tiếp", self.var_cfg_enter),
            ("Tự bật lắng nghe máy quét khi mở app", self.var_cfg_autostart),
            ("Phát âm báo khi quét thành công", self.var_cfg_sound),
            ("Hiện màn hình chào (Welcome) khi khởi động", self.var_cfg_welcome),
        ):
            ctk.CTkSwitch(scroll, text=text, variable=var, font=self.f_body, text_color=T["text"], progress_color=T["accent"]).pack(anchor="w", pady=5)

        cfg_btns = ctk.CTkFrame(form_card.body, fg_color="transparent", height=0)
        cfg_btns.pack(fill="x", pady=(10, 0))
        self._btn(cfg_btns, "Lưu cấu hình", self._on_save_config, kind="primary", height=36).pack(side="left", padx=(0, 8))
        self._btn(cfg_btns, "Khôi phục mặc định", self._on_reset_config, height=36).pack(side="left")

        kw_card = self._card(page, title="13 từ khóa mẫu Word", subtitle="Nhấp đúp hoặc chọn dòng để copy nhanh.", font_title=self.f_card, font_sub=self.f_sm, pad=14)
        kw_card.grid(row=1, column=1, sticky="nsew", padx=(GAP // 2, PAD), pady=(0, PAD))
        self.tbl_keywords = StyledTable(
            kw_card.body,
            columns=[("kw", "Từ khóa", 110, "w"), ("desc", "Mô tả", 170, "w"), ("ex", "Ví dụ", 110, "w")],
            font_family=self.f,
            style_name="Keywords.Treeview",
            mode=self.mode,
            fit_width=True,
        )
        for idx, (kw, desc, ex) in enumerate(TEMPLATE_KEYWORDS):
            self.tbl_keywords.tree.insert("", "end", values=(kw, desc, ex), tags=("even" if idx % 2 == 0 else "odd",))
        self.tbl_keywords.pack(fill="both", expand=True)
        self.tbl_keywords.tree.bind("<Double-1>", lambda _e: self._on_copy_keyword())
        self.tables.append(self.tbl_keywords)
        self._btn(kw_card.body, "Copy từ khóa đang chọn", self._on_copy_keyword, kind="primary", icon="copy", height=34).pack(anchor="w", pady=(10, 0))
        return page

    # ------------------------------------------------------------------
    # TAB 4: CỔNG COM & DRIVER (3 Metric Cards + Alert Banner)
    # ------------------------------------------------------------------

    def _build_ports_tab(self, parent: Any) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color=T["bg_app"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(3, weight=1)

        hdr = ctk.CTkFrame(page, fg_color="transparent", height=0)
        hdr.grid(row=0, column=0, sticky="ew", padx=PAD, pady=(16, 12))
        ctk.CTkLabel(hdr, text="Cổng COM & Zebra Driver", font=self.f_title, text_color=T["text"]).pack(anchor="w")
        ctk.CTkLabel(hdr, text="Kiểm tra cổng Serial/USB CDC, xung đột Zebra Com2Key và cài đặt driver.", font=self.f_sub, text_color=T["text_muted"]).pack(anchor="w", pady=(2, 0))

        metrics = ctk.CTkFrame(page, fg_color="transparent", height=0)
        metrics.grid(row=1, column=0, sticky="ew", padx=PAD, pady=(0, GAP))
        metrics.columnconfigure((0, 1, 2), weight=1, uniform="pm")

        def mcard(col: int, caption: str) -> tuple[SectionCard, ctk.CTkLabel]:
            c = self._card(metrics, pad=14)
            c.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 6, 6 if col < 2 else 0))
            ctk.CTkLabel(c.body, text=caption, font=self.f_xs, text_color=T["text_muted"], anchor="w").pack(anchor="w")
            val = ctk.CTkLabel(c.body, text="--", font=self.f_card, text_color=T["text"], anchor="w")
            val.pack(anchor="w", pady=(4, 0))
            return c, val

        _, self.lbl_ports_os = mcard(0, "HỆ ĐIỀU HÀNH")
        _, self.lbl_ports_driver = mcard(1, "ZEBRA USB CDC DRIVER")
        _, self.lbl_ports_zebra = mcard(2, "CỔNG ZEBRA NHẬN DIỆN")

        bar_card = self._card(page, pad=12)
        bar_card.grid(row=2, column=0, sticky="ew", padx=PAD, pady=(0, GAP))
        self.lbl_ports_warn = ctk.CTkLabel(bar_card.body, text="", font=self.f_sm_b, text_color=T["warn_text"], justify="left", anchor="w", height=0)
        self.lbl_ports_warn.pack(fill="x", anchor="w", pady=(0, 8))
        _bind_dynamic_wrap(bar_card.body, self.lbl_ports_warn, pad_x=16, min_w=320)
        p_btns = ctk.CTkFrame(bar_card.body, fg_color="transparent", height=0)
        p_btns.pack(fill="x")
        self._btn(p_btns, "Quét lại cổng COM", self._refresh_ports_ui, kind="primary", icon="refresh", height=34).pack(side="left", padx=(0, 8))
        self.btn_install_driver = self._btn(p_btns, "Cài Driver Zebra (Windows)", self._on_install_driver, height=34)
        self.btn_install_driver.pack(side="left", padx=(0, 8))
        if not is_windows():
            self.btn_install_driver.configure(state="disabled")
        self._btn(p_btns, "Trang tải Driver", lambda: webbrowser.open(ZEBRA_DRIVER_PAGE_URL), height=34).pack(side="left", padx=(0, 8))
        self.btn_kill_com2key_ports = self._btn(p_btns, "Tắt Zebra Com2Key", self._on_kill_com2key, kind="danger", icon="bolt", height=34)
        self.btn_kill_com2key_ports.configure(state="disabled")
        self.btn_kill_com2key_ports.pack(side="left", padx=(0, 8))
        self._btn(p_btns, "Mở mã vạch USB CDC Host", self._on_open_barcode, icon="scan", height=34).pack(side="left")

        list_card = self._card(page, title="Danh sách cổng COM / Serial", font_title=self.f_card, pad=12)
        list_card.grid(row=3, column=0, sticky="nsew", padx=PAD, pady=(0, PAD))
        self.tbl_ports = StyledTable(
            list_card.body,
            columns=[("device", "Cổng", 210, "w"), ("vid", "VID", 95, "center"), ("pid", "PID", 95, "center"), ("description", "Mô tả", 410, "w"), ("is_zebra", "Zebra?", 85, "center")],
            font_family=self.f,
            style_name="Ports.Treeview",
            mode=self.mode,
        )
        self.tbl_ports.pack(fill="both", expand=True)
        self.tables.append(self.tbl_ports)
        return page

    # ------------------------------------------------------------------
    # TAB 5: KIỂM TRA & LỖI
    # ------------------------------------------------------------------

    def _build_diagnostics_tab(self, parent: Any) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color=T["bg_app"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(1, weight=2)
        page.rowconfigure(2, weight=2)

        hdr = ctk.CTkFrame(page, fg_color="transparent", height=0)
        hdr.grid(row=0, column=0, sticky="ew", padx=PAD, pady=(16, 12))
        ctk.CTkLabel(hdr, text="Kiểm tra hệ thống & Bắt lỗi", font=self.f_title, text_color=T["text"]).pack(anchor="w")
        ctk.CTkLabel(hdr, text="Rà soát thư viện, file mẫu, quyền ghi và theo dõi toàn bộ traceback lỗi.", font=self.f_sub, text_color=T["text_muted"]).pack(anchor="w", pady=(2, 0))

        ck_card = self._card(page, title="Self-Check môi trường", font_title=self.f_card, has_header_right=True, pad=12)
        ck_card.grid(row=1, column=0, sticky="nsew", padx=PAD, pady=(0, GAP))
        self.badge_diag_summary = StatusBadge(ck_card.header_right, "Chưa kiểm tra", "neutral", self.f_sm_b)
        self.badge_diag_summary.pack(side="right", padx=(8, 0))
        self._btn(ck_card.header_right, "Chạy lại", self._run_diagnostics, kind="primary", icon="refresh", height=28).pack(side="right")
        self.tbl_checks = StyledTable(
            ck_card.body,
            columns=[("status", "Trạng thái", 95, "center"), ("item", "Hạng mục", 230, "w"), ("detail", "Chi tiết", 530, "w")],
            font_family=self.f,
            style_name="Checks.Treeview",
            mode=self.mode,
        )
        self.tbl_checks.pack(fill="both", expand=True)
        self.tables.append(self.tbl_checks)

        err_card = self._card(page, title="Console lỗi & Traceback", font_title=self.f_card, has_header_right=True, pad=12)
        err_card.grid(row=2, column=0, sticky="nsew", padx=PAD, pady=(0, PAD))
        self.badge_err_count = StatusBadge(err_card.header_right, "0 lỗi", "success", self.f_sm_b)
        self.badge_err_count.pack(side="right", padx=(8, 0))
        self._btn(err_card.header_right, "Xóa log", self._on_clear_errors, icon="trash", height=28).pack(side="right", padx=(6, 0))
        self._btn(err_card.header_right, "Copy log", self._on_copy_error_log, icon="copy", height=28).pack(side="right")
        self.txt_errors = ctk.CTkTextbox(err_card.body, corner_radius=R_TILE, border_width=1, border_color=T["border"], fg_color=T["console_bg"], text_color=T["console_fg"], font=self.f_mono, wrap="word")
        self.txt_errors.pack(fill="both", expand=True)
        self.txt_errors.configure(state="disabled")
        return page

    # ------------------------------------------------------------------
    # TAB 6: GIỚI THIỆU (Animated Hero + Features + Quick Actions)
    # ------------------------------------------------------------------

    def _replay_welcome(self) -> None:
        if self._welcome is not None and not self._welcome._destroyed:
            return
        self._welcome = WelcomeOverlay(self.root, self.f, on_done=self._on_welcome_done)

    def _build_about_tab(self, parent: Any) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color=T["bg_app"], corner_radius=0)
        page.columnconfigure((0, 1), weight=1, uniform="ab")
        page.rowconfigure(1, weight=1)

        self._about_hero = AboutHeroCanvas(page, self.f, mode=self.mode)
        self._about_hero.grid(row=0, column=0, columnspan=2, sticky="ew", padx=PAD, pady=(16, GAP))

        feat_card = self._card(page, title="Tính năng chính", subtitle="Tối ưu cho quầy giao dịch dùng máy quét Zebra DS9308 & Windows.", font_title=self.f_card, font_sub=self.f_sm, pad=16)
        feat_card.grid(row=1, column=0, sticky="nsew", padx=(PAD, GAP // 2), pady=(0, PAD))
        features = (
            ("Zebra DS9308 USB CDC", "Tự động dò cổng COM, kết nối lại tức thì và chạy Com2Key nội bộ thay thế tiện ích rời."),
            ("Tự động nhận diện TivaCloud", "Đang ở tab TivaCloud sẽ gõ chuyển tiếp sang Web; cửa sổ khác tự động xuất phiếu Word."),
            ("Camera quét QR mật độ cao", "Pipeline zxing-cpp + CLAHE + cắt phóng 2× INTER_CUBIC giúp đọc tốt thẻ CCCD bóng lóa."),
            ("Chống xung đột & lưu cấu hình", "Phát hiện Com2Key đang chiếm cổng, hỗ trợ giải nén/tải driver Zebra và giữ nguyên cài đặt."),
        )
        for title, desc in features:
            tile = ctk.CTkFrame(feat_card.body, fg_color=T["bg_tile"], corner_radius=R_TILE, height=0)
            tile.pack(fill="x", pady=(0, 8))
            _pad_label(ctk.CTkLabel(tile, text=title, font=self.f_body_b, text_color=T["accent_text"], anchor="w", height=0), 2).pack(anchor="w", padx=12, pady=(8, 1))
            dl = ctk.CTkLabel(tile, text=desc, font=self.f_sm, text_color=T["text_secondary"], anchor="w", justify="left", height=0)
            dl.pack(fill="x", anchor="w", padx=12, pady=(0, 8))
            _bind_dynamic_wrap(tile, dl, pad_x=28, min_w=220)

        info_card = self._card(page, title="Thông tin & Tiện ích", subtitle="Môi trường chạy hiện tại, phím tắt nhanh và lối tắt mở lại Welcome.", font_title=self.f_card, font_sub=self.f_sm, pad=16)
        info_card.grid(row=1, column=1, sticky="nsew", padx=(GAP // 2, PAD), pady=(0, PAD))
        mod_key = "⌘" if sys.platform == "darwin" else "Ctrl"
        info_rows = (
            ("HỆ ĐIỀU HÀNH", f"{platform.system()} {platform.release()} ({sys.platform})"),
            ("MÔI TRƯỜNG RUNTIME", f"Python {platform.python_version()}  •  Tk {self.root.tk.call('info', 'patchlevel')}  •  CTk {ctk.__version__}"),
            ("PHÍM TẮT NHANH", f"{mod_key}+1..6 chuyển tab   •   F5 làm mới tab hiện tại"),
            ("THƯ MỤC ỨNG DỤNG", str(self.state.app_dir)),
        )
        for cap, val in info_rows:
            tile = ctk.CTkFrame(info_card.body, fg_color=T["bg_tile"], corner_radius=R_TILE, height=0)
            tile.pack(fill="x", pady=(0, 8))
            _pad_label(ctk.CTkLabel(tile, text=cap, font=self.f_xs, text_color=T["text_muted"], anchor="w", height=0), 1).pack(anchor="w", padx=12, pady=(7, 0))
            vl = ctk.CTkLabel(tile, text=val, font=self.f_sm_b, text_color=T["text"], anchor="w", justify="left", height=0)
            vl.pack(fill="x", anchor="w", padx=12, pady=(0, 8))
            _bind_dynamic_wrap(tile, vl, pad_x=28, min_w=220)

        btns = ctk.CTkFrame(info_card.body, fg_color="transparent", height=0)
        btns.pack(fill="x", pady=(8, 0))
        self._btn(btns, "Xem lại Welcome", self._replay_welcome, kind="primary", icon="play", height=36).pack(side="left", padx=(0, 8))
        self._btn(btns, "Mở thư mục ứng dụng", lambda: open_file_default(self.state.app_dir), icon="folder", height=36).pack(side="left")
        return page

    # ------------------------------------------------------------------
    # Handlers: Scanner, Quick Controls, Manual QR & Camera
    # ------------------------------------------------------------------

    def _set_last_scan_buttons_enabled(self, enabled: bool) -> None:
        st = "normal" if enabled else "disabled"
        for btn in (self.btn_copy_cccd, self.btn_open_word, self.btn_open_folder, self.btn_reexport):
            btn.configure(state=st)

    def _on_clear_activity_logs(self) -> None:
        self.state.clear_logs()
        self._last_log_sig = ()
        self.txt_logs.configure(state="normal")
        self.txt_logs.delete("1.0", "end")
        self.txt_logs.configure(state="disabled")
        self._show_toast("Đã xóa nhật ký hoạt động.", "info")

    def _on_quick_mode_change(self, label: str) -> None:
        mode = LABEL_TO_SCAN_MODE.get(label, "auto")
        with self.state.lock:
            self.state.config["scan_mode"] = mode
            cfg_copy = dict(self.state.config)
        save_config(cfg_copy, self.state.app_dir)
        self.lbl_mode_hint.configure(text=SCAN_MODE_HINTS.get(mode, SCAN_MODE_HINTS["auto"]))
        self.state.add_log(f"Đã chuyển chế độ quét sang: {label}.", "info")
        self._show_toast(f"Chế độ quét: {label}", "ok")

    def _on_quick_auto_open_toggle(self) -> None:
        enabled = bool(self.var_cfg_auto_open.get())
        with self.state.lock:
            self.state.config["auto_open_word"] = enabled
            cfg_copy = dict(self.state.config)
        save_config(cfg_copy, self.state.app_dir)
        self._show_toast("Tự mở Word: " + ("BẬT" if enabled else "TẮT"), "info")

    def _on_kill_com2key(self) -> None:
        ok, msg = kill_com2key_processes()
        self.state.add_log(msg, "ok" if ok else "err")
        self._show_toast(msg, "ok" if ok else "err")
        self._refresh_ports_ui()
        if ok and is_windows():
            with self.state.lock:
                was_running = self.state.scanner_thread is not None and self.state.scanner_thread.is_alive()
            if was_running:
                self.state.stop_scanner()
                self.state.start_scanner()

    def _on_start_scanner(self) -> None:
        ok, msg = self.state.start_scanner()
        if ok:
            self._show_toast("Đã bật lắng nghe máy quét Zebra DS9308.", "ok")
        else:
            self._record_error(f"[Start Scanner] {msg}")
            self._show_toast(msg, "err")
            messagebox.showerror("Không bật được máy quét", msg, parent=self.root)

    def _on_stop_scanner(self) -> None:
        self.state.stop_scanner()
        self._show_toast("Đã dừng lắng nghe máy quét.", "info")

    def _on_fill_sample_qr(self) -> None:
        self.var_manual_qr.set(SAMPLE_QR_PAYLOAD)
        self._show_toast("Đã điền chuỗi QR mẫu test.", "info")

    def _on_manual_scan(self) -> None:
        raw = self.var_manual_qr.get().strip()
        if not raw:
            self._show_toast("Vui lòng nhập chuỗi QR CCCD.", "warn")
            return
        if parse_cccd_qr(raw) is None:
            msg = "Chuỗi QR không đúng định dạng CCCD (cần ít nhất 7 trường ngăn bởi '|')."
            self._show_toast(msg, "err")
            messagebox.showwarning("Sai định dạng QR", msg, parent=self.root)
            return
        try:
            saved = self.state.process_qr_payload(raw, source="Nhập tay")
        except Exception as exc:
            self._record_error(f"[Manual Scan]\n{traceback.format_exc().strip()}")
            self._show_toast(f"Lỗi xuất phiếu: {exc}", "err")
            return
        if saved is None:
            self._show_toast("Không xuất được phiếu Word (kiểm tra file mẫu trong Cấu hình).", "err")
            return
        self._show_toast(f"Đã xuất phiếu: {saved.name}", "ok")
        self._poll_status_once()
        if self.active_tab == "history":
            self._refresh_history_ui()

    def _clear_camera_view(self, text: str, text_color: Any = None) -> None:
        # CustomTkinter 6.0 không xóa image khỏi tkinter.Label khi truyền image=None
        self.lbl_cam_view.configure(image=None, text=text, text_color=T["text_muted"] if text_color is None else text_color)
        self.lbl_cam_view._label.configure(image="")
        self._camera_ctk_image = None

    def _on_start_camera(self) -> None:
        if Image is None:
            messagebox.showwarning("Thiếu Pillow", "Chưa cài Pillow.\nCài bằng: pip install pillow", parent=self.root)
            return
        self._last_jpeg_id = 0
        ok, msg = self.state.start_camera()
        if ok:
            self._start_camera_poll()
            self._show_toast("Đã bật camera quét thử QR.", "ok")
        else:
            self._record_error(f"[Start Camera] {msg}")
            self._show_toast("Không mở được camera (kiểm tra quyền Camera).", "err")
            if sys.platform == "darwin":
                if messagebox.askyesno("Không mở được camera", f"{msg}\n\nMở trang Cài đặt quyền Camera ngay?", parent=self.root):
                    subprocess.Popen(["open", "x-apple.systempreferences:com.apple.preference.security?Privacy_Camera"])
            else:
                messagebox.showerror("Không mở được camera", msg, parent=self.root)

    def _on_stop_camera(self) -> None:
        self._stop_camera_poll()
        self.state.stop_camera()
        self._last_jpeg_id = 0
        self._clear_camera_view("Camera đang tắt\nNhấn 'Bật' để quét thử QR CCCD", T["text_muted"])
        self._show_toast("Đã tắt camera.", "info")

    def _get_last_scan_path(self) -> Path | None:
        with self.state.lock:
            last = self.state.last_scan
        if not last:
            return None
        _, out_dir = self.state.get_paths()
        return out_dir / str(last["file_path"])

    def _on_copy_last_cccd(self) -> None:
        with self.state.lock:
            last = self.state.last_scan
        if last:
            cccd = str(last["context"].get("so_cccd") or "")
            self._copy(cccd, f"Đã copy số CCCD: {cccd}")

    def _on_open_last_word(self) -> None:
        p = self._get_last_scan_path()
        if p and p.exists():
            open_file_default(p)
            self._show_toast(f"Đang mở {p.name}", "info")
        else:
            self._show_toast("Không tìm thấy file Word vừa xuất.", "warn")

    def _on_open_last_folder(self) -> None:
        p = self._get_last_scan_path()
        if p and p.exists():
            reveal_in_file_manager(p)
        elif p and p.parent.exists():
            open_file_default(p.parent)
        else:
            self._show_toast("Thư mục không còn tồn tại.", "warn")

    def _on_reexport_last(self) -> None:
        with self.state.lock:
            last = self.state.last_scan
        if last:
            self._reexport_record(dict(last["context"]))

    def _reexport_record(self, record: dict[str, Any]) -> None:
        payload = build_qr_payload_from_record(record)
        if parse_cccd_qr(payload) is None:
            self._show_toast("Dữ liệu không đủ trường để xuất lại phiếu.", "err")
            return
        try:
            saved = self.state.process_qr_payload(payload, source="Xuất lại")
        except Exception as exc:
            self._record_error(f"[Reexport]\n{traceback.format_exc().strip()}")
            self._show_toast(f"Lỗi xuất lại: {exc}", "err")
            return
        if saved is None:
            self._show_toast("Không thể xuất lại file Word.", "err")
            return
        self._show_toast(f"Đã xuất lại: {saved.name}", "ok")
        self._refresh_history_ui()

    def _copy(self, text: str, msg: str) -> None:
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.root.update_idletasks()
        self._show_toast(msg, "ok")

    def _play_scan_beep(self) -> None:
        if not self.state.config.get("sound_on_scan", True):
            return
        try:
            winsound.MessageBeep(winsound.MB_OK) if winsound is not None else self.root.bell()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Handlers: History
    # ------------------------------------------------------------------

    def _refresh_history_ui(self, force: bool = False) -> None:
        if "history" not in self._built_tabs:
            return
        _, out_dir = self.state.get_paths()
        csv_path = out_dir / CSV_LOG_NAME
        try:
            st = csv_path.stat()
            cur_stat: tuple[int, int] | None = (st.st_mtime_ns, st.st_size)
        except OSError:
            cur_stat = None
        cur_query = self.var_history_search.get().strip().lower()
        if not force and cur_stat == self._last_history_stat and cur_query == self._last_history_query:
            return
        self._last_history_stat = cur_stat
        self._last_history_query = cur_query
        self._history_rows = read_history_rows(out_dir)
        self._filter_history_tree()

    def _filter_history_tree(self) -> None:
        q = self.var_history_search.get().strip().lower()
        self._last_history_query = q
        self.tbl_history.clear()
        self._history_map.clear()
        shown = 0
        for idx, row in enumerate(self._history_rows):
            name = str(row.get("ho_ten") or "")
            cccd = str(row.get("so_cccd") or "")
            if q and (q not in name.lower()) and (q not in cccd.lower()):
                continue
            iid = f"r_{idx}"
            self._history_map[iid] = row
            self.tbl_history.tree.insert(
                "", "end", iid=iid,
                values=(row.get("thoi_gian_quet", ""), cccd, name, row.get("ngay_sinh", ""), row.get("gioi_tinh", ""), row.get("file_hop_dong", "")),
                tags=("even" if shown % 2 == 0 else "odd",),
            )
            shown += 1
        self.badge_history_count.set(f"{shown} / {len(self._history_rows)} dòng", "info" if shown else "neutral")

    def _sel_history(self) -> dict[str, str] | None:
        sel = self.tbl_history.tree.selection()
        if not sel:
            self._show_toast("Vui lòng chọn 1 dòng trong bảng lịch sử.", "warn")
            return None
        return self._history_map.get(sel[0])

    def _on_history_open_word(self) -> None:
        row = self._sel_history()
        if not row:
            return
        _, out_dir = self.state.get_paths()
        path = (out_dir / str(row.get("file_hop_dong") or "").strip()).resolve()
        open_file_default(path) if path.is_file() else self._show_toast(f"Không tìm thấy file: {path.name}", "err")

    def _on_history_open_folder(self) -> None:
        row = self._sel_history()
        if not row:
            return
        _, out_dir = self.state.get_paths()
        path = (out_dir / str(row.get("file_hop_dong") or "").strip()).resolve()
        if path.exists():
            reveal_in_file_manager(path)
        elif path.parent.exists():
            open_file_default(path.parent)
        else:
            self._show_toast("Thư mục không còn tồn tại.", "warn")

    def _on_history_copy_cccd(self) -> None:
        row = self._sel_history()
        if row:
            cccd = str(row.get("so_cccd") or "")
            self._copy(cccd, f"Đã copy số CCCD: {cccd}")

    def _on_history_reexport(self) -> None:
        row = self._sel_history()
        if row:
            self._reexport_record(dict(row))

    def _on_history_delete_selected(self) -> None:
        row = self._sel_history()
        if not row:
            return
        label = f"{row.get('ho_ten', '')} ({row.get('so_cccd', '')})"
        if not messagebox.askyesno("Xóa phiếu", f"Xóa phiếu {label} khỏi lịch sử và xóa luôn file Word trong output/?", parent=self.root):
            return
        _, out_dir = self.state.get_paths()
        ok, msg = delete_history_entry(out_dir, row)
        self.state.add_log(msg, "ok" if ok else "err")
        self._show_toast(msg, "ok" if ok else "err")
        if not ok:
            messagebox.showerror("Lỗi xóa phiếu", msg, parent=self.root)
        self._last_history_stat = None
        self._refresh_history_ui(force=True)
        self._poll_status_once()

    def _on_history_clear_all(self) -> None:
        _, out_dir = self.state.get_paths()
        if not messagebox.askyesno("Xóa toàn bộ lịch sử & output", f"Xóa sạch {CSV_LOG_NAME} và TOÀN BỘ file/thư mục trong '{out_dir.name}/'?\nKhông thể hoàn tác.", parent=self.root):
            return
        ok, msg = clear_all_history(out_dir)
        if ok:
            with self.state.lock:
                self.state.last_scan = None
            self._last_scan_seq_seen = 0
            self.lbl_avatar.configure(text="" if self._id_card_icon else "ID", image=self._id_card_icon)
            self.lbl_last_name.configure(text="Chờ quét thẻ CCCD...")
            self.lbl_last_cccd.configure(text="—")
            for v in self._last_field_vars.values():
                v.set("—")
            self._set_last_scan_buttons_enabled(False)
        self.state.add_log(msg, "ok" if ok else "err")
        self._show_toast(msg, "ok" if ok else "err")
        if not ok:
            messagebox.showerror("Lỗi xóa dữ liệu", msg, parent=self.root)
        self._last_history_stat = None
        self._refresh_history_ui(force=True)
        self._poll_status_once()

    def _on_open_output_dir(self) -> None:
        _, out_dir = self.state.get_paths()
        out_dir.mkdir(parents=True, exist_ok=True)
        open_file_default(out_dir)

    def _on_open_csv_log(self) -> None:
        _, out_dir = self.state.get_paths()
        csv_path = out_dir / CSV_LOG_NAME
        open_file_default(csv_path) if csv_path.is_file() else self._show_toast(f"Chưa có file {CSV_LOG_NAME}.", "warn")

    # ------------------------------------------------------------------
    # Handlers: Config
    # ------------------------------------------------------------------

    def _refresh_config_ui(self) -> None:
        if "config" not in self._built_tabs:
            return
        with self.state.lock:
            cfg = dict(self.state.config)
        ports = list_serial_ports_info()
        self.cmb_cfg_port.configure(values=[AUTO_PORT_LABEL] + [p["device"] for p in ports])
        self.var_cfg_port.set(cfg.get("com_port") or AUTO_PORT_LABEL)
        self.var_cfg_baud.set(str(cfg.get("baud_rate") or BAUD_RATE))
        self.cmb_cfg_template.configure(values=list_docx_files(self.state.app_dir) or [TEMPLATE_FILE])
        self.var_cfg_template.set(str(cfg.get("template_file") or TEMPLATE_FILE))
        self.var_cfg_output.set(str(cfg.get("output_dir") or OUTPUT_DIR_NAME))
        self.var_cfg_debounce.set(str(cfg.get("debounce_seconds", DEBOUNCE_SECONDS)))
        self.var_cfg_auto_open.set(bool(cfg.get("auto_open_word", True)))
        self.var_cfg_forward.set(bool(cfg.get("forward_to_keyboard", True)))
        self.var_cfg_enter.set(bool(cfg.get("forward_press_enter", True)))
        self.var_cfg_autostart.set(bool(cfg.get("auto_start_scanner", True)))
        self.var_cfg_sound.set(bool(cfg.get("sound_on_scan", True)))
        self.var_cfg_welcome.set(bool(cfg.get("show_welcome", True)))
        self.var_cfg_driver_url.set(str(cfg.get("driver_download_url") or ""))
        mode_key = str(cfg.get("scan_mode") or "auto")
        self.var_scan_mode_label.set(SCAN_MODE_LABELS.get(mode_key, SCAN_MODE_LABELS["auto"]))
        self.lbl_mode_hint.configure(text=SCAN_MODE_HINTS.get(mode_key, SCAN_MODE_HINTS["auto"]))
        self.var_cfg_web_keywords.set(str(cfg.get("web_window_keywords") or "tiva, tivacloud"))
        self._refresh_template_status()

    def _refresh_template_status(self) -> None:
        raw = self.var_cfg_template.get().strip() or TEMPLATE_FILE
        p = Path(raw) if Path(raw).is_absolute() else self.state.app_dir / raw
        info = inspect_template_file(p)
        if not info["exists"] or info["error"]:
            self.lbl_tpl_status.configure(text=f"Lỗi: {info['error']}", text_color=T["danger"])
        elif not info["found_vars"]:
            self.lbl_tpl_status.configure(text="Cảnh báo: Chưa thấy từ khóa {{ ... }} nào.", text_color=T["warn_text"])
        elif info["missing_recommended"]:
            self.lbl_tpl_status.configure(text=f"Tìm thấy {len(info['found_vars'])} từ khóa. Thiếu: {', '.join(info['missing_recommended'])}", text_color=T["warn_text"])
        else:
            self.lbl_tpl_status.configure(text=f"Hợp lệ: {len(info['found_vars'])} từ khóa ({', '.join(info['found_vars'])})", text_color=T["success"])

    def _on_choose_template_file(self) -> None:
        chosen = filedialog.askopenfilename(
            parent=self.root,
            initialdir=str(self.state.app_dir),
            filetypes=[("Word Document", "*.docx *.DOCX"), ("All files", "*.*")],
        )
        if not chosen:
            return
        try:
            rel = Path(chosen).resolve().relative_to(self.state.app_dir.resolve()).as_posix()
        except ValueError:
            rel = chosen
        values = list(dict.fromkeys([rel] + (list_docx_files(self.state.app_dir) or [TEMPLATE_FILE])))
        self.cmb_cfg_template.configure(values=values)
        self.var_cfg_template.set(rel)
        self._refresh_template_status()

    def _on_choose_output_dir(self) -> None:
        chosen = filedialog.askdirectory(parent=self.root, initialdir=str(self.state.app_dir))
        if not chosen:
            return
        try:
            self.var_cfg_output.set(Path(chosen).resolve().relative_to(self.state.app_dir.resolve()).as_posix())
        except ValueError:
            self.var_cfg_output.set(chosen)

    def _on_save_config(self) -> None:
        try:
            baud = int(self.var_cfg_baud.get().strip())
            if baud <= 0:
                raise ValueError("Baud rate phải > 0.")
            debounce = float(self.var_cfg_debounce.get().strip())
            if debounce < 0:
                raise ValueError("Thời gian chống quét đúp phải >= 0.")
        except ValueError as exc:
            self._show_toast(f"Thông số không hợp lệ: {exc}", "err")
            messagebox.showwarning("Sai thông số", str(exc), parent=self.root)
            return

        sel_port = self.var_cfg_port.get().strip()
        new_cfg = {
            "com_port": None if (not sel_port or sel_port == AUTO_PORT_LABEL) else sel_port,
            "baud_rate": baud,
            "template_file": self.var_cfg_template.get().strip() or TEMPLATE_FILE,
            "output_dir": self.var_cfg_output.get().strip() or OUTPUT_DIR_NAME,
            "auto_open_word": bool(self.var_cfg_auto_open.get()),
            "debounce_seconds": debounce,
            "forward_to_keyboard": bool(self.var_cfg_forward.get()),
            "forward_press_enter": bool(self.var_cfg_enter.get()),
            "auto_start_scanner": bool(self.var_cfg_autostart.get()),
            "sound_on_scan": bool(self.var_cfg_sound.get()),
            "scan_mode": LABEL_TO_SCAN_MODE.get(self.var_scan_mode_label.get(), "auto"),
            "web_window_keywords": self.var_cfg_web_keywords.get().strip() or "tiva, tivacloud",
            "theme_mode": self.mode,
            "show_welcome": bool(self.var_cfg_welcome.get()),
            "driver_download_url": self.var_cfg_driver_url.get().strip(),
        }
        with self.state.lock:
            old_port, old_baud = self.state.config.get("com_port"), int(self.state.config.get("baud_rate") or BAUD_RATE)
            was_running = self.state.scanner_thread is not None and self.state.scanner_thread.is_alive()
            self.state.config = new_cfg
        save_config(new_cfg, self.state.app_dir)
        self._refresh_template_status()
        if was_running and (old_port != new_cfg["com_port"] or old_baud != new_cfg["baud_rate"]):
            self.state.stop_scanner()
            self.state.start_scanner()
            self.state.add_log("Đã lưu cấu hình & tự kết nối lại cổng COM.", "ok")
            self._show_toast("Đã lưu cấu hình & kết nối lại cổng COM.", "ok")
        else:
            self.state.add_log("Đã lưu cấu hình mới vào config.json.", "ok")
            self._show_toast("Đã lưu cấu hình vào config.json.", "ok")

    def _on_reset_config(self) -> None:
        if not messagebox.askyesno("Khôi phục mặc định", "Đưa toàn bộ cấu hình về mặc định?", parent=self.root):
            return
        new_cfg = dict(DEFAULT_CONFIG)
        with self.state.lock:
            old_port, old_baud = self.state.config.get("com_port"), int(self.state.config.get("baud_rate") or BAUD_RATE)
            was_running = self.state.scanner_thread is not None and self.state.scanner_thread.is_alive()
            self.state.config = new_cfg
        save_config(new_cfg, self.state.app_dir)
        if was_running and (old_port != new_cfg["com_port"] or old_baud != new_cfg["baud_rate"]):
            self.state.stop_scanner()
            self.state.start_scanner()
        self._refresh_config_ui()
        self.state.add_log("Đã khôi phục cấu hình mặc định.", "info")
        self._show_toast("Đã khôi phục cấu hình mặc định.", "ok")

    def _on_copy_keyword(self) -> None:
        sel = self.tbl_keywords.tree.selection()
        if not sel:
            self._show_toast("Chọn 1 từ khóa trước khi copy.", "warn")
            return
        vals = self.tbl_keywords.tree.item(sel[0], "values")
        if vals:
            self._copy(str(vals[0]), f"Đã copy từ khóa: {vals[0]}")

    # ------------------------------------------------------------------
    # Handlers: Ports & Diagnostics
    # ------------------------------------------------------------------

    def _refresh_ports_ui(self) -> None:
        if "ports" not in self._built_tabs or self._closing or self._ports_scan_busy:
            return
        self._ports_scan_busy = True
        with self.state.lock:
            preferred = self.state.config.get("com_port") or None

        def _worker() -> None:
            try:
                detected = find_zebra_com_port(preferred)
                non_cdc, classes = is_zebra_connected_non_cdc()
                ports = list_serial_ports_info()
                installed = is_zebra_cdc_driver_installed() if is_windows() else False
                com2key_procs = detect_com2key_processes()
                self._post_ui(lambda: self._apply_ports_data(detected, non_cdc, classes, ports, installed, com2key_procs))
            except Exception as exc:
                self._record_error(f"[Ports Scan] {exc}")
                self._post_ui(lambda: setattr(self, "_ports_scan_busy", False))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_ports_data(
        self,
        detected: str | None,
        non_cdc: bool,
        classes: list[str],
        ports: list[dict[str, Any]],
        installed: bool,
        com2key_procs: list[str],
    ) -> None:
        self._ports_scan_busy = False
        if self._closing or "ports" not in self._built_tabs:
            return
        self.lbl_ports_os.configure(text=f"{platform.system()} {platform.release()}")
        if is_windows():
            self.lbl_ports_driver.configure(text="Đã cài đặt" if installed else "Chưa cài đặt", text_color=T["success"] if installed else T["warn_text"])
        else:
            self.lbl_ports_driver.configure(text="Chỉ Windows", text_color=T["text_muted"])
        self.lbl_ports_zebra.configure(text=detected or "Chưa phát hiện", text_color=T["success"] if detected else T["text_muted"])

        warnings: list[str] = []
        self.btn_kill_com2key_ports.configure(state="normal" if com2key_procs else "disabled")
        if com2key_procs:
            if not self.btn_kill_com2key_scan.winfo_manager():
                self.btn_kill_com2key_scan.pack(side="right", padx=(6, 0))
            warnings.append(f"Phát hiện {', '.join(com2key_procs)} đang chiếm cổng COM — nhấn 'Tắt Zebra Com2Key' để app kết nối lại.")
        else:
            self.btn_kill_com2key_scan.pack_forget()
        if non_cdc:
            warnings.append(f"Zebra DS9308 ({', '.join(classes)}) chưa ở chế độ USB CDC Host.")
        self.lbl_ports_warn.configure(text="\n".join(warnings) or "Không có cảnh báo xung đột cổng COM.", text_color=T["danger"] if com2key_procs else (T["warn_text"] if non_cdc else T["success"]))

        self.tbl_ports.clear()
        for idx, p in enumerate(ports):
            self.tbl_ports.tree.insert("", "end", values=(p["device"], p["vid"], p["pid"], p["description"], "Có" if p["is_zebra"] else ""), tags=("even" if idx % 2 == 0 else "odd",))

    def _on_install_driver(self) -> None:
        if self._driver_installing:
            return
        self._driver_installing = True
        self.btn_install_driver.configure(state="disabled", text="Đang cài driver...")
        with self.state.lock:
            dl_url = str(self.state.config.get("driver_download_url") or "")

        def _worker() -> None:
            try:
                ok, msg = install_driver_gui(self.state.app_dir, download_url=dl_url)
            except Exception as exc:
                ok, msg = False, f"Lỗi khi cài đặt driver: {exc}"
            self._post_ui(lambda: self._on_install_driver_done(ok, msg))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_install_driver_done(self, ok: bool, msg: str) -> None:
        self._driver_installing = False
        if self._closing:
            return
        self.btn_install_driver.configure(
            state="normal" if is_windows() else "disabled",
            text="Cài Driver Zebra (Windows)",
        )
        self.state.add_log(msg, "ok" if ok else "err")
        self._show_toast(msg, "ok" if ok else "err")
        (messagebox.showinfo if ok else messagebox.showerror)("Cài đặt Driver", msg, parent=self.root)
        self._refresh_ports_ui()

    def _on_open_barcode(self) -> None:
        asset = find_mode_barcode_asset(self.state.app_dir)
        open_file_default(asset) if asset else self._show_toast("Chưa có file mã vạch USB CDC Host trong assets/.", "warn")

    def _run_diagnostics(self) -> list[tuple[str, str, str]]:
        checks: list[tuple[str, str, str]] = [
            ("OK", "Hệ điều hành / Python / Tk", f"{platform.system()} {platform.release()} • Python {platform.python_version()} • Tk {self.root.tk.call('info', 'patchlevel')}"),
            ("OK" if serial is not None else "FAIL", "pyserial (đọc cổng COM)", "Đã sẵn sàng" if serial is not None else "Chưa cài (pip install pyserial)"),
            ("OK" if DocxTemplate is not None else "FAIL", "docxtpl (xuất Word)", "Đã sẵn sàng" if DocxTemplate is not None else "Chưa cài (pip install docxtpl)"),
            ("OK" if cv2 is not None else "WARN", "opencv-python (Camera)", "Đã sẵn sàng" if cv2 is not None else "Tùy chọn — chưa cài"),
            ("OK" if zxingcpp is not None else "WARN", "zxing-cpp (giải mã QR)", "Đã sẵn sàng" if zxingcpp is not None else "Tùy chọn — fallback OpenCV"),
            ("OK" if Image is not None else "WARN", "Pillow (icon & Camera)", "Đã sẵn sàng" if Image is not None else "Cài thêm: pip install pillow"),
        ]
        cfg_path = self.state.app_dir / CONFIG_FILE
        checks.append(("OK" if cfg_path.is_file() else "WARN", CONFIG_FILE, f"Đã tìm thấy ({cfg_path})" if cfg_path.is_file() else "Đang dùng mặc định"))

        tpl_path, out_dir = self.state.get_paths()
        tpl_info = inspect_template_file(tpl_path)
        if not tpl_info["exists"] or tpl_info["error"]:
            checks.append(("FAIL", "File mẫu Word", str(tpl_info["error"])))
        elif tpl_info["missing_recommended"]:
            checks.append(("WARN", "File mẫu Word", f"{tpl_path.name} — thiếu: {', '.join(tpl_info['missing_recommended'])}"))
        else:
            checks.append(("OK", "File mẫu Word", f"{tpl_path.name} ({len(tpl_info['found_vars'])} từ khóa hợp lệ)"))

        try:
            out_dir.mkdir(parents=True, exist_ok=True)
            probe = out_dir / ".write_probe"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink(missing_ok=True)
            checks.append(("OK", "Thư mục output", f"Có quyền ghi: {out_dir}"))
        except OSError as exc:
            checks.append(("FAIL", "Thư mục output", f"Không ghi được: {exc}"))

        com2key_procs = detect_com2key_processes()
        if com2key_procs:
            checks.append(("FAIL", "Xung đột Zebra Com2Key", f"Đang chạy: {', '.join(com2key_procs)} — hãy tắt để app mở cổng COM"))
        else:
            checks.append(("OK", "Xung đột Zebra Com2Key", "Không có tiến trình xung đột" if is_windows() else "Chỉ áp dụng trên Windows (đã kiểm tra)"))

        self.tbl_checks.clear()
        fail_n = sum(1 for c in checks if c[0] == "FAIL")
        warn_n = sum(1 for c in checks if c[0] == "WARN")
        status_labels = {"OK": "✓ OK", "WARN": "! WARN", "FAIL": "✕ FAIL"}
        for idx, (st, item, detail) in enumerate(checks):
            self.tbl_checks.tree.insert(
                "", "end", values=(status_labels.get(st, st), item, detail), tags=("even" if idx % 2 == 0 else "odd", st)
            )
        self.badge_diag_summary.set(f"{len(checks)} mục • {fail_n} lỗi • {warn_n} cảnh báo", "danger" if fail_n else ("warn" if warn_n else "success"))
        self._render_error_log()
        return checks

    def _render_error_log(self) -> None:
        with self._error_lock:
            entries = list(self._error_entries)
        n = len(entries)
        if n == self._last_error_rendered_count:
            return
        self._last_error_rendered_count = n
        self.badge_err_count.set(f"{n} lỗi", "danger" if n else "success")
        self.txt_errors.configure(state="normal")
        self.txt_errors.delete("1.0", "end")
        self.txt_errors.insert("end", "\n\n".join(entries) if entries else "Chưa ghi nhận exception hoặc traceback nào.")
        self.txt_errors.configure(state="disabled")

    def _on_clear_errors(self) -> None:
        with self._error_lock:
            self._error_entries.clear()
        self._last_error_rendered_count = -1
        self._render_error_log()
        self._update_error_nav_badge()
        self._show_toast("Đã xóa danh sách lỗi.", "info")

    def _on_copy_error_log(self) -> None:
        self._copy(self.txt_errors.get("1.0", "end").strip(), "Đã copy toàn bộ log lỗi.")

    def _update_error_nav_badge(self) -> None:
        n = self.get_error_count()
        if n == self._last_error_badge_count:
            return
        self._last_error_badge_count = n
        self.nav_buttons["diagnostics"].configure(text=f"  Kiểm tra & Lỗi ({n})" if n > 0 else "  Kiểm tra & Lỗi")

    # ------------------------------------------------------------------
    # Diff-based Polling Loops (Main Thread Only)
    # ------------------------------------------------------------------

    def _schedule_polls(self) -> None:
        self._poll_status_once()
        self._status_job = self.root.after(700, self._poll_status_loop)

    def _start_camera_poll(self) -> None:
        if self._camera_job is None and not self._closing:
            self._camera_job = self.root.after(40, self._poll_camera_loop)

    def _stop_camera_poll(self) -> None:
        if self._camera_job is not None:
            try:
                self.root.after_cancel(self._camera_job)
            except tk.TclError:
                pass
            self._camera_job = None

    def _poll_status_loop(self) -> None:
        if self._closing:
            return
        try:
            self._poll_status_once()
        except Exception:
            self._record_error(f"[Poll Status]\n{traceback.format_exc().strip()}")
        self._status_job = self.root.after(700, self._poll_status_loop)

    def _poll_status_once(self) -> None:
        while not self._closing:
            try:
                fn = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except Exception:
                self._record_error(f"[UI Queue]\n{traceback.format_exc().strip()}")
        st = self.state.get_status()
        stats_pair = (int(st["stats"]["today"]), int(st["stats"]["total"]))
        if stats_pair != self._last_stats:
            self._last_stats = stats_pair
            self.lbl_stat_today.configure(text=str(stats_pair[0]))
            self.lbl_stat_total.configure(text=str(stats_pair[1]))

        sc = st["scanner"]
        scan_mode = str(st.get("scan_mode") or "auto")
        sc_sig = (sc["state"], sc["port"], sc["wait_count"], sc["message"], bool(sc["running"]), scan_mode)
        if sc_sig != self._last_scanner_sig:
            self._last_scanner_sig = sc_sig
            ss = sc["state"]
            if ss == "connected":
                self.badge_scanner.set(f"Đang nghe {sc['port'] or ''}".strip(), "success")
            elif ss == "waiting":
                wc = sc["wait_count"]
                self.badge_scanner.set(f"Đang chờ ({wc})" if wc > 0 else "Đang chờ Zebra", "warn")
            elif ss == "error":
                self.badge_scanner.set("Lỗi kết nối", "danger")
                if "com2key" in sc["message"].lower() and is_windows() and not self.btn_kill_com2key_scan.winfo_manager():
                    self.btn_kill_com2key_scan.pack(side="right", padx=(6, 0))
            else:
                self.badge_scanner.set("Đã dừng", "neutral")
            self.lbl_scanner_msg.configure(text=sc["message"])
            running = bool(sc["running"])
            self.btn_start_scanner.configure(state="disabled" if running else "normal")
            self.btn_stop_scanner.configure(state="normal" if running else "disabled")
            self.lbl_mode_hint.configure(text=SCAN_MODE_HINTS.get(scan_mode, SCAN_MODE_HINTS["auto"]))

        cam = st["camera"]
        cam_sig = (cam["decoder"], bool(cam["running"]), bool(cam.get("error")), cam.get("message", ""))
        if cam_sig != self._last_cam_sig:
            self._last_cam_sig = cam_sig
            self.lbl_cam_decoder.configure(text=cam["decoder"])
            on = bool(cam["running"])
            self.btn_start_cam.configure(state="disabled" if on else "normal")
            self.btn_stop_cam.configure(state="normal" if on else "disabled")
            if not on and cam.get("error"):
                self._clear_camera_view(cam["message"], T["danger"])

        last = st["last_scan"]
        if last is not None:
            seq = int(last.get("seq") or 0)
            if seq != self._last_scan_seq_seen:
                ctx = last["context"]
                name = ctx.get("ho_ten") or "—"
                initials = make_initials(name)
                if initials:
                    self.lbl_avatar.configure(text=initials, image="")
                else:
                    self.lbl_avatar.configure(text="" if self._id_card_icon else "ID", image=self._id_card_icon)
                self.lbl_last_name.configure(text=name)
                self.lbl_last_cccd.configure(text=ctx.get("so_cccd") or "—")
                self._last_field_vars["ngay_sinh"].set(ctx.get("ngay_sinh") or "—")
                self._last_field_vars["gioi_tinh_dx"].set(f"{ctx.get('gioi_tinh') or '—'} ({ctx.get('danh_xung') or '—'})")
                self._last_field_vars["so_cmnd_cu"].set(ctx.get("so_cmnd_cu") or "—")
                self._last_field_vars["ngay_cap"].set(ctx.get("ngay_cap") or "—")
                self._last_field_vars["ngay_het_han"].set(ctx.get("ngay_het_han") or "—")
                self._last_field_vars["meta"].set(f"{last.get('source', '')} • {last.get('scanned_at', '')[:8]}")
                self._last_field_vars["dia_chi"].set(ctx.get("dia_chi") or "—")
                self._last_field_vars["file_name"].set(last.get("file_name") or "—")
                self._set_last_scan_buttons_enabled(True)
                if self._last_scan_seq_seen > 0:
                    self._play_scan_beep()
                self._last_scan_seq_seen = seq
                if self.active_tab == "history":
                    self._refresh_history_ui()

        logs = st["logs"]
        sig = tuple((e["time"], e["level"], e["text"]) for e in logs)
        if sig != self._last_log_sig:
            self._last_log_sig = sig
            self.txt_logs.configure(state="normal")
            self.txt_logs.delete("1.0", "end")
            for entry in logs:
                self.txt_logs.insert("end", f"[{entry['time']}] ", "time")
                self.txt_logs.insert("end", f"{entry['text']}\n", entry.get("level", "info"))
            self.txt_logs.configure(state="disabled")

        self._update_error_nav_badge()
        if self.active_tab == "diagnostics":
            self._render_error_log()

    def _poll_camera_loop(self) -> None:
        self._camera_job = None
        if self._closing or not self.state.camera_running:
            return
        try:
            if self.active_tab == "scan" and Image is not None:
                jpeg = self.state.latest_jpeg
                if jpeg is not None and id(jpeg) != self._last_jpeg_id:
                    self._last_jpeg_id = id(jpeg)
                    pil_img = Image.open(BytesIO(jpeg))
                    w = max(self.lbl_cam_view.winfo_width() - 8, 320)
                    h = max(self.lbl_cam_view.winfo_height() - 8, 180)
                    pil_img.thumbnail((w, h))
                    new_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=pil_img.size)
                    self.lbl_cam_view.configure(image=new_img, text="")
                    self._camera_ctk_image = new_img
        except Exception:
            self._record_error(f"[Camera Preview]\n{traceback.format_exc().strip()}")
        self._camera_job = self.root.after(40, self._poll_camera_loop)

    def _on_close(self) -> None:
        if self._closing:
            return
        self._closing = True
        for job in (self._status_job, self._camera_job, self._toast_job, self._tab_anim_job, self._theme_anim_job, self._prewarm_job, self._tab_refresh_job):
            if job is not None:
                try:
                    self.root.after_cancel(job)
                except tk.TclError:
                    pass
        self._set_window_alpha(1.0)
        if self._about_hero is not None:
            self._about_hero.stop()
        if self._welcome is not None:
            self._welcome.dismiss(immediate=True)
        try:
            self.state.stop_scanner()
            self.state.stop_camera()
        finally:
            threading.excepthook = self._orig_threading_excepthook
            self.root.destroy()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Ứng dụng Desktop Studio (CustomTkinter) quét CCCD — Zebra DS9308.")
    parser.add_argument("--no-autostart", action="store_true", help="Không tự bật lắng nghe máy quét khi mở GUI.")
    parser.add_argument("--no-welcome", action="store_true", help="Bỏ qua màn hình chào chuyển động khi mở app.")
    parser.add_argument("--smoke-test", action="store_true", help="Kiểm tra 6 tab, theme, welcome, tab animation và thoát.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    app_dir = get_app_dir()
    state = AppState(app_dir)
    init_mode = "dark" if state.config.get("theme_mode") == "dark" else "light"
    # Phải đặt appearance mode TRƯỚC khi khởi tạo ctk.CTk() để macOS không lệch nửa sáng nửa tối
    ctk.set_appearance_mode(init_mode)
    ctk.set_default_color_theme("blue")

    t0 = time.perf_counter()
    root = ctk.CTk()
    show_welcome = (not args.no_welcome) and (not args.smoke_test) and bool(state.config.get("show_welcome", True))
    app = CccdScannerTkApp(
        root,
        state,
        auto_start=(not args.no_autostart),
        show_welcome=show_welcome,
        initial_mode=init_mode,
    )

    if args.smoke_test:
        root.update()
        startup_ms = (time.perf_counter() - t0) * 1000
        assert resolve_scan_actions("auto", "tiva, tivacloud", "TivaCloud - Google Chrome") == (True, False)
        assert resolve_scan_actions("auto", "tiva, tivacloud", "Microsoft Word") == (False, True)
        assert resolve_scan_actions("auto", "tiva, tivacloud", "TivaCloud", forward_enabled=False) == (False, True)
        assert resolve_scan_actions("word", "tiva", "TivaCloud") == (False, True)
        assert resolve_scan_actions("web", "tiva", "Word") == (True, False)
        assert resolve_scan_actions("both", "tiva", "Word") == (True, True)
        assert make_initials("NGUYỄN VĂN AN") == "NA"
        assert blend_hex("#000000", "#ffffff", 0.5) == "#7f7f7f"

        # Kiểm tra layout Tab 1: nút footer Hero Card không bị cắt & label decoder không đè nút Camera
        hero_bottom = app._hero_card.winfo_rooty() + app._hero_card.winfo_height()
        btn_bottom = app.btn_open_word.winfo_rooty() + app.btn_open_word.winfo_height()
        hero_ok = btn_bottom <= hero_bottom
        dec_bottom = app.lbl_cam_decoder.winfo_rooty()
        cam_btn_bottom = app.btn_stop_cam.winfo_rooty() + app.btn_stop_cam.winfo_height()
        cam_ok = dec_bottom >= cam_btn_bottom

        # Kiểm tra WelcomeOverlay procedural motion (4 frame) & dọn sạch
        ov = WelcomeOverlay(root, app.f)
        root.update()
        for sample_t in (0.1, 0.8, 1.5, 2.4):
            ov.draw_frame(sample_t)
            root.update()
        ov.dismiss(immediate=True)
        root.update()
        assert ov._destroyed

        if Image is not None:
            for color in ("red", "green"):
                dummy = Image.new("RGB", (64, 48), color)
                new_img = ctk.CTkImage(light_image=dummy, dark_image=dummy, size=(64, 48))
                app.lbl_cam_view.configure(image=new_img, text="")
                app._camera_ctk_image = new_img
                root.update()
                gc.collect()
            app._on_stop_camera()
            root.update()
            gc.collect()
            assert app.lbl_cam_view._label.cget("image") == "", "stale camera image!"

        max_hdr_h, min_tbl_h, log_h = 0, 999999, 0
        for key, _lbl, _ico in app.TAB_DEFS:
            app.switch_tab(key, animate=False)
            root.update()
            if key == "scan":
                log_h = app.txt_logs.winfo_height()
            for card in app.cards:
                if card.header_frame is not None and card.winfo_viewable():
                    max_hdr_h = max(max_hdr_h, card.header_frame.winfo_height())
            for tbl in app.tables:
                if tbl.winfo_viewable():
                    min_tbl_h = min(min_tbl_h, tbl.winfo_height())

        # Kiểm tra hiệu ứng Fluent nav pill + NProgress hairline (~160ms) hoàn tất và tab luôn giữ nguyên grid
        app.switch_tab("history", animate=True)
        deadline = time.monotonic() + 0.8
        while app._tab_anim_job is not None and time.monotonic() < deadline:
            root.update()
            time.sleep(0.01)
        assert app._tab_anim_job is None and app.tab_frames["history"].winfo_manager() == "grid"

        theme_bottom = app._theme_row.winfo_rooty() + app._theme_row.winfo_height()
        exit_top = app._btn_exit.winfo_rooty()
        exit_bottom = exit_top + app._btn_exit.winfo_height()
        sidebar_bottom = app._sidebar.winfo_rooty() + app._sidebar.winfo_height()
        sidebar_ok = (theme_bottom <= exit_top) and (exit_bottom <= sidebar_bottom)

        app.set_theme_mode("Tối", persist=False, animate=False)
        root.update()
        app.set_theme_mode("Sáng", persist=False, animate=True)
        theme_deadline = time.monotonic() + 0.8
        while app._theme_anim_job is not None and time.monotonic() < theme_deadline:
            root.update()
            time.sleep(0.01)
        assert app._theme_anim_job is None and abs(float(root.attributes("-alpha")) - 1.0) < 0.01
        checks = app._run_diagnostics()
        err_count = app.get_error_count()
        print("=== ADAPTIVE STUDIO SMOKE TEST ===")
        for st, item, detail in checks:
            print(f"[{st}] {item}: {detail}")
        print(
            f"Startup (lazy): {startup_ms:.0f}ms | Welcome overlay: OK | Tab animation: OK | "
            f"Sidebar non-overlap: {sidebar_ok} (theme_b={theme_bottom}, exit_t={exit_top}, exit_b={exit_bottom}, sb_b={sidebar_bottom}) | "
            f"Hero footer visible: {hero_ok} (btn_b={btn_bottom}, card_b={hero_bottom}) | "
            f"Camera header non-overlap: {cam_ok} | Log height: {log_h}px | Max header: {max_hdr_h}px | "
            f"Min table: {min_tbl_h}px | Theme Light->Dark->Light: OK | Caught GUI errors: {err_count}"
        )
        app._on_close()
        return 0 if (err_count == 0 and sidebar_ok and hero_ok and cam_ok and log_h >= 140 and max_hdr_h <= 60 and min_tbl_h >= 250) else 1

    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
