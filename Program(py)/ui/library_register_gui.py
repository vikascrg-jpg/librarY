"""
This file is part of librarY.TAMMU

librarY is free software: you can redistribute it and/or modify
it under the terms of the GNU Affero General Public License as
published by the Free Software Foundation, either version 3 of
the License, or (at your option) any later version.

librarY is distributed in the hope that it will be useful,
but WITHOUT ANY WARRANTY; without even the implied warranty of
MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.
See the LICENSE file for details.
"""
from __future__ import annotations


"""CustomTkinter frontend for the Library Register application.

Keep this file focused on widgets, callbacks, and user interaction.
Business logic and file/serial operations are imported from the backend module.
Run with: py library_register_gui.py
Animations follow the system's "Animation effects" setting unless Settings
says otherwise. Settings are kept per user on this computer. vikas
"""


import csv
import json
import math
import os
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
import tkinter.font
from concurrent.futures import Future
from tkinter import filedialog
from openpyxl.utils.exceptions import IllegalCharacterError
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Callable

import customtkinter as ctk
import serial
from serial.tools import list_ports

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont, ImageGrab, ImageTk
from customtkinter.windows.widgets.appearance_mode import CTkAppearanceModeBaseClass
from customtkinter.windows.widgets.scaling import CTkScalingBaseClass

# The backend lives in ../back; make it importable regardless of the working directory.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "back"))

from library_register_backend import (
    BASE_DIR,
    DEVICE_NAME,
    EXCEL_DIR,
    EXPECTED_PONG,
    RAW_DIR,
    RECORD_DIR,
    DeviceProtocol,
    NoVisitFiles,
    build_statistics_report,
    calibrate_reader_clock,
    class_arrivals,
    class_export_rows,
    save_class_attendance,
    student_class,
    convert_all_daily_csvs,
    apply_student_sections,
    normalise_type,
    parse_daily_filename,
    safe_csv_rows,
    sync_remote_csvs,
)


class MainThreadCleanup:
    """Tk pictures, fonts and variables let go of on another thread are deleted on the main thread."""

    _waiting: list[Callable[[], None]] = []

    @classmethod
    def install(cls, app: tk.Misc) -> None:
        for kind in (tk.Image, tk.Variable, tkinter.font.Font, ImageTk.PhotoImage):
            if "__del__" in vars(kind) and not getattr(kind.__del__, "_deferred", False):
                kind.__del__ = cls._defer(kind.__del__)
        cls._drain(app)

    @classmethod
    def _defer(cls, delete):
        def __del__(self) -> None:
            if threading.current_thread() is threading.main_thread():
                delete(self)
            else:
                cls._waiting.append(lambda: delete(self))

        __del__._deferred = True
        return __del__

    @classmethod
    def _drain(cls, app: tk.Misc) -> None:
        while cls._waiting:
            try:
                cls._waiting.pop()()
            except Exception:
                pass
        try:
            app.after(500, lambda: cls._drain(app))
        except tk.TclError:
            pass


# ---------------------------------------------------------------------------
# Colour tokens (light, dark). Text colours meet WCAG AA on their fills.
# ---------------------------------------------------------------------------
TOKENS: dict[str, tuple[str, str]] = {
    "sidebar": ("#E9E9EB", "#2A2A2C"),
    "sidebar_hover": ("#DCDCDF", "#3A3A3C"),
    "content": ("#F6F6F6", "#1E1E1E"),
    "box": ("#FFFFFF", "#282828"),
    "box_border": ("#E0E0E2", "#3A3A3C"),
    "separator": ("#E5E5E7", "#3A3A3C"),
    "label": ("#1D1D1F", "#F5F5F7"),
    "secondary": ("#6E6E73", "#A1A1A6"),
    "tertiary": ("#AEAEB2", "#636366"),
    "accent": ("#0071E3", "#0A6FE0"),          # selection + default button
    "accent_pressed": ("#0062C4", "#0060C8"),
    "on_accent": ("#FFFFFF", "#FFFFFF"),
    "push": ("#FFFFFF", "#3A3A3C"),            # regular push button
    "push_hover": ("#F2F2F4", "#454547"),
    "push_border": ("#C8C8CC", "#4A4A4E"),
    "field_border": ("#C8C8CC", "#4A4A4E"),
    "focus": ("#0071E3", "#0A84FF"),
    "sheet": ("#F6F6F6", "#2C2C2E"),
    "sheet_box": ("#FFFFFF", "#353537"),
    "sheet_box_border": ("#E0E0E2", "#46464A"),
    "sheet_field": ("#FFFFFF", "#2C2C2E"),
    "green": ("#248A3D", "#30D158"),
    "orange": ("#C93400", "#FF9F0A"),
    "red": ("#D70015", "#FF453A"),
    # Decorative icon squares (white digit on top).
    "icon_blue": ("#007AFF", "#0A84FF"),
    "icon_green": ("#34C759", "#30D158"),
    "icon_orange": ("#FF9500", "#FF9F0A"),
    "icon_grey": ("#AEAEB2", "#636366"),
    "icon_red": ("#FF3B30", "#FF453A"),
    "icon_indigo": ("#5856D6", "#5E5CE6"),
    # Visits table.
    "row_stripe": ("#F7F7F9", "#2D2D2F"),
    "row_hover": ("#EDEDF0", "#353538"),
    # Segmented choices in a sheet.
    "segment_track": ("#E3E3E6", "#2A2A2C"),
    "segment_hover": ("#D8D8DC", "#323234"),
    "segment_selected": ("#FFFFFF", "#5A5A5E"),
}

STATUS_DOT = {
    "info": "accent",
    "working": "accent",
    "success": "green",
    "warning": "orange",
    "error": "red",
}

WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

# UI font: Inter (SIL OFL, see fonts/OFL-Inter.txt), bundled in fonts/.
FONT_DIR = Path(__file__).resolve().parent / "fonts"
ICON_DIR = Path(__file__).resolve().parent / "icons"
UI_FAMILY = "Inter"
SEMIBOLD_FAMILY = "Inter SemiBold"

# Icon font, built by fonts/make_symbols.py with only the icons below.
SYMBOL_FAMILY = "Material Symbols Rounded Filled"
SYMBOLS = {
    "sync": "\ue627",
    "table": "\uf191",
    "bar_chart": "\ue26b",
    "check": "\ue668",
    "settings": "\ue8b8",
    "bluetooth_off": "\ue1a9",
    "inbox": "\ue156",
    "lock": "\ue897",
    "warning": "\ue002",
    "error": "\ue000",
    "event_busy": "\ue615",
    "groups": "\uf233",
    "chevron_left": "\ue5cb",
    "chevron_right": "\ue5cc",
}

BOX_CORNER = 10
CONTROL_CORNER = 6
CONTENT_WIDTH = 600


def _load_bundled_fonts() -> None:
    for font_file in sorted(FONT_DIR.glob("*.ttf")):
        try:
            if sys.platform.startswith("win"):
                ctk.FontManager.windows_load_font(str(font_file), private=True, enumerable=True)
            else:
                ctk.FontManager.load_font(str(font_file))
        except Exception:
            pass


def _wrap_path(text: str, font: tkinter.font.Font, width: int) -> str:
    """``text`` in lines no wider than ``width`` px, broken after path separators."""
    lines, line = [], ""
    for part in re.split(r"(?<=[\\/])", text):
        if line and font.measure(line + part) > width:
            lines.append(line)
            line = part
        else:
            line += part
    lines.append(line)
    return "\n".join(lines)


def _fit_path(label: Text, text: str, width: int) -> None:
    """Show path ``text`` in ``label``, wrapped to ``width`` px less the label's padding."""
    name = str(tk.Label.cget(label, "font"))
    try:
        font = tkinter.font.Font(root=label, name=name, exists=True)
    except tk.TclError:
        font = tkinter.font.Font(root=label, font=name)
    padding = round(56 * ctk.ScalingTracker.get_widget_scaling(label))
    wrapped = _wrap_path(text, font, max(width - padding, 100))
    if label.cget("text") != wrapped:
        label.configure(text=wrapped)


def _stretch(image, width: int, height: int):
    """``image`` grown to width x height by repeating its middle column and row."""
    if image.width < width:
        cx = image.width // 2
        grown = Image.new(image.mode, (width, image.height))
        grown.paste(image.crop((0, 0, cx, image.height)), (0, 0))
        grown.paste(image.crop((cx, 0, cx + 1, image.height)).resize((width - image.width + 1, image.height), Image.NEAREST), (cx, 0))
        grown.paste(image.crop((cx + 1, 0, image.width, image.height)), (width - image.width + cx + 1, 0))
        image = grown
    if image.height < height:
        cy = image.height // 2
        grown = Image.new(image.mode, (image.width, height))
        grown.paste(image.crop((0, 0, image.width, cy)), (0, 0))
        grown.paste(image.crop((0, cy, image.width, cy + 1)).resize((image.width, height - image.height + 1), Image.NEAREST), (0, cy))
        grown.paste(image.crop((0, cy + 1, image.width, image.height)), (0, height - image.height + cy + 1))
        image = grown
    return image


def _families() -> set[str]:
    import tkinter.font

    return set(tkinter.font.families())


def _ui_family() -> str:
    if sys.platform == "darwin":
        return "SF Pro Text"
    if UI_FAMILY in _families():
        return UI_FAMILY
    return "Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans"


def _font(size: int, weight: str = "normal") -> ctk.CTkFont:
    family = _ui_family()
    if weight == "semibold":
        if family == UI_FAMILY and SEMIBOLD_FAMILY in _families():
            return ctk.CTkFont(family=SEMIBOLD_FAMILY, size=size)
        return ctk.CTkFont(family=family, size=size, weight="bold")
    return ctk.CTkFont(family=family, size=size, weight=weight)


def _open_directory(path: Path) -> None:
    """Open a local folder in the OS file manager without blocking."""
    target = Path(path)
    target.mkdir(parents=True, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


BLUETOOTH_SETTINGS = sys.platform.startswith("win")  # a page the app can open


def _open_bluetooth_settings() -> None:
    os.startfile("ms-settings:bluetooth")  # type: ignore[attr-defined]


def _is_dark() -> bool:
    return str(ctk.get_appearance_mode()).lower() == "dark"


def _pick(pair: tuple[str, str]) -> str:
    """The colour of a (light, dark) pair for the current appearance."""
    return pair[1 if _is_dark() else 0]


def _rgb(colour: str) -> tuple[int, int, int]:
    colour = colour.lstrip("#")
    return int(colour[0:2], 16), int(colour[2:4], 16), int(colour[4:6], 16)


def _mix(a: str, b: str, t: float) -> str:
    """Blend two hex colours; t is clamped to 0..1."""
    t = min(max(t, 0.0), 1.0)
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def _mix_pair(a: tuple[str, str], b: tuple[str, str], t: float) -> tuple[str, str]:
    return _mix(a[0], b[0], t), _mix(a[1], b[1], t)


# ---------------------------------------------------------------------------
# Motion
# ---------------------------------------------------------------------------
def _motion_allowed() -> bool:
    """False when the system asks for less motion, or LIBRARY_REGISTER_NO_ANIMATION=1.

    Windows: Settings > Accessibility > Visual effects > Animation effects.
    """
    if os.environ.get("LIBRARY_REGISTER_NO_ANIMATION", "") not in ("", "0"):
        return False
    try:
        if sys.platform.startswith("win"):
            import ctypes

            SPI_GETCLIENTAREAANIMATION = 0x1042
            enabled = ctypes.c_int(1)
            if ctypes.windll.user32.SystemParametersInfoW(
                SPI_GETCLIENTAREAANIMATION, 0, ctypes.byref(enabled), 0
            ):
                return bool(enabled.value)
        elif sys.platform == "darwin":
            result = subprocess.run(
                ["defaults", "read", "com.apple.universalaccess", "reduceMotion"],
                capture_output=True,
                text=True,
                timeout=1,
            )
            return result.stdout.strip() != "1"
    except Exception:
        pass
    return True


# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------
ZOOMS = {"Larger Text": 1.25, "Default": 1.0, "More Space": 0.9}  # choice: size of everything
APPEARANCES = {"Auto": "System", "Light": "Light", "Dark": "Dark"}  # choice: appearance mode
ANIMATIONS = ("Auto", "On", "Off")
DEFAULT_SETTINGS = {"zoom": "Default", "appearance": "Auto", "animations": "Auto"}
WINDOW_SIZE = (940, 620)
WINDOW_MIN = (860, 560)


def _settings_path() -> Path:
    """Where this user's settings are kept."""
    if sys.platform.startswith("win"):
        base = Path(os.environ.get("APPDATA") or Path.home() / "AppData" / "Roaming")
        return base / "Library Register" / "settings.json"
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / "Library Register" / "settings.json"
    base = Path(os.environ.get("XDG_CONFIG_HOME") or Path.home() / ".config")
    return base / "library-register" / "settings.json"


def load_settings() -> dict[str, str]:
    """Saved settings, with defaults for anything missing or unreadable."""
    settings = dict(DEFAULT_SETTINGS)
    try:
        saved = json.loads(_settings_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return settings
    if isinstance(saved, dict):
        for key, choices in (("zoom", ZOOMS), ("appearance", APPEARANCES), ("animations", ANIMATIONS)):
            value = saved.get(key)
            if isinstance(value, str) and value in choices:
                settings[key] = value
    return settings


def save_settings(settings: dict[str, str]) -> bool:
    """Keep ``settings`` for next time. False if they could not be written."""
    path = _settings_path()
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        temporary = path.with_suffix(".tmp")
        temporary.write_text(json.dumps(settings, indent=2), encoding="utf-8")
        temporary.replace(path)
    except OSError:
        return False
    return True


def _animations_on(choice: str) -> bool:
    """Whether to animate for the Animations setting ``choice``."""
    if choice == "Auto" or os.environ.get("LIBRARY_REGISTER_NO_ANIMATION", "") not in ("", "0"):
        return _motion_allowed()
    return choice == "On"


def _system_name() -> str:
    if sys.platform.startswith("win"):
        return "Windows"
    if sys.platform == "darwin":
        return "macOS"
    return "system"


class Spring:
    """Animates one number toward a target. When motion is off, it jumps there.

    Every running spring advances on the same frame.
    """

    enabled = True
    FRAME = 1 / 120
    STEP = 1 / 240

    _active: list[Spring] = []
    _clock: str | None = None
    _clock_root: tk.Misc | None = None
    _due = 0.0
    _fine_timer = False

    def __init__(
        self,
        widget: tk.Misc,
        on_update: Callable[[float], None],
        *,
        value: float = 0.0,
        response: float = 0.35,
        damping: float = 0.85,
        precision: float = 0.001,
    ) -> None:
        self.widget = widget
        self.on_update = on_update
        self.value = self.target = value
        self.velocity = 0.0
        self.precision = precision
        self.response = response
        self.damping = damping
        self._running = False
        self._generation = 0
        self._last = 0.0
        self._on_done: Callable[[], None] | None = None

    def set(self, value: float) -> None:
        """Jump to ``value`` without animating."""
        self.cancel()
        self.value = self.target = value
        self.velocity = 0.0
        self.on_update(value)

    def animate_to(
        self,
        target: float,
        *,
        velocity: float | None = None,
        response: float | None = None,
        damping: float | None = None,
        on_done: Callable[[], None] | None = None,
    ) -> None:
        self.target = target
        self._on_done = on_done
        if response is not None:
            self.response = response
        if damping is not None:
            self.damping = damping
        if velocity is not None:
            self.velocity = velocity
        if not Spring.enabled:
            self.set(target)
            self._finish()
            return
        if not self._running:
            self._running = True
            self._last = time.perf_counter()
            Spring._active.append(self)
            Spring._start(self.widget)

    @property
    def running(self) -> bool:
        return self._running

    @classmethod
    def animating(cls) -> bool:
        """Whether any spring is moving."""
        return bool(cls._active)

    def cancel(self) -> None:
        self._generation += 1
        if self._running:
            self._running = False
            Spring._active.remove(self)

    # -- frames ---------------------------------------------------------
    @classmethod
    def _start(cls, widget: tk.Misc) -> None:
        if cls._clock is not None:
            try:
                if cls._clock_root is not None and cls._clock_root.winfo_exists():
                    return
            except (tk.TclError, RuntimeError):
                pass
            cls._clock = None
        try:
            cls._clock_root = widget._root()
        except (tk.TclError, RuntimeError, AttributeError):
            cls._stop()
            return
        cls._due = time.perf_counter()
        cls._set_fine_timer(True)
        cls._schedule()

    @classmethod
    def _schedule(cls) -> None:
        now = time.perf_counter()
        cls._due = max(cls._due + cls.FRAME, now + 0.001)
        try:
            cls._clock = cls._clock_root.after(max(1, int((cls._due - now) * 1000)), cls._frame)
        except (tk.TclError, RuntimeError, AttributeError):
            cls._stop()

    @classmethod
    def _frame(cls) -> None:
        cls._clock = None
        now = time.perf_counter()
        for spring in list(cls._active):
            if spring._running:
                spring._tick(now)
        if cls._active:
            cls._schedule()
        else:
            cls._stop()

    @classmethod
    def _stop(cls) -> None:
        cls._clock = None
        for spring in cls._active:
            spring._running = False
        cls._active.clear()
        cls._set_fine_timer(False)

    @classmethod
    def _set_fine_timer(cls, on: bool) -> None:
        """Keeps frames on time on Windows while something animates."""
        if on == cls._fine_timer or sys.platform != "win32":
            return
        cls._fine_timer = on
        try:
            import ctypes

            winmm = ctypes.windll.winmm
            (winmm.timeBeginPeriod if on else winmm.timeEndPeriod)(1)
        except Exception:
            pass

    def _tick(self, now: float) -> None:
        elapsed = min(now - self._last, 1 / 20)
        self._last = now

        omega = 2 * math.pi / self.response
        stiffness, friction = omega * omega, 2 * self.damping * omega
        steps = max(1, round(elapsed / self.STEP))
        h = elapsed / steps
        for _ in range(steps):
            force = -stiffness * (self.value - self.target) - friction * self.velocity
            self.velocity += force * h
            self.value += self.velocity * h

        settled = abs(self.value - self.target) < self.precision and abs(self.velocity) < self.precision * 10
        if settled:
            self.value, self.velocity = self.target, 0.0
        generation = self._generation
        try:
            self.on_update(self.value)
        except tk.TclError:
            self.cancel()  # the widget is gone
            return
        if generation != self._generation:
            return  # cancelled or reset from inside on_update
        if settled:
            self.cancel()
            self._finish()

    def _finish(self) -> None:
        callback, self._on_done = self._on_done, None
        if callback is not None:
            callback()


# ---------------------------------------------------------------------------
# Building blocks
# ---------------------------------------------------------------------------
class Fonts:
    """Text styles: body 13, callout 12, footnote 11."""

    def __init__(self) -> None:
        self.window_title = _font(20, "bold")
        self.pane_title = _font(17, "bold")
        self.headline = _font(13, "semibold")
        self.body = _font(13)
        self.callout = _font(12)
        self.footnote = _font(11)
        # Icons come from the symbol font; without it, steps show their number.
        self.has_symbols = SYMBOL_FAMILY in _families()
        if self.has_symbols:
            self.icon_small = ctk.CTkFont(family=SYMBOL_FAMILY, size=15)
            self.icon_large = ctk.CTkFont(family=SYMBOL_FAMILY, size=32)
            self.check = ctk.CTkFont(family=SYMBOL_FAMILY, size=16)
        else:
            self.icon_small = _font(11, "bold")
            self.icon_large = _font(20, "bold")
            self.check = self.body

    def symbol(self, name: str, fallback: str) -> str:
        return SYMBOLS[name] if self.has_symbols else fallback


class Hairline(tk.Frame):
    """A 1 px separator."""

    def __init__(self, parent, colour: tuple[str, str] = TOKENS["separator"]) -> None:
        super().__init__(parent, height=1, width=1, bd=0, highlightthickness=0)
        self._colour = colour
        self._apply(ctk.get_appearance_mode())
        ctk.AppearanceModeTracker.add(self._apply, self)
        self.bind("<Destroy>", lambda _e: ctk.AppearanceModeTracker.remove(self._apply), add="+")

    def _apply(self, mode: str) -> None:
        try:
            self.configure(bg=self._colour[1 if str(mode).lower() == "dark" else 0])
        except tk.TclError:
            pass


class Box(ctk.CTkFrame):
    """White bordered form box. Rows go in ``.body``, inset so the corners show."""

    def __init__(
        self,
        parent,
        fill: tuple[str, str] = TOKENS["box"],
        border: tuple[str, str] = TOKENS["box_border"],
    ) -> None:
        super().__init__(
            parent,
            fg_color=fill,
            border_color=border,
            border_width=1,
            corner_radius=BOX_CORNER,
        )
        self.grid_columnconfigure(0, weight=1)
        self.body = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        self.body.grid(row=0, column=0, padx=4, pady=4, sticky="ew")
        self.body.grid_columnconfigure(0, weight=1)


class Notice(Box):
    """A problem or an empty result, explained on the page with what to do next."""

    def __init__(
        self,
        parent,
        fonts: Fonts,
        *,
        symbol: str,
        colour: str,
        title: str,
        body: str,
        steps: tuple[str, ...] = (),
        details: str = "",
        action: tuple[str, Callable[[], None]] | None = None,
    ) -> None:
        super().__init__(parent)
        cell = self.body
        cell.grid_columnconfigure(0, weight=0)
        cell.grid_columnconfigure(1, weight=1)
        wrap = CONTENT_WIDTH - (190 if action else 80)

        IconTile(cell, fonts, symbol, "!", colour, 32, 8, 20).grid(
            row=0, column=0, rowspan=4, padx=(12, 14), pady=10, sticky="n"
        )
        Text(cell, text=title, font=fonts.headline, text_color=TOKENS["label"], anchor="w").grid(
            row=0, column=1, pady=(10, 0), sticky="w"
        )
        self._texts: list[Text] = []
        self._button: ctk.CTkButton | None = None
        lines = [(body, fonts.callout, "secondary")]
        if steps:
            lines.append(("\n".join(f"{n}. {step}" for n, step in enumerate(steps, 1)), fonts.callout, "label"))
        if details:
            lines.append((details, fonts.footnote, "tertiary"))
        for row, (text, font, colour_name) in enumerate(lines, 1):
            label = Text(
                cell,
                text=text,
                font=font,
                text_color=TOKENS[colour_name],
                anchor="w",
                justify="left",
                wraplength=wrap,
            )
            label.grid(row=row, column=1, pady=(2 if row == 1 else 6, 10 if row == len(lines) else 0), sticky="w")
            self._texts.append(label)
        if action:
            self._button = push_button(cell, fonts, action[0], action[1])
            self._button.grid(row=0, column=2, rowspan=4, padx=12)
        cell.bind("<Configure>", self._fit_text, add="+")

    def _fit_text(self, event) -> None:
        """Wrap the text to the room beside the icon and button."""
        scaling = ctk.ScalingTracker.get_widget_scaling(self)
        room = event.width / scaling - 58 - (self._button.winfo_reqwidth() / scaling + 36 if self._button else 12)
        wrap = max(200, round(room))
        for label in self._texts:
            if label.cget("wraplength") != wrap:
                label.configure(wraplength=wrap)


def _surface_of(widget: tk.Misc):
    """The colour a child of ``widget`` sits on."""
    while widget is not None:
        if isinstance(widget, (ctk.CTk, ctk.CTkToplevel)):
            return widget.cget("fg_color")
        if isinstance(widget, ctk.CTkBaseClass):
            colour = widget.cget("fg_color")
            if colour is not None and colour != "transparent":
                return colour
            return widget.cget("bg_color")
        try:
            return widget.cget("bg")
        except tk.TclError:
            widget = widget.master
    return TOKENS["content"]


class Text(tk.Label, CTkAppearanceModeBaseClass, CTkScalingBaseClass):
    """Text or a picture in a single window, sized and coloured like ``ctk.CTkLabel``."""

    _blank: dict[str, tk.PhotoImage] = {}

    def __init__(
        self,
        master: tk.Misc,
        *,
        text: str = "",
        font=None,
        text_color: tuple[str, str] | None = None,
        anchor: str = "center",
        justify: str = "center",
        wraplength: int = 0,
        width: int = 0,
        height: int = 28,
        image: ctk.CTkImage | None = None,
    ) -> None:
        tk.Label.__init__(
            self, master, text=text, anchor=anchor, justify=justify, compound="center",
            highlightthickness=0, borderwidth=0, padx=0, pady=0,
        )
        CTkAppearanceModeBaseClass.__init__(self)
        CTkScalingBaseClass.__init__(self, scaling_type="widget")
        self._text_color = text_color if text_color is not None else TOKENS["label"]
        self._bg_color = _surface_of(master)
        self._font = font if font is not None else ctk.CTkFont()
        self._wraplength = wraplength
        self._size = (width, height)
        self._image = image
        if isinstance(self._font, ctk.CTkFont):
            self._font.add_size_configure_callback(self._fit)
        self._paint()
        self._fit()

    # -- options ----------------------------------------------------------
    def configure(self, cnf=None, **kwargs) -> None:
        if cnf:
            kwargs = {**cnf, **kwargs}
        paint = fit = False
        if "text_color" in kwargs:
            self._text_color = kwargs.pop("text_color")
            paint = True
        if "bg_color" in kwargs:
            self._bg_color = kwargs.pop("bg_color")
            paint = True
        if "font" in kwargs:
            if isinstance(self._font, ctk.CTkFont):
                self._font.remove_size_configure_callback(self._fit)
            self._font = kwargs.pop("font")
            if isinstance(self._font, ctk.CTkFont):
                self._font.add_size_configure_callback(self._fit)
            fit = True
        if "wraplength" in kwargs:
            self._wraplength = kwargs.pop("wraplength")
            fit = True
        if "width" in kwargs or "height" in kwargs:
            self._size = (kwargs.pop("width", self._size[0]), kwargs.pop("height", self._size[1]))
            fit = True
        if "image" in kwargs:
            image = kwargs.pop("image")
            same = (
                isinstance(image, ctk.CTkImage) and isinstance(self._image, ctk.CTkImage)
                and image.cget("size") == self._image.cget("size")
            )
            self._image = image
            if same:
                tk.Label.configure(self, image=self._photo())
            else:
                fit = True
        if "text" in kwargs:
            fit = True
        if kwargs:
            tk.Label.configure(self, **kwargs)
        if paint:
            self._paint()
        if fit:
            self._fit()

    config = configure

    def cget(self, key: str):
        if key == "text_color":
            return self._text_color
        if key == "bg_color":
            return self._bg_color
        if key == "font":
            return self._font
        if key == "wraplength":
            return self._wraplength
        if key == "image":
            return self._image
        if key in ("width", "height"):
            return self._size[0 if key == "width" else 1]
        return tk.Label.cget(self, key)

    # -- drawing ----------------------------------------------------------
    def _photo(self):
        if isinstance(self._image, ctk.CTkImage):
            return self._image.create_scaled_photo_image(self._get_widget_scaling(), self._get_appearance_mode())
        root = str(self._root())
        if root not in Text._blank:
            Text._blank[root] = tk.PhotoImage(master=self._root(), width=1, height=1)
        return Text._blank[root]

    def _paint(self) -> None:
        tk.Label.configure(
            self, fg=self._apply_appearance_mode(self._text_color), bg=self._apply_appearance_mode(self._bg_color)
        )

    def _fit(self) -> None:
        """Size the window to its contents, and no smaller than its width and height."""
        tk.Label.configure(
            self,
            font=self._apply_font_scaling(self._font),
            wraplength=self._apply_widget_scaling(self._wraplength),
            image=self._photo(),
            width=0,
            height=0,
        )
        width = max(self._apply_widget_scaling(self._size[0]), self.winfo_reqwidth())
        height = max(self._apply_widget_scaling(self._size[1]), self.winfo_reqheight())
        tk.Label.configure(self, width=width, height=height)

    def _set_appearance_mode(self, mode_string: str) -> None:
        super()._set_appearance_mode(mode_string)
        self._paint()
        if isinstance(self._image, ctk.CTkImage):
            tk.Label.configure(self, image=self._photo())

    def _set_scaling(self, new_widget_scaling: float, new_window_scaling: float) -> None:
        super()._set_scaling(new_widget_scaling, new_window_scaling)
        self._fit()
        if self._placed is not None:
            self._placed[0](**self._apply_argument_scaling(self._placed[1]))

    # -- layout: padding and positions scale with the zoom ---------------------
    _placed = None

    def grid(self, **kwargs) -> None:
        self._placed = (super().grid, kwargs)
        super().grid(**self._apply_argument_scaling(kwargs))

    def pack(self, **kwargs) -> None:
        self._placed = (super().pack, kwargs)
        super().pack(**self._apply_argument_scaling(kwargs))

    def place(self, **kwargs) -> None:
        self._placed = (super().place, kwargs)
        super().place(**self._apply_argument_scaling(kwargs))

    def grid_forget(self) -> None:
        self._placed = None
        super().grid_forget()

    def pack_forget(self) -> None:
        self._placed = None
        super().pack_forget()

    def place_forget(self) -> None:
        self._placed = None
        super().place_forget()

    def destroy(self) -> None:
        if isinstance(self._font, ctk.CTkFont):
            self._font.remove_size_configure_callback(self._fit)
        CTkAppearanceModeBaseClass.destroy(self)
        CTkScalingBaseClass.destroy(self)
        tk.Label.destroy(self)


class TilePictures:
    """The pictures of one icon tile: at rest, fading in, and changing colour or size."""

    _pictures: dict[tuple, object] = {}

    def __init__(self, symbol: str, fallback: str, size: int, radius: int, glyph: int, margin: int) -> None:
        self.spec = (symbol, fallback, size, radius, glyph)
        self.margin = margin
        self._made: dict[tuple, ctk.CTkImage] = {}

    @property
    def limit(self) -> float:
        """The largest scale that still fits the clear space around the tile."""
        return 1 + self.margin / self.spec[2]

    def rest(self, colour: str) -> ctk.CTkImage:
        key = ("rest", colour)
        image = self._made.get(key)
        if image is None:
            pictures = [self._framed(self._picture(tone), 8) for tone in TOKENS[colour]]
            image = self._made[key] = self._image(pictures)
        return image

    def faded(self, colour: str, level: float) -> ctk.CTkImage:
        """The tile ``level`` of the way in (0 to 1)."""
        if level >= 1:
            return self.rest(colour)
        key = (colour, level)
        image = self._made.get(key)
        if image is None:
            pictures = []
            for tone in TOKENS[colour]:
                picture = self._framed(self._picture(tone), 3)
                picture.putalpha(picture.getchannel("A").point(lambda a: round(a * level)))
                pictures.append(picture)
            image = self._made[key] = self._image(pictures)
        return image

    def look(self, colour_from: str, colour_to: str, mix: float, scale: float = 1.0) -> ctk.CTkImage:
        """The tile ``mix`` of the way from one colour to another, at ``scale`` of its size."""
        mix = round(min(max(mix, 0.0), 1.0) * 8) / 8
        scale = round(min(max(scale, 0.8), self.limit) * 50) / 50
        if mix >= 1 or colour_from == colour_to:
            colour_from, mix = colour_to, 1.0
        if mix >= 1 and scale == 1:
            return self.rest(colour_to)
        key = ("look", colour_from, colour_to, mix, scale)
        image = self._made.get(key)
        if image is None:
            pictures = []
            for start, end in zip(TOKENS[colour_from], TOKENS[colour_to]):
                picture = self._picture(end)
                if mix < 1:
                    picture = Image.blend(self._picture(start), picture, mix)
                pictures.append(self._framed(picture, 3, scale))
            image = self._made[key] = self._image(pictures)
        return image

    def _image(self, pictures: list) -> ctk.CTkImage:
        side = self.spec[2] + 2 * self.margin
        return ctk.CTkImage(light_image=pictures[0], dark_image=pictures[1], size=(side, side))

    def _framed(self, picture, k: int, scale: float = 1.0):
        """The tile picture at ``k`` pixels per point, ``scale`` of its size, centred in its space."""
        size = self.spec[2]
        full = (size + 2 * self.margin) * k
        side = round(size * k * scale)
        if side != picture.width:
            picture = picture.resize((side, side), Image.LANCZOS)
        if side == full:
            return picture
        canvas = Image.new("RGBA", (full, full), (0, 0, 0, 0))
        canvas.paste(picture, ((full - side) // 2, (full - side) // 2))
        return canvas

    def _picture(self, tone: str):
        symbol, fallback, size, radius, glyph = self.spec
        key = (*self.spec, tone)
        picture = TilePictures._pictures.get(key)
        if picture is not None:
            return picture
        k = 8
        picture = Image.new("RGBA", (size * k, size * k), (0, 0, 0, 0))
        draw = ImageDraw.Draw(picture)
        draw.rounded_rectangle((0, 0, size * k - 1, size * k - 1), radius * k, fill=tone)
        try:
            font = ImageFont.truetype(str(FONT_DIR / "MaterialSymbolsRounded-Filled.ttf"), glyph * k)
            text = SYMBOLS[symbol]
        except (OSError, KeyError):
            font, text = ImageFont.truetype(str(FONT_DIR / "Inter-Bold.ttf"), round(glyph * k * 0.62)), fallback
        ink = Image.new("L", (size * k * 2, size * k * 2), 0)
        ImageDraw.Draw(ink).text((size * k // 2, size * k // 2), text, font=font, fill=255)
        box = ink.getbbox()
        if box is not None:
            ink = ink.crop(box)
            picture.paste("#FFFFFF", ((size * k - ink.width) // 2, (size * k - ink.height) // 2), ink)
        TilePictures._pictures[key] = picture
        return picture


class IconTile(Text):
    """A coloured rounded square with a white symbol on it."""

    def __init__(
        self,
        parent,
        fonts: Fonts,
        symbol: str,
        fallback: str,
        colour: str,
        size: int,
        radius: int,
        glyph: int,
        margin: int = 0,
    ) -> None:
        self._tile_colour = colour
        # Clear space around the tile so it can grow a little.
        self.margin = margin
        self._tiles = TilePictures(symbol, fallback, size, radius, glyph, self.margin)
        side = size + 2 * self.margin
        super().__init__(parent, width=side, height=side, image=self._tiles.rest(colour))

    def set_colour(self, colour: str) -> None:
        if colour == self._tile_colour:
            return
        self._tile_colour = colour
        self.configure(image=self._tiles.rest(colour))

    def set_fade(self, level: float, background: tuple[str, str]) -> None:
        """Show the tile ``level`` of the way in from ``background`` (0 to 1)."""
        self.configure(image=self._tiles.faded(self._tile_colour, level))

    def prepare_fades(self, steps: int) -> None:
        """Make the pictures ``set_fade`` shows ahead of time."""
        for step in range(1, steps):
            self._tiles.faded(self._tile_colour, step / steps).create_scaled_photo_image(
                self._get_widget_scaling(), self._get_appearance_mode()
            )

    def set_look(self, colour_from: str, colour_to: str, mix: float, scale: float = 1.0) -> None:
        """Show the tile ``mix`` of the way from one colour to another, at ``scale`` of its size."""
        self._tile_colour = colour_to
        self.configure(image=self._tiles.look(colour_from, colour_to, mix, scale))


class FocusRing:
    """Marks the control that has keyboard focus, once the keyboard is in use."""

    keyboard = False

    @classmethod
    def install(cls, app: tk.Misc) -> None:
        for sequence in ("<<NextWindow>>", "<<PrevWindow>>"):
            app.bind_all(sequence, lambda _e: cls.use_keyboard(app), add="+")
        for sequence in ("<ButtonPress>", "<ButtonPress-1>"):
            app.bind_all(sequence, lambda _e: cls._use_pointer(app), add="+")

    @classmethod
    def add(cls, widget: tk.Misc, show: Callable[[bool], None], can_focus: Callable[[], bool] = lambda: True) -> None:
        """Let ``widget`` take focus; ``show`` marks it as focused or not."""
        widget._show_ring = show
        tk.Misc.configure(widget, takefocus=lambda _name: 1 if cls.in_view(widget) and can_focus() else 0)
        tk.Misc.bind(widget, "<FocusIn>", lambda _e: show(cls.keyboard), add="+")
        tk.Misc.bind(widget, "<FocusOut>", lambda _e: show(False), add="+")

    @staticmethod
    def in_view(widget: tk.Misc) -> bool:
        """True when ``widget`` is inside its window, not on a page out of sight."""
        top = widget.winfo_toplevel()
        x = widget.winfo_rootx() - top.winfo_rootx()
        return -widget.winfo_width() < x < top.winfo_width()

    @classmethod
    def use_keyboard(cls, app: tk.Misc) -> None:
        cls.keyboard = True
        cls._update(app, True)

    @classmethod
    def _use_pointer(cls, app: tk.Misc) -> None:
        if cls.keyboard:
            cls.keyboard = False
            cls._update(app, False)

    @staticmethod
    def _update(app: tk.Misc, on: bool) -> None:
        try:
            widget = app.focus_get()
        except (KeyError, tk.TclError):
            return
        show = getattr(widget, "_show_ring", None)
        if show is not None:
            show(on)


def _keyboard_button(button: ctk.CTkButton, default: bool = False) -> ctk.CTkButton:
    """Tab reaches ``button``; Space or Return presses it."""
    if default:
        ring = _mix_pair(TOKENS["accent"], ("#FFFFFF", "#FFFFFF"), 0.7)
        rest = {"border_width": 0}
    else:
        ring = TOKENS["focus"]
        rest = {"border_width": 1, "border_color": TOKENS["push_border"]}

    def show(on: bool) -> None:
        button.configure(**({"border_width": 2, "border_color": ring} if on else rest))

    def press(_event) -> str:
        FocusRing.use_keyboard(button)
        if button.cget("state") != "disabled":
            button.invoke()
        return "break"

    FocusRing.add(button, show, can_focus=lambda: button.cget("state") != "disabled")
    button.focus_set = button.focus = lambda: tk.Misc.focus_set(button)
    for sequence in ("<space>", "<Return>", "<KP_Enter>"):
        tk.Misc.bind(button, sequence, press)
    return button


def keyboard_choice(choice: ctk.CTkSegmentedButton) -> ctk.CTkSegmentedButton:
    """Tab reaches ``choice``; the arrow keys change it. Focused, the chosen part shows in blue."""
    focused = [False]

    def paint() -> None:
        on = focused[0]
        choice.configure(selected_color=TOKENS["accent"] if on else TOKENS["segment_selected"],
                         selected_hover_color=TOKENS["accent"] if on else TOKENS["segment_selected"])
        for value, part in choice._buttons_dict.items():
            part.configure(text_color=TOKENS["on_accent"] if on and value == choice.get() else TOKENS["label"])

    def show(on: bool) -> None:
        if on != focused[0]:
            focused[0] = on
            paint()

    def step(amount: int | None, _event=None) -> str:
        FocusRing.use_keyboard(choice)
        values = list(choice._value_list)
        index = values.index(choice.get()) if choice.get() in values else 0
        index = (0 if amount == -99 else len(values) - 1) if amount in (-99, 99) else index + amount
        if 0 <= index < len(values) and values[index] != choice.get():
            choice.set(values[index])
            if choice.cget("command") is not None:
                choice.cget("command")(values[index])
        paint()
        return "break"

    FocusRing.add(choice, show)
    for sequence, amount in (("<Left>", -1), ("<Right>", 1), ("<Home>", -99), ("<End>", 99)):
        tk.Misc.bind(choice, sequence, lambda e, a=amount: step(a, e))
    return choice


def push_button(parent, fonts: Fonts, text: str, command, *, default: bool = False, width: int = 0) -> ctk.CTkButton:
    """A push button: grey bordered, or blue when it is the default."""
    if default:
        return _keyboard_button(ctk.CTkButton(
            parent,
            text=text,
            command=command,
            font=fonts.headline,
            height=28,
            width=width or 120,
            corner_radius=CONTROL_CORNER,
            fg_color=TOKENS["accent"],
            hover_color=TOKENS["accent_pressed"],
            text_color=TOKENS["on_accent"],
            text_color_disabled=TOKENS["on_accent"],
        ), default=True)
    return _keyboard_button(ctk.CTkButton(
        parent,
        text=text,
        command=command,
        font=fonts.body,
        height=28,
        width=width or 110,
        corner_radius=CONTROL_CORNER,
        border_width=1,
        border_color=TOKENS["push_border"],
        fg_color=TOKENS["push"],
        hover_color=TOKENS["push_hover"],
        text_color=TOKENS["label"],
        text_color_disabled=TOKENS["tertiary"],
    ))


def arrow_button(parent, fonts: Fonts, symbol: str, fallback: str, command) -> ctk.CTkButton:
    """A small square push button with an arrow."""
    return _keyboard_button(ctk.CTkButton(
        parent,
        text=fonts.symbol(symbol, fallback),
        font=fonts.icon_small,
        width=28,
        height=26,
        corner_radius=CONTROL_CORNER,
        border_width=1,
        border_color=TOKENS["push_border"],
        fg_color=TOKENS["push"],
        hover_color=TOKENS["push_hover"],
        text_color=TOKENS["label"],
        text_color_disabled=TOKENS["tertiary"],
        command=command,
    ))


class SidebarItem(ctk.CTkFrame):
    """A sidebar row: small icon square, title, trailing check when done."""

    PRESS_SCALE = 0.86
    NUDGE = 3.5  # px a locked step moves when clicked

    def __init__(self, parent, fonts: Fonts, title: str, symbol: str, fallback: str, icon_colour: str, command) -> None:
        super().__init__(parent, fg_color=TOKENS["sidebar"], corner_radius=CONTROL_CORNER, height=32)
        self.command = command
        self.icon_colour = icon_colour
        self.enabled = True
        self.unlocked = True
        self.selected = False
        self.done = False
        self.pressed = False
        self._painted: tuple | None = None
        self._placed: tuple | None = None
        self._icon_from = self._icon_to = icon_colour
        self._selection = Spring(self, self._paint, response=0.26, damping=1.0, precision=0.004)
        self._hover = Spring(self, self._paint, response=0.16, damping=1.0, precision=0.01)
        self._press = Spring(self, self._paint, response=0.12, damping=1.0, precision=0.01)
        self._tick = Spring(self, self._place, response=0.32, damping=0.75, precision=0.01)
        self._nudge = Spring(self, self._place, response=0.11, damping=0.22, precision=0.05)
        self._icon_mix = Spring(self, self._draw_icon, value=1.0, response=0.45, damping=1.0, precision=0.01)
        self._icon_scale = Spring(self, self._draw_icon, value=1.0, response=0.3, damping=0.6, precision=0.004)
        self._springs = (
            self._selection, self._hover, self._press, self._tick, self._nudge, self._icon_mix, self._icon_scale
        )

        # Icon, title and check mark are drawn on the row itself.
        self._tiles = TilePictures(symbol, fallback, 20, 5, 15, 2)
        self._tile = self._tiles.rest(icon_colour)
        self._title_font, self._check_font = fonts.body, fonts.check
        self.check_mark = fonts.symbol("check", "\u2713")
        self._check_text = ""
        self._text_colours = {"title": TOKENS["label"], "check": TOKENS["secondary"]}
        self._items: dict[str, dict] = {}
        canvas = self._canvas
        canvas.create_image(0, 0, anchor="nw", tags="row_icon")
        canvas.create_text(0, 0, anchor="nw", text=title, tags="row_title")
        canvas.create_text(0, 0, anchor="nw", text="", tags="row_check")
        for font in (self._title_font, self._check_font):
            if isinstance(font, ctk.CTkFont):
                font.add_size_configure_callback(self._render)
        tk.Misc.bind(canvas, "<Configure>", lambda _event: self._render(), add="+")
        self._ready = True
        self._draw()

        for sequence, handler in (
            ("<Enter>", self._enter), ("<Leave>", self._leave),
            ("<ButtonPress-1>", self._down), ("<ButtonRelease-1>", self._click),
        ):
            self.bind(sequence, handler, add="+")
        self.ring = False
        FocusRing.add(self, self._show_ring)
        for sequence in ("<space>", "<Return>", "<KP_Enter>"):
            tk.Misc.bind(self, sequence, self._key)

    # -- input ----------------------------------------------------------
    def _key(self, _event=None) -> str:
        FocusRing.use_keyboard(self)
        self._click()
        return "break"

    def _show_ring(self, on: bool) -> None:
        if on != self.ring:
            self.ring = on
            self._painted = None
            self._paint()

    def _enter(self, _event=None) -> None:
        if self.enabled:
            self._hover.animate_to(1.0)

    def _leave(self, _event=None) -> None:
        self._hover.animate_to(0.0)

    def _down(self, _event=None) -> None:
        if not self.enabled:
            return
        self.pressed = True
        self._press.animate_to(1.0)
        self._icon_scale.animate_to(self.PRESS_SCALE, response=0.12, damping=1.0)

    def _click(self, _event=None) -> None:
        if self.pressed:
            self.pressed = False
            self._press.animate_to(0.0, response=0.2)
            self._icon_scale.animate_to(1.0, response=0.3, damping=0.6)
        if _event is not None and not (0 <= _event.x < self.winfo_width() and 0 <= _event.y < self.winfo_height()):
            return  # let go away from the row
        if self.enabled:
            self.command()
        elif not self.unlocked:
            # Not open yet: a short shake, and the app says what to do first.
            self._nudge.animate_to(0.0, velocity=self.NUDGE * 2 * math.pi / self._nudge.response)
            self.command()

    # -- drawing --------------------------------------------------------
    def _paint(self, _value: float = 0.0) -> None:
        """Colour the row for its hover, press and selection state."""
        amount = self._selection.value
        fill = _mix_pair(TOKENS["sidebar"], TOKENS["sidebar_hover"], self._hover.value)
        fill = _mix_pair(fill, TOKENS["accent"], amount)
        fill = _mix_pair(fill, TOKENS["label"], 0.1 * self._press.value)
        title = _mix_pair(TOKENS["label" if self.unlocked else "tertiary"], TOKENS["on_accent"], amount)
        check = _mix_pair(fill, _mix_pair(TOKENS["secondary"], TOKENS["on_accent"], amount), self._tick.value)
        if (fill, title, check) == self._painted:
            return
        self._painted = (fill, title, check)
        width = 2 if self.ring else 0
        if width != self._border_width:
            self.configure(border_width=width)
        if self.ring:
            ring = _mix_pair(TOKENS["accent"], ("#FFFFFF", "#FFFFFF"), 0.7) if amount > 0.5 else TOKENS["focus"]
            _recolour(self, fg_color=fill, border_color=ring)
        else:
            _recolour(self, fg_color=fill)
        self._text_colours = {"title": title, "check": check}
        self._render()

    def _place(self, _value: float = 0.0) -> None:
        """Position the icon and the check mark."""
        shift = round(self._nudge.value)
        slide = max(-4, min(2, round((self._tick.value - 1) * 6)))
        if (shift, slide) != self._placed:
            self._placed = (shift, slide)
            self._render()
        self._paint()

    def _draw_icon(self, _value: float = 0.0) -> None:
        self._tile = self._tiles.look(self._icon_from, self._icon_to, self._icon_mix.value, self._icon_scale.value)
        self._render()

    _metrics: dict[tuple, int] = {}

    def _font_size(self, font: tuple, text: str | None = None) -> int:
        """Line height of ``font``, or the width of ``text`` in it."""
        key = (font, text)
        if key not in SidebarItem._metrics:
            if text is None:
                SidebarItem._metrics[key] = int(self.tk.call("font", "metrics", font, "-linespace"))
            else:
                SidebarItem._metrics[key] = int(self.tk.call("font", "measure", font, text))
        return SidebarItem._metrics[key]

    def _set_item(self, tag: str, x: int, y: int, **options) -> None:
        shown = self._items.setdefault(tag, {})
        if shown.get("xy") != (x, y):
            shown["xy"] = (x, y)
            self._canvas.coords(tag, x, y)
        changed = {name: value for name, value in options.items() if shown.get(name) is not value and shown.get(name) != value}
        if changed:
            shown.update(changed)
            self._canvas.itemconfigure(tag, **changed)

    def _render(self, *_args) -> None:
        """Lay out and colour the icon, title and check mark."""
        if not getattr(self, "_ready", False):
            return
        px = self._apply_widget_scaling
        mode = self._apply_appearance_mode
        shift, slide = self._placed or (0, 0)
        photo = self._tile.create_scaled_photo_image(self._get_widget_scaling(), self._get_appearance_mode())
        side = max(px(24), photo.width())
        title_font = self._apply_font_scaling(self._title_font)
        check_font = self._apply_font_scaling(self._check_font)
        title_line, check_line = self._font_size(title_font), self._font_size(check_font)
        title_box, check_box = max(px(20), title_line), max(px(20), check_line)
        height = max(side + 2 * px(4), title_box, check_box)
        if int(tk.Frame.cget(self, "height")) != height:
            tk.Frame.configure(self, height=height)

        icon_x = px(max(0, 6 + shift))
        self._set_item("row_icon", icon_x + (side - photo.width()) // 2, px(4) + (side - photo.height()) // 2, image=photo)
        self._set_item(
            "row_title", icon_x + side + px(6), (height - title_box) // 2 + (title_box - title_line) // 2,
            font=title_font, fill=mode(self._text_colours["title"]),
        )
        check_width = self._font_size(check_font, self._check_text) if self._check_text else 0
        check_box_width = max(px(16), check_width)
        check_x = self._canvas.winfo_width() - px(10 - slide) - check_box_width
        self._set_item(
            "row_check", check_x + (check_box_width - check_width) // 2,
            (height - check_box) // 2 + (check_box - check_line) // 2,
            text=self._check_text, font=check_font, fill=mode(self._text_colours["check"]),
        )

    def _draw(self, no_color_updates: bool = False) -> None:
        super()._draw(no_color_updates)
        if getattr(self, "_ready", False):
            for tag in ("row_icon", "row_title", "row_check"):
                self._canvas.tag_raise(tag)
            self._render()

    def set_fade(self, levels: tuple[float, float], background: tuple[str, str], colours: dict) -> None:
        """Show the row part of the way in from ``background``: (shapes and icon, text), each 0 to 1."""
        shapes, text = levels

        def mix(name: str, level: float) -> tuple[str, str]:
            return colours[name] if level >= 1 else _mix_pair(background, colours[name], level)

        _recolour(self, **{name: mix(name, shapes) for name in ("fg_color", "border_color") if name in colours})
        for name in ("title", "check"):
            if name in colours:
                self._text_colours[name] = mix(name, text)
        self._tile = self._tiles.faded(self._icon_to, shapes)
        self._render()

    def fade_colours(self) -> dict:
        """The text colours a fade ends on."""
        return dict(self._text_colours)

    def prepare_fades(self, steps: int) -> None:
        """Make the pictures ``set_fade`` shows ahead of time."""
        for step in range(1, steps):
            self._tiles.faded(self._icon_to, step / steps).create_scaled_photo_image(
                self._get_widget_scaling(), self._get_appearance_mode()
            )

    def destroy(self) -> None:
        for font in (self._title_font, self._check_font):
            if isinstance(font, ctk.CTkFont):
                font.remove_size_configure_callback(self._render)
        super().destroy()

    # -- state ----------------------------------------------------------
    def set_state(self, *, enabled: bool, unlocked: bool, selected: bool, done: bool) -> None:
        self.enabled = enabled
        if not enabled:
            self._hover.animate_to(0.0)
            if self.pressed:
                self.pressed = False
                self._press.animate_to(0.0)
                self._icon_scale.animate_to(1.0)
        if unlocked != self.unlocked:
            self.unlocked = unlocked
            self._icon_from = self._icon_to
            self._icon_to = self.icon_colour if unlocked else "icon_grey"
            self._icon_mix.set(0.0)
            self._icon_mix.animate_to(1.0)
            if unlocked:
                # Newly open: a small lift draws the eye to it.
                self._icon_scale.animate_to(1.0, velocity=1.8, response=0.36, damping=0.5)
        if done != self.done:
            self.done = done
            self._check_text = self.check_mark if done else ""
            self._render()
            self._tick.set(0.0)
            if done:
                self._tick.animate_to(1.0)
        if selected != self.selected:
            self.selected = selected
            self._selection.animate_to(1.0 if selected else 0.0)
        self._paint()

    def rest(self) -> None:
        """Show the row unpressed at once."""
        self.pressed = False
        self._press.set(0.0)
        self._icon_scale.set(1.0)

    def settle(self) -> None:
        """Finish every animation at once."""
        for spring in self._springs:
            spring.set(spring.target)


def _colour_pair(value) -> tuple[str, str]:
    return (value, value) if isinstance(value, str) else (value[0], value[1])


_COLOUR_OPTIONS = {"fg_color", "border_color", "text_color", "bg_color"}


def _recolour(widget: tk.Misc, **colours) -> None:
    """Change the colours of a label, button or frame and nothing else."""
    if isinstance(widget, Text):
        widget.configure(**{name: value for name, value in colours.items() if name in ("text_color", "bg_color")})
        return
    if isinstance(widget, ctk.CTkSegmentedButton):
        _recolour_choice(widget, **colours)
        return
    if (
        not isinstance(widget, (ctk.CTkLabel, ctk.CTkButton, ctk.CTkFrame))
        or not colours.keys() <= _COLOUR_OPTIONS
        or "transparent" in colours.values()
    ):
        widget.configure(**colours)
        return
    for name, value in colours.items():
        setattr(widget, "_" + name, widget._check_color_type(value))
    mode = widget._apply_appearance_mode
    fill = widget._bg_color if widget._fg_color == "transparent" else widget._fg_color
    canvas = widget._canvas
    if "bg_color" in colours:
        canvas.configure(bg=mode(widget._bg_color))
    if "fg_color" in colours or ("bg_color" in colours and widget._fg_color == "transparent"):
        canvas.itemconfig("inner_parts", fill=mode(fill), outline=mode(fill))
        if isinstance(widget, ctk.CTkFrame):
            for child in widget.winfo_children():
                if isinstance(child, (ctk.CTkBaseClass, Text)):
                    _recolour(child, bg_color=fill)
    if "border_color" in colours:
        canvas.itemconfig("border_parts", fill=mode(widget._border_color), outline=mode(widget._border_color))
    if isinstance(widget, ctk.CTkFrame):
        return
    label = widget._label if isinstance(widget, ctk.CTkLabel) else widget._text_label
    if label is not None:
        text = widget._text_color
        if isinstance(widget, ctk.CTkButton) and widget._state == tk.DISABLED:
            text = widget._text_color_disabled
        label.configure(fg=mode(text), bg=mode(fill))
    image = getattr(widget, "_image_label", None)
    if image is not None:
        image.configure(bg=mode(fill))


_CHOICE_COLOURS = {"fg_color", "selected_color", "unselected_color", "text_color", "bg_color"}
_CORNERS = ("background_corner_top_left", "background_corner_top_right",
            "background_corner_bottom_right", "background_corner_bottom_left")


def _recolour_choice(choice: ctk.CTkSegmentedButton, **colours) -> None:
    """Change the colours of a segmented choice and nothing else."""
    if (
        choice._background_corner_colors is not None
        or not colours.keys() <= _CHOICE_COLOURS
        or "transparent" in colours.values()
    ):
        choice.configure(**colours)
        return
    for name, value in colours.items():
        setattr(choice, "_bg_color" if name == "bg_color" else "_sb_" + name, choice._check_color_type(value))
    mode = choice._apply_appearance_mode
    if "bg_color" in colours:
        back = mode(choice._bg_color)
        choice._canvas.configure(bg=back)
        choice._canvas.itemconfig("inner_parts", fill=back, outline=back)
    edge, frame = choice._bg_color, choice._sb_fg_color
    vertical = choice._orientation == "vertical"
    last = len(choice._value_list) - 1
    for index, value in enumerate(choice._value_list):
        part = choice._buttons_dict[value]
        options = {}
        if colours.keys() & {"selected_color", "unselected_color"}:
            options["fg_color"] = choice._sb_selected_color if value == choice._current_value else choice._sb_unselected_color
        if "fg_color" in colours:
            options["border_color"] = frame
        if "text_color" in colours:
            options["text_color"] = choice._sb_text_color
        if options:
            _recolour(part, **options)
        if colours.keys() & {"fg_color", "bg_color"}:
            if last == 0:
                corners = (edge, edge, edge, edge)
            elif index == 0:
                corners = (edge, edge, frame, frame) if vertical else (edge, frame, frame, edge)
            elif index == last:
                corners = (frame, frame, edge, edge) if vertical else (frame, edge, edge, frame)
            else:
                corners = (frame, frame, frame, frame)
            part._background_corner_colors = corners
            for tag, colour in zip(_CORNERS, corners):
                part._canvas.itemconfig(tag, fill=mode(colour))


class FadeIn:
    """Fades groups of widgets in from their background colour, each group a little after the one before."""

    LEVELS = 24  # steps for text
    COARSE = 8  # steps for icons and filled shapes

    def __init__(self, groups: list[tuple[list[tk.Misc], tuple[str, str]]], stagger: float = 0.0) -> None:
        self.stagger = stagger
        self.backgrounds = [background for _widgets, background in groups]
        self.groups = [[target for widget in widgets for target in self._targets(widget)] for widgets, _bg in groups]
        self._shown: dict[int, float] = {}

    @staticmethod
    def _targets(widget: tk.Misc) -> list[tuple[tk.Misc, dict]]:
        found, pending = [], [widget]
        while pending:
            item = pending.pop()
            if isinstance(item, IconTile):
                found.append((item, {}))
                continue
            if isinstance(item, ctk.CTkSegmentedButton):
                names = ("fg_color", "selected_color", "unselected_color", "text_color")
            elif isinstance(item, (ctk.CTkButton, ctk.CTkFrame)):
                names = ("fg_color", "border_color", "text_color")
            elif isinstance(item, (ctk.CTkLabel, Text)):
                names = ("text_color",)
            else:
                names = ()
            options = {}
            for name in names:
                try:
                    value = item.cget(name)
                except (ValueError, tk.TclError):
                    continue
                if value is None or value == "transparent":
                    continue
                pair = _colour_pair(value)
                if all(isinstance(c, str) and len(c) == 7 and c.startswith("#") for c in pair):
                    options[name] = pair
            if isinstance(item, SidebarItem):
                options.update(item.fade_colours())
            if options:
                found.append((item, options))
            if isinstance(item, ctk.CTkFrame) and not isinstance(item, ctk.CTkSegmentedButton):
                pending.extend(item.winfo_children())
        return found

    @property
    def done(self) -> bool:
        count = sum(len(targets) for targets in self.groups)
        return len(self._shown) == count and all(level in (1, (1, 1)) for level in self._shown.values())

    def show(self, progress: float) -> None:
        """Show everything ``progress`` of the way in (0 to 1)."""
        span = 1 - self.stagger * (len(self.groups) - 1)
        for index, targets in enumerate(self.groups):
            background = self.backgrounds[index]
            t = min(max((progress - index * self.stagger) / span, 0.0), 1.0)
            for widget, options in targets:
                if isinstance(widget, SidebarItem):
                    level = (round(t * self.COARSE) / self.COARSE, round(t * self.LEVELS) / self.LEVELS)
                else:
                    steps = self.COARSE if isinstance(widget, (IconTile, ctk.CTkFrame, ctk.CTkButton)) else self.LEVELS
                    level = round(t * steps) / steps
                if self._shown.get(id(widget)) == level:
                    continue
                self._shown[id(widget)] = level
                try:
                    if isinstance(widget, SidebarItem):
                        widget.set_fade(level, background, options)
                    elif isinstance(widget, IconTile):
                        widget.set_fade(level, background)
                    else:
                        _recolour(widget, **{
                            name: value if level >= 1 else _mix_pair(background, value, level)
                            for name, value in options.items()
                        })
                except tk.TclError:
                    pass


# ---------------------------------------------------------------------------
# Launch screen
# ---------------------------------------------------------------------------
class LaunchScreen:
    """The window's layout in outline, with a light passing over it, shown while the app gets ready."""

    PASS = 1.2  # seconds for the light to cross the window
    PAUSE = 0.4  # seconds between passes
    BAND = 300  # width of the light, in points
    LEAN = 0.6  # sideways travel per point down
    FADE = 0.16  # seconds for the outline to fade away
    LEAST = 0.8  # seconds on screen at the least
    FRAME = 1 / 60

    def __init__(self, app: ctk.CTk, width: int, height: int) -> None:
        self.app = app
        self.dark = ctk.get_appearance_mode() == "Dark"
        self.scale = ctk.ScalingTracker.get_widget_scaling(app)
        self.canvas = tk.Canvas(app, highlightthickness=0, bd=0, bg=self._tone("content"))
        self.canvas.place(x=0, y=0, relwidth=1, relheight=1)
        self.started = time.perf_counter()
        self.alpha = 1.0
        self.fading_since: float | None = None
        self.on_gone: Callable[[], None] | None = None
        self.bars: list[dict] = []
        self.size = (0, 0)
        self.boxes: list[tuple[int, int, int, int]] | None = None
        self._mask = None
        self._timer: str | None = None
        self._fine_timer = False
        self.canvas.bind("<Configure>", lambda _e: self._draw(), add="+")
        self._draw(width, height)
        if Spring.enabled:
            self._set_fine_timer(True)
            self._timer = self.app.after(1, self._frame)

    # -- layout -----------------------------------------------------------
    def _tone(self, name: str) -> str:
        return TOKENS[name][1 if self.dark else 0]

    @staticmethod
    def _layout(width: float, height: float) -> tuple[list, list]:
        """Boxes and bars in points: (surface, x, y, w, h, radius)."""
        box_width = width - 273 - 32
        boxes = [(273, 24, box_width, 92), (273, 172, box_width, 82), (273, height - 76, box_width, 52)]
        bars = [
            ("sidebar", 18, 31, 104, 10, 5),
            ("sidebar", 24, 74, 8, 8, 4),
            ("sidebar", 42, 74, 70, 8, 4),
            ("sidebar", 142, 74, 74, 8, 4),
            ("sidebar", 20, 122, 32, 7, 3.5),
        ]
        for row, title in enumerate((64, 95, 82)):
            top = 145 + 34 * row
            bars += [("sidebar", 18, top + 6, 20, 20, 5), ("sidebar", 46, top + 12, title, 8, 4)]
        bars += [  # View heading and its row
            ("sidebar", 20, 272, 28, 7, 3.5),
            ("sidebar", 18, 300, 20, 20, 5),
            ("sidebar", 46, 306, 44, 8, 4),
        ]
        line = min(440, box_width - 100)
        bars += [
            ("sidebar", 18, height - 38, 20, 20, 5),
            ("sidebar", 46, height - 32, 50, 8, 4),
            ("box", 289, 40, 48, 48, 11),
            ("box", 351, 48, 90, 12, 6),
            ("box", 351, 74, line, 7, 3.5),
            ("box", 351, 89, round(line * 0.6), 7, 3.5),
            ("content", 277, 148, 38, 8, 4),
            ("box", 289, 195, 52, 8, 4),
            ("box", 289, 223, min(200, box_width - 180), 7, 3.5),
            ("box", width - 48 - 110, 199, 110, 28, CONTROL_CORNER),
            ("content", width - 32 - 140, 270, 140, 28, CONTROL_CORNER),
            ("box", 290, height - 56, 8, 8, 4),
            ("box", 307, height - 54, min(240, box_width - 60), 8, 4),
        ]
        return boxes, bars

    def _bar_tone(self, surface: str) -> tuple[str, str]:
        """Bar colour and its lit colour on ``surface``."""
        base = _mix(self._tone(surface), self._tone("label"), 0.075)
        return base, _mix(base, "#FFFFFF", 0.14 if self.dark else 0.8)

    def _draw(self, width: int | None = None, height: int | None = None) -> None:
        canvas = self.canvas
        if width is None:
            width, height = canvas.winfo_width(), canvas.winfo_height()
        if width < 2 or height < 2 or (width, height) == self.size:
            return
        if self.size != (0, 0):
            self.boxes = None  # the window's boxes have moved too
        self.size = (width, height)
        s = self.scale
        canvas.delete("all")
        canvas.create_rectangle(0, 0, round(240 * s), height, fill=self._tone("sidebar"), width=0)
        canvas.create_rectangle(round(240 * s), 0, round(240 * s) + 1, height, fill=self._tone("box_border"), width=0)
        boxes, bars = self._layout(width / s, height / s)
        self._draw_boxes([(round(x * s), round(y * s), round(w * s) - 1, round(h * s)) for x, y, w, h in boxes])
        self.bars = []
        for surface, x, y, w, h, r in bars:
            bar = {"x": round(x * s), "y": round(y * s), "w": max(1, round(w * s)), "h": max(1, round(h * s))}
            base, lit = self._bar_tone(surface)
            bar["state"] = None
            plain = Image.new("RGB", (bar["w"], bar["h"]), self._tone(surface))
            bar["plain"] = plain
            bar["base"] = _rounded(bar["w"], bar["h"], r * s, base, None, 0, plain)
            bar["lit"] = _rounded(bar["w"], bar["h"], r * s, lit, None, 0, plain)
            bar["photo"] = ImageTk.PhotoImage(bar["base"], master=canvas)
            bar["item"] = canvas.create_image(bar["x"], bar["y"], image=bar["photo"], anchor="nw")
            self.bars.append(bar)
        self._make_mask(height)
        self._render(time.perf_counter())

    def _draw_boxes(self, boxes: list[tuple[int, int, int, int]]) -> None:
        canvas, s = self.canvas, self.scale
        if self.boxes is not None:
            boxes = self.boxes
        canvas.delete("box")
        self._images = []
        for box in boxes:
            picture = _rounded(box[2], box[3], BOX_CORNER * s, self._tone("box"), self._tone("box_border"), max(1, int(s)))
            photo = ImageTk.PhotoImage(picture, master=canvas)
            self._images.append(photo)
            item = canvas.create_image(box[0], box[1], image=photo, anchor="nw")
            canvas.itemconfigure(item, tags=("box",))
        canvas.tag_lower("box")

    def _make_mask(self, height: int) -> None:
        """The light: a soft band leaning across the window."""
        band = round(self.BAND * self.scale)
        self._band = band
        self._reach = self.LEAN * height
        row = Image.new("L", (band, 1))
        row.putdata([round(255 * math.sin(math.pi * i / band) ** 2) for i in range(band)])
        self._mask = row.resize((band, height)).transform(
            (band + math.ceil(self._reach), height),
            Image.AFFINE,
            (1, self.LEAN, -self._reach, 0, 1, 0),
            resample=Image.BILINEAR,
        )

    # -- frames -----------------------------------------------------------
    def _light_at(self, now: float) -> float | None:
        """Where the light's leading edge is, or None between passes."""
        if not Spring.enabled:
            return None
        phase = ((now - self.started) % (self.PASS + self.PAUSE)) / self.PASS
        if phase > 1:
            return None
        travel = self.size[0] + self._reach + self._band
        return -self._band + phase * travel

    def _render(self, now: float) -> None:
        light = self._light_at(now)
        alpha = round(self.alpha * 32) / 32
        for bar in self.bars:
            lit = light is not None and bar["x"] + bar["w"] + self.LEAN * (bar["y"] + bar["h"]) >= light and (
                bar["x"] + self.LEAN * bar["y"] <= light + self._band
            )
            state = (round(light) if lit else None, alpha)
            if state == bar["state"]:
                continue
            bar["state"] = state
            picture = bar["base"]
            if lit:
                left = round(bar["x"] - light + self._reach)
                mask = self._mask.crop((left, bar["y"], left + bar["w"], bar["y"] + bar["h"]))
                picture = Image.composite(bar["lit"], picture, mask)
            if alpha < 1:
                picture = Image.blend(bar["plain"], picture, alpha)
            bar["photo"].paste(picture)

    def _frame(self) -> None:
        self._timer = None
        now = time.perf_counter()
        if self.fading_since is not None:
            t = min((now - self.fading_since) / self.FADE, 1.0)
            self.alpha = 1 - t * t * (3 - 2 * t)
            if t >= 1:
                self.close()
                return
        try:
            self._render(now)
            wait = self.FRAME - (time.perf_counter() - now)
            self._timer = self.app.after(max(1, round(wait * 1000)), self._frame)
        except tk.TclError:
            self.close()

    def fit(self, boxes: list[tuple[int, int, int, int]]) -> None:
        """Draw the boxes where the window's own boxes are: (x, y, width, height) in pixels."""
        if boxes != self.boxes:
            self.boxes = boxes
            self._draw_boxes(boxes)

    def pump(self) -> None:
        """Let the light move on while the window is being made."""
        try:
            self.canvas.tk.call("raise", self.canvas._w)
            self.app.update()
        except tk.TclError:
            pass

    def fade_out(self, on_gone: Callable[[], None]) -> None:
        """Fade the outline away, then call ``on_gone``."""
        self.on_gone = on_gone
        if not Spring.enabled or self._timer is None:
            self.close()
            return
        self.canvas.tk.call("raise", self.canvas._w)
        self.fading_since = time.perf_counter()

    def close(self) -> None:
        """Take the outline away now."""
        if self._timer is not None:
            self.app.after_cancel(self._timer)
            self._timer = None
        self._set_fine_timer(False)
        try:
            self.canvas.destroy()
        except tk.TclError:
            pass
        callback, self.on_gone = self.on_gone, None
        if callback is not None:
            callback()

    def _set_fine_timer(self, on: bool) -> None:
        """Keeps frames on time on Windows while the light moves."""
        if on == self._fine_timer or sys.platform != "win32":
            return
        self._fine_timer = on
        try:
            import ctypes

            winmm = ctypes.windll.winmm
            (winmm.timeBeginPeriod if on else winmm.timeEndPeriod)(1)
        except Exception:
            pass


def _rounded(width: int, height: int, radius: float, fill: str, border: str | None, border_width: int, under=None):
    """A smooth rounded rectangle picture, on ``under`` or a clear background."""
    k = 4
    big = Image.new("RGBA", (width * k, height * k), (0, 0, 0, 0))
    draw = ImageDraw.Draw(big)
    radius = min(radius, width / 2, height / 2) * k
    if border:
        draw.rounded_rectangle((0, 0, width * k - 1, height * k - 1), radius, fill=border)
        inset = border_width * k
        draw.rounded_rectangle(
            (inset, inset, width * k - 1 - inset, height * k - 1 - inset), max(0, radius - inset), fill=fill
        )
    else:
        draw.rounded_rectangle((0, 0, width * k - 1, height * k - 1), radius, fill=fill)
    shape = big.reduce(k)
    if under is None:
        return shape
    picture = under.copy()
    picture.paste(shape, (0, 0), shape)
    return picture


# ---------------------------------------------------------------------------
# Sheet
# ---------------------------------------------------------------------------
def _repaint_now(widget: tk.Misc, area: tuple[int, int, int, int] | None = None) -> None:
    """Draw ``widget`` and what is in it now. ``area`` is (x, y, width, height)."""
    pending = [(widget, area)]
    while pending:
        item, rect = pending.pop()
        if rect is None:
            children = reversed(tk.Misc.winfo_children(item))
            pending.extend((child, None) for child in children if child.winfo_ismapped())
            rect = (0, 0, item.winfo_width(), item.winfo_height())
        try:
            item.event_generate("<Expose>", x=rect[0], y=rect[1], width=rect[2], height=rect[3])
        except tk.TclError:
            pass
    widget.update_idletasks()


def _retain_page_on_x11(app: tk.Tk) -> None:
    """Let X11 keep covered panels drawn when a sheet obscures the main window."""
    if app.tk.call("tk", "windowingsystem") != "x11":
        return
    import ctypes

    try:
        x11 = ctypes.CDLL("libX11.so.6")
        composite = ctypes.CDLL("libXcomposite.so.1")
        x11.XOpenDisplay.restype = ctypes.c_void_p
        redirect = composite.XCompositeRedirectSubwindows
        query = composite.XCompositeQueryVersion
    except (OSError, AttributeError):
        return

    # Automatic redirection lasts for this connection. Without it, unmapping
    # the overlay can expose empty widget backgrounds for a frame.
    window = app.winfo_id()
    display = ctypes.c_void_p(x11.XOpenDisplay(app.winfo_screen().encode()))
    if not display:
        return
    major, minor = ctypes.c_int(), ctypes.c_int()
    if not query(display, ctypes.byref(major), ctypes.byref(minor)):
        x11.XCloseDisplay(display)
        return
    redirect(display, ctypes.c_ulong(window), 0)  # CompositeRedirectAutomatic
    x11.XSync(display, 0)

    def close(event: tk.Event) -> None:
        if event.widget is app:
            x11.XCloseDisplay(display)

    app.bind("<Destroy>", close, add="+")


class Sheet:
    """A modal sheet that opens from the control that opened it.

    Build the form in ``.content``, then call ``present``. Escape cancels,
    Return confirms.
    """

    WIDTH = 440  # content width, logical px
    INSET = 6  # gap between the sheet edge and the content, logical px
    RADIUS = 12
    MARGIN = 40  # room around the sheet for its shadow, logical px
    GAP = 10  # space between the anchor and the sheet, logical px
    DIM_STEPS = 8
    DIM_LEAD = 1.4  # dimming ends before the sheet is full size
    REVEAL = 0.97
    REFRESH_DELAY = 90  # ms after the window stops changing size

    def __init__(
        self,
        app: ctk.CTk,
        *,
        anchor: tk.Misc | None,
        on_cancel: Callable[[], None],
        on_confirm: Callable[[], None],
        content: ctk.CTkFrame | None = None,
        picture=None,
    ) -> None:
        self.app = app
        self._picture = picture
        self.anchor = anchor
        self.on_cancel = on_cancel
        self.on_confirm = on_confirm
        self.closing = False
        self.removed = False
        self.content_shown = False
        self.dark = _is_dark()
        self.scale = ctk.ScalingTracker.get_widget_scaling(app)
        self.dim_amount = 0.42 if self.dark else 0.26

        app.update_idletasks()
        self.width = max(app.winfo_width(), 1)
        self.height = max(app.winfo_height(), 1)
        self.capture = self._capture()
        self._picture_source = self.capture  # None: the backdrop is a plain tint
        self._refresh_timer: str | None = None
        self._dim_levels: list = [self.capture] + [None] * self.DIM_STEPS
        self._backdrop_photo = None
        self._dim_step = -1
        if self.capture is not None:
            threading.Thread(target=self._make_dim_levels, args=(self.capture, self._dim_levels), daemon=True).start()
        self.offset_x = 0.0
        self.snapshot = None
        self._paint_pending = False
        self._shape_key: tuple | None = None
        self._tiles: dict[tuple, object] = {}
        self._pieces: list[tuple[int, object]] = []
        self._middle: int | None = None
        self._after_close: Callable[[], None] | None = None

        content_colour = _pick(TOKENS["content"])
        self.canvas = tk.Canvas(
            app,
            width=self.width,
            height=self.height,
            bd=0,
            highlightthickness=0,
            bg=_mix(content_colour, "#000000", self.dim_amount) if self.capture else content_colour,
        )
        self.canvas.place(x=0, y=0, relwidth=1, relheight=1)
        tk.Misc.tkraise(self.canvas)
        self.canvas.create_image(0, 0, anchor="nw", tags="backdrop")
        self._set_dim(0.0)

        self.content = content if content is not None else self.make_content(app)
        tk.Misc.lower(self.content, self.canvas)
        self._content_at: tuple[int, int] | None = None

        self.reach = Spring(self.canvas, self._on_spring, response=0.38, damping=0.86)
        self.spread = Spring(self.canvas, self._on_spring, response=0.42, damping=0.88)
        self.shaker = Spring(self.canvas, self._on_shake, response=0.16, damping=0.22, precision=0.3)

    @staticmethod
    def make_content(app: ctk.CTk) -> ctk.CTkFrame:
        """An empty frame for a sheet's form."""
        content = ctk.CTkFrame(app, fg_color=TOKENS["sheet"], bg_color=TOKENS["sheet"], corner_radius=0)
        content.grid_columnconfigure(0, weight=1)
        return content

    # -- geometry -------------------------------------------------------
    def _px(self, logical: float) -> int:
        return round(logical * self.scale)

    def _capture(self):
        if sys.platform == "darwin":
            return None
        try:
            x, y = self.app.winfo_rootx(), self.app.winfo_rooty()
            shot = ImageGrab.grab(
                bbox=(x, y, x + self.width, y + self.height),
                all_screens=sys.platform.startswith("win"),
            ).convert("RGB")
        except Exception:
            return None
        if shot.size != (self.width, self.height):
            shot = shot.resize((self.width, self.height))
        probe = shot.getpixel((self._px(5), self.height // 2))
        if max(abs(a - b) for a, b in zip(probe, _rgb(_pick(TOKENS["sidebar"])))) > 16:
            return None
        return shot

    def _grab_content(self):
        if sys.platform == "darwin":
            return None
        try:
            x, y = self.content.winfo_rootx(), self.content.winfo_rooty()
            w, h = self.content.winfo_width(), self.content.winfo_height()
            shot = ImageGrab.grab(bbox=(x, y, x + w, y + h), all_screens=sys.platform.startswith("win")).convert("RGB")
        except Exception:
            return None
        if shot.getpixel((1, 1)) != _rgb(_pick(TOKENS["sheet"])):
            return None
        return shot

    def _anchor_rect(self) -> tuple[int, int, int, int] | None:
        anchor = self.anchor
        try:
            if anchor is None or not anchor.winfo_ismapped():
                return None
            x = anchor.winfo_rootx() - self.app.winfo_rootx()
            y = anchor.winfo_rooty() - self.app.winfo_rooty()
            return x, y, x + anchor.winfo_width(), y + anchor.winfo_height()
        except tk.TclError:
            return None

    def _holder_right(self) -> int:
        """Right edge of the panel the anchor sits in."""
        try:
            holder = self.anchor.master
            return holder.winfo_rootx() + holder.winfo_width() - self.app.winfo_rootx()
        except (AttributeError, tk.TclError):
            return 0

    def _layout(self) -> None:
        """Where the sheet rests and where it opens from."""
        edge = self._px(16)
        w, h = self.body_w, self.body_h
        anchor = self._anchor_rect()
        if anchor is None:
            ax0 = ax1 = self.width // 2
            ay0 = ay1 = self.height // 2
        else:
            ax0, ay0, ax1, ay1 = anchor
        middle = (ay0 + ay1) / 2
        right = ax0 - self._px(self.GAP)

        left = max(ax1 + self._px(self.GAP), self._holder_right() + edge)
        top = min(max(round(middle - h / 2), edge), self.height - h - edge)
        if anchor is not None and right - w >= edge:
            # Beside the anchor, on its left, centred on it where the window allows.
            self.rest = (right - w, top)
        elif anchor is not None and left + w <= self.width - edge:
            # Beside the anchor, on its right, clear of the panel it sits in.
            self.rest = (left, top)
            half = max((ay1 - ay0) / 2, self._px(12))
            self.start = (left, middle - half, left + self._px(4), middle + half)
            return
        else:
            self.rest = ((self.width - w) // 2, max(edge, round((self.height - h) * 0.3)))
            right = min(max(right, self.rest[0] + self._px(4)), self.rest[0] + w)
        half = max((ay1 - ay0) / 2, self._px(12))
        self.start = (right - self._px(4), middle - half, right, middle + half)

    def _rect(self) -> tuple[int, int, int, int]:
        sx0, sy0, sx1, sy1 = self.start
        fx0, fy0 = self.rest
        fx1, fy1 = fx0 + self.body_w, fy0 + self.body_h
        reach, spread = self.reach.value, self.spread.value
        shift = round(self.offset_x)
        x0 = round(sx0 + (fx0 - sx0) * reach) + shift
        x1 = round(sx1 + (fx1 - sx1) * reach) + shift
        y0 = round(sy0 + (fy0 - sy0) * spread)
        y1 = round(sy1 + (fy1 - sy1) * spread)
        return x0, y0, max(x1, x0 + 2), max(y1, y0 + 2)

    # -- painting -------------------------------------------------------
    def _on_spring(self, _value: float) -> None:
        if not self._paint_pending:
            self._paint_pending = True
            self.canvas.after_idle(self._paint)

    def _on_shake(self, value: float) -> None:
        self.offset_x = value
        self._on_spring(value)

    def _paint(self) -> None:
        self._paint_pending = False
        if self.removed or not self.canvas.winfo_exists():
            return
        reach, spread = self.reach.value, self.spread.value
        x0, y0, x1, y1 = self._rect()
        w, h = x1 - x0, y1 - y0

        settle = min(max(min(reach, spread), 0.0), 1.0)
        radius = (min(w, h) / 2) * (1 - settle) + self._px(self.RADIUS) * settle
        radius = round(min(radius, min(w, h) / 2))
        fade = min(max((min(reach, spread) - 0.25) / 0.5, 0.0), 1.0) if self.snapshot is not None else 0.0
        self._set_dim(reach * self.DIM_LEAD)
        self._draw_shape(x0, y0, w, h, radius, fade)
        self._place_content()
        if not self.closing and not self.content_shown and min(reach, spread) >= self.REVEAL:
            self._reveal()

        if self.closing and reach < 0.02 and spread < 0.05:
            self._remove()

    def _place_content(self) -> None:
        inset = self._px(self.INSET)
        at = (self.rest[0] + round(self.offset_x) + inset, self.rest[1] + inset)
        if at != self._content_at:
            self._content_at = at
            tk.Place.place_configure(self.content, x=at[0], y=at[1], width=self._px(self.WIDTH))

    @staticmethod
    def _wait_for_refresh() -> None:
        """Wait for the next screen refresh on Windows."""
        if sys.platform == "win32":
            try:
                import ctypes

                ctypes.windll.dwmapi.DwmFlush()
            except Exception:
                pass

    def _reveal(self) -> None:
        """Show the form."""
        if self.snapshot is not None:
            self._wait_for_refresh()
        self.content_shown = True
        tk.Misc.tkraise(self.content)
        _repaint_now(self.content)

    def _set_dim(self, progress: float) -> None:
        step = round(min(max(progress, 0.0), 1.0) * self.DIM_STEPS)
        if step == self._dim_step:
            return
        self._dim_step = step
        if self.capture is None:
            self.canvas.configure(bg=self._dim_tint())
            return
        level = self._dim_level(step)
        if self._backdrop_photo is None:
            self._backdrop_photo = ImageTk.PhotoImage(level, master=self.canvas)
            self.canvas.itemconfigure("backdrop", image=self._backdrop_photo)
        else:
            self._backdrop_photo.paste(level)

    def _dimmed(self, capture, step: int):
        amount = self.dim_amount * step / self.DIM_STEPS
        return capture.point([round(v * (1 - amount)) for v in range(256)] * 3)

    def _make_dim_levels(self, capture, levels: list) -> None:
        for step in range(1, len(levels)):
            if levels[step] is None:
                levels[step] = self._dimmed(capture, step)

    def _dim_level(self, step: int):
        level = self._dim_levels[step]
        if level is None:
            level = self._dim_levels[step] = self._dimmed(self.capture, step)
        return level

    def _dim_now(self) -> float:
        return self.dim_amount * self._dim_step / self.DIM_STEPS

    def _dim_tint(self) -> str:
        return _mix(_pick(TOKENS["content"]), "#000000", self._dim_now())

    def _backdrop(self, box: tuple[int, int, int, int]):
        """The backdrop inside ``box`` (left, top, right, bottom)."""
        if self.capture is None:
            return Image.new("RGB", (box[2] - box[0], box[3] - box[1]), self._dim_tint())
        return self._dim_level(self._dim_step).crop(box)

    def _draw_shape(self, x: int, y: int, w: int, h: int, radius: int, fade: float) -> None:
        """Draw the sheet at (x, y)."""
        key = (x, y, w, h, radius, round(fade, 2), self._dim_step)
        m = self.margin
        if key == self._shape_key:
            return
        self._shape_key = key
        fill = _pick(TOKENS["sheet"])

        size = (w + 2 * m, h + 2 * m)
        shadow = _stretch(self._tile("shadow", w, h, radius), *size)
        body = self._tile("body", w, h, radius)
        body = _stretch(body.copy() if fade > 0 and body.size == (w, h) else body, w, h)

        if fade > 0:
            inset = (self._ring_count() - 1) * max(1, self._px(1))
            dx = self.rest[0] + self._px(self.INSET) + round(self.offset_x) - x
            dy = self.rest[1] + self._px(self.INSET) - y
            snap = self.snapshot
            clip = Image.new("L", snap.size, 0)
            box = (inset - dx, inset - dy, w - 1 - inset - dx, h - 1 - inset - dy)
            if box[2] > box[0] and box[3] > box[1]:
                ImageDraw.Draw(clip).rounded_rectangle(box, max(radius - inset, 0), fill=round(255 * fade))
            body.paste(snap, (dx, dy), clip)

        edge = m + radius + 2
        if w > 2 * (radius + 2) and h > 2 * (radius + 2):
            boxes = [
                (0, 0, size[0], edge),
                (0, size[1] - edge, size[0], size[1]),
                (0, edge, edge, size[1] - edge),
                (size[0] - edge, edge, size[0], size[1] - edge),
            ]
            middle = (edge, edge, size[0] - edge, size[1] - edge)
        else:
            boxes, middle = [(0, 0, *size)], None
        pictures = []
        for bx0, by0, bx1, by1 in boxes:
            piece = self._backdrop((x - m + bx0, y - m + by0, x - m + bx1, y - m + by1))
            piece.paste((0, 0, 0), (0, 0, bx1 - bx0, by1 - by0), shadow.crop((bx0, by0, bx1, by1)))
            piece.paste(body, (m - bx0, m - by0), body)
            pictures.append(piece)
        if middle is not None and fade > 0:
            boxes.append(middle)
            pictures.append(body.crop((middle[0] - m, middle[1] - m, middle[2] - m, middle[3] - m)).convert("RGB"))
            middle = None

        while len(self._pieces) < len(boxes):
            self._pieces.append((self.canvas.create_image(0, 0, anchor="nw", tags="sheet"), None))
        for index, (item, _photo) in enumerate(self._pieces):
            if index >= len(boxes):
                self.canvas.itemconfigure(item, state="hidden", image="")
                self._pieces[index] = (item, None)
                continue
            photo = ImageTk.PhotoImage(pictures[index], master=self.canvas)
            self.canvas.coords(item, x - m + boxes[index][0], y - m + boxes[index][1])
            self.canvas.itemconfigure(item, image=photo, state="normal")
            self._pieces[index] = (item, photo)
        if middle is not None:
            middle = (x - m + middle[0], y - m + middle[1], x - m + middle[2], y - m + middle[3])

        if middle is None:
            if self._middle is not None:
                self.canvas.itemconfigure(self._middle, state="hidden")
        elif self._middle is None:
            self._middle = self.canvas.create_rectangle(*middle, fill=fill, width=0, tags="sheet")
        else:
            self.canvas.coords(self._middle, *middle)
            self.canvas.itemconfigure(self._middle, state="normal")

    def _ring_count(self) -> int:
        return 3 if self.dark else 2

    def _tile(self, kind: str, w: int, h: int, radius: int):
        """The sheet's shadow or body, for a w x h sheet."""
        if kind == "shadow":
            blur = (18 if self.dark else 16) * self.scale
            reach = radius + math.ceil(3 * blur) + self._px(14)
        else:
            reach = radius + 4
        tw, th = min(w, 2 * reach + 1), min(h, 2 * reach + 1)
        key = (kind, tw, th, radius)
        tile = self._tiles.get(key)
        if tile is None:
            if len(self._tiles) > 96:
                self._tiles.clear()
            tile = self._tiles[key] = (self._render_shadow if kind == "shadow" else self._render_body)(tw, th, radius)
        return tile

    def _render_shadow(self, w: int, h: int, radius: int):
        m = self.margin
        size = (w + 2 * m, h + 2 * m)
        (drop, blur, strength), (cdrop, cstrength) = (
            ((12, 18, 0.55), (1, 0.35)) if self.dark else ((12, 16, 0.24), (1, 0.12))
        )
        q = 4
        small = Image.new("L", (size[0] // q + 1, size[1] // q + 1), 0)
        ImageDraw.Draw(small).rounded_rectangle(
            (m / q, (m + self._px(drop)) / q, (m + w) / q, (m + h + self._px(drop)) / q),
            radius / q,
            fill=round(255 * strength),
        )
        shadow = small.filter(ImageFilter.GaussianBlur(blur * self.scale / q)).resize(size, Image.BILINEAR)
        contact = Image.new("L", size, 0)
        ImageDraw.Draw(contact).rounded_rectangle(
            (m, m + self._px(cdrop), m + w - 1, m + h - 1 + self._px(cdrop)),
            radius,
            outline=round(255 * cstrength),
            width=min(4, max(1, min(w, h) // 2)),
        )
        return ImageChops.add(shadow, contact.filter(ImageFilter.BoxBlur(1)))

    def _render_body(self, w: int, h: int, radius: int):
        fill = _pick(TOKENS["sheet"])
        k = max(2, round(4 / self.scale))
        line = max(1, self._px(1))
        rings = [(0, 0, 0, 190)] if self.dark else [(0, 0, 0, 48)]
        if self.dark:
            rings.append((*_rgb(_mix(fill, "#FFFFFF", 0.14)), 255))
        rings.append((*_rgb(fill), 255))
        body = Image.new("RGBA", (w * k, h * k), (0, 0, 0, 0))
        draw = ImageDraw.Draw(body)
        for index, colour in enumerate(rings):
            inset = index * line * k
            if w * k - 1 - inset > inset and h * k - 1 - inset > inset:
                draw.rounded_rectangle(
                    (inset, inset, w * k - 1 - inset, h * k - 1 - inset),
                    max(radius * k - inset, 0),
                    fill=colour,
                )
        return body.reduce(k)

    # -- lifecycle ------------------------------------------------------
    def present(self, focus: tk.Misc | None = None) -> None:
        self.app.update_idletasks()
        inset = self._px(self.INSET)
        self.body_w = self._px(self.WIDTH) + 2 * inset
        self.body_h = self.content.winfo_reqheight() + 2 * inset
        self.margin = self._px(self.MARGIN)
        self._layout()
        if self._picture is not None and self._picture.size == (self._px(self.WIDTH), self.content.winfo_reqheight()):
            self.snapshot = self._picture  # shown while the sheet opens
        self._picture = None

        self._keys = [
            (sequence, self.app.bind(sequence, lambda _e, act=action: None if self.closing else act()))
            for sequence, action in (("<Escape>", self.on_cancel), ("<Return>", self.on_confirm),
                                     ("<KP_Enter>", self.on_confirm))
        ]
        for sequence, step in (("<Tab>", 1), ("<Shift-Tab>", -1), ("<ISO_Left_Tab>", -1)):
            try:
                self._keys.append((sequence, self.app.bind(sequence, lambda _e, s=step: self._move_focus(s))))
            except tk.TclError:
                pass
        self.canvas.bind("<Configure>", self._on_resize)

        self._paint()
        self.reach.animate_to(1.0)
        if Spring.enabled:
            self.canvas.after(50, lambda: None if self.closing else self.spread.animate_to(1.0))
        else:
            self.spread.animate_to(1.0)
        if focus is not None:
            focus.focus_set()

    def _move_focus(self, step: int) -> str:
        """Tab moves between the sheet's own controls only."""
        inside = str(self.content)
        try:
            widget = self.app.focus_get()
        except (KeyError, tk.TclError):
            widget = None
        widget = widget or self.content
        for _ in range(500):
            widget = widget.tk_focusNext() if step > 0 else widget.tk_focusPrev()
            if widget is None:
                break
            if str(widget).startswith(inside + "."):
                widget.focus_set()
                FocusRing.use_keyboard(self.app)
                break
        return "break"

    def dismiss(self, then: Callable[[], None] | None = None) -> None:
        """Close the sheet, then call ``then``."""
        if self.closing:
            return
        self.closing = True
        self._after_close = then
        for sequence, funcid in self._keys:
            self.app.unbind(sequence, funcid)
        self.shaker.cancel()
        if self.content_shown:
            self.snapshot = self._grab_content()
            self.content_shown = False
            self._paint()
            self._wait_for_refresh()
            tk.Misc.lower(self.content, self.canvas)
            x, y = self.content.winfo_x(), self.content.winfo_y()
            _repaint_now(self.canvas, (x, y, self.content.winfo_width(), self.content.winfo_height()))
        self.spread.animate_to(0.0, response=0.3, damping=1.0)
        if Spring.enabled:
            self.canvas.after(70, lambda: self.reach.animate_to(0.0, response=0.3, damping=1.0))
        else:
            self.reach.animate_to(0.0)

    def shake(self) -> None:
        """Side-to-side shake for input that cannot be accepted."""
        self.shaker.animate_to(0.0, velocity=self._px(760))

    def _on_resize(self, event: tk.Event) -> None:
        if (event.width, event.height) != (self.width, self.height):
            self.width, self.height = event.width, event.height
            self._layout()
            self._shape_key = None
            self._paint()
            if self._refresh_timer is not None:
                self.app.after_cancel(self._refresh_timer)
            self._refresh_timer = self.app.after(self.REFRESH_DELAY, self._refresh_backdrop)

    def _refresh_backdrop(self) -> None:
        """Show the window behind the sheet at its new size."""
        self._refresh_timer = None
        if self.removed or self.closing or self._picture_source is None:
            return
        tk.Place.place_forget(self.canvas)
        tk.Place.place_forget(self.content)
        self._content_at = None
        try:
            self.app.update_idletasks()
            _repaint_now(self.app)
            self._wait_for_refresh()
            self.width, self.height = max(self.app.winfo_width(), 1), max(self.app.winfo_height(), 1)
            capture = self._capture()
        finally:
            self.canvas.place(x=0, y=0, relwidth=1, relheight=1)
            tk.Misc.tkraise(self.canvas)
        self.capture = capture
        self._dim_levels = [capture] + [None] * self.DIM_STEPS
        if capture is not None:
            threading.Thread(target=self._make_dim_levels, args=(capture, self._dim_levels), daemon=True).start()
        else:
            self.canvas.itemconfigure("backdrop", image="")
        self._backdrop_photo = None
        self._dim_step = -1
        self._shape_key = None
        self._layout()
        self._paint()
        if self.content_shown:
            tk.Misc.tkraise(self.content)
        else:
            tk.Misc.lower(self.content, self.canvas)

    def _remove(self) -> None:
        if self.removed:
            return
        self.removed = True
        self.reach.cancel()
        self.spread.cancel()
        if self._refresh_timer is not None:
            self.app.after_cancel(self._refresh_timer)
            self._refresh_timer = None
        self.content.destroy()
        self.canvas.destroy()
        self._dim_levels = []
        self._backdrop_photo = self.capture = self.snapshot = None
        self._pieces = []
        self.app.focus_set()
        if self._after_close is not None:
            self._after_close()


class ReportSheet:
    """The report form, shown as a sheet: date range and file name.

    The form can be made ahead of time; ``open`` shows it. Each form opens once.
    """

    NOTE = "Dates as YYYY-MM-DD; both days are included. Saved as .xlsx in the reports folder."
    MAX_DAYS = 3653  # ten years

    def __init__(
        self,
        app: LibraryRegisterApp,
        on_submit: Callable[[date, date, Path], None],
        on_closed: Callable[[], None],
    ) -> None:
        self.app = app
        self.fonts = app.fonts
        self.on_submit = on_submit
        self.on_closed = on_closed
        self.sheet: Sheet | None = None
        self._traces: list = []
        self.content = Sheet.make_content(app)
        self._build_layout(self.content)

    def open(self, start_default: str, end_default: str, anchor: tk.Misc | None = None) -> None:
        self.start_var.set(start_default)
        self.end_var.set(end_default)
        self.name_var.set(f"Library_Statistics_{start_default}_to_{end_default}")
        self._traces = [
            (var, var.trace_add("write", lambda *_args: self._clear_error()))
            for var in (self.start_var, self.end_var, self.name_var)
        ]
        saved = self.app.report_picture
        picture = saved[1] if saved is not None and saved[0] == self._picture_key() else None
        self.sheet = Sheet(
            self.app,
            anchor=anchor,
            on_cancel=self.cancel,
            on_confirm=self._handle_submit,
            content=self.content,
            picture=picture,
        )
        self.sheet.present(focus=self.start_entry)

    def _picture_key(self) -> tuple:
        values = (self.start_var.get(), self.end_var.get(), self.name_var.get())
        return (*values, _is_dark(), ctk.ScalingTracker.get_widget_scaling(self.app))

    def _start_focused(self) -> bool:
        try:
            return str(self.app.focus_get()).startswith(str(self.start_entry))
        except (KeyError, tk.TclError):
            return False

    def cancel(self) -> None:
        if self.sheet is not None:
            self._dismiss(then=self.on_closed)

    def _dismiss(self, then: Callable[[], None]) -> None:
        for var, name in self._traces:
            var.trace_remove("write", name)
        self._traces = []
        for button in self.buttons:
            button._on_leave()
        unchanged = self.message.cget("text") == self.NOTE and self._start_focused()
        key = self._picture_key()
        self.sheet.dismiss(then=then)
        if unchanged and self.sheet.snapshot is not None:
            self.app.report_picture = (key, self.sheet.snapshot)

    def _field(self, cell, row: int, label: str, var, placeholder: str, width: int, separator: bool) -> ctk.CTkEntry:
        Text(cell, text=label, font=self.fonts.body, text_color=TOKENS["label"], anchor="w").grid(
            row=row, column=0, padx=(12, 8), pady=8, sticky="w"
        )
        entry = ctk.CTkEntry(
            cell,
            textvariable=var,
            font=self.fonts.body,
            width=width,
            height=26,
            corner_radius=5,
            border_width=1,
            border_color=TOKENS["field_border"],
            fg_color=TOKENS["sheet_field"],
            text_color=TOKENS["label"],
            placeholder_text=placeholder,
            placeholder_text_color=TOKENS["tertiary"],
        )
        entry.grid(row=row, column=1, padx=(0, 12), pady=8, sticky="e")
        entry.bind("<FocusIn>", lambda _e, w=entry: w.configure(border_color=TOKENS["focus"]), add="+")
        entry.bind("<FocusOut>", lambda _e, w=entry: w.configure(border_color=TOKENS["field_border"]), add="+")
        if separator:
            Hairline(cell, TOKENS["sheet_box_border"]).grid(row=row + 1, column=0, columnspan=2, padx=12, sticky="ew")
        return entry

    def _build_layout(self, body: ctk.CTkFrame) -> None:
        f = self.fonts
        Text(body, text="New report", font=f.headline, text_color=TOKENS["label"], anchor="w").grid(
            row=0, column=0, padx=20, pady=(18, 2), sticky="w"
        )
        Text(
            body,
            text="Counts visits per department for the dates you choose.",
            font=f.callout,
            text_color=TOKENS["secondary"],
            anchor="w",
        ).grid(row=1, column=0, padx=20, pady=(0, 12), sticky="w")

        self.start_var = ctk.StringVar()
        self.end_var = ctk.StringVar()
        self.name_var = ctk.StringVar()

        form = Box(body, fill=TOKENS["sheet_box"], border=TOKENS["sheet_box_border"])
        form.grid(row=2, column=0, padx=20, sticky="ew")
        form.body.grid_columnconfigure(0, weight=1)
        self.start_entry = self._field(form.body, 0, "From", self.start_var, "YYYY-MM-DD", 140, True)
        self.end_entry = self._field(form.body, 2, "To", self.end_var, "YYYY-MM-DD", 140, True)
        self.name_entry = self._field(form.body, 4, "File name", self.name_var, "Report name", 260, False)

        # One line of help that turns into the error message; two lines tall so
        # the sheet never changes size.
        self.message = Text(
            body,
            text=self.NOTE,
            font=f.footnote,
            text_color=TOKENS["secondary"],
            anchor="nw",
            justify="left",
            wraplength=390,
            height=32,
        )
        self.message.grid(row=3, column=0, padx=24, pady=(8, 0), sticky="ew")

        buttons = ctk.CTkFrame(body, fg_color="transparent")
        buttons.grid(row=4, column=0, padx=20, pady=(6, 18), sticky="e")
        self.buttons = (
            push_button(buttons, f, "Cancel", self.cancel, width=90),
            push_button(buttons, f, "Create", self._handle_submit, default=True, width=90),
        )
        self.buttons[0].grid(row=0, column=0, padx=(0, 10))
        self.buttons[1].grid(row=0, column=1)

    def _clear_error(self) -> None:
        self.message.configure(text=self.NOTE, text_color=TOKENS["secondary"])
        for entry in (self.start_entry, self.end_entry, self.name_entry):
            entry.configure(text_color=TOKENS["label"])

    def _show_error(self, message: str, *invalid_entries: ctk.CTkEntry) -> None:
        self.message.configure(text=message, text_color=TOKENS["red"])
        for entry in invalid_entries:
            entry.configure(text_color=TOKENS["red"])
        if invalid_entries:
            invalid_entries[0].focus_set()
        self.sheet.shake()

    def _handle_submit(self) -> None:
        if self.sheet is None or self.sheet.closing:
            return
        start_raw = self.start_var.get().strip()
        end_raw = self.end_var.get().strip()
        raw_name = self.name_var.get().strip()

        try:
            start_date = date.fromisoformat(start_raw)
        except ValueError:
            self._show_error("Enter the From date as YYYY-MM-DD, for example 2026-12-01.", self.start_entry)
            return

        try:
            end_date = date.fromisoformat(end_raw)
        except ValueError:
            self._show_error("Enter the To date as YYYY-MM-DD, for example 2026-12-31.", self.end_entry)
            return

        for day, entry, which in ((start_date, self.start_entry, "From"), (end_date, self.end_entry, "To")):
            if not 2000 <= day.year <= 2099:
                self._show_error(f"Check the {which} year. Use a year from 2000 to 2099.", entry)
                return

        if start_date > end_date:
            self._show_error(
                "The From date is after the To date. Swap them or pick a later To date.",
                self.start_entry,
                self.end_entry,
            )
            return

        if (end_date - start_date).days > self.MAX_DAYS:
            self._show_error("Choose dates no more than 10 years apart.", self.start_entry, self.end_entry)
            return

        if not raw_name:
            self._show_error("Enter a file name for the report.", self.name_entry)
            return

        if any(ord(ch) < 32 for ch in raw_name):
            self._show_error("Remove tabs and line breaks from the file name.", self.name_entry)
            return

        if any(ch in raw_name for ch in '<>:/\\|?*"'):
            self._show_error('Remove these characters from the file name: < > : / \\ | ? * "', self.name_entry)
            return

        if raw_name in {".", ".."} or raw_name.endswith((" ", ".")):
            self._show_error("Remove the space or full stop at the end of the file name.", self.name_entry)
            return

        if raw_name.split(".", 1)[0].rstrip(" ").upper() in WINDOWS_RESERVED_NAMES:
            self._show_error("Windows reserves that name. Choose a different file name.", self.name_entry)
            return

        if not raw_name.lower().endswith(".xlsx"):
            raw_name += ".xlsx"

        if not raw_name[:-5].strip(" ."):
            self._show_error("Enter a file name before .xlsx.", self.name_entry)
            return

        output_path = RECORD_DIR / raw_name
        if len(str(output_path)) > 250:
            self._show_error("Use a shorter file name.", self.name_entry)
            return
        try:
            taken = output_path.exists()
        except (OSError, ValueError):
            self._show_error("That file name can't be used. Choose a different one.", self.name_entry)
            return
        if taken:
            self._show_error("A report with that name already exists. Choose a different file name.", self.name_entry)
            return

        def submit() -> None:
            self.on_closed()
            self.on_submit(start_date, end_date, output_path)

        self._dismiss(then=submit)


class SettingsSheet:
    """Settings, shown as a sheet. Choices apply when it closes with Done.

    The form can be made ahead of time; ``open`` shows it. Each form opens once.
    """

    def __init__(
        self,
        app: LibraryRegisterApp,
        on_apply: Callable[[dict[str, str]], None],
        on_closed: Callable[[], None],
    ) -> None:
        self.app = app
        self.fonts = app.fonts
        self.on_apply = on_apply
        self.on_closed = on_closed
        self.sheet: Sheet | None = None
        self.content = Sheet.make_content(app)
        self._build_layout(self.content)

    def open(self, settings: dict[str, str], anchor: tk.Misc | None = None) -> None:
        self.zoom.set(settings["zoom"])
        self.appearance.set(settings["appearance"])
        self.animations.set(settings["animations"])
        self.sheet = Sheet(self.app, anchor=anchor, on_cancel=self.cancel, on_confirm=self.done, content=self.content)
        self.sheet.present(focus=self.zoom)

    def cancel(self) -> None:
        if self.sheet is not None and not self.sheet.closing:
            self._dismiss(then=self.on_closed)

    def done(self) -> None:
        if self.sheet is None or self.sheet.closing:
            return
        chosen = {"zoom": self.zoom.get(), "appearance": self.appearance.get(), "animations": self.animations.get()}

        def apply() -> None:
            self.on_closed()
            self.on_apply(chosen)

        self._dismiss(then=apply)

    def _dismiss(self, then: Callable[[], None]) -> None:
        for button in self.buttons:
            button._on_leave()
        self.sheet.dismiss(then=then)

    def _choice(self, cell, row: int, label: str, values: tuple[str, ...], separator: bool) -> ctk.CTkSegmentedButton:
        Text(cell, text=label, font=self.fonts.body, text_color=TOKENS["label"], anchor="w").grid(
            row=row, column=0, padx=(12, 8), pady=8, sticky="w"
        )
        choice = ctk.CTkSegmentedButton(
            cell,
            values=list(values),
            font=self.fonts.callout,
            width=246,
            height=24,
            dynamic_resizing=False,
            corner_radius=CONTROL_CORNER,
            fg_color=TOKENS["segment_track"],
            unselected_color=TOKENS["segment_track"],
            unselected_hover_color=TOKENS["segment_hover"],
            selected_color=TOKENS["segment_selected"],
            selected_hover_color=TOKENS["segment_selected"],
            text_color=TOKENS["label"],
        )
        choice.grid_columnconfigure(tuple(range(len(values))), weight=1, uniform="segment")  # equal segments
        choice.grid(row=row, column=1, padx=(0, 12), pady=8, sticky="e")
        keyboard_choice(choice)
        if separator:
            Hairline(cell, TOKENS["sheet_box_border"]).grid(row=row + 1, column=0, columnspan=2, padx=12, sticky="ew")
        return choice

    def _build_layout(self, body: ctk.CTkFrame) -> None:
        f = self.fonts
        Text(body, text="Settings", font=f.headline, text_color=TOKENS["label"], anchor="w").grid(
            row=0, column=0, padx=20, pady=(18, 2), sticky="w"
        )
        Text(
            body,
            text="Saved for you on this computer.",
            font=f.callout,
            text_color=TOKENS["secondary"],
            anchor="w",
        ).grid(row=1, column=0, padx=20, pady=(0, 12), sticky="w")

        form = Box(body, fill=TOKENS["sheet_box"], border=TOKENS["sheet_box_border"])
        form.grid(row=2, column=0, padx=20, sticky="ew")
        form.body.grid_columnconfigure(0, weight=1)
        self.zoom = self._choice(form.body, 0, "Display", tuple(ZOOMS), True)
        self.appearance = self._choice(form.body, 2, "Appearance", tuple(APPEARANCES), True)
        self.animations = self._choice(form.body, 4, "Animations", ANIMATIONS, False)

        Text(
            body,
            text=f"Auto follows your {_system_name()} settings.",
            font=f.footnote,
            text_color=TOKENS["secondary"],
            anchor="w",
        ).grid(row=3, column=0, padx=24, pady=(8, 0), sticky="ew")

        buttons = ctk.CTkFrame(body, fg_color="transparent")
        buttons.grid(row=4, column=0, padx=20, pady=(14, 18), sticky="e")
        self.buttons = (
            push_button(buttons, f, "Cancel", self.cancel, width=90),
            push_button(buttons, f, "Done", self.done, default=True, width=90),
        )
        self.buttons[0].grid(row=0, column=0, padx=(0, 10))
        self.buttons[1].grid(row=0, column=1)


class DayGrid(tk.Canvas):
    """A month of days, Monday first. Days with visits can be clicked."""

    WEEKDAYS = ("Mo", "Tu", "We", "Th", "Fr", "Sa", "Su")
    HEAD = 22  # weekday row, logical px
    ROW = 32
    PILL = (36, 30)

    def __init__(self, parent, on_choose: Callable[[date], None]) -> None:
        super().__init__(parent, highlightthickness=0, bd=0)
        self.on_choose = on_choose
        self.month = date.today().replace(day=1)
        self.days: set[date] = set()
        self.chosen: date | None = None
        self.hovered: date | None = None
        self._pills: dict[str, object] = {}
        family = _ui_family()
        self._plain = tkinter.font.Font(family=family)
        if family == UI_FAMILY and SEMIBOLD_FAMILY in _families():
            self._strong = tkinter.font.Font(family=SEMIBOLD_FAMILY)
        else:
            self._strong = tkinter.font.Font(family=family, weight="bold")
        self._small = tkinter.font.Font(family=family)
        self.bind("<Configure>", lambda _e: self._draw(), add="+")
        self.bind("<Motion>", self._motion, add="+")
        self.bind("<Leave>", lambda _e: self._set_hover(None), add="+")
        self.bind("<ButtonRelease-1>", self._click, add="+")
        self.ring = False
        FocusRing.add(self, self._show_ring)
        for sequence, step in (("<Left>", -1), ("<Right>", 1), ("<Up>", -7), ("<Down>", 7)):
            self.bind(sequence, lambda _e, s=step: self._key(s), add="+")
        self.restyle()
        ctk.AppearanceModeTracker.add(self.restyle, self)
        self._rescale = lambda *_scales: self.restyle()
        ctk.ScalingTracker.add_widget(self._rescale, self)
        self.bind("<Destroy>", self._forget, add="+")

    def _forget(self, event) -> None:
        if event.widget is self:
            ctk.AppearanceModeTracker.remove(self.restyle)
            ctk.ScalingTracker.remove_widget(self._rescale, self)

    def restyle(self, _mode=None) -> None:
        """Colours and sizes, which follow the appearance and the display size."""
        self.scale = ctk.ScalingTracker.get_widget_scaling(self)
        self._plain.configure(size=-round(12 * self.scale))
        self._strong.configure(size=-round(13 * self.scale))
        self._small.configure(size=-round(11 * self.scale))
        self.configure(bg=_pick(TOKENS["sheet_box"]), height=round((self.HEAD + 6 * self.ROW) * self.scale))
        self._pills.clear()
        self._draw()

    def show(self, month: date, days: set[date], chosen: date | None) -> None:
        self.month, self.days, self.chosen = month, days, chosen
        self._draw()

    # -- drawing ----------------------------------------------------------
    def _centre(self, index: int) -> tuple[float, float]:
        column_w = self.winfo_width() / 7
        return column_w * (index % 7 + 0.5), (self.HEAD + self.ROW * (index // 7 + 0.5)) * self.scale

    def _day_at(self, x: int, y: int) -> date | None:
        width = self.winfo_width()
        top = y - self.HEAD * self.scale
        if width < 2 or top < 0 or not 0 <= x < width:
            return None
        row, column = int(top // (self.ROW * self.scale)), int(x // (width / 7))
        if row > 5:
            return None
        start = self.month - timedelta(days=self.month.weekday())
        day = start + timedelta(days=row * 7 + column)
        return day if day.month == self.month.month and day in self.days else None

    def _pill(self, tone: str):
        """A rounded day highlight in ``tone``; "ring" is the keyboard focus mark around one."""
        picture = self._pills.get(tone)
        if picture is None:
            grow = self._ring_gap() if tone == "ring" else 0
            w, h = (round(v * self.scale) + 2 * grow for v in self.PILL)
            if tone == "ring":
                shape = _rounded(w, h, CONTROL_CORNER * self.scale + grow, _pick(TOKENS["sheet_box"]),
                                 _pick(TOKENS["focus"]), max(1, round(2 * self.scale)))
            else:
                shape = _rounded(w, h, CONTROL_CORNER * self.scale, _pick(TOKENS[tone]), None, 0)
            picture = self._pills[tone] = ImageTk.PhotoImage(shape, master=self)
        return picture

    def _ring_gap(self) -> int:
        return round(4 * self.scale)

    def _draw(self) -> None:
        self.delete("all")
        if self.winfo_width() < 2:
            return
        secondary, tertiary = _pick(TOKENS["secondary"]), _pick(TOKENS["tertiary"])
        for column, name in enumerate(self.WEEKDAYS):
            x, _y = self._centre(column)
            self.create_text(x, self.HEAD * self.scale / 2, text=name, fill=secondary, font=self._small)
        start = self.month - timedelta(days=self.month.weekday())
        today = date.today()
        for index in range(42):
            day = start + timedelta(days=index)
            if day.month != self.month.month:
                continue
            x, y = self._centre(index)
            if day == self.chosen:
                if self.ring:
                    self._highlight(x, y, "ring", "ring")
                self._highlight(x, y, "accent_pressed" if day == self.hovered else "accent", "pill")
                colour = _pick(TOKENS["on_accent"])
            elif day == self.hovered:
                self._highlight(x, y, "segment_hover", "pill")
                colour = _pick(TOKENS["label"])
            elif day in self.days:
                colour = _pick(TOKENS["accent" if day == today else "label"])
            else:
                colour = tertiary
            font = self._strong if day in self.days else self._plain
            self.create_text(x, y, text=str(day.day), fill=colour, font=font)

    def _highlight(self, x: float, y: float, tone: str, tag: str) -> None:
        self.create_image(round(x), round(y), image=self._pill(tone), tags=tag)

    # -- input ------------------------------------------------------------
    def _motion(self, event) -> None:
        self._set_hover(self._day_at(event.x, event.y))

    def _set_hover(self, day: date | None) -> None:
        if day != self.hovered:
            self.hovered = day
            self.configure(cursor="hand2" if day is not None and sys.platform != "darwin" else "")
            self._draw()

    def _click(self, event) -> None:
        day = self._day_at(event.x, event.y)
        if day is not None:
            self.on_choose(day)

    def _show_ring(self, on: bool) -> None:
        if on != self.ring:
            self.ring = on
            self._draw()

    def _key(self, step: int) -> str:
        """Arrow keys: the day with visits before or after, or about a week away."""
        FocusRing.use_keyboard(self)
        days = sorted(self.days)
        if not days:
            return "break"
        here = self.chosen or self.month
        target = here + timedelta(days=step)
        if step < 0:
            earlier = [day for day in days if day <= target]
            day = earlier[-1] if earlier else None
        else:
            later = [day for day in days if day >= target]
            day = later[0] if later else None
        if day is not None and day != self.chosen:
            self.on_choose(day)
        return "break"


class DaySheet:
    """A month calendar, shown as a sheet, for picking a day that has visits.

    The form can be made ahead of time; ``open`` shows it. Each form opens once.
    """

    def __init__(self, app: LibraryRegisterApp, on_pick: Callable[[date], None], on_closed: Callable[[], None]) -> None:
        self.app = app
        self.fonts = app.fonts
        self.on_pick = on_pick
        self.on_closed = on_closed
        self.sheet: Sheet | None = None
        self.days: set[date] = set()
        self.chosen: date | None = None
        self.month = date.today().replace(day=1)
        self.content = Sheet.make_content(app)
        self._build_layout(self.content)

    def open(self, days: list[date], chosen: date | None, anchor: tk.Misc | None = None) -> None:
        self.days = set(days)
        self.chosen = chosen
        self.first = min(days).replace(day=1) if days else self.month
        self.last = max(days).replace(day=1) if days else self.month
        self.month = (chosen or date.today()).replace(day=1)
        self._show_month()
        self.sheet = Sheet(self.app, anchor=anchor, on_cancel=self.cancel, on_confirm=self.done, content=self.content)
        self.sheet.present(focus=self.grid)

    def cancel(self) -> None:
        if self.sheet is not None and not self.sheet.closing:
            self._dismiss(then=self.on_closed)

    def done(self) -> None:
        if self.sheet is None or self.sheet.closing:
            return
        self._dismiss(then=self.on_closed)
        if self.chosen is not None:
            self.on_pick(self.chosen)

    def _dismiss(self, then: Callable[[], None]) -> None:
        for button in self.buttons:
            button._on_leave()
        self.sheet.dismiss(then=then)

    # -- calendar ---------------------------------------------------------
    def _step_month(self, step: int) -> None:
        month = self.month.month - 1 + step
        target = date(self.month.year + month // 12, month % 12 + 1, 1)
        if self.first <= target <= self.last:
            self.month = target
            self._show_month()

    def _choose(self, day: date) -> None:
        self.chosen = day
        self.month = day.replace(day=1)
        self._show_month()

    def _show_month(self) -> None:
        month = self.month
        self.month_label.configure(text=f"{month:%B %Y}")
        self.earlier.configure(state="normal" if month > self.first else "disabled")
        self.later.configure(state="normal" if month < self.last else "disabled")
        self.grid.show(month, self.days, self.chosen)
        visits = sum(1 for day in self.days if (day.year, day.month) == (month.year, month.month))
        self.note.configure(text=f"Visits on {visits} day{'' if visits == 1 else 's'} this month.")

    def _build_layout(self, body: ctk.CTkFrame) -> None:
        f = self.fonts
        Text(body, text="Choose a day", font=f.headline, text_color=TOKENS["label"], anchor="w").grid(
            row=0, column=0, padx=20, pady=(18, 2), sticky="w"
        )
        Text(
            body,
            text="Shows that day's visits.",
            font=f.callout,
            text_color=TOKENS["secondary"],
            anchor="w",
        ).grid(row=1, column=0, padx=20, pady=(0, 12), sticky="w")

        box = Box(body, fill=TOKENS["sheet_box"], border=TOKENS["sheet_box_border"])
        box.grid(row=2, column=0, padx=20, sticky="ew")
        cell = box.body

        top = ctk.CTkFrame(cell, fg_color="transparent")
        top.grid(row=0, column=0, padx=8, pady=(8, 4), sticky="ew")
        top.grid_columnconfigure(0, weight=1)
        self.month_label = Text(top, text="", font=f.headline, text_color=TOKENS["label"], anchor="w")
        self.month_label.grid(row=0, column=0, padx=(6, 0), sticky="w")
        self.earlier = arrow_button(top, f, "chevron_left", "<", lambda: self._step_month(-1))
        self.earlier.grid(row=0, column=1, padx=(0, 6))
        self.later = arrow_button(top, f, "chevron_right", ">", lambda: self._step_month(1))
        self.later.grid(row=0, column=2)

        self.grid = DayGrid(cell, self._choose)
        self.grid.grid(row=1, column=0, padx=10, pady=(0, 8), sticky="ew")

        self.note = Text(body, text="", font=f.footnote, text_color=TOKENS["secondary"], anchor="w")
        self.note.grid(row=3, column=0, padx=24, pady=(8, 0), sticky="ew")

        buttons = ctk.CTkFrame(body, fg_color="transparent")
        buttons.grid(row=4, column=0, padx=20, pady=(14, 18), sticky="e")
        self.buttons = (
            push_button(buttons, f, "Cancel", self.cancel, width=90),
            push_button(buttons, f, "Show Day", self.done, default=True, width=90),
        )
        self.buttons[0].grid(row=0, column=0, padx=(0, 10))
        self.buttons[1].grid(row=0, column=1)


# ---------------------------------------------------------------------------
# Visits
# ---------------------------------------------------------------------------
VISITOR_TYPES = {"FA": "Faculty", "ST": "Student", "NT": "Non-teaching"}


def _short_time(value: str) -> str:
    """'09:41:07' as '09:41'."""
    return value[:5] if re.fullmatch(r"\d{2}:\d{2}(:\d{2})?", value) else value


def _day_name(day: date) -> str:
    return f"{day:%a} {day.day} {day:%b %Y}"


class VisitsTable(ctk.CTkFrame):
    """A scrolling list of visits with fixed headings; the list fades out where more is hidden."""

    ROW = 28  # row height in points
    FADE = 28  # height of the fade at each edge, in points
    LEVELS = 8  # steps between no fade and full fade

    def __init__(self, parent, columns: tuple, fonts: Fonts) -> None:
        super().__init__(parent, fg_color="transparent", corner_radius=0)
        self.columns = columns
        self.rows: list[tuple[str, ...]] = []
        self.hovered: int | None = None
        self._fades: dict[tuple, object] = {}
        self._wheel_rest = 0.0  # part of a row scrolled but not shown yet
        self._redraw_timer: str | None = None
        self._snap_fades = True
        self._top_fade = Spring(self, lambda _v: self._draw_fades(), response=0.24, damping=1.0, precision=0.01)
        self._bottom_fade = Spring(self, lambda _v: self._draw_fades(), response=0.24, damping=1.0, precision=0.01)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        family = _ui_family()
        self._font = tkinter.font.Font(family=family)
        if family == UI_FAMILY and SEMIBOLD_FAMILY in _families():
            self._heading_font = tkinter.font.Font(family=SEMIBOLD_FAMILY)
        else:
            self._heading_font = tkinter.font.Font(family=family, weight="bold")

        self.head = tk.Canvas(self, highlightthickness=0, bd=0)
        self.head.grid(row=0, column=0, columnspan=2, sticky="ew")
        self.rule = Hairline(self)
        self.rule.grid(row=1, column=0, columnspan=2, sticky="ew")
        self.canvas = tk.Canvas(self, highlightthickness=0, bd=0)
        self.canvas.grid(row=2, column=0, sticky="nsew")
        self.scrollbar = ctk.CTkScrollbar(
            self,
            command=self.canvas.yview,
            width=12,
            fg_color="transparent",
            button_color=TOKENS["push_border"],
            button_hover_color=TOKENS["tertiary"],
        )
        self.scrollbar.grid(row=2, column=1, padx=(2, 0), sticky="ns")
        self.canvas.configure(yscrollcommand=self._scrolled)

        self.canvas.bind("<Configure>", lambda _e: self._schedule_redraw(), add="+")
        self.canvas.bind("<Motion>", self._hover, add="+")
        self.canvas.bind("<Leave>", lambda _e: self._set_hover(None), add="+")
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.canvas.bind(sequence, self._wheel, add="+")
        self.restyle()
        ctk.AppearanceModeTracker.add(self.restyle, self)
        self.bind("<Destroy>", lambda _e: ctk.AppearanceModeTracker.remove(self.restyle), add="+")

    # -- look -------------------------------------------------------------
    def restyle(self, _mode=None) -> None:
        """Colours and sizes, which follow the appearance and the display size."""
        scale = ctk.ScalingTracker.get_widget_scaling(self)
        self._font.configure(size=-round(13 * scale))
        self._heading_font.configure(size=-round(11 * scale))
        self.row_height = round(self.ROW * scale)
        self.fade_height = round(self.FADE * scale)
        self.canvas.configure(bg=_pick(TOKENS["box"]), yscrollincrement=self.row_height)
        self.head.configure(bg=_pick(TOKENS["box"]), height=round(26 * scale))
        self._fades.clear()
        self._redraw()

    def set_rows(self, rows: list[tuple[str, ...]]) -> None:
        self.rows = rows
        self.hovered = None
        self.canvas.yview_moveto(0)
        self._snap_fades = True  # new rows: show the fades as they are, without easing
        self._redraw()

    def _layout(self, width: int) -> list[tuple[int, int, str]]:
        """Give Name the spare room, and keep all columns visible in narrow windows."""
        scale = ctk.ScalingTracker.get_widget_scaling(self)
        pad = min(round(10 * scale), width // 4)
        available = width - 2 * pad
        fixed = sum(round(w * scale) for _c, _h, w, _a in self.columns if w)
        name_width = max(round(110 * scale), available - fixed)
        desired = fixed + name_width
        fit = min(1.0, available / desired)
        offset, spans = 0, []
        for _column, _heading, w, anchor in self.columns:
            left = round(offset * fit)
            offset += round(w * scale) if w else name_width
            spans.append((pad + left, round(offset * fit) - left, anchor))
        return spans

    def _fit(self, text: str, width: int, font: tkinter.font.Font) -> str:
        """``text`` shortened with an ellipsis to fit ``width``."""
        if font.measure(text) <= width:
            return text
        while text and font.measure(text + "…") > width:
            text = text[:-1]
        return text.rstrip() + "…"

    def _schedule_redraw(self) -> None:
        if self._redraw_timer is None:
            self._redraw_timer = self.after(30, self._redraw)

    def _redraw(self) -> None:
        if self._redraw_timer is not None:
            self.after_cancel(self._redraw_timer)
            self._redraw_timer = None
        canvas, head = self.canvas, self.head
        width = canvas.winfo_width()
        if width < 2:
            return
        scale = ctk.ScalingTracker.get_widget_scaling(self)
        inset = round(6 * scale)
        spans = self._layout(width)
        label, secondary = _pick(TOKENS["label"]), _pick(TOKENS["secondary"])

        head.delete("all")
        middle = head.winfo_reqheight() / 2
        for (x, span, anchor), (_c, heading, _w, _a) in zip(spans, self.columns):
            gap = span - inset * 2
            tx = x + span / 2 if anchor == "center" else x
            head.create_text(tx, middle, text=self._fit(heading, gap, self._heading_font), fill=secondary,
                             font=self._heading_font, anchor="center" if anchor == "center" else "w")

        canvas.delete("all")
        stripe = _pick(TOKENS["row_stripe"])
        rh = self.row_height
        for index, row in enumerate(self.rows):
            top = index * rh
            canvas.create_rectangle(inset, top, width - inset, top + rh, width=0,
                                    fill=stripe if index % 2 else _pick(TOKENS["box"]), tags=("fill", f"r{index}"))
            for (x, span, anchor), value in zip(spans, row):
                tx = x + span / 2 if anchor == "center" else x
                canvas.create_text(tx, top + rh / 2, text=self._fit(value, span - inset * 2, self._font), fill=label,
                                   font=self._font, anchor="center" if anchor == "center" else "w")
        canvas.configure(scrollregion=(0, 0, width, max(len(self.rows) * rh, 1)))
        if self.hovered is not None:
            self._paint_row(self.hovered, True)
        self._place_fades()

    # -- fades ------------------------------------------------------------
    def _fade_picture(self, level: int, bottom: bool):
        """The box colour fading to clear, ``level`` of LEVELS strong."""
        width = self.canvas.winfo_width()
        key = (level, bottom, width, _pick(TOKENS["box"]))
        if any(cached[2] != width for cached in self._fades):
            self._fades.clear()  # keep pictures for the current width only
        picture = self._fades.get(key)
        if picture is None:
            height = self.fade_height
            colour = tuple(int(_pick(TOKENS["box"])[i:i + 2], 16) for i in (1, 3, 5))
            strength = level / self.LEVELS
            column = Image.new("RGBA", (1, height))
            for y in range(height):
                t = (y if bottom else height - 1 - y) / max(1, height - 1)
                column.putpixel((0, y), (*colour, round(255 * strength * t * t * (3 - 2 * t))))
            picture = self._fades[key] = ImageTk.PhotoImage(column.resize((width, height)), master=self.canvas)
        return picture

    def _place_fades(self) -> None:
        """Fade in at an edge with more of the list beyond it, and out at one without."""
        canvas = self.canvas
        view_top = canvas.canvasy(0)
        hidden_below = len(self.rows) * self.row_height - (view_top + canvas.winfo_height())
        for spring, target in ((self._top_fade, view_top > 0.5), (self._bottom_fade, hidden_below > 0.5)):
            if self._snap_fades:
                spring.set(float(target))
            else:
                spring.animate_to(float(target))
        if canvas.winfo_height() > 1:
            self._snap_fades = False
        self._draw_fades()

    def _draw_fades(self) -> None:
        canvas = self.canvas
        canvas.delete("fade")
        if not self.rows:
            return
        view_top = canvas.canvasy(0)
        view_height = canvas.winfo_height()
        for spring, bottom in ((self._top_fade, False), (self._bottom_fade, True)):
            level = min(self.LEVELS, round(spring.value * self.LEVELS))
            if level <= 0:
                continue
            y = view_top + view_height - self.fade_height if bottom else view_top
            canvas.create_image(0, y, image=self._fade_picture(level, bottom), anchor="nw", tags=("fade",))


    def _scrolled(self, first: str, last: str) -> None:
        self.scrollbar.set(first, last)
        self._place_fades()

    # -- input ------------------------------------------------------------
    def _wheel(self, event) -> str:
        """Three rows a wheel notch; touchpads scroll by as much as they move."""
        if event.num in (4, 5):
            rows = -3 if event.num == 4 else 3
        elif sys.platform == "darwin":
            rows = -event.delta
        else:
            self._wheel_rest -= event.delta * 3 / 120
            rows = math.trunc(self._wheel_rest)
            self._wheel_rest -= rows
        if rows:
            self.canvas.yview_scroll(rows, "units")
        self._hover(event)
        return "break"

    def _hover(self, event) -> None:
        index = int(self.canvas.canvasy(event.y) // self.row_height)
        self._set_hover(index if 0 <= index < len(self.rows) else None)

    def _set_hover(self, index: int | None) -> None:
        if index == self.hovered:
            return
        if self.hovered is not None:
            self._paint_row(self.hovered, False)
        self.hovered = index
        if index is not None:
            self._paint_row(index, True)

    def _paint_row(self, index: int, hovered: bool) -> None:
        resting = _pick(TOKENS["row_stripe"]) if index % 2 else _pick(TOKENS["box"])
        colour = _pick(TOKENS["row_hover"]) if hovered else resting
        self.canvas.itemconfigure(f"r{index}", fill=colour)


class ReaderClockSheet:
    """One explicit clock adjustment over USB, independent of visit downloads."""

    def __init__(self, app: LibraryRegisterApp) -> None:
        self.app = app
        self.running = False
        body = Sheet.make_content(app)
        f = app.fonts
        Text(body, text="Reader clock", font=f.headline).grid(
            row=0, column=0, padx=20, pady=(14, 0), sticky="w")
        Text(body, text="Connect the reader by USB and close Serial Monitor. "
             "Check this PC’s local time before setting the reader.",
             font=f.body, anchor="w", justify="left", wraplength=390, height=46
             ).grid(row=1, column=0, padx=20, sticky="ew")
        self.pc = Text(body, font=f.headline, anchor="w")
        self.pc.grid(row=2, column=0, padx=20, pady=6, sticky="ew")
        ports = ctk.CTkFrame(body, fg_color="transparent")
        ports.grid(row=3, column=0, padx=20, sticky="ew")
        ports.columnconfigure(0, weight=1)
        self.menu = ctk.CTkOptionMenu(
            ports, values=["Choose USB port"], dynamic_resizing=False, font=f.body,
            dropdown_font=f.body, text_color=TOKENS["label"], fg_color=TOKENS["sheet_field"],
            button_color=TOKENS["accent"], command=self.select)
        self.menu.grid(row=0, column=0, sticky="ew")
        self.refresh = push_button(ports, f, "Refresh", self.load_ports, width=82)
        self.refresh.grid(row=0, column=1, padx=(8, 0))
        self.note = Text(body, font=f.body, height=60, wraplength=390, anchor="w", justify="left")
        self.note.grid(row=4, column=0, padx=20, pady=4, sticky="ew")
        buttons = ctk.CTkFrame(body, fg_color="transparent")
        buttons.grid(row=5, column=0, padx=20, pady=(0, 18), sticky="e")
        self.close = push_button(buttons, f, "Close", self.cancel, width=84)
        self.close.grid(row=0, column=0, padx=10)
        self.submit = push_button(buttons, f, "Set clock", self.save, default=True)
        self.submit.grid(row=0, column=1)
        self.load_ports()
        self.tick()
        self.sheet = Sheet(app, anchor=app.clock_button, on_cancel=self.cancel,
                           on_confirm=self.save, content=body)
        self.sheet.present(focus=self.menu)

    def tick(self) -> None:
        self.pc.configure(text=f"This PC     {datetime.now():%d %b %Y   %H:%M:%S}")
        self.timer = self.app.after(250, self.tick)

    def load_ports(self) -> None:
        try:
            ports = [p.device for p in list_ports.comports() if p.vid is not None]
        except OSError:
            ports = []
        self.ports = sorted(ports)
        self.menu.configure(values=self.ports or ["No USB ports"], state="normal" if ports else "disabled")
        self.menu.set(self.ports[0] if len(ports) == 1 else "Choose USB port" if ports else "No USB ports")
        self.select(self.menu.get())

    def select(self, port: str) -> None:
        self.submit.configure(state="normal" if port in self.ports else "disabled")
        self.note.configure(text="Pause scans while setting the clock. Saved visits won’t change."
                            if self.ports else "Connect the USB data cable, then click Refresh.",
                            text_color=TOKENS["secondary"])

    def cancel(self) -> None:
        if self.running or self.sheet.closing:
            return
        self.app.after_cancel(self.timer)
        self.sheet.dismiss(then=lambda: self.app._set_busy(False))

    def save(self) -> None:
        port = self.menu.get()
        if self.running or self.sheet.closing or port not in self.ports:
            return
        self.running = True
        for control in (self.submit, self.menu, self.close, self.refresh):
            control.configure(state="disabled")
        self.note.configure(text="Checking the reader and verifying the clock…", text_color=TOKENS["secondary"])
        result = Future()

        def worker() -> None:
            try:
                result.set_result(calibrate_reader_clock(port))
            except Exception as exc:
                result.set_exception(exc)

        def finish() -> None:
            if not result.done():
                self.app.after(75, finish)
                return
            self.running = False
            for control in (self.submit, self.menu, self.close, self.refresh):
                control.configure(state="normal")
            try:
                stamp = result.result()
            except (TimeoutError, RuntimeError, ValueError) as exc:
                self.note.configure(text=str(exc), text_color=TOKENS["red"])
            except Exception:
                self.note.configure(text=f"Could not use {port}. Close Serial Monitor and reconnect the reader.",
                                    text_color=TOKENS["red"])
            else:
                self.note.configure(text=f"Verified at {stamp:%H:%M:%S}. The reader clock is running. "
                                    "Close this window to resume syncing.", text_color=TOKENS["label"])

        threading.Thread(target=worker, daemon=True).start()
        finish()


class ClassExportSheet:
    """Export arrivals from the whole selected day, independent of the search box."""

    def __init__(self, app: LibraryRegisterApp) -> None:
        self.app = app
        self.sheet: Sheet | None = None
        self.content = body = Sheet.make_content(app)
        f = app.fonts
        self.title = Text(body, text="Class attendance", font=f.headline)
        self.title.grid(row=0, column=0, padx=20, pady=(16, 0), sticky="w")
        Text(body, text="Counts first arrivals in the time range. End time is excluded.",
             font=f.footnote, text_color=TOKENS["secondary"]).grid(row=1, column=0, padx=20, sticky="w")
        self.menu = ctk.CTkOptionMenu(
            body, values=["Choose a class"], dynamic_resizing=False,
            font=f.body, dropdown_font=f.body, text_color=TOKENS["label"], fg_color=TOKENS["sheet_field"],
            button_color=TOKENS["accent"], command=self.preview,
        )
        self.menu.grid(row=2, column=0, padx=20, pady=(6, 10), sticky="ew")
        times = ctk.CTkFrame(body, fg_color="transparent")
        times.grid(row=3, column=0, padx=20, sticky="ew")
        times.columnconfigure((1, 3), weight=1)
        self.start = tk.StringVar(master=body, value="11:00")
        self.end = tk.StringVar(master=body, value="12:00")
        for col, label, value in ((0, "From", self.start), (2, "To", self.end)):
            Text(times, text=label, font=f.body).grid(row=0, column=col, padx=(0, 8))
            entry = ctk.CTkEntry(times, textvariable=value, font=f.body, width=100, height=28,
                                 fg_color=TOKENS["sheet_field"], border_color=TOKENS["field_border"],
                                 border_width=1, text_color=TOKENS["label"])
            entry.grid(row=0, column=col + 1, sticky="ew", padx=(0, 20 if col == 0 else 0))
        self.message = Text(body, font=f.body, height=52, wraplength=395, anchor="w", justify="left")
        self.message.grid(row=4, column=0, padx=20, pady=6, sticky="ew")
        buttons = ctk.CTkFrame(body, fg_color="transparent")
        buttons.grid(row=5, column=0, padx=20, pady=(0, 18), sticky="e")
        self.cancel_button = push_button(buttons, f, "Cancel", self.cancel, width=90)
        self.cancel_button.grid(row=0, column=0, padx=10)
        self.submit = push_button(buttons, f, "Save Excel…", self.save, default=True)
        self.submit.grid(row=0, column=1)

    def open(self, anchor, day, rows, source, roster) -> None:
        # Prepare only the controls ahead of time. Always use the freshly checked day and roster.
        self.source, self.roster = source, roster
        self.day, self.rows = day, rows
        self.title.configure(text=f"Class attendance   ·   {day:%d %b %Y}")
        groups = sorted({group for row in rows if (group := student_class(row))})
        self.choices = {f"{d}   /   Year {y}   /   Section {s}": (d, y, s) for d, y, s in groups}
        self.menu.configure(values=list(self.choices) or ["No classes available"],
                            state="normal" if groups else "disabled")
        self.menu.set("Choose a class" if groups else "No classes available")
        self.traces = [(var, var.trace_add("write", self.preview)) for var in (self.start, self.end)]
        self.preview()
        self.sheet = Sheet(self.app, anchor=anchor, on_cancel=self.cancel, on_confirm=self.save, content=self.content)
        self.sheet.present(focus=self.menu)

    def cancel(self) -> None:
        if self.sheet is not None and not self.sheet.closing:
            for var, trace in self.traces:
                var.trace_remove("write", trace)
            for button in (self.cancel_button, self.submit):
                button._on_leave()
            self.sheet.dismiss(then=self.app._on_class_sheet_closed)

    def preview(self, *_args):
        self.submit.configure(state="disabled", fg_color=TOKENS["push"], text_color_disabled=TOKENS["secondary"])
        group = self.choices.get(self.menu.get())
        if not group:
            note = ("Uses recorded sections first, then the roster for missing sections."
                    if self.choices else "No classes found. Check the student cards or add missing sections to "
                    "student_sections.csv, then reopen Visits.")
            self.message.configure(text=note, text_color=TOKENS["secondary"])
            return
        start, end = self.start.get().strip(), self.end.get().strip()
        try:
            students, missing = class_arrivals(self.rows, self.day, group, start, end)
        except ValueError as exc:
            self.message.configure(text=str(exc), text_color=TOKENS["red"])
            return
        note = f"{len(students)} unique student{'s' if len(students) != 1 else ''}"
        if missing:
            note += f"\n{missing} missing class details in this window. Check the roster."
        self.message.configure(text=note, text_color=TOKENS["label"])
        self.submit.configure(state="normal", fg_color=TOKENS["accent"])
        return group, start, end

    def save(self) -> None:
        if self.sheet is None or self.sheet.closing or not (selection := self.preview()):
            return
        group, start, end = selection
        label = re.sub(r"[^a-zA-Z0-9_-]", "_", "_".join(group))
        filename = f"Attendance_{label}_{self.day}_{start.replace(':', '')}-{end.replace(':', '')}.xlsx"
        target = filedialog.asksaveasfilename(parent=self.app, title="Save class attendance",
                                            initialdir=str(RECORD_DIR), initialfile=filename,
                                            defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")])
        if not target:
            return
        path = Path(target)
        if path.suffix.lower() != ".xlsx" or path.parent.resolve() in (RAW_DIR.resolve(), EXCEL_DIR.resolve()):
            self.message.configure(text="Save an .xlsx file outside the daily data folders.", text_color=TOKENS["red"])
            return
        try:
            if class_export_rows(self.source, self.roster) != self.rows:
                raise ValueError("Visits or sections changed. Cancel and reopen Export class.")
            save_class_attendance(path, self.rows, self.day, group, start, end)
        except (OSError, ValueError, csv.Error, IllegalCharacterError) as exc:
            self.message.configure(text=f"Could not save attendance. {exc}", text_color=TOKENS["red"])
            return
        self.cancel()
        self.app.set_status(f"Saved class attendance to {path}", level="success")


class VisitsPage(ctk.CTkFrame):
    """Visits synced from the reader: today's, or any earlier day's."""

    SECTION_ROSTER = BASE_DIR / "student_sections.csv"
    COLUMNS = (  # id, heading, width (the name takes the rest), anchor
        ("name", "Name", 0, "w"),
        ("usn", "USN / roll no", 116, "w"),
        ("department", "Department", 102, "w"),
        ("section", "Section", 68, "center"),
        ("type", "Type", 84, "w"),
        ("in", "In", 56, "center"),
        ("out", "Out", 100, "center"),
    )

    def __init__(self, parent, app: LibraryRegisterApp) -> None:
        super().__init__(parent, fg_color="transparent")
        self.app = app
        f = app.fonts
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)
        self.days: dict[date, Path] = {}
        self.day: date | None = None  # the day History shows
        self.problem: Notice | None = None

        self.header = app._build_header(
            self,
            "icon_indigo",
            "groups",
            "V",
            "Visits",
            "Review visits saved on this PC. Choose History to check an earlier day.",
        )

        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.grid(row=1, column=0, pady=(20, 0), sticky="ew")
        bar.grid_columnconfigure(1, weight=1)
        self.tabs = ctk.CTkSegmentedButton(
            bar,
            values=["Today", "History"],
            command=lambda _value: self.show(),
            font=f.callout,
            width=180,
            height=26,
            dynamic_resizing=False,
            corner_radius=CONTROL_CORNER,
            fg_color=TOKENS["segment_track"],
            unselected_color=TOKENS["segment_track"],
            unselected_hover_color=TOKENS["segment_hover"],
            selected_color=TOKENS["segment_selected"],
            selected_hover_color=TOKENS["segment_selected"],
            text_color=TOKENS["label"],
        )
        self.tabs.grid_columnconfigure((0, 1), weight=1, uniform="segment")
        self.tabs.set("Today")
        keyboard_choice(self.tabs)
        self.tabs.grid(row=0, column=0, sticky="w")

        self.nav = ctk.CTkFrame(bar, fg_color="transparent")
        self.nav.grid(row=0, column=1, padx=8)
        self.earlier = arrow_button(self.nav, f, "chevron_left", "<", lambda: self._move(-1))
        self.earlier.grid(row=0, column=0)
        self.day_button = ctk.CTkButton(
            self.nav,
            text="",
            font=f.headline,
            width=136,
            height=26,
            corner_radius=CONTROL_CORNER,
            fg_color="transparent",
            hover_color=TOKENS["segment_hover"],
            text_color=TOKENS["label"],
            command=self._choose_day,
        )
        self.day_button.grid(row=0, column=1, padx=4)
        self.later = arrow_button(self.nav, f, "chevron_right", ">", lambda: self._move(1))
        self.later.grid(row=0, column=2)
        self.nav.grid_remove()

        self.search = ctk.CTkEntry(
            bar,
            font=f.body,
            width=150,
            height=26,
            corner_radius=CONTROL_CORNER,
            border_width=1,
            border_color=TOKENS["field_border"],
            fg_color=TOKENS["box"],
            text_color=TOKENS["label"],
            placeholder_text="Search name or USN",
            placeholder_text_color=TOKENS["tertiary"],
        )
        self.search.grid(row=0, column=2, sticky="e")
        for sequence in ("<KeyRelease>", "<<Paste>>", "<<Cut>>", "<ButtonRelease-2>"):
            self.search.bind(sequence, lambda _e: self.after_idle(self._search_changed), add="+")
        self.search._entry.configure(takefocus=lambda _name: 1 if FocusRing.in_view(self.search) else 0)
        self._searched = ""

        info = ctk.CTkFrame(self, fg_color="transparent")
        info.grid(row=2, column=0, padx=4, pady=(12, 6), sticky="ew")
        info.grid_columnconfigure(0, weight=1)
        self.summary = Text(info, text="", font=f.callout, text_color=TOKENS["secondary"], anchor="w",
                            justify="left", height=36)
        self.summary.grid(row=0, column=0, sticky="ew")
        self.summary.bind("<Configure>", lambda e: self.summary.configure(
            wraplength=max(1, int(e.width / ctk.ScalingTracker.get_widget_scaling(self)))))
        self.export = push_button(info, f, "Export class…", self._export_class, width=124)
        self.missing_day: date | None = None
        self.missing = push_button(info, f, "No tap-out", self._toggle_missing, width=120)
        self.missing.grid(row=0, column=1, padx=(8, 0))
        self.missing.grid_remove()
        self.export.grid(row=0, column=2, padx=(8, 0))

        self.table_box = Box(self)
        self.table_box.grid(row=3, column=0, pady=(0, 16), sticky="nsew")
        self.table_box.grid_rowconfigure(0, weight=1)
        self.table_box.body.grid(sticky="nsew")
        self.table_box.body.grid_rowconfigure(0, weight=1)
        self.table = VisitsTable(self.table_box.body, self.COLUMNS, f)
        self.table.grid(row=0, column=0, padx=0, pady=(2, 6), sticky="nsew")
        self._at_midnight()

    def _at_midnight(self) -> None:
        """Move Today on to the new day while the page is open."""
        now = datetime.now()
        if getattr(self, "_date", None) not in (None, now.date()) and self.app.current_step == self.app.VISITS:
            self.refresh()
        self._date = now.date()
        tomorrow = datetime.combine(now.date() + timedelta(days=1), datetime.min.time())
        wait = (tomorrow - now).total_seconds() + 1
        self.after(round(min(wait, 3600) * 1000), self._at_midnight)

    def groups(self) -> list[tuple[list[tk.Misc], tuple[str, str]]]:
        """What fades in when the page is shown."""
        return [
            (self.header, TOKENS["box"]),
            ([self.tabs, self.nav, self.search, self.summary], TOKENS["content"]),
        ]

    def restyle(self) -> None:
        self.table.restyle()

    # -- data -------------------------------------------------------------
    def refresh(self) -> None:
        """Look for visit files again and show the chosen day."""
        days = {}
        for path in RAW_DIR.glob("*.csv"):
            day = parse_daily_filename(path.name)
            if day is not None:
                days[day] = path
        self.days = dict(sorted(days.items()))
        if self.day not in self.days:
            self.day = next(reversed(self.days), None)
        self.show()

    def _toggle_missing(self) -> None:
        self.missing_day = self.day if self.missing_day is None else None
        self.show()

    def _search_changed(self) -> None:
        if self.search.get() != self._searched:
            self._searched = self.search.get()
            self.show()

    def _export_class(self) -> None:
        app = self.app
        if app.is_busy or app.class_sheet or app.report_sheet or app.settings_sheet or app.day_sheet:
            return
        if not self.export_rows:
            return
        source = self.days[self.export_day]
        try:
            rows = class_export_rows(source, self.SECTION_ROSTER)
        except (OSError, ValueError, csv.Error) as exc:
            app.set_status(f"Cannot export class attendance. {exc}", level="warning")
            return
        if rows != self.export_rows:
            self.show()
            app.set_status("Visits or sections changed. Check the updated list and click Export class again.",
                           level="warning")
            return
        app._finish_page_change()
        self.export._on_leave()
        app.class_sheet = app._next_class_sheet or ClassExportSheet(app)
        app._next_class_sheet = None
        app.class_sheet.open(self.export, self.export_day, rows, source, self.SECTION_ROSTER)

    def _choose_day(self) -> None:
        """Pick the day to show from a calendar."""
        self.app.open_day_sheet(list(self.days), self.day, self.day_button, self._show_day)

    def _show_day(self, day: date) -> None:
        if day in self.days:
            self.day = day
            self.show()

    def _move(self, step: int) -> None:
        """Show the day with visits before (-1) or after (1) the one shown."""
        days = list(self.days)
        if self.day in days:
            index = days.index(self.day) + step
            if 0 <= index < len(days):
                self.day = days[index]
                self.show()

    def show(self) -> None:
        today = self.tabs.get() == "Today"
        day = date.today() if today else self.day
        self._show_nav(today)
        self.missing.grid_remove()
        if today or day != self.missing_day:
            self.missing_day = None
        self.table.set_rows([])
        self.export_rows = []
        self.export.grid_remove()
        self.summary.configure(text="")

        if not self.days:
            self._problem(
                symbol="inbox",
                colour="icon_grey",
                title="No visits synced yet",
                body="Visits show here after they're synced from the reader.",
                action=("Open Sync Visits", lambda: self.app._on_step_clicked(1)),
            )
            return
        path = self.days.get(day) if day else None
        if path is None:
            self._problem(
                symbol="event_busy",
                colour="icon_grey",
                title="No visits synced for today",
                body="Visits tapped today show here after the next sync. Earlier days are under History.",
                action=("Open Sync Visits", lambda: self.app._on_step_clicked(1)),
            )
            return
        try:
            rows = safe_csv_rows(path)
            copied = datetime.fromtimestamp(path.stat().st_mtime)
        except (OSError, ValueError, csv.Error) as exc:
            self._problem(
                symbol="warning",
                colour="icon_orange",
                title="This day's visit file can't be read",
                body="Check the file in the visits folder. Move it to a safe location before syncing a replacement.",
                details=f"Details: {exc}",
                action=("Show Files", lambda: self.app.open_folder(RAW_DIR)),
            )
            return

        try:
            apply_student_sections(rows, self.SECTION_ROSTER)
        except (OSError, UnicodeError, ValueError, csv.Error) as exc:
            self.app.set_status(f"Could not read section roster: {exc}", level="warning")
            apply_student_sections(rows, None)
        rows.sort(key=lambda row: row["in_time"], reverse=True)
        if rows:
            self.export_day, self.export_rows = day, rows
            self.export.grid()
        missing = sum(not row["out_time"] for row in rows)
        if day < date.today() and missing:
            self.missing.configure(text="Show all visits" if self.missing_day else f"No tap-out ({missing})")
            self.missing.grid()
        else:
            self.missing_day = None
        words = self.search.get().strip().lower().split()
        shown = [
            row for row in rows
            if (self.missing_day is None or not row["out_time"])
            and all(word in f'{row["name"]} {row["roll no/usn no"]} {row["department"]}'.lower() for word in words)
        ]
        count = len(rows)
        visits = f"{count} visit{'' if count == 1 else 's'}"
        last = self.app.last_synced
        verified_today = last is not None and last.date() == date.today()
        if today:
            if verified_today:
                when = f"Last synced at {last:%H:%M}."
                summary = f"{visits} today, {missing} still in the library. {when}"
            else:
                summary = f"{visits} today. Saved copy from {copied:%H:%M}."
                if self.app.sync_attempted:
                    summary += " Today’s file was not verified. Sync again."
        else:
            summary = f"{visits} on {_day_name(day)}."
        if self.missing_day:
            summary = f"No tap-out · {len(shown)} of {count} visits shown."
        elif words:
            summary = f"{len(shown)} of {count} match. " + summary
        self.summary.configure(text=summary)

        if not rows:
            self._problem(
                symbol="event_busy",
                colour="icon_grey",
                title="No visits on this day",
                body="The reader saved a file for this day, but no one tapped in.",
            )
            return
        if not shown:
            self._problem(
                symbol="inbox",
                colour="icon_grey",
                title=f"No visits match “{self.search.get().strip()}”",
                body=("Showing only visits without a tap-out. Try Show all visits." if self.missing_day
                      else "Try part of a name, a USN or a department."),
            )
            return
        self._clear_problem()
        still_in = "In library" if day == date.today() and verified_today else "No tap-out"
        self.table.set_rows([
            (
                row["name"],
                row["roll no/usn no"],
                row["department"],
                row["section"],
                VISITOR_TYPES.get(normalise_type(row["visitor_type"]), row["visitor_type"]),
                _short_time(row["in_time"]),
                _short_time(row["out_time"]) or still_in,
            )
            for row in shown
        ])

    def _show_nav(self, today: bool) -> None:
        if today or self.day is None:
            self.nav.grid_remove()
            return
        self.nav.grid()
        days = list(self.days)
        index = days.index(self.day)
        self.day_button.configure(text=_day_name(self.day))
        self.earlier.configure(state="normal" if index > 0 else "disabled")
        self.later.configure(state="normal" if index < len(days) - 1 else "disabled")

    def _problem(self, **notice) -> None:
        """Say why there's nothing to list, in place of the table."""
        self._clear_problem(keep_hidden=True)
        self.table_box.grid_remove()
        self.problem = Notice(self, self.app.fonts, **notice)
        self.problem.grid(row=3, column=0, sticky="new")

    def _clear_problem(self, keep_hidden: bool = False) -> None:
        if self.problem is not None:
            self.problem.destroy()
            self.problem = None
        if not keep_hidden:
            self.table_box.grid()


# ---------------------------------------------------------------------------
# Main window
# ---------------------------------------------------------------------------
class LibraryRegisterApp(ctk.CTk):
    """Main CustomTkinter application window for the Library Register workflow."""

    PAGE_SWAP = 0.28  # when the old page's content has faded and the new page's starts

    VISITS = 4  # page number of the Visits view
    STEPS = {  # title, icon colour, symbol
        1: ("Sync visits", "icon_blue", "sync"),
        2: ("Make Excel files", "icon_green", "table"),
        3: ("Make a report", "icon_orange", "bar_chart"),
    }

    def __init__(self) -> None:
        super().__init__()

        self.settings = load_settings()
        self._base_scaling = ctk.ScalingTracker.widget_scaling
        self._zoom = ZOOMS[self.settings["zoom"]]
        if self._zoom != 1.0:
            self._scale_widgets(self._base_scaling * self._zoom)
        ctk.set_appearance_mode(APPEARANCES[self.settings["appearance"]])
        ctk.set_default_color_theme("blue")
        Spring.enabled = _animations_on(self.settings["animations"])

        self.title("Library register")
        self._set_icon()
        width, height = self._window_size(WINDOW_SIZE)
        self.geometry(f"{width}x{height}")
        self.minsize(*self._window_size(WINDOW_MIN))
        self.configure(fg_color=TOKENS["content"])
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        # Show the outline straight away while the window gets ready.
        self._building = True
        self._close_requested = False
        window_scaling = ctk.ScalingTracker.get_window_scaling(self)
        self._launch: LaunchScreen | None = LaunchScreen(self, round(width * window_scaling), round(height * window_scaling))
        self._launch_fade: FadeIn | None = None
        self._launch_reveal = Spring(self, self._show_launch_fade, response=0.5, damping=1.0, precision=0.002)
        self._launch.pump()

        # Application state
        self.connection: serial.Serial | None = None
        self.protocol_client: DeviceProtocol | None = None
        self._last_clock_warning = ""
        self.device_port: str | None = None
        self.synced = False
        self.converted = False
        self.reported = False
        self.last_synced: datetime | None = None  # only when today's file was verified
        self.sync_attempted = False
        self.full_sync = False
        self._sync_timer: str | None = None
        self._sync_poll: str | None = None
        self.current_step = 1
        self.is_busy = False
        self.class_sheet: ClassExportSheet | None = None
        self._next_class_sheet: ClassExportSheet | None = None
        self.report_sheet: ReportSheet | None = None
        self._next_report_sheet: ReportSheet | None = None
        self.settings_sheet: SettingsSheet | None = None
        self._next_settings_sheet: SettingsSheet | None = None
        self.day_sheet: DaySheet | None = None
        self._next_day_sheet: DaySheet | None = None
        self.report_picture: tuple | None = None
        self.status_level = ""

        self.fonts = Fonts()
        MainThreadCleanup.install(self)
        FocusRing.install(self)
        self.sidebar_items: dict[int, SidebarItem] = {}
        self.pages: dict[int, ctk.CTkFrame] = {}
        self.action_buttons: list[ctk.CTkButton] = []
        self.primary_buttons: dict[int, ctk.CTkButton] = {}
        self.default_buttons: list[ctk.CTkButton] = []
        self._notices: dict[int, tuple[Notice, tuple]] = {}
        self._notice_fade: FadeIn | None = None
        self._notice_fading: Notice | None = None
        self._notice_reveal = Spring(self, self._show_notice_fade, response=0.3, damping=1.0, precision=0.002)

        self._build_ui()
        self.show_page(1, animate=False)
        for item in self.sidebar_items.values():
            item.settle()
        self._launch_pump()
        self._fit_launch()
        self.set_status(
            f"Pair '{DEVICE_NAME}' in Windows Bluetooth settings, then click Sync Visits.",
            level="info",
        )
        self._launch_pump()
        _retain_page_on_x11(self)
        self._prepare_report_sheet(early=True)
        self._launch_pump()
        self._prepare_settings_sheet(early=True)
        self._building = False
        self.after(1000, self._prepare_fades)
        if self._close_requested:
            self.after_idle(self._on_close)
        else:
            shown_for = time.perf_counter() - self._launch.started
            self.after(max(1, round((LaunchScreen.LEAST - shown_for) * 1000)), self._end_launch)
        self.after(800, self._prepare_report_sheet)
        self.after(1600, self._prepare_day_sheet)

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------
    # ------------------------------------------------------------------
    # Launch
    # ------------------------------------------------------------------
    def _launch_pump(self) -> None:
        if self._launch is not None:
            self._launch.pump()

    def _launch_groups(self) -> list[tuple[list[tk.Misc], tuple[str, str]]]:
        """What fades in after the outline: sidebar, page boxes, buttons, status."""
        shown = (ctk.CTkFrame, ctk.CTkLabel, Text, ctk.CTkButton, ctk.CTkSegmentedButton)
        holders = (TOKENS["sidebar"], TOKENS["content"], ("transparent", "transparent"))

        def collect(parent: tk.Misc, plain: list, boxed: list) -> None:
            for child in parent.winfo_children():
                if isinstance(child, Box):
                    collect(child.body, boxed, boxed)
                elif not isinstance(child, shown) or child in self.pages.values() and child is not self.pages[self.current_step]:
                    continue
                elif (
                    type(child) is ctk.CTkFrame
                    and child.winfo_children()
                    and _colour_pair(child.cget("fg_color")) in holders
                ):
                    collect(child, plain, boxed)
                else:
                    plain.append(child)

        sidebar: list = []
        collect(self._sidebar, sidebar, sidebar)
        on_content: list = []
        boxed: list = []
        collect(self.pages[self.current_step], on_content, boxed)
        status: list = []
        collect(self._status_box.body, status, status)
        return [
            (sidebar, TOKENS["sidebar"]),
            (boxed, TOKENS["box"]),
            (on_content, TOKENS["content"]),
            (status, TOKENS["box"]),
        ]

    def _fit_launch(self) -> None:
        """Line the outline's boxes up with the window's."""
        if self._launch is None:
            return
        self.update_idletasks()
        left, top = self.winfo_rootx(), self.winfo_rooty()
        page = self.pages[self.current_step]
        boxes = [child for child in page.winfo_children() if isinstance(child, Box)] + [self._status_box]
        self._launch.fit(
            [(b.winfo_rootx() - left, b.winfo_rooty() - top, b.winfo_width() - 1, b.winfo_height()) for b in boxes]
        )

    def _end_launch(self) -> None:
        """Fade the outline away and the window's content in."""
        launch = self._launch
        if launch is None or launch.on_gone is not None:
            return
        if Spring.enabled:
            self._launch_fade = FadeIn(self._launch_groups(), stagger=0.08)
            self._launch_fade.show(0.0)
        launch.fade_out(self._after_launch)

    def _after_launch(self) -> None:
        self._launch = None
        if self._launch_fade is None:
            return
        self._launch_reveal.set(0.0)
        self._launch_reveal.animate_to(1.0, on_done=self._finish_launch)

    def _show_launch_fade(self, progress: float) -> None:
        if self._launch_fade is not None:
            self._launch_fade.show(progress)

    def _finish_launch(self) -> None:
        """Show the finished window now if it is still appearing."""
        if self._building:
            return
        if self._launch is not None:
            launch, self._launch = self._launch, None
            launch.on_gone = None
            launch.close()
        self._launch_reveal.cancel()
        if self._launch_fade is not None:
            self._launch_fade.show(1.0)
            self._launch_fade = None

    def _build_ui(self) -> None:
        self.grid_columnconfigure(2, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        edge = Hairline(self, TOKENS["box_border"])
        edge.configure(height=0)
        edge.grid(row=0, column=1, sticky="ns")
        self._build_content()

    def _build_sidebar(self) -> None:
        f = self.fonts
        side = self._sidebar = ctk.CTkFrame(self, fg_color=TOKENS["sidebar"], corner_radius=0, width=240)
        side.grid(row=0, column=0, sticky="nsw")
        side.grid_propagate(False)
        side.grid_columnconfigure(0, weight=1)
        side.grid_rowconfigure(6, weight=1)

        brand = ctk.CTkFrame(side, fg_color="transparent")
        brand.grid(row=0, column=0, padx=18, pady=(18, 10), sticky="w")
        try:
            with Image.open(ICON_DIR / "app_icon-64.png") as icon:
                logo = ctk.CTkImage(light_image=icon.copy(), size=(36, 36))
        except OSError:
            logo = None
        if logo:
            Text(brand, image=logo).grid(row=0, column=0, padx=(0, 7))
        Text(brand, text="librarY", font=f.window_title).grid(row=0, column=1)

        reader = ctk.CTkFrame(side, fg_color="transparent")
        reader.grid(row=1, column=0, padx=10, sticky="ew")
        reader.grid_columnconfigure(1, weight=1)
        self.reader_dot = ctk.CTkFrame(reader, width=8, height=8, corner_radius=4, fg_color=TOKENS["tertiary"])
        self.reader_dot.grid(row=0, column=0, padx=(14, 10))
        Text(reader, text="Desk reader", font=f.body, text_color=TOKENS["label"], anchor="w").grid(
            row=0, column=1, sticky="w"
        )
        self.reader_value = Text(reader, text="Not connected", font=f.callout, text_color=TOKENS["secondary"])
        self.reader_value.grid(row=0, column=2, padx=(4, 10))
        self._launch_pump()

        Text(side, text="Steps", font=_font(11, "semibold"), text_color=TOKENS["secondary"], anchor="w").grid(
            row=2, column=0, padx=20, pady=(20, 4), sticky="w"
        )
        steps = ctk.CTkFrame(side, fg_color="transparent")
        steps.grid(row=3, column=0, padx=10, sticky="ew")
        steps.grid_columnconfigure(0, weight=1)
        for index, (step, (label, colour, symbol)) in enumerate(self.STEPS.items()):
            item = SidebarItem(steps, f, label, symbol, str(step), colour, lambda n=step: self._on_step_clicked(n))
            item.grid(row=index, column=0, pady=1, sticky="ew")
            self.sidebar_items[step] = item
            self._launch_pump()

        Text(side, text="View", font=_font(11, "semibold"), text_color=TOKENS["secondary"], anchor="w").grid(
            row=4, column=0, padx=20, pady=(18, 4), sticky="w"
        )
        views = ctk.CTkFrame(side, fg_color="transparent")
        views.grid(row=5, column=0, padx=10, sticky="ew")
        views.grid_columnconfigure(0, weight=1)
        self.visits_item = SidebarItem(views, f, "Visits", "groups", "V", "icon_indigo", self.open_visits)
        self.visits_item.grid(row=0, column=0, pady=1, sticky="ew")

        self.settings_item = SidebarItem(
            side, f, "Settings", "settings", "S", "icon_grey", self.open_settings
        )
        self.settings_item.grid(row=7, column=0, padx=10, pady=(0, 12), sticky="ew")
        self._launch_pump()

    def _build_content(self) -> None:
        content = ctk.CTkFrame(self, fg_color="transparent")
        content.grid(row=0, column=2, sticky="nsew")
        content.grid_columnconfigure(0, weight=1)
        content.grid_rowconfigure(0, weight=1)

        holder = ctk.CTkFrame(content, fg_color="transparent")
        holder.grid(row=0, column=0, padx=32, pady=(24, 24), sticky="nsew")
        holder.grid_columnconfigure(0, weight=1)
        holder.grid_rowconfigure(0, weight=1)

        page_area = ctk.CTkFrame(holder, fg_color="transparent", corner_radius=0)
        page_area.grid(row=0, column=0, sticky="nsew")
        self._page_reveal = Spring(self, self._place_page, response=0.38, damping=1.0, precision=0.002)
        self._page_groups: dict[int, list] = {}
        self._descriptions: list[Text] = []
        self._page_shown: int | None = None
        self._pages_away: dict[int, dict] = {}
        self.bind("<Unmap>", self._on_unmap, add="+")
        self.bind("<Map>", self._on_map, add="+")
        self._page_out: FadeIn | None = None
        self._page_in: FadeIn | None = None

        self.pages[1] = self._build_page(
            page_area,
            step=1,
            title="Sync visits",
            description=(
                f"Pair '{DEVICE_NAME}' in Windows Bluetooth settings. "
                "Sync Visits checks the clock and recent files every minute. Full resync checks every day."
            ),
            folder=RAW_DIR,
            primary=("Sync Visits", self.search_and_sync),
            secondary=("Full resync", lambda: self.search_and_sync(full=True)),
        )
        self._launch_pump()
        self.pages[2] = self._build_page(
            page_area,
            step=2,
            title="Make Excel files",
            description=(
                "Each day becomes a workbook with a visits sheet and a department summary. "
                "Workbooks are updated when synced visits change."
            ),
            folder=EXCEL_DIR,
            primary=("Make Excel Files", self.convert_files),
            secondary=("Sync Again", self.retry_sync),
        )
        self._launch_pump()
        self.pages[3] = self._build_page(
            page_area,
            step=3,
            title="Make a report",
            description=(
                "Counts faculty and student visits per department for the dates you choose, "
                "in the library's daily statistics layout."
            ),
            folder=RECORD_DIR,
            primary=("New Report…", self.open_report_popup),
        )
        self._launch_pump()
        self.visits = VisitsPage(page_area, self)
        self.pages[self.VISITS] = self.visits
        self._page_groups[self.VISITS] = self.visits.groups()
        self._even_headers()

        self._launch_pump()
        self._build_status(holder)

    def _even_headers(self) -> None:
        """Same header height on every page."""
        for label in self._descriptions:
            label.configure(height=1)
        self.update_idletasks()
        tallest = max(label.winfo_reqheight() for label in self._descriptions)
        for label in self._descriptions:
            label.configure(height=math.ceil(tallest / ctk.ScalingTracker.get_widget_scaling(self)))

    def _build_header(
        self, page: ctk.CTkFrame, colour: str, symbol: str, fallback: str, title: str, description: str
    ) -> list[tk.Misc]:
        """A page's header card: large icon, title, one-paragraph description."""
        f = self.fonts
        header = Box(page)
        header.grid(row=0, column=0, sticky="ew")
        header.body.grid_columnconfigure(0, weight=0)
        header.body.grid_columnconfigure(1, weight=1)
        icon = IconTile(header.body, f, symbol, fallback, colour, 48, 11, 32)
        icon.grid(row=0, column=0, rowspan=2, padx=(12, 14), pady=12, sticky="n")
        title_label = Text(header.body, text=title, font=f.pane_title, text_color=TOKENS["label"], anchor="w")
        title_label.grid(row=0, column=1, padx=(0, 12), pady=(12, 2), sticky="w")
        description_label = Text(
            header.body,
            text=description,
            font=f.callout,
            text_color=TOKENS["secondary"],
            anchor="nw",
            justify="left",
            wraplength=CONTENT_WIDTH - 120,
        )
        description_label.grid(row=1, column=1, padx=(0, 12), pady=(0, 12), sticky="nw")
        self._descriptions.append(description_label)
        return [icon, title_label, description_label]

    def _build_page(
        self,
        parent: ctk.CTkFrame,
        *,
        step: int,
        title: str,
        description: str,
        folder: Path,
        primary: tuple[str, Callable[[], None]],
        secondary: tuple[str, Callable[[], None]] | None = None,
    ) -> ctk.CTkFrame:
        f = self.fonts
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)

        _, colour, symbol = self.STEPS[step]
        header = self._build_header(page, colour, symbol, str(step), title, description)

        # Folder box: label, path, Open Folder button.
        folder_label = Text(page, text="Folder", font=f.headline, text_color=TOKENS["label"], anchor="w")
        folder_label.grid(row=1, column=0, padx=4, pady=(22, 6), sticky="w")
        folder_box = Box(page)
        folder_box.grid(row=2, column=0, sticky="ew")
        folder_box.body.grid_columnconfigure(0, weight=1)
        Text(folder_box.body, text="Saved to", font=f.body, text_color=TOKENS["label"], anchor="w").grid(
            row=0, column=0, padx=12, pady=(9, 0), sticky="w"
        )
        path_label = Text(
            folder_box.body,
            text=str(folder),
            font=f.callout,
            text_color=TOKENS["secondary"],
            anchor="w",
            justify="left",
        )
        path_label.grid(row=1, column=0, padx=12, pady=(0, 9), sticky="w")
        open_button = push_button(folder_box.body, f, "Open Folder", lambda p=folder: self.open_folder(p))
        open_button.grid(row=0, column=1, rowspan=2, padx=12)
        folder_box.body.bind(
            "<Configure>",
            lambda e, label=path_label, button=open_button, text=str(folder): _fit_path(label, text, e.width - button.winfo_width()),
            add="+",
        )

        # Actions, right-aligned with the default button last.
        actions = ctk.CTkFrame(page, fg_color="transparent")
        actions.grid(row=4, column=0, pady=(16, 0), sticky="e")
        col = 0
        if step == 1:
            self.clock_button = push_button(actions, f, "Reader clock…", self.open_reader_clock, width=130)
            self.clock_button.grid(row=0, column=col, padx=(0, 10))
            self.action_buttons.append(self.clock_button)
            col += 1
        if secondary:
            secondary_btn = push_button(actions, f, secondary[0], secondary[1])
            secondary_btn.grid(row=0, column=col, padx=(0, 10))
            self.action_buttons.append(secondary_btn)
            col += 1
        primary_btn = push_button(actions, f, primary[0], primary[1], default=True, width=140)
        primary_btn.grid(row=0, column=col)
        self.action_buttons.append(primary_btn)
        self.default_buttons.append(primary_btn)
        self.primary_buttons[step] = primary_btn

        self._page_groups[step] = [
            (header, TOKENS["box"]),
            ([path_label], TOKENS["box"]),
            (list(actions.winfo_children()), TOKENS["content"]),
        ]
        return page

    def _build_status(self, parent: ctk.CTkFrame) -> None:
        f = self.fonts
        box = self._status_box = Box(parent)
        box.grid(row=1, column=0, sticky="ew")
        cell = box.body
        cell.grid_columnconfigure(0, weight=0)
        cell.grid_columnconfigure(1, weight=1)

        dot_holder = ctk.CTkFrame(cell, fg_color="transparent", corner_radius=0, width=16, height=16)
        dot_holder.grid(row=0, column=0, padx=(8, 0), pady=(11, 0), sticky="n")
        self.status_dot = ctk.CTkFrame(dot_holder, width=8, height=8, corner_radius=4, fg_color=TOKENS["accent"])
        self.status_dot.place(relx=0.5, rely=0.5, anchor="center")
        self._dot_pop = Spring(self, self._size_status_dot, value=1.0, response=0.34, damping=0.42, precision=0.01)
        self.status_label = Text(
            cell,
            text="",
            font=f.body,
            text_color=TOKENS["label"],
            anchor="w",
            justify="left",
            wraplength=CONTENT_WIDTH - 40,
        )
        self.status_label.grid(row=0, column=1, padx=(6, 12), pady=8, sticky="w")

        # Shown only while something is running.
        self.progress_bar = ctk.CTkProgressBar(
            cell,
            mode="indeterminate",
            height=3,
            corner_radius=2,
            fg_color=TOKENS["separator"],
            progress_color=TOKENS["accent"],
        )
        self.progress_bar.grid(row=1, column=0, columnspan=2, padx=12, pady=(0, 10), sticky="ew")
        self.progress_bar.grid_remove()

    # ------------------------------------------------------------------
    # State & Navigation Helpers
    # ------------------------------------------------------------------
    def _set_busy(self, busy: bool, *, quiet: bool = False) -> None:
        self._finish_page_change()
        self.is_busy = busy
        state = "disabled" if busy else "normal"
        for btn in self.action_buttons:
            btn.configure(state=state)
            if btn in self.default_buttons:
                btn.configure(fg_color=TOKENS["tertiary"] if busy else TOKENS["accent"])
        self._refresh_stepper_styles()
        if busy and not quiet:
            self._clear_notices()
            self.progress_bar.grid()
            self.progress_bar.start()
        else:
            self.progress_bar.stop()
            self.progress_bar.grid_remove()

    def _show_notice(self, step: int, **notice) -> None:
        """Explain a problem or an empty result on a step's page, above its buttons."""
        self._clear_notice(step)
        box = Notice(self.pages[step], self.fonts, **notice)
        box.grid(row=3, column=0, pady=(16, 0), sticky="ew")
        group = ([box], TOKENS["content"])
        self._notices[step] = (box, group)
        self._page_groups[step].insert(2, group)
        if step == self._page_shown == self.current_step and self._page_in is None and Spring.enabled:
            self._notice_fade, self._notice_fading = FadeIn([group]), box
            self._notice_fade.show(0.0)
            self._notice_reveal.set(0.0)
            self._notice_reveal.animate_to(1.0)

    def _show_notice_fade(self, progress: float) -> None:
        if self._notice_fade is not None:
            self._notice_fade.show(progress)

    def _clear_notice(self, step: int) -> None:
        if step not in self._notices:
            return
        box, group = self._notices.pop(step)
        self._page_groups[step].remove(group)
        if self._notice_fading is box:
            self._notice_reveal.cancel()
            self._notice_fade = self._notice_fading = None
        box.destroy()

    def _clear_notices(self) -> None:
        self._notice_reveal.cancel()
        self._notice_fade = self._notice_fading = None
        for step in list(self._notices):
            self._clear_notice(step)

    def set_status(self, message: str, level: str = "info") -> None:
        if message != self.status_label.cget("text") or level != self.status_level:
            self._dot_pop.set(0.3)
            self._dot_pop.animate_to(1.0)
        self.status_level = level
        self.status_dot.configure(fg_color=TOKENS[STATUS_DOT.get(level, "accent")])
        self.status_label.configure(text=message)

    def _size_status_dot(self, scale: float) -> None:
        diameter = max(2, round(8 * scale))
        self.status_dot.configure(width=diameter, height=diameter, corner_radius=diameter / 2)

    def _update_connection_badge(self) -> None:
        connected = self.connection is not None and self.connection.is_open and self.device_port
        self.reader_dot.configure(fg_color=TOKENS["green" if connected else "tertiary"])
        self.reader_value.configure(text=self.device_port if connected else "Not connected")

    def _saved_visit_dates(self) -> list[date]:
        """Find dates that have a local visit file."""
        try:
            return sorted(
                day
                for path in RAW_DIR.glob("*.csv")
                if (day := parse_daily_filename(path.name)) is not None and path.is_file()
            )
        except OSError:
            return []

    def _on_step_clicked(self, step_num: int) -> None:
        if self.is_busy:
            return
        if step_num in (2, 3) and not self._saved_visit_dates():
            self.set_status("Sync visits first to save visit files on this PC.", level="warning")
            return
        self.show_page(step_num)

    def show_page(self, page_number: int, animate: bool = True) -> None:
        """Show a step's page."""
        self._finish_page_change()
        if self._notice_fade is not None and page_number != self._page_shown:
            self._notice_reveal.cancel()
            self._notice_fade.show(1.0)
            self._notice_fade = self._notice_fading = None
        previous = self._page_shown
        self.current_step = page_number
        if animate and previous is not None and page_number != previous and Spring.enabled:
            self._page_out = FadeIn(self._page_groups[previous])
            self._page_in = FadeIn(self._page_groups[page_number], stagger=0.1)
            self._page_in.show(0.0)
            self._page_reveal.set(0.0)
            self._page_reveal.animate_to(1.0, on_done=self._finish_page_change)
        else:
            self._put_page(page_number)
        self._refresh_stepper_styles()

    def _put_page(self, page_number: int) -> None:
        """Put ``page_number`` on screen and the other pages out of sight."""
        for num, frame in self.pages.items():
            if num == page_number:
                tk.Place.place_configure(frame, x=0, y=0, width=0, relwidth=1, relheight=1 if num == self.VISITS else "")
                continue
            width = frame.master.winfo_width()
            if width > 1:
                tk.Place.place_configure(frame, x=-20000, y=0, width=width, relwidth=0)
            else:
                tk.Place.place_configure(frame, x=-20000, y=0, width=0, relwidth=1)
        self._page_shown = page_number

    def _on_unmap(self, event) -> None:
        """While the window is minimized, keep only the page on screen."""
        if event.widget is not self or self._page_shown is None:
            return
        for num, frame in self.pages.items():
            if num != self._page_shown and num not in self._pages_away and frame.winfo_manager() == "place":
                self._pages_away[num] = tk.Place.place_info(frame)
                tk.Place.place_forget(frame)

    def _on_map(self, event) -> None:
        if event.widget is self and self._pages_away:
            self.after(300, self._return_pages)

    def _return_pages(self) -> None:
        """Put the other pages back out of sight, one at a time, once the window is drawn."""
        if not self._pages_away or self.state() == "iconic":
            return
        if Spring.animating():
            self.after(100, self._return_pages)
            return
        num, info = self._pages_away.popitem()
        frame = self.pages[num]
        if not frame.winfo_manager():
            tk.Place.place_configure(frame, **{name: value for name, value in info.items() if name != "in"})
        if self._pages_away:
            self.after(50, self._return_pages)

    def _place_page(self, progress: float) -> None:
        if self._page_out is None or self._page_in is None:
            return
        if progress < self.PAGE_SWAP:
            self._page_out.show(1 - progress / self.PAGE_SWAP)
            return
        if self._page_shown != self.current_step:
            self._put_page(self.current_step)
        self._page_in.show((progress - self.PAGE_SWAP) / (1 - self.PAGE_SWAP))

    def _finish_page_change(self) -> None:
        """Complete a page change that is still fading."""
        self._finish_launch()
        self._page_reveal.cancel()
        if self._page_out is not None:
            self._page_out.show(1.0)
        if self._page_shown != self.current_step:
            self._put_page(self.current_step)
        if self._page_in is not None:
            self._page_in.show(1.0)
        self._page_out = self._page_in = None

    def _refresh_stepper_styles(self) -> None:
        has_saved_visits = bool(self._saved_visit_dates())
        unlocked = {1: True, 2: has_saved_visits, 3: has_saved_visits}
        done = {1: self.synced, 2: self.converted, 3: self.reported}
        for step, item in self.sidebar_items.items():
            item.set_state(
                enabled=unlocked[step] and not self.is_busy,
                unlocked=unlocked[step],
                selected=step == self.current_step,
                done=done[step],
            )
        self._refresh_visits_item()

    def _refresh_visits_item(self) -> None:
        self.visits_item.set_state(
            enabled=not self.is_busy, unlocked=True, selected=self.current_step == self.VISITS, done=False
        )

    def open_visits(self) -> None:
        if self.is_busy:
            return
        self.visits.refresh()
        self.show_page(self.VISITS)
        self.after(400, self._prepare_class_sheet)

    def _on_class_sheet_closed(self) -> None:
        self.class_sheet = None
        self.after(400, self._prepare_class_sheet)

    def _prepare_class_sheet(self) -> None:
        if self.current_step != self.VISITS or self.class_sheet or self._next_class_sheet:
            return
        if Spring.animating():
            self.after(250, self._prepare_class_sheet)
            return
        self._next_class_sheet = ClassExportSheet(self)
        self._prime_sheet(self._next_class_sheet.content)

    # ------------------------------------------------------------------
    # Serial & Backend Operations (Background Threaded)
    # ------------------------------------------------------------------
    def open_folder(self, path: Path) -> None:
        """Open ``path`` in the file manager, or say why it couldn't be opened."""
        try:
            _open_directory(path)
        except Exception:
            self.set_status(f"The folder couldn't be opened. It's at {path}", level="warning")

    def open_bluetooth_settings(self) -> None:
        try:
            _open_bluetooth_settings()
        except Exception:
            self.set_status("Bluetooth settings couldn't be opened. Open them from the Start menu.", level="warning")

    def close_connection(self) -> None:
        self._cancel_sync_timer()
        if self.connection is not None:
            try:
                self.connection.close()
            except Exception:
                pass
        self.connection = None
        self.protocol_client = None
        self.device_port = None
        self._update_connection_badge()

    def _find_device(self) -> tuple[serial.Serial | None, str | None]:
        ports = list(list_ports.comports())
        if not ports:
            return None, None
        for info in ports:
            candidate = None
            try:
                candidate = serial.Serial(
                    port=info.device,
                    baudrate=115200,
                    timeout=0.65,
                    write_timeout=1.0,
                )
                time.sleep(0.15)
                candidate.reset_input_buffer()
                candidate.write(b"PING\n")
                candidate.flush()
                deadline = time.monotonic() + 2.5
                while time.monotonic() < deadline:
                    response = candidate.readline().decode("utf-8", errors="replace").strip()
                    if response == EXPECTED_PONG:
                        candidate.timeout = 2.0
                        return candidate, info.device
                candidate.close()
            except (serial.SerialException, OSError):
                if candidate is not None and candidate.is_open:
                    candidate.close()
        return None, None

    def _cancel_sync_timer(self) -> None:
        if self._sync_timer is not None:
            self.after_cancel(self._sync_timer)
            self._sync_timer = None

    def _schedule_auto_sync(self) -> None:
        self._cancel_sync_timer()
        if self.connection is not None and self.protocol_client is not None:
            self._sync_timer = self.after(5_000, self._auto_sync)

    def _auto_sync(self) -> None:
        """Only use a reader that staff already connected. Never queue missed ticks."""
        self._sync_timer = None
        if self.is_busy or self.class_sheet or self.report_sheet or self.day_sheet or self.settings_sheet:
            self._schedule_auto_sync()
            return
        protocol = self.protocol_client
        if protocol is None or self.connection is None:
            return
        if not self.connection.is_open:
            self._auto_disconnected()
            return

        self._set_busy(True, quiet=True)
        self._schedule_auto_sync()
        verified: set[date] = set()
        result = Future()

        def worker() -> None:
            try:
                result.set_result(sync_remote_csvs(protocol, full=False, verified=verified))
            except Exception as exc:
                result.set_exception(exc)

        def poll() -> None:
            self._sync_poll = None
            failed = []
            if not result.done():
                self._sync_poll = self.after(100, poll)
                return
            try:
                downloaded, refreshed, _, failed = result.result()
            except NoVisitFiles:
                self.last_synced = None
                self.set_status("No visits yet. Checking every minute.", level="info")
            except Exception:
                self._auto_disconnected()
                return
            else:
                now = datetime.now()
                self.last_synced = now if now.date() in verified else None
                if verified:
                    self.synced = True
                    self._clear_notice(1)
                if downloaded or refreshed:
                    self.converted = False
                if failed:
                    self.set_status(f"Auto-sync skipped {len(failed)} files. Use Sync Visits for details.",
                                    level="warning")
                elif downloaded or refreshed or self.status_label.cget("text").startswith("Auto-sync skipped"):
                    self.set_status(f"Auto-sync: {downloaded} new files, {refreshed} updated.", level="success")
            finally:
                self._set_busy(False)
            if not failed:
                self._clock_status()
            self._refresh_after_auto_sync()

        try:
            threading.Thread(target=worker, daemon=True).start()
        except RuntimeError:
            self._set_busy(False)
            self.set_status("Auto-sync could not start. Retrying in a minute.", level="warning")
            return
        poll()

    def _auto_disconnected(self) -> None:
        self.close_connection()
        self.last_synced = None
        self.set_status("Auto-sync paused. Click Sync Visits to reconnect.", level="warning")
        self._refresh_after_auto_sync()

    def _refresh_after_auto_sync(self) -> None:
        if self.current_step == self.VISITS:
            canvas = self.visits.table.canvas
            position = canvas.yview()[0]
            self.visits.refresh()
            canvas.yview_moveto(position)

    def _begin_sync(self, full: bool) -> None:
        self._cancel_sync_timer()
        self.full_sync = full
        self.sync_attempted = True
        self.last_synced = None
        self._set_busy(True)

    def search_and_sync(self, *, full: bool = False) -> None:
        if self.is_busy:
            return
        self._begin_sync(full)
        self.set_status("Looking for the desk reader on paired Bluetooth ports…", level="working")
        self.close_connection()

        def found(device) -> None:
            connection, port = device
            if connection is None or port is None:
                self._on_device_not_found()
                return
            protocol = DeviceProtocol(connection)
            self.set_status("Checking all visit files. This may take a while…" if full
                            else f"Found the reader on {port}. Syncing visits…", level="working")
            verified: set[date] = set()
            self._run_sync_job(
                lambda: sync_remote_csvs(protocol, full=full, verified=verified),
                lambda result: self._on_sync_success(connection, port, protocol, *result, verified),
                lambda exc: self._on_sync_error(connection, port, protocol, exc),
            )

        self._run_sync_job(self._find_device, found, self._on_search_error)

    def _run_sync_job(self, job, success, failure) -> None:
        """Keep all Tk calls on the main thread, including scheduling callbacks."""
        result = Future()

        def worker() -> None:
            try:
                result.set_result(job())
            except Exception as exc:
                result.set_exception(exc)

        def poll() -> None:
            self._sync_poll = None
            if not result.done():
                self._sync_poll = self.after(75, poll)
                return
            try:
                value = result.result()
            except Exception as exc:
                failure(exc)
            else:
                success(value)

        try:
            threading.Thread(target=worker, daemon=True).start()
        except RuntimeError as exc:
            failure(exc)
            return
        poll()

    def _on_search_error(self, exc: Exception) -> None:
        self._set_busy(False)
        self._sync_problem(exc, None, 1)
        self.show_page(1)

    def _on_device_not_found(self) -> None:
        self._set_busy(False)
        self._show_notice(
            1,
            symbol="bluetooth_off",
            colour="icon_orange",
            title="Reader not found",
            body=f"No paired Bluetooth port answered as '{DEVICE_NAME}'.",
            steps=(
                "Switch the reader on and keep it near this PC.",
                "Pair it in Bluetooth settings if you haven't yet.",
                "Click Sync Visits.",
            ),
            action=("Bluetooth Settings", self.open_bluetooth_settings) if BLUETOOTH_SETTINGS else None,
        )
        self.show_page(1)
        self.set_status("No reader found.", level="warning")

    def _sync_problem(self, exc: Exception, port: str | None, step: int) -> None:
        """Explain why a sync stopped, on the page it was started from."""
        button = "Sync Again" if step == 2 else ("Full resync" if self.full_sync else "Sync Visits")
        where = f" on {port}" if port else ""
        if isinstance(exc, NoVisitFiles):
            self._schedule_auto_sync()
            self._show_notice(
                step,
                symbol="inbox",
                colour="icon_grey",
                title="No visits on the reader yet",
                body=f"The reader{where} is connected but hasn't saved any visits. "
                "They appear here after the first card is tapped.",
            )
            self.set_status("The reader has no visits yet.", level="info")
            self._clock_status()
            return
        if isinstance(exc, PermissionError):
            name = Path(exc.filename2 or exc.filename).name if (exc.filename2 or exc.filename) else "A visit file"
            self._show_notice(
                step,
                symbol="lock",
                colour="icon_orange",
                title="A visit file is open in another app",
                body=f"{name} couldn't be saved while another app is using it. "
                "Files copied before it are kept.",
                steps=("Close the file, for example in Excel.", f"Click {button}."),
            )
            self.set_status("The sync stopped: a file is in use.", level="error")
            return
        lost = isinstance(exc, (TimeoutError, serial.SerialException)) or type(exc) is OSError
        self._show_notice(
            step,
            symbol="bluetooth_off" if lost else "error",
            colour="icon_red",
            title="Lost the connection to the reader" if lost else "The sync didn't finish",
            body=(f"The reader{where} stopped answering partway through." if lost
                  else f"The reader{where} answered, but a transfer went wrong.")
            + " Files copied before that are kept.",
            steps=(
                "Keep the reader switched on and near this PC." if lost
                else "If this keeps happening, switch the reader off and on again.",
                f"Click {button}.",
            ),
            details=f"Details: {exc}",
        )
        self.set_status("The sync stopped.", level="error")

    @staticmethod
    def _skipped(failed: list[str]) -> str:
        shown = "\n".join(failed[:3])
        more = len(failed) - 3
        return shown + (f"\nand {more} more" if more > 0 else "")

    def _on_sync_success(
        self,
        connection: serial.Serial,
        port: str,
        protocol: DeviceProtocol,
        downloaded: int,
        refreshed: int,
        unchanged: int,
        failed: list[str],
        verified: set[date],
    ) -> None:
        self.connection = connection
        self.device_port = port
        self.protocol_client = protocol
        self._update_connection_badge()
        if not self._record_sync(verified, failed, step=self.current_step):
            return
        if failed:
            self._show_sync_skipped(failed)
        self.show_page(2)
        self._sync_status(downloaded, refreshed, unchanged, failed)

    def _record_sync(self, verified: set[date], failed: list[str], *, step: int) -> bool:
        """Only files checked in this run can establish freshness."""
        self._schedule_auto_sync()
        now = datetime.now()
        self.last_synced = now if now.date() in verified else None
        if verified:
            self.synced = True
            self.converted = False
            self._set_busy(False)
            return True
        self._set_busy(False)
        retry = "Sync Again" if step == 2 else ("Full resync" if self.full_sync else "Sync Visits")
        self._show_notice(
            step,
            symbol="error",
            colour="icon_red",
            title="No visit files could be synced",
            body="Any previously saved copies are still available. Exports omit dates without a saved copy.",
            steps=(f"Click {retry} to try again.",),
            details=self._skipped(failed),
        )
        self.set_status("No visit files could be synced.", level="error")
        return False

    def _show_sync_skipped(self, failed: list[str]) -> None:
        count = len(failed)
        self._show_notice(
            2,
            symbol="warning",
            colour="icon_orange",
            title=f"{count} visit file{'s were' if count > 1 else ' was'} skipped",
            body="Exports use previously saved copies for skipped dates and omit dates without a saved copy.",
            steps=("Click Sync Again to retry.",),
            details=self._skipped(failed),
        )

    def _clock_status(self) -> None:
        reader = self.protocol_client
        if not isinstance(reader, DeviceProtocol):
            return
        if reader.clock_warning:
            self.set_status(reader.clock_warning, level="warning")
        elif reader.clock_updated:
            self.set_status("Reader clock synced and verified. Existing visits are unchanged.", level="success")
        elif self.status_label.cget("text") == self._last_clock_warning and self._last_clock_warning:
            self.set_status("Reader clock is in sync.", level="success")
        self._last_clock_warning = reader.clock_warning

    def _sync_status(self, downloaded: int, refreshed: int, unchanged: int, failed: list[str]) -> None:
        skipped = f", {len(failed)} skipped" if failed else ""
        self.set_status(
            f"Visits synced: {downloaded} new, {refreshed} updated, {unchanged} kept{skipped}.",
            level="warning" if failed else "success",
        )

        if not failed:
            self._clock_status()

    def _on_sync_error(
        self,
        connection: serial.Serial,
        port: str,
        protocol: DeviceProtocol,
        exc: Exception,
    ) -> None:
        self.connection = connection
        self.device_port = port
        self.protocol_client = protocol
        self._update_connection_badge()
        self._set_busy(False)
        self._sync_problem(exc, port, 1)
        self.show_page(1)

    def retry_sync(self) -> None:
        if self.is_busy:
            return
        if self.protocol_client is None or self.connection is None or not self.connection.is_open:
            self.search_and_sync(full=self.full_sync)
            return

        full = self.full_sync
        self._begin_sync(full)
        self.set_status("Checking all visit files. This may take a while…" if full
                        else "Syncing visits from the reader…", level="working")
        protocol = self.protocol_client

        verified: set[date] = set()
        self._run_sync_job(
            lambda: sync_remote_csvs(protocol, full=full, verified=verified),
            lambda result: self._on_retry_success(*result, verified),
            self._on_retry_error,
        )

    def _on_retry_success(
        self, downloaded: int, refreshed: int, unchanged: int, failed: list[str], verified: set[date]
    ) -> None:
        if not self._record_sync(verified, failed, step=2):
            return
        self._refresh_stepper_styles()
        if failed:
            self._show_sync_skipped(failed)
        self._sync_status(downloaded, refreshed, unchanged, failed)

    def _on_retry_error(self, exc: Exception) -> None:
        port = self.device_port
        if not isinstance(exc, NoVisitFiles):
            self.close_connection()  # the next Sync Again looks for the reader afresh
        self._set_busy(False)
        self._sync_problem(exc, port, 2)

    def convert_files(self) -> None:
        if self.is_busy:
            return
        if not self._saved_visit_dates():
            self.set_status("Sync visits first to save visit files on this PC.", level="warning")
            return

        self._set_busy(True)
        self.set_status("Making Excel files…", level="working")

        def worker() -> None:
            try:
                created, refreshed, skipped, failed = convert_all_daily_csvs()
                self.after(
                    0,
                    lambda: self._on_convert_success(created, refreshed, len(skipped), failed),
                )
            except Exception as exc:
                self.after(0, lambda err=exc: self._on_convert_error(err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_convert_success(
        self, created: int, refreshed: int, skipped_count: int, failed: list[str]
    ) -> None:
        if failed and not (created or refreshed or skipped_count):
            self.converted = False
            self._set_busy(False)
            self._refresh_stepper_styles()
            self._show_notice(
                2,
                symbol="error",
                colour="icon_red",
                title="No Excel files were made",
                body="None of the visit files could be read. Fix or remove them, then click Make Excel Files.",
                details=self._skipped(failed),
                action=("Show Files", lambda: self.open_folder(RAW_DIR)),
            )
            self.set_status("No Excel files were made.", level="error")
            return
        self.converted = True
        self._set_busy(False)
        if failed:
            count = len(failed)
            self._show_notice(
                3,
                symbol="warning",
                colour="icon_orange",
                title=f"{count} visit file{'s' if count > 1 else ''} couldn't be made into Excel",
                body="Reports leave out their visits. Fix or remove them, then make the Excel files again.",
                details=self._skipped(failed),
                action=("Show Files", lambda: self.open_folder(RAW_DIR)),
            )
        self.show_page(3)
        skipped = f", {len(failed)} skipped" if failed else ""
        self.set_status(
            f"Excel files made: {created} new, {refreshed} updated, {skipped_count} unchanged{skipped}.",
            level="warning" if failed else "success",
        )

    def _on_convert_error(self, exc: Exception) -> None:
        self.converted = False
        self._set_busy(False)
        self._refresh_stepper_styles()
        if isinstance(exc, ValueError) and "No dated daily CSV" in str(exc):
            self._show_notice(
                2,
                symbol="inbox",
                colour="icon_grey",
                title="No visit files to make into Excel",
                body="The visits folder is empty. Click Sync Again to copy visits from the reader.",
            )
            self.set_status("No visit files yet.", level="info")
        elif isinstance(exc, PermissionError):
            name = Path(exc.filename2 or exc.filename).name if (exc.filename2 or exc.filename) else "An Excel file"
            self._show_notice(
                2,
                symbol="lock",
                colour="icon_orange",
                title="An Excel file is open in another app",
                body=f"{name} couldn't be updated while it's open.",
                steps=("Close it in Excel.", "Click Make Excel Files."),
            )
            self.set_status("The Excel files weren't made: a file is in use.", level="error")
        else:
            self._show_notice(
                2,
                symbol="error",
                colour="icon_red",
                title="The Excel files weren't made",
                body="A visit file may be damaged. Fix or remove it, then click Make Excel Files.",
                details=f"Details: {exc}",
                action=("Show Files", lambda: self.open_folder(RAW_DIR)),
            )
            self.set_status("The Excel files weren't made.", level="error")

    def open_report_popup(self) -> None:
        if self.is_busy or self.class_sheet or self.report_sheet or self.settings_sheet or self.day_sheet:
            return
        dates = self._saved_visit_dates()
        if not dates:
            self.set_status("Sync visits first to save visit files on this PC.", level="warning")
            return

        start_value = dates[0].isoformat()
        end_value = dates[-1].isoformat()
        sheet = self._next_report_sheet or ReportSheet(self, self._create_report, self._on_report_sheet_closed)
        self._next_report_sheet = None
        self.report_sheet = sheet
        sheet.open(start_value, end_value, anchor=self.primary_buttons.get(3))

    def _on_report_sheet_closed(self) -> None:
        self.report_sheet = None
        self.after(400, self._prepare_report_sheet)

    def _prepare_report_sheet(self, early: bool = False) -> None:
        """Make the next report form ahead of time."""
        if self._next_report_sheet is not None or self.report_sheet is not None:
            return
        if Spring.animating() and not early:
            self.after(250, self._prepare_report_sheet)
            return
        sheet = self._next_report_sheet = ReportSheet(self, self._create_report, self._on_report_sheet_closed)
        width = round(Sheet.WIDTH * ctk.ScalingTracker.get_widget_scaling(self))
        tk.Place.place_configure(sheet.content, x=-4 * width, y=0, width=width)
        self.update_idletasks()
        tk.Place.place_forget(sheet.content)

    def open_reader_clock(self) -> None:
        if self.is_busy or self.settings_sheet or self.report_sheet or self.class_sheet or self.day_sheet:
            return
        self._set_busy(True, quiet=True)
        self.clock_button._on_leave()
        ReaderClockSheet(self)

    def open_settings(self) -> None:
        if self.is_busy or self.class_sheet or self.settings_sheet or self.report_sheet or self.day_sheet or self._launch is not None:
            return
        self._finish_page_change()
        self.settings_item.rest()
        sheet = self._next_settings_sheet or SettingsSheet(self, self.apply_settings, self._on_settings_sheet_closed)
        self._next_settings_sheet = None
        self.settings_sheet = sheet
        sheet.open(self.settings, anchor=self.settings_item)

    def _on_settings_sheet_closed(self) -> None:
        self.settings_sheet = None
        self.after(400, self._prepare_settings_sheet)

    def _set_icon(self) -> None:
        """Show the app icon on the window and in the taskbar."""
        try:
            if sys.platform == "win32":
                import ctypes

                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("LibraryRegister")
                self.iconbitmap(default=str(ICON_DIR / "app_icon.ico"))
            else:
                names = ("app_icon.png", "app_icon-64.png", "app_icon-32.png")
                self._icons = [tk.PhotoImage(master=self, file=str(ICON_DIR / name)) for name in names]
                self.iconphoto(True, *self._icons)
        except (tk.TclError, OSError, AttributeError):
            pass

    def _prepare_fades(self, tiles: list | None = None) -> None:
        """Make the page icons' fade pictures while the app is idle, one icon at a time."""
        if tiles is None:
            tiles, pending = [], [self]
            while pending:
                widget = pending.pop()
                if isinstance(widget, (IconTile, SidebarItem)):
                    tiles.append(widget)
                pending.extend(widget.winfo_children())
        if not tiles:
            return
        if Spring.animating():
            self.after(250, lambda: self._prepare_fades(tiles))
            return
        try:
            tiles.pop().prepare_fades(FadeIn.COARSE)
        except tk.TclError:
            pass
        self.after(20, lambda: self._prepare_fades(tiles))

    def _prepare_settings_sheet(self, early: bool = False) -> None:
        """Make the next settings form ahead of time."""
        if self._next_settings_sheet is not None or self.settings_sheet is not None:
            return
        if Spring.animating() and not early:
            self.after(250, self._prepare_settings_sheet)
            return
        sheet = self._next_settings_sheet = SettingsSheet(self, self.apply_settings, self._on_settings_sheet_closed)
        self._prime_sheet(sheet.content)

    def _prime_sheet(self, content: ctk.CTkFrame) -> None:
        """Lay out the controls offscreen before the button starts the reveal."""
        width = round(Sheet.WIDTH * ctk.ScalingTracker.get_widget_scaling(self))
        tk.Place.place_configure(content, x=-4 * width, y=0, width=width)
        self.update_idletasks()
        tk.Place.place_forget(content)

    def open_day_sheet(
        self, days: list[date], chosen: date | None, anchor: tk.Misc, on_pick: Callable[[date], None]
    ) -> None:
        if self.is_busy or self.class_sheet or self.day_sheet or self.settings_sheet or self.report_sheet or self._launch is not None:
            return
        self._finish_page_change()
        sheet = self._next_day_sheet or DaySheet(self, lambda day: None, self._on_day_sheet_closed)
        self._next_day_sheet = None
        sheet.on_pick = on_pick
        self.day_sheet = sheet
        sheet.open(days, chosen, anchor=anchor)

    def _on_day_sheet_closed(self) -> None:
        self.day_sheet = None
        self.after(400, self._prepare_day_sheet)

    def _prepare_day_sheet(self) -> None:
        """Make the next calendar ahead of time."""
        if self._next_day_sheet is not None or self.day_sheet is not None:
            return
        if Spring.animating():
            self.after(250, self._prepare_day_sheet)
            return
        sheet = self._next_day_sheet = DaySheet(self, lambda day: None, self._on_day_sheet_closed)
        width = round(Sheet.WIDTH * ctk.ScalingTracker.get_widget_scaling(self))
        tk.Place.place_configure(sheet.content, x=-4 * width, y=0, width=width)
        self.update_idletasks()
        tk.Place.place_forget(sheet.content)

    def apply_settings(self, chosen: dict[str, str]) -> None:
        """Use and keep the settings chosen in the settings sheet."""
        self.settings = dict(chosen)
        if not save_settings(self.settings):
            self.set_status("Settings could not be saved. They apply until the app is closed.", level="warning")
        Spring.enabled = _animations_on(self.settings["animations"])
        ctk.set_appearance_mode(APPEARANCES[self.settings["appearance"]])
        self._set_zoom(ZOOMS[self.settings["zoom"]])

    def _window_size(self, size: tuple[float, float], zoom: float | None = None) -> tuple[int, int]:
        """``size`` times ``zoom`` (the current zoom if None), kept within the screen."""
        zoom = self._zoom if zoom is None else zoom
        window_scaling = ctk.ScalingTracker.get_window_scaling(self)
        room = ((self.winfo_screenwidth() - 40) / window_scaling, (self.winfo_screenheight() - 80) / window_scaling)
        return tuple(round(min(value * zoom, limit)) for value, limit in zip(size, room))

    def _scale_widgets(self, scaling: float) -> None:
        """Scale every widget by ``scaling``; the window keeps its size."""
        tracker = ctk.ScalingTracker
        tracker.widget_scaling = max(scaling, 0.4)
        for window, callbacks in list(tracker.window_widgets_dict.items()):
            dpi = 1.0 if tracker.deactivate_automatic_dpi_awareness else tracker.window_dpi_scaling_dict[window]
            new = (dpi * tracker.widget_scaling, dpi * tracker.window_scaling)
            for callback in list(callbacks):
                if getattr(callback, "__self__", None) is window:
                    super(ctk.CTk, window)._set_scaling(*new)
                else:
                    callback(*new)

    def _maximized(self) -> bool:
        try:
            if self.state() == "zoomed":
                return True
            return bool(int(self.attributes("-zoomed")))
        except (tk.TclError, ValueError):
            return False

    def _set_zoom(self, zoom: float) -> None:
        """Make everything ``zoom`` times its usual size."""
        if zoom == self._zoom:
            return
        ratio = zoom / self._zoom
        self._zoom = zoom
        maximized = self._maximized()
        window_scaling = ctk.ScalingTracker.get_window_scaling(self)
        width, height = self.winfo_width() / window_scaling, self.winfo_height() / window_scaling
        self.minsize(*self._window_size(WINDOW_MIN))
        self._scale_widgets(self._base_scaling * zoom)
        self.visits.restyle()
        if not self.is_busy:
            self.progress_bar.grid_remove()  # rescaling puts it back
        self._even_headers()
        if not maximized:
            width, height = self._window_size((width * ratio, height * ratio), zoom=1.0)
            self.geometry(f"{width}x{height}")

    def _create_report(self, start_date: date, end_date: date, output_path: Path) -> None:
        self._set_busy(True)
        self.set_status("Making the report…", level="working")

        def worker() -> None:
            try:
                visits, unmapped, missing = build_statistics_report(start_date, end_date, output_path)
                self.after(0, lambda: self._on_report_success(output_path, visits, unmapped, missing))
            except Exception as exc:
                self.after(0, lambda err=exc: self._on_report_error(err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_report_success(
        self,
        output_path: Path,
        visits: int,
        unmapped: int,
        missing: list[str],
    ) -> None:
        self.reported = True
        self._set_busy(False)
        if not visits and not unmapped:
            self._show_notice(
                3,
                symbol="event_busy",
                colour="icon_grey",
                title="No visits on those dates",
                body=f"{output_path.name} was saved, but it's empty. Pick dates with visits, "
                "or sync and make the Excel files again to include the latest ones.",
            )
        elif unmapped:
            self._show_notice(
                3,
                symbol="warning",
                colour="icon_orange",
                title=f"{unmapped} visit{'s' if unmapped > 1 else ''} not counted",
                body="Their department or visitor type isn't one the report knows. "
                f"They're listed on the Unmapped sheet in {output_path.name}.",
            )
        if missing and (visits or unmapped):
            days = ", ".join(missing[:5]) + (f" and {len(missing) - 5} more" if len(missing) > 5 else "")
            note = f"No visit file for {days}."
        else:
            note = ""
        self.set_status(
            f"Report saved: {output_path.name}. {visits} visits counted. {note}".strip(),
            level="warning" if unmapped or not visits else "success",
        )

    def _on_report_error(self, exc: Exception) -> None:
        self._set_busy(False)
        if isinstance(exc, PermissionError):
            name = Path(exc.filename2 or exc.filename).name if (exc.filename2 or exc.filename) else "The report file"
            self._show_notice(
                3,
                symbol="lock",
                colour="icon_orange",
                title="The report is open in another app",
                body=f"{name} couldn't be replaced while it's open.",
                steps=("Close it in Excel.", "Click New Report… and save again."),
            )
            self.set_status("The report wasn't saved: the file is in use.", level="error")
        else:
            self._show_notice(
                3,
                symbol="error",
                colour="icon_red",
                title="The report wasn't saved",
                body="Try again with New Report…. If it keeps failing, make the Excel files again first.",
                details=f"Details: {exc}",
            )
            self.set_status("The report wasn't saved.", level="error")

    def _on_close(self) -> None:
        if self._building:
            self._close_requested = True
            return
        self._finish_launch()
        if self._sync_poll is not None:
            self.after_cancel(self._sync_poll)
            self._sync_poll = None
        self.close_connection()
        self.destroy()


def main() -> None:
    _load_bundled_fonts()
    app = LibraryRegisterApp()
    app.mainloop()


if __name__ == "__main__":
    main()
