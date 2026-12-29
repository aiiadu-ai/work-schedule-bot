"""Читання графіка змін з xlsx (OneDrive -> локальна копія -> openpyxl)."""
import colorsys
import logging
import subprocess
import threading
from datetime import date, timedelta
from enum import Enum
from pathlib import Path

import openpyxl

import config

log = logging.getLogger("schedule")

BASE = Path(__file__).resolve().parent
REMOTE = config.REMOTE
PATTERN = config.PATTERN

MONTHS = ["січень", "лютий", "березень", "квітень", "травень", "червень",
          "липень", "серпень", "вересень", "жовтень", "листопад", "грудень"]
NAMES = config.SHEET_NAMES
# у старих аркушах неділя "вс", у створених ботом - "нд"
WEEKDAYS = {"пн": 0, "вт": 1, "ср": 2, "чт": 3, "пт": 4, "сб": 5, "вс": 6, "нд": 6}

# Підтверджені пороги: tint <= 0.5 -> темніший (100%), все інше -> під питанням.
DARK_MAX_TINT = 0.5
# Для rgb-заливок (без tint) еквівалент того ж порога по світлості HLS:
# база #A02B93 (L~0.41) з tint 0.5 дає L~0.70.
DARK_MAX_LIGHTNESS = 0.70

_lock = threading.Lock()


class Kind(Enum):
    WORK = "work"        # 100% працює
    MAYBE = "maybe"      # під питанням
    OFF = "off"          # вихідний
    MISSING = "missing"  # листа/дня ще немає в таблиці


class ScheduleError(Exception):
    pass


def refresh() -> bool:
    """Оновлює локальну копію з OneDrive. Тільки rclone copy, нічого не видаляє."""
    cmd = ["rclone", "copy", REMOTE, str(BASE),
           "--include", PATTERN, "--max-depth", "1"]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    except (OSError, subprocess.TimeoutExpired) as e:
        log.warning("rclone не відпрацював: %s", type(e).__name__)
        return False
    if r.returncode != 0:
        log.warning("rclone copy завершився з кодом %s", r.returncode)
        return False
    return True


def local_file() -> Path:
    files = sorted(BASE.glob(PATTERN), key=lambda p: p.stat().st_mtime)
    if not files:
        raise ScheduleError("немає локального xlsx")
    return files[-1]


def _is_dark(cell) -> bool | None:
    """True = темна заливка, False = світла, None = без заливки/біла."""
    f = cell.fill
    if f is None or f.fill_type != "solid":
        return None
    k = f.fgColor
    if k.type == "theme":
        if k.theme == 0:  # lt1 = білий
            return None
        return (k.tint or 0) <= DARK_MAX_TINT
    if k.type == "rgb" and isinstance(k.rgb, str) and len(k.rgb) == 8:
        if k.rgb.upper() in ("FFFFFFFF", "00000000") or k.rgb[:2] == "00":
            return None
        r, g, b = (int(k.rgb[i:i + 2], 16) / 255 for i in (2, 4, 6))
        return colorsys.rgb_to_hls(r, g, b)[1] <= DARK_MAX_LIGHTNESS
    if k.type == "indexed":
        return None if k.indexed in (9, 64) else False
    return False


def _top_left(ws, row: int, col: int):
    for m in ws.merged_cells.ranges:
        if m.min_row <= row <= m.max_row and m.min_col <= col <= m.max_col:
            return ws.cell(m.min_row, m.min_col)
    return ws.cell(row, col)


def _num(v) -> float:
    if isinstance(v, bool):
        return 0
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        try:
            return float(v.strip().replace(",", "."))
        except ValueError:
            return 0
    return 0


def _find_header(ws) -> int | None:
    """Рядок з днями 1-31: >=20 чисел 1..31 від колонки D, а під ним дні тижня.
    Рядок 1 (лічильник колонок) відсіюється числами >31 і відсутністю пн/вт під ним."""
    for r in range(1, min(ws.max_row, 15)):
        nums = [c.value for c in ws[r][3:]
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)]
        if len(nums) < 20 or any(not 1 <= v <= 31 for v in nums):
            continue
        wd = sum(1 for c in ws[r + 1]
                 if isinstance(c.value, str) and c.value.strip().lower() in WEEKDAYS)
        if wd >= 20:
            return r
    return None


def _day_columns(ws, hdr: int) -> dict[int, int]:
    """{число місяця: колонка}."""
    return {int(c.value): c.column for c in ws[hdr][3:]
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)}


def _fits_calendar(ws, year: int, month: int) -> bool:
    """Чи дні тижня на аркуші відповідають цьому місяцю саме цього року.
    Більшість, а не всі: одна одруківка не має ховати весь графік."""
    hdr = _find_header(ws)
    if hdr is None:
        return False
    total = hits = 0
    for day, col in _day_columns(ws, hdr).items():
        label = str(ws.cell(hdr + 1, col).value or "").strip().lower()
        total += 1
        try:
            hits += WEEKDAYS.get(label) == date(year, month, day).weekday()
        except ValueError:  # такого числа в місяці немає
            pass
    return total > 0 and hits / total >= 0.8


def find_sheet(wb, year: int, month: int):
    """Спочатку "місяць рік", потім "місяць", якщо він не з іншого року."""
    name = MONTHS[month - 1]
    by_title = {ws.title.strip().lower(): ws for ws in wb.worksheets}
    ws = by_title.get(f"{name} {year}")
    if ws is not None:
        return ws
    ws = by_title.get(name)
    return ws if ws is not None and _fits_calendar(ws, year, month) else None


class Schedule:
    def __init__(self, path: Path):
        self.wb = openpyxl.load_workbook(path)

    def day(self, d: date) -> Kind:
        ws = find_sheet(self.wb, d.year, d.month)
        if ws is None:
            return Kind.MISSING
        hdr = _find_header(ws)
        if hdr is None:
            raise ScheduleError(f"не знайшов рядок з днями на листі {ws.title.strip()}")
        columns = _day_columns(ws, hdr)
        col = columns.get(d.day)
        if col is None:
            return Kind.MISSING
        # перший збіг імені під рядком дат = блок графіка (нижчі збіги - підсумки)
        row = next((r for r in range(hdr + 2, ws.max_row + 1)
                    if isinstance(ws.cell(r, 3).value, str)
                    and ws.cell(r, 3).value.strip().lower() in NAMES), None)
        if row is None:
            raise ScheduleError(f"немає рядка з графіком на листі {ws.title.strip()}")
        # порожній рядок за весь місяць = графік ще не заповнений, а не вихідні
        if all(str(_top_left(ws, row, c).value or "").strip() == ""
               and _top_left(ws, row, c).value != 0 for c in columns.values()):
            return Kind.MISSING
        cell = _top_left(ws, row, col)
        if _num(cell.value) <= 0:
            return Kind.OFF
        return Kind.WORK if _is_dark(cell) else Kind.MAYBE

    def next_shift(self, after: date, horizon: int = 62):
        """Найближча зміна строго після `after`. Повертає (date, Kind) або (None, hit_missing)."""
        for i in range(1, horizon + 1):
            d = after + timedelta(days=i)
            k = self.day(d)
            if k in (Kind.WORK, Kind.MAYBE):
                return d, k
            if k is Kind.MISSING:
                return None, True
        return None, False

    def next_week(self, today: date):
        monday = today + timedelta(days=7 - today.weekday())
        return [(monday + timedelta(days=i), self.day(monday + timedelta(days=i)))
                for i in range(7)]


def load(refresh_first: bool = True) -> Schedule:
    """Оновлює копію (якщо не вийшло - працює з локальною) і відкриває її."""
    with _lock:
        if refresh_first:
            refresh()
        return Schedule(local_file())
