"""Кнопка «Новый месяц»: новий аркуш за зразком останнього заповненого.

Єдине місце, де бот пише в OneDrive: лише цей xlsx і копії в backup/.
"""
import calendar
import json
import logging
import re
import subprocess
import tempfile
import threading
from copy import copy
from datetime import date, datetime
from fnmatch import fnmatch
from pathlib import Path
from zoneinfo import ZoneInfo

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles import Border, PatternFill, Side
from openpyxl.styles.colors import Color
from openpyxl.utils import get_column_letter as letter
from openpyxl.worksheet.dimensions import ColumnDimension

import schedule

log = logging.getLogger("newmonth")

WEEKDAY_LABELS = ["пн", "вт", "ср", "чт", "пт", "сб", "нд"]
GRID_ROWS = range(1, 9)      # лічильник, числа, дні тижня, люди
PEOPLE_ROWS = range(4, 9)
FIRST_COL = 4                # D
_lock = threading.Lock()


class NewMonthError(Exception):
    """Текст можна показувати в чаті."""


# ---------- робота з книгою ----------

def _summary_col(ws) -> int:
    for c in ws[4][FIRST_COL - 1:]:
        if isinstance(c.value, str) and c.value.upper().startswith("=SUM(D4:"):
            return c.column
    raise NewMonthError(f"На листе «{ws.title.strip()}» не нашлась колонка итогов.")


def _month_of(ws, today: date):
    """(рік, місяць) аркуша або None. Рік без назви визначається за днями тижня."""
    m = re.fullmatch(r"(\S+)(?:\s+(\d{4}))?", ws.title.strip().lower())
    if not m or m[1] not in schedule.MONTHS:
        return None
    month = schedule.MONTHS.index(m[1]) + 1
    if m[2]:
        return int(m[2]), month
    for year in (today.year, today.year + 1, today.year - 1, today.year - 2):
        if schedule._fits_calendar(ws, year, month):
            return year, month
    return None


def _is_filled(ws) -> bool:
    last = _summary_col(ws)
    return any(str(ws.cell(r, c).value if ws.cell(r, c).value is not None else "").strip()
               for r in PEOPLE_ROWS for c in range(FIRST_COL, last))


def next_month(wb, today: date):
    """(аркуш-зразок, назва нового, рік, місяць)."""
    dated = [(_month_of(ws, today), ws) for ws in wb.worksheets]
    filled = [(ym, ws) for ym, ws in dated
              if ym and schedule._find_header(ws) is not None and _is_filled(ws)]
    if not filled:
        raise NewMonthError("Не нашла ни одного заполненного месяца.")
    (year, month), source = max(filled, key=lambda x: x[0])
    year, month = (year + 1, 1) if month == 12 else (year, month + 1)
    existing = schedule.find_sheet(wb, year, month)
    if existing is not None:
        raise NewMonthError(f"Лист «{existing.title.strip()}» уже есть, но пустой. "
                            "Дубль не создаю.")
    name = schedule.MONTHS[month - 1]
    taken = {ws.title.strip().lower() for ws in wb.worksheets}
    title = name if name not in taken else f"{name} {year}"
    return source, title, year, month


def fix_formulas(ws) -> list[str]:
    """Підсумки та M15/M22 мають доходити до останньої колонки днів."""
    total = _summary_col(ws)
    last = letter(total - 1)
    changed = []

    def put(cell, formula):
        if cell.value != formula:
            changed.append(f"{cell.coordinate}: {cell.value} -> {formula}")
            cell.value = formula

    for r in PEOPLE_ROWS:
        put(ws.cell(r, total), f"=SUM(D{r}:{last}{r})")
    for row in ws.iter_rows(min_row=14):
        for c in row:
            m = isinstance(c.value, str) and re.fullmatch(r"=[A-Z]{1,3}1([*/]\d+)", c.value)
            if m:
                put(c, f"={last}1{m[1]}")
    return changed


def add_month(wb, source, title: str, year: int, month: int):
    old_total = _summary_col(source)
    ws = wb.copy_worksheet(source)
    ws.title = title
    ws.sheet_state = "visible"
    ws.sheet_view.tabSelected = False
    ws.freeze_panes = source.freeze_panes

    hdr = schedule._find_header(source)
    if hdr != 2:
        raise NewMonthError("Шапка последнего листа не такая, как ожидалось.")

    # зразок стилю колонок для кожного дня тижня (без рамок, вони задаються нижче)
    samples = {}
    for day, col in sorted(schedule._day_columns(source, hdr).items(), key=lambda x: x[0] == 1):
        label = str(source.cell(3, col).value or "").strip().lower()
        samples.setdefault(schedule.WEEKDAYS.get(label), col)
    if not set(range(7)) <= set(samples):
        raise NewMonthError("На последнем листе подписаны не все дни недели.")

    def styles(col):
        return {r: copy(source.cell(r, col)._style) for r in GRID_ROWS}

    day_styles = {wd: [styles(samples[wd])] + ([styles(samples[wd] + 1)] if wd >= 5 else [])
                  for wd in range(7)}
    total_styles = styles(old_total)

    widths = {}
    for dim in source.column_dimensions.values():
        for i in range(dim.min or 0, (dim.max or 0) + 1):
            widths[i] = dim.width

    days = calendar.monthrange(year, month)[1]
    weekdays = [date(year, month, d).weekday() for d in range(1, days + 1)]
    total = FIRST_COL + days + sum(wd >= 5 for wd in weekdays)

    # прибрати стару сітку (лише рядки 1-8, нижні блоки лишаються на місці)
    for m in list(ws.merged_cells.ranges):
        if m.min_row <= GRID_ROWS[-1] and m.max_col >= FIRST_COL:
            ws.unmerge_cells(str(m))
    for r in GRID_ROWS:
        for c in range(FIRST_COL, max(total, old_total) + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell.style = "Normal"

    blank = PatternFill("solid", fgColor=Color(theme=0))
    col = FIRST_COL
    for day, wd in enumerate(weekdays, 1):
        span = 2 if wd >= 5 else 1
        for offset in range(span):
            for r in GRID_ROWS:
                cell = ws.cell(r, col + offset)
                cell._style = copy(day_styles[wd][offset][r])
                if r in PEOPLE_ROWS:
                    cell.fill = blank
            ws.cell(1, col + offset).value = col + offset - FIRST_COL + 1
        ws.cell(2, col).value = day
        ws.cell(3, col).value = WEEKDAY_LABELS[wd]
        if span == 2:
            for r in range(2, GRID_ROWS[-1] + 1):
                ws.merge_cells(start_row=r, end_row=r, start_column=col, end_column=col + 1)
        col += span

    for r in GRID_ROWS:
        ws.cell(r, total)._style = copy(total_styles[r])

    # рамки за структурою, а не зі зразка (там у заповнених клітинках вони губляться):
    # рядок 1 без рамок, далі кожен день і колонка підсумків обведені з усіх боків.
    # Усередині об'єднаної пари сб/нд Excel лінію не малює.
    thin = Side(style="thin", color=Color(indexed=64))
    for r in GRID_ROWS:
        for c in range(FIRST_COL, total + 1):
            ws.cell(r, c).border = Border() if r == 1 else Border(
                left=thin, right=thin, top=thin, bottom=thin)

    # ширини: кожна колонка окремо
    day_width = widths.get(FIRST_COL + 1) or widths.get(FIRST_COL)
    new_widths = {i: w for i, w in widths.items() if i < FIRST_COL}
    new_widths.update({i: day_width for i in range(FIRST_COL, total)})
    if widths.get(old_total):
        new_widths[total] = widths[old_total]
    ws.column_dimensions.clear()
    for i, w in sorted(new_widths.items()):
        if w:
            ws.column_dimensions[letter(i)] = ColumnDimension(ws, index=letter(i), width=w)

    # формули
    old_l, new_l = letter(old_total), letter(total)
    for r in PEOPLE_ROWS:
        ws.cell(r, total).value = f"=SUM(D{r}:{letter(total - 1)}{r})"
    for row in ws.iter_rows(min_row=14):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and "!" not in c.value:
                c.value = re.sub(rf"\b{old_l}(?=\d)", new_l, c.value)
    fix_formulas(ws)

    # мала таблиця: підсумки зразка, збіг за іменем
    def name_of(sheet, r):
        return str(sheet.cell(r, 3).value or "").strip().lower()

    people = {name_of(source, r): r for r in PEOPLE_ROWS if name_of(source, r)}
    quoted = source.title.replace("'", "''")
    for r in range(14, ws.max_row + 1):
        if name_of(ws, r) in people:
            ws.cell(r, FIRST_COL).value = f"='{quoted}'!{old_l}{people[name_of(ws, r)]}"

    # кольорові правила переносяться на нову колонку підсумків
    ws.conditional_formatting = ConditionalFormattingList()
    for cf in source.conditional_formatting:
        ref = re.sub(rf"\b{old_l}(?=\d)", new_l, str(cf.sqref))
        for rule in cf.rules:
            ws.conditional_formatting.add(ref, copy(rule))
    return ws


def build(src: Path, dst: Path, year: int, month: int, today: date) -> str:
    wb = openpyxl.load_workbook(src)
    source, title, y, m = next_month(wb, today)
    if (y, m) != (year, month):
        raise NewMonthError("Таблица изменилась после запроса. Нажми кнопку ещё раз.")
    fix_formulas(source)
    add_month(wb, source, title, y, m)
    wb.save(dst)
    return title


# ---------- OneDrive ----------

def _rclone(*args) -> str:
    try:
        r = subprocess.run(["rclone", *args], capture_output=True, text=True, timeout=120)
    except (OSError, subprocess.TimeoutExpired) as e:
        raise NewMonthError("OneDrive не отвечает. Проверь таблицу перед повтором.") from e
    if r.returncode != 0:
        log.warning("rclone %s завершився з кодом %s", args[0], r.returncode)
        raise NewMonthError("Ошибка OneDrive. Проверь, не открыта ли где-то таблица.")
    return r.stdout


def _remote_state() -> dict:
    """Найновіший файл графіка: назва, хеш, розмір, час зміни."""
    items = json.loads(_rclone("lsjson", schedule.REMOTE, "--files-only", "--hash"))
    files = [i for i in items if fnmatch(i["Name"], schedule.PATTERN)]
    if not files:
        raise NewMonthError("В OneDrive нет файла графика.")
    f = max(files, key=lambda i: i["ModTime"])
    return {k: f.get(k) for k in ("Name", "Size", "ModTime", "Hashes")}


def _download(tmp: str):
    state = _remote_state()
    path = Path(tmp) / state["Name"]
    _rclone("copyto", f"{schedule.REMOTE}/{state['Name']}", str(path))
    return state, path


def _today() -> date:
    return datetime.now(ZoneInfo("Europe/Kyiv")).date()


def propose():
    """(назва, рік, місяць) для підтвердження. Нічого не пише."""
    with tempfile.TemporaryDirectory() as tmp:
        _, path = _download(tmp)
        _, title, year, month = next_month(openpyxl.load_workbook(path), _today())
    return title, year, month


def create(year: int, month: int) -> str:
    with _lock, tempfile.TemporaryDirectory() as tmp:
        state, path = _download(tmp)
        out = Path(tmp) / "new.xlsx"
        title = build(path, out, year, month, _today())
        stamp = datetime.now(ZoneInfo("Europe/Kyiv")).strftime("%Y-%m-%d_%H%M%S")
        _rclone("copyto", str(path), f"{schedule.REMOTE}/backup/{path.stem} {stamp}.xlsx",
                "--immutable")
        if _remote_state() != state:
            raise NewMonthError("Файл в OneDrive только что изменили. Не перезаписываю, попробуй ещё раз.")
        _rclone("copyto", str(out), f"{schedule.REMOTE}/{state['Name']}")
    return title
