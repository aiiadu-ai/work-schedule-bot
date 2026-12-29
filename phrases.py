"""Тексти бота. Самі фрази лежать у phrases.local.json (поза git), зразок: phrases.example.json.
Підряд однаковий варіант не віддається."""
import json
import random
from datetime import date
from pathlib import Path

import config
from schedule import Kind

_last: dict[str, int] = {}


def _pick(key: str, options: list[str]) -> str:
    choices = [i for i in range(len(options)) if i != _last.get(key)]
    i = random.choice(choices)
    _last[key] = i
    return options[i]


WD = ["пн", "вт", "ср", "чт", "пт", "сб", "вс"]

STATUS = {
    Kind.WORK: "100% работаешь",
    Kind.MAYBE: "может да, а может нет",
}

_path = Path(__file__).resolve().parent / "phrases.local.json"
if not _path.exists():
    raise SystemExit("phrases.local.json not found: copy phrases.example.json to phrases.local.json")
_data = json.loads(_path.read_text(encoding="utf-8"))


def _pool(items: list[str]) -> list[str]:
    # ім'я отримувача підставляється з config.json
    return [s.replace("{name}", config.NAME) for s in items]


DAY = {(when, kind): _pool(_data["day"][when][kind.value])
       for when in ("tomorrow", "today")
       for kind in (Kind.WORK, Kind.MAYBE, Kind.OFF)}
MISSING = _pool(_data["missing"])
NEXT_SHIFT = _pool(_data["next_shift"])
NEXT_SHIFT_NONE = _pool(_data["next_shift_none"])
WEEK_INTRO = _pool(_data["week_intro"])
WEEK_FREE = _pool(_data["week_free"])
ERROR = _pool(_data["error"])
WELCOME = _pool(_data["welcome"])
SENDNOW_DONE = _pool(_data["sendnow_done"])


def day_text(when: str, kind: Kind) -> str:
    if kind is Kind.MISSING:
        return _pick("missing", MISSING)
    return _pick(f"{when}-{kind.value}", DAY[(when, kind)])


def missing_text() -> str:
    return _pick("missing", MISSING)


def error_text() -> str:
    return _pick("error", ERROR)


def welcome_text() -> str:
    return _pick("welcome", WELCOME)


def _when(d: date, today: date) -> str:
    n = (d - today).days
    base = f"{WD[d.weekday()]} {d.strftime('%d.%m')}"
    if n == 1:
        return f"завтра ({base})"
    if n == 2:
        return f"послезавтра ({base})"
    return f"{base}, через {n} дн."


def next_shift_text(d: date | None, kind_or_missing, today: date) -> str:
    if d is None:
        return _pick("next-none", NEXT_SHIFT_NONE)
    return _pick("next-shift", NEXT_SHIFT).format(
        when=_when(d, today), status=STATUS[kind_or_missing])


def week_text(days: list[tuple[date, Kind]]) -> str:
    if all(k is Kind.MISSING for _, k in days):
        return _pick("missing", MISSING)
    has_work = any(k in (Kind.WORK, Kind.MAYBE) for _, k in days)
    intro = _pick("week-intro", WEEK_INTRO) if has_work else _pick("week-free", WEEK_FREE)
    lines = []
    for d, k in days:
        label = f"{WD[d.weekday()]} {d.strftime('%d.%m')}"
        if k is Kind.WORK:
            lines.append(f"• {label} - работа, 100% работаешь")
        elif k is Kind.MAYBE:
            lines.append(f"• {label} - работа, может да, а может нет")
        elif k is Kind.OFF:
            lines.append(f"• {label} - отдых")
        else:
            lines.append(f"• {label} - график ещё не залит")
    return intro + "\n\n" + "\n".join(lines)
