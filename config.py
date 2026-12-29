"""Приватні налаштування з config.json (поза git). Зразок: config.example.json."""
import json
from pathlib import Path

_path = Path(__file__).resolve().parent / "config.json"
if not _path.exists():
    raise SystemExit("config.json not found: copy config.example.json to config.json and fill it in")
_cfg = json.loads(_path.read_text(encoding="utf-8"))

REMOTE = _cfg["remote_folder"].rstrip("/")
PATTERN = _cfg["file_pattern"]
SHEET_NAMES = {n.strip().lower() for n in _cfg["sheet_names"]}
NAME = _cfg["recipient_name"]
# коротка назва папки з копіями для повідомлення в чаті
BACKUP_LABEL = REMOTE.split(":", 1)[-1].rsplit("/", 1)[-1] + "/backup"
