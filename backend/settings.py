"""Settings from config/settings.json (paths, output sheet and output column names).
Nothing business-specific is written in code: change the JSON file instead."""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SETTINGS_FILE = ROOT / "config" / "settings.json"

_cfg = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))

DICTIONARY_PATH = ROOT / _cfg["dictionary_file"]
OUTPUT_PATH = ROOT / _cfg["output_file"]
OUTPUT_SHEET = _cfg["output_sheet"]
# output column header -> key of the value in the save request / generated names
OUTPUT_COLUMNS: dict[str, str] = _cfg["output_columns"]
FRONTEND = ROOT  # index.html, css/, js/ and config/naming.json sit in the repo root
