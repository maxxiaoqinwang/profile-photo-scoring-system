import json
import random
from datetime import UTC, datetime
from pathlib import Path
from typing import Iterable

from .config import ANSWER_COLUMN, SHEET_NAME, SOURCE_WORKBOOK


def utc_now() -> str:
    return datetime.now(UTC).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def create_progress(records: Iterable[dict], seed: int = 20260822) -> dict:
    order = [str(record["record_id"]) for record in records]
    rng = random.Random(seed)
    rng.shuffle(order)
    return {
        "source_workbook": str(SOURCE_WORKBOOK),
        "source_sheet": SHEET_NAME,
        "answer_column": ANSWER_COLUMN,
        "random_seed": seed,
        "random_order": order,
        "current_index": 0,
        "scores": {},
        "updated_at": utc_now(),
    }


def load_progress(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def save_progress(progress: dict, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    progress["updated_at"] = utc_now()
    path.write_text(json.dumps(progress, ensure_ascii=False, indent=2), encoding="utf-8")


def set_score(progress: dict, record_id: str, score: int, current_index: int, path: Path | None = None) -> dict:
    if not isinstance(score, int) or score < 1 or score > 10:
        raise ValueError("score must be an integer from 1 to 10")
    progress["scores"][record_id] = score
    progress["current_index"] = min(current_index + 1, max(len(progress["random_order"]) - 1, 0))
    if path is not None:
        save_progress(progress, path)
    return progress
